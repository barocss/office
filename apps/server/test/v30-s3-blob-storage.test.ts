import test from "node:test";
import assert from "node:assert/strict";
import http from "node:http";
import type {AddressInfo} from "node:net";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import {
    createBlobStorageFromEnv,
    S3BlobStorageAdapter,
    signS3Request,
} from "../src/adapters/s3-blob-store.ts";
import {startOfficeServer} from "../src/server.ts";

interface MockS3Object {
    bytes: Buffer;
    contentType: string;
    headers: Record<string, string | string[] | undefined>;
}

async function startMockS3Server(): Promise<{
    endpoint: string;
    objects: Map<string, MockS3Object>;
    requests: Array<{method: string; url: string; authorization?: string; sha256?: string}>;
    close: () => Promise<void>;
}> {
    const objects = new Map<string, MockS3Object>();
    const requests: Array<{method: string; url: string; authorization?: string; sha256?: string}> = [];

    const server = http.createServer(async (req, res) => {
        const key = req.url ?? "/";
        const auth = typeof req.headers.authorization === "string" ? req.headers.authorization : undefined;
        const sha =
            typeof req.headers["x-amz-content-sha256"] === "string"
                ? req.headers["x-amz-content-sha256"]
                : undefined;
        requests.push({method: req.method ?? "GET", url: key, authorization: auth, sha256: sha});

        if (!auth || !auth.startsWith("AWS4-HMAC-SHA256 ")) {
            res.writeHead(403, {"content-type": "text/plain"});
            res.end("Missing AWS4-HMAC-SHA256 signature");
            return;
        }

        if (req.method === "PUT") {
            const chunks: Buffer[] = [];
            for await (const chunk of req) {
                chunks.push(typeof chunk === "string" ? Buffer.from(chunk) : chunk);
            }
            const body = Buffer.concat(chunks);
            objects.set(key, {
                bytes: body,
                contentType: String(req.headers["content-type"] ?? "application/octet-stream"),
                headers: req.headers,
            });
            res.writeHead(200, {etag: '"mock-etag"'});
            res.end();
            return;
        }

        if (req.method === "GET") {
            const obj = objects.get(key);
            if (!obj) {
                res.writeHead(404);
                res.end("NoSuchKey");
                return;
            }
            res.writeHead(200, {
                "content-type": obj.contentType,
                "content-length": String(obj.bytes.byteLength),
            });
            res.end(obj.bytes);
            return;
        }

        if (req.method === "DELETE") {
            const existed = objects.delete(key);
            res.writeHead(existed ? 204 : 404);
            res.end();
            return;
        }

        res.writeHead(405);
        res.end();
    });

    await new Promise<void>(resolve => server.listen(0, "127.0.0.1", resolve));
    const addr = server.address() as AddressInfo;
    return {
        endpoint: `http://127.0.0.1:${addr.port}`,
        objects,
        requests,
        close: () => new Promise<void>((resolve, reject) => server.close(err => (err ? reject(err) : resolve()))),
    };
}

test("signS3Request produces valid AWS4-HMAC-SHA256 Authorization and SigV4 headers", () => {
    const signed = signS3Request({
        method: "PUT",
        url: new URL("https://acct.r2.cloudflarestorage.com/office-blobs/ws-1/blob-abc.png"),
        region: "auto",
        accessKeyId: "AKIAEXAMPLE",
        secretAccessKey: "secret-key-example",
        payload: new TextEncoder().encode("hello-r2"),
        contentType: "image/png",
        now: new Date("2026-12-08T10:00:00.000Z"),
    });

    assert.equal(signed.headers["x-amz-date"], "20261208T100000Z");
    assert.equal(signed.headers["content-type"], "image/png");
    assert.match(
        signed.headers.authorization ?? "",
        /^AWS4-HMAC-SHA256 Credential=AKIAEXAMPLE\/20261208\/auto\/s3\/aws4_request, SignedHeaders=content-type;host;x-amz-content-sha256;x-amz-date, Signature=[0-9a-f]{64}$/,
    );
});

test("S3BlobStorageAdapter builds path-style (R2/MinIO) and virtual-hosted (AWS S3) URLs", () => {
    const r2 = new S3BlobStorageAdapter({
        provider: "r2",
        bucket: "barocss-assets",
        endpoint: "https://acct123.r2.cloudflarestorage.com",
        accessKeyId: "k",
        secretAccessKey: "s",
        prefix: "prod/blobs",
    });
    assert.equal(
        r2.buildObjectUrl("ws-team", "blob-1.png").toString(),
        "https://acct123.r2.cloudflarestorage.com/barocss-assets/prod/blobs/ws-team/blob-1.png",
    );

    const aws = new S3BlobStorageAdapter({
        provider: "s3",
        bucket: "barocss-assets",
        region: "ap-northeast-2",
        accessKeyId: "k",
        secretAccessKey: "s",
    });
    assert.equal(
        aws.buildObjectUrl("ws-team", "blob-1.png").toString(),
        "https://barocss-assets.s3.ap-northeast-2.amazonaws.com/ws-team/blob-1.png",
    );
});

test("S3BlobStorageAdapter supports PUT/GET/DELETE, workspace isolation, and validation against mock S3/R2", async () => {
    const mock = await startMockS3Server();
    try {
        const adapter = new S3BlobStorageAdapter({
            provider: "r2",
            bucket: "office-blobs",
            region: "auto",
            endpoint: mock.endpoint,
            accessKeyId: "r2-key",
            secretAccessKey: "r2-secret",
            prefix: "saas",
            maxBytes: 1024,
        });

        const payload = new TextEncoder().encode("PNG-BINARY-DATA");
        const putRes = await adapter.put("ws-alpha", payload, "image/png", "diagram.png");
        assert.match(putRes.key, /^blob-.*\.png$/);
        assert.equal(putRes.size, payload.byteLength);
        assert.equal(putRes.contentType, "image/png");

        // Stored under bucket + prefix + workspaceId + key
        const expectedPath = `/office-blobs/saas/ws-alpha/${putRes.key}`;
        assert.ok(mock.objects.has(expectedPath));
        assert.equal(mock.objects.get(expectedPath)?.headers["x-amz-meta-workspace-id"], "ws-alpha");

        // GET returns exact bytes
        const fetched = await adapter.get("ws-alpha", putRes.key);
        assert.notEqual(fetched, null);
        assert.equal(fetched?.contentType, "image/png");
        assert.deepEqual(fetched?.bytes, payload);

        // Workspace isolation: ws-beta cannot read ws-alpha's blob
        assert.equal(await adapter.get("ws-beta", putRes.key), null);

        // Rejects path traversal, unsupported MIME, and oversized payloads
        await assert.rejects(() => adapter.get("../etc", putRes.key), /Invalid workspaceId/);
        await assert.rejects(() => adapter.put("ws-alpha", payload, "application/x-msdownload"), /Unsupported blob content type/);
        await assert.rejects(() => adapter.put("ws-alpha", new Uint8Array(2048), "image/png"), /exceeds maximum/);

        // DELETE removes object and subsequent GET returns null
        assert.equal(await adapter.delete("ws-alpha", putRes.key), true);
        assert.equal(await adapter.delete("ws-alpha", putRes.key), false);
        assert.equal(await adapter.get("ws-alpha", putRes.key), null);
    } finally {
        await mock.close();
    }
});

test("startOfficeServer wires S3/R2 blobStore end-to-end across /api/health and /api/w/:id/assets", async () => {
    const mock = await startMockS3Server();
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "barocss-r2-srv-"));
    const adapter = new S3BlobStorageAdapter({
        provider: "r2",
        bucket: "office-prod",
        endpoint: mock.endpoint,
        accessKeyId: "r2-id",
        secretAccessKey: "r2-secret",
    });

    const srv = await startOfficeServer({
        dataDir: tmpDir,
        storage: "sqlite",
        authMode: "none",
        port: 0,
        blobStore: adapter,
    });
    try {
        const healthRes = await fetch(`${srv.url}/api/health`);
        const health = (await healthRes.json()) as {blobStorage: string};
        assert.equal(health.blobStorage, "r2");

        // Upload via POST /api/w/default/assets
        const uploadRes = await fetch(`${srv.url}/api/w/default/assets?filename=logo.svg`, {
            method: "POST",
            headers: {"content-type": "image/svg+xml"},
            body: "<svg xmlns='http://www.w3.org/2000/svg'/>",
        });
        assert.equal(uploadRes.status, 201);
        const uploaded = (await uploadRes.json()) as {key: string; url: string; contentType: string};
        assert.equal(uploaded.contentType, "image/svg+xml");

        // Download via GET /api/w/default/assets/:key
        const dlRes = await fetch(`${srv.url}${uploaded.url}`);
        assert.equal(dlRes.status, 200);
        assert.equal(dlRes.headers.get("content-type"), "image/svg+xml");
        assert.equal(await dlRes.text(), "<svg xmlns='http://www.w3.org/2000/svg'/>");

        // Delete via DELETE /api/w/default/assets/:key
        const delRes = await fetch(`${srv.url}${uploaded.url}`, {method: "DELETE"});
        assert.equal(delRes.status, 200);
        assert.equal((await fetch(`${srv.url}${uploaded.url}`)).status, 404);
    } finally {
        await srv.close();
        await mock.close();
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});

test("createBlobStorageFromEnv validates required S3/R2 env variables", () => {
    const local = createBlobStorageFromEnv(null, {});
    assert.equal(local.mode, "local");

    assert.throws(
        () => createBlobStorageFromEnv(null, {BLOB_STORAGE: "r2", S3_BUCKET: "b", S3_ACCESS_KEY_ID: "a", S3_SECRET_ACCESS_KEY: "s"}),
        /requires S3_ENDPOINT/,
    );

    const r2 = createBlobStorageFromEnv(null, {
        BLOB_STORAGE: "r2",
        S3_BUCKET: "barocss-r2",
        S3_ENDPOINT: "https://acct.r2.cloudflarestorage.com",
        S3_ACCESS_KEY_ID: "id",
        S3_SECRET_ACCESS_KEY: "secret",
    });
    assert.equal(r2.mode, "r2");
    assert.ok(r2.adapter instanceof S3BlobStorageAdapter);
});
