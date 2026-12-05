import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import {Workspace} from "@barocss/office-core";
import type {SerializedWorkspaceSnapshot} from "@barocss/office-schemas";
import {createOffice, importWorkspaceSnapshot} from "@barocss/office-sdk";
import {renderWorkspaceViewerHtml} from "./render-html.js";

export interface OfficeViewerServerOptions {
    /** Live in-memory Workspace instance to preview. */
    workspace?: Workspace;
    /** Portable workspace JSON file path (reloaded automatically on each request). */
    filePath?: string;
    /** Pre-loaded workspace snapshot. */
    snapshot?: SerializedWorkspaceSnapshot;
    /** Bind host (default: 127.0.0.1). */
    host?: string;
    /** Bind port (default: 4175; pass 0 for ephemeral port). */
    port?: number;
    /** Default unit ID to show when `?unit=` is omitted. */
    initialUnitId?: string;
    /** Default lint overlay toggle. */
    showLintOverlay?: boolean;
    /** Default theme ("light" | "dark"). */
    theme?: "light" | "dark";
}

export interface OfficeViewerServerHandle {
    readonly server: http.Server;
    readonly url: string;
    readonly port: number;
    close(): Promise<void>;
}

function loadWorkspaceForRequest(options: OfficeViewerServerOptions): {
    workspace: Workspace;
    disposeAfter: boolean;
} {
    if (options.workspace) {
        return {workspace: options.workspace, disposeAfter: false};
    }
    const ws = new Workspace({actor: "office-viewer-server"});
    if (options.filePath) {
        const abs = path.resolve(options.filePath);
        if (fs.existsSync(abs)) {
            const raw = JSON.parse(fs.readFileSync(abs, "utf8")) as SerializedWorkspaceSnapshot;
            importWorkspaceSnapshot(ws, raw, {replace: true});
        }
    } else if (options.snapshot) {
        importWorkspaceSnapshot(ws, options.snapshot, {replace: true});
    }
    return {workspace: ws, disposeAfter: true};
}

/**
 * Starts a lightweight, zero-dependency Node HTTP preview server for BaroCSS Office workspaces.
 * Endpoints:
 * - `GET /`                       Interactive HTML viewer (`?unit=<id>&slide=<idx>&lint=1`)
 * - `GET /api/units`              JSON list of units in the workspace
 * - `GET /api/preview/:id.svg`    Raw headless SVG preview for a unit
 */
export async function startOfficeViewerServer(
    options: OfficeViewerServerOptions = {},
): Promise<OfficeViewerServerHandle> {
    const host = options.host ?? "127.0.0.1";
    const port = options.port ?? 4175;

    const server = http.createServer((req, res) => {
        const url = new URL(req.url ?? "/", `http://${host}`);
        const {workspace, disposeAfter} = loadWorkspaceForRequest(options);
        try {
            if (req.method === "GET" && url.pathname === "/api/units") {
                const units = workspace.listUnits().map(u => ({
                    id: u.id,
                    kind: u.kind,
                    title: u.title,
                }));
                res.writeHead(200, {"content-type": "application/json; charset=utf-8"});
                res.end(JSON.stringify({units}));
                return;
            }

            const svgMatch = /^\/api\/preview\/([^/]+?)(?:\.svg)?$/.exec(url.pathname);
            if (req.method === "GET" && svgMatch) {
                const unitId = decodeURIComponent(svgMatch[1]);
                const slideIndex = Math.max(0, Number.parseInt(url.searchParams.get("slide") ?? "0", 10) || 0);
                const showLintOverlay =
                    url.searchParams.get("lint") === "1" || Boolean(options.showLintOverlay);
                const preview = createOffice(workspace).renderPreview(unitId, {
                    slideIndex,
                    showLintOverlay,
                });
                res.writeHead(200, {
                    "content-type": "image/svg+xml; charset=utf-8",
                    "cache-control": "no-store",
                });
                res.end(preview.svg);
                return;
            }

            if (req.method === "GET" && (url.pathname === "/" || url.pathname === "/index.html")) {
                const unitId = url.searchParams.get("unit") || options.initialUnitId;
                const slideIndex = Math.max(0, Number.parseInt(url.searchParams.get("slide") ?? "0", 10) || 0);
                const showLintOverlay =
                    url.searchParams.has("lint")
                        ? url.searchParams.get("lint") === "1"
                        : Boolean(options.showLintOverlay);
                const html = renderWorkspaceViewerHtml(workspace, {
                    initialUnitId: unitId,
                    slideIndex,
                    showLintOverlay,
                    theme: options.theme,
                    liveServerMode: true,
                });
                res.writeHead(200, {
                    "content-type": "text/html; charset=utf-8",
                    "cache-control": "no-store",
                });
                res.end(html);
                return;
            }

            res.writeHead(404, {"content-type": "application/json; charset=utf-8"});
            res.end(JSON.stringify({error: "Not found"}));
        } catch (error) {
            res.writeHead(500, {"content-type": "application/json; charset=utf-8"});
            res.end(JSON.stringify({error: error instanceof Error ? error.message : String(error)}));
        } finally {
            if (disposeAfter) {
                workspace.dispose({discardHistory: true});
            }
        }
    });

    await new Promise<void>((resolve, reject) => {
        server.once("error", reject);
        server.listen(port, host, () => resolve());
    });
    const address = server.address();
    const resolvedPort = typeof address === "object" && address ? address.port : port;
    const url = `http://${host}:${resolvedPort}`;

    return {
        server,
        url,
        port: resolvedPort,
        close: () =>
            new Promise<void>((resolve, reject) => {
                server.close(err => (err ? reject(err) : resolve()));
            }),
    };
}
