import {execFileSync} from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import {fileURLToPath} from "node:url";
import {build} from "esbuild";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const packages = ["schemas", "workspace-core", "ai-harness", "view-doc", "view-sheet", "view-slide", "sdk", "viewer"];

const args = process.argv.slice(2);
const requested = args;
const manifests = new Map(packages.map(name => [name, JSON.parse(fs.readFileSync(path.join(root, "packages", name, "package.json"), "utf8"))]));
const selected = new Set();
function select(name) {
    if (selected.has(name)) return;
    const manifest = manifests.get(name);
    if (!manifest) throw new Error(`Unknown package directory: ${name}`);
    selected.add(name);
    for (const dependency of Object.keys(manifest.dependencies ?? {})) {
        const entry = [...manifests].find(([, item]) => item.name === dependency);
        if (entry) select(entry[0]);
    }
}
for (const name of requested.length ? requested : packages) select(name);
for (const name of packages.filter(name => selected.has(name))) {
    const dir = path.join(root, "packages", name);
    const dist = path.join(dir, "dist");
    const manifest = manifests.get(name);
    fs.rmSync(dist, {recursive: true, force: true});

    const entry = path.join(dir, "src", "index.ts");
    await build({
        entryPoints: [entry],
        outfile: path.join(dist, "index.js"),
        bundle: true,
        format: "esm",
        platform: "neutral",
        target: "es2023",
        sourcemap: true,
        packages: "external",
    });

    const cliEntry = path.join(dir, "src", "cli.ts");
    if (fs.existsSync(cliEntry)) {
        await build({
            entryPoints: [cliEntry],
            outfile: path.join(dist, "cli.js"),
            bundle: true,
            format: "esm",
            platform: "node",
            target: "es2023",
            sourcemap: true,
            packages: "external",
        });
        fs.chmodSync(path.join(dist, "cli.js"), 0o755);
    }

    const stdioEntry = path.join(dir, "src", "mcp-stdio.ts");
    if (fs.existsSync(stdioEntry)) {
        await build({
            entryPoints: [stdioEntry],
            outfile: path.join(dist, "mcp-stdio.js"),
            bundle: true,
            format: "esm",
            platform: "node",
            target: "es2023",
            sourcemap: true,
            packages: "external",
        });
    }

    execFileSync(
        path.join(root, "node_modules", ".bin", "tsc"),
        ["-p", path.join(dir, "tsconfig.build.json")],
        {stdio: "inherit", cwd: root},
    );
    console.log(`[build] ${manifest.name} -> dist/`);
}
