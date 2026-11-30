import {execFileSync} from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import {fileURLToPath} from "node:url";
import {build} from "esbuild";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const packages = ["schemas", "workspace-core", "ai-harness", "view-doc", "view-sheet", "view-slide", "sdk"];

for (const name of packages) {
    const dir = path.join(root, "packages", name);
    const dist = path.join(dir, "dist");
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
    }

    execFileSync(
        path.join(root, "node_modules", ".bin", "tsc"),
        ["-p", path.join(dir, "tsconfig.build.json")],
        {stdio: "inherit", cwd: root},
    );
    console.log(`[build] @doc-office/${name} -> dist/`);
}
