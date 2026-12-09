// Bundles test/*.test.ts with esbuild (`obsidian` swapped for test/obsidian-stub.ts) and runs them with node:test.
import esbuild from "esbuild";
import { spawnSync } from "node:child_process";
import { readdirSync } from "node:fs";
import path from "node:path";

const root = path.resolve(import.meta.dirname, "..");
const outdir = path.join(root, "test/dist");
const tests = readdirSync(path.join(root, "test")).filter((file) => file.endsWith(".test.ts"));

await esbuild.build({
	entryPoints: tests.map((file) => path.join(root, "test", file)),
	outdir,
	bundle: true,
	platform: "node",
	format: "esm",
	outExtension: { ".js": ".mjs" },
	alias: { obsidian: path.join(root, "test/obsidian-stub.ts") },
	logLevel: "warning",
});

const outputs = tests.map((file) => path.join(outdir, file.replace(/\.ts$/, ".mjs")));
const { status } = spawnSync(process.execPath, ["--test", ...outputs], { stdio: "inherit" });
process.exit(status ?? 1);
