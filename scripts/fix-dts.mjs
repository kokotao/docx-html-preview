import { copyFileSync, existsSync, mkdirSync, rmSync } from "node:fs";
import { resolve } from "node:path";

const projectRoot = resolve(import.meta.dirname, "..");
const distRoot = resolve(projectRoot, "dist");
const sourceRoot = resolve(distRoot, "docx-html-preview", "src");

mkdirSync(distRoot, { recursive: true });

for (const name of ["index.d.ts", "mount.d.ts", "parser.d.ts", "render.d.ts"]) {
  const source = resolve(sourceRoot, name);
  const target = resolve(distRoot, name);
  if (existsSync(source)) {
    copyFileSync(source, target);
  }
}

for (const path of [
  resolve(distRoot, "docx-html-preview"),
  resolve(distRoot, "superhermes"),
  resolve(distRoot, "index.test.d.ts")
]) {
  if (existsSync(path)) {
    rmSync(path, { recursive: true, force: true });
  }
}
