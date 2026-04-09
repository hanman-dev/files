import { copyFileSync, existsSync } from "node:fs";
import { join } from "node:path";

const cwd = process.cwd();
const from = join(cwd, "dist", "index.d.ts");
const to = join(cwd, "dist", "index.d.cts");

if (!existsSync(from)) {
  console.error("[duplicate-require-types] Falta:", from);
  process.exit(1);
}
copyFileSync(from, to);
