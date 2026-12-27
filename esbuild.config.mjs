import { readFileSync } from "node:fs";
import { build } from "esbuild";

const notices = ["fflate", "marked"].map((name) => {
  const licence = readFileSync(new URL(`./node_modules/${name}/LICENSE`, import.meta.url), "utf8");
  return `${name}\n\n${licence.trim()}`;
});

await build({
  entryPoints: ["src/main.ts"],
  bundle: true,
  external: ["obsidian"],
  format: "cjs",
  target: "es2021",
  outfile: "main.js",
  banner: { js: `/*!\nThis file includes the following software.\n\n${notices.join("\n\n")}\n*/` },
  logLevel: "info",
});
