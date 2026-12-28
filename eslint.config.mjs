import obsidianmd from "eslint-plugin-obsidianmd";
import tsparser from "@typescript-eslint/parser";

export default [
  { ignores: ["main.js", "test/**", "examples/**", "eslint.config.mjs", "esbuild.config.mjs"] },
  ...obsidianmd.configs.recommended,
  { files: ["**/*.ts"], languageOptions: { parser: tsparser, parserOptions: { project: "./tsconfig.json" } } },
];
