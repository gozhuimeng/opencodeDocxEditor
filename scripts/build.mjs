import { build } from "esbuild"

const external = [
  "@opencode/plugin",
  "@opencode/plugin/*",
  "jszip",
  "@xmldom/xmldom",
  "word-extractor",
  "playwright-core",
  "pagedjs",
  "pdfjs-dist",
  "@napi-rs/canvas",
]

await build({
  entryPoints: ["src/plugin.js"],
  outfile: "dist/index.js",
  bundle: true,
  platform: "node",
  format: "esm",
  target: "node20",
  external,
  legalComments: "none",
  logLevel: "info",
})
