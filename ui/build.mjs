import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import * as esbuild from "esbuild";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const pluginRoot = path.resolve(__dirname, "..");
const outDir = path.join(pluginRoot, "dist");
const outHtmlPath = path.join(outDir, "app.html");

const css = fs.readFileSync(path.join(__dirname, "src", "styles.css"), "utf8");

const result = await esbuild.build({
  entryPoints: [path.join(__dirname, "src", "app.js")],
  bundle: true,
  minify: true,
  format: "esm",
  target: ["es2022"],
  write: false,
  legalComments: "none",
});

const bundledJs = result.outputFiles[0].text.replace(/<\/script>/gi, "<\\/script>");

const html = `<!DOCTYPE html>
<html lang="id" data-theme="light">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Office Document Previewer</title>
  <style>
${css}
  </style>
</head>
<body>
  <div id="app-root"></div>
  <script type="module">
${bundledJs}
  </script>
</body>
</html>
`;

fs.mkdirSync(outDir, { recursive: true });
fs.writeFileSync(outHtmlPath, html, "utf8");
const sizeKb = (Buffer.byteLength(html, "utf8") / 1024).toFixed(1);
console.log(`Built ${outHtmlPath} (${sizeKb} KB)`);
