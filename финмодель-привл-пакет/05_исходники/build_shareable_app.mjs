import fs from "node:fs/promises";
import path from "node:path";

const appDir = "/Users/darabyckova/Documents/Codex/2026-05-13/files-mentioned-by-the-user-csv/unit-economy-app";
const outputDir = "/Users/darabyckova/Documents/Codex/2026-05-13/files-mentioned-by-the-user-csv/outputs/shareable_app";
const outputPath = path.join(outputDir, "unit-economy-app-share.html");

await fs.mkdir(outputDir, { recursive: true });

const [html, css, js] = await Promise.all([
  fs.readFile(path.join(appDir, "index.html"), "utf8"),
  fs.readFile(path.join(appDir, "styles.css"), "utf8"),
  fs.readFile(path.join(appDir, "app.js"), "utf8"),
]);

const inlineHtml = html
  .replace(/    <link rel="stylesheet" href="styles\.css[^"]*">/, `    <style>\n${css}\n    </style>`)
  .replace(/    <script src="app\.js[^"]*"><\/script>/, `    <script>\n${js}\n    </script>`);

await fs.writeFile(outputPath, inlineHtml, "utf8");
console.log(outputPath);
