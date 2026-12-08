// Builds live.js (the file GitHub Pages serves) from the parts in src/live/.
// Edit the parts, then run: npm run build
// The parts share one scope: they're joined in file-name order inside a single function,
// so a later part can use anything an earlier part defines.
const fs = require("node:fs");
const path = require("node:path");

const root = path.join(__dirname, "..");
const dir = path.join(root, "src", "live");
const header = "/* Live data stays in memory and SharePoint. The demo never starts this code. */\n"
  + "/* Built from src/live/ by scripts/build-live.cjs. Edit those files, not this one. */\n"
  + "(async function () {\n";
const footer = "})();\n";

function build() {
  const parts = fs.readdirSync(dir).filter(name => /^\d{2}-[a-z-]+\.js$/.test(name)).sort();
  return header + parts.map(name => fs.readFileSync(path.join(dir, name), "utf8")).join("") + footer;
}

if (require.main === module) {
  fs.writeFileSync(path.join(root, "live.js"), build());
  console.log("Built live.js from src/live/.");
}
module.exports = { build };
