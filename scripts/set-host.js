// Usage: node scripts/set-host.js https://user.github.io/repo
// Writes manifest.prod.xml pointing at the hosted copy instead of https://localhost:3000.
const fs = require("fs");
const path = require("path");
const base = (process.argv[2] || "").replace(/\/+$/, "");
if (!/^https:\/\//.test(base)) { console.error("Give an https:// base URL"); process.exit(1); }
const root = path.resolve(__dirname, "..");
const src = fs.readFileSync(path.join(root, "manifest.xml"), "utf8");
const origin = new URL(base).origin;
const out = src
  .replace("<AppDomain>https://localhost:3000</AppDomain>", "<AppDomain>" + origin + "</AppDomain>")
  .split("https://localhost:3000").join(base);
fs.writeFileSync(path.join(root, "manifest.prod.xml"), out);
console.log("manifest.prod.xml ->", base);
