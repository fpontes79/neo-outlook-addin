#!/usr/bin/env node
// Usage: node build-manifest.js https://your-host/path/to/web
// Writes manifest.xml with every URL pointing at the hosted "web" folder. No dependencies.
const fs = require("fs");
const path = require("path");

const raw = process.argv[2];
if (!raw) {
  console.error("Usage: node build-manifest.js https://your-host/path/to/web");
  process.exit(1);
}
let url;
try { url = new URL(raw); } catch (e) { console.error("Not a valid URL: " + raw); process.exit(1); }
if (url.protocol !== "https:") {
  console.error("Outlook only loads add-ins over HTTPS. Use an https:// address.");
  process.exit(1);
}
const base = (url.origin + url.pathname).replace(/\/+$/, "");
const tpl = fs.readFileSync(path.join(__dirname, "manifest.template.xml"), "utf8");
const out = tpl.split("{{BASE_URL}}").join(base).split("{{ORIGIN}}").join(url.origin);
fs.writeFileSync(path.join(__dirname, "manifest.xml"), out);
console.log("Wrote manifest.xml for " + base);
