#!/usr/bin/env node
/** Builds dist/: Code.gs, Sidebar.html (one file: page, styles, logic, host) and appsscript.json, as the Apps Script
 *  project holds them. The OAuth client's id comes from client.json (public: it names the add-on, it opens nothing). */
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
const here = new URL("./", import.meta.url);
const src = (f) => readFileSync(new URL(`src/${f}`, here), "utf8");
const client = JSON.parse(readFileSync(new URL("client.json", here), "utf8"));
const put = (html, mark, text) => {
  if (!html.includes(mark)) throw new Error(`panel.html has no ${mark}`);
  if (/<\/script/i.test(text)) throw new Error(`${mark}: a closing script tag would end the page's script`);
  return html.replace(mark, () => text);
};
let html = src("panel.html");
html = put(html, "/*CSS*/", src("panel.css"));
html = put(html, "/*CORE*/", src("core.js"));
html = put(html, "/*HOST*/", src("host-google.js"));
html = put(html, "/*PANEL*/", src("panel.js"));
mkdirSync(new URL("dist/", here), { recursive: true });
const out = { "Code.gs": src("Code.gs").replace("__CLIENT_ID__", client.client_id), "Sidebar.html": html, "appsscript.json": src("appsscript.json") };
for (const [f, text] of Object.entries(out)) writeFileSync(new URL(`dist/${f}`, here), text);
console.log(Object.entries(out).map(([f, t]) => `${f} ${t.length}`).join(", "));
