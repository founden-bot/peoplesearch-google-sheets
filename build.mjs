#!/usr/bin/env node
/** Builds the add-on for both spreadsheet apps from one panel (panel.html, panel.css, core.js, panel.js) and one host
 *  file each:
 *    dist/                              the Apps Script project of the Google Sheets add-on
 *    ../../apps/app/public/excel-addin  the Excel add-in's pages, which Excel opens from peoplesearch.im
 *                                       (peoplesearch-excel.xml is its manifest: the file a user can add by hand)
 *  The OAuth clients' ids come from client.json (public: they name the add-on, they open nothing). */
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
const here = new URL("./", import.meta.url);
const site = new URL("../../apps/app/public/excel-addin/", here);
const src = (f) => readFileSync(new URL(`src/${f}`, here), "utf8");
const client = JSON.parse(readFileSync(new URL("client.json", here), "utf8"));
const put = (html, mark, text) => {
  if (!html.includes(mark)) throw new Error(`panel.html has no ${mark}`);
  return html.replace(mark, () => text);
};
const code = (html, mark, text) => {
  if (/<\/script/i.test(text)) throw new Error(`${mark}: a closing script tag would end the page's script`);
  return put(html, mark, text);
};
const panel = (host, head) => {
  let html = put(put(src("panel.html"), "<!--HEAD-->\n", head), "/*CSS*/", src("panel.css"));
  html = code(html, "/*CORE*/", src("core.js"));
  html = code(html, "/*HOST*/", host);
  return code(html, "/*PANEL*/", src("panel.js"));
};
const out = [
  [here, "dist/Code.gs", src("Code.gs").replace("__CLIENT_ID__", client.google)],
  [here, "dist/Sidebar.html", panel(src("host-google.js"), "")],
  [here, "dist/appsscript.json", src("appsscript.json")],
  [site, "panel.html", panel(src("host-excel.js").replace("__CLIENT_ID__", client.excel), '<meta name="robots" content="noindex">\n<title>PeopleSearch.im</title>\n<script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>\n')],
  [site, "peoplesearch-excel.xml", src("excel-manifest.xml")],
  [site, "connected.html", src("excel-connected.html")],
];
mkdirSync(new URL("dist/", here), { recursive: true });
mkdirSync(site, { recursive: true });
for (const [at, f, text] of out) writeFileSync(new URL(f, at), text);
console.log(out.map(([, f, t]) => `${f} ${t.length}`).join(", "));
