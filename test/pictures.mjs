#!/usr/bin/env node
/** The panel's pictures for the website and the store, from dist/ with made-up people and a stand-in service.
 *  node test/pictures.mjs <folder> */
import { createRequire } from "node:module";
import { readFileSync } from "node:fs";
const { chromium } = createRequire(process.env.HOME + "/.founden-tools/")("playwright");
const read = (f) => readFileSync(new URL(f, import.meta.url), "utf8");
const out = process.argv[2];
const first = "Amelia,Jonas,Priya,Mateo,Sofia,Daniel,Hannah,Lucas,Ingrid,Omar,Claire,Tomas,Nadia,Victor,Elena,Marcus".split(",");
const last = "Hartwell,Lindqvist,Raman,Alvarez,Moretti,Okafor,Weiss,Duarte,Solberg,Haddad,Fournier,Novak,Petrova,Lang,Costa,Bennett".split(",");
const firm = "northwind.example,contoso.example,fabrikam.example,adatum.example".split(",");
export const rows = [["Name", "Company", "City"], ...Array.from({ length: 48 }, (_, i) => [`${first[i % 16]} ${last[(i * 5 + 3 + (i >> 4)) % 16]}`, firm[i % 4], ["Berlin", "Lisbon", "Oslo", "Austin"][i % 4]])];
const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 300, height: 740 }, deviceScaleFactor: 2 });
await page.route("https://sheet.test/", (r) => r.fulfill({ contentType: "text/html", body: read("../dist/Sidebar.html").replace("<style>", () => `<script>${read("./fake-google.js")};fake.open("Leads",${JSON.stringify(rows)});fake.props.connection='{"kind":"key","key":"x"}';</script><script>${read("../dist/Code.gs")}</script><style>`) }));
const cors = { "access-control-allow-origin": "*", "access-control-allow-headers": "*" };
let balance = 420;
await page.route("https://peoplesearch.im/**", (r) => {
  const q = r.request();
  if (q.method() === "OPTIONS") return r.fulfill({ status: 204, headers: cors });
  if (!q.url().endsWith("/api/mcp")) return r.fulfill({ headers: cors, json: { packs: [] } });
  const p = q.postDataJSON().params;
  const data = p.name === "people_search" ? { total: 194 } : p.name === "find_work_emails" ? { balance: (balance -= 10), results: p.arguments.people.map((x, i) => i % 4 === 3 ? { state: "none" } : { state: "found", email: `${x.first_name.toLowerCase().replace(" ", ".")}@${x.company_or_domain}`, confidence: i % 5 ? "Verified" : "Likely", linkedinUrl: "" }) } : { balance };
  return r.fulfill({ headers: cors, json: { result: { content: [], structuredContent: data } } });
});
await page.goto("https://sheet.test/");
await page.getByText("48 people to look up").waitFor();
await page.screenshot({ path: `${out}/google-sheets-panel-start.png` });
await page.getByText("New people from a description").click();
await page.fill("#who", "Marketing directors at software companies in Berlin");
await page.click("#go");
await page.getByText("194 people match").waitFor();
await page.mouse.move(5, 5);
await page.evaluate(() => document.activeElement.blur());
await page.waitForTimeout(200);
await page.screenshot({ path: `${out}/google-sheets-panel-people.png` });
await browser.close();
