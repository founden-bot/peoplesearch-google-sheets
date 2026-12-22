#!/usr/bin/env node
/** Runs the panel over a spreadsheet in memory in a real browser, as Google Sheets has it (dist/Sidebar.html with
 *  dist/Code.gs, fake-google.js) and as Excel has it (public/excel-addin/panel.html, fake-excel.js).
 *  `node test/panel.mjs` answers from a stand-in service; `--live` asks the live one with PEOPLESEARCH_KEY (spends that
 *  account's credits), in Sheets or with `--excel` in Excel.
 *  Screenshots go to $SHOTS (default: no pictures). Needs Playwright (~/.founden-tools). */
import { createRequire } from "node:module";
import { readFileSync } from "node:fs";
import assert from "node:assert/strict";
const { chromium } = createRequire(process.env.HOME + "/.founden-tools/")("playwright");
const read = (f) => readFileSync(new URL(f, import.meta.url), "utf8");
const live = process.argv.includes("--live") ? process.env.PEOPLESEARCH_KEY : null;
const shots = process.env.SHOTS;
const BUY = "https://peoplesearch.im/buy?pack=starter19&t=x.y.z&via=chat";
const browser = await chromium.launch();
const setup = "\n;fake.open('Leads',__setup.rows);if(__setup.connection)(window.Excel?localStorage.setItem('part-peoplesearch-connection',JSON.stringify(__setup.connection)):fake.props.connection=JSON.stringify(__setup.connection));";
const pages = {
  sheets: () => read("../dist/Sidebar.html").replace("<style>", () => `<script>${read("./fake-google.js")}${setup}</script><script>${read("../dist/Code.gs")}</script><style>`),
  excel: () => read("../../../apps/app/public/excel-addin/panel.html").replace('<script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>', () => `<script>${read("./fake-google.js")}delete window.google;</script><script>${read("./fake-excel.js")}${setup}</script>`),
};
let app = process.argv.includes("--excel") ? "excel" : "sheets";

async function open({ rows, connection = { kind: "key", key: live || "sk_sift_test" }, service }) {
  const page = await browser.newPage({ viewport: { width: 300, height: 760 } });
  const errors = [];
  page.on("pageerror", (e) => errors.push(String(e)));
  page.setDefaultTimeout(15000);
  page.on("dialog", (d) => { errors.push("dialog " + d.message()); d.dismiss(); });
  const html = pages[app]().replace("<script>", () => `<script>window.__setup=${JSON.stringify({ rows, connection }).replace(/</g, "\\u003c")};</script><script>`);
  await page.route("https://sheet.test/", (r) => r.fulfill({ contentType: "text/html", body: html }));
  const calls = [];
  if (service) await page.route("https://peoplesearch.im/**", async (r) => {
    const cors = { "access-control-allow-origin": "*", "access-control-allow-headers": "*", "access-control-expose-headers": "*" };
    const q = r.request();
    if (q.method() === "OPTIONS") return r.fulfill({ status: 204, headers: cors });
    if (q.url().endsWith("/api/v1/packs")) return r.fulfill({ headers: cors, json: { packs: [{ id: "starter", credits: 100, priceUsd: 5 }, { id: "starter19", credits: 500, priceUsd: 19 }], highVolumePack: { id: "agency", credits: 5600, priceUsd: 150 } } });
    const p = q.url().endsWith("/api/mcp") ? q.postDataJSON().params : { name: q.url(), arguments: Object.fromEntries(new URLSearchParams(q.postData() || "")) };
    calls.push(p);
    const a = await service(p.name, p.arguments, calls.length, q);
    if (a.status) return r.fulfill({ status: a.status, headers: { ...cors, ...(a.headers || {}) }, json: a.body || {} });
    return r.fulfill({ headers: cors, json: a.body || { result: { content: [{ type: "text", text: a.text || "" }], structuredContent: a.data, isError: !!a.isError } } });
  });
  await page.goto("https://sheet.test/");
  const shot = async (name) => { if (shots) await page.screenshot({ path: `${shots}/${name}.png`, fullPage: true }); };
  const sheet = (i = 0) => page.evaluate((n) => fake.book.sheets[n]?.rows, i);
  /** The connection as the app keeps it, and what finishes a sign-in there. */
  const excel = app === "excel";
  const kept = () => page.evaluate((x) => (x ? localStorage.getItem("part-peoplesearch-connection") : fake.props.connection) ?? null, excel);
  const signIn = async () => {
    if (!excel) await page.evaluate(() => { window.startConnection = () => "https://sheet.test/none"; let n = 0; window.takeCode = () => (++n < 2 ? null : { code: "c", verifier: "v", redirectUri: "r", clientId: "id" }); });
    await page.click("#connect-go");
    if (!excel) return;
    await page.waitForFunction(() => window.fake.dialog);
    const asked = new URL(await page.evaluate(() => fake.dialog.url));
    assert.equal(asked.origin + asked.pathname, "https://peoplesearch.im/oauth/authorize");
    assert.equal(asked.searchParams.get("redirect_uri"), "https://peoplesearch.im/excel-addin/connected.html");
    assert.match(asked.searchParams.get("code_challenge"), /^[\w-]{43}$/);
    await page.evaluate((m) => fake.dialog.send(m), "code=c&state=" + asked.searchParams.get("state"));
    assert.equal(await page.evaluate(() => fake.dialog.closed), true);
  };
  return { page, errors, calls, shot, sheet, kept, signIn, via: excel ? "excel" : "sheets", client: excel ? "peoplesearch-excel" : "peoplesearch-google-sheets", wide: () => page.evaluate(() => document.documentElement.scrollWidth) };
}
const LIST = [["Full name", "Company", "Location"], ["Ana Cruz", "acme.com", "Lisbon"], ["Bo Li", "beta.io", "Oslo"], ["Ana Cruz", "acme.com", "Lisbon"], ["Cy", "gamma.dev", ""], ["Di Yu", "delta.org", "Rome"]];
const emailRows = (people, balance, stopFrom = 99) => ({ data: { balance, results: people.map((x, i) => i >= stopFrom ? { ...x, state: "stopped" } : x.company_or_domain === "beta.io" ? { ...x, state: "none" } : { ...x, state: "found", email: "a@" + x.company_or_domain, confidence: "Likely", linkedinUrl: "https://www.linkedin.com/in/x" }) } });

const scenarios = {
  async "finds emails, skips what it has, never writes the user's own column"() {
    let balance = 50;
    const t = await open({ rows: LIST, service: (n, a) => n === "check_credits" ? { data: { balance }, text: "Add " + BUY } : (balance -= 4, emailRows(a.people, balance)) });
    await t.page.getByText("4 people to look up").waitFor();
    await t.shot("1-emails-ready");
    await t.page.click("#go");
    await t.page.locator("#finished").waitFor();
    await t.shot("2-emails-done");
    const rows = await t.sheet();
    assert.deepEqual(rows[0], ["Full name", "Company", "Location", "Work email", "Email check", "Matched LinkedIn"]);
    assert.deepEqual(rows[1], ["Ana Cruz", "acme.com", "Lisbon", "a@acme.com", "Likely", "https://www.linkedin.com/in/x"]);
    assert.equal(rows[2][4], "No email found"); assert.equal(rows[3][3], "a@acme.com"); assert.equal(rows[4].length <= 3 || !rows[4][4], true);
    assert.equal(t.calls.find((c) => c.name === "find_work_emails").arguments.people.length, 3, "the repeated person is asked once");
    assert.equal(t.calls.find((c) => c.name === "find_work_emails")._meta["io.modelcontextprotocol/clientInfo"].name, t.client);
    await t.page.click("#again");
    await t.page.getByText("Every person here already has an answer.").waitFor();
    assert.equal(await t.page.locator("#go").isDisabled(), true);
    return t;
  },
  async "runs out, offers the pack that covers the rest, continues"() {
    let balance = 4;
    const t = await open({ rows: [LIST[0], ...Array.from({ length: 60 }, (_, i) => [`Person Nr${i}`, `c${i}.com`, "X"])], service: (n, a) => n === "check_credits" ? { data: { balance }, text: "Add " + BUY } : balance < 2 ? { isError: true, text: "An email found costs 2 credits. " + BUY } : (() => { const k = Math.min(a.people.length, balance / 2); balance -= 2 * k; return emailRows(a.people, balance, k); })() });
    await t.page.getByText("Your 4 credits start the list").waitFor();
    await t.shot("3-short-quote");
    await t.page.click("#go");
    await t.page.locator("#pay").waitFor();
    await t.shot("4-out-of-credits");
    assert.match(await t.page.locator("#pay-link").innerText(), /Get 500 credits for \$19/);
    assert.equal(await t.page.locator("#pay-link").getAttribute("href"), "https://peoplesearch.im/buy?pack=starter19&t=x.y.z&via=" + t.via);
    assert.equal(await t.page.locator("#done-title").innerText(), "2 emails found");
    balance = 500;
    await t.page.click("#resume");
    await t.page.getByRole("heading", { name: "58 emails found" }).waitFor();
    assert.equal((await t.sheet()).filter((r) => r[4] === "Likely").length, 60);
    assert.equal(balance, 500 - 116);
    return t;
  },
  async "asks again for people the service had no room for"() {
    let n = 0;
    const t = await open({ rows: LIST, service: (name, a) => name === "check_credits" ? { data: { balance: 90 } } : emailRows(a.people, 80, n++ ? 99 : 1) });
    await t.page.getByText("4 people to look up").waitFor();
    await t.page.click("#go");
    await t.page.locator("#finished").waitFor();
    assert.match(await t.page.locator("#done-line").innerText(), /^4 people checked\. 1 was not found/);
    assert.deepEqual(t.calls.filter((c) => c.name === "find_work_emails").map((c) => c.arguments.people.length), [3, 2]);
    return t;
  },
  async "keeps answers with their person when rows move"() {
    const t = await open({ rows: LIST, service: async (n, a) => { if (n === "check_credits") return { data: { balance: 9 } }; await t.page.evaluate(() => { const r = fake.book.sheets[0].rows; r.splice(1, 0, ["New Person", "new.com", ""]); r.splice(r.findIndex((x) => x[0] === "Di Yu"), 1); }); return emailRows(a.people, 5); } });
    await t.page.getByText("4 people to look up").waitFor();
    await t.page.click("#go");
    await t.page.locator("#finished").waitFor();
    const rows = await t.sheet();
    assert.equal(rows[1][3] || "", ""); assert.equal(rows[2][3], "a@acme.com");
    assert.match(await t.page.locator("#done-line").innerText(), /1 answer could not be placed/);
    return t;
  },
  async "finds profiles"() {
    const t = await open({ rows: LIST, service: (n, a) => n === "check_credits" ? { data: { balance: 50 } } : { data: { balance: 40, results: a.people.map((x, i) => i ? { ...x, state: "ambiguous" } : { ...x, state: "found", linkedinUrl: "https://www.linkedin.com/in/ana", title: "=HYPERLINK(1)", company: "Acme", location: "Lisbon" }) } } });
    await t.page.getByText("LinkedIn profiles for my list").click();
    await t.page.getByRole("button", { name: "Find profiles" }).and(t.page.locator(":enabled")).click();
    await t.page.locator("#finished").waitFor();
    const rows = await t.sheet();
    assert.deepEqual(rows[1], ["Ana Cruz", "acme.com", "Lisbon", "https://www.linkedin.com/in/ana", "Found", "=HYPERLINK(1)", "Acme", "Lisbon"]);
    assert.equal(rows[1][2], "Lisbon");
    return t;
  },
  async "adds new people in a new tab after showing how many match"() {
    const t = await open({ rows: LIST, service: (n, a) => n === "check_credits" ? { data: { balance: 50 }, text: BUY } : n === "people_search" ? { data: { total: 194 } } : { data: { balance: 10, profiles: Array.from({ length: a.count }, (_, i) => ({ id: i, profile: { name: "P " + i, title: "CMO", company: "Acme", location: "Berlin", linkedinUrl: "u", email: i % 2 ? "p@a.co" : null, emailStatus: i % 2 ? "found" : "not_found", emailCertainty: "ultra_sure" } })) } } });
    await t.page.getByText("New people from a description").click();
    await t.page.fill("#who", "Marketing directors at software companies in Berlin");
    await t.page.click("#go");
    await t.page.getByText("194 people match").waitFor();
    await t.shot("5-people-quote");
    await t.page.click("#go");
    await t.page.locator("#finished").waitFor();
    await t.shot("6-people-done");
    const rows = await t.sheet(1);
    assert.equal(rows.length, 26); assert.equal(rows[0].length, 8); assert.equal(rows[2][6], "p@a.co");
    return t;
  },
  async "connects an account in one click and renews its token"() {
    let tokens = 0;
    const t = await open({ rows: LIST, connection: null, service: (n, a, i, q) => {
      if (/oauth\/token/.test(n)) { tokens++; return { body: { access_token: "at" + tokens, refresh_token: "rt" + tokens, expires_in: tokens === 1 ? 30 : 3600 } }; }
      return q.headers().authorization === "Bearer at2" ? { data: { balance: 10 } } : { status: 401 };
    } });
    await t.page.locator("#connect").waitFor();
    await t.shot("7-connect");
    await t.signIn();
    await t.page.getByText("4 people to look up").waitFor();
    assert.equal(tokens, 2);
    assert.equal(JSON.parse(await t.kept()).refresh, "rt2");
    await t.page.click("#disconnect");
    await t.page.locator("#connect").waitFor();
    assert.equal(await t.kept(), null);
    return t;
  },
  async "says so when the service is away, and when a key is refused"() {
    const t = await open({ rows: LIST, service: (n) => n === "check_credits" ? { data: { balance: 9 } } : { isError: true, text: "The people-data service is temporarily unavailable. Please try again shortly." } });
    await t.page.getByText("4 people to look up").waitFor();
    await t.page.click("#go");
    await t.page.locator("#finished").waitFor();
    assert.match(await t.page.locator("#done-line").innerText(), /temporarily unavailable\. 4 people are left/);
    const k = await open({ rows: LIST, service: () => ({ status: 401 }) });
    await k.page.locator("#connect").waitFor();
    assert.deepEqual(k.errors, []);
    return t;
  },
};
if (live) {
  const t = await open({ rows: JSON.parse(process.env.ROWS) });
  await t.page.locator("#go:enabled").waitFor({ timeout: 30000 });
  await t.shot("live-1");
  await t.page.click("#go");
  await t.page.locator("#finished").waitFor({ timeout: 90000 });
  await t.shot("live-2");
  console.log(await t.page.locator("#balance").innerText(), "|", await t.page.locator("#done-title").innerText(), "|", await t.page.locator("#done-line").innerText());
  console.log((await t.sheet()).map((r) => r.join(" ; ").replace(/([\w.]{2})[\w.]*@/g, "$1***@")).join("\n"));
  assert.deepEqual(t.errors, []);
} else {
  let bad = 0;
  for (app of ["sheets", "excel"]) {
    const here = app;
    await Promise.all(Object.entries(scenarios).map(async ([name, run]) => {
      try { const t = await run(); assert.deepEqual(t.errors, []); assert.ok((await t.wide()) <= 300, "wider than the panel"); console.log(`ok  ${here}: ${name}`); }
      catch (e) { bad++; for (const p of browser.contexts().flatMap((c) => c.pages())) { const said = await p.locator("#work-error:visible, #connect-error:visible").allInnerTexts().catch(() => []); if (said.length) console.log("    the panel says: " + said); } console.log(`BAD ${here}: ${name}\n    ` + String(e.stack || e).slice(0, 700)); }
    }));
  }
  process.exitCode = bad ? 1 : 0;
}
await browser.close();
