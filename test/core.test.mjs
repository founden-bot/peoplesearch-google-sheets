import { test } from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { readFileSync } from "node:fs";
const m = { exports: {} };
new Function("module", readFileSync(new URL("../src/core.js", import.meta.url), "utf8"))(m);
const C = m.exports;
const col = (index, ...cells) => ({ index, letter: String.fromCharCode(64 + index), cells });

test("guesses columns by what cells hold and by exact headings", () => {
  const g = C.guessColumns([col(1, "First Name", "Ana"), col(2, "Last Name", "Cruz"), col(3, "Web", "acme.com"), col(4, "Li", "https://www.linkedin.com/in/ana")], true);
  assert.deepEqual(g, { name: 1, last: 2, company: 3, url: 4 });
  assert.deepEqual(C.guessColumns([col(1, "Naam", "Ana Cruz"), col(2, "Bedrijf", "Acme")], true), { name: 0, last: 0, company: 0, url: 0 });
  assert.equal(C.guessColumns([col(1, "Name", "Ana Cruz"), col(2, "Company", "Acme")], true).company, 2);
});
test("a person needs a whole name and, for an email, a company or a profile", () => {
  assert.deepEqual(C.personOf("emails", ["name", "company"], ["Ana Cruz", "acme.com"]), { first_name: "Ana Cruz", company_or_domain: "acme.com" });
  assert.equal(C.personOf("emails", ["name", "company"], ["Ana", "acme.com"]), null);
  assert.equal(C.personOf("emails", ["name", "company"], ["Ana Cruz", ""]), null);
  assert.deepEqual(C.personOf("emails", ["name", "url"], ["Ana", "https://linkedin.com/in/ana"]), { linkedin_url: "https://linkedin.com/in/ana" });
  assert.deepEqual(C.personOf("profiles", ["name"], ["Ana Cruz"]), { first_name: "Ana Cruz" });
});
test("a row with a final answer is skipped, an open one is asked again", () => {
  const rows = [["Ana Cruz", "a.com", "Verified"], ["Bo Li", "b.com", "No email found"], ["Cy Oz", "c.com", ""], ["Di Yu", "d.com", "Could not be checked"], ["", "", ""], ["Eve", "e.com", ""]].map((cells, i) => ({ row: i + 2, cells }));
  const p = C.plan("emails", ["name", "company"], rows, 2);
  assert.deepEqual(p.todo.map((t) => t.row), [4, 5]);
  assert.equal(p.done, 2); assert.equal(p.unreadable, 1); assert.equal(p.credits, 4);
});
test("answers land in as many cells as the job has headings", () => {
  for (const job of ["emails", "profiles"]) for (const state of ["found", "unconfirmed", "none", "ambiguous", "stopped", "error", "skipped"]) {
    const a = C.answerOf(job, { state, email: "a@b.co", confidence: "Likely", linkedinUrl: "u" });
    assert.equal(a.values.length, C.JOBS[job].headings.length, `${job} ${state}`);
    assert.equal(a.open, state === "stopped" || state === "error");
    assert.equal(a.found, state === "found");
  }
  assert.equal(C.answerOf("emails", { state: "unconfirmed", email: "x@y.z" }).values[0], "");
});
test("our answer columns are only the whole block, never one heading of the user's", () => {
  const h = C.JOBS.profiles.headings;
  const cols = [col(1, "Name"), col(2, "Location"), ...h.map((x, i) => col(3 + i, x))];
  assert.equal(C.answerBlock(cols, h), 3);
  assert.equal(C.answerBlock(cols.slice(0, 4), h), 0);
});
test("the pack covers what is missing and the payment link carries it", () => {
  const packs = [{ id: "scale", credits: 1800 }, { id: "starter", credits: 100 }, { id: "starter19", credits: 500 }];
  assert.equal(C.packFor(packs, 101).id, "starter19"); assert.equal(C.packFor(packs, 9000).id, "scale"); assert.equal(C.packFor([], 5), null);
  assert.equal(C.buyLink("give this link: https://peoplesearch.im/buy?pack=starter19&t=a.b.c-_&via=chat Then", "scale", "sheets"), "https://peoplesearch.im/buy?pack=scale&t=a.b.c-_&via=sheets");
  assert.equal(C.buyLink("see https://peoplesearch.im/pricing"), null);
});
