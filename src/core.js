/**
 * What the side panel decides, with no page and no spreadsheet in it, so test/core.test.mjs can run it as it ships.
 *
 * A JOB is one kind of run over the rows of a sheet: which cells make a person, which PeopleSearch.im list tool answers
 * for them, what a found answer costs, and what goes back into the sheet. The tools and their prices are the live
 * service's own (https://peoplesearch.im/api/mcp, tools/list); a person who is not found costs nothing.
 */
var PeopleCore = (function () {
  /** Rows per call. The service takes 25; eight are looked up at once, so eight answer in one round and the sheet fills
   *  while the user watches. */
  var BATCH = 8;
  var PROFILE_URL = /linkedin\.com\/in\//i;
  var WEBSITE = /^(https?:\/\/)?([a-z0-9-]+\.)+[a-z]{2,}(\/\S*)?$/i;

  var JOBS = {
    emails: {
      tool: 'find_work_emails',
      noun: ['email', 'emails'],
      headings: ['Work email', 'Email check', 'Matched LinkedIn'],
      creditsByName: 2,
      creditsByUrl: 3
    },
    profiles: {
      tool: 'find_linkedin_profiles',
      noun: ['profile', 'profiles'],
      headings: ['LinkedIn profile', 'Profile check', 'Current title', 'Current company', 'Location'],
      creditsByName: 2,
      creditsByUrl: 2
    }
  };
  var PEOPLE_HEADINGS = ['Name', 'Title', 'Company', 'Location', 'LinkedIn profile', 'Company website'];
  /** Checks that mean "no answer yet": such a row is looked up again on the next run. Any other check is final. */
  var OPEN_CHECKS = ['', 'Not looked up yet', 'Could not be checked'];

  function has(re, cells) { return cells.filter(function (c) { return re.test(c); }).length; }

  /** The first guess for each field, which the user sees and can change: by what the cells hold (a LinkedIn address, a
   *  website) and by a heading that is exactly one of the usual words. No match leaves the field open. */
  function guessColumns(columns, hasHeader) {
    var words = {
      first: ['first name', 'firstname', 'given name', 'first'],
      last: ['last name', 'lastname', 'surname', 'family name', 'last'],
      name: ['name', 'full name', 'fullname', 'person', 'contact', 'contact name'],
      company: ['website', 'company website', 'domain', 'company domain', 'company', 'company name', 'organization', 'organisation', 'employer', 'account'],
      url: ['linkedin', 'linkedin url', 'linkedin profile', 'linkedin profile url', 'profile url']
    };
    var picked = { name: 0, last: 0, company: 0, url: 0 };
    var body = function (c) { return c.cells.slice(hasHeader ? 1 : 0).filter(Boolean); };
    var byHeading = function (list) {
      if (!hasHeader) return 0;
      for (var i = 0; i < list.length; i++) {
        for (var j = 0; j < columns.length; j++) if (columns[j].cells[0].toLowerCase() === list[i]) return columns[j].index;
      }
      return 0;
    };
    columns.forEach(function (c) {
      var cells = body(c);
      if (!cells.length) return;
      if (!picked.url && has(PROFILE_URL, cells) * 2 >= cells.length) picked.url = c.index;
      else if (!picked.company && has(WEBSITE, cells) * 2 > cells.length && !has(PROFILE_URL, cells)) picked.company = c.index;
    });
    var first = byHeading(words.first);
    var last = byHeading(words.last);
    if (first && last) { picked.name = first; picked.last = last; }
    else picked.name = byHeading(words.name) || first;
    picked.url = picked.url || byHeading(words.url);
    picked.company = picked.company || byHeading(words.company);
    return picked;
  }

  /** Where this job's own answer columns stand in the sheet: its headings, side by side and in order, or 0. Side by side,
   *  because a single heading such as "Location" may be a column of the user's own, which a run never writes to. */
  function answerBlock(columns, headings) {
    var at = {};
    columns.forEach(function (c) { at[c.index] = c.cells[0]; });
    for (var i = 0; i < columns.length; i++) {
      var start = columns[i].index;
      if (headings.every(function (h, k) { return at[start + k] === h; })) return start;
    }
    return 0;
  }

  /** One row's cells as the person the tool takes, or null when the row cannot be looked up. `fields` names the cells. */
  function personOf(job, fields, cells) {
    var at = {};
    fields.forEach(function (f, i) { at[f] = cells[i] || ''; });
    if (job === 'emails' && at.url && PROFILE_URL.test(at.url)) return { linkedin_url: at.url };
    if (!at.name) return null;
    if (!at.last && !/\s/.test(at.name)) return null;
    if (job === 'emails' && !at.company) return null;
    var person = { first_name: at.name };
    if (at.last) person.last_name = at.last;
    if (at.company) person.company_or_domain = at.company;
    return person;
  }

  function maxCredits(job, person) { return person.linkedin_url ? JOBS[job].creditsByUrl : JOBS[job].creditsByName; }

  /** What one answer of the service puts in the sheet, and whether the row is finished. */
  function answerOf(job, result) {
    var state = result ? result.state : 'error';
    var open = state === 'stopped' || state === 'error';
    var check = state === 'stopped' ? 'Not looked up yet' : state === 'error' ? 'Could not be checked' : '';
    if (job === 'emails') {
      if (state === 'found') return { found: true, open: false, values: [result.email, result.confidence || 'Verified', result.linkedinUrl || ''] };
      if (state === 'unconfirmed') return { found: false, open: false, values: ['', 'No email of this person found', ''] };
      return { found: false, open: open, values: ['', check || (state === 'skipped' ? 'Name or company missing' : 'No email found'), ''] };
    }
    if (state === 'found') return { found: true, open: false, values: [result.linkedinUrl || '', 'Found', result.title || '', result.company || '', result.location || ''] };
    var why = state === 'ambiguous' ? 'Several people share this name: add their company' : state === 'skipped' ? 'Last name missing' : 'No profile found';
    return { found: false, open: open, values: ['', check || why, '', '', ''] };
  }

  /** The rows a run still has to do: a person who can be looked up, whose answer is not in the sheet yet. */
  function plan(job, fields, rows, checkAt) {
    var todo = [];
    var done = 0;
    var unreadable = 0;
    rows.forEach(function (r) {
      var key = r.cells.slice(0, fields.length);
      var check = checkAt === null ? '' : r.cells[checkAt] || '';
      if (key.join('') === '') return;
      var person = personOf(job, fields, key);
      if (!person) { unreadable++; return; }
      if (OPEN_CHECKS.indexOf(check) < 0) { done++; return; }
      todo.push({ row: r.row, key: key, person: person });
    });
    return { todo: todo, done: done, unreadable: unreadable, credits: todo.reduce(function (n, t) { return n + maxCredits(job, t.person); }, 0) };
  }

  function batches(list, size) {
    var out = [];
    for (var i = 0; i < list.length; i += size) out.push(list.slice(i, i + size));
    return out;
  }

  /** The smallest pack that covers what is missing, else the largest. */
  function packFor(packs, missing) {
    var sorted = packs.slice().sort(function (a, b) { return a.credits - b.credits; });
    for (var i = 0; i < sorted.length; i++) if (sorted[i].credits >= missing) return sorted[i];
    return sorted[sorted.length - 1] || null;
  }

  /** The payment link an answer carries for this account (it opens payment with no sign-in), for the given pack, marked
   *  with the spreadsheet app it is shown in. */
  function buyLink(text, packId, via) {
    var m = /https:\/\/peoplesearch\.im\/buy\?[^\s"<>]+/.exec(text || '');
    if (!m) return null;
    var url = m[0].replace(/[.,)]+$/, '');
    if (packId) url = /([?&])pack=[^&]*/.test(url) ? url.replace(/([?&])pack=[^&]*/, '$1pack=' + packId) : url + '&pack=' + packId;
    return via ? url.replace(/([?&])via=[^&]*/, '$1via=' + via) : url;
  }

  function peopleRows(profiles, withEmails) {
    return profiles.map(function (p) {
      var q = p.profile || {};
      var row = [q.name || '', q.title || '', q.company || '', q.location || '', q.linkedinUrl || '', q.companyWebsite || ''];
      if (withEmails) {
        var ok = q.emailStatus === 'found' && !!q.email;
        row.push(ok ? q.email : '', ok ? (/probable/i.test(q.emailCertainty || '') ? 'Likely' : 'Verified') : 'No email found');
      }
      return row;
    });
  }

  function count(n, words) { return n.toLocaleString('en-US') + ' ' + (n === 1 ? words[0] : words[1]); }

  return {
    BATCH: BATCH, JOBS: JOBS, PEOPLE_HEADINGS: PEOPLE_HEADINGS, guessColumns: guessColumns, answerBlock: answerBlock, personOf: personOf, maxCredits: maxCredits,
    answerOf: answerOf, plan: plan, batches: batches, packFor: packFor, buyLink: buyLink, peopleRows: peopleRows, count: count
  };
})();
if (typeof module !== 'undefined') module.exports = PeopleCore;
