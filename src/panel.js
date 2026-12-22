/**
 * The side panel: connect, choose, see the cost, run, pay when the credits end, continue.
 *
 * THE SHEET IS THE RECORD. Nothing about a run is kept anywhere else: which rows are finished is read from the answer
 * columns, so a run that was stopped, ran out of credits or lost its tab continues by reading the sheet again, and no
 * row that has its answer is looked up or charged twice.
 */
(function () {
  var SITE = 'https://peoplesearch.im';
  var CLIENT = { name: 'peoplesearch-google-sheets', version: '1.0.0' };
  var Core = PeopleCore;
  var $ = function (id) { return document.getElementById(id); };
  var state = { connection: null, balance: null, sheet: null, plan: null, packs: [], buyText: '', matches: null, stop: false, readAt: 0, screen: 'loading', outColumns: null };

  function show(screen) {
    state.screen = screen;
    ['loading', 'connect', 'work', 'running', 'finished'].forEach(function (id) { $(id).hidden = id !== screen; });
    $('footer').hidden = screen === 'loading' || screen === 'running' || screen === 'connect';
  }
  function setBalance(n) {
    if (typeof n !== 'number') return;
    state.balance = n;
    $('balance').textContent = Core.count(n, ['credit', 'credits']);
  }
  function kind() { return document.querySelector('input[name=kind]:checked').value; }
  function wait(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  function fail(message) { $('work-error').textContent = message; $('work-error').hidden = !message; }

  /* ------------------------------------------------------------ the service */

  function Stopped(message, reason) { this.message = message; this.reason = reason; }

  async function renew() {
    var c = state.connection;
    var held = await Host.getConnection();
    // Another panel of this user may have renewed it already: a used refresh token is refused, the kept one is not.
    if (held && held.refresh && held.refresh !== c.refresh) { state.connection = held; if (held.expiresAt > Date.now() + 60000) return; c = held; }
    await tokens({ grant_type: 'refresh_token', refresh_token: c.refresh, client_id: c.clientId });
  }

  async function tokens(fields) {
    var response = await fetch(SITE + '/api/oauth/token', { method: 'POST', body: new URLSearchParams(fields) });
    var body = await response.json().catch(function () { return {}; });
    if (!response.ok || !body.access_token) throw new Stopped('Please connect PeopleSearch.im again.', response.status >= 500 ? 'service' : 'signed_out');
    state.connection = { kind: 'account', access: body.access_token, refresh: body.refresh_token || fields.refresh_token, expiresAt: Date.now() + (body.expires_in || 3600) * 1000, clientId: fields.client_id };
    await Host.saveConnection(state.connection);
  }

  /** One call of a PeopleSearch.im tool. Answers { data, text, refused }; throws Stopped when nothing can answer. */
  async function tool(name, args) {
    var renewed = false;
    for (var attempt = 0; ; attempt++) {
      if (state.connection.kind === 'account' && state.connection.expiresAt < Date.now() + 60000) await renew();
      var response = null;
      try {
        response = await fetch(SITE + '/api/mcp', {
          method: 'POST',
          headers: { 'Authorization': 'Bearer ' + (state.connection.key || state.connection.access), 'Content-Type': 'application/json', 'Accept': 'application/json, text/event-stream' },
          body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name: name, arguments: args, _meta: { 'io.modelcontextprotocol/clientInfo': CLIENT } } })
        });
      } catch (e) { response = null; }
      if (response && response.status === 401) {
        if (state.connection.kind === 'account' && !renewed) { renewed = true; await renew(); continue; }
        throw new Stopped(state.connection.kind === 'key' ? 'This API key no longer works. Connect again.' : 'Please connect PeopleSearch.im again.', 'signed_out');
      }
      var busy = !response || response.status === 429 || response.status >= 500;
      if (busy && attempt < 3) { await wait(Math.min(30, Number(response && response.headers.get('Retry-After')) || 3 * (attempt + 1)) * 1000); continue; }
      if (busy) throw new Stopped('PeopleSearch.im could not be reached. Nothing more was charged. Try again in a minute.', 'service');
      var body = await response.json().catch(function () { return null; });
      if (!body || !body.result) throw new Stopped('PeopleSearch.im gave no answer. Nothing was charged. Try again in a minute.', 'service');
      var text = (body.result.content && body.result.content[0] && body.result.content[0].text) || '';
      var data = body.result.structuredContent || null;
      if (data) setBalance(data.balance);
      if (Core.buyLink(text)) state.buyText = text;
      return { data: data, text: text, refused: !!body.result.isError };
    }
  }

  async function readBalance() { await tool('check_credits', {}); }

  /** What a refusal says to a person: the service writes them for AI assistants, so only a plain first sentence passes. */
  function refusal(text) {
    var first = (/^[^.]*\./.exec(text || '') || [''])[0];
    return first && first.length < 200 && !/_|\buser\b/.test(first) ? first : 'This could not be answered just now. Nothing was charged. Try again in a minute.';
  }

  /* ------------------------------------------------------------ connecting */

  async function enter() {
    show('loading');
    try {
      await readBalance();
    } catch (e) {
      if (e.reason === 'signed_out') { state.connection = null; await Host.clearConnection(); show('connect'); return; }
      show('work'); fail(e.message || String(e)); return;
    }
    fetch(SITE + '/api/v1/packs').then(function (r) { return r.json(); }).then(function (p) { state.packs = (p.packs || []).concat(p.highVolumePack || []); quote(); }).catch(function () {});
    show('work');
    await readSheet();
  }

  var waiting = 0;
  async function connect() {
    var mine = ++waiting;
    // Opened inside the click, so the browser lets it through; its address follows.
    var tab = window.open('about:blank', '_blank');
    $('connect-wait').hidden = false;
    var url = await Host.startConnection();
    if (tab) { try { tab.opener = null; } catch (e) { /* stays */ } tab.location.href = url; } else window.open(url, '_blank');
    for (var i = 0; i < 400 && mine === waiting && !state.connection; i++) {
      await wait(i < 60 ? 1500 : 3000);
      var got = await Host.takeCode().catch(function () { return null; });
      if (got && mine === waiting) {
        await tokens({ grant_type: 'authorization_code', code: got.code, code_verifier: got.verifier, redirect_uri: got.redirectUri, client_id: got.clientId });
        $('connect-wait').hidden = true;
        await enter();
        return;
      }
    }
  }

  /* ------------------------------------------------------------ choosing */

  function fill(select, columns, chosen, none) {
    var hasHeader = $('has-header').checked;
    select.textContent = '';
    if (none) select.add(new Option(none, '0'));
    columns.forEach(function (c) {
      var name = hasHeader && c.cells[0] ? c.cells[0] : 'Column ' + c.letter + (c.cells[0] ? ' (' + c.cells[0] + ')' : '');
      select.add(new Option(name.slice(0, 60), String(c.index)));
    });
    select.value = String(chosen || 0);
    if (select.selectedIndex < 0) select.selectedIndex = 0;
  }

  async function readSheet(keep) {
    state.readAt = Date.now();
    var before = state.sheet;
    var sheet = await Host.readSheet();
    var same = keep && before && before.id === sheet.id && JSON.stringify(before.columns) === JSON.stringify(sheet.columns);
    state.sheet = sheet;
    var n = sheet.selection ? sheet.selection.to - Math.max(sheet.selection.from, $('has-header').checked ? 2 : 1) + 1 : 0;
    $('rows').options[1].textContent = n > 0 ? 'Selected rows (' + n.toLocaleString('en-US') + ')' : 'Selected rows';
    if (!same) {
      var guess = Core.guessColumns(sheet.columns, $('has-header').checked);
      fill($('f-name'), sheet.columns, guess.name, 'Choose a column');
      fill($('f-last'), sheet.columns, guess.last, 'It is in the name');
      fill($('f-company'), sheet.columns, guess.company, 'Choose a column');
      fill($('f-url'), sheet.columns, guess.url, 'No such column');
    }
    await quote();
  }

  /** The cells a run reads for each person, in order: [field, column]. */
  function chosen() {
    var list = [['name', 'f-name'], ['last', 'f-last'], ['company', 'f-company']];
    if (kind() === 'emails') list.push(['url', 'f-url']);
    return list.map(function (f) { return [f[0], Number($(f[1]).value)]; }).filter(function (f) { return f[1] > 0; });
  }

  var asked = 0;
  async function quote() {
    var turn = ++asked;
    var job = kind();
    var people = job === 'people';
    $('list-fields').hidden = people;
    $('people-fields').hidden = !people;
    $('url-field').hidden = job !== 'emails';
    $('company-label').textContent = job === 'emails' ? 'Company or website' : 'Company or website (makes the match surer)';
    fail('');
    if (people) return quotePeople();
    var go = $('go');
    go.textContent = job === 'emails' ? 'Find emails' : 'Find profiles';
    go.disabled = true;
    state.plan = null;
    var fields = chosen();
    var names = fields.map(function (f) { return f[0]; });
    if (!state.sheet || !state.sheet.lastRow) return say('This tab is empty. Open the tab that holds your list.');
    if (job === 'emails' && names.indexOf('url') < 0 && (names.indexOf('name') < 0 || names.indexOf('company') < 0)) return say('Choose the columns that hold the name and the company, or a LinkedIn profile.');
    if (job === 'profiles' && names.indexOf('name') < 0) return say('Choose the column that holds the name.');
    var hasHeader = $('has-header').checked;
    var from = hasHeader ? 2 : 1;
    var to = state.sheet.lastRow;
    if ($('rows').value === 'selected' && state.sheet.selection) { from = Math.max(from, state.sheet.selection.from); to = Math.min(to, state.sheet.selection.to); }
    say('Counting your list...');
    var block = hasHeader ? Core.answerBlock(state.sheet.columns, Core.JOBS[job].headings) : state.outColumns && state.outColumns.job === job && state.outColumns.sheetId === state.sheet.id ? state.outColumns.columns[0] : 0;
    var columns = fields.map(function (f) { return f[1]; });
    var rows = to < from ? [] : await Host.readRows({ sheetId: state.sheet.id, columns: block ? columns.concat(block + 1) : columns, from: from, to: to });
    if (turn !== asked) return;
    var plan = Core.plan(job, names, rows, block ? columns.length : null);
    plan.job = job; plan.columns = columns; plan.hasHeader = hasHeader; plan.sheetId = state.sheet.id;
    state.plan = plan;
    var lines = [];
    if (plan.todo.length) {
      lines.push('<b>' + Core.count(plan.todo.length, ['person', 'people']) + '</b> to look up. Up to ' + Core.count(plan.credits, ['credit', 'credits']) + ', only for ' + Core.JOBS[job].noun[1] + ' that are found.');
      if (state.balance !== null && state.balance < plan.credits) lines.push('Your ' + Core.count(state.balance, ['credit', 'credits']) + ' start the list. ' + payLink(plan.credits - state.balance));
    } else lines.push(plan.done ? 'Every person here already has an answer.' : 'No person to look up in these rows.');
    if (plan.done && plan.todo.length) lines.push(Core.count(plan.done, ['person already has an answer and is', 'people already have an answer and are']) + ' skipped.');
    if (plan.unreadable) lines.push(Core.count(plan.unreadable, ['row has', 'rows have']) + ' no full name' + (job === 'emails' ? ' or no company' : '') + ' and will be skipped.');
    say(lines.join('<br>'));
    go.disabled = !plan.todo.length;
  }

  function say(html) { $('quote').innerHTML = html; }

  function quotePeople() {
    var go = $('go');
    var who = $('who').value.trim();
    var many = Number($('many').value);
    var withEmails = $('with-emails').checked;
    var fresh = state.matches && state.matches.who === who;
    go.disabled = !who;
    if (!fresh) { go.textContent = 'See how many match'; say('Describe them in your own words: a role, a kind of company, a place. Searching is free.'); return; }
    var n = Math.min(many, state.matches.total);
    if (!n) { go.disabled = true; go.textContent = 'See how many match'; say('Nobody matches that description. Try fewer details.'); return; }
    var most = n * (withEmails ? 2 : 1);
    go.textContent = 'Add ' + Core.count(n, ['person', 'people']) + ' to a new tab';
    say('<b>' + Core.count(state.matches.total, ['person matches', 'people match']) + '.</b> ' + Core.count(n, ['person', 'people']) + ': up to ' + Core.count(most, ['credit', 'credits']) + (withEmails ? ', less for emails that are not found.' : '.') +
      (state.balance !== null && state.balance < most ? '<br>You have ' + Core.count(state.balance, ['credit', 'credits']) + '. ' + payLink(most - state.balance) : ''));
  }

  function offer(missing) {
    var pack = Core.packFor(state.packs, missing);
    return { pack: pack, url: Core.buyLink(state.buyText, pack && pack.id) || SITE + '/pricing', label: pack ? 'Get ' + pack.credits.toLocaleString('en-US') + ' credits for $' + pack.priceUsd : 'Add credits' };
  }
  function payLink(missing) {
    var o = offer(missing);
    return '<a href="' + o.url.replace(/"/g, '%22') + '">' + o.label + '</a>';
  }

  /* ------------------------------------------------------------ running */

  async function runList() {
    var plan = state.plan;
    var job = Core.JOBS[plan.job];
    var total = plan.todo.length;
    var tally = { checked: 0, found: 0, lost: 0 };
    var known = {};
    state.stop = false;
    $('stop').disabled = false;
    $('run-title').textContent = plan.job === 'emails' ? 'Finding work emails' : 'Finding LinkedIn profiles';
    progress();
    show('running');
    function progress() {
      $('run-bar').style.width = Math.round(100 * tally.checked / total) + '%';
      $('run-line').textContent = tally.checked.toLocaleString('en-US') + ' of ' + Core.count(total, ['person', 'people']) + ' checked, ' + Core.count(tally.found, job.noun) + ' found.';
    }
    var end = { reason: 'done' };
    try {
      var columns = await Host.answerColumns({ sheetId: plan.sheetId, headings: job.headings, hasHeader: plan.hasHeader });
      state.outColumns = { job: plan.job, sheetId: plan.sheetId, columns: columns };
      var parts = Core.batches(plan.todo, Core.BATCH);
      for (var i = 0; i < parts.length && end.reason === 'done'; i++) {
        if (state.stop) { end = { reason: 'stopped' }; break; }
        var part = parts[i];
        // A person listed twice is looked up, and paid for, once.
        var ask = [];
        part.forEach(function (t) { var k = JSON.stringify(t.person); if (!known[k] && ask.indexOf(k) < 0) ask.push(k); });
        for (var round = 0; ask.length && end.reason === 'done'; round++) {
          if (round) await wait(5000 * round);
          var answer = await tool(job.tool, { people: ask.map(function (k) { return JSON.parse(k); }) });
          if (answer.refused || !answer.data) {
            end = Core.buyLink(answer.text) ? { reason: 'credits' } : { reason: 'service', message: refusal(answer.text) };
            break;
          }
          var again = [];
          answer.data.results.forEach(function (r, n) {
            known[ask[n]] = Core.answerOf(plan.job, r);
            if (r.state === 'stopped') again.push(ask[n]);
          });
          // Not looked up: for lack of credits, or because the service was full for a moment, which a short wait mends.
          if (again.length && state.balance !== null && state.balance < job.creditsByUrl) end = { reason: 'credits' };
          else if (again.length && round === 2) end = { reason: 'service', message: 'PeopleSearch.im is busy right now.' };
          ask = again;
        }
        var answers = part.map(function (t) { return { row: t.row, key: t.key, result: known[JSON.stringify(t.person)] }; }).filter(function (a) { return a.result && !a.result.open; });
        if (answers.length) {
          var wrote = await Host.writeAnswers({ sheetId: plan.sheetId, hasHeader: plan.hasHeader, keyColumns: plan.columns, columns: columns, answers: answers.map(function (a) { return { row: a.row, key: a.key, values: a.result.values }; }) });
          tally.lost += wrote.lost;
        }
        tally.checked += answers.length;
        tally.found += answers.filter(function (a) { return a.result.found; }).length;
        progress();
      }
    } catch (e) {
      end = { reason: e.reason || 'sheet', message: e.message || String(e) };
    }
    finish(end, tally, plan, job);
  }

  function finish(end, tally, plan, job) {
    var left = plan.todo.length - tally.checked;
    if (end.reason === 'signed_out') { state.connection = null; Host.clearConnection(); show('connect'); return; }
    var none = tally.checked - tally.found;
    var lines = [Core.count(tally.checked, ['person', 'people']) + ' checked.' + (none ? ' ' + Core.count(none, ['was', 'were']) + ' not found and cost nothing.' : '')];
    if (tally.lost) lines.push(Core.count(tally.lost, ['answer', 'answers']) + ' could not be placed, because the row changed during the run.');
    var unpaid = end.reason === 'credits';
    if (unpaid) lines.push(Core.count(left, ['person is', 'people are']) + ' left. Add credits and the list continues where it stopped.');
    else if (left > 0) lines.push((end.message ? end.message + ' ' : '') + Core.count(left, ['person is', 'people are']) + ' left.');
    $('done-title').textContent = unpaid && !tally.found ? 'Your credits are used up' : Core.count(tally.found, job.noun) + ' found';
    $('done-line').textContent = lines.join(' ');
    showPay(unpaid ? Math.max(1, left * job.creditsByName - Math.max(0, state.balance || 0)) : 0);
    $('again').textContent = left > 0 && !unpaid ? 'Continue the list' : 'Find more';
    $('after').hidden = unpaid;
    show('finished');
  }

  async function showPay(missing) {
    $('pay').hidden = !missing;
    if (!missing) return;
    var set = function () {
      var o = offer(missing);
      $('pay-link').href = o.url; $('pay-link').textContent = o.label;
      $('pay-other').href = Core.buyLink(state.buyText) || SITE + '/pricing';
    };
    set();
    if (!Core.buyLink(state.buyText)) { try { await readBalance(); } catch (e) { /* the pricing page stands */ } set(); }
  }

  async function runPeople() {
    var who = $('who').value.trim();
    var go = $('go');
    go.disabled = true;
    fail('');
    try {
      if (!state.matches || state.matches.who !== who) {
        go.textContent = 'Searching...';
        var search = await tool('people_search', { query: who });
        if (search.refused || !search.data) {
          if (Core.buyLink(search.text)) { fail('The free searches for today are used up. Any credit pack lifts that limit.'); say(payLink(1)); go.textContent = 'See how many match'; go.disabled = false; return; }
          throw new Stopped(refusal(search.text), 'service');
        }
        state.matches = { who: who, total: search.data.total || 0 };
        quotePeople();
        return;
      }
      var withEmails = $('with-emails').checked;
      var many = Math.min(Number($('many').value), state.matches.total);
      $('run-title').textContent = 'Adding people to a new tab';
      $('run-bar').style.width = '35%';
      $('run-line').textContent = withEmails ? 'Looking up profiles and work emails. This takes up to a minute.' : 'Looking up profiles.';
      $('stop').hidden = true;
      show('running');
      var got = await tool('find_people', { query: who, count: many, include_email: withEmails });
      $('stop').hidden = false;
      if (got.refused || !got.data) {
        if (!Core.buyLink(got.text)) throw new Stopped(refusal(got.text), 'service');
        $('done-title').textContent = 'This needs more credits';
        $('done-line').textContent = Core.count(many, ['person', 'people']) + (withEmails ? ' with their emails' : '') + ' cost up to ' + Core.count(many * (withEmails ? 2 : 1), ['credit', 'credits']) + '. You have ' + Core.count(state.balance || 0, ['credit', 'credits']) + '. You can also ask for fewer people.';
        showPay(Math.max(1, many * (withEmails ? 2 : 1) - (state.balance || 0)));
        $('again').textContent = 'Ask for fewer';
        $('after').hidden = false;
        show('finished');
        return;
      }
      var headings = Core.PEOPLE_HEADINGS.concat(withEmails ? ['Work email', 'Email check'] : []);
      var rows = Core.peopleRows(got.data.profiles || [], withEmails);
      var tab = await Host.addTab({ name: who, headings: headings, rows: rows });
      var emails = withEmails ? rows.filter(function (r) { return r[6]; }).length : 0;
      $('done-title').textContent = Core.count(rows.length, ['person', 'people']) + ' added';
      $('done-line').textContent = 'They are in the new tab "' + tab.name + '".' + (withEmails ? ' ' + Core.count(emails, ['work email', 'work emails']) + ' found.' : '');
      showPay(0);
      $('again').textContent = 'Find more';
      $('after').hidden = false;
      show('finished');
    } catch (e) {
      $('stop').hidden = false;
      if (e.reason === 'signed_out') { state.connection = null; await Host.clearConnection(); show('connect'); return; }
      show('work'); quotePeople(); fail(e.message || String(e));
    }
  }

  async function back() {
    show('work');
    try { await readBalance(); } catch (e) { /* the last balance stands */ }
    await readSheet(true);
  }

  /* ------------------------------------------------------------ the page */

  function guarded(work) { return function (e) { if (e && e.preventDefault) e.preventDefault(); Promise.resolve(work(e)).catch(function (err) { if (state.screen === 'work' || state.screen === 'loading') { show(state.connection ? 'work' : 'connect'); } fail(err.message || String(err)); }); }; }

  $('connect-go').onclick = guarded(connect);
  $('connect-again').onclick = guarded(connect);
  $('key-show').onclick = function () { $('key-form').hidden = false; $('key-show').hidden = true; $('key').focus(); };
  $('key-form').onsubmit = guarded(async function () {
    var key = $('key').value.trim();
    if (!key) return;
    waiting++;
    state.connection = { kind: 'key', key: key };
    await Host.saveConnection(state.connection);
    $('key').value = '';
    await enter();
  });
  Array.prototype.forEach.call(document.querySelectorAll('input[name=kind]'), function (i) { i.onchange = guarded(quote); });
  ['rows', 'f-name', 'f-last', 'f-company', 'f-url'].forEach(function (id) { $(id).onchange = guarded(quote); });
  $('has-header').onchange = guarded(function () { return readSheet(); });
  ['many', 'with-emails'].forEach(function (id) { $(id).onchange = quotePeople; });
  $('who').oninput = quotePeople;
  $('people-fields').onsubmit = function (e) { e.preventDefault(); };
  $('go').onclick = guarded(function () { return kind() === 'people' ? runPeople() : runList(); });
  $('stop').onclick = function () { state.stop = true; $('stop').disabled = true; $('run-line').textContent += ' Stopping after this group.'; };
  $('again').onclick = guarded(back);
  $('resume').onclick = guarded(async function () { await back(); if (kind() !== 'people' && state.plan && state.plan.todo.length && state.balance >= 2) await runList(); });
  $('refresh').onclick = guarded(function () { show('work'); return readSheet(); });
  $('disconnect').onclick = guarded(async function () {
    var c = state.connection;
    if (c && c.kind === 'account') fetch(SITE + '/api/oauth/revoke', { method: 'POST', body: new URLSearchParams({ token: c.refresh, client_id: c.clientId }) }).catch(function () {});
    state.connection = null; state.balance = null; state.buyText = ''; $('balance').textContent = '';
    await Host.clearConnection();
    show('connect');
  });
  // The panel hears nothing when a cell or a tab is chosen in the sheet, so it reads again when the pointer comes back.
  document.documentElement.addEventListener('mouseenter', function () {
    if (state.screen === 'work' && kind() !== 'people' && Date.now() - state.readAt > 2500) guarded(function () { return readSheet(true); })();
  });
  window.addEventListener('focus', function () { if (state.screen === 'finished' && !$('pay').hidden) readBalance().catch(function () {}); });

  Host.getConnection().then(function (held) {
    state.connection = held;
    if (held) return enter();
    show('connect');
  }).catch(function (e) { show('connect'); $('connect-wait').hidden = false; $('connect-wait').textContent = e.message || String(e); });
})();
