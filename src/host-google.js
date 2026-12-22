/** The spreadsheet as the panel sees it, in Google Sheets: every call is a function of Code.gs. */
var Host = (function () {
  function call(name) {
    return function (argument) {
      return new Promise(function (resolve, reject) {
        google.script.run.withSuccessHandler(resolve).withFailureHandler(reject)[name](argument === undefined ? null : argument);
      });
    };
  }
  var host = { client: 'peoplesearch-google-sheets', via: 'sheets', help: 'https://peoplesearch.im/google-sheets' };
  ['readSheet', 'readRows', 'answerColumns', 'writeAnswers', 'addTab', 'getConnection', 'saveConnection', 'clearConnection']
    .forEach(function (name) { host[name] = call(name); });

  /** Connects a PeopleSearch.im account in a new browser tab, which Google brings back to finishConnection (Code.gs), and
   *  waits here for the code. null when nobody finished within a quarter of an hour, or when asked again meanwhile. */
  var waiting = 0;
  host.authorize = async function () {
    var mine = ++waiting;
    // Opened inside the click, so the browser lets it through; its address follows.
    var tab = window.open('about:blank', '_blank');
    var url = await call('startConnection')();
    if (tab) { try { tab.opener = null; } catch (e) { /* stays */ } tab.location.href = url; } else window.open(url, '_blank');
    for (var i = 0; i < 400 && mine === waiting; i++) {
      await new Promise(function (r) { setTimeout(r, i < 60 ? 1500 : 3000); });
      var got = await call('takeCode')().catch(function () { return null; });
      if (got && mine === waiting) return got;
    }
    return null;
  };
  return host;
})();
