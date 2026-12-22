/** The spreadsheet as the panel sees it, in Google Sheets: every call is a function of Code.gs. */
var Host = (function () {
  function call(name) {
    return function (argument) {
      return new Promise(function (resolve, reject) {
        google.script.run.withSuccessHandler(resolve).withFailureHandler(reject)[name](argument === undefined ? null : argument);
      });
    };
  }
  var host = {};
  ['readSheet', 'readRows', 'answerColumns', 'writeAnswers', 'addTab', 'getConnection', 'saveConnection', 'clearConnection', 'startConnection', 'takeCode']
    .forEach(function (name) { host[name] = call(name); });
  return host;
})();
