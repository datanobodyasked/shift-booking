// Fake Google services. Data lives in memory and resets on reload. All names are made up.
(function () {
  var sheets = {};
  function sheet() {
    var g = [];
    return { getMaxRows: function () { return 1000; }, getLastRow: function () { return g.length; },
      deleteRow: function (r) { g.splice(r - 1, 1); },
      getDataRange: function () { return { getDisplayValues: function () { return g.map(function (r) { return r.slice(); }); } }; },
      getRange: function (r) { return { setNumberFormat: function () {}, setValues: function (v) { v.forEach(function (x, i) { g[r - 1 + i] = x.slice(); }); } }; } };
  }
  function stamp(d) { return new Date(d - d.getTimezoneOffset() * 60000).toISOString().slice(0, 16); }
  window.SpreadsheetApp = { getActiveSpreadsheet: function () { return { getSheetByName: function (n) { return sheets[n]; }, insertSheet: function (n) { return sheets[n] = sheet(); } }; }, flush: function () {} };
  window.LockService = { getScriptLock: function () { return { waitLock: function () {}, releaseLock: function () {} }; } };
  window.MailApp = { sendEmail: function () {} };
  window.ScriptApp = { getService: function () { return { getUrl: function () { return location.href; } }; } };
  window.Utilities = { getUuid: function () { return Math.random().toString(16).slice(2, 10) + '-demo'; },
    formatDate: function () { return stamp(new Date()); }, parseDate: function (s) { return new Date(s); } };

  setup();
  ['Alex Demo', 'Sam Demo', 'Chris Demo'].forEach(function (n) { addDriver(n, ''); });
  var ids = getData().drivers.map(function (d) { return d.id; });
  function day(n) { return stamp(new Date(Date.now() + n * 86400000)).slice(0, 10); }
  addShift(day(0) + 'T14:00', 'Airport run', ids[0], 1);
  addShift(day(1) + 'T06:00', 'Airport run', '', 2);
  addShift(day(2) + 'T18:30', 'Night trunk', '', 1);
  setAvailability(ids[1], day(1), 'yes', '');

  function runner(ok, fail) {
    return new Proxy({}, { get: function (_, name) {
      if (name === 'withSuccessHandler') return function (f) { return runner(f, fail); };
      if (name === 'withFailureHandler') return function (f) { return runner(ok, f); };
      return function () {
        var args = arguments;
        setTimeout(function () {
          var out;
          try { out = window[name].apply(null, args); } catch (e) { return fail(e); }
          ok(out);
        }, 0);
      };
    } });
  }
  window.google = { script: { get run() { return runner(); } } };
})();
