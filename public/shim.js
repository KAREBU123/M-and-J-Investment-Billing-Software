/*
 * Compatibility shim: the React front end was written for Google Apps Script and
 * calls google.script.run.withSuccessHandler(..).withFailureHandler(..).api(token, fn, args, branch).
 * This turns that call into a POST to the Node.js back end (/api) so the UI code stays unchanged.
 */
(function () {
  function make(ok, fail) {
    return new Proxy({}, {
      get: function (_t, name) {
        if (name === 'withSuccessHandler') return function (h) { return make(h, fail); };
        if (name === 'withFailureHandler') return function (h) { return make(ok, h); };
        return function () {
          var args = Array.prototype.slice.call(arguments);
          fetch('/api', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ call: String(name), args: args })
          })
            .then(function (r) { return r.json(); })
            .then(function (d) { if (ok) ok(d); })
            .catch(function (e) { if (fail) fail(e); });
        };
      }
    });
  }
  window.google = { script: { run: make(null, null) } };
})();
