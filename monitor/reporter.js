/* Error reporting for the KFG ops page.
 *
 * Any uncaught error, failed request, failed Supabase read or page that never
 * finishes reading its numbers is written to public.app_errors, so a fault
 * reaches us with its detail instead of failing silently on his screen.
 *
 * Rules this file keeps, because it runs on every page for every person:
 *   - it never changes what the page does: every hook passes the original
 *     value through untouched, and everything here is wrapped in try/catch;
 *   - it writes nothing but the report, and only with the page's own public
 *     key, so it can add a row and cannot read one back;
 *   - it stops after 8 reports per page load and never sends the same
 *     message twice, so a page stuck in a loop cannot flood the table.
 */
(function () {
  'use strict';
  /* the one place the project's URL and key live is config.js */
  var CFG = window.KFG_CONFIG || {};
  var U = CFG.supabaseUrl, K = CFG.publishableKey;
  var MAX_REPORTS = 8;
  var SLOW_MS = 8000;

  if (location.protocol !== 'http:' && location.protocol !== 'https:') return;
  if (!U || !K) return;
  var sent = 0;
  var seen = {};

  function account() {
    try {
      var s = JSON.parse(localStorage.getItem('kfg_session') || 'null');
      return (s && s.user && s.user.email) || '';
    } catch (e) { return ''; }
  }

  function trim(v, n) {
    var s = '';
    try { s = String(v == null ? '' : v); } catch (e) { s = ''; }
    return s.length > n ? s.slice(0, n) : s;
  }

  function send(kind, message, detail) {
    try {
      if (sent >= MAX_REPORTS) return;
      var key = kind + '|' + message;
      if (seen[key]) return;
      seen[key] = 1;
      sent++;
      var row = {
        kind: trim(kind, 40),
        message: trim(message, 500),
        detail: trim(detail, 4000),
        page: trim(location.pathname + location.search, 300),
        app_version: trim(window.__KFG_BUILD || '', 40),
        url: trim(location.href, 500),
        user_agent: trim(navigator.userAgent, 300),
        account: trim(account(), 200)
      };
      fetch(U + '/rest/v1/app_errors', {
        method: 'POST',
        keepalive: true,
        headers: {
          apikey: K,
          Authorization: 'Bearer ' + K,
          'Content-Type': 'application/json',
          Prefer: 'return=minimal'
        },
        body: JSON.stringify([row])
      }).catch(function () {});
    } catch (e) { /* reporting must never break the page */ }
  }

  /* a script that threw */
  window.addEventListener('error', function (e) {
    try {
      if (!e || !e.message) return;          /* a failed <img> is not a page fault */
      var where = (e.filename || '') + (e.lineno ? ':' + e.lineno : '');
      send('error', e.message, where + '\n' + (e.error && e.error.stack ? e.error.stack : ''));
    } catch (x) {}
  }, true);

  /* a promise nobody caught */
  window.addEventListener('unhandledrejection', function (e) {
    try {
      var r = e && e.reason;
      var msg = (r && (r.message || r.error_description || r.msg)) || r || 'unhandled rejection';
      send('rejection', msg, r && r.stack ? r.stack : '');
    } catch (x) {}
  }, true);

  /* every request the page makes, observed and passed through unchanged */
  var realFetch = window.fetch;
  if (typeof realFetch === 'function') {
    window.fetch = function () {
      var args = arguments;
      var url = '';
      try { url = String(args[0] && args[0].url ? args[0].url : args[0]); } catch (e) {}
      var started = Date.now();
      var p = realFetch.apply(this, args);
      try {
        if (url.indexOf('/rest/v1/app_errors') === -1 && url.indexOf('/auth/v1/') === -1) {
          p.then(function (res) {
            try {
              var ms = Date.now() - started;
              if (!res || !res.ok) {
                var copy = res && res.clone ? res.clone() : null;
                if (copy && copy.text) {
                  copy.text().then(function (t) { send('read', 'HTTP ' + (res ? res.status : '?') + ' from ' + url, t); })
                      .catch(function () { send('read', 'HTTP ' + (res ? res.status : '?') + ' from ' + url, ''); });
                } else {
                  send('read', 'HTTP ' + (res ? res.status : '?') + ' from ' + url, '');
                }
              } else if (ms > SLOW_MS) {
                send('slow', 'read took ' + ms + 'ms: ' + url, '');
              }
            } catch (x) {}
          }, function (err) {
            try { send('request', 'request failed: ' + url, err && (err.message || err.name)); } catch (x) {}
          });
        }
      } catch (x) {}
      return p;
    };
  }

  /* the page reads its tables on load. If it has not finished after 45 seconds
     it is showing the built-in snapshot as if it were current, which is the
     exact failure he should never see. */
  setTimeout(function () {
    try {
      if (window.__liveOk === true) return;
      var stamp = document.getElementById('liveStamp');
      send('stuck', 'the page never finished reading its tables',
           'stamp: ' + (stamp ? stamp.textContent : '') +
           ' | data-live: ' + document.documentElement.getAttribute('data-live'));
    } catch (x) {}
  }, 45000);
})();
