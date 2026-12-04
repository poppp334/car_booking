/**
 * JSONP transport for the Apps Script backend.
 *
 * GitHub Pages cannot read a cross-origin fetch response from script.google.com
 * (Apps Script sends no CORS headers), but a <script> tag is not subject to
 * that restriction. api('action', ...args) resolves with res.data.
 */
(function (window) {
  var CONFIG = window.VBS_CONFIG || {};
  var TOKEN_KEY = 'vbs-token';
  var counter = 0;

  function getToken() {
    try { return localStorage.getItem(TOKEN_KEY) || ''; } catch (e) { return ''; }
  }
  function setToken(token) {
    try {
      if (token) localStorage.setItem(TOKEN_KEY, token);
      else localStorage.removeItem(TOKEN_KEY);
    } catch (e) { /* private mode */ }
  }

  function api(action) {
    var args = Array.prototype.slice.call(arguments, 1);
    return new Promise(function (resolve, reject) {
      counter += 1;
      var cb = 'vbsCb' + counter + '_' + Math.random().toString(36).slice(2, 8);
      var script = document.createElement('script');
      var done = false;
      var timer = setTimeout(function () {
        fail(new Error('การเชื่อมต่อใช้เวลานานเกินไป กรุณาลองใหม่'));
      }, CONFIG.TIMEOUT_MS || 30000);

      function cleanup() {
        done = true;
        clearTimeout(timer);
        try { delete window[cb]; } catch (e) { window[cb] = undefined; }
        if (script.parentNode) script.parentNode.removeChild(script);
      }
      function fail(err) {
        if (done) return;
        cleanup();
        reject(err);
      }

      window[cb] = function (res) {
        if (done) return;
        cleanup();
        if (res && res.ok) return resolve(res.data);
        var message = (res && res.error) || 'ไม่ทราบสาเหตุ';
        if (message.indexOf('เข้าสู่ระบบ') >= 0) setToken('');
        reject(new Error(message));
      };

      script.onerror = function () { fail(new Error('เชื่อมต่อเซิร์ฟเวอร์ไม่ได้')); };
      script.src = CONFIG.API_URL +
        '?action=' + encodeURIComponent(action) +
        '&token=' + encodeURIComponent(getToken()) +
        '&args=' + encodeURIComponent(JSON.stringify(args)) +
        '&callback=' + cb;
      document.head.appendChild(script);
    });
  }

  window.VBS = { api: api, getToken: getToken, setToken: setToken };
})(window);
