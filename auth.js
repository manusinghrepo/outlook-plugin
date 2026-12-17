(function () {
  'use strict';

  var CFG = window.APP_CONFIG || {};
  var SCOPES = ['User.Read', 'Calendars.Read', 'Mail.Read'];

  function send(obj) {
    Office.context.ui.messageParent(JSON.stringify(obj));
  }

  function fail(err) {
    var text = (err && (err.message || err.errorMessage)) || String(err);
    document.getElementById('msg').textContent = 'Sign-in failed: ' + text;
    try { send({ ok: false, error: text }); } catch (e) { /* ignore */ }
  }

  Office.onReady(function () {
    if (!CFG.clientId || CFG.clientId === 'YOUR-CLIENT-ID') {
      fail(new Error('clientId is not set in config.js'));
      return;
    }
    var redirectUri = location.href.replace(/[?#].*$/, '');
    var hint = new URLSearchParams(location.search).get('hint') || '';

    var app = new msal.PublicClientApplication({
      auth: {
        clientId: CFG.clientId,
        authority: 'https://login.microsoftonline.com/' + (CFG.tenant || 'organizations'),
        redirectUri: redirectUri,
        navigateToLoginRequestUrl: false
      },
      cache: { cacheLocation: 'localStorage' }
    });

    app.initialize().then(function () {
      return app.handleRedirectPromise();
    }).then(function (res) {
      var account = (res && res.account) || app.getAllAccounts()[0];
      if (!account) {
        var req = { scopes: SCOPES };
        if (hint) req.loginHint = hint;
        return app.loginRedirect(req); // navigates away; this page reloads after sign-in
      }
      return app.acquireTokenSilent({ scopes: SCOPES, account: account }).then(function (r) {
        send({ ok: true, token: r.accessToken, exp: r.expiresOn.getTime(), name: account.name });
      }, function () {
        return app.acquireTokenRedirect({ scopes: SCOPES, account: account });
      });
    }).catch(fail);
  });
})();
