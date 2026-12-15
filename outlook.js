// Conexión con el calendario de Outlook (Microsoft Graph, solo lectura)
var OUTLOOK_CLIENT_ID = '7e335b97-84c6-4749-afb7-86826a1615a4';
var Outlook = (function () {
  var SCOPES = ['Calendars.Read'];
  var app, ready;
  function init() {
    if (!ready) {
      app = new msal.PublicClientApplication({
        auth: {
          clientId: OUTLOOK_CLIENT_ID,
          authority: 'https://login.microsoftonline.com/0590b424-9763-4c7c-925f-299e5ec587ba',
          redirectUri: new URL('auth.html', location.href).href.split('?')[0]
        },
        cache: { cacheLocation: 'localStorage' }
      });
      ready = app.initialize();
    }
    return ready;
  }
  function account() { return app.getActiveAccount() || app.getAllAccounts()[0]; }
  function token(interactive) {
    return init().then(function () {
      var acc = account();
      var silent = acc ? app.acquireTokenSilent({ scopes: SCOPES, account: acc }) : Promise.reject(new Error('no-login'));
      return silent.catch(function (e) {
        if (!interactive) throw e;
        return app.loginPopup({ scopes: SCOPES, prompt: 'select_account' }).then(function (r) {
          app.setActiveAccount(r.account);
          return r;
        });
      });
    }).then(function (r) { return r.accessToken; });
  }
  function toDate(dt, allDay) {
    return allDay ? new Date(dt.dateTime.slice(0, 10) + 'T00:00:00') : new Date(dt.dateTime.replace(/\.\d+$/, '') + 'Z');
  }
  // Devuelve [{id,title,start:Date,end:Date(exclusiva),allDay,location,webLink}]
  function events(from, to, interactive) {
    return token(interactive).then(function (tk) {
      var out = [];
      var url = 'https://graph.microsoft.com/v1.0/me/calendarView?startDateTime=' + from.toISOString() +
        '&endDateTime=' + to.toISOString() + '&$top=200&$orderby=start/dateTime' +
        '&$select=id,subject,start,end,isAllDay,location,webLink,isCancelled';
      function page(u) {
        return fetch(u, { headers: { Authorization: 'Bearer ' + tk, Prefer: 'outlook.timezone="UTC"' } })
          .then(function (r) { if (!r.ok) throw new Error('Outlook respondió ' + r.status); return r.json(); })
          .then(function (j) {
            j.value.forEach(function (e) {
              if (e.isCancelled) return;
              out.push({
                id: 'ol-' + e.id, title: e.subject || '(sin asunto)', allDay: e.isAllDay,
                start: toDate(e.start, e.isAllDay), end: toDate(e.end, e.isAllDay),
                location: (e.location && e.location.displayName) || '', webLink: e.webLink
              });
            });
            return j['@odata.nextLink'] ? page(j['@odata.nextLink']) : out;
          });
      }
      return page(url);
    });
  }
  function hasAccount() { return init().then(function () { return !!account(); }); }
  function disconnect() { return init().then(function () { return app.clearCache(); }); }
  return { events: events, hasAccount: hasAccount, disconnect: disconnect };
})();
