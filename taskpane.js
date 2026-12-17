(function () {
  'use strict';

  var CFG = window.APP_CONFIG || {};
  var GRAPH = 'https://graph.microsoft.com/v1.0';
  var TOKEN_KEY = 'daySummary.token';
  var SIGNED_KEY = 'daySummary.signedIn';
  var BASE = location.href.replace(/[?#].*$/, '').replace(/[^/]*$/, '');

  function $(id) { return document.getElementById(id); }

  // ---------- helpers ----------
  function clear(el) { while (el.firstChild) el.removeChild(el.firstChild); }

  function setStatus(text, isErr) {
    var s = $('status');
    s.textContent = text || '';
    s.className = 'status' + (isErr ? ' err' : '');
  }

  function parseGraphUtc(dt) {
    // Graph returns up to 7 fractional digits, without a zone, when no Prefer header is sent (UTC).
    return new Date(String(dt).replace(/(\.\d{3})\d*$/, '$1') + 'Z');
  }

  function fmtTime(d) {
    return d.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' });
  }

  function fmtDay(d) {
    return d.toLocaleDateString([], { weekday: 'long', day: 'numeric', month: 'long' });
  }

  function dayBounds() {
    var s = new Date();
    s.setHours(0, 0, 0, 0);
    var e = new Date(s.getTime());
    e.setDate(e.getDate() + 1);
    return { start: s.toISOString(), end: e.toISOString() };
  }

  function isHttps(u) { return /^https:\/\//i.test(u || ''); }

  function link(text, url) {
    if (!isHttps(url)) {
      var sp = document.createElement('span');
      sp.textContent = text;
      return sp;
    }
    var a = document.createElement('a');
    a.href = url;
    a.target = '_blank';
    a.rel = 'noopener';
    a.textContent = text;
    a.addEventListener('click', function (ev) {
      try {
        if (Office.context.ui && Office.context.ui.openBrowserWindow) {
          ev.preventDefault();
          Office.context.ui.openBrowserWindow(url);
        }
      } catch (e) { /* fall back to normal link */ }
    });
    return a;
  }

  function li(whenText, mainNode, metaText, cls) {
    var item = document.createElement('li');
    if (cls) item.className = cls;
    var w = document.createElement('div');
    w.className = 'when';
    w.textContent = whenText || '';
    var m = document.createElement('div');
    m.className = 'what';
    m.appendChild(mainNode);
    if (metaText) {
      var meta = document.createElement('div');
      meta.className = 'meta';
      meta.textContent = metaText;
      m.appendChild(meta);
    }
    item.appendChild(w);
    item.appendChild(m);
    return item;
  }

  // ---------- auth ----------
  function getStoredToken() {
    try {
      var t = JSON.parse(sessionStorage.getItem(TOKEN_KEY) || 'null');
      if (t && t.token && t.exp > Date.now() + 60000) return t;
    } catch (e) { /* ignore */ }
    return null;
  }

  function storeToken(t) {
    try { sessionStorage.setItem(TOKEN_KEY, JSON.stringify(t)); } catch (e) { /* ignore */ }
    try { localStorage.setItem(SIGNED_KEY, '1'); } catch (e) { /* ignore */ }
  }

  function dropToken() {
    try { sessionStorage.removeItem(TOKEN_KEY); } catch (e) { /* ignore */ }
  }

  function signIn() {
    return new Promise(function (resolve, reject) {
      var hint = '';
      try { hint = Office.context.mailbox.userProfile.emailAddress || ''; } catch (e) { /* ignore */ }
      var url = BASE + 'auth.html?hint=' + encodeURIComponent(hint);
      Office.context.ui.displayDialogAsync(url, { height: 55, width: 30, promptBeforeOpen: false }, function (res) {
        if (res.status !== Office.AsyncResultStatus.Succeeded) {
          reject(new Error(res.error && res.error.message || 'Could not open the sign-in window.'));
          return;
        }
        var dlg = res.value;
        dlg.addEventHandler(Office.EventType.DialogMessageReceived, function (arg) {
          try { dlg.close(); } catch (e) { /* ignore */ }
          try {
            var m = JSON.parse(arg.message);
            if (m.ok) resolve(m); else reject(new Error(m.error || 'Sign-in failed.'));
          } catch (e) { reject(e); }
        });
        dlg.addEventHandler(Office.EventType.DialogEventReceived, function (arg) {
          reject(new Error('The sign-in window was closed (code ' + arg.error + ').'));
        });
      });
    });
  }

  // ---------- Graph ----------
  var token = null;

  function graph(path) {
    return fetch(GRAPH + path, {
      headers: { Authorization: 'Bearer ' + token.token, Accept: 'application/json' }
    }).then(function (r) {
      if (r.status === 401) { var e = new Error('Session expired'); e.code = 401; throw e; }
      if (!r.ok) throw new Error('Microsoft Graph returned ' + r.status);
      return r.json();
    });
  }

  function loadAll() {
    var b = dayBounds();
    var q = encodeURIComponent;
    return Promise.all([
      graph('/me/calendarView?startDateTime=' + q(b.start) + '&endDateTime=' + q(b.end) +
        '&$orderby=start/dateTime&$top=50&$select=subject,start,end,location,isAllDay,isCancelled,onlineMeeting,webLink'),
      graph('/me/mailFolders/inbox?$select=unreadItemCount,totalItemCount'),
      graph('/me/mailFolders/inbox/messages?$filter=' + q('receivedDateTime ge 1900-01-01T00:00:00Z and isRead eq false') +
        '&$orderby=' + q('receivedDateTime desc') + '&$top=8&$select=subject,from,receivedDateTime,hasAttachments,importance,webLink'),
      graph('/me/mailFolders/inbox/messages?$filter=' + q('receivedDateTime ge ' + b.start) +
        '&$orderby=' + q('receivedDateTime desc') + '&$top=100&$select=id'),
      graph('/me/messages?$filter=' + q("flag/flagStatus eq 'flagged'") +
        '&$top=5&$select=subject,from,receivedDateTime,webLink')
    ].map(function (p) {
      // one failing section must not blank the others
      return p.then(function (v) { return { ok: true, v: v }; }, function (e) { return { ok: false, e: e }; });
    }));
  }

  // ---------- render ----------
  function senderName(m) {
    var f = m && m.from && m.from.emailAddress;
    return (f && (f.name || f.address)) || 'Unknown sender';
  }

  function relMinutes(ms) {
    var min = Math.round(ms / 60000);
    if (min < 1) return 'now';
    if (min < 60) return 'in ' + min + ' min';
    var h = Math.floor(min / 60), r = min % 60;
    return 'in ' + h + ' h' + (r ? ' ' + r + ' min' : '');
  }

  function renderSchedule(res) {
    var ul = $('schedule'), msg = $('schedule-msg');
    clear(ul);
    msg.textContent = '';
    if (!res.ok) { msg.textContent = 'Could not load your calendar.'; return { count: null, events: [] }; }
    var now = new Date();
    var events = (res.v.value || []).filter(function (e) { return !e.isCancelled; }).map(function (e) {
      return {
        subject: e.subject || '(no title)',
        start: parseGraphUtc(e.start.dateTime),
        end: parseGraphUtc(e.end.dateTime),
        allDay: !!e.isAllDay,
        location: (e.location && e.location.displayName) || '',
        online: e.onlineMeeting && e.onlineMeeting.joinUrl,
        webLink: e.webLink
      };
    });
    if (!events.length) { msg.textContent = 'No meetings today.'; return { count: 0, events: events }; }
    events.forEach(function (e) {
      var when = e.allDay ? 'All day' : fmtTime(e.start);
      var meta = e.allDay ? '' : fmtTime(e.start) + ' - ' + fmtTime(e.end);
      if (e.location) meta += (meta ? ' · ' : '') + e.location;
      var past = !e.allDay && e.end < now;
      ul.appendChild(li(when, link(e.subject, e.webLink), meta, past ? 'past' : ''));
    });
    return { count: events.length, events: events };
  }

  function renderNext(events) {
    var card = $('next-card'), box = $('next');
    clear(box);
    var now = new Date();
    var next = null;
    for (var i = 0; i < events.length; i++) {
      var e = events[i];
      if (!e.allDay && e.end > now) { next = e; break; }
    }
    if (!next) { card.hidden = true; return null; }
    card.hidden = false;
    var title = document.createElement('div');
    title.appendChild(link(next.subject, next.webLink));
    box.appendChild(title);
    var meta = document.createElement('div');
    meta.className = 'meta';
    var inProgress = next.start <= now;
    meta.textContent = (inProgress ? 'In progress, ends ' + fmtTime(next.end) : fmtTime(next.start) + ' (' + relMinutes(next.start - now) + ')') +
      (next.location ? ' · ' + next.location : '');
    box.appendChild(meta);
    if (isHttps(next.online)) {
      var j = document.createElement('div');
      j.appendChild(link('Join online', next.online));
      box.appendChild(j);
    }
    return next;
  }

  function renderMailList(ulId, msgId, res, emptyText, errText, flagged) {
    var ul = $(ulId), msg = $(msgId);
    clear(ul);
    msg.textContent = '';
    if (!res.ok) { msg.textContent = errText; return null; }
    var items = res.v.value || [];
    if (!items.length) { msg.textContent = emptyText; return 0; }
    items.forEach(function (m) {
      var main = document.createElement('span');
      if (!flagged) { var d = document.createElement('span'); d.className = 'dot'; main.appendChild(d); }
      main.appendChild(link(m.subject || '(no subject)', m.webLink));
      var when = m.receivedDateTime ? new Date(m.receivedDateTime) : null;
      var meta = senderName(m) + (when ? ' · ' + (when.toDateString() === new Date().toDateString() ? fmtTime(when) : when.toLocaleDateString([], { day: 'numeric', month: 'short' })) : '');
      ul.appendChild(li('', main, meta, ''));
    });
    // no left column for mail rows
    Array.prototype.forEach.call(ul.querySelectorAll('.when'), function (w) { w.parentNode.removeChild(w); });
    return items.length;
  }

  function render(results) {
    var cal = results[0], inbox = results[1], unreadList = results[2], todayMail = results[3], flagged = results[4];

    var sched = renderSchedule(cal);
    var next = renderNext(sched.events);
    $('k-meetings').textContent = sched.count == null ? '-' : sched.count;

    var unreadCount = inbox.ok ? inbox.v.unreadItemCount : null;
    $('k-unread').textContent = unreadCount == null ? '-' : unreadCount;

    var todayCount = null;
    if (todayMail.ok) {
      var n = (todayMail.v.value || []).length;
      todayCount = n >= 100 ? '100+' : n;
    }
    $('k-today').textContent = todayCount == null ? '-' : todayCount;

    renderMailList('unread', 'unread-msg', unreadList, 'Your inbox has no unread emails.', 'Could not load unread emails.', false);
    var flaggedCount = renderMailList('flagged', 'flagged-msg', flagged, 'Nothing is flagged.', 'Could not load flagged emails.', true);

    var parts = [];
    if (sched.count != null) {
      parts.push(sched.count === 0 ? 'No meetings today' : sched.count + (sched.count === 1 ? ' meeting' : ' meetings') + ' today' +
        (next ? ', next is "' + next.subject + '" ' + (next.start <= new Date() ? 'now' : 'at ' + fmtTime(next.start)) : ''));
    }
    if (unreadCount != null) parts.push(unreadCount + ' unread in your Inbox');
    if (flaggedCount) parts.push(flaggedCount + (flaggedCount === 1 ? ' flagged email' : ' flagged emails') + ' to follow up');
    $('headline').textContent = parts.length ? parts.join('. ') + '.' : 'Some of your data could not be loaded.';

    $('updated').textContent = 'Updated ' + fmtTime(new Date());
    $('content').hidden = false;
  }

  // ---------- flow ----------
  function setGreeting() {
    var d = new Date(), h = d.getHours();
    var g = h < 12 ? 'Good morning' : h < 17 ? 'Good afternoon' : 'Good evening';
    var name = '';
    try { name = Office.context.mailbox.userProfile.displayName || ''; } catch (e) { /* ignore */ }
    $('greeting').textContent = g + (name ? ', ' + name.split(' ')[0] : '');
    $('date').textContent = fmtDay(d);
  }

  function refresh() {
    setStatus('Loading your day...');
    return loadAll().then(function (results) {
      var expired = results.some(function (r) { return !r.ok && r.e && r.e.code === 401; });
      if (expired) { dropToken(); return connect(); }
      var allFailed = results.every(function (r) { return !r.ok; });
      if (allFailed) { setStatus('Could not reach Microsoft Graph: ' + results[0].e.message, true); return; }
      setStatus('');
      render(results);
    });
  }

  function connect() {
    $('signin').hidden = true;
    setStatus('Signing in...');
    return signIn().then(function (t) {
      token = { token: t.token, exp: t.exp };
      storeToken(token);
      $('refresh').hidden = false;
      return refresh();
    }).catch(function (err) {
      $('signin').hidden = false;
      setStatus(err.message || 'Sign-in failed.', true);
    });
  }

  Office.onReady(function () {
    setGreeting();
    $('refresh').addEventListener('click', function () { refresh().catch(function (e) { setStatus(e.message, true); }); });
    $('signin-btn').addEventListener('click', connect);

    if (!CFG.clientId || CFG.clientId === 'YOUR-CLIENT-ID') {
      setStatus('This add-in is not configured yet: set clientId in config.js.', true);
      return;
    }

    token = getStoredToken();
    if (token) {
      $('refresh').hidden = false;
      refresh().catch(function (e) { setStatus(e.message, true); });
      return;
    }
    var before = false;
    try { before = localStorage.getItem(SIGNED_KEY) === '1'; } catch (e) { /* ignore */ }
    if (before) connect(); else $('signin').hidden = false;
  });
})();
