/*
 * Task pane: sign in, read the calendar, and store the result in roaming
 * settings for the compose-time handler to use.
 *
 * Roaming settings live in the mailbox, so what is saved here follows the user
 * to every device and every Outlook client without any local state.
 */
(function () {
  'use strict';

  var STORE = {
    days: 'oooDays',
    signature: 'signatureHtml',
    options: 'oooOptions',
    enabled: 'oooEnabled',
    refreshed: 'oooRefreshed',
    lastEvent: 'oooLastEvent',
    useShared: 'oooUseShared',
    activated: 'oooActivated',
    region: 'oooRegion',
    account: 'oooAccount'
  };

  // Outlook caps roaming settings at 32 KB for the whole bag.
  var SIGNATURE_WARN = 20000;

  var $ = function (id) { return document.getElementById(id); };
  var rs = null;

  // MSAL error codes are meaningless to the person reading them. Translate the
  // ones users actually hit into something they can act on.
  function friendlyError(e) {
    var raw = (e && e.message) ? e.message : String(e);
    if (/interaction_in_progress/i.test(raw)) {
      return 'A previous sign-in was left unfinished. It has been cleared - ' +
             'please click Sign in again.';
    }
    if (/popup_window_error|popup_blocked/i.test(raw)) {
      return 'Outlook blocked the sign-in window. Click Sign in again, or open ' +
             'the add-in in Outlook on the web.';
    }
    if (/user_cancelled|sign-in window was closed/i.test(raw)) {
      return 'Sign-in was cancelled.';
    }
    if (/AADSTS50011|redirect/i.test(raw)) {
      return 'Sign-in configuration problem (redirect URI). Please report this: ' + raw;
    }
    return raw;
  }

  function setStatus(msg, kind) {
    var el = $('status');
    el.textContent = msg || '';
    el.className = 'status' + (kind ? ' ' + kind : '');
  }

  function currentOptions() {
    return {
      months: Math.max(1, Math.min(12, parseInt($('months').value, 10) || 3)),
      timeZoneLabel: $('tz').value.trim() || 'IST',
      heading: $('heading').value.trim() || OooConfig.defaults.heading,
      color: $('color').value.trim() || OooConfig.defaults.color
    };
  }

  // Mirrors isActivated() in the compose runtime. Until the user has signed in
  // once, the add-in must not contribute anything to their signature.
  function isActivated() {
    var flag = rs.get(STORE.activated);
    if (flag === true) { return true; }
    if (flag === false) { return false; }
    return !!(rs.get(STORE.refreshed) || rs.get(STORE.account));
  }

  function loadDays() {
    try { return JSON.parse(rs.get(STORE.days) || '{}'); } catch (e) { return {}; }
  }

  // Personal leave plus the centrally published company holidays.
  function combinedDays(opts) {
    var days = loadDays();
    // Company holidays are published publicly, so they would otherwise render
    // for someone who has never signed in.
    if (!isActivated()) { return {}; }
    if (!$('useshared').checked) { return days; }
    try {
      var cache = OooShared.readCache(rs);
      if (!cache) { return days; }
      return OooCore.unionDays(days, OooShared.toDays(cache, opts, $('region').value));
    } catch (e) { return days; }
  }

  // Rebuilds the region list, preserving the current choice where it still
  // exists. Called after every refresh because the published file can gain or
  // lose a region at any time.
  function renderRegions() {
    var sel = $('region');
    if (!sel) { return; }

    var cache = null;
    try { cache = OooShared.readCache(rs); } catch (e) { cache = null; }
    var regions = OooShared.regionsOf(cache);

    var wanted = sel.value || rs.get(STORE.region) || '';
    sel.innerHTML = '';

    if (!regions.length) {
      var opt = document.createElement('option');
      opt.value = '';
      opt.textContent = 'No holiday lists published';
      sel.appendChild(opt);
      sel.disabled = true;
      return;
    }

    regions.forEach(function (r) {
      var o = document.createElement('option');
      o.value = r.key;
      o.textContent = r.label + ' (' + r.holidays.length + ')';
      sel.appendChild(o);
    });

    // Fall back the same way the runtime does, so the pane and the compose
    // handler never disagree about which region is in force.
    var effective = OooShared.pickRegion(cache, wanted);
    sel.value = effective ? effective.key : regions[0].key;
    sel.disabled = !$('useshared').checked;
  }

  function renderSharedInfo() {
    var el = $('sharedinfo');
    if (!el) { return; }
    var cache = null;
    try { cache = OooShared.readCache(rs); } catch (e) { cache = null; }
    if (!cache) {
      el.textContent = 'Company holiday list not loaded yet.';
      return;
    }
    var region = OooShared.pickRegion(cache, $('region') ? $('region').value : '');
    var n = region ? region.holidays.length : 0;
    el.textContent = n + ' holiday(s) published for ' +
                     (region ? region.label : 'this region') +
                     (cache.updated ? ', list dated ' + cache.updated : '') + '.';
  }

  function renderPreview() {
    var opts = currentOptions();
    var days = combinedDays(opts);
    var html = '';
    try { html = OooCore.blockFromDays(days, opts); } catch (e) { html = ''; }

    $('preview').innerHTML = html || (isActivated()
      ? '<span class="muted">No upcoming days off &#8212; nothing will be added.</span>'
      : '<span class="muted">Sign in to load your calendar. Until then nothing is added to your signature.</span>');

    renderRegions();
    renderSharedInfo();
    var kept = Object.keys(OooCore.clipDays(days, opts)).length;
    var when = rs.get(STORE.refreshed);
    var bits = [kept + ' day(s) in the next ' + opts.months + ' month(s)'];
    if (when) { bits.push('last refreshed ' + new Date(when).toLocaleString()); }
    $('meta').textContent = bits.join(' · ');

    // The compose runtime has no console, so it records each run here.
    // This is the only way to see why a new message came up without the block.
    var ev = null;
    try { ev = JSON.parse(rs.get(STORE.lastEvent) || 'null'); } catch (e) { ev = null; }
    var el = $('lastevent');
    // Guard: during a redeploy Outlook can serve cached HTML that predates this
    // element. Throwing here would abort restore() and leave the pane blank -
    // a diagnostic must never be able to break the UI it reports into.
    if (!el) { return; }
    if (ev && ev.at) {
      el.textContent = 'Last new-message event: ' + ev.outcome +
                       (ev.detail ? ' (' + ev.detail + ')' : '') +
                       ' at ' + new Date(ev.at).toLocaleString();
      el.className = 'muted small' + (ev.outcome === 'inserted' ? '' : ' err');
    } else {
      el.textContent = 'Last new-message event: none recorded yet.';
      el.className = 'muted small';
    }
  }

  function updateSigSize() {
    var n = $('signature').value.length;
    var el = $('sigsize');
    el.textContent = n ? (n + ' characters') : '';
    el.className = 'muted small' + (n > SIGNATURE_WARN ? ' err' : '');
    if (n > SIGNATURE_WARN) {
      el.textContent = n + ' characters — too large, Outlook may refuse to save. ' +
                       'Use image URLs instead of embedded images.';
    }
  }

  function saveSettings(cb) {
    rs.set(STORE.options, JSON.stringify(currentOptions()));
    rs.set(STORE.signature, $('signature').value);
    rs.set(STORE.enabled, $('enabled').checked);
    rs.set(STORE.useShared, $('useshared').checked);
    rs.set(STORE.region, $('region').value || '');
    rs.saveAsync(function (res) {
      // Compare loosely: the local shim reports a plain 'succeeded' string and
      // Office.AsyncResultStatus is unavailable when running outside Outlook.
      var ok = res && (res.status === 'succeeded' ||
                       (typeof Office !== 'undefined' && Office.AsyncResultStatus &&
                        res.status === Office.AsyncResultStatus.Succeeded));
      if (ok) { cb(null); }
      else { cb(new Error((res && res.error && res.error.message) || 'Could not save settings.')); }
    });
  }

  // The company list is a public static file, so it is updated on its own rather
  // than waiting for a calendar token: someone whose sign-in has lapsed should
  // still get new holidays. Resolves to false when the file cannot be read.
  function refreshSharedList() {
    return OooShared.fetchList().then(function (shared) {
      if (!shared) { return false; }   // keep whatever is cached
      OooShared.writeCache(rs, shared);
      if (!isActivated()) { return true; }   // saved with the rest after sign-in
      renderPreview();
      return new Promise(function (resolve) {
        rs.saveAsync(function () { resolve(true); });
      });
    }).catch(function () { return false; });
  }

  async function refreshFromCalendar(interactive) {
    // Not awaited yet - it must not hold up the sign-in window.
    var sharedDone = isActivated() ? refreshSharedList() : null;

    setStatus('Signing in…');
    var token = await OooAuth.getToken(interactive);
    if (!token) {
      setStatus('Sign in to read your calendar.', null);
      return false;
    }

    setStatus('Reading your calendar…');
    var opts = currentOptions();
    var today = OooCore.dateOnly(new Date());
    var windowEnd = OooCore.addMonths(today, opts.months);

    var events = await OooGraph.getCalendarEvents(
      token, today, windowEnd, OooConfig.defaults.timeZoneId);

    var days = OooCore.daysFromEvents(events, {
      today: today, months: opts.months, timeZoneLabel: opts.timeZoneLabel
    });

    var me = null;
    try { me = await OooGraph.getMe(token); } catch (e) { /* non-fatal */ }

    var sharedOk = await (sharedDone || refreshSharedList());

    rs.set(STORE.days, JSON.stringify(days));
    rs.set(STORE.refreshed, new Date().toISOString());
    rs.set(STORE.activated, true);
    if (me) { rs.set(STORE.account, me.label); }

    await new Promise(function (resolve, reject) {
      saveSettings(function (err) { err ? reject(err) : resolve(); });
    });

    if (me) { $('account').textContent = 'Linked account: ' + me.label; }
    renderPreview();
    if (sharedOk) {
      setStatus('Updated from your calendar.', 'ok');
    } else {
      setStatus('Updated from your calendar, but the company holiday list could not be read. ' +
                'Showing the last one that worked.', 'err');
    }
    return true;
  }

  function wire() {
    $('refresh').addEventListener('click', function () {
      $('refresh').disabled = true;
      refreshFromCalendar(true)
        .catch(function (e) {
          OooAuth.clearInteractionLocks();
          setStatus(friendlyError(e), 'err');
        })
        .then(function () { $('refresh').disabled = false; });
    });

    $('signin').addEventListener('click', function () {
      $('signin').disabled = true;
      refreshFromCalendar(true)
        .catch(function (e) {
          // Clear on failure so the very next click is not blocked by the lock
          // this attempt may have left behind.
          OooAuth.clearInteractionLocks();
          setStatus(friendlyError(e), 'err');
        })
        .then(function () { $('signin').disabled = false; });
    });

    function setSaveStatus(msg, kind) {
      var el = $('saveStatus');
      if (!el) { return; }
      el.textContent = msg || '';
      el.className = 'status save-status' + (kind ? ' ' + kind : '');
    }

    $('save').addEventListener('click', function () {
      var btn = $('save');
      btn.disabled = true;
      setSaveStatus('Saving…', null);
      saveSettings(function (err) {
        btn.disabled = false;
        if (err) {
          setSaveStatus('Not saved: ' + err.message, 'err');
          setStatus(err.message, 'err');
          return;
        }
        renderPreview();
        var t = new Date().toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' });
        setSaveStatus('✓ Saved at ' + t + '. New messages will use these settings.', 'ok');
        setStatus('Saved.', 'ok');
      });
    });

    // Once anything is changed again the confirmation no longer applies.
    ['input', 'change'].forEach(function (evt) {
      document.addEventListener(evt, function (e) {
        if (e.target && e.target.id !== 'save' && $('saveStatus') &&
            $('saveStatus').className.indexOf('ok') !== -1) {
          setSaveStatus('Unsaved changes.', null);
        }
      }, true);
    });

    $('signout').addEventListener('click', function () {
      OooAuth.signOut().then(function () {
        // Deactivate as well, otherwise the compose handler would carry on
        // inserting the block for someone who has signed out.
        rs.set(STORE.activated, false);
        rs.set(STORE.refreshed, '');
        rs.set(STORE.account, '');
        rs.saveAsync(function () {
          $('account').textContent = 'Not signed in';
          renderPreview();
          setStatus('Signed out. Nothing will be added to your signature.', null);
        });
      });
    });

    ['months', 'tz', 'heading', 'color'].forEach(function (id) {
      $(id).addEventListener('input', renderPreview);
    });
    $('signature').addEventListener('input', updateSigSize);
    $('useshared').addEventListener('change', function () {
      $('region').disabled = !$('useshared').checked;
      renderPreview();
    });
    $('region').addEventListener('change', renderPreview);
    $('enabled').addEventListener('change', renderPreview);
  }

  function restore() {
    var opts = {};
    try { opts = JSON.parse(rs.get(STORE.options) || '{}'); } catch (e) { opts = {}; }

    $('months').value = opts.months || OooConfig.defaults.months;
    $('tz').value = opts.timeZoneLabel || OooConfig.defaults.timeZoneLabel;
    $('heading').value = opts.heading || OooConfig.defaults.heading;
    $('color').value = opts.color || OooConfig.defaults.color;
    $('signature').value = rs.get(STORE.signature) || '';
    $('enabled').checked = rs.get(STORE.enabled) !== false;
    $('useshared').checked = rs.get(STORE.useShared) !== false;
    renderRegions();
    $('region').value = rs.get(STORE.region) || $('region').value;

    var acct = rs.get(STORE.account);
    if (acct) { $('account').textContent = 'Linked account: ' + acct; }

    updateSigSize();
    renderPreview();
  }

  // Opened directly in a browser rather than inside Outlook there is no mailbox,
  // so roaming settings do not exist. Rather than sit on "Loading..." forever,
  // fall back to a localStorage-backed stand-in. Sign-in, the calendar read and
  // the preview can then all be exercised outside Outlook, which is the only way
  // to test the Graph side before the add-in is deployed.
  function makeLocalShim() {
    var KEY = 'oooLocalSettings';
    var bag = {};
    try { bag = JSON.parse(localStorage.getItem(KEY) || '{}'); } catch (e) { bag = {}; }
    return {
      get: function (k) { return Object.prototype.hasOwnProperty.call(bag, k) ? bag[k] : undefined; },
      set: function (k, v) { bag[k] = v; },
      remove: function (k) { delete bag[k]; },
      saveAsync: function (cb) {
        try {
          localStorage.setItem(KEY, JSON.stringify(bag));
          cb({ status: 'succeeded' });
        } catch (e) {
          cb({ status: 'failed', error: { message: e.message } });
        }
      }
    };
  }

  function showBrowserBanner() {
    var b = document.createElement('p');
    b.className = 'status err';
    b.style.margin = '0 0 10px';
    b.textContent = 'Running outside Outlook — signing in and the calendar preview work, ' +
                    'but settings are saved to this browser only, not to your mailbox.';
    $('app').insertBefore(b, $('app').firstChild);
  }

  var started = false;

  function boot(isOutlook) {
    if (started) { return; }
    started = true;

    rs = isOutlook ? Office.context.roamingSettings : makeLocalShim();

    $('boot').hidden = true;
    $('app').hidden = false;
    if (!isOutlook) { showBrowserBanner(); }

    // Never let a rendering fault leave the user staring at an empty pane.
    try { wire(); } catch (e) { setStatus('UI error: ' + (e.message || e), 'err'); }
    try { restore(); } catch (e) { setStatus('Could not load saved settings: ' + (e.message || e), 'err'); }

    if (String(OooConfig.clientId).indexOf('__') === 0) {
      setStatus('Not configured yet: config.js still has placeholder values.', 'err');
      return;
    }

    // An explicit sign-out must stick. Without this the silent refresh below
    // could re-acquire a token and re-activate on the next open, making Sign out
    // appear to do nothing.
    if (rs.get(STORE.activated) === false) {
      setStatus('Signed out. Sign in to start adding the block again.', null);
      return;
    }

    // Quietly top up if we already have a usable token; never prompt on open.
    refreshFromCalendar(false).catch(function () { /* stay silent on load */ });
  }

  Office.onReady(function (info) {
    boot(!!(info && info.host === Office.HostType.Outlook));
  });

  // Office.js can fail to resolve at all when the page is loaded outside an
  // Office host; without this the pane would hang on "Loading..." indefinitely.
  setTimeout(function () { boot(false); }, 4000);
}());
