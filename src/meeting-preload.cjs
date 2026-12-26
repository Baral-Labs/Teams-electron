const { ipcRenderer } = require('electron');

const teamsHosts = new Set(['teams.cloud.microsoft', 'teams.microsoft.com', 'teams.live.com']);
const appIdPattern = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;
const isTeamsPage = () => location.protocol === 'https:' && !location.port &&
  teamsHosts.has(location.hostname);
const fixtureOrigin = process.argv.find(arg => arg.startsWith('--teams-tab-fixture='))?.slice('--teams-tab-fixture='.length);
const isTabPage = () => isTeamsPage() || !!(fixtureOrigin && location.origin === fixtureOrigin);

if (process.isMainFrame) {
  document.addEventListener('click', (event) => {
    if (!isTeamsPage() || !(event.target instanceof Element)) return;
    const appButton = event.target.closest('[data-tid="app-bar-wrapper"] button[data-tid]');
    if (!appButton || !(inCall() || hasRecoveryAttempt())) return;
    const appId = appButton.getAttribute('data-tid');
    if (!appIdPattern.test(appId)) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    reportCall(); // A quick sidebar click can precede the observer's first report.
    ipcRenderer.send('meeting:open-companion', appId);
  }, true);

  let cancelNavigation = null;
  ipcRenderer.on('meeting:navigate-companion', (_event, appId) => {
    if (!isTeamsPage() || !appIdPattern.test(appId)) return;
    if (cancelNavigation) cancelNavigation();
    const finish = (ok) => {
      observer.disconnect();
      clearTimeout(timer);
      cancelNavigation = null;
      ipcRenderer.send('meeting:companion-result', { appId, ok });
    };
    const selectApp = () => {
      const button = [...document.querySelectorAll(
        '[data-tid="app-bar-wrapper"] button[data-tid]',
      )].find(element => element.getAttribute('data-tid') === appId);
      if (!button || !button.getClientRects().length || button.disabled) return;
      // Do not redirect navigation into a companion that now has its own meeting.
      if (inCall()) {
        finish(false);
        return;
      }
      button.click();
      finish(true);
    };
    const observer = new MutationObserver(selectApp);
    const timer = setTimeout(() => finish(false), 30000);
    cancelNavigation = () => {
      observer.disconnect();
      clearTimeout(timer);
    };
    observer.observe(document, { childList: true, subtree: true });
    selectApp();
  });

  // This bridge is private to the isolated preload; remote pages never receive IPC access.
  const rows = '[data-tid="chat-list-item"], [role="treeitem"], [data-tid*="channel-list-item"], [data-tid*="channel-list"] [role="listitem"], [data-tid*="chat-list"] [role="listitem"]';
  const selected = '[data-tid="chat-list-item"][aria-selected="true"], [role="treeitem"][aria-selected="true"], [data-tid*="channel-list"] [aria-selected="true"], [data-tid*="chat-list"] [aria-selected="true"]';
  const appButtons = '[data-tid="app-bar-wrapper"] button, [data-tid="app-bar-wrapper"] [role="button"], [data-tid="app-bar-wrapper"] a';
  const selectedApp = '[data-tid="app-bar-wrapper"] [aria-selected="true"], [data-tid="app-bar-wrapper"] [aria-pressed="true"], [data-tid="app-bar-wrapper"] [aria-current]';
  const cleanLabel = value => (value || '').trim().replace(/\s+/g, ' ').replace(/,\s*\d+\s+unread\b.*$/i, '').replace(/\s*\([^)]*(?:ctrl|cmd|alt|shift)[^)]*\)\s*$/i, '').trim();
  const visible = element => !!(element && element.isConnected && !element.hidden && element.getClientRects().length &&
    getComputedStyle(element).display !== 'none' && getComputedStyle(element).visibility !== 'hidden' &&
    !element.closest('[aria-hidden="true"]'));
  const enabled = element => !!(element && !element.matches(':disabled') &&
    element.getAttribute('aria-disabled') !== 'true');
  const controlName = element => cleanLabel(element?.getAttribute('aria-label') ||
    (element instanceof HTMLInputElement ? element.value : element?.textContent));
  const actionControls = 'button, input[type="button"], input[type="submit"], [role="button"]';
  const isActionControl = element => !!(element && element.matches(actionControls));
  const outsideHistoryOrMenu = element => !element.closest(
    '[role="menu"], [role="menuitem"], [role="listbox"], [role="option"], [role="log"], [role="feed"], article',
  );
  const inMeetingSurface = element => !!element.closest(
    '[role="dialog"], [aria-modal="true"], [data-tid*="prejoin" i], [data-tid*="meeting" i], [data-tid*="call" i], main, [role="main"]',
  ) && outsideHistoryOrMenu(element);
  // This scan is only used while the user explicitly asks to find/recover a
  // meeting. Call-state checks below deliberately avoid it.
  const namedControls = names => [...document.querySelectorAll(actionControls)].filter(element =>
    visible(element) && outsideHistoryOrMenu(element) && names.includes(controlName(element)),
  );
  const callToolbar = [
    '[data-tid="calling-controls"]',
    '[data-tid*="calling-control" i]',
    '[data-tid*="meeting-controls" i]',
    '[data-tid*="meeting-toolbar" i]',
    '[data-tid*="call-controls" i]',
    '[role="toolbar"][aria-label*="call" i]',
    '[role="toolbar"][aria-label*="meeting" i]',
  ].join(', ');
  let cachedSemanticLeave = null;
  let semanticLeaveCheckAt = 0;
  let pendingLeaveCandidates = new WeakSet();
  const isSemanticLeave = element => isActionControl(element) && visible(element) && enabled(element) &&
    outsideHistoryOrMenu(element) && controlName(element) === 'Leave';
  const rememberSemanticLeave = element => {
    cachedSemanticLeave = element || null;
    return cachedSemanticLeave;
  };
  const semanticLeaveControl = () => {
    if (isSemanticLeave(cachedSemanticLeave)) return cachedSemanticLeave;
    cachedSemanticLeave = null;
    // Do not turn every mutation into a document-wide all-button scan. Normal
    // call detection only searches named call toolbars; a pending, explicit
    // Meet now attempt may use the broader fallback and both paths are cached.
    if (Date.now() < semanticLeaveCheckAt) return null;
    semanticLeaveCheckAt = Date.now() + 1000;
    for (const toolbar of document.querySelectorAll(callToolbar)) {
      const control = (isSemanticLeave(toolbar) && toolbar) ||
        [...toolbar.querySelectorAll(actionControls)].find(isSemanticLeave);
      if (control) return rememberSemanticLeave(control);
    }
    if (hasRecoveryAttempt()) {
      return rememberSemanticLeave([...document.querySelectorAll(actionControls)].find(element =>
        isSemanticLeave(element) && !pendingLeaveCandidates.has(element),
      ));
    }
    return null;
  };
  const liveControl = () => {
    const hangup = document.getElementById('hangup-button');
    if (visible(hangup)) return hangup;
    return semanticLeaveControl();
  };
  const inCall = () => !!liveControl();
  const recoveryControl = () => {
    const controls = namedControls(['Join now', 'Join', 'Return to meeting'])
      .filter(element => enabled(element) &&
        (controlName(element) === 'Return to meeting' || inMeetingSurface(element)));
    const control = ['Join now', 'Join', 'Return to meeting']
      .map(name => controls.find(element => controlName(element) === name)).find(Boolean);
    if (control) return { element: control, kind: 'control' };
    const indicator = namedControls(['In this call'])
      .find(element => enabled(element) && inMeetingSurface(element));
    return indicator ? { element: indicator, kind: 'indicator' } : null;
  };
  const meetNowControl = event => {
    if (!(event.target instanceof Element)) return null;
    const control = event.target.closest('button, input[type="button"], input[type="submit"], [role="button"]');
    if (!isActionControl(control) || !visible(control) || !enabled(control) || controlName(control) !== 'Meet now' ||
        !outsideHistoryOrMenu(control) || (control.getAttribute('aria-haspopup') &&
        control.getAttribute('aria-haspopup') !== 'false')) return null;
    return control;
  };
  const threadV2Pattern = /^19:[^\s/@?#]+@thread\.v2$/;
  const selectedThreadId = () => {
    const row = document.querySelector(selected);
    if (!row) return null;
    const values = [
      row.getAttribute('data-thread-id'),
      row.getAttribute('data-chat-key'),
      row.id,
      row.querySelector('[data-thread-id]')?.getAttribute('data-thread-id'),
      row.querySelector('[data-chat-key]')?.getAttribute('data-chat-key'),
    ];
    return values.find(value => typeof value === 'string' && threadV2Pattern.test(value)) || null;
  };
  const appInfo = button => {
    const appId = button.getAttribute('data-tid') || button.id || cleanLabel(button.getAttribute('aria-label') || button.textContent);
    const title = cleanLabel(button.getAttribute('aria-label') || button.getAttribute('title') || button.textContent) || 'Teams';
    return { title, chatKey: appId ? `app:${appId}` : null, url: null };
  };
  const rowInfo = row => {
    const link = row.matches('a[href]') ? row : row.querySelector('a[href]');
    const href = link?.href;
    return {
      title: (row.getAttribute('data-title') || row.getAttribute('aria-label') || row.textContent || '').trim().replace(/\s+/g, ' '),
      chatKey: row.getAttribute('data-chat-key') || row.getAttribute('data-thread-id') || row.id || link?.getAttribute('href') || null,
      // An absent link is not evidence that the row points at the current chat URL.
      url: href && isTabURL(href) ? href : null,
    };
  };
  const isTeamsURL = value => {
    try { const url = new URL(value); return url.protocol === 'https:' && !url.port && !url.username && !url.password && teamsHosts.has(url.hostname); } catch { return false; }
  };
  const isTabURL = value => {
    try { return isTeamsURL(value) || !!(fixtureOrigin && new URL(value).origin === fixtureOrigin); } catch { return false; }
  };
  const unread = row => /\bunread\b/i.test(row.getAttribute('aria-label') || '') ||
    !!row.querySelector('[data-tid*="unread"], [class*="unread" i], [class*="bold" i]') || /unread/i.test(row.className || '');
  const allRows = () => [...document.querySelectorAll(rows)];
  const allApps = () => [...document.querySelectorAll(appButtons)];
  let cancelAppNavigation = null;
  ipcRenderer.on('tabs:navigate-app', (_event, appId) => {
    if (!isTabPage() || typeof appId !== 'string' || !appId || appId.length > 508) return;
    cancelAppNavigation?.();
    const finish = ok => {
      observer.disconnect(); clearTimeout(timer); cancelAppNavigation = null;
      if (!ok) ipcRenderer.send('tabs:hint', 'This Teams app is not currently available in the sidebar.');
    };
    const selectApp = () => {
      const button = allApps().find(el => appInfo(el).chatKey === `app:${appId}`);
      if (!button || !button.getClientRects().length || button.disabled) return;
      if (inCall()) { finish(false); return; }
      button.click(); finish(true);
    };
    const observer = new MutationObserver(selectApp);
    const timer = setTimeout(() => finish(false), 15000);
    cancelAppNavigation = () => { observer.disconnect(); clearTimeout(timer); cancelAppNavigation = null; };
    observer.observe(document, { childList: true, subtree: true, attributes: true });
    selectApp();
  });
  // One snapshot per report: rows/apps are scanned and indexed at most once
  // (lazily, only for the tab kinds present), then every observed tab resolves
  // by map lookup. First-in-document matching and the chatKey -> url -> title
  // (and appId -> title) priority of the previous per-tab scans are preserved.
  const createTabSnapshot = () => {
    let rowIndex = null;
    let appIndex = null;
    const unreadByElement = new Map();
    const rowsIndex = () => {
      if (rowIndex) return rowIndex;
      const byChatKey = new Map();
      const byUrl = new Map();
      const byTitle = new Map();
      for (const row of allRows()) {
        const info = rowInfo(row);
        for (const key of [info.chatKey, row.getAttribute('data-tid')]) {
          if (key && !byChatKey.has(key)) byChatKey.set(key, row);
        }
        if (info.url && !byUrl.has(info.url)) byUrl.set(info.url, row);
        const titleKey = info.title.toLowerCase();
        if (titleKey && !byTitle.has(titleKey)) byTitle.set(titleKey, row);
      }
      rowIndex = { byChatKey, byUrl, byTitle };
      return rowIndex;
    };
    const appsIndex = () => {
      if (appIndex) return appIndex;
      const byAppId = new Map();
      const byTitle = new Map();
      for (const el of allApps()) {
        const info = appInfo(el);
        const ids = new Set();
        const tid = el.getAttribute('data-tid');
        if (tid) ids.add(tid);
        if (el.id) ids.add(el.id);
        if (info.chatKey?.startsWith('app:')) ids.add(info.chatKey.slice(4));
        for (const id of ids) if (!byAppId.has(id)) byAppId.set(id, el);
        const titleKey = info.title.toLowerCase();
        if (!byTitle.has(titleKey)) byTitle.set(titleKey, el);
      }
      appIndex = { byAppId, byTitle };
      return appIndex;
    };
    return {
      match(tab) {
        if (!tab || typeof tab !== 'object') return null;
        if (tab.chatKey && tab.chatKey.startsWith('app:')) {
          const { byAppId, byTitle } = appsIndex();
          return byAppId.get(tab.chatKey.slice(4)) ||
            (tab.title && byTitle.get(tab.title.toLowerCase())) || null;
        }
        const { byChatKey, byUrl, byTitle } = rowsIndex();
        return (tab.chatKey && byChatKey.get(tab.chatKey)) ||
          (tab.url && byUrl.get(tab.url)) ||
          (tab.title && byTitle.get(tab.title.toLowerCase())) || null;
      },
      unreadFor(el) {
        if (!unreadByElement.has(el)) unreadByElement.set(el, unread(el));
        return unreadByElement.get(el);
      },
    };
  };
  const matchRow = (tab, snapshot) => (snapshot || createTabSnapshot()).match(tab);
  let observedTabs = [];
  let dedicatedView = false;
  let lastReport = '';
  let lastInCall = false;
  // Heavy tab/unread reporting is foreground-only. An explicit tabs:foreground
  // boolean from main wins when present; before any such message (legacy
  // hidden fixture windows start hidden and fire no visibilitychange) it
  // stays allowed until a real visibility transition says otherwise.
  let foregroundFromMain = null;
  let pageHidden = false;
  let heavyTimer = null;
  let callTimer = null;
  let fallbackTimer = null;
  let heavyDirty = true;
  let lastHeavyAt = 0;
  let lastCheapKey = '';
  const HEAVY_DELAY = 100;
  const HEAVY_INTERVAL = 250;
  const CALL_HEAVY_THROTTLE = 5000;
  const FALLBACK_DELAY = 1500;
  const BACKGROUND_FALLBACK_DELAY = 5000;
  const tabsReportAllowed = () => foregroundFromMain !== false && !pageHidden;
  let recoveryAttempt = false;
  let recoveryDelay;
  let recoveryExpiry;
  let recoveryNotice = null;
  const recoveryDelayMS = 2500;
  const recoveryExpiryMS = 3 * 60 * 1000;
  const hasRecoveryAttempt = () => recoveryAttempt;
  const clearRecovery = (reportClear = false) => {
    const wasPending = recoveryAttempt;
    recoveryAttempt = false;
    clearTimeout(recoveryDelay);
    clearTimeout(recoveryExpiry);
    recoveryDelay = undefined;
    recoveryExpiry = undefined;
    recoveryNotice?.remove();
    recoveryNotice = null;
    if (reportClear && wasPending && isTabPage()) {
      // Omit recovery rather than send false: the main-process validator uses
      // an absent recovery flag as the explicit request to remove the record.
      ipcRenderer.send('meeting:state', { inCall: false });
    }
  };
  const focusRecoveryControl = () => {
    const control = recoveryControl();
    // Join and Return are safe to reveal; never steer focus to Leave or to a
    // passive people indicator.
    if (!control || control.kind !== 'control') return false;
    control.element.scrollIntoView({ block: 'center', inline: 'nearest' });
    control.element.focus({ preventScroll: true });
    return true;
  };
  const showRecoveryNotice = () => {
    if (!recoveryAttempt || inCall() || recoveryNotice?.isConnected || !document.body) return;
    recoveryNotice = null;
    const control = recoveryControl();
    const notice = document.createElement('aside');
    notice.id = 'teams-meeting-recovery-notice';
    notice.setAttribute('role', 'region');
    notice.setAttribute('aria-live', 'polite');
    notice.setAttribute('aria-label', 'Meeting recovery');
    notice.style.cssText = 'position:fixed;top:max(16px, env(safe-area-inset-top));right:16px;z-index:2147483647;box-sizing:border-box;max-width:min(360px, calc(100vw - 32px));padding:14px;background:Canvas;color:CanvasText;border:1px solid color-mix(in srgb, CanvasText 24%, transparent);border-radius:8px;box-shadow:0 8px 24px #0004;font:13px/1.4 system-ui, sans-serif;color-scheme:light dark;';
    const message = document.createElement('p');
    message.textContent = control?.kind === 'control'
      ? 'Meeting controls are available.'
      : control?.kind === 'indicator'
        ? 'People are shown in this call, but the meeting stage is not available.'
        : 'Teams is still starting your meeting.';
    message.style.cssText = 'margin:0 0 10px;';
    notice.append(message);
    const buttonStyle = 'min-height:30px;padding:5px 9px;border:1px solid color-mix(in srgb, CanvasText 30%, transparent);border-radius:5px;background:ButtonFace;color:ButtonText;font:inherit;';
    if (control?.kind === 'control') {
      const reveal = document.createElement('button');
      reveal.type = 'button';
      reveal.id = 'teams-meeting-recovery-reveal';
      reveal.textContent = 'Show meeting controls';
      reveal.style.cssText = buttonStyle;
      reveal.addEventListener('click', event => {
        if (!event.isTrusted) return;
        event.preventDefault();
        focusRecoveryControl();
      });
      notice.append(reveal);
    }
    // Keep this escape hatch visible even when a people indicator or native
    // Join/Return control happens to be present. Opening a companion does not
    // dismiss recovery; the user can still Find or Dismiss this attempt.
    const reopen = document.createElement('button');
    reopen.type = 'button';
    reopen.id = 'teams-meeting-recovery-reopen';
    reopen.textContent = 'Open chat in new window';
    reopen.style.cssText = `${buttonStyle}margin-left:${control?.kind === 'control' ? '8px' : '0'};`;
    reopen.addEventListener('click', event => {
      if (!event.isTrusted) return;
      event.preventDefault();
      ipcRenderer.send('meeting:reopen-chat');
    });
    notice.append(reopen);
    const dismiss = document.createElement('button');
    dismiss.type = 'button';
    dismiss.id = 'teams-meeting-recovery-dismiss';
    dismiss.textContent = 'Dismiss';
    dismiss.style.cssText = `${buttonStyle}margin-left:8px;`;
    dismiss.addEventListener('click', event => {
      if (!event.isTrusted) return;
      event.preventDefault();
      clearRecovery(true);
    });
    notice.append(dismiss);
    notice.addEventListener('keydown', event => {
      if (event.key !== 'Escape' || !event.isTrusted) return;
      event.preventDefault();
      clearRecovery(true);
    });
    document.body.append(notice);
    recoveryNotice = notice;
  };
  const beginRecovery = ({ reportIntent = false, immediate = false } = {}) => {
    clearRecovery(false);
    // A chat/group can already contain an unrelated Leave action. During the
    // pending attempt, only a newly rendered fallback Leave is evidence of the
    // meeting stage; established controls must live in a real call toolbar.
    pendingLeaveCandidates = new WeakSet();
    for (const element of document.querySelectorAll(actionControls)) {
      if (isSemanticLeave(element)) pendingLeaveCandidates.add(element);
    }
    recoveryAttempt = true;
    semanticLeaveCheckAt = 0;
    if (reportIntent) {
      const threadId = selectedThreadId();
      if (threadId) ipcRenderer.send('meeting:intent', threadId);
      else ipcRenderer.send('meeting:intent');
      ipcRenderer.send('meeting:state', { inCall: false, recovery: true });
    }
    recoveryDelay = setTimeout(() => showRecoveryNotice(), immediate ? 0 : recoveryDelayMS);
    recoveryExpiry = setTimeout(() => clearRecovery(true), recoveryExpiryMS);
  };
  const reportCall = () => {
    const active = inCall();
    if (active) clearRecovery(false);
    if (active !== lastInCall) {
      lastInCall = active;
      ipcRenderer.send('meeting:state', { inCall: active });
    }
  };
  const clearHeavyTimer = () => {
    if (heavyTimer) { clearTimeout(heavyTimer); heavyTimer = null; }
  };
  // Pending timers are never reset by later mutations: the first change bounds
  // the wait, so continuous DOM churn cannot starve either check, and the
  // observer callback stays a couple of boolean checks. Heavy work is also
  // rate-limited (much stricter during a call; reportTabs re-checks at fire).
  const scheduleHeavy = (urgent = false) => {
    if (!isTabPage() || !tabsReportAllowed()) return;
    if (heavyTimer && !urgent) return;
    clearHeavyTimer();
    let delay = 0;
    if (!urgent) {
      const interval = lastInCall ? CALL_HEAVY_THROTTLE : HEAVY_INTERVAL;
      delay = Math.max(HEAVY_DELAY, interval - (Date.now() - lastHeavyAt));
    }
    heavyTimer = setTimeout(() => { heavyTimer = null; reportTabs(urgent); }, delay);
  };
  const reportTabs = (urgent = false) => {
    if (!isTabPage() || !tabsReportAllowed()) return;
    if (lastInCall && !urgent && Date.now() - lastHeavyAt < CALL_HEAVY_THROTTLE) {
      scheduleHeavy();
      return;
    }
    const snapshot = createTabSnapshot();
    const row = document.querySelector(selected);
    const appEl = !row ? document.querySelector(selectedApp)?.closest(appButtons) : null;
    const header = document.querySelector('[data-tid="chat-title"], [data-tid="channel-header-title"]');
    const info = row ? rowInfo(row) : (appEl ? appInfo(appEl) : { chatKey: null });
    const state = {
      title: header?.textContent?.trim() || (row && info.title) || (appEl && info.title) || document.title,
      url: location.href, chatKey: info.chatKey,
      unread: observedTabs.flatMap(tab => { const match = snapshot.match(tab); return match ? [{ id: tab.id, unread: snapshot.unreadFor(match) }] : []; }),
    };
    lastHeavyAt = Date.now();
    lastCheapKey = `${location.href}\0${document.title}`;
    heavyDirty = false;
    const json = JSON.stringify(state);
    if (json !== lastReport) { lastReport = json; ipcRenderer.send('tabs:page-state', state); }
  };
  // The hangup check is cheap and is never throttled, suppressed, or starved:
  // it runs even while hidden/backgrounded and during a call.
  const checkCall = () => {
    const wasInCall = lastInCall;
    reportCall();
    if (wasInCall && !lastInCall) scheduleHeavy(true);
  };
  const scheduleCallCheck = (delay = HEAVY_DELAY) => {
    if (callTimer) return;
    callTimer = setTimeout(() => { callTimer = null; checkCall(); }, delay);
  };
  const schedule = () => {
    heavyDirty = true;
    scheduleCallCheck();
    scheduleHeavy();
  };
  // Single chained fallback (no setInterval): always re-checks the cheap
  // hangup state, but only re-scans rows/apps when something observable
  // changed (observer-dirty, call transition, or a bare href/title change
  // that no mutation announces, e.g. history.replaceState).
  const armFallback = () => {
    clearTimeout(fallbackTimer);
    const delay = tabsReportAllowed() && !lastInCall ? FALLBACK_DELAY : BACKGROUND_FALLBACK_DELAY;
    fallbackTimer = setTimeout(() => {
      fallbackTimer = null;
      const wasInCall = lastInCall;
      reportCall();
      const cheapKey = `${location.href}\0${document.title}`;
      if (tabsReportAllowed() && (heavyDirty || cheapKey !== lastCheapKey || wasInCall !== lastInCall)) {
        reportTabs(wasInCall && !lastInCall);
      }
      armFallback();
    }, delay);
  };
  ipcRenderer.on('tabs:foreground', (_event, foreground) => {
    if (!isTabPage() || typeof foreground !== 'boolean') return;
    foregroundFromMain = foreground;
    if (foreground) {
      scheduleCallCheck();
      scheduleHeavy(true);
    } else {
      clearHeavyTimer();
      scheduleCallCheck();
    }
  });
  // This capture listener is installed by preload before Teams' target/bubble
  // handlers. It only records a genuine user gesture; it never consumes Meet
  // now, so synchronous window.open calls still receive their user gesture.
  document.addEventListener('click', event => {
    if (!isTabPage() || !event.isTrusted || event.defaultPrevented || !meetNowControl(event)) return;
    beginRecovery({ reportIntent: true });
  }, true);
  ipcRenderer.on('meeting:resolved', () => {
    if (isTabPage()) clearRecovery(false);
  });
  ipcRenderer.on('meeting:recover', () => {
    if (!isTabPage()) return;
    if (inCall()) {
      clearRecovery(false);
      return;
    }
    beginRecovery({ immediate: true });
    focusRecoveryControl();
  });
  window.addEventListener('pagehide', () => {
    clearRecovery(false);
  }, { once: true });
  document.addEventListener('DOMContentLoaded', () => {
    if (!isTabPage()) return;
    new MutationObserver(schedule).observe(document, { subtree: true, childList: true, attributes: true, characterData: true });
    document.addEventListener('visibilitychange', () => {
      const wasHidden = pageHidden;
      pageHidden = document.hidden;
      checkCall();
      if (pageHidden) clearHeavyTimer();
      else if (!wasHidden) scheduleHeavy();
      else scheduleHeavy(true);
    });
    schedule();
    armFallback();
  });
  const rowForEvent = event => {
    if (!(event.target instanceof Element)) return null;
    const row = event.target.closest(rows);
    if (!row) return null;
    const control = event.target.closest('button, [role="button"], [role="menu"], [data-tid*="more" i]');
    return control && control !== row && row.contains(control) ? null : row;
  };
  const appForEvent = event => {
    if (!(event.target instanceof Element)) return null;
    return event.target.closest(appButtons);
  };
  const meetingBlockMessage = () => inCall()
    ? 'In a call — this chat cannot be opened without leaving the meeting.'
    : hasRecoveryAttempt() ? 'Meeting is being started — this chat cannot be opened yet.' : null;
  document.addEventListener('click', event => {
    if (!isTabPage()) return;
    const appBtn = appForEvent(event);
    if (appBtn && event.metaKey && !meetingBlockMessage()) {
      event.preventDefault(); event.stopImmediatePropagation();
      ipcRenderer.send('tabs:open-app', appInfo(appBtn));
      schedule();
      return;
    }
    const row = rowForEvent(event);
    if (!row) return;
    const blockMessage = meetingBlockMessage();
    if (blockMessage) {
      event.preventDefault(); event.stopImmediatePropagation();
      ipcRenderer.send('tabs:hint', blockMessage);
      schedule();
      return;
    }
    if (event.metaKey || dedicatedView) {
      event.preventDefault(); event.stopImmediatePropagation();
      ipcRenderer.send('tabs:open-chat', rowInfo(row));
    } else if (event.detail === 1) ipcRenderer.send('tabs:gesture-start');
    schedule();
  }, true);
  document.addEventListener('dblclick', event => {
    if (!isTabPage()) return;
    const row = rowForEvent(event);
    if (!row) return;
    const blockMessage = meetingBlockMessage();
    if (blockMessage) {
      event.preventDefault(); event.stopImmediatePropagation();
      ipcRenderer.send('tabs:hint', blockMessage);
      schedule();
      return;
    }
    event.preventDefault(); event.stopImmediatePropagation();
    ipcRenderer.send('tabs:open-chat', rowInfo(row), true);
  }, true);
  document.addEventListener('auxclick', event => {
    if (!isTabPage() || event.button !== 1) return;
    const appBtn = appForEvent(event);
    if (appBtn && !meetingBlockMessage()) {
      event.preventDefault(); event.stopImmediatePropagation();
      ipcRenderer.send('tabs:open-app', appInfo(appBtn));
      return;
    }
    const row = rowForEvent(event);
    if (!row) return;
    const blockMessage = meetingBlockMessage();
    if (blockMessage) {
      event.preventDefault(); event.stopImmediatePropagation();
      ipcRenderer.send('tabs:hint', blockMessage);
      return;
    }
    event.preventDefault(); event.stopImmediatePropagation();
    ipcRenderer.send('tabs:open-chat', rowInfo(row));
  }, true);
  ipcRenderer.on('tabs:observe', (_event, tabs, kind) => { observedTabs = Array.isArray(tabs) ? tabs : []; dedicatedView = kind === 'view'; schedule(); });
  ipcRenderer.on('tabs:activate-chat', (_event, tab) => {
    if (!isTabPage() || !tab || typeof tab.id !== 'string') return;
    const blockMessage = meetingBlockMessage();
    if (blockMessage) {
      ipcRenderer.send('tabs:activation-result', tab.id, false);
      ipcRenderer.send('tabs:hint', blockMessage.replace('chat', 'tab'));
      return;
    }
    // A blank tab borrows the current chat until the user picks a row.
    if (tab.chatKey === null && isTabURL(tab.url) &&
        (tab.url === `${new URL(tab.url).origin}/` || (fixtureOrigin && tab.url === location.href.split('#')[0]))) {
      ipcRenderer.send('tabs:activation-result', tab.id, true);
      return;
    }
    const row = matchRow(tab);
    if (row) { row.click(); ipcRenderer.send('tabs:activation-result', tab.id, true); schedule(); return; }
    if (tab.chatKey && tab.url === location.href) {
      ipcRenderer.send('tabs:activation-result', tab.id, false);
      ipcRenderer.send('tabs:hint', 'This chat is not currently available in the sidebar.');
      return;
    }
    if (isTabURL(tab.url) && tab.url !== location.href) {
      const current = new URL(location.href), target = new URL(tab.url);
      if (current.origin + current.pathname + current.search === target.origin + target.pathname + target.search) location.hash = target.hash;
      else location.assign(target.href);
    }
    ipcRenderer.send('tabs:activation-result', tab.id, true);
    schedule();
  });
}
