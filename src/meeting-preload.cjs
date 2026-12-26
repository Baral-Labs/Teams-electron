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
    if (!appButton || !inCall()) return;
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
      if (document.getElementById('hangup-button')?.getClientRects().length) {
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
  const inCall = () => {
    const el = document.getElementById('hangup-button');
    return !!(el && el.getClientRects().length && getComputedStyle(el).visibility !== 'hidden');
  };
  const cleanLabel = value => (value || '').trim().replace(/\s+/g, ' ').replace(/,\s*\d+\s+unread\b.*$/i, '').replace(/\s*\([^)]*(?:ctrl|cmd|alt|shift)[^)]*\)\s*$/i, '').trim();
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
  const matchRow = tab => {
    if (tab.chatKey && tab.chatKey.startsWith('app:')) {
      const appId = tab.chatKey.slice(4);
      const apps = allApps();
      return apps.find(el => el.getAttribute('data-tid') === appId || el.id === appId || appInfo(el).chatKey === tab.chatKey) ||
        (tab.title && apps.find(el => appInfo(el).title.toLowerCase() === tab.title.toLowerCase())) || null;
    }
    const candidates = allRows();
    return (tab.chatKey && candidates.find(row => rowInfo(row).chatKey === tab.chatKey || row.getAttribute('data-tid') === tab.chatKey)) ||
      (tab.url && candidates.find(row => (row.matches('a[href]') || row.querySelector('a[href]')) && rowInfo(row).url === tab.url)) ||
      (tab.title && candidates.find(row => rowInfo(row).title.toLowerCase() === tab.title.toLowerCase()));
  };
  let observedTabs = [];
  let dedicatedView = false;
  let reportTimer;
  let lastReport = '';
  let lastInCall = false;
  const reportCall = () => {
    const active = inCall();
    if (active !== lastInCall) {
      lastInCall = active;
      ipcRenderer.send('meeting:state', { inCall: active });
    }
  };
  const report = () => {
    if (!isTabPage()) return;
    // Share the debounced observer and periodic fallback with tab reporting.
    reportCall();
    const row = document.querySelector(selected);
    const appEl = !row ? document.querySelector(selectedApp)?.closest(appButtons) : null;
    const header = document.querySelector('[data-tid="chat-title"], [data-tid="channel-header-title"]');
    const info = row ? rowInfo(row) : (appEl ? appInfo(appEl) : { chatKey: null });
    const state = {
      title: header?.textContent?.trim() || (row && info.title) || (appEl && info.title) || document.title,
      url: location.href, chatKey: info.chatKey,
      unread: observedTabs.flatMap(tab => { const match = matchRow(tab); return match ? [{ id: tab.id, unread: !!unread(match) }] : []; }),
    };
    const json = JSON.stringify(state);
    if (json !== lastReport) { lastReport = json; ipcRenderer.send('tabs:page-state', state); }
  };
  const schedule = () => { clearTimeout(reportTimer); reportTimer = setTimeout(report, 100); };
  document.addEventListener('DOMContentLoaded', () => {
    if (!isTabPage()) return;
    new MutationObserver(schedule).observe(document, { subtree: true, childList: true, attributes: true, characterData: true });
    schedule();
    setInterval(report, 1500);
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
  document.addEventListener('click', event => {
    if (!isTabPage()) return;
    const appBtn = appForEvent(event);
    if (appBtn && event.metaKey && !inCall()) {
      event.preventDefault(); event.stopImmediatePropagation();
      ipcRenderer.send('tabs:open-app', appInfo(appBtn));
      schedule();
      return;
    }
    const row = rowForEvent(event);
    if (!row) return;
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
    event.preventDefault(); event.stopImmediatePropagation();
    ipcRenderer.send('tabs:open-chat', rowInfo(row), true);
  }, true);
  document.addEventListener('auxclick', event => {
    if (!isTabPage() || event.button !== 1) return;
    const appBtn = appForEvent(event);
    if (appBtn && !inCall()) {
      event.preventDefault(); event.stopImmediatePropagation();
      ipcRenderer.send('tabs:open-app', appInfo(appBtn));
      return;
    }
    const row = rowForEvent(event);
    if (!row) return;
    event.preventDefault(); event.stopImmediatePropagation();
    ipcRenderer.send('tabs:open-chat', rowInfo(row));
  }, true);
  ipcRenderer.on('tabs:observe', (_event, tabs, kind) => { observedTabs = Array.isArray(tabs) ? tabs : []; dedicatedView = kind === 'view'; schedule(); });
  ipcRenderer.on('tabs:activate-chat', (_event, tab) => {
    if (!isTabPage() || !tab || typeof tab.id !== 'string') return;
    // A blank tab borrows the current chat until the user picks a row.
    if (tab.chatKey === null && isTabURL(tab.url) &&
        (tab.url === `${new URL(tab.url).origin}/` || (fixtureOrigin && tab.url === location.href.split('#')[0]))) {
      ipcRenderer.send('tabs:activation-result', tab.id, true);
      return;
    }
    const row = matchRow(tab);
    if (row) { row.click(); ipcRenderer.send('tabs:activation-result', tab.id, true); schedule(); return; }
    if (inCall()) { ipcRenderer.send('tabs:activation-result', tab.id, false); ipcRenderer.send('tabs:hint', 'In a call — this tab cannot be opened without leaving the meeting.'); return; }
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
