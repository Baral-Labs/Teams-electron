const { app, dialog, ipcMain, Menu } = require('electron');
const { pathToFileURL } = require('node:url');
const { join } = require('node:path');
const { TEAMS_URL, isTeamsURL, fixtureOrigin } = require('./policy.cjs');
const { VirtualTabs } = require('./virtual-tabs.cjs');

const shellURL = pathToFileURL(join(__dirname, 'ui', 'tabbar.html')).href;
const controllers = new Set();
let installed = false;

function installIPC() {
  if (installed) return;
  installed = true;
  const shell = event => [...controllers].find(c => !c.window.isDestroyed() && c.window.webContents === event.sender &&
    event.senderFrame && event.senderFrame === event.sender.mainFrame && event.senderFrame.url === shellURL);
  const teamsAny = event => [...controllers].find(c => !c.window.isDestroyed() && !event.sender.isDestroyed() && c.window.getAllTeamsWebContents().includes(event.sender) &&
    event.senderFrame && event.senderFrame === event.sender.mainFrame && (isTeamsURL(event.senderFrame.url) ||
      (c.fixture && fixtureOrigin(event.senderFrame.url) === c.fixture)));
  const teams = event => { const c = teamsAny(event); return c?.window.getTeamsWebContents() === event.sender ? c : null; };
  ipcMain.on('tabbar:ready', event => shell(event)?.publish());
  ipcMain.on('tabbar:action', (event, action, id) => {
    const c = shell(event);
    if (!c || typeof action !== 'string' || action.length > 64 ||
        (id !== undefined && (typeof id !== 'string' || id.length > 100))) return;
    if (action === 'return-meeting' && id !== 'meeting') return;
    c.command(action, id);
  });
  ipcMain.on('tabs:gesture-start', event => {
    const c = teams(event); if (c) c.gesture = { id: c.model.activeId, tab: { ...c.model.active }, time: Date.now() };
  });
  ipcMain.on('tabs:open-chat', (event, data, double) => {
    const c = teams(event); if (!c || !data || typeof data !== 'object') return;
    if (double === true && c.gesture && Date.now() - c.gesture.time < 1500) {
      const tab = c.model.tabs.find(t => t.id === c.gesture.id);
      if (tab) Object.assign(tab, c.gesture.tab);
    }
    c.gesture = null;
    c.open({ ...data, kind: 'chat' }, true);
  });
  ipcMain.on('tabs:open-app', (event, data) => {
    const c = teams(event);
    if (!c || !data || typeof data.chatKey !== 'string' || !data.chatKey.startsWith('app:') || data.chatKey.length > 512) return;
    c.open({ ...data, kind: 'view', url: c.homeURL() }, true);
  });
  ipcMain.on('tabs:page-state', (event, state) => {
    const c = teams(event); if (!c || !state || typeof state !== 'object' || c.pending) return;
    // Never persist an arbitrary URL supplied by a page or a stale navigation.
    const appTab = c.model.active.kind === 'view' && c.model.active.chatKey?.startsWith('app:');
    c.model.update({ ...(appTab && state.chatKey !== c.model.active.chatKey ? {} : { title: state.title }),
      ...(appTab ? {} : { chatKey: state.chatKey }), url: event.sender.getURL() });
    if (Array.isArray(state.unread)) for (const entry of state.unread.slice(0, 100)) {
      const tab = c.model.tabs.find(t => t.id === entry?.id);
      if (tab && typeof entry.unread === 'boolean') tab.unread = entry.unread;
    }
    c.publish();
  });
  ipcMain.on('tabs:activation-result', (event, id, ok) => {
    const c = teams(event); if (!c || typeof id !== 'string' || c.pending?.id !== id) return;
    if (ok !== true) {
      const previous = c.pending.previous;
      if (c.model.tabs.some(tab => tab.id === previous)) {
        c.model.select(previous);
        // Failed chat activation left the primary renderer untouched.
        if (c.model.active.kind === 'view') c.window.showTabView(c.model.active, c.model.active.url);
      }
    }
    c.pending = null; c.publish();
  });
  ipcMain.on('tabs:hint', (event, hint) => {
    const c = teamsAny(event); if (c && typeof hint === 'string') c.hint(hint.slice(0, 200));
  });
}

function createTabController(window, { saved, onChange = () => {}, fixtureOrigin: fixtureOption } = {}) {
  installIPC();
  const contents = window.getPrimaryTeamsWebContents();
  const fixture = fixtureOrigin(fixtureOption);
  const model = new VirtualTabs(saved, { allowURL: url => !!fixture && fixtureOrigin(url) === fixture });
  const c = { window, contents, model, fixture, pending: null, gesture: null,
    primaryTabId: model.active.kind === 'chat' ? model.activeId : null };
  controllers.add(c);
  let serialized = '';
  const foreground = new WeakMap();
  c.meetingStatus = () => {
    const status = window.meetingWindows?.status?.();
    return status === 'active' || status === 'recovery' ? status : '';
  };
  c.protects = target => !!target && !target.isDestroyed() && window.meetingWindows?.protects?.(target) === true;
  c.contentsForTab = id => window.getAllTeamsWebContents().find(target =>
    (window.getTabIdForWebContents?.(target) || (target === contents ? c.primaryTabId : null)) === id);
  c.primaryChatTab = () => model.tabs.find(tab => tab.id === c.primaryTabId && tab.kind === 'chat');
  c.primaryCallProtected = () => !!c.primaryChatTab() && c.protects(contents);
  c.protectedPrimaryTab = id => id === c.primaryTabId && c.primaryCallProtected();
  c.protectedTab = id => c.protects(c.contentsForTab(id));
  c.confirmProtectedTabs = ids => {
    if (!ids.some(c.protectedTab)) return true;
    return dialog.showMessageBoxSync(window, {
      type: 'warning', title: 'Close Meeting Tab?', message: 'Close this meeting tab?',
      detail: 'Closing this tab may end your meeting.',
      buttons: ['Cancel', 'Close Tab'], defaultId: 0, cancelId: 0, noLink: true,
    }) === 1;
  };
  c.blockChatSwitch = tab => {
    if (!tab || tab.kind !== 'chat' || !c.primaryCallProtected()) return false;
    c.revealMeeting(c.primaryTabId, contents);
    if (tab.id !== c.primaryTabId) c.hint('Return to the meeting before switching chats.');
    return true;
  };
  c.publishForeground = (target, force = false) => {
    if (!target || target.isDestroyed()) return;
    const visible = target === window.getTeamsWebContents();
    if (!force && foreground.get(target) === visible) return;
    foreground.set(target, visible);
    target.send('tabs:foreground', visible);
  };
  c.publish = () => {
    if (window.isDestroyed()) return;
    if (model.active.kind === 'chat' && !c.pending) c.primaryTabId = model.activeId;
    const state = { tabs: model.tabs.map(t => ({ ...t })), activeId: model.activeId, meeting: c.meetingStatus() };
    window.webContents.send('tabbar:state', state);
    for (const target of window.getAllTeamsWebContents()) {
      target.send('tabs:observe', state.tabs, target === contents ? 'chat' : 'view');
      c.publishForeground(target);
    }
    const value = JSON.stringify(model.serialize());
    if (value !== serialized) { serialized = value; onChange(model.serialize()); }
  };
  c.publishMeeting = () => c.publish();
  c.hint = message => { if (!window.isDestroyed()) window.webContents.send('tabbar:hint', message); };
  c.homeURL = () => {
    const current = contents.getURL();
    if (fixture && fixtureOrigin(current) === fixture) { const url = new URL(current); url.hash = ''; return url.href; }
    return TEAMS_URL;
  };
  c.activate = (tab, previous) => {
    if (!tab || contents.isDestroyed()) return;
    c.pending = null;
    window.showTabView(tab, tab.url || c.homeURL());
    if (tab.kind === 'view') { c.publish(); return; }
    c.pending = { id: tab.id, previous };
    contents.send('tabs:activate-chat', { ...tab });
    // Auth pages do not run the Teams integration. Do not navigate away from sign-in.
    if (!isTeamsURL(contents.getURL()) && !(fixture && fixtureOrigin(contents.getURL()) === fixture)) { c.pending = null; c.hint('Finish signing in before switching tabs.'); }
    c.publish();
  };
  // The call already owns its renderer. A normal chat activation can click a
  // different row or revert to the previous view if the sidebar disappeared.
  c.revealMeeting = (id, sender) => {
    const tab = model.tabs.find(t => t.id === id) ||
      (sender === contents && model.tabs.find(t => t.kind === 'chat'));
    if (!tab || sender.isDestroyed()) return;
    c.pending = null;
    model.select(tab.id);
    window.showTabView(tab, tab.url);
    c.publish();
  };
  c.activateAfterClose = previous => {
    if (previous === model.activeId) { c.publish(); return; }
    // Removing the visible dedicated view can otherwise make an unrelated
    // virtual chat active. The protected primary already owns its renderer.
    if (model.active.kind === 'chat' && c.primaryCallProtected()) {
      c.revealMeeting(c.primaryTabId, contents);
      return;
    }
    c.activate(model.active, previous);
  };
  c.select = id => {
    const previous = model.activeId;
    const tab = model.tabs.find(item => item.id === id);
    if (!tab || id === previous || c.blockChatSwitch(tab)) return;
    c.activate(model.select(id), previous);
  };
  c.open = (data, deduplicate = false) => {
    const view = data?.kind === 'view' || (typeof data?.chatKey === 'string' && data.chatKey.startsWith('app:'));
    if (!view && c.primaryCallProtected()) {
      c.revealMeeting(c.primaryTabId, contents);
      c.hint('Return to the meeting before switching chats.');
      return;
    }
    const previous = model.activeId;
    const tab = model.open(data, { deduplicate });
    if (tab.id !== previous) c.activate(tab, previous); else c.publish();
  };
  c.command = (action, id) => {
    const tab = model.tabs.find(t => t.id === id);
    const previous = model.activeId;
    switch (action) {
      case 'new': c.open({ kind: 'chat' }); return;
      case 'select': c.select(id); return;
      case 'return-meeting':
        if (id === 'meeting' && c.meetingStatus()) window.meetingWindows?.focusMeeting?.();
        return;
      case 'close': {
        const closed = id || previous;
        if (c.protectedPrimaryTab(closed)) {
          c.hint('Return to the meeting before closing this tab.');
          return;
        }
        if (!c.confirmProtectedTabs([closed])) {
          return;
        }
        if (model.close(closed)) { window.removeTabView(closed); c.activateAfterClose(previous); }
        return;
      }
      case 'close-window-or-tab':
        // Window close owns its confirmation. Prompting here as well makes a
        // secondary window ask twice for the same close operation.
        if (model.tabs.length === 1) window.close();
        else c.command('close', id || previous);
        return;
      case 'pin': if (tab) { model.pin(id, !tab.pinned); c.publish(); } return;
      case 'duplicate': if (tab) c.open({ ...tab, pinned: false }); return;
      case 'force-close': {
        const closed = id || previous;
        if (c.protectedPrimaryTab(closed)) {
          c.hint('Return to the meeting before closing this tab.');
          return;
        }
        if (!c.confirmProtectedTabs([closed])) {
          return;
        }
        if (model.close(closed, true)) { window.removeTabView(closed); c.activateAfterClose(previous); }
        return;
      }
      case 'close-others':
        if (!tab) return;
        if (tab.kind === 'chat' && c.primaryCallProtected()) {
          c.revealMeeting(c.primaryTabId, contents);
          if (tab.id !== c.primaryTabId) {
            c.hint('Return to the meeting before switching chats.');
            return;
          }
        }
        {
          const closing = model.tabs.filter(other => other.id !== id && !other.pinned);
          if (closing.some(other => c.protectedPrimaryTab(other.id))) {
            c.hint('Return to the meeting before closing this tab.');
            return;
          }
          if (!c.confirmProtectedTabs(closing.map(other => other.id))) {
            return;
          }
          for (const other of closing) if (model.close(other.id)) window.removeTabView(other.id);
        }
        model.select(id);
        c.activateAfterClose(previous);
        return;
      case 'reopen': {
        const reopening = model.closedStack.at(-1);
        if (c.blockChatSwitch(reopening)) return;
        const reopened = model.reopen(); if (reopened) c.activate(reopened, previous); return;
      }
      case 'back': {
        const active = window.getTeamsWebContents();
        if (!c.protects(active) && active.navigationHistory.canGoBack()) active.navigationHistory.goBack();
        return;
      }
      case 'forward': {
        const active = window.getTeamsWebContents();
        if (!c.protects(active) && active.navigationHistory.canGoForward()) active.navigationHistory.goForward();
        return;
      }
      case 'reload': { const active = window.getTeamsWebContents(); if (!c.protects(active)) active.reload(); return; }
      case 'hard-reload': { const active = window.getTeamsWebContents(); if (!c.protects(active)) active.reloadIgnoringCache(); return; }
      case 'context':
        if (!tab) return;
        Menu.buildFromTemplate([
          { label: tab.pinned ? 'Unpin Tab' : 'Pin Tab', click: () => c.command('pin', id) },
          { label: 'Duplicate Tab', click: () => c.command('duplicate', id) },
          { type: 'separator' },
          { label: 'Close Tab', click: () => model.tabs.length === 1
            ? c.command('close-window-or-tab', id) : c.command('force-close', id) },
          { label: 'Close Other Tabs', click: () => c.command('close-others', id) },
          { label: 'Reopen Closed Tab', enabled: !!model.closedStack.length, click: () => c.command('reopen') },
        ]).popup({ window }); return;
      default:
        if (/^jump-[1-9]$/.test(action)) {
          const target = model.tabs[Number(action.at(-1)) === 9 ? model.tabs.length - 1 : Number(action.at(-1)) - 1];
          if (target) c.select(target.id);
        } else if (action === 'next' || action === 'previous') {
          const index = model.tabs.findIndex(item => item.id === previous);
          const target = model.tabs[(index + (action === 'next' ? 1 : -1) + model.tabs.length) % model.tabs.length];
          if (target) c.select(target.id);
        }
    }
  };
  const keyHandler = (event, input) => {
    if (input.type !== 'keyDown' || input.alt) return;
    const key = input.key.toLowerCase(); let action;
    if (input.isAutoRepeat) { if (input.meta && !input.control && !input.shift && key === 'q') event.preventDefault(); return; }
    if (input.meta && !input.control) {
      if (key === 'q' && !input.shift) { event.preventDefault(); app.quit(); return; }
      if (key === 't') action = input.shift ? 'reopen' : 'new';
      else if (key === 'w' && !input.shift) action = 'close-window-or-tab';
      else if (/^[1-9]$/.test(key) && !input.shift) action = `jump-${key}`;
      else if (key === '[' || key === '{') action = input.shift ? 'previous' : 'back';
      else if (key === ']' || key === '}') action = input.shift ? 'next' : 'forward';
      else if (key === 'r') action = input.shift ? 'hard-reload' : 'reload';
    } else if (input.control && !input.meta && key === 'tab') action = input.shift ? 'previous' : 'next';
    if (action) { event.preventDefault(); c.command(action); }
  };
  // Cmd+Q is already guarded on the Teams view by configureWebContents.
  window.webContents.on('before-input-event', keyHandler);
  const attach = target => {
    target.on('before-input-event', (event, input) => { if (input.key.toLowerCase() !== 'q') keyHandler(event, input); });
    target.on('did-finish-load', () => {
      if (target === contents && model.active.kind === 'chat') c.pending = null;
      c.publishForeground(target, true);
      c.publish();
    });
  };
  attach(contents);
  window.on('teams-view-created', attach);
  c.restoreActive = () => { if (model.active.kind === 'view') c.activate(model.active, null); };
  window.once('closed', () => controllers.delete(c));
  window.tabController = c;
  return c;
}

module.exports = { createTabController };
