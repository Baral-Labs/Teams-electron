const { app, ipcMain, Menu } = require('electron');
const { pathToFileURL } = require('node:url');
const { join } = require('node:path');
const { isTeamsURL, fixtureOrigin } = require('./policy.cjs');
const { VirtualTabs } = require('./virtual-tabs.cjs');

const shellURL = pathToFileURL(join(__dirname, 'ui', 'tabbar.html')).href;
const controllers = new Set();
let installed = false;

function installIPC() {
  if (installed) return;
  installed = true;
  const shell = event => [...controllers].find(c => !c.window.isDestroyed() && c.window.webContents === event.sender &&
    event.senderFrame && event.senderFrame === event.sender.mainFrame && event.senderFrame.url === shellURL);
  const teams = event => [...controllers].find(c => !c.window.isDestroyed() && !c.contents.isDestroyed() && c.contents === event.sender &&
    event.senderFrame && event.senderFrame === event.sender.mainFrame && (isTeamsURL(event.senderFrame.url) ||
      (c.fixture && fixtureOrigin(event.senderFrame.url) === c.fixture)));
  ipcMain.on('tabbar:ready', event => shell(event)?.publish());
  ipcMain.on('tabbar:action', (event, action, id) => shell(event)?.command(action, id));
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
    c.open(data, true);
  });
  ipcMain.on('tabs:page-state', (event, state) => {
    const c = teams(event); if (!c || !state || typeof state !== 'object' || c.pending) return;
    // Never persist an arbitrary URL supplied by a page or a stale navigation.
    c.model.update({ title: state.title, chatKey: state.chatKey, url: event.sender.getURL() });
    if (Array.isArray(state.unread)) for (const entry of state.unread.slice(0, 100)) {
      const tab = c.model.tabs.find(t => t.id === entry?.id);
      if (tab && typeof entry.unread === 'boolean') tab.unread = entry.unread;
    }
    c.publish();
  });
  ipcMain.on('tabs:activation-result', (event, id, ok) => {
    const c = teams(event); if (!c || !c.pending || c.pending.id !== id) return;
    if (ok !== true) {
      const previous = c.pending.previous;
      if (!c.model.tabs.some(tab => tab.id === previous)) {
        const index = c.model.closedStack.findLastIndex(tab => tab.id === previous);
        if (index >= 0) { c.model.tabs.push(c.model.closedStack.splice(index, 1)[0]); c.model.sort(); }
      }
      c.model.select(previous);
    }
    c.pending = null; c.publish();
  });
  ipcMain.on('tabs:hint', (event, hint) => {
    const c = teams(event); if (c && typeof hint === 'string') c.hint(hint.slice(0, 200));
  });
}

function createTabController(window, { saved, onChange = () => {}, fixtureOrigin: fixtureOption } = {}) {
  installIPC();
  const contents = window.getTeamsWebContents();
  const fixture = fixtureOrigin(fixtureOption);
  const model = new VirtualTabs(saved, { allowURL: url => !!fixture && fixtureOrigin(url) === fixture });
  const c = { window, contents, model, fixture, pending: null, gesture: null };
  controllers.add(c);
  let serialized = '';
  c.publish = () => {
    if (window.isDestroyed()) return;
    const state = { tabs: model.tabs.map(t => ({ ...t })), activeId: model.activeId };
    window.webContents.send('tabbar:state', state);
    if (!contents.isDestroyed()) contents.send('tabs:observe', state.tabs);
    const value = JSON.stringify(model.serialize());
    if (value !== serialized) { serialized = value; onChange(model.serialize()); }
  };
  c.hint = message => { if (!window.isDestroyed()) window.webContents.send('tabbar:hint', message); };
  c.activate = (tab, previous) => {
    if (!tab || contents.isDestroyed()) return;
    c.pending = { id: tab.id, previous };
    contents.send('tabs:activate-chat', { ...tab });
    // Auth pages do not run the Teams integration. Do not navigate away from sign-in.
    if (!isTeamsURL(contents.getURL()) && !(fixture && fixtureOrigin(contents.getURL()) === fixture)) { c.pending = null; c.hint('Finish signing in before switching tabs.'); }
    c.publish();
  };
  c.select = id => { const previous = model.activeId; if (id === previous || !model.tabs.some(t => t.id === id)) return; c.activate(model.select(id), previous); };
  c.open = (data, deduplicate = false) => { const previous = model.activeId; const tab = model.open(data, { deduplicate }); if (tab.id !== previous) c.activate(tab, previous); else c.publish(); };
  c.command = (action, id) => {
    const tab = model.tabs.find(t => t.id === id);
    const previous = model.activeId;
    switch (action) {
      case 'new': c.open({}); return;
      case 'select': c.select(id); return;
      case 'close': if (model.close(id || previous)) { if (previous !== model.activeId) c.activate(model.active, previous); else c.publish(); } return;
      case 'close-window-or-tab':
        if (model.tabs.length === 1) window.close();
        else c.command('close', previous);
        return;
      case 'pin': if (tab) { model.pin(id, !tab.pinned); c.publish(); } return;
      case 'duplicate': if (tab) c.open({ ...tab, pinned: false }); return;
      case 'force-close': if (model.close(id, true)) { if (previous !== model.activeId) c.activate(model.active, previous); else c.publish(); } return;
      case 'close-others':
        if (!tab) return;
        for (const other of [...model.tabs]) if (other.id !== id && !other.pinned) model.close(other.id);
        model.select(id);
        if (previous !== id) c.activate(model.active, previous); else c.publish();
        return;
      case 'reopen': { const reopened = model.reopen(); if (reopened) c.activate(reopened, previous); return; }
      case 'back': if (contents.navigationHistory.canGoBack()) contents.navigationHistory.goBack(); return;
      case 'forward': if (contents.navigationHistory.canGoForward()) contents.navigationHistory.goForward(); return;
      case 'reload': contents.reload(); return;
      case 'hard-reload': contents.reloadIgnoringCache(); return;
      case 'context':
        if (!tab) return;
        Menu.buildFromTemplate([
          { label: tab.pinned ? 'Unpin Tab' : 'Pin Tab', click: () => c.command('pin', id) },
          { label: 'Duplicate Tab', click: () => c.command('duplicate', id) },
          { type: 'separator' },
          { label: 'Close Tab', click: () => model.tabs.length === 1 ? window.close() : c.command('force-close', id) },
          { label: 'Close Other Tabs', click: () => c.command('close-others', id) },
          { label: 'Reopen Closed Tab', enabled: !!model.closedStack.length, click: () => c.command('reopen') },
        ]).popup({ window }); return;
      default:
        if (/^jump-[1-9]$/.test(action)) { const target = model.jump(Number(action.at(-1))); if (target?.id !== previous) c.activate(target, previous); }
        else if (action === 'next' || action === 'previous') { const target = model.cycle(action === 'next' ? 1 : -1); if (target.id !== previous) c.activate(target, previous); }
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
  contents.on('before-input-event', (event, input) => { if (input.key.toLowerCase() !== 'q') keyHandler(event, input); });
  contents.on('did-finish-load', () => { c.pending = null; c.publish(); });
  window.once('closed', () => controllers.delete(c));
  window.tabController = c;
  return c;
}

module.exports = { createTabController };
