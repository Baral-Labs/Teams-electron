const assert = require('node:assert/strict');
const { mkdtemp, readFile, writeFile, rm } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const { join } = require('node:path');
const { app, BrowserWindow, dialog, Menu, session, shell, systemPreferences, Tray } = require('electron');
const { start } = require('../src/main.cjs');
const { loadSettings } = require('../src/settings.cjs');

let profile;
let closeChoice = 1;
let closePrompts = 0;
let closeDetail;
app.on('window-all-closed', () => {});
app.commandLine.appendSwitch('use-fake-device-for-media-stream');

async function waitFor(predicate) {
  const deadline = Date.now() + 5000;
  while (!await predicate()) {
    if (Date.now() > deadline) throw new Error('Window shortcut timed out');
    await new Promise((resolve) => setTimeout(resolve, 25));
  }
}

function pressQuit(window) {
  window.getTeamsWebContents().sendInputEvent({ type: 'keyDown', keyCode: 'Q', modifiers: ['meta'] });
  window.getTeamsWebContents().sendInputEvent({ type: 'keyUp', keyCode: 'Q', modifiers: ['meta'] });
}

async function run() {
  profile = await mkdtemp(join(tmpdir(), 'teams-shortcuts-'));
  app.commandLine.appendSwitch('user-data-dir', profile);
  app.setPath('userData', profile);
  app.setPath('sessionData', profile);
  await app.whenReady();
  dialog.showMessageBoxSync = (...args) => {
    const options = args.at(-1);
    if (options.title === 'Repair Teams Preferences') return 0;
    assert.equal(options.title, 'Close Teams Window?');
    closePrompts++;
    closeDetail = options.detail;
    return closeChoice;
  };
  dialog.showErrorBox = (title, message) => { throw new Error(`${title}: ${message}`); };
  await writeFile(join(profile, 'settings.json'), '{damaged');
  const trays = [];
  const setToolTip = Tray.prototype.setToolTip;
  Tray.prototype.setToolTip = function (...args) {
    trays.push(this);
    return setToolTip.apply(this, args);
  };
  let openAtLogin = false;
  app.getLoginItemSettings = () => ({ openAtLogin });
  app.setLoginItemSettings = (settings) => { openAtLogin = settings.openAtLogin; };
  const sidebar = `
      <nav data-tid="app-bar-wrapper">
        <button data-tid="3b64df9d-7e97-4d9c-ac5c-2e0a5d8e6f40"
          onclick="window.selectedApp='chat'"><span>Chat</span></button>
        <button data-tid="ef56c0de-36fc-4ef8-b417-3d82ba9d073c"
          onclick="window.selectedApp='calendar'">Calendar</button>
        <button data-tid="copilot-app" aria-label="Copilot" onclick="window.selectedApp='copilot'; document.querySelector('[data-tid=chat-list]').remove()">Copilot</button>
      </nav>`;
  const chatFixture = `<div data-tid="chat-list">
    <div data-tid="chat-list-item" data-chat-key="sarah" data-title="Sarah Chen" role="treeitem"><a href="#sarah">Sarah Chen</a></div>
    <div data-tid="chat-list-item" data-chat-key="eng" data-title="Engineering" role="treeitem"><a href="#eng">Engineering</a></div>
    <div data-tid="chat-list-item" data-chat-key="ops" data-title="Operations" role="treeitem"><a href="#ops">Operations</a><i data-tid="unread-dot"></i></div>
  </div>`;
  await session.fromPartition('persist:teams').protocol.handle('https', () =>
    new Response(`<title>Teams mock</title><div id="teams-header" style="-webkit-app-region:drag">header</div><main>${chatFixture}</main><script>
      window.__bootNonce = Math.random();
      document.querySelectorAll('[data-chat-key]').forEach(row => row.addEventListener('click', event => {
        event.preventDefault();
        document.querySelectorAll('[data-chat-key]').forEach(item => item.setAttribute('aria-selected', String(item === row)));
        location.hash = row.dataset.chatKey;
        document.title = row.dataset.title + ' | Microsoft Teams';
      }));
      setTimeout(() => { document.querySelector('main').insertAdjacentHTML('beforeend', ${JSON.stringify(sidebar)}); }, 100);
      </script>`, { headers: { 'content-type': 'text/html' } }));
  start();
  await waitFor(() => BrowserWindow.getAllWindows().length === 1);
  const main = BrowserWindow.getAllWindows()[0];
  app.focus({ steal: true });
  // Headless/remote macOS sessions may not grant foreground activation to Electron.
  const nativeFocusedWindow = BrowserWindow.getFocusedWindow;
  BrowserWindow.getFocusedWindow = () => nativeFocusedWindow.call(BrowserWindow) || main;
  await waitFor(() => !main.getTeamsWebContents().isLoading());
  await waitFor(async () => await main.getTeamsWebContents().executeJavaScript(
    '!!document.querySelector("[data-tid=app-bar-wrapper]")',
  ));
  assert.equal(app.getName(), 'Teams');
  assert.equal(trays.length, 0, 'Menu-bar icon must be disabled by default');
  const contents = main.getTeamsWebContents();
  const controller = main.tabController;
  await waitFor(async () => await main.webContents.executeJavaScript('document.querySelectorAll(".tab").length') === 1);
  assert.equal(main.contentView.children.length, 1, 'Only one Teams WebContentsView is mounted');
  assert.equal(main.getTabViewCount(), 1);
  assert.deepEqual(main.contentView.children[0].getBounds(), {
    x: 0, y: 38, width: main.getContentSize()[0], height: main.getContentSize()[1] - 38,
  });
  assert.notEqual(contents.id, main.webContents.id);
  assert.equal(contents.session, session.fromPartition('persist:teams'));
  assert.equal(await main.webContents.executeJavaScript('document.querySelector("#bar").offsetHeight'), 38);
  assert.equal(await contents.executeJavaScript('typeof window.tabbar'), 'undefined');
  const nonce = await contents.executeJavaScript('window.__bootNonce');
  const clickRow = (key, options = {}) => contents.executeJavaScript(`document.querySelector('[data-chat-key="${key}"]')
    .dispatchEvent(new MouseEvent('click', ${JSON.stringify({ bubbles: true, cancelable: true, detail: 1, ...options })}))`);
  await clickRow('sarah');
  await waitFor(() => controller.model.active.chatKey === 'sarah');
  assert.equal(controller.model.active.title, 'Sarah Chen');
  assert.equal(controller.model.tabs.length, 1, 'A single click replaces the active tab');
  await clickRow('eng');
  await waitFor(() => controller.model.active.chatKey === 'eng');
  await contents.executeJavaScript(`(() => { const row = document.querySelector('[data-chat-key="eng"]');
    row.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, detail: 2 }));
    row.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true, detail: 2 })); })()`);
  await waitFor(() => controller.model.tabs.length === 2 && controller.model.active.chatKey === 'eng');
  assert.equal(controller.model.tabs[0].chatKey, 'sarah', 'Double-click preserves the previous tab');
  await clickRow('ops', { metaKey: true });
  await waitFor(() => controller.model.tabs.length === 3 && controller.model.active.chatKey === 'ops');
  await waitFor(() => controller.model.tabs.find(tab => tab.chatKey === 'ops')?.unread);
  const sarah = controller.model.tabs.find(tab => tab.chatKey === 'sarah');
  await main.webContents.executeJavaScript(`document.querySelector('[data-id="${sarah.id}"]').click()`);
  await waitFor(async () => await contents.executeJavaScript('location.hash') === '#sarah');
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce, 'Switching matching rows must not reload Teams');
  await clickRow('ops', { metaKey: true });
  await waitFor(() => controller.model.active.chatKey === 'ops');
  assert.equal(controller.model.tabs.length, 3, 'Opening the same chat focuses its existing tab');
  assert.equal(main.getTabViewCount(), 1);
  await contents.executeJavaScript(`document.querySelector('[data-tid="copilot-app"]').dispatchEvent(new MouseEvent('click', { bubbles:true, cancelable:true, metaKey:true }))`);
  await waitFor(() => controller.model.active.chatKey === 'app:copilot-app');
  const copilotId = controller.model.activeId;
  const copilot = main.getTeamsWebContents();
  assert.equal(main.getTabViewCount(), 2);
  await waitFor(async () => !copilot.isLoading() && await copilot.executeJavaScript('window.selectedApp') === 'copilot');
  assert.equal(await contents.executeJavaScript('location.hash'), '#ops');
  assert.equal(await contents.executeJavaScript('!!document.querySelector("[data-tid=chat-list]")'), true);
  await waitFor(async () => await Promise.all([contents, copilot].map(target => target.executeJavaScript('getComputedStyle(document.getElementById("teams-header")).webkitAppRegion'))).then(styles => styles.every(style => style === 'no-drag')));
  controller.select(sarah.id);
  await waitFor(async () => await contents.executeJavaScript('location.hash') === '#sarah');
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce);
  const copilotView = main.contentView.children.find(view => view.webContents === copilot);
  controller.command('force-close', copilotId);
  await waitFor(() => copilot.isDestroyed());
  assert.equal(main.getTabViewCount(), 1);
  assert.equal(main.contentView.children.includes(copilotView), false);
  controller.select(controller.model.tabs.find(tab => tab.chatKey === 'ops').id);
  await waitFor(() => controller.pending === null);
  const press = (keyCode, modifiers) => {
    const active = main.getTeamsWebContents();
    active.sendInputEvent({ type: 'keyDown', keyCode, modifiers });
    active.sendInputEvent({ type: 'keyUp', keyCode, modifiers });
  };
  press('1', ['meta']);
  await waitFor(() => controller.model.activeId === sarah.id);
  press('9', ['meta']);
  await waitFor(() => controller.model.active.chatKey === 'ops');
  press('Tab', ['control']);
  await waitFor(() => controller.model.activeId === sarah.id);
  press('Tab', ['control', 'shift']);
  await waitFor(() => controller.model.active.chatKey === 'ops');
  for (const key of ['e', 'k', 'g']) {
    let prevented = false;
    contents.emit('before-input-event', { preventDefault: () => { prevented = true; } },
      { type: 'keyDown', key, meta: true, control: false, alt: false, shift: false });
    assert.equal(prevented, false, `Cmd+${key.toUpperCase()} must remain available to Teams`);
  }
  await waitFor(() => !controller.pending);
  // Exercise a different pathname, not just a hash change on the Teams home page.
  await contents.executeJavaScript(`history.replaceState(null, '', '/v2/' + location.hash)`);
  const chatURL = await contents.executeJavaScript('location.href');
  await waitFor(() => controller.model.active.url === chatURL);
  press('T', ['meta']);
  await waitFor(() => controller.model.tabs.length === 4 && !controller.pending && !contents.isLoading());
  assert.equal(contents.getURL(), chatURL, 'Cmd+T must leave the current chat URL alone');
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce, 'Cmd+T must not reload Teams');
  assert.equal(main.getTabViewCount(), 1, 'Cmd+T must reuse the primary chat view');
  assert.equal(controller.model.active.kind, 'chat');
  const newId = controller.model.activeId;
  await main.webContents.executeJavaScript(`window.tabbar.action('pin', '${newId}')`);
  await waitFor(() => controller.model.tabs[0].id === newId && controller.model.active.pinned);
  press('W', ['meta']);
  await new Promise(resolve => setTimeout(resolve, 100));
  assert.equal(controller.model.tabs.length, 4, 'Cmd+W must not close a pinned tab');
  await main.webContents.executeJavaScript(`window.tabbar.action('pin', '${newId}')`);
  await waitFor(() => !controller.model.active.pinned);
  press('W', ['meta']);
  await waitFor(() => controller.model.tabs.length === 3);
  assert.equal(main.getTabViewCount(), 1);
  await waitFor(() => !controller.pending);
  const beforeReopen = contents.getURL();
  press('T', ['meta', 'shift']);
  await waitFor(() => controller.model.tabs.length === 4 && controller.model.activeId === newId);
  assert.equal(main.getTabViewCount(), 1);
  assert.equal(loadSettings(profile).tabs.tabs.length, 4);
  await waitFor(() => !controller.pending);
  assert.equal(contents.getURL(), beforeReopen, 'Reopening a blank tab must not navigate');
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce);
  const returnToMeeting = Menu.getApplicationMenu().getMenuItemById('return-to-meeting');
  const dockReturn = () => app.dock.getMenu().items.find(item => item.label === 'Return to Meeting Window');
  assert.equal(returnToMeeting.enabled, false);
  const previous = controller.model.activeId;
  const absent = controller.model.open({ title: 'Absent', chatKey: 'absent', url: 'https://teams.cloud.microsoft/missing' });
  controller.model.select(previous); controller.publish();
  await contents.executeJavaScript(`const h = document.createElement('button'); h.id = 'hangup-button'; h.textContent = 'Leave'; document.body.append(h)`);
  await waitFor(() => returnToMeeting.enabled);
  assert.equal(dockReturn().enabled, true);
  assert.equal(BrowserWindow.getAllWindows().length, 1, 'Meet Now must not open a window');
  assert.equal(main.getTabViewCount(), 1, 'Meet Now must keep the primary renderer');
  // Simulate Teams unmounting its chat list during the meeting.
  await contents.executeJavaScript(`window.chatList = document.querySelector('[data-tid=chat-list]'); window.chatList.remove()`);
  controller.open({ kind: 'view', chatKey: 'app:copilot-app', title: 'Copilot', url: controller.homeURL() });
  const otherView = controller.model.activeId;
  assert.notEqual(main.getTeamsWebContents(), contents);
  main.hide();
  returnToMeeting.click(returnToMeeting, main, {});
  assert.equal(controller.pending, null, 'Returning to the meeting must not trigger chat activation');
  await waitFor(() => main.isVisible());
  assert.equal(controller.model.activeId, previous, 'Return must reveal the existing meeting without looking up a chat row');
  assert.equal(main.getTeamsWebContents(), contents);
  await contents.executeJavaScript(`document.getElementById('hangup-button').hidden = true`);
  await waitFor(() => !returnToMeeting.enabled);
  // Switch before the debounced Leave report arrives from the hidden primary view.
  await contents.executeJavaScript(`document.getElementById('hangup-button').hidden = false`);
  controller.select(otherView);
  await waitFor(() => returnToMeeting.enabled);
  returnToMeeting.click(returnToMeeting, main, {});
  assert.equal(controller.model.activeId, previous);
  assert.equal(main.getTeamsWebContents(), contents);
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce);
  controller.command('close', otherView);
  await contents.executeJavaScript(`document.querySelector('main').append(window.chatList)`);
  await main.webContents.executeJavaScript(`document.querySelector('[data-id="${absent.id}"]').click()`);
  await waitFor(async () => await main.webContents.executeJavaScript('!document.getElementById("hint").hidden'));
  await waitFor(() => controller.pending === null);
  assert.equal(controller.model.activeId, previous, 'An unavailable tab must not navigate away from a call');
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce);
  assert.equal(await contents.executeJavaScript('!!document.getElementById("hangup-button")'), true);
  await contents.executeJavaScript('document.getElementById("hangup-button").remove()');
  await waitFor(() => !returnToMeeting.enabled);
  assert.equal(dockReturn().enabled, false);
  controller.command('close-others', sarah.id);
  await waitFor(async () => controller.model.tabs.length === 1 && await contents.executeJavaScript('location.hash') === '#sarah');
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce);
  await main.webContents.executeJavaScript(`document.getElementById('drag').dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))`);
  await waitFor(() => controller.model.tabs.length === 2);
  assert.equal(main.getTabViewCount(), 1);
  controller.command('close', controller.model.activeId);
  await waitFor(() => controller.model.tabs.length === 1);
  const teamsMenu = Menu.getApplicationMenu().items.find((item) =>
    item.submenu?.items.some((entry) => entry.label === 'New Teams Window')).submenu;
  const newWindow = teamsMenu.items.find((item) => item.label === 'New Teams Window');
  assert.equal(newWindow.accelerator, 'CmdOrCtrl+N');
  assert.ok(teamsMenu.items.some((item) => item.label === 'Close Tab or Window'));
  const settingsMenu = Menu.getApplicationMenu().items.find((item) =>
    item.submenu?.items.some((entry) => entry.label === 'Teams Notifications')).submenu;
  const notifications = settingsMenu.items.find((item) => item.label === 'Teams Notifications');
  const login = settingsMenu.items.find((item) => item.label === 'Launch at Login');
  assert.equal(login.enabled, false, 'Source Electron runs must not register themselves at login');
  assert.equal(notifications.checked, true);
  assert.equal(await main.getTeamsWebContents().executeJavaScript('Notification.requestPermission()'), 'granted');
  notifications.click(notifications, main, {});
  assert.equal(JSON.parse(await readFile(join(profile, 'settings.json'), 'utf8')).notificationsEnabled, false);
  assert.equal(loadSettings(profile).notificationsEnabled, false);
  assert.equal(await main.getTeamsWebContents().executeJavaScript('Notification.permission'), 'denied');
  assert.equal(await main.getTeamsWebContents().executeJavaScript('Notification.requestPermission()'), 'denied');
  notifications.click(notifications, main, {});
  assert.equal(await main.getTeamsWebContents().executeJavaScript('Notification.permission'), 'granted');

  app.show();
  app.focus({ steal: true });
  main.show();
  main.focus();
  const topItem = Menu.getApplicationMenu().getMenuItemById('always-on-top');
  topItem.click(topItem, main, {});
  assert.equal(main.isAlwaysOnTop(), true);
  const zoomIn = Menu.getApplicationMenu().items.find(item => item.label === 'View')
    .submenu.items.find(item => item.label === 'Zoom In');
  zoomIn.click(zoomIn, main, {});
  assert.ok(Math.abs(main.getTeamsWebContents().getZoomFactor() - 1.2) < 0.001);
  main.setSize(1000, 700);
  assert.deepEqual(main.contentView.children[0].getBounds(), {
    x: 0, y: 38, width: main.getContentSize()[0], height: main.getContentSize()[1] - 38,
  });
  await waitFor(async () => {
    const state = JSON.parse(await readFile(join(profile, 'settings.json'), 'utf8')).windows['1'];
    return state?.bounds.width === 1000 && state.alwaysOnTop && Math.abs(state.zoom - 1.2) < 0.001;
  });
  assert.deepEqual(loadSettings(profile).windows['1'].bounds, main.getNormalBounds());
  main.focus();
  topItem.click(topItem, main, {});
  assert.equal(main.isAlwaysOnTop(), false);

  const promptsBeforeSignIn = closePrompts;
  await main.getTeamsWebContents().executeJavaScript('window.open("https://login.microsoftonline.com/common/oauth2/authorize"); void 0');
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const signIn = BrowserWindow.getAllWindows().find(window => window !== main);
  await waitFor(() => !signIn.webContents.isLoading());
  await signIn.webContents.executeJavaScript('setTimeout(() => window.close(), 50); void 0');
  await waitFor(() => signIn.isDestroyed());
  assert.equal(closePrompts, promptsBeforeSignIn, 'Sign-in callbacks must close their own popup without a call warning');

  const preferencesItem = settingsMenu.items.find(item => item.label === 'Preferences...');
  preferencesItem.click(preferencesItem, main, {});
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const preferences = BrowserWindow.getAllWindows().find(window => window !== main);
  await waitFor(() => !preferences.webContents.isLoading());
  await waitFor(async () => await preferences.webContents.executeJavaScript(
    '!!document.getElementById("version").textContent',
  ));
  assert.equal(await preferences.webContents.executeJavaScript('typeof require'), 'undefined');
  assert.equal(await preferences.webContents.executeJavaScript(
    'document.getElementById("menu-bar-icon").checked',
  ), false);
  await preferences.webContents.executeJavaScript('document.getElementById("menu-bar-icon").click()');
  await waitFor(() => trays.length === 1);
  await waitFor(async () => loadSettings(profile).showMenuBarIcon);
  assert.equal(trays[0].isDestroyed(), false);
  assert.ok(app.dock.getMenu(), 'Dock shortcuts remain available with the icon enabled');
  await preferences.webContents.executeJavaScript('document.getElementById("menu-bar-icon").click()');
  await waitFor(() => trays[0].isDestroyed());
  assert.equal(loadSettings(profile).showMenuBarIcon, false);
  assert.ok(app.dock.getMenu(), 'Dock shortcuts remain available with the icon disabled');
  await preferences.webContents.executeJavaScript('document.getElementById("menu-bar-icon").click()');
  await waitFor(() => trays.length === 2);
  assert.equal(trays[1].isDestroyed(), false);
  await preferences.webContents.executeJavaScript('document.getElementById("menu-bar-icon").click()');
  await waitFor(() => trays[1].isDestroyed());
  Tray.prototype.setToolTip = setToolTip;
  assert.equal(await main.getTeamsWebContents().executeJavaScript('typeof window.desktop'), 'undefined');
  assert.equal(await preferences.webContents.executeJavaScript(
    'window.desktop.diagnostics().then(() => false, error => /rejected/.test(error.message))',
  ), true, 'Preferences must not access the diagnostics-only IPC');
  const systemLinks = [];
  const originalOpenExternal = shell.openExternal;
  shell.openExternal = async url => { systemLinks.push(url); };
  try {
    await preferences.webContents.executeJavaScript('window.desktop.openSystemSettings("camera")');
    assert.deepEqual(systemLinks, ['x-apple.systempreferences:com.apple.preference.security?Privacy_Camera']);
    assert.equal(await preferences.webContents.executeJavaScript(
      'window.desktop.openSystemSettings("https://example.com").then(() => false, () => true)',
    ), true, 'The privileged settings bridge must not accept arbitrary URLs');
    assert.equal(systemLinks.length, 1);
  } finally { shell.openExternal = originalOpenExternal; }

  const packagedDescriptor = Object.getOwnPropertyDescriptor(app, 'isPackaged');
  Object.defineProperty(app, 'isPackaged', { configurable: true, value: true });
  try {
    await preferences.webContents.executeJavaScript('window.desktop.update({launchAtLogin:true})');
    assert.equal(openAtLogin, true);
    assert.equal(login.checked, true);
    await preferences.webContents.executeJavaScript('window.desktop.update({launchAtLogin:false})');
    assert.equal(openAtLogin, false);
    assert.equal(login.checked, false);
  } finally { Object.defineProperty(app, 'isPackaged', packagedDescriptor); }
  await preferences.webContents.executeJavaScript(`(() => {
    const control = document.getElementById('confirm-close');
    control.checked = false;
    control.dispatchEvent(new Event('change'));
  })()`);
  await waitFor(async () => !JSON.parse(await readFile(join(profile, 'settings.json'), 'utf8')).confirmClose);
  assert.equal(Menu.getApplicationMenu().getMenuItemById('confirm-close').checked, false);
  await preferences.webContents.executeJavaScript('window.desktop.update({confirmClose:true})');
  if (process.env.TEAMS_UI_SCREENSHOT) {
    await writeFile(process.env.TEAMS_UI_SCREENSHOT, (await preferences.webContents.capturePage()).toPNG());
  }
  const promptsBeforePreferencesClose = closePrompts;
  preferences.close();
  await waitFor(() => preferences.isDestroyed());
  assert.equal(closePrompts, promptsBeforePreferencesClose, 'Local utility windows should close without a call warning');

  let metricRequests = 0;
  const originalGetAppMetrics = app.getAppMetrics;
  app.getAppMetrics = () => { metricRequests++; return originalGetAppMetrics.call(app); };
  const diagnosticsItem = settingsMenu.items.find(item => item.label === 'Diagnostics...');
  diagnosticsItem.click(diagnosticsItem, main, {});
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const diagnostics = BrowserWindow.getAllWindows().find(window => window !== main);
  await waitFor(() => !diagnostics.webContents.isLoading());
  assert.equal(metricRequests, 0, 'Opening Diagnostics alone must not start monitoring');
  await diagnostics.webContents.executeJavaScript('document.getElementById("monitor").click()');
  await waitFor(async () => await diagnostics.webContents.executeJavaScript(
    'document.querySelectorAll("#metrics tr").length > 0',
  ));
  assert.ok(metricRequests > 0);
  diagnostics.hide();
  if (!nativeFocusedWindow.call(BrowserWindow) && !await diagnostics.webContents.executeJavaScript('document.hidden')) {
    await diagnostics.webContents.executeJavaScript(`Object.defineProperty(document, 'hidden', { configurable: true, value: true }); document.dispatchEvent(new Event('visibilitychange'));`);
  }
  await waitFor(async () => await diagnostics.webContents.executeJavaScript('document.hidden'));
  const hiddenRequests = metricRequests;
  await new Promise(resolve => setTimeout(resolve, 2200));
  assert.equal(metricRequests, hiddenRequests, 'Monitoring must pause while hidden');
  diagnostics.show();
  if (!nativeFocusedWindow.call(BrowserWindow)) await diagnostics.webContents.executeJavaScript(`Object.defineProperty(document, 'hidden', { configurable: true, value: false }); document.dispatchEvent(new Event('visibilitychange'));`);
  await waitFor(() => metricRequests > hiddenRequests);
  await diagnostics.webContents.executeJavaScript('document.getElementById("monitor").click()');
  const stoppedRequests = metricRequests;
  await new Promise(resolve => setTimeout(resolve, 2200));
  assert.equal(metricRequests, stoppedRequests, 'Stopping monitoring must stop sampling');
  diagnostics.close();
  await waitFor(() => diagnostics.isDestroyed());
  app.getAppMetrics = originalGetAppMetrics;

  assert.equal(returnToMeeting.enabled, false);
  const clickChat = `document.querySelector('[data-tid="app-bar-wrapper"] button span').click()`;
  await main.getTeamsWebContents().executeJavaScript(clickChat);
  assert.equal(await main.getTeamsWebContents().executeJavaScript('window.selectedApp'), 'chat');
  assert.equal(BrowserWindow.getAllWindows().length, 1, 'Ordinary navigation must stay in the same window');

  const originalAsk = systemPreferences.askForMediaAccess;
  systemPreferences.askForMediaAccess = async () => true;
  try {
    await main.getTeamsWebContents().executeJavaScript(`(async () => {
      window.testStream = await navigator.mediaDevices.getUserMedia({ audio: true, video: true });
      const hangup = document.createElement('button');
      hangup.id = 'hangup-button';
      hangup.textContent = 'Leave';
      document.body.append(hangup);
      window.selectedApp = 'meeting';
    })()`);
    await main.getTeamsWebContents().executeJavaScript(clickChat);
    await waitFor(() => BrowserWindow.getAllWindows().length === 2);
    const companion = BrowserWindow.getAllWindows().find(window => window !== main);
    await waitFor(() => !companion.getTeamsWebContents().isLoading());
    await waitFor(async () =>
      await companion.getTeamsWebContents().executeJavaScript('window.selectedApp') === 'chat');
    assert.equal(companion.getTeamsWebContents().session, main.getTeamsWebContents().session);
    assert.ok(Math.abs(main.getTeamsWebContents().getZoomFactor() - 1.2) < 0.001);
    assert.equal(companion.getTeamsWebContents().getZoomFactor(), 1, 'Zoom must be isolated per window');
    assert.equal(await main.getTeamsWebContents().executeJavaScript('window.selectedApp'), 'meeting');
    assert.deepEqual(await main.getTeamsWebContents().executeJavaScript(
      'window.testStream.getTracks().map(track => track.readyState)',
    ), ['live', 'live']);
    assert.equal(returnToMeeting.enabled, true);
    main.hide();
    returnToMeeting.click(returnToMeeting, companion, {});
    await waitFor(() => main.isVisible());

    await main.getTeamsWebContents().executeJavaScript(
      `document.querySelector('[data-tid="ef56c0de-36fc-4ef8-b417-3d82ba9d073c"]').click()`,
    );
    await waitFor(async () =>
      await companion.getTeamsWebContents().executeJavaScript('window.selectedApp') === 'calendar');
    assert.equal(BrowserWindow.getAllWindows().length, 2, 'Sidebar clicks must reuse the companion');
    assert.equal(await companion.getTeamsWebContents().executeJavaScript('window.selectedApp'), 'calendar');
    companion.close();
    await waitFor(() => companion.isDestroyed());
    assert.deepEqual(await main.getTeamsWebContents().executeJavaScript(
      'window.testStream.getTracks().map(track => track.readyState)',
    ), ['live', 'live']);
    await main.getTeamsWebContents().executeJavaScript(`document.getElementById('hangup-button').remove();
      window.testStream.getTracks().forEach(track => track.stop());`);
    await waitFor(() => !returnToMeeting.enabled);
    await main.getTeamsWebContents().executeJavaScript(clickChat);
    assert.equal(await main.getTeamsWebContents().executeJavaScript('window.selectedApp'), 'chat');
    assert.equal(BrowserWindow.getAllWindows().length, 1, 'Navigation must resume after leaving the meeting view');
  } finally {
    systemPreferences.askForMediaAccess = originalAsk;
  }

  controller.open({ kind: 'view', chatKey: 'app:copilot-app', title: 'Copilot', url: controller.homeURL() });
  const meetingTab = controller.model.activeId;
  const meetingView = main.getTeamsWebContents();
  await waitFor(async () => !meetingView.isLoading() && await meetingView.executeJavaScript('!!document.querySelector("[data-tid=app-bar-wrapper]")'));
  await meetingView.executeJavaScript(`const hangup = document.createElement('button'); hangup.id = 'hangup-button'; hangup.textContent = 'Leave'; document.body.append(hangup)`);
  await meetingView.executeJavaScript(clickChat);
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const viewCompanion = BrowserWindow.getAllWindows().find(window => window !== main);
  await waitFor(async () => !viewCompanion.getTeamsWebContents().isLoading() && await viewCompanion.getTeamsWebContents().executeJavaScript('window.selectedApp') === 'chat');
  controller.select(sarah.id);
  await waitFor(() => main.getTeamsWebContents() === contents);
  returnToMeeting.click(returnToMeeting, viewCompanion, {});
  await waitFor(() => controller.model.activeId === meetingTab && main.getTeamsWebContents() === meetingView);
  assert.equal(await meetingView.executeJavaScript('!!document.getElementById("hangup-button")'), true);
  viewCompanion.close();
  await waitFor(() => viewCompanion.isDestroyed());
  controller.command('force-close', meetingTab);
  await waitFor(() => meetingView.isDestroyed());
  await waitFor(() => !returnToMeeting.enabled);

  newWindow.click(newWindow, main, {});
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const secondary = BrowserWindow.getAllWindows().find((item) => item !== main);
  await waitFor(() => !secondary.getTeamsWebContents().isLoading());
  const secondaryPrimary = secondary.getPrimaryTeamsWebContents();
  await secondaryPrimary.executeJavaScript(`document.body.insertAdjacentHTML('beforeend', '<button id="hangup-button">Leave</button>')`);
  await waitFor(() => returnToMeeting.enabled);
  closeChoice = 0;
  secondary.close();
  assert.match(closeDetail, /Leave control/, 'Warn specifically about the detected meeting');
  await secondaryPrimary.executeJavaScript(`document.getElementById('hangup-button').hidden = true`);
  await waitFor(() => !returnToMeeting.enabled);
  assert.equal(secondary.isDestroyed(), false, 'Cancel must preserve the window');
  closeChoice = 1;
  const secondaryChatId = secondary.tabController.model.activeId;
  secondary.tabController.open({ kind: 'view', chatKey: 'app:copilot-app', title: 'Copilot', url: secondary.tabController.homeURL() });
  const secondaryTabId = secondary.tabController.model.activeId;
  const secondaryView = secondary.getTeamsWebContents();
  await waitFor(() => !secondaryView.isLoading());
  secondary.tabController.select(secondaryChatId);
  await waitFor(() => secondary.getTeamsWebContents() === secondaryPrimary);
  await secondary.getTeamsWebContents().executeJavaScript(
    'window.onbeforeunload = event => { event.preventDefault(); event.returnValue = "Do not leave"; }; void 0;',
    true,
  );
  let secondaryPrevented = false;
  secondary.getTeamsWebContents().once('will-prevent-unload', () => { secondaryPrevented = true; });
  secondary.close();
  await waitFor(() => secondaryPrevented);
  assert.equal(secondary.isDestroyed(), false, 'Normal window close must respect page unload protection');
  await waitFor(() => secondaryView.isDestroyed());
  secondary.tabController.select(secondaryTabId);
  const recreated = secondary.getTeamsWebContents();
  assert.notEqual(recreated, secondaryView, 'A view closed before an unload veto must be lazily recreated');
  secondary.tabController.select(secondaryChatId);
  await secondary.getTeamsWebContents().executeJavaScript('window.onbeforeunload = null');
  secondary.close();
  await waitFor(() => secondary.isDestroyed());
  assert.equal(recreated.isDestroyed(), true);
  assert.equal(secondaryPrimary.isDestroyed(), true);
  assert.equal(main.isDestroyed(), false);
  press('W', ['meta']);
  await waitFor(() => !main.isVisible());
  assert.equal(main.isDestroyed(), false);
  await main.getTeamsWebContents().executeJavaScript(
    `window.addEventListener("keydown", event => event.preventDefault());
     window.addEventListener("beforeunload", event => {
       event.preventDefault();
       event.returnValue = "Do not leave";
     });`,
    true,
  );
  let unloadPrevented = false;
  main.getTeamsWebContents().on('will-prevent-unload', () => { unloadPrevented = true; });
  pressQuit(main);
  await waitFor(() => main.isVisible());
  assert.equal(main.isVisible(), true);
  assert.equal(main.isDestroyed(), false);
  assert.equal(main.getTitle(), 'Press Cmd+Q again to quit Teams');
  assert.equal(await main.webContents.executeJavaScript('document.getElementById("quit").hidden'), false);
  const notice = BrowserWindow.getAllWindows().find(window => window.getTitle() === 'Confirm Quit');
  assert.ok(notice, 'First quit should create a visible reminder without moving focus');
  await waitFor(() => notice.isVisible());
  assert.equal(notice.isFocusable(), false);
  main.getTeamsWebContents().sendInputEvent({
    type: 'keyDown', keyCode: 'Q', modifiers: ['meta', 'isautorepeat'],
  });
  await new Promise((resolve) => setTimeout(resolve, 50));
  assert.equal(main.isDestroyed(), false, 'Holding Cmd+Q must not count as a second press');
  await new Promise((resolve) => setTimeout(resolve, 3100));
  assert.match(main.getTitle(), /^Teams - Window \d+$/);
  pressQuit(main);
  await waitFor(() => main.getTitle() === 'Press Cmd+Q again to quit Teams');
  assert.equal(main.isDestroyed(), false, 'An expired first attempt must not quit');
  const quit = new Promise((resolve) => {
    app.once('will-quit', (event) => {
      event.preventDefault();
      resolve();
    });
  });
  pressQuit(main);
  await quit;
  assert.equal(unloadPrevented, true, 'Confirmed quit must bypass a page blocking unload');
  console.log('Window menu, close behavior and quit confirmation verified.');
}

const timeout = setTimeout(() => { console.error('Window shortcut test timed out'); app.exit(1); }, 45000);
run().then(() => finish(0), (error) => {
  console.error(error);
  return finish(1);
});

async function finish(code) {
  clearTimeout(timeout);
  for (const window of BrowserWindow.getAllWindows()) window.destroy();
  try {
    if (app.isReady()) await session.fromPartition('persist:teams').clearStorageData();
    if (profile) await rm(profile, { recursive: true, force: true, maxRetries: 3, retryDelay: 100 });
  } catch (error) {
    console.error('Shortcut test cleanup failed', error);
    code = 1;
  }
  app.exit(code);
}
