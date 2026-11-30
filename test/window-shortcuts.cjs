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
  window.webContents.sendInputEvent({ type: 'keyDown', keyCode: 'Q', modifiers: ['meta'] });
  window.webContents.sendInputEvent({ type: 'keyUp', keyCode: 'Q', modifiers: ['meta'] });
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
      </nav>`;
  await session.fromPartition('persist:teams').protocol.handle('https', () =>
    new Response(`<title>Teams mock</title><main></main><script>
      setTimeout(() => { document.querySelector('main').innerHTML = ${JSON.stringify(sidebar)}; }, 100);
      </script>`, { headers: { 'content-type': 'text/html' } }));
  start();
  await waitFor(() => BrowserWindow.getAllWindows().length === 1);
  const main = BrowserWindow.getAllWindows()[0];
  await waitFor(() => !main.webContents.isLoading());
  await waitFor(async () => await main.webContents.executeJavaScript(
    '!!document.querySelector("[data-tid=app-bar-wrapper]")',
  ));
  assert.equal(app.getName(), 'Teams');
  assert.equal(trays.length, 0, 'Menu-bar icon must be disabled by default');
  const teamsMenu = Menu.getApplicationMenu().items.find((item) =>
    item.submenu?.items.some((entry) => entry.label === 'New Teams Window')).submenu;
  const newWindow = teamsMenu.items.find((item) => item.label === 'New Teams Window');
  assert.equal(newWindow.accelerator, 'CmdOrCtrl+N');
  assert.ok(teamsMenu.items.some((item) => item.role === 'close'));
  const settingsMenu = Menu.getApplicationMenu().items.find((item) =>
    item.submenu?.items.some((entry) => entry.label === 'Teams Notifications')).submenu;
  const notifications = settingsMenu.items.find((item) => item.label === 'Teams Notifications');
  const login = settingsMenu.items.find((item) => item.label === 'Launch at Login');
  assert.equal(login.enabled, false, 'Source Electron runs must not register themselves at login');
  assert.equal(notifications.checked, true);
  assert.equal(await main.webContents.executeJavaScript('Notification.requestPermission()'), 'granted');
  notifications.click(notifications, main, {});
  assert.equal(JSON.parse(await readFile(join(profile, 'settings.json'), 'utf8')).notificationsEnabled, false);
  assert.equal(loadSettings(profile).notificationsEnabled, false);
  assert.equal(await main.webContents.executeJavaScript('Notification.permission'), 'denied');
  assert.equal(await main.webContents.executeJavaScript('Notification.requestPermission()'), 'denied');
  notifications.click(notifications, main, {});
  assert.equal(await main.webContents.executeJavaScript('Notification.permission'), 'granted');

  main.focus();
  await waitFor(() => main.isFocused());
  const topItem = Menu.getApplicationMenu().getMenuItemById('always-on-top');
  topItem.click(topItem, main, {});
  assert.equal(main.isAlwaysOnTop(), true);
  const zoomIn = Menu.getApplicationMenu().items.find(item => item.label === 'View')
    .submenu.items.find(item => item.label === 'Zoom In');
  zoomIn.click(zoomIn, main, {});
  assert.ok(Math.abs(main.webContents.getZoomFactor() - 1.2) < 0.001);
  main.setSize(1000, 700);
  await waitFor(async () => {
    const state = JSON.parse(await readFile(join(profile, 'settings.json'), 'utf8')).windows['1'];
    return state?.bounds.width === 1000 && state.alwaysOnTop && Math.abs(state.zoom - 1.2) < 0.001;
  });
  assert.deepEqual(loadSettings(profile).windows['1'].bounds, main.getNormalBounds());
  main.focus();
  await waitFor(() => main.isFocused());
  topItem.click(topItem, main, {});
  assert.equal(main.isAlwaysOnTop(), false);

  const promptsBeforeSignIn = closePrompts;
  await main.webContents.executeJavaScript('window.open("https://login.microsoftonline.com/common/oauth2/authorize"); void 0');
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
  assert.equal(await main.webContents.executeJavaScript('typeof window.desktop'), 'undefined');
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
  await waitFor(async () => await diagnostics.webContents.executeJavaScript('document.hidden'));
  const hiddenRequests = metricRequests;
  await new Promise(resolve => setTimeout(resolve, 2200));
  assert.equal(metricRequests, hiddenRequests, 'Monitoring must pause while hidden');
  diagnostics.show();
  await waitFor(() => metricRequests > hiddenRequests);
  await diagnostics.webContents.executeJavaScript('document.getElementById("monitor").click()');
  const stoppedRequests = metricRequests;
  await new Promise(resolve => setTimeout(resolve, 2200));
  assert.equal(metricRequests, stoppedRequests, 'Stopping monitoring must stop sampling');
  diagnostics.close();
  await waitFor(() => diagnostics.isDestroyed());
  app.getAppMetrics = originalGetAppMetrics;

  const returnToMeeting = Menu.getApplicationMenu().getMenuItemById('return-to-meeting');
  assert.equal(returnToMeeting.enabled, false);
  const clickChat = `document.querySelector('[data-tid="app-bar-wrapper"] button span').click()`;
  await main.webContents.executeJavaScript(clickChat);
  assert.equal(await main.webContents.executeJavaScript('window.selectedApp'), 'chat');
  assert.equal(BrowserWindow.getAllWindows().length, 1, 'Ordinary navigation must stay in the same window');

  const originalAsk = systemPreferences.askForMediaAccess;
  systemPreferences.askForMediaAccess = async () => true;
  try {
    await main.webContents.executeJavaScript(`(async () => {
      window.testStream = await navigator.mediaDevices.getUserMedia({ audio: true, video: true });
      const hangup = document.createElement('button');
      hangup.id = 'hangup-button';
      hangup.textContent = 'Leave';
      document.body.append(hangup);
      window.selectedApp = 'meeting';
    })()`);
    await main.webContents.executeJavaScript(clickChat);
    await waitFor(() => BrowserWindow.getAllWindows().length === 2);
    const companion = BrowserWindow.getAllWindows().find(window => window !== main);
    await waitFor(() => !companion.webContents.isLoading());
    await waitFor(async () =>
      await companion.webContents.executeJavaScript('window.selectedApp') === 'chat');
    assert.equal(companion.webContents.session, main.webContents.session);
    assert.ok(Math.abs(main.webContents.getZoomFactor() - 1.2) < 0.001);
    assert.equal(companion.webContents.getZoomFactor(), 1, 'Zoom must be isolated per window');
    assert.equal(await main.webContents.executeJavaScript('window.selectedApp'), 'meeting');
    assert.deepEqual(await main.webContents.executeJavaScript(
      'window.testStream.getTracks().map(track => track.readyState)',
    ), ['live', 'live']);
    assert.equal(returnToMeeting.enabled, true);
    main.hide();
    returnToMeeting.click(returnToMeeting, companion, {});
    await waitFor(() => main.isVisible());

    await main.webContents.executeJavaScript(
      `document.querySelector('[data-tid="ef56c0de-36fc-4ef8-b417-3d82ba9d073c"]').click()`,
    );
    await waitFor(async () =>
      await companion.webContents.executeJavaScript('window.selectedApp') === 'calendar');
    assert.equal(BrowserWindow.getAllWindows().length, 2, 'Sidebar clicks must reuse the companion');
    assert.equal(await companion.webContents.executeJavaScript('window.selectedApp'), 'calendar');
    companion.close();
    await waitFor(() => companion.isDestroyed());
    assert.deepEqual(await main.webContents.executeJavaScript(
      'window.testStream.getTracks().map(track => track.readyState)',
    ), ['live', 'live']);
    await main.webContents.executeJavaScript(`document.getElementById('hangup-button').remove();
      window.testStream.getTracks().forEach(track => track.stop());`);
    await main.webContents.executeJavaScript(clickChat);
    assert.equal(await main.webContents.executeJavaScript('window.selectedApp'), 'chat');
    assert.equal(BrowserWindow.getAllWindows().length, 1, 'Navigation must resume after leaving the meeting view');
  } finally {
    systemPreferences.askForMediaAccess = originalAsk;
  }

  newWindow.click(newWindow, main, {});
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const secondary = BrowserWindow.getAllWindows().find((item) => item !== main);
  await waitFor(() => !secondary.webContents.isLoading());
  closeChoice = 0;
  secondary.close();
  assert.equal(secondary.isDestroyed(), false, 'Cancel must preserve the window');
  closeChoice = 1;
  await secondary.webContents.executeJavaScript(
    'window.onbeforeunload = event => { event.preventDefault(); event.returnValue = "Do not leave"; }; void 0;',
    true,
  );
  let secondaryPrevented = false;
  secondary.webContents.once('will-prevent-unload', () => { secondaryPrevented = true; });
  secondary.close();
  await waitFor(() => secondaryPrevented);
  assert.equal(secondary.isDestroyed(), false, 'Normal window close must respect page unload protection');
  await secondary.webContents.executeJavaScript('window.onbeforeunload = null');
  secondary.close();
  await waitFor(() => secondary.isDestroyed());
  assert.equal(main.isDestroyed(), false);
  main.close();
  await waitFor(() => !main.isVisible());
  assert.equal(main.isDestroyed(), false);
  await main.webContents.executeJavaScript(
    `window.addEventListener("keydown", event => event.preventDefault());
     window.addEventListener("beforeunload", event => {
       event.preventDefault();
       event.returnValue = "Do not leave";
     });`,
    true,
  );
  let unloadPrevented = false;
  main.webContents.on('will-prevent-unload', () => { unloadPrevented = true; });
  pressQuit(main);
  await waitFor(() => main.isVisible());
  assert.equal(main.isVisible(), true);
  assert.equal(main.isDestroyed(), false);
  assert.equal(main.getTitle(), 'Press Cmd+Q again to quit Teams');
  const notice = BrowserWindow.getAllWindows().find(window => window.getTitle() === 'Confirm Quit');
  assert.ok(notice, 'First quit should create a visible reminder without moving focus');
  await waitFor(() => notice.isVisible());
  assert.equal(notice.isFocusable(), false);
  main.webContents.sendInputEvent({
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

run().then(() => finish(0), (error) => {
  console.error(error);
  return finish(1);
});

async function finish(code) {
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
