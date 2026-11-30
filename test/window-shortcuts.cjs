const assert = require('node:assert/strict');
const { mkdtemp, readFile, rm } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const { join } = require('node:path');
const { app, BrowserWindow, Menu, session, systemPreferences } = require('electron');
const { start } = require('../src/main.cjs');
const { loadSettings } = require('../src/settings.cjs');

let profile;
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
  const teamsMenu = Menu.getApplicationMenu().items.find((item) =>
    item.submenu?.items.some((entry) => entry.label === 'New Teams Window')).submenu;
  const newWindow = teamsMenu.items.find((item) => item.label === 'New Teams Window');
  assert.equal(newWindow.accelerator, 'CmdOrCtrl+N');
  assert.ok(teamsMenu.items.some((item) => item.role === 'close'));
  const settingsMenu = Menu.getApplicationMenu().items.find((item) =>
    item.submenu?.items.some((entry) => entry.label === 'Teams Notifications')).submenu;
  const notifications = settingsMenu.items.find((item) => item.label === 'Teams Notifications');
  const login = settingsMenu.items.find((item) => item.label === 'Launch at Login');
  login.click(login, main, {});
  assert.equal(openAtLogin, true);
  login.click(login, main, {});
  assert.equal(openAtLogin, false);
  assert.equal(notifications.checked, true);
  assert.equal(await main.webContents.executeJavaScript('Notification.requestPermission()'), 'granted');
  notifications.click(notifications, main, {});
  assert.equal(JSON.parse(await readFile(join(profile, 'settings.json'), 'utf8')).notificationsEnabled, false);
  assert.equal(loadSettings(profile).notificationsEnabled, false);
  assert.equal(await main.webContents.executeJavaScript('Notification.permission'), 'denied');
  assert.equal(await main.webContents.executeJavaScript('Notification.requestPermission()'), 'denied');
  notifications.click(notifications, main, {});
  assert.equal(await main.webContents.executeJavaScript('Notification.permission'), 'granted');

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
    if (profile) await rm(profile, { recursive: true, force: true });
  } catch (error) {
    console.error('Shortcut test cleanup failed', error);
    code = 1;
  }
  app.exit(code);
}
