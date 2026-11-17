const assert = require('node:assert/strict');
const { mkdtemp, readFile, rm } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const { join } = require('node:path');
const { app, BrowserWindow, Menu, session } = require('electron');
const { start } = require('../src/main.cjs');
const { loadSettings } = require('../src/settings.cjs');

let profile;
app.on('window-all-closed', () => {});

async function waitFor(predicate) {
  const deadline = Date.now() + 5000;
  while (!predicate()) {
    if (Date.now() > deadline) throw new Error('Window shortcut timed out');
    await new Promise((resolve) => setTimeout(resolve, 25));
  }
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
  await session.fromPartition('persist:teams').protocol.handle('https', () =>
    new Response('<title>Teams mock</title>', { headers: { 'content-type': 'text/html' } }));
  start();
  await waitFor(() => BrowserWindow.getAllWindows().length === 1);
  const main = BrowserWindow.getAllWindows()[0];
  await waitFor(() => !main.webContents.isLoading());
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

  newWindow.click(newWindow, main, {});
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const secondary = BrowserWindow.getAllWindows().find((item) => item !== main);
  await waitFor(() => !secondary.webContents.isLoading());
  secondary.close();
  await waitFor(() => secondary.isDestroyed());
  assert.equal(main.isDestroyed(), false);
  main.close();
  await waitFor(() => !main.isVisible());
  assert.equal(main.isDestroyed(), false);
  console.log('Window menu and close behavior verified.');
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
