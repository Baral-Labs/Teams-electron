const assert = require('node:assert/strict');
const { mkdtemp, rm } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const { join } = require('node:path');
const { app, BrowserWindow, dialog } = require('electron');
const { configureWebContents, configureSession, WEB_PREFERENCES } = require('../src/main.cjs');
const { TEAMS_URL } = require('../src/policy.cjs');

let profile;
let window;
app.on('window-all-closed', () => {});
async function run() {
  profile = await mkdtemp(join(tmpdir(), 'teams-wrapper-smoke-'));
  app.setPath('userData', profile);
  await app.whenReady();
  const opened = [];
  const blocked = [];
  const options = {
    openExternal: (url) => opened.push(url),
    onBlocked: (url) => blocked.push(url),
  };
  let useDefaultBlocking = false;
  app.on('browser-window-created', (_event, child) => {
    configureWebContents(child.webContents, {
      ...options,
      onBlocked: useDefaultBlocking ? undefined : options.onBlocked,
    });
  });
  window = new BrowserWindow({
    show: false,
    webPreferences: { ...WEB_PREFERENCES, partition: 'smoke-test' },
  });
  const testSession = window.webContents.session;
  configureSession(testSession);
  await testSession.protocol.handle('https', (request) => {
    const url = new URL(request.url);
    if (url.pathname === '/redirect') {
      return Response.redirect('https://example.com/from-redirect');
    }
    return new Response('<!doctype html><title>Teams mock</title>', {
      headers: { 'content-type': 'text/html' },
    });
  });
  await window.loadURL(TEAMS_URL);
  assert.equal(await window.webContents.executeJavaScript('typeof require'), 'undefined');
  assert.equal(window.webContents.getLastWebPreferences().sandbox, true);

  async function waitFor(predicate) {
    const deadline = Date.now() + 5000;
    while (!predicate()) {
      if (Date.now() > deadline) throw new Error('Navigation event timed out');
      await new Promise((resolve) => setTimeout(resolve, 25));
    }
  }
  await window.webContents.executeJavaScript(
    'window.open("https://example.com/from-popup", "_blank")',
  );
  await waitFor(() => opened.length === 1);
  await window.webContents.executeJavaScript(
    'location.href = "https://example.com/from-navigation"',
  );
  await waitFor(() => opened.length === 2);
  await window.webContents.executeJavaScript('window.open("ms-teams://meeting")');
  await waitFor(() => blocked.length === 1);
  await window.webContents.executeJavaScript(
    'location.href = "https://login.microsoftonline.com/redirect"',
  );
  await waitFor(() => opened.length === 3);
  assert.deepEqual(opened, [
    'https://example.com/from-popup', 'https://example.com/from-navigation',
    'https://example.com/from-redirect',
  ]);
  assert.deepEqual(blocked, ['ms-teams://meeting']);
  assert.equal(BrowserWindow.getAllWindows().length, 1);
  assert.equal(window.webContents.getURL(), TEAMS_URL);

  await window.webContents.executeJavaScript(
    'window.auth = window.open("about:blank", "auth"); void 0',
  );
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const popup = BrowserWindow.getAllWindows().find((item) => item !== window);
  assert.equal(popup.webContents.getLastWebPreferences().sandbox, true);
  assert.equal(popup.webContents.session, testSession);
  await window.webContents.executeJavaScript(
    'window.auth.location.href = "https://login.microsoftonline.com/signin"',
  );
  await waitFor(() => popup.webContents.getURL() === 'https://login.microsoftonline.com/signin');
  await popup.webContents.executeJavaScript(
    'location.href = "https://example.com/from-auth-popup"',
  );
  await waitFor(() => opened.length === 4);
  assert.equal(opened[3], 'https://example.com/from-auth-popup');

  const originalWarnForPopups = console.warn;
  const popupWarnings = [];
  console.warn = (message) => popupWarnings.push(message);
  try {
    for (let attempt = 0; attempt < 50; attempt++) {
      await window.webContents.executeJavaScript(
        'window.open("https://login.microsoftonline.com/signin", "_blank"); void 0',
      );
    }
    await popup.webContents.executeJavaScript(
      'window.open("about:blank", "_blank"); void 0',
    );
    assert.equal(BrowserWindow.getAllWindows().length, 2, 'Only one auth popup may be open');
    assert.deepEqual(popupWarnings, [
      'Additional Teams or sign-in popup blocked while a popup is open.',
    ]);
  } finally {
    console.warn = originalWarnForPopups;
  }
  popup.close();
  await waitFor(() => BrowserWindow.getAllWindows().length === 1);
  await window.webContents.executeJavaScript(
    'window.open("https://login.microsoftonline.com/signin", "_blank"); void 0',
  );
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  BrowserWindow.getAllWindows().find((item) => item !== window).close();
  await waitFor(() => BrowserWindow.getAllWindows().length === 1);

  useDefaultBlocking = true;
  const probeWindow = new BrowserWindow({
    show: false,
    webPreferences: { ...WEB_PREFERENCES, session: testSession },
  });
  await probeWindow.loadURL(TEAMS_URL);
  const warnings = [];
  const alerts = [];
  const originalWarn = console.warn;
  const originalShowErrorBox = dialog.showErrorBox;
  console.warn = (message) => warnings.push(message);
  dialog.showErrorBox = (title) => alerts.push(title);
  try {
    for (let attempt = 0; attempt < 3; attempt++) {
      await probeWindow.webContents.executeJavaScript(
        'window.open("msteams://meeting?token=do-not-log")',
      );
    }
    await probeWindow.webContents.executeJavaScript(
      'location.href = "msteams://meeting?token=do-not-log"',
    );
    await probeWindow.webContents.executeJavaScript('window.open("unsupported-app://test")');
    await waitFor(() => warnings.length >= 2 || alerts.length > 0);
    assert.deepEqual(alerts, [], 'Blocked protocol probes must not show modal alerts');
    assert.deepEqual(warnings, [
      'Blocked navigation (msteams:): unsupported links are not opened.',
      'Blocked navigation (unsupported-app:): unsupported links are not opened.',
    ]);
    assert.equal(opened.length, 4, 'Blocked links must not reach the external browser');
    assert.equal(probeWindow.webContents.getURL(), TEAMS_URL);
    assert.equal(BrowserWindow.getAllWindows().length, 2, 'Blocked popups must not create windows');
  } finally {
    console.warn = originalWarn;
    dialog.showErrorBox = originalShowErrorBox;
  }
  console.log('Electron smoke test passed: navigation, popup storm protection, isolation, and protocol blocking.');
}

const timeout = setTimeout(() => {
  console.error('Electron smoke test timed out');
  app.exit(1);
}, 30000);

run().then(() => finish(0), (error) => {
  console.error(error);
  return finish(1);
});

async function finish(code) {
  clearTimeout(timeout);
  for (const item of BrowserWindow.getAllWindows()) item.destroy();
  try {
    if (app.isReady()) await require('electron').session.fromPartition('smoke-test').clearStorageData();
    // Remove only the unique temporary profile created by this smoke test.
    if (profile) await rm(profile, { recursive: true, force: true });
  } catch (error) {
    console.error('Smoke test cleanup failed', error);
    code = 1;
  }
  app.exit(code);
}
