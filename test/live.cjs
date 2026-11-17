const assert = require('node:assert/strict');
const { app, BrowserWindow, session } = require('electron');
const { mkdtemp, rm } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const { join } = require('node:path');
const { configureSession, configureWebContents, WEB_PREFERENCES } = require('../src/main.cjs');
const { TEAMS_URL } = require('../src/policy.cjs');

let profile;
let window;
app.on('window-all-closed', () => {});

async function run() {
  profile = await mkdtemp(join(tmpdir(), 'teams-live-test-'));
  app.setPath('userData', profile);
  app.setPath('sessionData', profile);
  app.setName('Teams');
  await app.whenReady();
  const teamsSession = session.fromPartition('persist:live-test');
  configureSession(teamsSession);
  const externalOrigins = [];
  const badUserAgents = [];
  teamsSession.webRequest.onBeforeSendHeaders((details, callback) => {
    if (details.resourceType === 'mainFrame' &&
        /\b(?:Electron|Teams)\//i.test(details.requestHeaders['User-Agent'] || '')) {
      badUserAgents.push(new URL(details.url).origin);
    }
    callback({ requestHeaders: details.requestHeaders });
  });
  app.on('browser-window-created', (_event, child) => {
    configureWebContents(child.webContents, {
      openExternal: (url) => externalOrigins.push(new URL(url).origin),
    });
  });
  window = new BrowserWindow({
    show: false,
    webPreferences: { ...WEB_PREFERENCES, partition: 'persist:live-test' },
  });
  await window.loadURL(TEAMS_URL).catch((error) => {
    if (error.code !== 'ERR_ABORTED') throw error;
  });
  const deadline = Date.now() + 60000;
  let stableSince;
  while (Date.now() < deadline) {
    const url = window.webContents.getURL();
    const onLogin = url.startsWith('https://login.microsoftonline.com/');
    const hasEmailInput = onLogin && await window.webContents.executeJavaScript(
      'Boolean(document.querySelector("input[type=email]"))',
    ).catch(() => false);
    if (hasEmailInput) {
      stableSince ??= Date.now();
      if (Date.now() - stableSince >= 15000) break;
    } else {
      stableSince = undefined;
    }
    await new Promise((resolve) => setTimeout(resolve, 500));
  }
  assert.ok(stableSince && Date.now() - stableSince >= 15000,
    'Microsoft sign-in did not remain stable on the email form for 15 seconds');
  assert.deepEqual(externalOrigins, [], 'Sign-in must not open the default browser');
  assert.deepEqual(badUserAgents, [], 'Teams and sign-in windows must use a browser user agent');
  assert.equal(BrowserWindow.getAllWindows().length, 1, 'Sign-in must not create extra windows');
  console.log('Live Teams entry reached a stable Microsoft sign-in form without opening browser windows.');
}

run().then(() => finish(0), (error) => {
  console.error(error);
  return finish(1);
});

async function finish(code) {
  for (const child of BrowserWindow.getAllWindows()) child.destroy();
  try {
    if (app.isReady()) await session.fromPartition('persist:live-test').clearStorageData();
    if (profile) await rm(profile, { recursive: true, force: true });
  } catch (error) {
    console.error('Live test cleanup failed', error);
    code = 1;
  }
  app.exit(code);
}
