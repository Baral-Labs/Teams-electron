const assert = require('node:assert/strict');
const { mkdtemp, rm } = require('node:fs/promises');
const { createServer } = require('node:http');
const { tmpdir } = require('node:os');
const { join } = require('node:path');
const { app, BrowserWindow, dialog, Notification, session, systemPreferences } = require('electron');
const {
  configureWebContents, configureSession, createTeamsWindow, sendTestNotification,
  requestMediaPermissions, WEB_PREFERENCES, isCreatingShell,
} = require('../src/main.cjs');
const { TEAMS_URL } = require('../src/policy.cjs');
const { createTabController } = require('../src/tab-controller.cjs');

let profile;
let window;
let server;
app.on('window-all-closed', () => {});
app.commandLine.appendSwitch('use-fake-device-for-media-stream');
async function run() {
  profile = await mkdtemp(join(tmpdir(), 'teams-wrapper-smoke-'));
  app.setPath('userData', profile);
  app.setPath('sessionData', profile);
  app.setName('Teams');
  await app.whenReady();
  const opened = [];
  const blocked = [];
  const options = {
    openExternal: (url) => opened.push(url),
    onBlocked: (url) => blocked.push(url),
  };
  let iframeLoaded = false;
  let useDefaultBlocking = false;
  app.on('browser-window-created', (_event, child) => {
    if (isCreatingShell()) return;
    configureWebContents(child.webContents, {
      ...options,
      onBlocked: useDefaultBlocking ? undefined : options.onBlocked,
    });
  });
  const testSession = session.fromPartition('smoke-test');
  configureSession(testSession);
  const requestUserAgents = [];
  server = createServer((request, response) => {
    requestUserAgents.push(request.headers['user-agent']);
    response.writeHead(200, { 'content-type': 'text/html' });
    response.end(request.url.startsWith('/tabs') ? `<!doctype html><title>Fixture</title>
      <div id="teams-header" style="-webkit-app-region: drag; app-region: drag;"><button id="waffle">9 dots</button><input id="search" /></div>
      <div data-tid="app-bar-wrapper"><button data-tid="copilot-app" aria-label="Copilot, 2 unread">Copilot</button></div>
      <div data-tid="chat-list-item" role="treeitem" data-chat-key="a" data-title="Alpha"><a href="#a">Alpha</a></div>
      <div data-tid="chat-list-item" role="treeitem" data-chat-key="b" data-title="Beta"><a href="#b">Beta</a></div>
      <script>window.__bootNonce = Math.random(); document.querySelectorAll('[data-chat-key]').forEach(row => row.onclick = event => {
        event.preventDefault(); document.querySelectorAll('[data-chat-key]').forEach(item => item.setAttribute('aria-selected', String(item === row)));
        document.querySelectorAll('[data-tid="app-bar-wrapper"] button').forEach(btn => btn.removeAttribute('aria-pressed'));
        location.hash = row.dataset.chatKey; document.title = row.dataset.title;
      }); document.querySelector('[data-tid="copilot-app"]').onclick = () => {
       document.querySelectorAll('[data-chat-key]').forEach(item => item.setAttribute('aria-selected', 'false'));
         document.querySelector('[data-tid="copilot-app"]').setAttribute('aria-pressed', 'true');
         document.querySelectorAll('[data-chat-key]').forEach(item => item.remove());
        location.hash = 'copilot'; document.title = 'Copilot';
      };</script>` : '<!doctype html><title>User agent check</title>');
  });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  const testServerURL = `http://127.0.0.1:${server.address().port}/`;
  window = new BrowserWindow({
    show: false,
    webPreferences: { ...WEB_PREFERENCES, partition: 'smoke-test' },
  });
  await testSession.protocol.handle('https', (request) => {
    const url = new URL(request.url);
    if (url.pathname === '/redirect') {
      return Response.redirect('https://example.com/from-redirect');
    }
    if (url.pathname === '/iframe-test') {
      return new Response('<iframe src="https://login.microsoftonline.com/iframe-redirect"></iframe>', {
        headers: { 'content-type': 'text/html' },
      });
    }
    if (url.pathname === '/iframe-redirect') {
      return Response.redirect('https://example.com/iframe-destination');
    }
    if (url.pathname === '/iframe-destination') iframeLoaded = true;
    return new Response('<!doctype html><title>Teams mock</title>', {
      headers: { 'content-type': 'text/html' },
    });
  });
  await window.loadURL(testServerURL);
  await window.loadURL(TEAMS_URL);
  assert.equal(await window.webContents.executeJavaScript('typeof require'), 'undefined');
  assert.equal(window.webContents.getLastWebPreferences().sandbox, true);

  async function waitFor(predicate) {
    const deadline = Date.now() + 5000;
    while (!await predicate()) {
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
  await popup.loadURL(testServerURL);
  await window.webContents.executeJavaScript(
    'window.auth.location.href = "https://login.microsoftonline.com/signin"',
  );
  await waitFor(() => popup.webContents.getURL() === 'https://login.microsoftonline.com/signin');
  assert.ok(requestUserAgents.length >= 2);
  assert.ok(requestUserAgents.every((agent) => agent && !/\b(?:Electron|Teams)\//i.test(agent)),
    'Both main and popup requests must use the browser user agent');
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
      'Additional sign-in popup blocked by the popup limit.',
    ]);
    await window.webContents.executeJavaScript(
      'window.open("https://teams.cloud.microsoft/meeting", "_blank", "width=480,height=360"); void 0',
    );
    await waitFor(() => BrowserWindow.getAllWindows().length === 3);
    const meetingPopup = BrowserWindow.getAllWindows().find(item => item !== window && item !== popup);
    assert.deepEqual(meetingPopup.getSize(), [480, 360], 'Teams popup dimensions must not be overwritten');
    for (let attempt = 0; attempt < 20; attempt++) {
      await window.webContents.executeJavaScript(
        'window.open("https://teams.cloud.microsoft/meeting", "_blank"); void 0',
      );
    }
    assert.equal(BrowserWindow.getAllWindows().length, 3,
      'A meeting popup can coexist with sign-in without allowing a Teams popup storm');
    meetingPopup.close();
    await waitFor(() => BrowserWindow.getAllWindows().length === 2);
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

  await probeWindow.loadURL('https://teams.cloud.microsoft/iframe-test');
  await waitFor(() => iframeLoaded || opened.length > 4);
  assert.equal(iframeLoaded, true, 'Embedded auth redirects must stay in the iframe');
  assert.equal(opened.length, 4, 'Embedded redirects must not open the default browser');

  await probeWindow.loadURL(TEAMS_URL);
  const mediaRequests = [];
  let mediaRequestInFlight = false;
  let denyCamera = false;
  const originalAskForMediaAccess = systemPreferences.askForMediaAccess;
  systemPreferences.askForMediaAccess = async (type) => {
    assert.equal(mediaRequestInFlight, false, 'macOS permission prompts must not overlap');
    mediaRequestInFlight = true;
    mediaRequests.push(type);
    await new Promise((resolve) => setTimeout(resolve, 10));
    mediaRequestInFlight = false;
    return !(denyCamera && type === 'camera');
  };
  try {
    const result = await probeWindow.webContents.executeJavaScript(`navigator.mediaDevices
      .getUserMedia({audio: true, video: true})
      .then(stream => {
        const kinds = stream.getTracks().map(track => track.kind).sort();
        stream.getTracks().forEach(track => track.stop());
        return kinds;
      }, error => ({error: error.name}))`);
    assert.deepEqual(result, ['audio', 'video']);
    assert.deepEqual(mediaRequests, ['microphone', 'camera']);

    denyCamera = true;
    const deniedByMacOS = await probeWindow.webContents.executeJavaScript(`navigator.mediaDevices
      .getUserMedia({video: true})
      .then(stream => { stream.getTracks().forEach(track => track.stop()); return 'allowed'; },
        error => error.name)`);
    assert.equal(deniedByMacOS, 'NotAllowedError');
    assert.deepEqual(mediaRequests, ['microphone', 'camera', 'camera']);

    await probeWindow.loadURL('https://example.com/');
    const denied = await probeWindow.webContents.executeJavaScript(`navigator.mediaDevices
      .getUserMedia({audio: true})
      .then(stream => { stream.getTracks().forEach(track => track.stop()); return 'allowed'; },
        error => error.name)`);
    assert.equal(denied, 'NotAllowedError');
    assert.deepEqual(mediaRequests, ['microphone', 'camera', 'camera'], 'Untrusted pages must not request macOS access');
  } finally {
    systemPreferences.askForMediaAccess = originalAskForMediaAccess;
  }

  let concurrentPrompts = 0;
  const simultaneousTypes = [];
  systemPreferences.askForMediaAccess = async type => {
    assert.equal(concurrentPrompts++, 0, 'Requests from different windows must share one prompt queue');
    simultaneousTypes.push(type);
    await new Promise(resolve => setTimeout(resolve, 10));
    concurrentPrompts--;
    return true;
  };
  try {
    assert.deepEqual(await Promise.all([
      requestMediaPermissions(['camera', 'microphone']),
      requestMediaPermissions(['microphone', 'camera']),
    ]), [true, true]);
    assert.deepEqual(simultaneousTypes, ['camera', 'microphone'],
      'Concurrent requests for the same device must share the native request');
    systemPreferences.askForMediaAccess = async () => { throw new Error('Permission service failed'); };
    await assert.rejects(requestMediaPermissions(['camera']), /Permission service failed/);
    systemPreferences.askForMediaAccess = async () => true;
    assert.equal(await requestMediaPermissions(['camera']), true, 'A failed prompt must not stall later requests');
  } finally {
    systemPreferences.askForMediaAccess = originalAskForMediaAccess;
  }

  const teamsSession = session.fromPartition('persist:teams');
  configureSession(teamsSession);
  teamsSession.protocol.handle('https', () => new Response('<title>Teams mock</title>', {
    headers: { 'content-type': 'text/html' },
  }));
  const callWindow = createTeamsWindow(false, undefined, options);
  const chatWindow = createTeamsWindow(false, undefined, options);
  await Promise.all([callWindow.getTeamsWebContents().loadURL(TEAMS_URL), chatWindow.getTeamsWebContents().loadURL(TEAMS_URL)]);
  await waitFor(() => !callWindow.webContents.isLoading() && !chatWindow.webContents.isLoading());
  assert.match(callWindow.webContents.getURL(), /tabbar\.html$/);
  assert.equal(callWindow.contentView.children.length, 1);
  assert.equal(callWindow.getTeamsWebContents().session, chatWindow.getTeamsWebContents().session);
  assert.notEqual(callWindow.getTitle(), chatWindow.getTitle());
  assert.match(callWindow.getTitle(), /Window 1$/);
  assert.match(chatWindow.getTitle(), /Window 2$/);
  systemPreferences.askForMediaAccess = async () => true;
  try {
    await callWindow.getTeamsWebContents().executeJavaScript(`navigator.mediaDevices
      .getUserMedia({audio: true, video: true})
      .then(stream => { window.testStream = stream; })`);
    await chatWindow.getTeamsWebContents().loadURL('https://teams.cloud.microsoft/chat');
    assert.equal(callWindow.getTeamsWebContents().getURL(), TEAMS_URL);
    assert.deepEqual(await callWindow.getTeamsWebContents().executeJavaScript(
      'window.testStream.getTracks().map(track => track.readyState)',
    ), ['live', 'live']);
    await chatWindow.getTeamsWebContents().executeJavaScript(
      'window.open("https://example.com/second-window", "_blank")',
    );
    await waitFor(() => opened.length === 5);
    assert.equal(opened[4], 'https://example.com/second-window');
    chatWindow.close();
    assert.equal(callWindow.isDestroyed(), false);
    assert.deepEqual(await callWindow.getTeamsWebContents().executeJavaScript(
      'window.testStream.getTracks().map(track => track.readyState)',
    ), ['live', 'live']);
    await callWindow.getTeamsWebContents().executeJavaScript(
      'window.testStream.getTracks().forEach(track => track.stop())',
    );
  } finally {
    systemPreferences.askForMediaAccess = originalAskForMediaAccess;
    if (!chatWindow.isDestroyed()) chatWindow.destroy();
    if (!callWindow.isDestroyed()) callWindow.destroy();
  }
  const fixtureOrigin = new URL(testServerURL).origin;
  const fixture = createTeamsWindow(false, undefined, { ...options, fixtureOrigin });
  const fixtureTabs = createTabController(fixture, { fixtureOrigin });
  await fixture.getTeamsWebContents().loadURL(`${fixtureOrigin}/tabs`);
  const fixtureContents = fixture.getTeamsWebContents();
  const nonce = await fixtureContents.executeJavaScript('window.__bootNonce');
  await fixtureContents.executeJavaScript('document.querySelector("[data-chat-key=a]").click()');
  await waitFor(() => fixtureTabs.model.active.chatKey === 'a');
  await fixtureContents.executeJavaScript(`document.querySelector('[data-chat-key=b]').dispatchEvent(
    new MouseEvent('click', { bubbles: true, cancelable: true, metaKey: true }))`);
  await waitFor(() => fixtureTabs.model.tabs.length === 2 && fixtureTabs.model.active.chatKey === 'b');
  assert.equal(fixture.getTabViewCount(), 1);
  fixtureTabs.select(fixtureTabs.model.tabs[0].id);
  await waitFor(async () => await fixtureContents.executeJavaScript('location.hash') === '#a');
  assert.equal(await fixtureContents.executeJavaScript('window.__bootNonce'), nonce);
  await fixtureContents.executeJavaScript(`document.querySelector('[data-tid="copilot-app"]').dispatchEvent(
    new MouseEvent('click', { bubbles: true, cancelable: true, metaKey: true }))`);
  await waitFor(() => fixtureTabs.model.tabs.length === 3 && fixtureTabs.model.active.chatKey === 'app:copilot-app' && fixtureTabs.model.active.title === 'Copilot');
  const copilotTab = fixtureTabs.model.active;
  assert.equal(copilotTab.kind, 'view');
  assert.equal(fixture.getTabViewCount(), 2);
  const copilot = fixture.getTeamsWebContents();
  assert.notEqual(copilot, fixtureContents);
  await waitFor(async () => !copilot.isLoading() && await copilot.executeJavaScript('location.hash') === '#copilot');
  assert.equal(await fixtureContents.executeJavaScript('location.hash'), '#a');
  assert.equal(await fixtureContents.executeJavaScript('document.querySelectorAll("[data-chat-key]").length'), 2);
  await waitFor(async () => await copilot.executeJavaScript('getComputedStyle(document.getElementById("teams-header")).webkitAppRegion') === 'no-drag');
  fixtureTabs.select(fixtureTabs.model.tabs[0].id);
  await waitFor(async () => await fixtureContents.executeJavaScript('location.hash') === '#a');
  await fixtureContents.executeJavaScript(`document.querySelector('[data-tid="copilot-app"]').dispatchEvent(
    new MouseEvent('click', { bubbles: true, cancelable: true, metaKey: true }))`);
  await waitFor(() => fixtureTabs.model.activeId === copilotTab.id);
  assert.equal(fixtureTabs.model.tabs.length, 3);
  assert.equal(fixture.getTeamsWebContents(), copilot);
  assert.equal(await fixtureContents.executeJavaScript('window.__bootNonce'), nonce);
  assert.equal(await fixture.webContents.executeJavaScript('document.getElementById("empty")'), null);
  await waitFor(async () => await fixtureContents.executeJavaScript('getComputedStyle(document.getElementById("teams-header")).webkitAppRegion') === 'no-drag');
  fixture.setSize(1000, 700);
  for (const view of fixture.contentView.children) assert.deepEqual(view.getBounds(), {
    x: 0, y: 38, width: fixture.getContentSize()[0], height: Math.max(0, fixture.getContentSize()[1] - 38),
  });
  const copilotView = fixture.contentView.children.find(view => view.webContents === copilot);
  fixtureTabs.command('close', copilotTab.id);
  await waitFor(() => copilot.isDestroyed());
  assert.equal(fixture.getTabViewCount(), 1);
  assert.equal(fixture.contentView.children.includes(copilotView), false);
  fixtureTabs.command('reopen');
  const reopened = fixture.getTeamsWebContents();
  assert.notEqual(reopened, copilot);
  await waitFor(async () => !reopened.isLoading() && await reopened.executeJavaScript('location.hash') === '#copilot');
  fixtureTabs.command('close', copilotTab.id);
  await waitFor(() => reopened.isDestroyed());
  await fixtureContents.executeJavaScript(`document.querySelector('[data-tid="copilot-app"]').dispatchEvent(
    new MouseEvent('auxclick', { bubbles: true, cancelable: true, button: 1 }))`);
  await waitFor(() => fixtureTabs.model.active.chatKey === 'app:copilot-app');
  const middleClickApp = fixture.getTeamsWebContents();
  await waitFor(async () => !middleClickApp.isLoading() && await middleClickApp.executeJavaScript('location.hash') === '#copilot');
  fixtureTabs.command('close', fixtureTabs.model.activeId);
  await waitFor(() => middleClickApp.isDestroyed());
  await fixtureContents.executeJavaScript('document.querySelector("[data-chat-key=b]").click()');
  await waitFor(async () => await fixtureContents.executeJavaScript('location.hash') === '#b');
  assert.equal(await fixtureContents.executeJavaScript('window.__bootNonce'), nonce);
  await fixture.webContents.executeJavaScript('document.querySelector("[data-action=new]").click()');
  await waitFor(() => fixtureTabs.model.active.kind === 'view');
  const newContents = fixture.getTeamsWebContents();
  const newTab = fixtureTabs.model.activeId;
  assert.equal(fixture.getTabViewCount(), 2);
  await waitFor(async () => !newContents.isLoading() && await newContents.executeJavaScript('!!document.querySelector("[data-chat-key=b]")'));
  await newContents.executeJavaScript('document.querySelector("[data-chat-key=b]").click()');
  await waitFor(() => fixture.getTeamsWebContents() === fixtureContents && fixtureTabs.model.active.kind === 'chat');
  assert.equal(await fixtureContents.executeJavaScript('location.hash'), '#b');
  assert.equal(fixture.getTabViewCount(), 2);
  fixtureTabs.command('close', newTab);
  await waitFor(() => newContents.isDestroyed());
  assert.equal(fixture.getTabViewCount(), 1);
  fixtureTabs.open({ chatKey: 'missing', title: 'Missing', url: `${fixtureOrigin}/tabs?fallback` });
  await waitFor(() => fixtureContents.getURL() === `${fixtureOrigin}/tabs?fallback` && !fixtureContents.isLoading());
  assert.notEqual(await fixtureContents.executeJavaScript('window.__bootNonce'), nonce,
    'An unavailable chat can fall back to navigation outside a call');
  fixture.destroy();
  const saved = { tabs: [
    { id: 'chat', kind: 'chat', url: `${fixtureOrigin}/tabs`, chatKey: 'a' },
    ...Array.from({ length: 10 }, (_, i) => ({ id: `view-${i}`, kind: 'view', url: `${fixtureOrigin}/tabs`, chatKey: i === 0 ? 'app:copilot-app' : null })),
  ], activeId: 'chat' };
  const restored = createTeamsWindow(false, undefined, { ...options, fixtureOrigin });
  const restoredTabs = createTabController(restored, { saved, fixtureOrigin });
  await restored.getPrimaryTeamsWebContents().loadURL(`${fixtureOrigin}/tabs`);
  restoredTabs.restoreActive();
  assert.equal(restored.getTabViewCount(), 1, 'Inactive restored views must remain lazy');
  restoredTabs.select('view-0');
  assert.equal(restored.getTabViewCount(), 2);
  const restoredApp = restored.getTeamsWebContents();
  await waitFor(async () => !restoredApp.isLoading() && await restoredApp.executeJavaScript('location.hash') === '#copilot');
  restoredTabs.command('close-others', 'chat');
  await waitFor(() => restoredApp.isDestroyed());
  assert.equal(restored.getTabViewCount(), 1);
  restored.destroy();
  const activeRestored = createTeamsWindow(false, undefined, { ...options, fixtureOrigin });
  const activeTabs = createTabController(activeRestored, { saved: { ...saved, activeId: 'view-0' }, fixtureOrigin });
  await activeRestored.getPrimaryTeamsWebContents().loadURL(`${fixtureOrigin}/tabs`);
  activeTabs.restoreActive();
  assert.equal(activeRestored.getTabViewCount(), 2, 'The active restored view is created immediately');
  const activeRestoredContents = activeRestored.getTeamsWebContents();
  await waitFor(async () => !activeRestoredContents.isLoading() && await activeRestoredContents.executeJavaScript('location.hash') === '#copilot');
  activeRestored.destroy();
  await waitFor(() => activeRestoredContents.isDestroyed());
  const originalNotificationShow = Notification.prototype.show;
  const originalNotificationSupported = Notification.isSupported;
  const originalNotificationError = dialog.showErrorBox;
  let notification;
  let focusCount = 0;
  const notificationErrors = [];
  Notification.isSupported = () => true;
  Notification.prototype.show = function () { notification = this; };
  dialog.showErrorBox = (title, message) => notificationErrors.push({ title, message });
  try {
    sendTestNotification(() => { focusCount++; });
    assert.equal(notification.title, 'Teams');
    assert.match(notification.body, /Test notification/);
    notification.emit('click', {});
    assert.equal(focusCount, 1);
    notification.emit('failed', {}, 'Native delivery failed');
    assert.deepEqual(notificationErrors, [{
      title: 'Test notification failed', message: 'Native delivery failed',
    }]);
  } finally {
    Notification.prototype.show = originalNotificationShow;
    Notification.isSupported = originalNotificationSupported;
    dialog.showErrorBox = originalNotificationError;
  }
  console.log('Electron smoke test passed: navigation, permissions, notifications, and independent Teams windows.');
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
    if (server) await new Promise((resolve, reject) => server.close((error) => error ? reject(error) : resolve()));
    if (app.isReady()) await require('electron').session.fromPartition('smoke-test').clearStorageData();
    // Remove only the unique temporary profile created by this smoke test.
    if (profile) await rm(profile, { recursive: true, force: true });
  } catch (error) {
    console.error('Smoke test cleanup failed', error);
    code = 1;
  }
  app.exit(code);
}
