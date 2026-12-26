const assert = require('node:assert/strict');
const { mkdtemp, rm, writeFile } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const { join } = require('node:path');
const { app, BrowserWindow, session } = require('electron');
const { configureMeetingWindows } = require('../src/meeting-windows.cjs');
const { configurePopups } = require('../src/popups.cjs');

let profile;
let testPreload;
const windows = new Set();

app.on('window-all-closed', () => {});

async function waitFor(predicate) {
  const deadline = Date.now() + 5000;
  while (!await predicate()) {
    if (Date.now() > deadline) throw new Error('Meeting recovery test timed out');
    await new Promise(resolve => setTimeout(resolve, 25));
  }
}

async function makeWindow(pathname, options = {}) {
  const window = new BrowserWindow({ show: false, webPreferences: {
    partition: 'persist:meeting-recovery-test', sandbox: true, contextIsolation: true, preload: testPreload,
  } });
  windows.add(window);
  window.once('closed', () => windows.delete(window));
  if (options.tab) {
    window.getTabIdForWebContents = contents => contents === window.webContents ? 'source-tab' : null;
    window.tabController = {
      revealMeeting: (...args) => { window.revealed = args; },
      hint: message => { window.hint = message; },
    };
  }
  window.getTeamsWebContents = () => window.webContents;
  await window.loadURL(`https://teams.cloud.microsoft${pathname}`);
  return window;
}

async function send(contents, channel, state) {
  await contents.executeJavaScript(`window.postMessage(${JSON.stringify({ channel, state })}, '*')`);
}

async function openPopup(contents, url) {
  const existing = new Set(BrowserWindow.getAllWindows());
  await contents.executeJavaScript(`void window.open(${JSON.stringify(url)})`);
  await waitFor(() => BrowserWindow.getAllWindows().some(window => !existing.has(window)));
  const popup = BrowserWindow.getAllWindows().find(window => !existing.has(window));
  windows.add(popup);
  return popup;
}

async function run() {
  profile = await mkdtemp(join(tmpdir(), 'teams-meeting-recovery-'));
  app.setPath('userData', profile);
  app.setPath('sessionData', profile);
  await app.whenReady();
  testPreload = join(profile, 'fixture-preload.cjs');
  await writeFile(testPreload, `
    const { ipcRenderer } = require('electron');
    window.addEventListener('message', event => {
      const message = event.data;
      if (!message || event.source !== window || typeof message.channel !== 'string') return;
      ipcRenderer.send('meeting:' + message.channel, message.state);
    });
    ipcRenderer.on('meeting:recover', () => { document.body.dataset.recovered = 'yes'; });
    ipcRenderer.on('meeting:resolved', () => { document.body.dataset.resolved = 'yes'; });
    ipcRenderer.on('meeting:recover-hint', (_event, message) => { document.body.dataset.hint = message; });
  `);
  const teamsSession = session.fromPartition('persist:meeting-recovery-test');
  await teamsSession.protocol.handle('https', request => new Response(`
    <!doctype html><title>Mock Teams</title><body data-url="${request.url}">Mock Teams</body>
  `, { headers: { 'content-type': 'text/html' } }));

  const changes = [];
  const companions = [];
  const meetingWindows = configureMeetingWindows({
    openWindow: () => {
      const companion = new BrowserWindow({ show: false, webPreferences: {
        partition: 'persist:meeting-recovery-test', sandbox: true, contextIsolation: true, preload: testPreload,
      } });
      companion.getTeamsWebContents = () => companion.webContents;
      companions.push(companion); windows.add(companion);
      companion.once('closed', () => windows.delete(companion));
      // The fallback itself owns this navigation; the source is never reloaded.
      companion.loadURL('https://teams.cloud.microsoft/').catch(() => {});
      return companion;
    },
    reportError: (title, error) => { throw new Error(`${title}: ${error.message}`); },
    onChange: () => changes.push(true),
  });

  const source = await makeWindow('/chats/engineering', { tab: true });
  const sourceURL = source.webContents.getURL();
  await send(source.webContents, 'state', { inCall: false, recovery: true });
  await waitFor(() => meetingWindows.status() === 'recovery');
  assert.equal(meetingWindows.hasMeeting(), true);
  assert.equal(meetingWindows.inCall(source), false);
  assert.equal(meetingWindows.protects(source.webContents), true);

  await send(source.webContents, 'reopen-chat');
  await waitFor(() => companions.length === 1 && companions[0].webContents.getURL() === sourceURL);
  await send(source.webContents, 'reopen-chat');
  await new Promise(resolve => setTimeout(resolve, 50));
  assert.equal(companions.length, 1, 'Recovery fallback must lazily reuse one companion');
  assert.equal(source.webContents.getURL(), sourceURL, 'Fallback must not reload its source renderer');
  assert.equal(companions[0].webContents.session, source.webContents.session);

  const live = await makeWindow('/calls/live');
  await send(live.webContents, 'state', { inCall: true });
  await waitFor(() => meetingWindows.status() === 'active');
  assert.equal(meetingWindows.inCall(live), true);
  assert.equal(meetingWindows.diagnostics().stageSeen, 1,
    'The first transition to a live stage must be counted');
  await send(live.webContents, 'state', { inCall: true });
  await new Promise(resolve => setTimeout(resolve, 50));
  assert.equal(meetingWindows.diagnostics().stageSeen, 1,
    'A duplicate live-stage report must not be counted again');
  live.minimize();
  meetingWindows.focusMeeting();
  await waitFor(() => !live.isMinimized());
  assert.equal(source.revealed, undefined, 'A live popup must beat a recovery source');

  await send(live.webContents, 'state', { inCall: false, recovery: false });
  await waitFor(() => meetingWindows.status() === 'recovery');
  meetingWindows.focusMeeting();
  await waitFor(async () => await source.webContents.executeJavaScript('document.body.dataset.recovered') === 'yes');
  assert.deepEqual(source.revealed, ['source-tab', source.webContents]);

  // A visible stage in the fallback resolves its opener's recovery record.
  await send(companions[0].webContents, 'state', { inCall: true });
  await waitFor(() => meetingWindows.protects(source.webContents) === false);
  await waitFor(async () => await source.webContents.executeJavaScript('document.body.dataset.resolved') === 'yes');
  await send(companions[0].webContents, 'state', { inCall: false, recovery: false });
  await waitFor(() => meetingWindows.status() === '');

  // Sidebar companions must not turn a recovery renderer into an active call.
  await send(source.webContents, 'state', { inCall: false, recovery: true });
  await send(source.webContents, 'open-companion', '12345678-1234-1234-1234-123456789abc');
  await waitFor(() => companions.length === 2);
  assert.equal(meetingWindows.status(), 'recovery');

  const popupEvents = [];
  const popupOptions = {
    webPreferences: { partition: 'persist:meeting-recovery-test', sandbox: true, contextIsolation: true, preload: testPreload },
    launch: () => { throw new Error('Unexpected external launch'); },
    blocked: () => { throw new Error('Unexpected blocked popup'); },
    onCreated: (popup, details) => {
      windows.add(popup);
      popupEvents.push({ popup, details });
      meetingWindows.popupCreated?.(details);
    },
  };
  configurePopups(source.webContents, popupOptions);

  // An auth popup must not consume a Teams meeting intent. The subsequent
  // Teams popup is associated with its source and resolves that recovery.
  await source.webContents.executeJavaScript('document.body.dataset.resolved = ""');
  await send(source.webContents, 'intent', '19:abc@thread.v2');
  await openPopup(source.webContents, 'https://login.microsoftonline.com/common/oauth2/authorize');
  const meetingPopup = await openPopup(source.webContents, 'https://teams.cloud.microsoft/calls/live');
  await waitFor(() => popupEvents.some(event => event.popup === meetingPopup && event.details?.meeting));
  // Before the popup reports a live stage, Find meeting must still return to
  // this real, linked Teams prejoin popup instead of replacing source recovery.
  meetingPopup.minimize();
  await waitFor(() => meetingPopup.isMinimized());
  meetingWindows.focusMeeting();
  await waitFor(() => !meetingPopup.isMinimized() && meetingPopup.isVisible());
  assert.equal(meetingWindows.protects(source.webContents), true,
    'A prejoin popup must leave source recovery and its fallback available');
  await send(source.webContents, 'reopen-chat');
  await waitFor(() => companions.length === 3,
    'Source recovery must remain able to open its explicit fallback before a stage exists');

  // A minimized linked popup is still its own real Return target. Its live
  // report resolves the source recovery without requiring the popup to show.
  meetingPopup.minimize();
  await waitFor(() => meetingPopup.isMinimized());
  const stagesBeforeLinkedPopup = meetingWindows.diagnostics().stageSeen;
  await send(meetingPopup.webContents, 'state', { inCall: true });
  await waitFor(() => meetingWindows.protects(source.webContents) === false);
  assert.equal(meetingPopup.isMinimized(), true,
    'Reporting a live stage must not require a minimized linked popup to be shown');
  assert.equal(meetingWindows.diagnostics().stageSeen, stagesBeforeLinkedPopup + 1,
    'Each distinct transition to a live stage must be counted');
  await waitFor(async () => await source.webContents.executeJavaScript('document.body.dataset.resolved') === 'yes');

  // Repeated intents never create a second meeting popup.
  const popupCountBeforeRepeat = popupEvents.length;
  await send(source.webContents, 'intent');
  await source.webContents.executeJavaScript('void window.open("https://teams.cloud.microsoft/calls/live")');
  await new Promise(resolve => setTimeout(resolve, 50));
  assert.equal(popupEvents.length, popupCountBeforeRepeat);
  await send(meetingPopup.webContents, 'state', { inCall: false, recovery: false });

  // Close the meeting popup, then fill all four global slots. An explicit
  // Teams intent cannot create a fifth popup, including through about:blank.
  meetingPopup.close();
  await waitFor(() => meetingPopup.isDestroyed());
  const popupSources = [await makeWindow('/chats/one'), await makeWindow('/chats/two'), await makeWindow('/chats/three')];
  for (const popupSource of popupSources) {
    configurePopups(popupSource.webContents, popupOptions);
    await openPopup(popupSource.webContents, 'https://teams.cloud.microsoft/chats/popup');
  }
  const activePopupCount = () => popupEvents.filter(event => !event.popup.isDestroyed()).length;
  assert.equal(activePopupCount(), 4, 'The auth popup and three Teams popups fill the global cap');
  await send(source.webContents, 'intent');
  await source.webContents.executeJavaScript('void window.open("about:blank")');
  await new Promise(resolve => setTimeout(resolve, 50));
  assert.equal(activePopupCount(), 4, 'Meet now must not bypass the global popup cap');

  const cancelledBeforeNavigation = meetingWindows.diagnostics().intentCancelled;
  await send(source.webContents, 'intent');
  await source.webContents.loadURL('https://teams.cloud.microsoft/chats/renamed');
  await waitFor(() => meetingWindows.diagnostics().intentCancelled === cancelledBeforeNavigation + 1);

  // Root recovery can use only a validated preloaded chat id. Otherwise the
  // clean companion remains for the user to choose a chat manually.
  const root = await makeWindow('/');
  await send(root.webContents, 'intent', '19:abc@thread.v2');
  await send(root.webContents, 'state', { inCall: false, recovery: true });
  await send(root.webContents, 'reopen-chat');
  await waitFor(() => companions.at(-1).webContents.getURL() === 'https://teams.microsoft.com/l/chat/19:abc@thread.v2/conversations');

  const v2Chat = await makeWindow('/v2/#/chat/19:abc@thread.v2/conversations');
  const v2URL = v2Chat.webContents.getURL();
  await send(v2Chat.webContents, 'state', { inCall: false, recovery: true });
  await send(v2Chat.webContents, 'reopen-chat');
  await waitFor(() => companions.at(-1).webContents.getURL() === v2URL);

  const unsafe = await makeWindow('/chats/engineering?action=join');
  await send(unsafe.webContents, 'state', { inCall: false, recovery: true });
  await send(unsafe.webContents, 'reopen-chat');
  await waitFor(() => companions.length >= 5 && companions.at(-1).webContents.getURL() === 'https://teams.cloud.microsoft/');
  assert.equal(companions.at(-1).webContents.getURL(), 'https://teams.cloud.microsoft/');
  assert.match(await unsafe.webContents.executeJavaScript('document.body.dataset.hint'), /choose a chat or channel/i);

  assert.ok(meetingWindows.diagnostics().intents >= 1);
  assert.ok(Object.entries(meetingWindows.diagnostics()).every(([key, value]) =>
    /^[a-z][A-Za-z0-9]*$/.test(key) && typeof value === 'number'));

  await send(root.webContents, 'state', { inCall: false, recovery: false });
  await send(v2Chat.webContents, 'state', { inCall: false, recovery: false });
  await send(unsafe.webContents, 'state', { inCall: false, recovery: false });
  await waitFor(() => meetingWindows.status() === '');
  assert.equal(meetingWindows.protects(source.webContents), false, 'Clear must dismiss recovery state');
  assert.ok(changes.length >= 4);
  console.log('Meeting recovery, popup ownership, and bounded Meet now popup slots verified.');
}

run().then(() => finish(0), error => {
  console.error(error);
  return finish(1);
});

async function finish(code) {
  for (const window of [...windows]) if (!window.isDestroyed()) window.destroy();
  try {
    if (app.isReady()) await session.fromPartition('persist:meeting-recovery-test').clearStorageData();
    if (profile) await rm(profile, { recursive: true, force: true, maxRetries: 3, retryDelay: 100 });
  } catch (error) {
    console.error('Meeting recovery cleanup failed', error);
    code = 1;
  }
  app.exit(code);
}
