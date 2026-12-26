const assert = require('node:assert/strict');
const { mkdtemp, rm, writeFile } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const { join } = require('node:path');
const { app, BrowserWindow, dialog, Menu, session } = require('electron');
const { start } = require('../src/main.cjs');

const TEAMS_ORIGIN = 'https://teams.cloud.microsoft';
const FIXTURE_PATH = '/v2/';
const CHAT_ROUTE = '#/chat/19:abc@thread.v2/conversations';
const STANDARD_POPUP_ROUTE = '#/chat/19:popup@thread.v2/conversations';
const MEETING_ROUTE = '#/meet/19:abc@thread.v2/conversations';
const CHAT_URL = `${TEAMS_ORIGIN}${FIXTURE_PATH}${CHAT_ROUTE}`;
const STANDARD_POPUP_URL = `${TEAMS_ORIGIN}${FIXTURE_PATH}${STANDARD_POPUP_ROUTE}`;
const MEETING_URL = `${TEAMS_ORIGIN}${FIXTURE_PATH}${MEETING_ROUTE}`;
const JOIN_SELECTOR = '[data-tid="join-button"], [aria-label="Join"], [aria-label="Join now"]';

let profile;
let main;
let originalShowErrorBox;
let originalShowMessageBoxSync;
const requests = [];
const dialogs = [];
let fixtureLoads = 0;

app.on('window-all-closed', () => {});

async function waitFor(predicate, description) {
  const deadline = Date.now() + 8000;
  while (!await predicate()) {
    if (Date.now() > deadline) throw new Error(`Timed out waiting for ${description}`);
    await new Promise(resolve => setTimeout(resolve, 25));
  }
}

async function hasSelector(contents, selector) {
  return contents.executeJavaScript(`Boolean(document.querySelector(${JSON.stringify(selector)}))`);
}

async function isVisible(contents, selector) {
  return contents.executeJavaScript(`(() => {
    const element = document.querySelector(${JSON.stringify(selector)});
    return Boolean(element && !element.hidden && element.getClientRects().length &&
      getComputedStyle(element).visibility !== 'hidden');
  })()`);
}

async function focusForInput(contents, window) {
  // macOS drops sendInputEvent clicks for a background native window. Focus only
  // the target window when input is about to be sent; never activate the app.
  if (process.platform !== 'darwin' || !window || window.isDestroyed() || window.isFocused()) return;
  if (window.isMinimized()) window.restore();
  window.focus();
  contents.focus();
  await new Promise(resolve => setImmediate(resolve));
}

async function trustedClick(contents, selector, window = BrowserWindow.fromWebContents(contents)) {
  const point = await contents.executeJavaScript(`(() => {
    const element = document.querySelector(${JSON.stringify(selector)});
    if (!element || !element.getClientRects().length) return null;
    const rect = element.getBoundingClientRect();
    return { x: Math.round(rect.left + rect.width / 2), y: Math.round(rect.top + rect.height / 2) };
  })()`);
  assert.ok(point, `${selector} must be visible before it is clicked`);
  await focusForInput(contents, window);
  contents.sendInputEvent({ type: 'mouseDown', x: point.x, y: point.y, button: 'left', clickCount: 1 });
  contents.sendInputEvent({ type: 'mouseUp', x: point.x, y: point.y, button: 'left', clickCount: 1 });
}

function fixture(requestURL) {
  const request = new URL(requestURL);
  const load = ++fixtureLoads;
  const common = `<!doctype html><meta charset="utf-8"><title>Teams fixture</title>
    <style>body { font: 14px sans-serif; margin: 24px; } button { min-width: 100px; min-height: 32px; margin: 4px; }</style><body>`;

  // Electron's HTTPS protocol handler can omit URL fragments from request.url.
  // Serve the route shell by path, then select the Teams route from location.hash
  // in the renderer. localStorage gives the two chat renderers a shared load
  // counter so only the recovered chat exposes its native Join control.
  if (request.pathname !== '/' && request.pathname !== FIXTURE_PATH) {
    return `${common}<main id="unexpected-fixture-path">Unexpected Teams fixture path</main>`;
  }
  return `${common}<script>
    const routes = {
      chat: ${JSON.stringify(CHAT_ROUTE)},
      standardPopup: ${JSON.stringify(STANDARD_POPUP_ROUTE)},
      meeting: ${JSON.stringify(MEETING_ROUTE)},
    };
    const fixtureLoad = ${load};
    const route = location.hash;
    const render = html => { document.body.innerHTML = html; };

    if (route === routes.meeting) {
      render('<main id="meeting-stage"><h1>Meeting stage</h1><button id="hangup-button" aria-label="Leave">Leave</button></main>');
      window.__fixture = { kind: 'meeting', load: fixtureLoad, leaves: 0 };
      document.getElementById('hangup-button').addEventListener('click', event => {
        if (!event.isTrusted) return;
        window.__fixture.leaves++;
        event.currentTarget.remove();
        document.body.insertAdjacentHTML('beforeend', '<p id="meeting-ended">You left the meeting</p>');
      });
    } else if (route === routes.standardPopup) {
      render('<main id="standard-teams-popup"><h1>Standard Teams popup</h1></main>');
      window.__fixture = { kind: 'standard-popup', load: fixtureLoad };
    } else if (route === routes.chat) {
      const chatLoad = Number(localStorage.getItem('teams-meet-now-chat-loads') || '0') + 1;
      localStorage.setItem('teams-meet-now-chat-loads', String(chatLoad));
      const recovered = chatLoad === 2;
      render('<main><header id="group-header" data-tid="chat-title">' +
        '<h1 data-tid="channel-header-title">Engineering group</h1>' +
        '<div data-tid="chat-header-actions">' +
        '<button id="meet-now" data-tid="meet-now-button" aria-label="Meet now" title="Meet now">Meet now</button>' +
        '<button id="open-standard-teams-popup" data-tid="open-standard-teams-popup">Open Teams popup</button>' +
        '</div></header><p id="meeting-log" role="status"></p>' +
        (recovered ? '<button id="native-join" data-tid="join-button" aria-label="Join">Join</button>' : '') +
        '</main>');
      window.__fixture = {
        kind: 'chat', load: fixtureLoad, chatLoad, recovered,
        loadToken: Math.random().toString(36).slice(2), meetClicks: 0,
        pointerEvents: [], messages: [], popupResults: [], standardPopupOpens: 0,
        joinEvents: 0, trustedJoinEvents: 0, syntheticJoinEvents: 0,
      };
      const fixture = window.__fixture;
      const meetingURL = ${JSON.stringify(MEETING_URL)};
      const standardPopupURL = ${JSON.stringify(STANDARD_POPUP_URL)};
      const meetNow = document.getElementById('meet-now');
      for (const type of ['mousedown', 'mouseup']) {
        meetNow.addEventListener(type, event => fixture.pointerEvents.push({ type, trusted: event.isTrusted }));
      }
      meetNow.addEventListener('click', event => {
        fixture.meetClicks++;
        fixture.pointerEvents.push({ type: 'click', trusted: event.isTrusted });
        if (!event.isTrusted) return;
        if (fixture.meetClicks === 1) {
          fixture.messages.push('You started a meeting');
          document.getElementById('meeting-log').textContent = 'You started a meeting';
          return;
        }
        // This is deliberately synchronous, as the real Teams Meet now handler is.
        const popup = window.open(meetingURL, 'teams-meet-now', 'width=720,height=480');
        fixture.popupResults.push({ openedSynchronously: Boolean(popup) });
      });
      document.getElementById('open-standard-teams-popup').addEventListener('click', event => {
        if (!event.isTrusted) return;
        fixture.standardPopupOpens++;
        window.open(standardPopupURL, 'teams-standard', 'width=640,height=420');
      });
      document.getElementById('native-join')?.addEventListener('click', event => {
        fixture.joinEvents++;
        if (event.isTrusted) fixture.trustedJoinEvents++;
        else fixture.syntheticJoinEvents++;
      });
    } else {
      render('<main id="teams-home"><h1>Teams home</h1></main>');
      window.__fixture = { kind: 'home', load: fixtureLoad };
    }
  </script>`;
}

async function run() {
  profile = await mkdtemp(join(tmpdir(), 'teams-meet-now-e2e-'));
  app.commandLine.appendSwitch('user-data-dir', profile);
  app.setPath('userData', profile);
  app.setPath('sessionData', profile);
  await app.whenReady();

  // Start directly on the group-chat route; the fixture never redirects or contacts Teams.
  await writeFile(join(profile, 'settings.json'), JSON.stringify({
    notificationsEnabled: false,
    confirmClose: true,
    showMenuBarIcon: false,
    windows: {},
    tabs: {
      activeId: 'group-chat',
      tabs: [{
        id: 'group-chat', title: 'Engineering group', kind: 'chat',
        chatKey: '19:abc@thread.v2', url: CHAT_URL, pinned: false, unread: false,
      }],
    },
  }));

  originalShowErrorBox = dialog.showErrorBox;
  originalShowMessageBoxSync = dialog.showMessageBoxSync;
  dialog.showErrorBox = (title, message) => dialogs.push({ title, message });
  dialog.showMessageBoxSync = () => 1;

  const teamsSession = session.fromPartition('persist:teams');
  await teamsSession.protocol.handle('https', request => {
    requests.push(request.url);
    const url = new URL(request.url);
    if (url.hostname !== 'teams.cloud.microsoft') {
      return new Response('Unexpected network destination', { status: 502 });
    }
    return new Response(fixture(request.url), { headers: { 'content-type': 'text/html' } });
  });

  start();
  await waitFor(() => BrowserWindow.getAllWindows().length === 1, 'the primary Teams window');
  main = BrowserWindow.getAllWindows()[0];
  const source = main.getPrimaryTeamsWebContents();
  await waitFor(() => !source.isLoading() && source.getURL() === CHAT_URL, 'the group-chat fixture');
  await waitFor(() => hasSelector(source, '#meet-now'), 'the Meet now button');

  const originalToken = await source.executeJavaScript('window.__fixture.loadToken');
  const originalRenderer = source.id;
  assert.equal(main.getTabViewCount(), 1);
  assert.deepEqual(await source.executeJavaScript(`({
    kind: window.__fixture.kind,
    chatLoad: window.__fixture.chatLoad,
    recovered: window.__fixture.recovered,
  })`), { kind: 'chat', chatLoad: 1, recovered: false });
  assert.equal(await hasSelector(source, '#group-header'), true, 'the original native chat must render');
  assert.equal(await hasSelector(source, JOIN_SELECTOR), false,
    'The original chat must not fabricate a native Join control');

  // Case one: Teams says that a meeting started but does not render a meeting stage.
  await trustedClick(source, '#meet-now', main);
  await waitFor(async () => (await source.executeJavaScript('window.__fixture.meetClicks')) === 1,
    'the first trusted Meet now click');
  assert.deepEqual(await source.executeJavaScript('window.__fixture.pointerEvents'), [
    { type: 'mousedown', trusted: true },
    { type: 'mouseup', trusted: true },
    { type: 'click', trusted: true },
  ]);
  assert.deepEqual(await source.executeJavaScript('window.__fixture.messages'), ['You started a meeting']);
  assert.equal(await source.executeJavaScript('document.getElementById("meeting-log").textContent'), 'You started a meeting');
  assert.equal(await hasSelector(source, '#meeting-stage'), false, 'the fixture must not fabricate a stage');
  await new Promise(resolve => setTimeout(resolve, 150));
  assert.equal(BrowserWindow.getAllWindows().length, 1, 'A missing stage must not create a window');
  assert.equal(main.getTabViewCount(), 1, 'A missing stage must not create a Teams renderer');
  assert.equal(main.getPrimaryTeamsWebContents().id, originalRenderer);

  await waitFor(async () => (await main.webContents.executeJavaScript(
    'document.querySelector("#meeting")?.textContent.trim()',
  )) === 'Find meeting', 'the shell Find meeting pill');
  await trustedClick(main.webContents, '#meeting', main);
  await waitFor(() => isVisible(source, '#teams-meeting-recovery-notice'), 'the source recovery notice');
  assert.equal(BrowserWindow.getAllWindows().length, 1, 'Opening the recovery notice must not open a window');
  assert.equal(await hasSelector(source, JOIN_SELECTOR), false,
    'Opening recovery must not create Join in the original chat');

  await trustedClick(source, '#teams-meeting-recovery-reopen', main);
  await waitFor(() => BrowserWindow.getAllWindows().length === 2, 'the recovered Teams child window');
  const recovered = BrowserWindow.getAllWindows().find(window => window !== main);
  assert.ok(recovered?.getPrimaryTeamsWebContents, 'Recovery must open a Teams shell, not a report-only popup');
  const recoveredContents = recovered.getPrimaryTeamsWebContents();
  await waitFor(() => !recoveredContents.isLoading() && recoveredContents.getURL() === CHAT_URL,
    'the recovered child to use the original chat route');
  await waitFor(() => hasSelector(recoveredContents, '#native-join'), 'the fixture-native Join control');
  assert.equal(recoveredContents.session, source.session, 'Recovery must retain the Teams session');
  assert.equal(await hasSelector(recoveredContents, '#group-header'), true,
    'Recovery must render the native chat, not merely navigate to its URL');
  assert.deepEqual(await recoveredContents.executeJavaScript(`({
    kind: window.__fixture.kind,
    chatLoad: window.__fixture.chatLoad,
    recovered: window.__fixture.recovered,
  })`), { kind: 'chat', chatLoad: 2, recovered: true });
  assert.equal(await recoveredContents.executeJavaScript('document.querySelector("#native-join").textContent.trim()'), 'Join');
  assert.deepEqual(await recoveredContents.executeJavaScript(`({
    joinEvents: window.__fixture.joinEvents,
    trustedJoinEvents: window.__fixture.trustedJoinEvents,
    syntheticJoinEvents: window.__fixture.syntheticJoinEvents,
  })`), { joinEvents: 0, trustedJoinEvents: 0, syntheticJoinEvents: 0 },
  'Recovery must not activate the native Join control, even synthetically');
  assert.equal(source.getURL(), CHAT_URL, 'Recovery must not navigate the original chat');
  assert.equal(await source.executeJavaScript('window.__fixture.loadToken'), originalToken,
    'Recovery must not reload the original chat');
  assert.equal(await hasSelector(source, JOIN_SELECTOR), false,
    'The original chat must remain without Join after recovery opens');
  // Dismiss is a Teams-page control, not a tabbar-shell control. It remains
  // available after reopening so the original recovery state can be cleared.
  await trustedClick(source, '#teams-meeting-recovery-dismiss', main);
  await waitFor(async () => !(await hasSelector(source, '#teams-meeting-recovery-notice')),
    'the source recovery notice to dismiss');
  await waitFor(async () => !(await isVisible(main.webContents, '#meeting')),
    'the dismissed recovery state to clear');
  recovered.close();
  await waitFor(() => recovered.isDestroyed(), 'the recovered child to close');
  assert.equal(BrowserWindow.getAllWindows().length, 1, 'The next case starts without a stale child');

  // Case two: an ordinary Teams popup already occupies the generic popup slot.
  await trustedClick(source, '#open-standard-teams-popup', main);
  await waitFor(() => BrowserWindow.getAllWindows().length === 2, 'the standard Teams popup');
  const standardPopup = BrowserWindow.getAllWindows().find(window => window !== main);
  await waitFor(() => !standardPopup.webContents.isLoading() && standardPopup.webContents.getURL() === STANDARD_POPUP_URL,
    'the standard Teams popup fixture');
  assert.equal(standardPopup.webContents.session, source.session);
  assert.equal(await source.executeJavaScript('window.__fixture.standardPopupOpens'), 1);

  await trustedClick(source, '#meet-now', main);
  await waitFor(async () => (await source.executeJavaScript('window.__fixture.meetClicks')) === 2,
    'the second trusted Meet now click');
  assert.deepEqual(await source.executeJavaScript('window.__fixture.popupResults'), [
    { openedSynchronously: true },
  ], 'Meet now must synchronously receive its actual popup despite the ordinary popup');
  await waitFor(() => BrowserWindow.getAllWindows().length === 3, 'the actual Teams meeting popup');
  const meetingPopup = BrowserWindow.getAllWindows().find(window => window !== main && window !== standardPopup);
  await waitFor(() => !meetingPopup.webContents.isLoading() && meetingPopup.webContents.getURL() === MEETING_URL,
    'the actual Teams meeting stage');
  await waitFor(() => hasSelector(meetingPopup.webContents, '#hangup-button'), 'the native Leave control');
  assert.equal(meetingPopup.webContents.session, source.session);
  assert.equal(await hasSelector(meetingPopup.webContents, '#meeting-stage'), true,
    'The actual popup must render the native meeting stage');
  assert.equal(await source.executeJavaScript('window.__fixture.meetClicks'), 2,
    'No duplicate Meet now call may be started');

  const returnToMeeting = Menu.getApplicationMenu().getMenuItemById('return-to-meeting');
  await waitFor(() => returnToMeeting.enabled, 'meeting state from the actual popup');
  await waitFor(async () => (await main.webContents.executeJavaScript(
    'document.querySelector("#meeting")?.textContent.trim()',
  )) === 'Return to meeting', 'the shell Return to meeting pill');
  meetingPopup.minimize();
  await waitFor(() => meetingPopup.isMinimized(), 'the actual popup to minimize');
  await trustedClick(main.webContents, '#meeting', main);
  await waitFor(() => !meetingPopup.isMinimized() && meetingPopup.isVisible(),
    'Return to meeting to restore the actual popup');
  assert.equal(meetingPopup.webContents.getURL(), MEETING_URL, 'Return must not replace the actual popup');

  await trustedClick(meetingPopup.webContents, '#hangup-button', meetingPopup);
  await waitFor(async () => !(await hasSelector(meetingPopup.webContents, '#hangup-button')), 'the meeting to end');
  await waitFor(() => !returnToMeeting.enabled, 'ended meeting state to clear');
  await waitFor(async () => !(await isVisible(main.webContents, '#meeting')),
    'ended meeting pending state to clear');
  assert.equal(await hasSelector(meetingPopup.webContents, '#meeting-ended'), true,
    'The real Leave control must end the native meeting stage');
  meetingPopup.close();
  await waitFor(() => meetingPopup.isDestroyed(), 'the ended meeting popup to close');
  standardPopup.close();
  await waitFor(() => standardPopup.isDestroyed(), 'the standard popup to close');
  assert.equal(BrowserWindow.getAllWindows().length, 1);
  assert.equal(await hasSelector(source, '#teams-meeting-recovery-notice'), false);
  assert.equal(await isVisible(main.webContents, '#meeting'), false, 'No hidden stale meeting state may remain');
  assert.equal(dialogs.length, 0, 'The fixture flow must not report an error dialog');
  assert.ok(requests.length >= 4, 'The fixture must serve the original, recovered, and popup routes');
  assert.ok(requests.every(url => {
    const request = new URL(url);
    return request.hostname === 'teams.cloud.microsoft' &&
      (request.pathname === '/' || request.pathname === FIXTURE_PATH);
  }), 'Every HTTPS request must be intercepted by an expected local Teams fixture path');
  console.log('Meet now recovery and actual-popup regression verified.');
}

const timeout = setTimeout(() => {
  console.error('Meet now end-to-end test timed out');
  app.exit(1);
}, 45000);

run().then(() => finish(0), error => {
  console.error(error);
  return finish(1);
});

async function finish(code) {
  clearTimeout(timeout);
  dialog.showErrorBox = originalShowErrorBox;
  dialog.showMessageBoxSync = originalShowMessageBoxSync;
  for (const window of BrowserWindow.getAllWindows()) window.destroy();
  try {
    if (app.isReady()) {
      const teamsSession = session.fromPartition('persist:teams');
      await teamsSession.protocol.unhandle('https');
      await teamsSession.clearStorageData();
    }
    if (profile) await rm(profile, { recursive: true, force: true, maxRetries: 3, retryDelay: 100 });
  } catch (error) {
    console.error('Meet now test cleanup failed', error);
    code = 1;
  }
  app.exit(code);
}
