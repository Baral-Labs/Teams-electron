const assert = require('node:assert/strict');
const { mkdtemp, rm } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const { join } = require('node:path');
const { app, BrowserWindow, ipcMain, session } = require('electron');
const { WEB_PREFERENCES } = require('../src/main.cjs');

let profile;
let window;
let testSession;
const fixtureOrigin = 'http://127.0.0.1:37641';

app.on('window-all-closed', () => {});

async function waitFor(predicate, message = 'Instant meeting test timed out') {
  const deadline = Date.now() + 6000;
  while (!await predicate()) {
    if (Date.now() > deadline) throw new Error(message);
    await new Promise(resolve => setTimeout(resolve, 25));
  }
}

function fixture(mode) {
  const stage = mode === 'channel'
    ? '<main role="main"><button id="in-this-call" aria-label="In this call">In this call</button><section role="dialog" aria-label="Prejoin"><button id="join" aria-label="Join now">Join now</button></section></main>'
    : mode === 'live'
      ? '<header><button id="hangup-button" aria-label="Leave">Leave</button></header>'
      : '<main role="main"><div role="log"><span>In this call</span><span>Ring others to join</span><p>You started a meeting.</p></div></main>';
  return `<!doctype html><title>Instant fixture</title>
    <div id="meet-actions"><button id="meet" aria-label="Meet now">Meet now</button><button aria-label="More options" aria-haspopup="menu">More options</button></div>
    <div role="menu"><button id="menu-meet" aria-label="Meet now">Meet now</button></div>
    <div role="log"><button id="history-meet" aria-label="Meet now">Meet now</button><span>In this call</span></div>
    <button id="prevented-meet" aria-label="Meet now">Meet now</button>
    <button id="chat-leave" aria-label="Leave">Leave group</button>
    <div id="chat-row" data-tid="chat-list-item" role="treeitem" aria-selected="true" data-thread-id="19:instant@thread.v2">Other chat</div>
    <div id="stage"></div>
    <script>
      window.__meetClicks = 0;
      window.__joinClicks = 0;
      window.__popupOpens = 0;
      window.__rowCapture = 0;
      window.__rowClicks = 0;
      window.__menuClicks = 0;
      window.__preventedClicks = 0;
      window.addEventListener('click', event => {
        if (event.target.closest('#chat-row')) window.__rowCapture++;
      }, true);
      document.getElementById('chat-row').addEventListener('click', () => { window.__rowClicks++; });
      document.getElementById('menu-meet').addEventListener('click', () => { window.__menuClicks++; });
      window.addEventListener('click', event => {
        if (event.target.closest('#prevented-meet')) {
          window.__preventedClicks++;
          event.preventDefault();
        }
      }, true);
      document.getElementById('meet').addEventListener('click', event => {
        window.__meetClicks++;
        window.__meetClickTrusted = event.isTrusted;
        if (event.isTrusted) {
          window.__popupOpens++;
          window.open('about:blank', 'instant-meeting-popup');
        }
        document.getElementById('stage').innerHTML = ${JSON.stringify(stage)};
        document.getElementById('join')?.addEventListener('click', () => { window.__joinClicks++; });
      });
    </script>`;
}

async function trustedClick(contents, selector) {
  const bounds = await contents.executeJavaScript(`(() => {
    const element = document.querySelector(${JSON.stringify(selector)});
    if (!element || !element.getClientRects().length || getComputedStyle(element).visibility === 'hidden') return null;
    const rect = element.getBoundingClientRect();
    return { x: Math.round(rect.left + rect.width / 2), y: Math.round(rect.top + rect.height / 2) };
  })()`);
  assert.ok(bounds, `${selector} must be visible before it is clicked`);
  contents.sendInputEvent({ type: 'mouseDown', x: bounds.x, y: bounds.y, button: 'left', clickCount: 1 });
  contents.sendInputEvent({ type: 'mouseUp', x: bounds.x, y: bounds.y, button: 'left', clickCount: 1 });
}

async function load(mode) {
  await window.loadURL(`${fixtureOrigin}/instant?mode=${mode}`);
  await waitFor(async () => await window.webContents.executeJavaScript('!!document.getElementById("meet")'));
  await new Promise(resolve => setTimeout(resolve, 100));
  return window.webContents;
}

async function run() {
  profile = await mkdtemp(join(tmpdir(), 'teams-instant-test-'));
  app.setPath('userData', profile);
  app.setPath('sessionData', profile);
  await app.whenReady();
  testSession = session.fromPartition('instant-test');
  await testSession.protocol.handle('http', request => {
    const mode = new URL(request.url).searchParams.get('mode');
    return new Response(fixture(mode), { headers: { 'content-type': 'text/html' } });
  });
  window = new BrowserWindow({
    show: false,
    width: 800,
    height: 600,
    webPreferences: {
      ...WEB_PREFERENCES,
      partition: 'instant-test',
      additionalArguments: [`--teams-tab-fixture=${fixtureOrigin}`],
    },
  });
  const intents = [];
  const states = [];
  const reopen = [];
  const activations = [];
  const popupIntentCounts = [];
  window.webContents.setWindowOpenHandler(() => {
    // Meet now's target handler opens this synchronously. The capture listener
    // must have reported its intent to main before this point.
    popupIntentCounts.push(intents.length);
    return { action: 'deny' };
  });
  const onIntent = (event, threadId) => {
    if (event.sender === window.webContents) intents.push(threadId ?? null);
  };
  const onState = (event, state) => { if (event.sender === window.webContents) states.push(state); };
  const onReopen = event => { if (event.sender === window.webContents) reopen.push(true); };
  const onActivation = (event, id, ok) => {
    if (event.sender === window.webContents) activations.push({ id, ok });
  };
  ipcMain.on('meeting:intent', onIntent);
  ipcMain.on('meeting:state', onState);
  ipcMain.on('meeting:reopen-chat', onReopen);
  ipcMain.on('tabs:activation-result', onActivation);
  try {
    const noStage = await load('no-stage');
    await new Promise(resolve => setTimeout(resolve, 150));
    assert.equal(states.some(state => state.inCall === true), false,
      'A group-chat Leave button or history text must not be treated as a live call');
    await trustedClick(noStage, '#menu-meet');
    await waitFor(async () => await noStage.executeJavaScript('window.__menuClicks === 1'));
    assert.equal(intents.length, 0, 'A Meet now menu item must not create meeting intent');
    await trustedClick(noStage, '#history-meet');
    await new Promise(resolve => setTimeout(resolve, 50));
    assert.equal(intents.length, 0, 'Meet now in chat history must not create meeting intent');
    await trustedClick(noStage, '#prevented-meet');
    await waitFor(async () => await noStage.executeJavaScript('window.__preventedClicks === 1'));
    assert.equal(intents.length, 0, 'A prevented Meet now click must not create meeting intent');
    await noStage.executeJavaScript('document.getElementById("meet").click()');
    await new Promise(resolve => setTimeout(resolve, 100));
    assert.equal(intents.length, 0, 'Synthetic Meet now clicks must not create meeting intent');

    await trustedClick(noStage, '#meet');
    await waitFor(() => intents.length === 1, 'Trusted Meet now click did not report intent');
    assert.deepEqual(intents, ['19:instant@thread.v2'], 'Intent must include the validated selected thread id');
    assert.deepEqual(popupIntentCounts, [1], 'Intent must reach main before synchronous window.open');
    assert.deepEqual(states.at(-1), { inCall: false, recovery: true });
    assert.deepEqual(await noStage.executeJavaScript('({ clicks: window.__meetClicks, trusted: window.__meetClickTrusted, popups: window.__popupOpens })'), {
      clicks: 2, trusted: true, popups: 1,
    });
    await trustedClick(noStage, '#chat-row');
    await waitFor(async () => await noStage.executeJavaScript('window.__rowCapture === 1'));
    assert.equal(await noStage.executeJavaScript('window.__rowClicks'), 0,
      'A chat row click must not replace a pending meeting');
    noStage.send('tabs:activate-chat', { id: 'blocked-row', chatKey: 'row' });
    await waitFor(() => activations.some(result => result.id === 'blocked-row' && result.ok === false));
    assert.equal(await noStage.executeJavaScript('window.__rowClicks'), 0,
      'Tab activation must be blocked before it clicks a chat row');
    await waitFor(async () => await noStage.executeJavaScript(
      '!!document.getElementById("teams-meeting-recovery-notice")',
    ), 'Static chat history incorrectly prevented recovery');
    assert.equal(await noStage.executeJavaScript('window.__joinClicks'), 0, 'Recovery must never join automatically');
    assert.equal(BrowserWindow.getAllWindows().length, 1, 'Recovery must not create another renderer');

    await trustedClick(noStage, '#teams-meeting-recovery-reopen');
    await waitFor(() => reopen.length === 1, 'Recovery did not request an explicit chat window');
    assert.equal(BrowserWindow.getAllWindows().length, 1, 'Open chat request must not create a renderer itself');
    assert.equal(await noStage.executeJavaScript('!!document.getElementById("teams-meeting-recovery-notice")'), true,
      'Opening chat must keep recovery visible until the user dismisses it or a stage appears');
    assert.deepEqual(states.at(-1), { inCall: false, recovery: true },
      'Opening chat must keep Find meeting state active');

    await noStage.executeJavaScript('document.getElementById("teams-meeting-recovery-dismiss").click()');
    await new Promise(resolve => setTimeout(resolve, 75));
    assert.equal(await noStage.executeJavaScript('!!document.getElementById("teams-meeting-recovery-notice")'), true,
      'Synthetic Dismiss must not clear recovery');
    await trustedClick(noStage, '#teams-meeting-recovery-dismiss');
    await waitFor(async () => !await noStage.executeJavaScript(
      'document.getElementById("teams-meeting-recovery-notice")',
    ));
    assert.deepEqual(states.at(-1), { inCall: false });

    noStage.send('meeting:recover');
    await waitFor(async () => await noStage.executeJavaScript(
      '!!document.getElementById("teams-meeting-recovery-notice")',
    ), 'Find meeting did not restore local recovery');
    noStage.send('meeting:resolved');
    await waitFor(async () => !await noStage.executeJavaScript(
      'document.getElementById("teams-meeting-recovery-notice")',
    ), 'A resolved live popup must clear local recovery');

    const channel = await load('channel');
    const channelStateStart = states.length;
    await trustedClick(channel, '#meet');
    await waitFor(async () => await channel.executeJavaScript('window.__meetClicks === 1'));
    await waitFor(() => states.length > channelStateStart);
    channel.send('meeting:recover');
    await waitFor(async () => await channel.executeJavaScript('document.activeElement.id === "join"'),
      'Find meeting did not reveal the native Join now control');
    assert.equal(await channel.executeJavaScript('window.__joinClicks'), 0, 'Find meeting must not click Join now');
    await waitFor(async () => await channel.executeJavaScript(
      '!!document.getElementById("teams-meeting-recovery-reopen")',
    ), 'Open chat fallback must remain available beside a people indicator and Join control');
    assert.equal(BrowserWindow.getAllWindows().length, 1, 'Channel prejoin must stay in the same renderer');
    await trustedClick(channel, '#teams-meeting-recovery-dismiss');

    const live = await load('live');
    const liveStateStart = states.length;
    await trustedClick(live, '#meet');
    await waitFor(async () => await live.executeJavaScript('window.__meetClicks === 1'));
    await waitFor(() => states.slice(liveStateStart).some(state => state.inCall === true),
      'Visible Leave did not report an active call');
    await new Promise(resolve => setTimeout(resolve, 2800));
    assert.equal(await live.executeJavaScript('!!document.getElementById("teams-meeting-recovery-notice")'), false,
      'A live call must clear stale recovery');
    live.send('meeting:recover');
    await new Promise(resolve => setTimeout(resolve, 100));
    assert.notEqual(await live.executeJavaScript('document.activeElement.id'), 'hangup-button',
      'Find meeting must never focus the destructive Leave control');
    const callEndStart = states.length;
    await live.executeJavaScript('document.getElementById("hangup-button").remove()');
    await waitFor(() => states.slice(callEndStart).some(state => state.inCall === false),
      'Removing Leave did not clear the active call');
    assert.equal(BrowserWindow.getAllWindows().length, 1, 'Live Meet now must not create another renderer');
    console.log('Instant meeting intent, recovery, channel prejoin, and live call paths verified.');
  } finally {
    ipcMain.removeListener('meeting:intent', onIntent);
    ipcMain.removeListener('meeting:state', onState);
    ipcMain.removeListener('meeting:reopen-chat', onReopen);
    ipcMain.removeListener('tabs:activation-result', onActivation);
  }
}

const timeout = setTimeout(() => { console.error('Instant meeting test timed out'); app.exit(1); }, 15000);
run().then(() => finish(0), error => {
  console.error(error);
  return finish(1);
});

async function finish(code) {
  clearTimeout(timeout);
  for (const item of BrowserWindow.getAllWindows()) item.destroy();
  try {
    if (testSession) {
      await testSession.protocol.unhandle('http');
      await testSession.clearStorageData();
    }
    if (profile) await rm(profile, { recursive: true, force: true });
  } catch (error) {
    console.error('Instant meeting test cleanup failed', error);
    code = 1;
  }
  app.exit(code);
}
