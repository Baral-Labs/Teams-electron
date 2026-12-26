'use strict';

const { createServer } = require('node:http');
const { mkdtemp, rm } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const { join } = require('node:path');
const { performance } = require('node:perf_hooks');
const { app, BrowserWindow } = require('electron');
const { createTeamsWindow } = require('../src/main.cjs');
const { createTabController } = require('../src/tab-controller.cjs');

const SIDEBAR_ROWS = 180;
const VIRTUAL_CHATS = 10;
const DEDICATED_VIEWS = 2;
const MUTATION_INTERVAL_MS = 150;
const WARMUP_MS = 2000;
const SAMPLE_MS = 8000;
const RUN_TIMEOUT_MS = 30000;
const CLEANUP_TIMEOUT_MS = 1500;

let profile;
let server;
let window;
let finishing = false;
const sockets = new Set();

app.on('window-all-closed', () => {});
// Hidden WebContentsViews are part of the workload, not paused background tabs.
app.commandLine.appendSwitch('disable-background-timer-throttling');
app.commandLine.appendSwitch('disable-renderer-backgrounding');

const sleep = ms => new Promise(resolve => setTimeout(resolve, ms));

function fail(message) {
  throw new Error(message);
}

function compactError(error) {
  return String(error?.message || error || 'unknown benchmark failure')
    .replace(/\s+/g, ' ').slice(0, 240);
}

async function waitFor(predicate, description, timeout = 4000) {
  const deadline = Date.now() + timeout;
  while (Date.now() < deadline) {
    if (await predicate()) return;
    await sleep(25);
  }
  fail(`${description} timed out`);
}

function fixtureHTML() {
  const rows = Array.from({ length: SIDEBAR_ROWS }, (_, index) => {
    const id = `chat-${String(index + 1).padStart(3, '0')}`;
    return `<div data-tid="chat-list-item" role="treeitem" data-chat-key="${id}" data-title="Benchmark ${id}" aria-selected="false"><a href="#${id}">${id}</a><span class="activity"></span></div>`;
  }).join('');
  return `<!doctype html>
<meta charset="utf-8">
<title>Teams benchmark fixture</title>
<style>
  * { box-sizing: border-box; } body { margin: 0; font: 12px system-ui; color: #eee; background: #1f1f1f; }
  #teams-header { height: 34px; padding: 7px 10px; background: #252525; } #sidebar { height: calc(100vh - 34px); overflow: auto; padding: 4px; }
  [data-tid="chat-list-item"] { display: flex; gap: 6px; min-height: 19px; padding: 2px 5px; } [aria-selected="true"] { background: #315b86; }
  #fixture-video { position: fixed; right: 10px; bottom: 10px; width: 160px; height: 90px; background: #000; } #status { margin-left: 8px; }
</style>
<div id="teams-header"><button data-bench-hangup type="button">Hang up (simulated)</button><span id="status"></span></div>
<div data-tid="app-bar-wrapper"><button data-tid="bench-app-one" type="button">Bench app one</button><button data-tid="bench-app-two" type="button">Bench app two</button></div>
<div data-tid="chat-title">Benchmark chat</div><div id="sidebar">${rows}</div>
<canvas id="fixture-canvas" width="320" height="180" hidden></canvas><video id="fixture-video" muted playsinline autoplay></video>
<script>
(() => {
  const rows = [...document.querySelectorAll('[data-tid="chat-list-item"]')];
  const sidebar = document.getElementById('sidebar');
  const title = document.querySelector('[data-tid="chat-title"]');
  const status = document.getElementById('status');
  const canvas = document.getElementById('fixture-canvas');
  const video = document.getElementById('fixture-video');
  // No hangup-button id at load: meeting protections treat a visible
  // hangup-button as an active call and would block tab/view setup.
  // The id is assigned only on primary later, simulating meeting start.
  const workload = window.__benchWorkload = { mutations: 0, frames: 0, stream: null, videoStarted: false };
  const selectRow = row => {
    rows.forEach(item => item.setAttribute('aria-selected', String(item === row)));
    title.textContent = row.dataset.title;
    document.title = row.dataset.title;
    location.hash = row.dataset.chatKey;
  };
  document.addEventListener('click', event => {
    const row = event.target.closest('[data-tid="chat-list-item"]');
    if (row) selectRow(row);
    const app = event.target.closest('[data-tid="app-bar-wrapper"] button');
    if (app) {
      document.querySelectorAll('[data-tid="app-bar-wrapper"] button').forEach(item => item.removeAttribute('aria-pressed'));
      app.setAttribute('aria-pressed', 'true');
      title.textContent = app.textContent;
    }
  });
  const context = canvas.getContext('2d');
  const draw = now => {
    workload.frames++;
    const phase = (now / 12) % 320;
    context.fillStyle = '#10233c'; context.fillRect(0, 0, 320, 180);
    context.fillStyle = '#38bdf8'; context.fillRect(phase, 24, 42, 132);
    context.fillStyle = '#fbbf24'; context.fillRect(278 - phase, 50, 24, 80);
    context.fillStyle = '#ffffff'; context.fillText('fixture ' + workload.frames, 12, 18);
    requestAnimationFrame(draw);
  };
  requestAnimationFrame(draw);
  workload.stream = canvas.captureStream(30);
  video.srcObject = workload.stream;
  video.play().then(() => { workload.videoStarted = true; }).catch(() => {});
  setInterval(() => {
    const tick = ++workload.mutations;
    const row = rows[tick % rows.length];
    row.dataset.tick = String(tick);
    row.querySelector('.activity').textContent = String((tick * 17) % 1000);
    sidebar.dataset.tick = String(tick);
    status.textContent = 'tick ' + tick;
  }, ${MUTATION_INTERVAL_MS});
})();
</script>`;
}

async function startFixture() {
  server = createServer((_request, response) => {
    response.writeHead(200, { 'content-type': 'text/html; charset=utf-8', 'cache-control': 'no-store' });
    response.end(fixtureHTML());
  });
  server.on('connection', socket => {
    sockets.add(socket);
    socket.once('close', () => sockets.delete(socket));
  });
  await new Promise((resolve, reject) => server.listen(0, '127.0.0.1', error => error ? reject(error) : resolve()));
  return `http://127.0.0.1:${server.address().port}/bench`;
}

async function workloadState(contents) {
  return contents.executeJavaScript(`(() => {
    const workload = window.__benchWorkload;
    const video = document.getElementById('fixture-video');
    const hangup = document.getElementById('hangup-button');
    const selected = document.querySelector('[data-tid="chat-list-item"][aria-selected="true"]');
    const track = workload?.stream?.getVideoTracks?.()[0];
    return {
      rows: document.querySelectorAll('[data-tid="chat-list-item"]').length,
      selectedChatKey: selected?.dataset.chatKey || null,
      hangupPresent: !!hangup,
      hangupVisible: !!(hangup && hangup.getClientRects().length && getComputedStyle(hangup).visibility !== 'hidden'),
      mutations: workload?.mutations,
      frames: workload?.frames,
      videoStarted: workload?.videoStarted === true,
      videoPaused: video?.paused,
      videoTime: video?.currentTime,
      videoReadyState: video?.readyState,
      trackState: track?.readyState,
    };
  })()`, true);
}

function assertWorkload(state, label) {
  if (!state || state.rows !== SIDEBAR_ROWS || !Number.isInteger(state.mutations) ||
      !Number.isInteger(state.frames) || state.trackState !== 'live' || state.videoPaused ||
      !Number.isFinite(state.videoTime) || !Number.isFinite(state.videoReadyState)) {
    fail(`invalid ${label} workload`);
  }
}

function metricsSnapshot() {
  const metrics = app.getAppMetrics();
  if (!Array.isArray(metrics) || metrics.length === 0) fail('app metrics unavailable');
  const byPid = new Map();
  for (const metric of metrics) {
    const pid = metric?.pid;
    const cpu = metric?.cpu?.cumulativeCPUUsage;
    const workingSetKiB = metric?.memory?.workingSetSize;
    if (!Number.isInteger(pid) || pid <= 0 || byPid.has(pid) || !Number.isFinite(cpu) || cpu < 0 ||
        !Number.isFinite(workingSetKiB) || workingSetKiB <= 0) {
      fail('invalid app metrics');
    }
    byPid.set(pid, { cpu, workingSetKiB });
  }
  return byPid;
}

function measure(first, last, elapsedSeconds) {
  if (!Number.isFinite(elapsedSeconds) || elapsedSeconds < SAMPLE_MS / 1000 * 0.95 ||
      elapsedSeconds > SAMPLE_MS / 1000 * 2) fail('invalid measurement duration');
  if (first.size === 0 || first.size !== last.size) fail('app metric process set changed');
  let cpuSeconds = 0;
  let memoryKiB = 0;
  for (const [pid, start] of first) {
    const end = last.get(pid);
    if (!end || end.cpu < start.cpu) fail('invalid cumulative CPU measurement');
    cpuSeconds += end.cpu - start.cpu;
    memoryKiB += end.workingSetKiB;
  }
  if (!Number.isFinite(cpuSeconds) || cpuSeconds <= 0 || !Number.isFinite(memoryKiB) || memoryKiB <= 0) {
    fail('invalid aggregate measurement');
  }
  const cpuPercent = cpuSeconds / elapsedSeconds * 100;
  if (!Number.isFinite(cpuPercent) || cpuPercent <= 0) fail('invalid normalized CPU measurement');
  return { cpuSeconds, cpuPercent, memoryMiB: memoryKiB / 1024 };
}

async function run() {
  profile = await mkdtemp(join(tmpdir(), 'teams-wrapper-bench-'));
  app.setPath('userData', profile);
  app.setPath('sessionData', profile);
  app.setName('Teams benchmark');
  await app.whenReady();

  const fixtureURL = await startFixture();
  const fixtureOrigin = new URL(fixtureURL).origin;
  window = createTeamsWindow(true, undefined, {
    fixtureOrigin,
    openExternal: () => fail('fixture attempted external navigation'),
    onBlocked: () => fail('fixture attempted blocked navigation'),
  });
  const tabs = createTabController(window, { fixtureOrigin });
  const primary = window.getPrimaryTeamsWebContents();
  await primary.loadURL(fixtureURL);
  await waitFor(() => !primary.isLoadingMainFrame() && primary.getURL() === fixtureURL, 'primary fixture load');
  window.show();
  if (!window.isVisible()) fail('primary window is not visible');

  await primary.executeJavaScript('document.querySelector("[data-chat-key=chat-001]").click()', true);
  await waitFor(() => tabs.model.active.chatKey === 'chat-001' && !tabs.pending, 'first virtual chat');
  const chatIds = [tabs.model.activeId];
  for (let index = 2; index <= VIRTUAL_CHATS; index++) {
    const chatKey = `chat-${String(index).padStart(3, '0')}`;
    tabs.open({ kind: 'chat', title: `Benchmark ${chatKey}`, chatKey, url: `${fixtureURL}#${chatKey}` });
    await waitFor(() => tabs.model.active.chatKey === chatKey && !tabs.pending, `virtual chat ${index}`);
    chatIds.push(tabs.model.activeId);
  }
  if (tabs.model.tabs.filter(tab => tab.kind === 'chat').length !== VIRTUAL_CHATS) fail('wrong virtual chat count');

  const dedicatedContents = [];
  for (let index = 1; index <= DEDICATED_VIEWS; index++) {
    tabs.open({ kind: 'view', title: `Dedicated benchmark view ${index}`,
      chatKey: `benchmark-view-${index}`, url: fixtureURL });
    await waitFor(() => window.getTabViewCount() === index + 1, `dedicated view ${index} creation`);
    const contents = window.getTeamsWebContents();
    if (contents === primary) fail('dedicated view did not become active');
    await waitFor(() => !contents.isLoadingMainFrame() && contents.getURL() === fixtureURL,
      `dedicated view ${index} load`);
    dedicatedContents.push(contents);
  }
  tabs.select(chatIds[0]);
  await waitFor(() => window.getTeamsWebContents() === primary && !tabs.pending, 'primary view restore');
  if (window.getTabViewCount() !== 1 + DEDICATED_VIEWS) fail('wrong loaded view count');

  // Verify the actual selected row on primary before any hangup-button
  // exists: once a call is visible, protections may refuse tab switches.
  await waitFor(async () => {
    const state = await workloadState(primary);
    return tabs.model.active.chatKey === 'chat-001' && state.selectedChatKey === 'chat-001' &&
      state.rows === SIDEBAR_ROWS && !state.hangupPresent;
  }, 'primary chat-001 selection before simulated meeting start');

  // Simulate meeting START (not end) on primary only, now that all 10
  // virtual tabs exist, both dedicated views are loaded, and primary is
  // restored. Other views keep running without a hangup-button.
  await primary.executeJavaScript(`(() => {
    const button = document.querySelector('[data-bench-hangup]');
    if (!button) throw new Error('simulated hangup button missing');
    button.id = 'hangup-button';
  })()`, true);
  await waitFor(async () => {
    const state = await workloadState(primary);
    return state.hangupPresent && state.hangupVisible &&
      state.selectedChatKey === 'chat-001' && state.rows === SIDEBAR_ROWS;
  }, 'simulated meeting hangup on primary');
  const dedicatedStates = await Promise.all(dedicatedContents.map(workloadState));
  if (dedicatedStates.some(state => state.hangupPresent || state.hangupVisible)) {
    fail('dedicated view unexpectedly has a hangup-button');
  }
  await Promise.all(dedicatedContents.map(contents => contents.executeJavaScript(
    'document.getElementById("fixture-video").play().catch(() => {})', true,
  )));

  await sleep(WARMUP_MS);
  const before = await Promise.all([primary, ...dedicatedContents].map(workloadState));
  before.forEach((state, index) => assertWorkload(state, `view ${index + 1}`));
  if (!before[0].videoStarted || before[0].videoPaused || before[0].videoReadyState < 2 ||
      !before[0].hangupVisible || before[0].selectedChatKey !== 'chat-001') {
    fail('primary video is not playing, chat-001 is not selected, or simulated hangup is not visible');
  }
  if (before.slice(1).some(state => state.hangupPresent || state.hangupVisible)) {
    fail('dedicated view unexpectedly has a hangup-button');
  }

  const firstMetrics = metricsSnapshot();
  const sampleStart = performance.now();
  await sleep(SAMPLE_MS);
  const elapsedSeconds = (performance.now() - sampleStart) / 1000;
  const lastMetrics = metricsSnapshot();
  const after = await Promise.all([primary, ...dedicatedContents].map(workloadState));
  after.forEach((state, index) => assertWorkload(state, `view ${index + 1}`));
  const minimumMutations = Math.floor(SAMPLE_MS / MUTATION_INTERVAL_MS / 2);
  for (let index = 0; index < after.length; index++) {
    if (after[index].mutations - before[index].mutations < minimumMutations) {
      fail(`mutations stalled in view ${index + 1}`);
    }
  }
  if (after[0].frames <= before[0].frames || after[0].videoTime <= before[0].videoTime) {
    fail('primary canvas capture video stalled');
  }
  if (!after[0].videoStarted || after[0].videoPaused || after[0].videoReadyState < 2 ||
      !after[0].hangupVisible || after[0].selectedChatKey !== 'chat-001' ||
      tabs.model.active.chatKey !== 'chat-001') {
    fail('primary video stopped, chat-001 is not selected, or simulated hangup is not visible');
  }
  if (after.slice(1).some(state => state.hangupPresent || state.hangupVisible)) {
    fail('dedicated view unexpectedly has a hangup-button');
  }

  const measurement = measure(firstMetrics, lastMetrics, elapsedSeconds);
  // Mutations/frames during the measurement window only (not cumulative
  // since page load), summed across primary and dedicated views for DOM
  // workload; frame delta is primary only.
  const mutationDelta = after.reduce(
    (total, state, index) => total + (state.mutations - before[index].mutations), 0,
  );
  const primaryFrameDelta = after[0].frames - before[0].frames;
  if (!Number.isInteger(mutationDelta) || mutationDelta <= 0 ||
      !Number.isInteger(primaryFrameDelta) || primaryFrameDelta <= 0) {
    fail('invalid workload delta');
  }
  return {
    ok: true,
    views: window.getTabViewCount(),
    workloadCount: mutationDelta,
    mutations: mutationDelta,
    mutationDelta,
    primaryFrameDelta,
    primaryFrames: primaryFrameDelta,
    frameDelta: primaryFrameDelta,
    cpuSeconds: Number(measurement.cpuSeconds.toFixed(4)),
    cpuPercent: Number(measurement.cpuPercent.toFixed(3)),
    memoryMiB: Number(measurement.memoryMiB.toFixed(3)),
    durationSeconds: Number(elapsedSeconds.toFixed(3)),
  };
}

function bounded(promise, label) {
  return Promise.race([
    promise,
    new Promise((_, reject) => setTimeout(() => reject(new Error(`${label} cleanup timed out`)), CLEANUP_TIMEOUT_MS)),
  ]);
}

async function cleanup() {
  for (const item of BrowserWindow.getAllWindows()) item.destroy();
  for (const socket of sockets) socket.destroy();
  if (server) await bounded(new Promise((resolve, reject) => server.close(error => error ? reject(error) : resolve())), 'server');
  if (profile) await bounded(rm(profile, { recursive: true, force: true }), 'profile');
}

async function finish(code, result) {
  if (finishing) return;
  finishing = true;
  clearTimeout(timeout);
  try {
    await cleanup();
  } catch (error) {
    code = 1;
    result = { ok: false, error: compactError(error) };
  }
  process.stdout.write(`${JSON.stringify(result)}\n`);
  app.exit(code);
}

const timeout = setTimeout(() => {
  finish(1, { ok: false, error: 'benchmark timed out' });
}, RUN_TIMEOUT_MS);

process.once('uncaughtException', error => finish(1, { ok: false, error: compactError(error) }));
process.once('unhandledRejection', error => finish(1, { ok: false, error: compactError(error) }));

run().then(
  result => finish(0, result),
  error => finish(1, { ok: false, error: compactError(error) }),
);
