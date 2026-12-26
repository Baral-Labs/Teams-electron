const assert = require('node:assert/strict');
const { mkdtemp, rm } = require('node:fs/promises');
const { createServer } = require('node:http');
const { tmpdir } = require('node:os');
const { join } = require('node:path');
const { app, BrowserWindow, WebContentsView, ipcMain } = require('electron');
const { WEB_PREFERENCES } = require('../src/main.cjs');

let profile;
let server;
let win;
const states = [];
const calls = [];
app.on('window-all-closed', () => {});
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

async function waitFor(predicate, label, timeout = 7000) {
  const deadline = Date.now() + timeout;
  for (;;) {
    if (await predicate()) return;
    if (Date.now() > deadline) throw new Error(`Timed out waiting for ${label}`);
    await sleep(25);
  }
}

function fixturePage(origin) {
  const generated = Array.from({ length: 40 }, (_, i) => {
    const unread = i % 3 === 0;
    return `<div data-tid="chat-list-item" data-chat-key="row-${i}" data-title="Row ${i}"${unread ? ' aria-label="Row ' + i + ', unread"' : ''}><a href="#row-${i}">Row ${i}</a></div>`;
  }).join('');
  return `<!doctype html><title>Fixture</title>
    <nav data-tid="app-bar-wrapper">
      <button data-tid="copilot-app" aria-label="Copilot">Copilot</button>
      <button id="calendar-app" aria-label="Calendar">Calendar</button>
      <button data-tid="mail-app" aria-label="Mail, 3 unread">Mail</button>
    </nav>
    <main>
      <div data-tid="chat-list-item" data-chat-key="p-target" data-title="Priority" aria-label="Priority, unread"><a href="#p1">Priority</a></div>
      <div data-tid="chat-list-item" data-chat-key="p-other" data-title="Priority"><a href="#p2">Priority other</a></div>
      <div data-tid="chat-list-item" data-chat-key="u-row" data-title="UrlRow"><a href="${origin}/tabs#u1">UrlRow</a><i data-tid="unread-dot"></i></div>
      <div data-tid="chat-list-item" data-chat-key="t-row" data-title="Title Only"><a href="#t">Title Only</a></div>
      <div data-tid="tid-row" role="treeitem" class="unread"><a href="#d1">TidRow</a></div>
      ${generated}
    </main>
    <script>window.__ready = true;</script>`;
}

async function run() {
  profile = await mkdtemp(join(tmpdir(), 'teams-perf-'));
  app.setPath('userData', profile);
  app.setPath('sessionData', profile);
  app.setName('Teams');
  await app.whenReady();
  ipcMain.on('tabs:page-state', (event, state) => { if (event.sender === wc.webContents) states.push(state); });
  ipcMain.on('meeting:state', (event, state) => { if (event.sender === wc.webContents) calls.push(state); });

  server = createServer((request, response) => {
    const origin = `http://${request.headers.host}`;
    response.writeHead(200, { 'content-type': 'text/html' });
    response.end(request.url.startsWith('/tabs') ? fixturePage(origin) : '<!doctype html><title>Other</title>');
  });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  const origin = `http://127.0.0.1:${server.address().port}`;

  // Start hidden like the smoke fixtures; the window is shown below before
  // measuring (hidden-page timers are clamped by Chromium).
  win = new BrowserWindow({ show: false, width: 1000, height: 700, webPreferences: { sandbox: true, contextIsolation: true } });
  const wc = new WebContentsView({
    webPreferences: {
      ...WEB_PREFERENCES,
      // Measurement harness only: sharing the page world lets counters installed
      // via executeJavaScript observe the preload's querySelectorAll calls.
      // Production windows remain context-isolated (WEB_PREFERENCES).
      contextIsolation: false,
      additionalArguments: [`--teams-tab-fixture=${origin}`],
    },
  });
  win.contentView.addChildView(wc);
  wc.setBounds({ x: 0, y: 0, width: 1000, height: 700 });
  const contents = wc.webContents;
  await contents.loadURL(`${origin}/tabs`);
  await waitFor(async () => await contents.executeJavaScript('window.__ready === true'), 'fixture ready');

  const generatedTabs = Array.from({ length: 40 }, (_, i) => ({
    id: `row-${i}`, chatKey: `row-${i}`, title: `Row ${i}`, url: `${origin}/tabs#row-${i}`,
  }));
  const tabs = [
    // chatKey priority beats a URL/title match on an earlier row (p-target is unread, p-other is not)
    { id: 'prio', chatKey: 'p-other', title: 'Priority', url: `${origin}/tabs#p1` },
    // URL fallback (unread dot), then case-insensitive title fallback, then data-tid fallback
    { id: 'by-url', chatKey: 'missing-key', title: 'Nope', url: `${origin}/tabs#u1` },
    { id: 'by-title', title: 'title only' },
    { id: 'by-tid', chatKey: 'tid-row' },
    ...generatedTabs,
    { id: 'app-copilot', chatKey: 'app:copilot-app' },
    { id: 'app-cal', chatKey: 'app:calendar-app' },
    { id: 'app-mail', chatKey: 'app:mail-app' },
    { id: 'app-title', chatKey: 'app:unknown', title: 'calendar' },
    { id: 'missing', chatKey: 'nope', title: 'Nope Missing', url: `${origin}/missing` },
    { id: 'missing-app', chatKey: 'app:nope', title: 'Nope' },
  ];
  const expectUnread = (state) => {
    const byId = Object.fromEntries(state.unread.map((entry) => [entry.id, entry.unread]));
    assert.equal(byId.prio, false, 'chatKey match must win over url/title');
    assert.equal(byId['by-url'], true, 'url fallback must match');
    assert.equal(byId['by-title'], false, 'title fallback must match (case-insensitive)');
    assert.equal(byId['by-tid'], true, 'data-tid fallback must match');
    for (let i = 0; i < 40; i++) assert.equal(byId[`row-${i}`], i % 3 === 0, `row-${i} unread`);
    assert.equal(byId['app-copilot'], false);
    assert.equal(byId['app-cal'], false);
    assert.equal(byId['app-mail'], true);
    assert.equal(byId['app-title'], false, 'app title fallback must match');
    assert.equal('missing' in byId, false);
    assert.equal('missing-app' in byId, false);
    assert.equal(state.unread.length, tabs.length - 2);
    return true;
  };

  // Show before the first observed report: hidden-page timers are clamped by
  // Chromium, which would otherwise dominate these measurements. (The legacy
  // hidden-fixture path itself is exercised by test/smoke.cjs.)
  win.show();
  await sleep(300);
  contents.send('tabs:observe', tabs, 'chat');
  await waitFor(() => states.some((state) => state.unread.length === tabs.length - 2), 'initial page-state with observed tabs');
  expectUnread(states.filter((state) => state.unread.length === tabs.length - 2).at(-1));

  // Instrument querySelectorAll after the preload is running.
  await contents.executeJavaScript(`(() => {
    window.__rowsByKey = {};
    document.querySelectorAll('[data-chat-key]').forEach(row => { window.__rowsByKey[row.dataset.chatKey] = row; });
    window.__perf = { rows: 0, apps: 0 };
    const original = document.querySelectorAll.bind(document);
    document.querySelectorAll = (selector) => {
      if (typeof selector === 'string') {
        if (selector.includes('app-bar-wrapper')) window.__perf.apps++;
        else if (selector.includes('chat-list-item')) window.__perf.rows++;
      }
      return original(selector);
    };
  })()`);
  const perf = () => contents.executeJavaScript('({ ...window.__perf })');
  const resetPerf = () => contents.executeJavaScript('window.__perf.rows = 0; window.__perf.apps = 0;');

  // Show the window so timers are not clamped by hidden-page throttling.
  win.show();
  await sleep(300);

  // 1. One heavy report must scan rows/apps once, not once per tab.
  await resetPerf();
  contents.send('tabs:observe', tabs, 'chat');
  await sleep(600);
  {
    const counts = await perf();
    assert.ok(counts.rows >= 1, `expected a heavy row scan, got ${JSON.stringify(counts)}`);
    assert.ok(counts.rows <= 2, `rows must be computed once per report, got ${counts.rows} scans`);
    assert.ok(counts.apps <= 2, `apps must be computed once per report, got ${counts.apps} scans`);
  }

  // 2. Explicit background: heavy tab/unread work is suppressed entirely.
  let marker = states.length;
  await resetPerf();
  contents.send('tabs:foreground', false);
  await contents.executeJavaScript(`window.__rowsByKey['row-1'].setAttribute('aria-label', 'Row 1, unread')`);
  await sleep(800);
  assert.equal(states.length, marker, 'no page-state may be sent while explicitly backgrounded');
  assert.deepEqual(await perf(), { rows: 0, apps: 0 }, 'no heavy rows/apps scans while backgrounded');

  // 3. Explicit foreground refreshes promptly, with the suppressed change included.
  marker = states.length;
  contents.send('tabs:foreground', true);
  await waitFor(() => states.slice(marker).some((state) => {
    const entry = state.unread.find((item) => item.id === 'row-1');
    return entry && entry.unread === true;
  }), 'prompt refresh on foreground', 3000);

  // 4. visibilitychange to hidden suppresses heavy work; visible refreshes promptly.
  win.hide();
  await sleep(300);
  marker = states.length;
  await resetPerf();
  await contents.executeJavaScript(`window.__rowsByKey['row-2'].setAttribute('aria-label', 'Row 2, unread')`);
  await sleep(800);
  assert.equal(states.length, marker, 'no page-state may be sent while hidden');
  assert.deepEqual(await perf(), { rows: 0, apps: 0 }, 'no heavy scans while hidden');
  win.show();
  await waitFor(() => states.slice(marker).some((state) => {
    const entry = state.unread.find((item) => item.id === 'row-2');
    return entry && entry.unread === true;
  }), 'prompt refresh on visible', 3000);

  // 5a. During a call: hangup detection stays prompt under continuous mutations
  // (not starved by debounce resets) while heavy tab work is throttled.
  marker = states.length;
  const callMarker = calls.length;
  await resetPerf();
  await contents.executeJavaScript(`(() => {
    window.__mutator = setInterval(() => { document.body.dataset.tick = String((Number(document.body.dataset.tick) || 0) + 1); }, 30);
    const hangup = document.createElement('button');
    hangup.id = 'hangup-button'; hangup.textContent = 'Leave';
    document.body.append(hangup);
  })()`);
  const callStartedAt = Date.now();
  await waitFor(() => calls.slice(callMarker).some((state) => state.inCall === true), 'prompt hangup detection under continuous mutations', 1500);
  assert.ok(Date.now() - callStartedAt < 1500);
  await sleep(1500);
  await contents.executeJavaScript('clearInterval(window.__mutator)');
  {
    const counts = await perf();
    assert.ok(counts.rows <= 3, `heavy tab work must be throttled during a call, got ${counts.rows} row scans`);
  }

  // 5b. Hidden call renderer: hangup toggles are still reported promptly,
  // even though heavy tab work stays suppressed.
  contents.send('tabs:foreground', false);
  win.hide();
  await sleep(300);
  await resetPerf();
  let hangupMarker = calls.length;
  await contents.executeJavaScript(`document.getElementById('hangup-button').hidden = true`);
  await waitFor(() => calls.slice(hangupMarker).some((state) => state.inCall === false), 'hidden hangup-hide detection', 4000);
  assert.deepEqual(await perf(), { rows: 0, apps: 0 }, 'hidden call check must not run heavy scans');
  hangupMarker = calls.length;
  await contents.executeJavaScript(`document.getElementById('hangup-button').hidden = false`);
  await waitFor(() => calls.slice(hangupMarker).some((state) => state.inCall === true), 'hidden hangup-show detection', 4000);
  assert.deepEqual(await perf(), { rows: 0, apps: 0 }, 'hidden call check must not run heavy scans');

  // 5c. Leaving the call and returning to the foreground refreshes tab state
  // with changes made while hidden.
  hangupMarker = calls.length;
  await contents.executeJavaScript(`document.getElementById('hangup-button').remove()`);
  await waitFor(() => calls.slice(hangupMarker).some((state) => state.inCall === false), 'hangup removal detection', 4000);
  marker = states.length;
  await resetPerf();
  await contents.executeJavaScript(`window.__rowsByKey['row-3'].setAttribute('aria-label', 'Row 3')`);
  await sleep(400);
  assert.deepEqual(await perf(), { rows: 0, apps: 0 }, 'changes while hidden must not run heavy scans');
  contents.send('tabs:foreground', true);
  win.show();
  await waitFor(() => states.slice(marker).some((state) => {
    const entry = state.unread.find((item) => item.id === 'row-3');
    return entry && entry.unread === false;
  }), 'tab refresh after call/foreground', 3000);

  console.log('Performance test passed: single-scan reports, foreground/visibility suppression, call throttling without starving hangup checks.');
}

const timeout = setTimeout(() => { console.error('Performance test timed out'); app.exit(1); }, 90000);

run().then(() => finish(0), (error) => { console.error(error); return finish(1); });

async function finish(code) {
  clearTimeout(timeout);
  try { if (win && !win.isDestroyed()) win.destroy(); } catch {}
  try { if (server) await new Promise((resolve) => server.close(resolve)); } catch {}
  try { if (profile) await rm(profile, { recursive: true, force: true }); } catch (error) { console.error('Performance cleanup failed', error); code = 1; }
  app.exit(code);
}
