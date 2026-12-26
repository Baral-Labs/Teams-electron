const assert = require('node:assert/strict');
const { test } = require('node:test');
const { readFileSync } = require('node:fs');
const { join } = require('node:path');
const { pathToFileURL } = require('node:url');
const Module = require('node:module');

// --- Fake Electron so the real configureDesktop IPC wiring can run in Node ---
class FakeBrowserWindow {
  constructor() {
    this.webContents = { isDestroyed: () => false, getOSProcessId: () => 4242 };
  }
  isDestroyed() { return false; }
  once() {}
  show() {}
  getTitle() { return 'Fake'; }
  loadFile() { return Promise.resolve(); }
  static getAllWindows() { return []; }
}
const handlers = new Map();
const fakeElectron = {
  app: {
    isPackaged: false,
    getVersion: () => '0.0.0-test',
    getLoginItemSettings: () => ({ openAtLogin: false, status: 'not-registered' }),
    getAppMetrics: () => [{
      pid: 7, type: 'Renderer',
      cpu: { percentCPUUsage: 2.5 }, memory: { workingSetSize: 1024 },
    }],
    once: () => {},
  },
  BrowserWindow: FakeBrowserWindow,
  ipcMain: { handle: (channel, fn) => handlers.set(channel, fn) },
  Menu: { buildFromTemplate: () => ({}) },
  nativeImage: { createFromPath: () => ({ isEmpty: () => false }) },
  shell: { openExternal: async () => {} },
  systemPreferences: { getMediaAccessStatus: () => 'restricted' },
  Tray: class {},
};
const originalLoad = Module._load;
Module._load = function (request, ...args) {
  if (request === 'electron') return fakeElectron;
  return originalLoad.call(this, request, ...args);
};
delete require.cache[require.resolve('../src/desktop.cjs')];
let configureDesktop;
let sanitizeMeetingDiagnostics;
try {
  ({ configureDesktop, sanitizeMeetingDiagnostics } = require('../src/desktop.cjs'));
} finally {
  Module._load = originalLoad;
}

const panelURL = pathToFileURL(join(__dirname, '..', 'src', 'ui', 'desktop.html')).href;

function setup(meetingWindowsExtra = {}) {
  handlers.clear();
  const desktop = configureDesktop({
    getSettings: () => ({
      notificationsEnabled: true, confirmClose: true, showMenuBarIcon: false,
    }),
    updateSettings: () => {},
    focusMain: () => {},
    openWindow: () => {},
    meetingWindows: {
      hasMeeting: () => false, focusMeeting: () => {}, ...meetingWindowsExtra,
    },
    teamsWindows: new Set(),
    requestMedia: async () => {},
    testNotification: () => {},
    reportError: () => {},
    onLoginChange: () => {},
  });
  const diagnosticsWindow = desktop.openPanel('diagnostics');
  const preferencesWindow = desktop.openPanel('preferences');
  const eventFor = (window) => {
    const sender = window.webContents;
    const frame = { url: `${panelURL}?view=diagnostics` };
    sender.mainFrame = frame;
    return { sender, senderFrame: frame };
  };
  return { desktop, diagnosticsWindow, preferencesWindow, eventFor };
}

test('meeting diagnostics keep only short camelCase counter keys with safe integer counts, sorted and capped', () => {
  assert.equal(typeof sanitizeMeetingDiagnostics, 'function');
  const input = {
    companions: 0,
    activeMeetings: 2,
    totalRejected: 42,
    // Everything below must be dropped.
    ActiveMeetings: 9,
    active_meetings: 9,
    'active-meetings': 9,
    meeting1Count: 9,
    'meeting url': 9,
    'https://evil.example/x': 9,
    ['a'.repeat(33)]: 9,
    '': 9,
    _hidden: 9,
    meetingUrl: 'https://evil.example/',
    note: 'someone in a meeting',
    active: true,
    ratio: 1.5,
    negative: -1,
    notANumber: NaN,
    infinite: Infinity,
    unsafe: 2 ** 53,
    stringCount: '3',
    nested: { meetings: 1 },
    list: [1],
    missing: undefined,
    nothing: null,
  };
  assert.deepEqual(sanitizeMeetingDiagnostics(input), {
    activeMeetings: 2,
    companions: 0,
    totalRejected: 42,
  });
  // Input is not mutated and the result is a fresh object.
  assert.equal(input.active_meetings, 9);
  assert.notEqual(sanitizeMeetingDiagnostics(input), input);

  const manyLetters = {};
  for (const suffix of ['o', 'n', 'm', 'l', 'k', 'j', 'i', 'h', 'g', 'f', 'e', 'd', 'c', 'b', 'a']) {
    manyLetters[`count${suffix}`] = 1;
  }
  const capped = sanitizeMeetingDiagnostics(manyLetters);
  assert.equal(Object.keys(capped).length, 12);
  assert.deepEqual(Object.keys(capped), [
    'counta', 'countb', 'countc', 'countd', 'counte', 'countf',
    'countg', 'counth', 'counti', 'countj', 'countk', 'countl',
  ]);
});

test('meeting diagnostics reject non-object input and prototype-polluting keys', () => {
  for (const input of [null, undefined, 42, 'counters', true, [], () => {}]) {
    assert.deepEqual(sanitizeMeetingDiagnostics(input), {});
  }
  const parsed = JSON.parse('{"__proto__":1,"polluted":2}');
  assert.deepEqual(sanitizeMeetingDiagnostics(parsed), { polluted: 2 });
  assert.equal({}.polluted, undefined);
});

test('meeting diagnostics IPC is guarded to the diagnostics panel only', async () => {
  const { diagnosticsWindow, preferencesWindow, eventFor } = setup({
    diagnostics: () => ({
      activeMeetings: 1,
      companionsPending: 0,
      meetingUrl: 'https://evil.example/',
      secretName: 'Ada',
      'bad-key': 5,
      badValue: 'nope',
    }),
  });
  const handler = handlers.get('desktop:meeting-diagnostics');
  assert.equal(typeof handler, 'function');
  assert.deepEqual(await handler(eventFor(diagnosticsWindow)), {
    activeMeetings: 1,
    companionsPending: 0,
  });
  await assert.rejects(handler(eventFor(preferencesWindow)), /rejected/);
  const outsider = eventFor(diagnosticsWindow);
  outsider.sender = { isDestroyed: () => false };
  await assert.rejects(handler(outsider), /rejected/);
});

test('meeting diagnostics IPC returns an empty object when the supplier is missing or throws', async () => {
  const missing = setup({});
  assert.deepEqual(
    await handlers.get('desktop:meeting-diagnostics')(missing.eventFor(missing.diagnosticsWindow)),
    {},
  );
  const throwing = setup({
    diagnostics: () => { throw new Error('boom'); },
  });
  assert.deepEqual(
    await handlers.get('desktop:meeting-diagnostics')(throwing.eventFor(throwing.diagnosticsWindow)),
    {},
  );
});

test('existing process metrics IPC still works from the diagnostics panel', async () => {
  const { diagnosticsWindow, preferencesWindow, eventFor } = setup({
    diagnostics: () => ({ activeMeetings: 1 }),
  });
  const handler = handlers.get('desktop:diagnostics');
  assert.equal(typeof handler, 'function');
  assert.deepEqual(await handler(eventFor(diagnosticsWindow)), [{
    pid: 7, type: 'Renderer', windows: [], cpu: 2.5, memoryMiB: 1,
  }]);
  await assert.rejects(handler(eventFor(preferencesWindow)), /rejected/);
});

test('preload, panel markup and renderer wire the meeting line without the metrics API changing', () => {
  const preload = readFileSync(join(__dirname, '..', 'src', 'ui-preload.cjs'), 'utf8');
  assert.match(preload, /diagnostics:\s*\(\) => ipcRenderer\.invoke\('desktop:diagnostics'\)/);
  assert.match(preload, /meetingDiagnostics:\s*\(\) => ipcRenderer\.invoke\('desktop:meeting-diagnostics'\)/);

  const html = readFileSync(join(__dirname, '..', 'src', 'ui', 'desktop.html'), 'utf8');
  assert.match(html, /id="meeting-diagnostics"/);
  const diagnosticsMain = html.slice(html.indexOf('<main id="diagnostics"'));
  assert.match(diagnosticsMain, /id="meeting-diagnostics"/);

  const renderer = readFileSync(join(__dirname, '..', 'src', 'ui', 'desktop.js'), 'utf8');
  assert.match(renderer, /window\.desktop\.diagnostics\(\)/);
  assert.match(renderer, /meetingDiagnostics/);
  assert.match(renderer, /meeting-diagnostics/);
  assert.doesNotMatch(renderer, /innerHTML/);
});
