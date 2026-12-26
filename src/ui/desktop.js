const byId = id => document.getElementById(id);
let monitoring = false;
let timer = null;
let generation = 0;

function showError(error) {
  byId('error').textContent = error.message || String(error);
  byId('error').hidden = false;
}

async function action(callback) {
  byId('error').hidden = true;
  try {
    return await callback();
  } catch (error) {
    showError(error);
  }
}

function displayState(state) {
  byId('login').checked = state.login.enabled;
  byId('login').disabled = !state.login.available;
  byId('login-status').textContent = state.login.available ?
    `macOS status: ${state.login.status}` : 'Available in the installed Mac app.';
  byId('notifications').checked = state.notificationsEnabled;
  byId('menu-bar-icon').checked = state.showMenuBarIcon;
  byId('confirm-close').checked = state.confirmClose;
  for (const type of ['camera', 'microphone', 'screen']) {
    byId(`${type}-status`).textContent = state[type];
  }
  byId('version').textContent = `Teams-electron - version ${state.version}`;
}

function initializeAttribution() {
  for (const link of document.querySelectorAll('.app-footer a')) {
    link.addEventListener('click', event => {
      event.preventDefault();
      action(() => window.desktop.openBaralLabs());
    });
  }
}

// Mirror of sanitizeMeetingDiagnostics in desktop.cjs: the renderer only
// ever shows short camelCase keys with non-negative safe-integer counts.
const meetingDiagnosticKeyPattern = /^[a-z][a-zA-Z]{0,31}$/;
const maxMeetingDiagnosticEntries = 12;

function meetingDiagnosticsText(counters) {
  if (!counters || typeof counters !== 'object' || Array.isArray(counters)) return '';
  const entries = Object.entries(counters)
    .filter(([key, value]) => meetingDiagnosticKeyPattern.test(key) &&
      typeof value === 'number' && Number.isSafeInteger(value) && value >= 0)
    .sort(([left], [right]) => (left < right ? -1 : left > right ? 1 : 0))
    .slice(0, maxMeetingDiagnosticEntries);
  if (!entries.length) return '';
  return `Meeting: ${entries.map(([key, value]) => `${key} ${value === 0 ? 0 : value}`).join(', ')}`;
}

function stopMonitoring() {
  monitoring = false;
  generation++;
  clearTimeout(timer);
  byId('monitor').textContent = 'Start Monitoring';
  byId('monitor-status').textContent = 'Not monitoring';
  byId('metrics').replaceChildren();
  byId('totals').textContent = '';
  byId('meeting-diagnostics').textContent = '';
}

async function sample() {
  clearTimeout(timer);
  const current = ++generation;
  if (!monitoring || document.hidden) return;
  try {
    const metrics = await window.desktop.diagnostics();
    if (current !== generation || !monitoring || document.hidden) return;
    const rows = metrics.map(metric => {
      const row = document.createElement('tr');
      const name = document.createElement('td');
      name.textContent = metric.type;
      const windows = document.createElement('small');
      windows.textContent = metric.windows.join(', ');
      name.append(windows);
      row.append(name);
      for (const value of [metric.pid, `${metric.cpu.toFixed(1)}%`, `${metric.memoryMiB.toFixed(1)} MiB`]) {
        const cell = document.createElement('td');
        cell.textContent = value;
        row.append(cell);
      }
      return row;
    });
    byId('metrics').replaceChildren(...rows);
    byId('totals').textContent = `${metrics.length} processes - summed resident memory: ${
      metrics.reduce((sum, metric) => sum + metric.memoryMiB, 0).toFixed(0)} MiB`;
    byId('monitor-status').textContent = 'Monitoring locally - refreshing every 2 seconds';
    try {
      const counters = await window.desktop.meetingDiagnostics?.();
      if (current !== generation || !monitoring || document.hidden) return;
      byId('meeting-diagnostics').textContent =
        meetingDiagnosticsText(counters) || 'Meeting: unavailable';
    } catch {
      if (current !== generation || !monitoring || document.hidden) return;
      byId('meeting-diagnostics').textContent = 'Meeting: unavailable';
    }
    timer = setTimeout(sample, 2000);
  } catch (error) {
    if (current !== generation) return;
    stopMonitoring();
    showError(error);
  }
}

async function initialize() {
  const view = new URLSearchParams(location.search).get('view');
  const diagnostics = view === 'diagnostics';
  const about = view === 'about';
  initializeAttribution();
  byId(about ? 'about' : diagnostics ? 'diagnostics' : 'preferences').hidden = false;
  document.body.classList.toggle('about-view', about);
  byId('heading').textContent = about ? 'Teams-electron' : diagnostics ? 'Diagnostics' : 'Preferences';
  document.title = `Teams-electron ${about ? 'About' : diagnostics ? 'Diagnostics' : 'Preferences'}`;
  if (about) {
    const state = await window.desktop.getState();
    byId('about-version').textContent = `Version ${state.version}`;
    return;
  }
  if (diagnostics) {
    byId('subtitle').textContent = 'On-demand CPU and memory usage. No telemetry.';
    byId('monitor').addEventListener('click', () => {
      if (monitoring) stopMonitoring();
      else {
        monitoring = true;
        byId('monitor').textContent = 'Stop Monitoring';
        sample();
      }
    });
    document.addEventListener('visibilitychange', () => {
      generation++;
      clearTimeout(timer);
      if (monitoring && !document.hidden) sample();
      else if (monitoring) byId('monitor-status').textContent = 'Paused while hidden';
    });
    return;
  }
  byId('subtitle').textContent = 'Desktop behavior and macOS privacy controls.';
  displayState(await window.desktop.getState());
  for (const [id, key] of [['login', 'launchAtLogin'], ['notifications', 'notificationsEnabled'],
    ['menu-bar-icon', 'showMenuBarIcon'],
    ['confirm-close', 'confirmClose']]) {
    byId(id).addEventListener('change', () => action(async () => {
      const element = byId(id);
      const disabled = element.disabled;
      element.disabled = true;
      try {
        displayState(await window.desktop.update({ [key]: element.checked }));
      } catch (error) {
        displayState(await window.desktop.getState());
        throw error;
      } finally {
        element.disabled = disabled;
      }
    }));
  }
  for (const button of document.querySelectorAll('[data-system]')) {
    button.addEventListener('click', () => action(() => window.desktop.openSystemSettings(button.dataset.system)));
  }
  byId('request-media').addEventListener('click', () => action(async () => {
    byId('request-media').disabled = true;
    try { displayState(await window.desktop.requestMedia()); }
    finally { byId('request-media').disabled = false; }
  }));
  byId('test-notification').addEventListener('click', () => action(() => window.desktop.testNotification()));
  window.addEventListener('focus', () => action(async () => displayState(await window.desktop.getState())));
}

initialize().catch(showError);
