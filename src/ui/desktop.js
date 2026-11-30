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
  byId('version').textContent = `Autonomique Teams Wrapper - version ${state.version}`;
}

function stopMonitoring() {
  monitoring = false;
  generation++;
  clearTimeout(timer);
  byId('monitor').textContent = 'Start Monitoring';
  byId('monitor-status').textContent = 'Not monitoring';
  byId('metrics').replaceChildren();
  byId('totals').textContent = '';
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
    timer = setTimeout(sample, 2000);
  } catch (error) {
    if (current !== generation) return;
    stopMonitoring();
    showError(error);
  }
}

async function initialize() {
  const diagnostics = new URLSearchParams(location.search).get('view') === 'diagnostics';
  byId(diagnostics ? 'diagnostics' : 'preferences').hidden = false;
  byId('heading').textContent = diagnostics ? 'Diagnostics' : 'Preferences';
  document.title = `Autonomique Teams Wrapper ${diagnostics ? 'Diagnostics' : 'Preferences'}`;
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
