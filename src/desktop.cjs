const { app, BrowserWindow, ipcMain, Menu, nativeImage, shell, systemPreferences, Tray } = require('electron');
const { join } = require('node:path');
const { pathToFileURL } = require('node:url');

// Meeting diagnostics are counters supplied by meetingWindows.diagnostics().
// Only short, purely alphabetic camelCase keys with non-negative safe-integer
// counts may cross to the renderer; everything else (text, URLs, names,
// nested data, ...) is dropped. Keys are sorted and capped for a small line.
const meetingDiagnosticKeyPattern = /^[a-z][a-zA-Z]{0,31}$/;
const maxMeetingDiagnosticEntries = 12;

function sanitizeMeetingDiagnostics(input) {
  if (!input || typeof input !== 'object' || Array.isArray(input)) return {};
  const entries = [];
  for (const [key, value] of Object.entries(input)) {
    if (!meetingDiagnosticKeyPattern.test(key) ||
        typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0) continue;
    entries.push([key, value === 0 ? 0 : value]);
  }
  entries.sort(([left], [right]) => (left < right ? -1 : left > right ? 1 : 0));
  return Object.fromEntries(entries.slice(0, maxMeetingDiagnosticEntries));
}

function configureDesktop({ getSettings, updateSettings, focusMain, openWindow,
  meetingWindows, teamsWindows, requestMedia, testNotification, reportError, onLoginChange }) {
  const panels = new Map();
  let tray = null;
  const panelPath = join(__dirname, 'ui', 'desktop.html');
  const panelURL = pathToFileURL(panelPath).href;
  const systemSettings = {
    camera: 'x-apple.systempreferences:com.apple.preference.security?Privacy_Camera',
    microphone: 'x-apple.systempreferences:com.apple.preference.security?Privacy_Microphone',
    screen: 'x-apple.systempreferences:com.apple.preference.security?Privacy_ScreenCapture',
    notifications: 'x-apple.systempreferences:com.apple.Notifications-Settings.extension',
    login: 'x-apple.systempreferences:com.apple.LoginItems-Settings.extension',
  };
  const baralLabsURL = 'https://baral-labs.com/';

  function state() {
    const login = app.getLoginItemSettings();
    return {
      notificationsEnabled: getSettings().notificationsEnabled,
      confirmClose: getSettings().confirmClose,
      showMenuBarIcon: getSettings().showMenuBarIcon,
      login: {
        available: app.isPackaged && process.platform === 'darwin',
        enabled: login.openAtLogin || login.status === 'requires-approval',
        status: login.status || (login.openAtLogin ? 'enabled' : 'not-registered'),
      },
      camera: systemPreferences.getMediaAccessStatus('camera'),
      microphone: systemPreferences.getMediaAccessStatus('microphone'),
      screen: systemPreferences.getMediaAccessStatus('screen'),
      version: app.getVersion(),
    };
  }

  function update(patch) {
    if (!patch || Array.isArray(patch) || typeof patch !== 'object' ||
        Object.entries(patch).some(([key, value]) =>
          !['notificationsEnabled', 'confirmClose', 'showMenuBarIcon', 'launchAtLogin'].includes(key) ||
          typeof value !== 'boolean')) {
      throw new Error('Invalid preferences update.');
    }
    if (patch.launchAtLogin !== undefined) {
      if (!app.isPackaged || process.platform !== 'darwin') {
        throw new Error('Launch at login is available only in the installed Mac app.');
      }
      app.setLoginItemSettings({ openAtLogin: patch.launchAtLogin });
      const login = app.getLoginItemSettings();
      if (login.openAtLogin !== patch.launchAtLogin &&
          !(patch.launchAtLogin && login.status === 'requires-approval')) {
        throw new Error('macOS did not apply the login setting. Check System Settings > General > Login Items.');
      }
      onLoginChange();
    }
    const { launchAtLogin: _login, ...preferences } = patch;
    if (Object.keys(preferences).length) {
      const prepared = patch.showMenuBarIcon === true && !tray;
      if (prepared) createTray();
      try {
        updateSettings(preferences);
      } catch (error) {
        if (prepared) { tray.destroy(); tray = null; }
        throw error;
      }
    }
    return state();
  }

  function trusted(event, requiredKind) {
    const entry = [...panels].find(([, window]) =>
      !window.isDestroyed() && window.webContents === event.sender);
    return entry && (!requiredKind || entry[0] === requiredKind) &&
      event.senderFrame && !event.sender.isDestroyed() &&
      event.senderFrame === event.sender.mainFrame &&
      event.senderFrame.url.split('?')[0] === panelURL;
  }

  function handle(channel, action, requiredKind) {
    ipcMain.handle(channel, async (event, ...args) => {
      if (!trusted(event, requiredKind)) throw new Error('Desktop settings request rejected.');
      return action(...args);
    });
  }

  handle('desktop:state', state);
  handle('desktop:update', update, 'preferences');
  handle('desktop:system-settings', async kind => {
    if (!Object.hasOwn(systemSettings, kind)) throw new Error('Unknown macOS settings panel.');
    await shell.openExternal(systemSettings[kind]);
  });
  handle('desktop:request-media', async () => {
    await requestMedia(['camera', 'microphone']);
    return state();
  }, 'preferences');
  handle('desktop:test-notification', testNotification, 'preferences');
  handle('desktop:diagnostics', () => {
    const titles = new Map();
    for (const window of BrowserWindow.getAllWindows()) {
      for (const contents of [window.webContents, ...(window.getAllTeamsWebContents?.() || [])].filter(contents => contents && !contents.isDestroyed())) {
        const pid = contents.getOSProcessId();
        const names = titles.get(pid) || [];
        names.push(window.getTitle());
        titles.set(pid, names);
      }
    }
    return app.getAppMetrics().map(metric => ({
      pid: metric.pid, type: metric.type,
      windows: titles.get(metric.pid) || [],
      cpu: metric.cpu.percentCPUUsage,
      memoryMiB: metric.memory.workingSetSize / 1024,
    }));
  }, 'diagnostics');
  handle('desktop:meeting-diagnostics', () => {
    try {
      if (typeof meetingWindows?.diagnostics !== 'function') return {};
      return sanitizeMeetingDiagnostics(meetingWindows.diagnostics());
    } catch {
      return {};
    }
  }, 'diagnostics');
  handle('desktop:open-baral-labs', async () => {
    await shell.openExternal(baralLabsURL);
  });

  function openPanel(kind) {
    let window = panels.get(kind);
    if (!window || window.isDestroyed()) {
      const about = kind === 'about';
      window = new BrowserWindow({
        title: about ? 'About Teams-electron' : kind === 'preferences' ? 'Teams-electron Preferences' : 'Teams-electron Diagnostics',
        width: about ? 420 : 680, height: about ? 280 : 720,
        minWidth: about ? 360 : 560, minHeight: about ? 240 : 520, show: false,
        webPreferences: {
          nodeIntegration: false, contextIsolation: true, sandbox: true,
          preload: join(__dirname, 'ui-preload.cjs'),
        },
      });
      window.isDesktopPanel = true;
      panels.set(kind, window);
      window.once('closed', () => panels.delete(kind));
      window.once('ready-to-show', () => { if (!window.isDestroyed()) window.show(); });
      window.loadFile(panelPath, { query: { view: kind } }).catch(error => {
        reportError('Could not open Teams settings', error);
        if (!window.isDestroyed()) window.destroy();
      });
    } else {
      if (window.isMinimized()) window.restore();
      window.show();
      window.focus();
    }
    return window;
  }

  function createTray() {
    const image = nativeImage.createFromPath(app.isPackaged ?
      join(process.resourcesPath, 'teams-tray.png') : join(__dirname, '..', 'build', 'teams.png'));
    if (image.isEmpty()) throw new Error('Could not load the menu-bar icon.');
    tray = new Tray(image.resize({ width: 18, height: 18 }));
    tray.setToolTip('Teams-electron');
    tray.on('double-click', focusMain);
  }

  function refresh() {
    if (getSettings().showMenuBarIcon && !tray) createTray();
    else if (!getSettings().showMenuBarIcon && tray) {
      tray.destroy();
      tray = null;
    }
    const shortcuts = () => [
      { label: 'Show Teams', click: focusMain },
      { label: 'New Teams Window', click: openWindow },
      { label: 'Return to Meeting Window', enabled: meetingWindows.hasMeeting(),
        click: meetingWindows.focusMeeting },
      { type: 'separator' },
      ...[...teamsWindows].filter(window => !window.isDestroyed()).map(window => ({
        label: window.getTitle(),
        click: () => {
          if (window.isMinimized()) window.restore();
          window.show();
          window.focus();
        },
      })),
      { type: 'separator' },
      { label: 'Preferences...', click: () => openPanel('preferences') },
      { label: 'Diagnostics...', click: () => openPanel('diagnostics') },
    ];
    if (tray) tray.setContextMenu(Menu.buildFromTemplate([
      ...shortcuts(), { type: 'separator' }, { role: 'quit' },
    ]));
    app.dock?.setMenu(Menu.buildFromTemplate(shortcuts()));
  }
  app.once('will-quit', () => { if (tray) tray.destroy(); });
  refresh();
  return { openPanel, refresh, update, state };
}

module.exports = { configureDesktop, sanitizeMeetingDiagnostics };
