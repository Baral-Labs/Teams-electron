const {
  app, BrowserWindow, dialog, Menu, Notification, session, shell, systemPreferences,
} = require('electron');
const { mkdirSync } = require('node:fs');
const { join } = require('node:path');
const {
  TEAMS_URL, classifyURL, isTeamsURL, browserUserAgent,
} = require('./policy.cjs');
const { loadSettings, saveSettings } = require('./settings.cjs');
const { configureMeetingWindows } = require('./meeting-windows.cjs');

const PARTITION = 'persist:teams';
const WEB_PREFERENCES = {
  nodeIntegration: false,
  nodeIntegrationInSubFrames: false,
  contextIsolation: true,
  sandbox: true,
  webSecurity: true,
  allowRunningInsecureContent: false,
  webviewTag: false,
  partition: PARTITION,
  preload: join(__dirname, 'meeting-preload.cjs'),
};
const reportedBlockedProtocols = new Set();
let activePopup = null;
let nextWindowNumber = 1;
let testNotification = null;

function reportError(title, error) {
  console.error(title, error);
  dialog.showErrorBox(title, error.message || String(error));
}

function reportBlockedLink(url) {
  const protocol = URL.canParse(url) ? new URL(url).protocol : 'invalid URL';
  if (reportedBlockedProtocols.has(protocol)) return;
  reportedBlockedProtocols.add(protocol);
  // Pages may probe native-app protocols repeatedly. Never log sign-in URL contents.
  console.warn(`Blocked navigation (${protocol}): unsupported links are not opened.`);
}

function openExternal(url) {
  // Validate again at the privileged API boundary.
  if (classifyURL(url) !== 'external') {
    reportBlockedLink(url);
    return;
  }
  shell.openExternal(url).catch((error) => reportError('Could not open link', error));
}

function configureWebContents(contents, options = {}) {
  contents.setUserAgent(browserUserAgent(contents.session.getUserAgent()));
  contents.on('before-input-event', (event, input) => {
    if (process.platform !== 'darwin' || input.type !== 'keyDown' ||
        !input.meta || input.control || input.alt || input.shift ||
        input.key.toLowerCase() !== 'q') return;
    event.preventDefault();
    if (!input.isAutoRepeat) app.quit();
  });
  const launch = options.openExternal || openExternal;
  const blocked = options.onBlocked || reportBlockedLink;
  const route = (event) => {
    if (!event.isMainFrame) return;
    const action = classifyURL(event.url);
    if (action === 'internal') return;
    event.preventDefault();
    if (action === 'external') launch(event.url);
    else blocked(event.url);
  };
  contents.on('will-navigate', route);
  contents.on('will-redirect', route);
  contents.on('will-prevent-unload', (event) => {
    if (options.allowUnload && options.allowUnload()) event.preventDefault();
  });
  contents.on('will-attach-webview', (event) => event.preventDefault());
  contents.on('did-create-window', (window) => {
    if (!activePopup || activePopup.opener !== contents) return;
    const reservation = activePopup;
    clearTimeout(reservation.timer);
    window.once('closed', () => {
      if (activePopup === reservation) activePopup = null;
    });
  });
  contents.setWindowOpenHandler(({ url }) => {
    const action = classifyURL(url);
    // OAuth libraries may open a blank window before assigning its sign-in URL.
    const authPlaceholder = url === 'about:blank' &&
      classifyURL(contents.getURL()) === 'internal';
    if (action === 'internal' || authPlaceholder) {
      if (activePopup) {
        if (!activePopup.reported) {
          activePopup.reported = true;
          console.warn('Additional Teams or sign-in popup blocked while a popup is open.');
        }
        return { action: 'deny' };
      }
      const reservation = { opener: contents, reported: false };
      activePopup = reservation;
      // A refused or failed creation does not emit did-create-window.
      reservation.timer = setTimeout(() => {
        if (activePopup === reservation) activePopup = null;
      }, 10000);
      return {
        action: 'allow',
        overrideBrowserWindowOptions: {
          width: 1000,
          height: 760,
          autoHideMenuBar: true,
          webPreferences: { ...WEB_PREFERENCES, session: contents.session },
        },
      };
    }
    if (action === 'external') launch(url);
    else blocked(url);
    return { action: 'deny' };
  });
}

async function requestMediaPermissions(types) {
  let allGranted = true;
  for (const type of types) {
    const granted = await systemPreferences.askForMediaAccess(type);
    if (!granted) allGranted = false;
  }
  return allGranted;
}

function sendTestNotification(focusMain) {
  if (!Notification.isSupported()) {
    reportError('Notifications unavailable', new Error('macOS notifications are not supported.'));
    return;
  }
  if (testNotification) testNotification.close();
  const notification = new Notification({
    title: 'Teams',
    body: 'Test notification from the Teams wrapper.',
  });
  testNotification = notification;
  notification.once('failed', (_event, error) => {
    if (testNotification === notification) testNotification = null;
    reportError('Test notification failed', new Error(error));
  });
  notification.once('close', () => {
    if (testNotification === notification) testNotification = null;
  });
  notification.on('click', focusMain);
  notification.show();
}

function configureSession(teamsSession, notificationsEnabled = () => true) {
  teamsSession.setUserAgent(browserUserAgent(teamsSession.getUserAgent()));
  const allowed = new Set([
    'media', 'display-capture', 'notifications', 'fullscreen', 'clipboard-sanitized-write',
  ]);
  teamsSession.setPermissionCheckHandler((contents, permission, origin) => {
    return Boolean(contents && isTeamsURL(contents.getURL()) &&
      isTeamsURL(origin) && allowed.has(permission) &&
      (permission !== 'notifications' || notificationsEnabled()));
  });
  teamsSession.setPermissionRequestHandler((contents, permission, callback, details) => {
    if (!contents || !isTeamsURL(contents.getURL()) ||
        !isTeamsURL(details.requestingUrl) || !allowed.has(permission) ||
        (permission === 'notifications' && !notificationsEnabled())) {
      console.warn(`Permission denied: ${permission}`);
      callback(false);
      return;
    }
    if (permission !== 'media') {
      callback(true);
      return;
    }
    const types = details.mediaTypes || [];
    if (!types.length || types.some((type) => !['audio', 'video'].includes(type))) {
      console.warn('Permission denied: unspecified media type');
      callback(false);
      return;
    }
    requestMediaPermissions(types.map((type) => type === 'audio' ? 'microphone' : 'camera'))
      .then(callback).catch((error) => {
        callback(false);
        reportError('Could not request media access', error);
      });
  });
  // macOS 15+ supplies the OS picker. Never silently select a screen.
  teamsSession.setDisplayMediaRequestHandler((_request, callback) => {
    callback({});
    reportError('Screen sharing unavailable', new Error(
      'The macOS system screen picker is unavailable. Use macOS 15 or later and allow screen recording in System Settings.',
    ));
  }, { useSystemPicker: true });
  teamsSession.on('will-download', (_event, item) => {
    item.setSaveDialogOptions({ title: 'Save Teams download' });
    item.once('done', (_downloadEvent, state) => {
      if (state !== 'completed' && state !== 'cancelled') {
        reportError('Download failed', new Error(`The download was ${state}. Please try again.`));
      }
    });
  });
}

function createTeamsWindow(show = true) {
  const number = nextWindowNumber++;
  const window = new BrowserWindow({
    title: `Teams - Window ${number}`,
    show,
    width: 1360,
    height: 900,
    minWidth: 800,
    minHeight: 600,
    backgroundColor: '#1f1f1f',
    webPreferences: { ...WEB_PREFERENCES },
  });
  window.on('page-title-updated', (event) => {
    event.preventDefault();
  });
  window.webContents.on('render-process-gone', (_event, details) => {
    reportError('Teams stopped responding', new Error(
      `The Teams renderer exited (${details.reason}). Reload this window to try again.`,
    ));
  });
  return window;
}

function start() {
  // Keep the original profile when changing the display name.
  if (!app.commandLine.hasSwitch('user-data-dir')) {
    const userData = join(app.getPath('appData'), 'Teams Wrapper');
    mkdirSync(userData, { recursive: true });
    app.setPath('userData', userData);
    app.setPath('sessionData', userData);
  }
  app.setName('Teams');
  if (!app.requestSingleInstanceLock()) {
    app.quit();
    return;
  }
  let mainWindow = null;
  let quitting = false;
  let quitDeadline = 0;
  let quitTimer = null;
  let quitWarning = null;
  const clearQuitWarning = () => {
    clearTimeout(quitTimer);
    quitDeadline = 0;
    if (quitWarning && !quitWarning.window.isDestroyed() &&
        quitWarning.window.getTitle() === quitWarning.text) {
      quitWarning.window.setTitle(quitWarning.previousTitle);
    }
    quitWarning = null;
  };
  const focusMain = () => {
    if (!mainWindow) return;
    if (mainWindow.isMinimized()) mainWindow.restore();
    mainWindow.show();
    mainWindow.focus();
  };
  app.on('second-instance', focusMain);
  app.on('before-quit', (event) => {
    if (!mainWindow || mainWindow.isDestroyed()) {
      quitting = true;
      return;
    }
    if (Date.now() <= quitDeadline) {
      clearQuitWarning();
      quitting = true;
      return;
    }
    event.preventDefault();
    clearQuitWarning();
    quitDeadline = Date.now() + 3000;
    const warningWindow = BrowserWindow.getFocusedWindow() || mainWindow;
    const previousTitle = warningWindow.getTitle();
    const warning = 'Press Cmd+Q again to quit Teams';
    quitWarning = { window: warningWindow, previousTitle, text: warning };
    warningWindow.setTitle(warning);
    if (warningWindow.isMinimized()) warningWindow.restore();
    warningWindow.show();
    warningWindow.focus();
    shell.beep();
    quitTimer = setTimeout(clearQuitWarning, 3000);
  });
  app.on('browser-window-created', (_event, window) => {
    configureWebContents(window.webContents, { allowUnload: () => quitting });
  });
  app.whenReady().then(() => {
    let settings = loadSettings(app.getPath('userData'));
    configureSession(session.fromPartition(PARTITION), () => settings.notificationsEnabled);
    const loadTeams = (window) => {
      window.loadURL(TEAMS_URL).catch((error) => {
        if (error.code !== 'ERR_ABORTED') reportError('Could not load Teams', error);
      });
    };
    const openTeamsWindow = () => {
      const window = createTeamsWindow();
      loadTeams(window);
      return window;
    };
    const meetingWindows = configureMeetingWindows({
      openWindow: openTeamsWindow,
      reportError,
      onChange: () => {
        const item = Menu.getApplicationMenu()?.getMenuItemById('return-to-meeting');
        if (item) item.enabled = meetingWindows.hasMeeting();
      },
    });
    Menu.setApplicationMenu(Menu.buildFromTemplate([
      { role: 'appMenu' },
      { role: 'editMenu' },
      { label: 'View', submenu: [
        { role: 'reload' }, { role: 'forceReload' },
        { role: 'resetZoom' }, { role: 'zoomIn' }, { role: 'zoomOut' },
        { type: 'separator' }, { role: 'togglefullscreen' },
      ] },
      { label: 'Teams', submenu: [
        { label: 'New Teams Window', accelerator: 'CmdOrCtrl+N', click: openTeamsWindow },
        {
          id: 'return-to-meeting',
          label: 'Return to Meeting Window',
          accelerator: 'CmdOrCtrl+Alt+R',
          enabled: false,
          click: meetingWindows.focusMeeting,
        },
        { role: 'close' },
        { label: 'Go to Teams Home', click: () => {
          const window = BrowserWindow.getFocusedWindow() || mainWindow;
          loadTeams(window);
        } },
        { label: 'Show Teams', accelerator: 'CmdOrCtrl+Shift+T', click: focusMain },
        { type: 'separator' },
        { label: 'Send Test Notification', click: () => sendTestNotification(focusMain) },
        { label: 'Request Camera and Microphone Access...', click: () => {
          requestMediaPermissions(['camera', 'microphone']).then(() => {
            const camera = systemPreferences.getMediaAccessStatus('camera');
            const microphone = systemPreferences.getMediaAccessStatus('microphone');
            return dialog.showMessageBox(mainWindow, {
              type: 'info',
              title: 'Camera and Microphone Access',
              message: `Camera: ${camera}\nMicrophone: ${microphone}`,
              detail: 'If access is denied, check Privacy & Security in macOS System Settings.',
              buttons: ['OK'],
            });
          }).catch((error) => reportError('Could not request media access', error));
        } },
      ] },
      { label: 'Settings', submenu: [
        {
          label: 'Launch at Login',
          type: 'checkbox',
          enabled: process.platform === 'darwin' && app.isPackaged,
          checked: app.getLoginItemSettings().openAtLogin,
          click: (item) => {
            try {
              app.setLoginItemSettings({ openAtLogin: item.checked });
              const actual = app.getLoginItemSettings().openAtLogin;
              if (actual !== item.checked) {
                throw new Error('macOS did not apply the login setting. Check System Settings > General > Login Items.');
              }
            } catch (error) {
              item.checked = !item.checked;
              reportError('Could not update launch at login', error);
            }
          },
        },
        {
          label: 'Teams Notifications',
          type: 'checkbox',
          checked: settings.notificationsEnabled,
          click: (item) => {
            const updated = { ...settings, notificationsEnabled: item.checked };
            try {
              saveSettings(app.getPath('userData'), updated);
              settings = updated;
            } catch (error) {
              item.checked = settings.notificationsEnabled;
              reportError('Could not update notification setting', error);
            }
          },
        },
      ] },
      { role: 'windowMenu' },
    ]));
    mainWindow = openTeamsWindow();
    mainWindow.on('close', (event) => {
      if (!quitting) {
        event.preventDefault();
        mainWindow.hide();
      }
    });
    app.on('activate', focusMain);
  }).catch((error) => {
    reportError('Could not start Teams', error);
    app.exit(1);
  });
}

module.exports = {
  configureWebContents, configureSession, createTeamsWindow, sendTestNotification, start, WEB_PREFERENCES,
};
if (require.main === module) start();
