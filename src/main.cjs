const {
  app, BrowserWindow, WebContentsView, dialog, Menu, Notification, screen, session, shell, systemPreferences,
} = require('electron');
const { mkdirSync } = require('node:fs');
const { join } = require('node:path');
const {
  TEAMS_URL, classifyURL, isTeamsURL, browserUserAgent, fixtureOrigin,
} = require('./policy.cjs');
const { loadSettings, saveSettings, resetDamagedSettings } = require('./settings.cjs');
const { configureMeetingWindows } = require('./meeting-windows.cjs');
const { configurePopups } = require('./popups.cjs');
const { fitBounds } = require('./window-state.cjs');
const { configureDesktop } = require('./desktop.cjs');
const { createTabController } = require('./tab-controller.cjs');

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
let nextWindowNumber = 1;
let testNotification = null;
let mediaPermissionQueue = Promise.resolve();
let creatingShell = false;
const isCreatingShell = () => creatingShell;
const pendingMediaPermissions = new Map();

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

function confirmActiveMeetingNavigation(contents, meetingWindows, action = 'navigate') {
  const protectedMeeting = action === 'reload'
    ? meetingWindows?.protects?.(contents)
    : meetingWindows?.protectsActive?.(contents);
  if (!protectedMeeting) return true;
  const window = BrowserWindow.fromWebContents(contents);
  const prompt = {
    type: 'question', title: 'Leave Teams Meeting?',
    message: action === 'reload' ? 'Reload the active Teams meeting?' : 'Navigate away from the active Teams meeting?',
    detail: 'The meeting stage may be interrupted.',
    buttons: ['Cancel', action === 'reload' ? 'Reload' : 'Continue'],
    defaultId: 0, cancelId: 0, noLink: true,
  };
  return (window ? dialog.showMessageBoxSync(window, prompt) : dialog.showMessageBoxSync(prompt)) === 1;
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
  contents.on('before-input-event', (event, input) => {
    if (input.type !== 'keyDown' || !input.meta || input.control || input.alt ||
        input.key.toLowerCase() !== 'r' || !options.meetingWindows?.protects?.(contents)) return;
    event.preventDefault();
    if (confirmActiveMeetingNavigation(contents, options.meetingWindows, 'reload')) {
      if (input.shift) contents.reloadIgnoringCache();
      else contents.reload();
    }
  });
  const launch = options.openExternal || openExternal;
  const blocked = options.onBlocked || reportBlockedLink;
  const fixture = fixtureOrigin(options.fixtureOrigin);
  const route = (event, redirect = false) => {
    if (!event.isMainFrame) return;
    if (BrowserWindow.fromWebContents(contents)?.isDesktopPanel) {
      event.preventDefault();
      return;
    }
    if (fixture && fixtureOrigin(event.url) === fixture) return;
    const action = classifyURL(event.url);
    // External links already route through the system browser. Only an active
    // Teams stage needs protection from a top-level Teams navigation; auth and
    // prejoin flows are deliberately not records yet.
    if (!redirect && action === 'internal' && isTeamsURL(event.url) &&
        !confirmActiveMeetingNavigation(contents, options.meetingWindows)) {
      event.preventDefault();
      return;
    }
    if (action === 'internal') return;
    event.preventDefault();
    if (action === 'external') launch(event.url);
    else blocked(event.url);
  };
  contents.on('will-navigate', event => route(event));
  contents.on('will-redirect', event => route(event, true));
  contents.on('will-prevent-unload', (event) => {
    if (options.allowUnload && options.allowUnload()) event.preventDefault();
  });
  contents.on('will-attach-webview', (event) => event.preventDefault());
  configurePopups(contents, {
    webPreferences: WEB_PREFERENCES, launch, blocked,
    onCreated: (popup, details) => {
      options.meetingWindows?.popupCreated?.(details);
      options.onPopupCreated?.(popup);
    },
  });
}

async function requestMediaPermissions(types) {
  const requests = types.map(type => {
    let request = pendingMediaPermissions.get(type);
    if (!request) {
      request = mediaPermissionQueue.then(() => systemPreferences.askForMediaAccess(type));
      const clear = () => { pendingMediaPermissions.delete(type); };
      // Only the scheduling tail recovers; the caller still receives any rejection.
      mediaPermissionQueue = request.then(clear, clear);
      pendingMediaPermissions.set(type, request);
    }
    return request;
  });
  return (await Promise.all(requests)).every(Boolean);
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

function createTeamsWindow(show = true, state, options = {}) {
  const number = nextWindowNumber++;
  const primary = screen.getPrimaryDisplay();
  const bounds = fitBounds(state?.bounds, [
    primary.workArea,
    ...screen.getAllDisplays().filter(display => display.id !== primary.id).map(display => display.workArea),
  ]);
  creatingShell = true;
  let window;
  try { window = new BrowserWindow({
    title: `Teams - Window ${number}`,
    show,
    ...bounds,
    minWidth: Math.min(800, bounds.width),
    minHeight: Math.min(600, bounds.height),
    alwaysOnTop: state?.alwaysOnTop || false,
    backgroundColor: '#1f1f1f',
    ...(process.platform === 'darwin' ? { titleBarStyle: 'hiddenInset', trafficLightPosition: { x: 12, y: 12 } } : {}),
    webPreferences: { nodeIntegration: false, contextIsolation: true, sandbox: true,
      preload: join(__dirname, 'tabbar-preload.cjs') },
  }); } finally { creatingShell = false; }
  // Consumers that create the tab controller immediately after this helper
  // must see the meeting API first.
  if (options.meetingWindows) window.meetingWindows = options.meetingWindows;
  const fixture = fixtureOrigin(options.fixtureOrigin);
  const views = new Map();
  let visibleView;
  // Teams's PWA header must never steal clicks from the launcher or search.
  const disableWebDragCSS = '*, *::before, *::after { -webkit-app-region: no-drag !important; app-region: no-drag !important; }';
  const makeView = () => {
    const view = new WebContentsView({ webPreferences: { ...WEB_PREFERENCES,
      ...(fixture ? { additionalArguments: [`--teams-tab-fixture=${fixture}`] } : {}) } });
    const contents = view.webContents;
    configureWebContents(contents, options);
    contents.on('did-finish-load', () => contents.insertCSS(disableWebDragCSS).catch(() => {}));
    contents.on('render-process-gone', (_event, details) => {
      if (details.reason !== 'clean-exit') reportError('Teams stopped responding', new Error(
        `The Teams renderer exited (${details.reason}). Reload this window to try again.`,
      ));
    });
    window.contentView.addChildView(view);
    window.emit('teams-view-created', contents);
    return view;
  };
  const primaryView = makeView();
  visibleView = primaryView;
  const teamsContents = primaryView.webContents;
  window.getPrimaryTeamsWebContents = () => teamsContents;
  window.getTeamsWebContents = () => visibleView.webContents;
  window.getAllTeamsWebContents = () => [teamsContents, ...[...views.values()].map(view => view.webContents)].filter(contents => !contents.isDestroyed());
  window.getTabViewCount = () => window.getAllTeamsWebContents().length;
  // A debounced call report can arrive after a dedicated view has taken focus.
  window.getTabIdForWebContents = contents => contents === teamsContents
    ? window.tabController?.primaryTabId
    : [...views].find(([, view]) => view.webContents === contents)?.[0];
  const resizeView = () => {
    if (window.isDestroyed()) return;
    const [width, height] = window.getContentSize();
    for (const view of [primaryView, ...views.values()]) view.setBounds({ x: 0, y: 38, width, height: Math.max(0, height - 38) });
  };
  window.showTabView = (tab, url) => {
    let target = primaryView;
    if (tab.kind === 'view') {
      target = views.get(tab.id);
      if (!target) {
        target = makeView();
        views.set(tab.id, target);
        const createdView = target;
        target.webContents.once('destroyed', () => {
          if (views.get(tab.id) !== createdView) return;
          views.delete(tab.id);
          if (!window.isDestroyed()) window.contentView.removeChildView(createdView);
          if (visibleView === createdView) {
            visibleView = primaryView;
            if (!teamsContents.isDestroyed() && !window.isDestroyed()) primaryView.setVisible(true);
          }
        });
        target.setVisible(false);
        resizeView();
        const contents = target.webContents;
        const appId = tab.chatKey?.startsWith('app:') ? tab.chatKey.slice(4) : null;
        if (appId) {
          const navigateApp = () => {
            if (!isTeamsURL(contents.getURL()) && !(fixture && fixtureOrigin(contents.getURL()) === fixture)) return;
            contents.removeListener('did-finish-load', navigateApp);
            contents.send('tabs:navigate-app', appId);
          };
          contents.on('did-finish-load', navigateApp);
        }
        contents.loadURL(url).catch(error => {
          if (!contents.isDestroyed() && error.code !== 'ERR_ABORTED') reportError('Could not load Teams', error);
        });
      }
    }
    if (visibleView !== target) { visibleView.setVisible(false); target.setVisible(true); visibleView = target; }
    if (!target.webContents.isDestroyed()) target.webContents.focus();
  };
  window.removeTabView = id => {
    const view = views.get(id);
    if (!view) return;
    views.delete(id);
    if (visibleView === view) { visibleView = primaryView; if (!window.isDestroyed()) primaryView.setVisible(true); }
    if (!window.isDestroyed()) window.contentView.removeChildView(view);
    if (!view.webContents.isDestroyed()) view.webContents.close({ waitForBeforeUnload: false });
  };
  resizeView();
  window.on('resize', resizeView);
  window.once('closed', () => {
    for (const id of [...views.keys()]) window.removeTabView(id);
    if (!teamsContents.isDestroyed()) teamsContents.close({ waitForBeforeUnload: false });
  });
  window.webContents.on('will-navigate', event => event.preventDefault());
  window.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  let shellClosing = false;
  window.on('close', () => { shellClosing = true; });
  window.loadFile(join(__dirname, 'ui', 'tabbar.html')).catch(error => {
    if (!window.isDestroyed() && !shellClosing && error.code !== 'ERR_ABORTED') reportError('Could not load tab bar', error);
  });
  window.on('page-title-updated', (event) => {
    event.preventDefault();
  });
  if (state?.maximized) window.once('ready-to-show', () => window.maximize());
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
  let quitNotice = null;
  let settings;
  let desktop = null;
  let meetingWindows;
  const teamsWindows = new Set();
  let pendingWindows = {};
  let layoutTimer = null;
  let layoutErrorReported = false;
  const syncSettingsMenu = () => {
    const menu = Menu.getApplicationMenu();
    const notifications = menu?.getMenuItemById('notifications');
    const confirmClose = menu?.getMenuItemById('confirm-close');
    const login = menu?.getMenuItemById('launch-at-login');
    if (notifications) notifications.checked = settings.notificationsEnabled;
    if (confirmClose) confirmClose.checked = settings.confirmClose;
    if (login) {
      const state = app.getLoginItemSettings();
      login.checked = state.openAtLogin || state.status === 'requires-approval';
    }
    desktop?.refresh();
  };
  const persistSettings = (patch) => {
    const updated = { ...settings, windows: { ...settings.windows, ...pendingWindows }, ...patch };
    saveSettings(app.getPath('userData'), updated);
    settings = updated;
    pendingWindows = {};
    clearTimeout(layoutTimer);
    layoutErrorReported = false;
    syncSettingsMenu();
  };
  const flushLayout = () => {
    if (!Object.keys(pendingWindows).length) return;
    try { persistSettings({}); }
    catch (error) {
      if (!layoutErrorReported) reportError('Could not remember window layout', error);
      else console.error('Could not remember window layout', error);
      layoutErrorReported = true;
    }
  };
  const trackTeamsWindow = (window, key, primary = false) => {
    teamsWindows.add(window);
    const contents = window.getPrimaryTeamsWebContents?.() || window.webContents;
    let zoom = settings.windows[key]?.zoom || 1;
    const remember = () => {
      if (!key || Number(key) > 99 || window.isDestroyed()) return;
      pendingWindows[key] = {
        bounds: window.getNormalBounds(), zoom,
        maximized: window.isMaximized(), alwaysOnTop: window.isAlwaysOnTop(),
      };
      clearTimeout(layoutTimer);
      layoutTimer = setTimeout(flushLayout, 400);
    };
    for (const event of ['move', 'resize', 'maximize', 'unmaximize', 'always-on-top-changed']) {
      window.on(event, remember);
    }
    const rememberZoom = () => {
      if (window.isDestroyed()) return;
      const active = window.getTeamsWebContents?.() || contents;
      if (active.isDestroyed()) return;
      zoom = Math.max(0.5, Math.min(3, active.getZoomFactor()));
      remember();
    };
    const trackContents = target => {
      const applyZoom = () => { if (!target.isDestroyed()) { target.setZoomMode('isolated'); target.setZoomFactor(zoom); } };
      applyZoom();
      target.on('did-finish-load', applyZoom);
      target.on('zoom-changed', () => setImmediate(rememberZoom));
    };
    trackContents(contents);
    window.on('teams-view-created', trackContents);
    let closingView = false;
    const closeViews = () => {
      const remaining = window.getAllTeamsWebContents();
      if (!remaining.length) { if (!window.isDestroyed()) window.close(); return; }
      const target = remaining.at(-1);
      const stopped = () => {
        if (!quitting) {
          closingView = false;
          target.removeListener('destroyed', next);
          // Earlier secondary views may already have closed before a later view vetoed.
          if (!window.isDestroyed() && window.tabController?.model.active.kind === 'view') {
            const active = window.tabController.model.active;
            window.showTabView(active, active.url);
          }
        }
      };
      const next = () => { target.removeListener('will-prevent-unload', stopped); closeViews(); };
      target.once('will-prevent-unload', stopped);
      target.once('destroyed', next);
      target.close({ waitForBeforeUnload: true });
    };
    window.on('close', (event) => {
      remember();
      flushLayout();
      if (closingView || contents.isDestroyed()) return;
      if (quitting) {
        if (window.getTeamsWebContents) {
          event.preventDefault(); closingView = true;
          window.once('closed', () => app.quit());
          closeViews();
        }
        return;
      }
      if (primary) {
        event.preventDefault();
        window.hide();
      } else if (settings.confirmClose && (key || isTeamsURL(contents.getURL())) &&
          dialog.showMessageBoxSync(window, {
        type: 'question', title: 'Close Teams Window?',
        message: 'Close this Teams window?',
        detail: meetingWindows.inCall(window)
          ? 'Teams is showing the Leave control in this window. Closing it may end your call.'
          : 'Closing can end any call or unsaved work in this window.',
        buttons: ['Cancel', 'Close Window'], defaultId: 0, cancelId: 0, noLink: true,
      }) !== 1) {
        event.preventDefault();
      } else if (window.getTeamsWebContents) {
        event.preventDefault();
        closingView = true;
        closeViews();
      }
    });
    window.once('closed', () => {
      teamsWindows.delete(window);
      desktop?.refresh();
    });
    window.on('page-title-updated', () => setImmediate(() => desktop?.refresh()));
    const topItem = Menu.getApplicationMenu()?.getMenuItemById('always-on-top');
    if (topItem && BrowserWindow.getFocusedWindow() === window) {
      topItem.enabled = true;
      topItem.checked = window.isAlwaysOnTop();
    }
    desktop?.refresh();
    return rememberZoom;
  };
  const rememberWindow = new WeakMap();
  const clearQuitWarning = () => {
    clearTimeout(quitTimer);
    quitDeadline = 0;
    if (quitWarning && !quitWarning.window.isDestroyed() &&
        quitWarning.window.getTitle() === quitWarning.text) {
      quitWarning.window.setTitle(quitWarning.previousTitle);
    }
    quitWarning = null;
    for (const window of teamsWindows) if (!window.isDestroyed() && window.tabController) window.webContents.send('tabbar:quit-warning', false);
    if (quitNotice && !quitNotice.isDestroyed()) quitNotice.destroy();
    quitNotice = null;
  };
  const focusMain = () => {
    if (!mainWindow) return;
    if (mainWindow.isMinimized()) mainWindow.restore();
    mainWindow.show();
    mainWindow.focus();
  };
  app.on('second-instance', focusMain);
  app.on('before-quit', (event) => {
    if (quitting) return;
    if (!mainWindow || mainWindow.isDestroyed()) {
      quitting = true;
      return;
    }
    if (Date.now() <= quitDeadline) {
      clearQuitWarning();
      quitting = true;
      for (const window of teamsWindows) rememberWindow.get(window)?.();
      flushLayout();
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
    if (!warningWindow.isVisible()) warningWindow.showInactive();
    if (warningWindow.tabController) warningWindow.webContents.send('tabbar:quit-warning', true);
    shell.beep();
    const { x, y, width, height } = warningWindow.getBounds();
    const notice = new BrowserWindow({
      title: 'Confirm Quit', width: 420, height: 88,
      x: Math.round(x + (width - 420) / 2), y: Math.round(y + height - 130),
      frame: false, show: false, focusable: false, resizable: false,
      skipTaskbar: true, alwaysOnTop: true,
      webPreferences: { nodeIntegration: false, sandbox: true, contextIsolation: true },
    });
    quitNotice = notice;
    notice.loadFile(join(__dirname, 'ui', 'quit-notice.html')).then(() => {
      if (!notice.isDestroyed()) notice.showInactive();
    }).catch(error => {
      if (!notice.isDestroyed()) reportError('Could not display quit reminder', error);
    });
    quitTimer = setTimeout(clearQuitWarning, 3000);
  });
  app.on('browser-window-created', (_event, window) => {
    if (isCreatingShell()) return;
    window.meetingWindows = meetingWindows;
    configureWebContents(window.webContents, {
      allowUnload: () => quitting,
      meetingWindows,
      onPopupCreated: popup => rememberWindow.set(popup, trackTeamsWindow(popup)),
    });
  });
  app.whenReady().then(() => {
    try {
      settings = loadSettings(app.getPath('userData'));
    } catch (error) {
      if (error.code !== 'INVALID_SETTINGS') throw error;
      const choice = dialog.showMessageBoxSync({
        type: 'warning', title: 'Repair Teams Preferences',
        message: 'Teams preferences could not be read.',
        detail: 'Reset preferences to continue? The damaged file will be preserved. Your sign-in and Teams data will not be changed.',
        buttons: ['Reset Preferences', 'Quit'], defaultId: 1, cancelId: 1,
      });
      if (choice !== 0) { app.exit(0); return; }
      const recovered = resetDamagedSettings(app.getPath('userData'));
      settings = recovered.settings;
      console.warn('Damaged Teams preferences preserved:', recovered.backup);
    }
    configureSession(session.fromPartition(PARTITION), () => settings.notificationsEnabled);
    const loadTeams = (window) => {
      const contents = window.getPrimaryTeamsWebContents?.() || window.webContents;
      const active = window.tabController?.model.active;
      contents.loadURL(active?.kind === 'chat' ? active.url : TEAMS_URL).catch((error) => {
        if (!window.isDestroyed() && !contents.isDestroyed() && error.code !== 'ERR_ABORTED') reportError('Could not load Teams', error);
      });
      window.tabController?.restoreActive();
    };
    const openTeamsWindow = () => {
      const key = String(nextWindowNumber);
      const window = createTeamsWindow(true, settings.windows[key], {
        allowUnload: () => quitting,
        meetingWindows,
        onPopupCreated: popup => rememberWindow.set(popup, trackTeamsWindow(popup)),
      });
      createTabController(window, { saved: key === '1' ? settings.tabs : null,
        onChange: key === '1' ? tabs => {
          try { persistSettings({ tabs }); } catch (error) { console.error('Could not remember tabs', error); }
        } : undefined });
      rememberWindow.set(window, trackTeamsWindow(window, key, mainWindow === null));
      loadTeams(window);
      return window;
    };
    meetingWindows = configureMeetingWindows({
      openWindow: openTeamsWindow,
      reportError,
      findWindow: contents => [...teamsWindows].find(window => (window.getAllTeamsWebContents?.() || [window.webContents]).includes(contents)),
      onChange: () => {
        const item = Menu.getApplicationMenu()?.getMenuItemById('return-to-meeting');
        if (item) item.enabled = meetingWindows.hasMeeting();
        for (const window of teamsWindows) window.tabController?.publishMeeting?.();
        desktop?.refresh();
      },
    });
    desktop = configureDesktop({
      getSettings: () => settings,
      updateSettings: persistSettings,
      focusMain, openWindow: openTeamsWindow, meetingWindows, teamsWindows,
      requestMedia: requestMediaPermissions,
      onLoginChange: syncSettingsMenu,
      testNotification: () => sendTestNotification(focusMain), reportError,
    });
    const changeZoom = (factor) => {
      const window = BrowserWindow.getFocusedWindow();
      if (!window || !teamsWindows.has(window)) return;
      const contents = window.getTeamsWebContents?.() || window.webContents;
      contents.setZoomFactor(Math.max(0.5, Math.min(3, factor(contents.getZoomFactor()))));
      rememberWindow.get(window)?.();
    };
    const tabCommand = action => {
      const window = BrowserWindow.getFocusedWindow();
      if (action === 'reload' || action === 'hard-reload') {
        const contents = window?.getTeamsWebContents?.() || window?.webContents;
        if (!contents || !confirmActiveMeetingNavigation(contents, meetingWindows, 'reload')) return;
        if (action === 'reload') contents.reload();
        else contents.reloadIgnoringCache();
        return;
      }
      if (window?.tabController) window.tabController.command(action);
      else if (action === 'close-window-or-tab') window?.close();
    };
    Menu.setApplicationMenu(Menu.buildFromTemplate([
      { label: 'Teams-electron', submenu: [
        { id: 'about-teams-electron', label: 'About Teams-electron', click: () => desktop.openPanel('about') }, { type: 'separator' },
        { label: 'Preferences...', accelerator: 'CmdOrCtrl+,', click: () => desktop.openPanel('preferences') },
        { type: 'separator' }, { role: 'services' },
        { type: 'separator' }, { role: 'hide' }, { role: 'hideOthers' }, { role: 'unhide' },
        { type: 'separator' }, { role: 'quit' },
      ] },
      { role: 'editMenu' },
      { label: 'View', submenu: [
        { label: 'Reload', accelerator: 'CmdOrCtrl+R', click: () => tabCommand('reload') },
        { label: 'Hard Reload', accelerator: 'CmdOrCtrl+Shift+R', click: () => tabCommand('hard-reload') },
        { label: 'Actual Size', accelerator: 'CmdOrCtrl+0', click: () => changeZoom(() => 1) },
        { label: 'Zoom In', accelerator: 'CmdOrCtrl+Plus', click: () => changeZoom(zoom => zoom * 1.2) },
        { label: 'Zoom Out', accelerator: 'CmdOrCtrl+-', click: () => changeZoom(zoom => zoom / 1.2) },
        { label: 'Toggle Developer Tools', accelerator: 'CmdOrCtrl+Alt+I', click: () => {
          const window = BrowserWindow.getFocusedWindow();
          if (window && teamsWindows.has(window)) (window.getTeamsWebContents?.() || window.webContents).toggleDevTools();
        } },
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
        { label: 'New Tab', accelerator: 'CmdOrCtrl+T', click: () => tabCommand('new') },
        { label: 'Close Tab or Window', accelerator: 'CmdOrCtrl+W', click: () => tabCommand('close-window-or-tab') },
        { label: 'Reopen Closed Tab', accelerator: 'CmdOrCtrl+Shift+T', click: () => tabCommand('reopen') },
        { label: 'Previous Tab', accelerator: 'CmdOrCtrl+Shift+[', click: () => tabCommand('previous') },
        { label: 'Next Tab', accelerator: 'CmdOrCtrl+Shift+]', click: () => tabCommand('next') },
        { label: 'Back', accelerator: 'CmdOrCtrl+[', click: () => tabCommand('back') },
        { label: 'Forward', accelerator: 'CmdOrCtrl+]', click: () => tabCommand('forward') },
        ...Array.from({ length: 9 }, (_, i) => ({ label: i === 8 ? 'Last Tab' : `Tab ${i + 1}`,
          accelerator: `CmdOrCtrl+${i + 1}`, click: () => tabCommand(`jump-${i + 1}`) })),
        { label: 'Go to Teams Home', click: () => {
          const focused = BrowserWindow.getFocusedWindow();
          const target = teamsWindows.has(focused) ? focused : mainWindow;
          (target.getTeamsWebContents?.() || target.webContents).loadURL(TEAMS_URL).catch(error => {
            if (error.code !== 'ERR_ABORTED') reportError('Could not load Teams', error);
          });
        } },
        { label: 'Show Teams', click: focusMain },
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
        { label: 'Preferences...', click: () => desktop.openPanel('preferences') },
        { label: 'Diagnostics...', click: () => desktop.openPanel('diagnostics') },
        { type: 'separator' },
        {
          id: 'launch-at-login',
          label: 'Launch at Login',
          type: 'checkbox',
          enabled: process.platform === 'darwin' && app.isPackaged,
          checked: desktop.state().login.enabled,
          click: (item) => {
            try {
              item.checked = desktop.update({ launchAtLogin: item.checked }).login.enabled;
            } catch (error) {
              item.checked = desktop.state().login.enabled;
              reportError('Could not update launch at login', error);
            }
          },
        },
        {
          id: 'notifications',
          label: 'Teams Notifications',
          type: 'checkbox',
          checked: settings.notificationsEnabled,
          click: (item) => {
            try {
              persistSettings({ notificationsEnabled: item.checked });
            } catch (error) {
              item.checked = settings.notificationsEnabled;
              reportError('Could not update notification setting', error);
            }
          },
        },
        {
          id: 'confirm-close', label: 'Confirm Closing Additional Windows',
          type: 'checkbox', checked: settings.confirmClose,
          click: item => {
            try { persistSettings({ confirmClose: item.checked }); }
            catch (error) {
              item.checked = settings.confirmClose;
              reportError('Could not update close confirmation', error);
            }
          },
        },
      ] },
      { role: 'windowMenu', submenu: [
        { role: 'minimize' }, { role: 'zoom' }, { type: 'separator' },
        { id: 'always-on-top', label: 'Always on Top', type: 'checkbox',
          click: item => {
            const window = BrowserWindow.getFocusedWindow();
            if (window && teamsWindows.has(window)) window.setAlwaysOnTop(item.checked);
          } },
        { type: 'separator' }, { role: 'front' },
      ] },
    ]));
    app.on('browser-window-focus', (_event, window) => {
      const item = Menu.getApplicationMenu()?.getMenuItemById('always-on-top');
      if (!item) return;
      item.enabled = teamsWindows.has(window);
      item.checked = teamsWindows.has(window) && window.isAlwaysOnTop();
    });
    mainWindow = openTeamsWindow();
    app.on('activate', focusMain);
  }).catch((error) => {
    reportError('Could not start Teams', error);
    app.exit(1);
  });
}

module.exports = {
  configureWebContents, configureSession, createTeamsWindow, sendTestNotification,
  requestMediaPermissions, start, WEB_PREFERENCES, isCreatingShell,
};
if (require.main === module) start();
