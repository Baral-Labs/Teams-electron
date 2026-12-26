const { BrowserWindow, ipcMain } = require('electron');
const { isTeamsURL } = require('./policy.cjs');
const { noteMeetingIntent, cancelMeetingIntent } = require('./popups.cjs');

const appIdPattern = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;
const groupIdPattern = /^19:[A-Za-z0-9._~=-]+@thread\.v2$/;
const routePart = '[A-Za-z0-9._~%:@=-]+';

function configureMeetingWindows({ openWindow, reportError, onChange, findWindow = BrowserWindow.fromWebContents }) {
  // A window can host more than one renderer, and a Meet now popup can coexist
  // with the renderer that opened it. Keep state keyed by the renderer itself.
  const records = new Map();
  const sideCompanions = new Map();
  const recoveryCompanions = new Map();
  const companionSources = new Map();
  const recoverySources = new Map();
  const companionWindows = new WeakSet();
  const pending = new Map();
  const popupLinks = new Map();
  const sourcePopups = new Map();
  const rootChatIds = new Map();
  const diagnostics = {
    intents: 0,
    intentCancelled: 0,
    intentExpired: 0,
    popupAllowed: 0,
    popupFocused: 0,
    popupBlocked: 0,
    stageSeen: 0,
  };
  let lastSender = null;

  function trustedSender(event) {
    return event.senderFrame && event.senderFrame === event.sender.mainFrame &&
      isTeamsURL(event.senderFrame.url);
  }

  function focus(window) {
    if (window.isMinimized()) window.restore();
    window.show();
    window.focus();
  }

  function changed() {
    onChange();
  }

  function clearRootChat(sender) {
    const entry = rootChatIds.get(sender);
    if (!entry) return;
    rootChatIds.delete(sender);
    sender.removeListener('destroyed', entry.clear);
    sender.removeListener('did-navigate', entry.clear);
  }

  function decodeGroupId(value) {
    if (typeof value !== 'string') return null;
    try {
      const decoded = decodeURIComponent(value);
      return groupIdPattern.test(decoded) ? decoded : null;
    } catch {
      return null;
    }
  }

  function rememberRootChat(sender, chatId) {
    clearRootChat(sender);
    const decodedChatId = decodeGroupId(chatId);
    if (!decodedChatId) return;
    const entry = { chatId: decodedChatId, clear: null };
    entry.clear = () => clearRootChat(sender);
    rootChatIds.set(sender, entry);
    sender.once('destroyed', entry.clear);
    sender.once('did-navigate', entry.clear);
  }

  function clearPopupLink(popupSender) {
    const link = popupLinks.get(popupSender);
    if (!link) return;
    popupLinks.delete(popupSender);
    if (sourcePopups.get(link.source) === popupSender) sourcePopups.delete(link.source);
    popupSender.removeListener('destroyed', link.clear);
    popupSender.removeListener('did-navigate', link.navigated);
    link.window.removeListener('closed', link.clear);
    link.source.removeListener('destroyed', link.clear);
    link.source.removeListener('did-navigate', link.clear);
  }

  function clearSourcePopup(source) {
    const popupSender = sourcePopups.get(source);
    if (popupSender) clearPopupLink(popupSender);
  }

  function detachRecoveryCompanion(sender) {
    const companion = recoveryCompanions.get(sender);
    if (!companion) return;
    recoveryCompanions.delete(sender);
    if (companionSources.get(companion) === sender) companionSources.delete(companion);
    if (recoverySources.get(companion) === sender) recoverySources.delete(companion);
    pending.delete(companion);
  }

  function detachSideCompanion(sender) {
    const companion = sideCompanions.get(sender);
    if (!companion) return;
    sideCompanions.delete(sender);
    if (companionSources.get(companion) === sender) companionSources.delete(companion);
    pending.delete(companion);
  }

  function removeRecord(record) {
    if (!record || records.get(record.sender) !== record) return;
    records.delete(record.sender);
    cancelMeetingIntent(record.sender);
    record.sender.removeListener('destroyed', record.clear);
    record.sender.removeListener('did-navigate', record.clear);
    record.sender.removeListener('render-process-gone', record.clear);
    record.window.removeListener('closed', record.clear);
    clearRootChat(record.sender);
    clearSourcePopup(record.sender);
    detachRecoveryCompanion(record.sender);
    detachSideCompanion(record.sender);
    if (lastSender === record.sender) lastSender = null;
    changed();
  }

  function tabIdFor(window, sender) {
    const tabId = window.getTabIdForWebContents?.(sender);
    // Standalone Teams popups have no tab controller. A shell controller must
    // be able to reveal the exact existing view before it is recorded.
    if (window.tabController && typeof tabId !== 'string') return null;
    return tabId;
  }

  function register(window, sender, status) {
    const tabId = tabIdFor(window, sender);
    if (window.tabController && typeof tabId !== 'string') return null;
    let record = records.get(sender);
    const transitionedToLive = status === 'active' && record?.status !== 'active';
    if (!record) {
      record = { window, sender, tabId, status, stageSeen: status === 'active', clear: null };
      record.clear = () => removeRecord(record);
      records.set(sender, record);
      sender.once('destroyed', record.clear);
      sender.once('did-navigate', record.clear);
      sender.once('render-process-gone', record.clear);
      window.once('closed', record.clear);
    } else {
      record.window = window;
      record.tabId = tabId;
      if (status === 'active' && !record.stageSeen) {
        record.stageSeen = true;
      }
      record.status = status;
    }
    if (transitionedToLive) diagnostics.stageSeen++;
    lastSender = sender;
    changed();
    return record;
  }

  function currentRecord(sender, status) {
    const record = records.get(sender);
    return record && (!status || record.status === status) ? record : null;
  }

  function hint(record, message) {
    record?.window.tabController?.hint(message);
    if (!record?.window.tabController && !record?.sender.isDestroyed() &&
        isTeamsURL(record.sender.getURL())) {
      record.sender.send('meeting:recover-hint', message);
    }
  }

  function isRootTeamsURL(value) {
    if (!isTeamsURL(value)) return false;
    try {
      const url = new URL(value);
      return (url.pathname === '/' || url.pathname === '/v2' || url.pathname === '/v2/') &&
        !url.search && !url.hash;
    } catch {
      return false;
    }
  }

  function validChatURL(sender) {
    if (sender.isDestroyed?.()) return null;
    const value = sender.getURL();
    if (!isTeamsURL(value)) return null;
    let url;
    try { url = new URL(value); } catch { return null; }
    if (url.username || url.password) return null;
    const path = url.pathname.replace(/\/$/, '');
    if (/%2f|%5c/i.test(`${path}${url.hash}`)) return null;
    const chat = new RegExp(`^/chats/${routePart}$`, 'i');
    const legacyChat = new RegExp(`^/l/chat/19:[A-Za-z0-9._~=-]+@thread\\.v2/conversations$`, 'i');
    const channel = new RegExp(`^/channels/${routePart}$`, 'i');
    const legacyChannel = new RegExp(`^/l/channel/${routePart}/${routePart}$`, 'i');
    const v2Chat = new RegExp(`^#/chat/(${routePart})/conversations$`, 'i');
    const v2Channel = new RegExp(`^#/channel/${routePart}/${routePart}$`, 'i');
    const v2ChatMatch = v2Chat.exec(url.hash);
    const recognizedV2Chat = Boolean(v2ChatMatch && decodeGroupId(v2ChatMatch[1]));
    const channelQuery = [...url.searchParams.keys()].every(key =>
      key === 'groupId' || key === 'tenantId' || key === 'channelId');
    if ((!url.search && (chat.test(path) || legacyChat.test(path) || channel.test(path))) ||
        (legacyChannel.test(path) && channelQuery) ||
        (!url.search && path === '/v2' &&
          (recognizedV2Chat || v2Channel.test(url.hash)))) {
      return url.href;
    }
    return null;
  }

  function recoveryURL(sender) {
    const direct = validChatURL(sender);
    if (direct) return direct;
    if (!isRootTeamsURL(sender.getURL())) return null;
    const chatId = rootChatIds.get(sender)?.chatId;
    return chatId ? `https://teams.microsoft.com/l/chat/${chatId}/conversations` : null;
  }

  function forgetCompanion(map, sender, companion) {
    if (map.get(sender) === companion) map.delete(sender);
    if (companionSources.get(companion) === sender) companionSources.delete(companion);
    if (recoverySources.get(companion) === sender) recoverySources.delete(companion);
    pending.delete(companion);
  }

  function protectedCompanion(companion, source, meeting) {
    return !companion || companion.isDestroyed() || companion === meeting ||
      companionWindows.has(companion) || companionSources.has(companion) ||
      [...records.values()].some(record => record.window === companion && record.sender !== source);
  }

  function recoveryCompanion(record, url) {
    let companion = recoveryCompanions.get(record.sender);
    const created = !companion || companion.isDestroyed();
    if (created) {
      companion = openWindow();
      if (protectedCompanion(companion, record.sender, record.window)) {
        hint(record, 'Teams could not safely use a separate companion window.');
        return;
      }
      companionWindows.add(companion);
      recoveryCompanions.set(record.sender, companion);
      companionSources.set(companion, record.sender);
      recoverySources.set(companion, record.sender);
      companion.once('closed', () => forgetCompanion(recoveryCompanions, record.sender, companion));
      record.window.once('closed', () => detachRecoveryCompanion(record.sender));
    }
    const contents = companion.getTeamsWebContents?.() || companion.webContents;
    if (contents.isDestroyed() || contents.session !== record.sender.session) {
      if (created && !companion.isDestroyed() && typeof companion.close === 'function') companion.close();
      hint(record, 'Teams could not open a companion in this signed-in session.');
      return;
    }
    // The source renderer is deliberately never navigated or clicked here.
    if (created && url) {
      contents.loadURL(url).catch(error => {
        if (!contents.isDestroyed() && error.code !== 'ERR_ABORTED') {
          reportError('Could not reopen Teams chat', error);
        }
      });
    } else if (!url) {
      hint(record, 'A clean Teams window is ready. Choose a chat or channel to continue.');
    } else if (contents.getURL() !== url) {
      hint(record, 'Use the existing Teams companion, or choose a chat or channel there.');
    }
    focus(companion);
  }

  function popupDecision(decision) {
    if (!Object.hasOwn(diagnostics, decision)) return;
    diagnostics[decision]++;
  }

  function resolveRecovery(source) {
    const recovery = currentRecord(source, 'recovery');
    if (!recovery) return;
    cancelMeetingIntent(source);
    removeRecord(recovery);
    if (!source.isDestroyed() && isTeamsURL(source.getURL())) source.send('meeting:resolved');
  }

  function liveRecoverySource(sender, window) {
    return popupLinks.get(sender)?.source || recoverySources.get(window) || null;
  }

  ipcMain.on('meeting:intent', (event, payload) => {
    if (!trustedSender(event) || !findWindow(event.sender)) return;
    diagnostics.intents++;
    if (payload !== undefined) {
      rememberRootChat(event.sender, payload);
    }
    noteMeetingIntent(event.sender, decision => popupDecision(decision));
  });

  ipcMain.on('meeting:state', (event, state) => {
    if (!trustedSender(event) || typeof state?.inCall !== 'boolean' ||
        (state.recovery !== undefined && typeof state.recovery !== 'boolean')) return;
    const meeting = findWindow(event.sender);
    if (!meeting) return;
    if (state.inCall) {
      cancelMeetingIntent(event.sender);
      register(meeting, event.sender, 'active');
      const source = liveRecoverySource(event.sender, meeting);
      if (source) resolveRecovery(source);
      return;
    }
    if (state.recovery === true) {
      register(meeting, event.sender, 'recovery');
      return;
    }
    cancelMeetingIntent(event.sender);
    removeRecord(currentRecord(event.sender));
  });

  ipcMain.on('meeting:reopen-chat', event => {
    if (!trustedSender(event)) return;
    cancelMeetingIntent(event.sender);
    const record = currentRecord(event.sender, 'recovery');
    if (!record) return;
    if (record.stageSeen) {
      hint(record, 'The meeting stage is already available in its existing window.');
      return;
    }
    recoveryCompanion(record, recoveryURL(event.sender));
  });

  ipcMain.on('meeting:open-companion', (event, appId) => {
    if (!trustedSender(event) || typeof appId !== 'string' || !appIdPattern.test(appId)) {
      console.warn('Rejected invalid meeting-window navigation request.');
      return;
    }
    const meeting = findWindow(event.sender);
    const record = meeting && currentRecord(event.sender);
    // Sidebar navigation is an auxiliary action, not evidence of a live stage.
    if (!record) return;
    let companion = sideCompanions.get(event.sender);
    if (!companion || companion.isDestroyed()) {
      companion = openWindow();
      if (protectedCompanion(companion, event.sender, meeting)) return;
      companionWindows.add(companion);
      sideCompanions.set(event.sender, companion);
      companionSources.set(companion, event.sender);
      const contents = companion.getTeamsWebContents?.() || companion.webContents;
      const deliver = () => {
        const requestedApp = pending.get(companion);
        if (requestedApp && isTeamsURL(contents.getURL())) {
          contents.send('meeting:navigate-companion', requestedApp);
        }
      };
      contents.on('did-finish-load', deliver);
      companion.once('closed', () => {
        if (!contents.isDestroyed()) contents.removeListener('did-finish-load', deliver);
        forgetCompanion(sideCompanions, event.sender, companion);
        changed();
      });
      meeting.once('closed', () => {
        if (!contents.isDestroyed()) contents.removeListener('did-finish-load', deliver);
        if (sideCompanions.get(event.sender) === companion) sideCompanions.delete(event.sender);
        if (companionSources.get(companion) === event.sender) companionSources.delete(companion);
        pending.delete(companion);
        changed();
      });
    }
    pending.set(companion, appId);
    const contents = companion.getTeamsWebContents?.() || companion.webContents;
    if (!contents.isLoadingMainFrame() && isTeamsURL(contents.getURL())) {
      contents.send('meeting:navigate-companion', appId);
    }
    focus(companion);
  });

  ipcMain.on('meeting:companion-result', (event, result) => {
    if (!trustedSender(event)) return;
    const companion = findWindow(event.sender);
    if (!companion || typeof result?.appId !== 'string' || pending.get(companion) !== result.appId) return;
    pending.delete(companion);
    if (result.ok !== true) {
      reportError('Could not open Teams view', new Error(
        'The companion window could not open the requested view. Your original meeting window has been kept unchanged. Use Teams > Return to Meeting Window.',
      ));
    }
  });

  function orderedRecords() {
    const focused = BrowserWindow.getFocusedWindow();
    const focusSource = focused && companionSources.get(focused);
    const popupCandidates = [...sourcePopups.values()].filter(sender => records.has(sender));
    const candidates = [
      ...popupCandidates.reverse(),
      focusSource,
      ...[...records.keys()].reverse().filter(sender => sender === lastSender),
      ...[...records.keys()].reverse(),
    ].filter((sender, index, list) => sender && list.indexOf(sender) === index)
      .map(sender => records.get(sender)).filter(Boolean);
    // A stage-bearing call must always win over a recovery prompt, even if the
    // recovery renderer was focused most recently.
    return [...candidates.filter(record => record.status === 'active'),
      ...candidates.filter(record => record.status === 'recovery')];
  }

  function linkedPrejoinPopup(record) {
    if (record.status !== 'recovery') return null;
    const sender = sourcePopups.get(record.sender);
    const link = sender && popupLinks.get(sender);
    if (!link || link.source !== record.sender || link.window.isDestroyed() ||
        sender.isDestroyed() || !isTeamsURL(sender.getURL())) return null;
    return link.window;
  }

  return {
    hasMeeting: () => records.size > 0,
    inCall: window => [...records.values()].some(record => record.window === window && record.status === 'active'),
    status: () => [...records.values()].some(record => record.status === 'active') ? 'active' :
      [...records.values()].some(record => record.status === 'recovery') ? 'recovery' : '',
    protects: contents => records.has(contents),
    protectsActive: contents => records.get(contents)?.status === 'active',
    diagnostics: () => ({ ...diagnostics }),
    popupCreated: ({ window, source, meeting }) => {
      if (!meeting || !window || window.isDestroyed() || !source || source.isDestroyed()) return;
      const popupSender = window.getTeamsWebContents?.() || window.webContents;
      if (!popupSender || popupSender.isDestroyed()) return;
      clearSourcePopup(source);
      const link = { window, source, clear: null, navigated: null, reachedTeams: false };
      link.clear = () => clearPopupLink(popupSender);
      link.navigated = (_event, url) => {
        // Preserve the bootstrap navigation from about:blank (and an auth
        // redirect) until the popup has reached Teams once.
        if (!link.reachedTeams && isTeamsURL(url)) {
          link.reachedTeams = true;
          return;
        }
        if (link.reachedTeams) link.clear();
      };
      popupLinks.set(popupSender, link);
      sourcePopups.set(source, popupSender);
      popupSender.once('destroyed', link.clear);
      popupSender.on('did-navigate', link.navigated);
      window.once('closed', link.clear);
      source.once('destroyed', link.clear);
      source.once('did-navigate', link.clear);
    },
    focusMeeting: () => {
      const record = orderedRecords()[0];
      if (!record || record.window.isDestroyed()) return;
      const prejoinPopup = linkedPrejoinPopup(record);
      if (prejoinPopup) {
        focus(prejoinPopup);
        return;
      }
      if (typeof record.tabId === 'string') record.window.tabController?.revealMeeting(record.tabId, record.sender);
      focus(record.window);
      if (record.status === 'recovery' && !record.sender.isDestroyed() &&
          isTeamsURL(record.sender.getURL())) {
        record.sender.send('meeting:recover');
      }
    },
  };
}

module.exports = { configureMeetingWindows };
