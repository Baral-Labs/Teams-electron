const { BrowserWindow, ipcMain } = require('electron');
const { isTeamsURL } = require('./policy.cjs');

const appIdPattern = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;

function configureMeetingWindows({ openWindow, reportError, onChange, findWindow = BrowserWindow.fromWebContents }) {
  const companions = new Map();
  const meetings = new Map();
  const knownMeetings = new Map();
  const pending = new Map();
  let lastMeeting = null;

  function trustedSender(event) {
    return event.senderFrame && event.senderFrame === event.sender.mainFrame &&
      isTeamsURL(event.senderFrame.url);
  }

  function focus(window) {
    if (window.isMinimized()) window.restore();
    window.show();
    window.focus();
  }

  function clearIfIdle(meeting) {
    const call = knownMeetings.get(meeting);
    if (call && !call.inCall && !pending.has(companions.get(meeting))) call.clear();
  }

  function register(meeting, sender) {
    const tabId = meeting.getTabIdForWebContents?.(sender);
    // Standalone Teams popups have no tab controller.
    if (meeting.tabController && typeof tabId !== 'string') return false;
    const previous = knownMeetings.get(meeting);
    if (previous?.sender === sender && previous.inCall) return true;
    if (previous?.sender === sender) {
      previous.inCall = true;
      previous.tabId = tabId;
    } else {
      previous?.clear();
      const clear = () => {
        sender.removeListener('destroyed', clear);
        sender.removeListener('did-navigate', clear);
        sender.removeListener('render-process-gone', clear);
        meeting.removeListener('closed', clear);
        knownMeetings.delete(meeting);
        if (lastMeeting === meeting) lastMeeting = null;
        onChange();
      };
      knownMeetings.set(meeting, { sender, tabId, inCall: true, clear });
      sender.once('destroyed', clear);
      sender.once('did-navigate', clear);
      sender.once('render-process-gone', clear);
      meeting.once('closed', clear);
    }
    lastMeeting = meeting;
    onChange();
    return true;
  }

  ipcMain.on('meeting:state', (event, state) => {
    if (!trustedSender(event) || typeof state?.inCall !== 'boolean') return;
    const meeting = findWindow(event.sender);
    if (!meeting) return;
    if (state.inCall) {
      register(meeting, event.sender);
    } else {
      const call = knownMeetings.get(meeting);
      if (call?.sender !== event.sender) return;
      call.inCall = false;
      clearIfIdle(meeting);
    }
  });

  ipcMain.on('meeting:open-companion', (event, appId) => {
    if (!trustedSender(event) || typeof appId !== 'string' || !appIdPattern.test(appId)) {
      console.warn('Rejected invalid meeting-window navigation request.');
      return;
    }
    const meeting = findWindow(event.sender);
    if (!meeting || !register(meeting, event.sender)) return;
    let companion = companions.get(meeting);
    if (!companion || companion.isDestroyed()) {
      companion = openWindow();
      companions.set(meeting, companion);
      meetings.set(companion, meeting);
      const contents = companion.getTeamsWebContents?.() || companion.webContents;
      const deliver = () => {
        const appId = pending.get(companion);
        if (appId && isTeamsURL(contents.getURL())) {
          contents.send('meeting:navigate-companion', appId);
        }
      };
      contents.on('did-finish-load', deliver);
      const onCompanionClosed = () => {
        meeting.removeListener('closed', onMeetingClosed);
        pending.delete(companion);
        meetings.delete(companion);
        if (companions.get(meeting) === companion) companions.delete(meeting);
        clearIfIdle(meeting);
        onChange();
      };
      const onMeetingClosed = () => {
        companion.removeListener('closed', onCompanionClosed);
        meetings.delete(companion);
        companions.delete(meeting);
        pending.delete(companion);
        if (lastMeeting === meeting) lastMeeting = null;
        if (!companion.isDestroyed()) {
          contents.removeListener('did-finish-load', deliver);
        }
        onChange();
      };
      companion.once('closed', onCompanionClosed);
      meeting.once('closed', onMeetingClosed);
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
    clearIfIdle(meetings.get(companion));
    if (result.ok !== true) {
      reportError('Could not open Teams view', new Error(
        'The companion window could not open the requested view. Your original meeting window has been kept unchanged. Use Teams > Return to Meeting Window.',
      ));
    }
  });

  return {
    hasMeeting: () => knownMeetings.size > 0,
    inCall: window => knownMeetings.get(window)?.inCall === true,
    focusMeeting: () => {
      const focused = BrowserWindow.getFocusedWindow();
      const candidates = [meetings.get(focused), focused, lastMeeting, ...[...knownMeetings.keys()].reverse()];
      const meeting = candidates.find(window => knownMeetings.get(window)?.inCall) ||
        candidates.find(window => knownMeetings.has(window));
      if (meeting && !meeting.isDestroyed()) {
        const { tabId, sender } = knownMeetings.get(meeting);
        if (typeof tabId === 'string') meeting.tabController?.revealMeeting(tabId, sender);
        focus(meeting);
      }
    },
  };
}

module.exports = { configureMeetingWindows };
