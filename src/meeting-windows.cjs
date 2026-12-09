const { BrowserWindow, ipcMain } = require('electron');
const { isTeamsURL } = require('./policy.cjs');

const appIdPattern = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;

function configureMeetingWindows({ openWindow, reportError, onChange, findWindow = BrowserWindow.fromWebContents }) {
  const companions = new Map();
  const meetings = new Map();
  const knownMeetings = new Set();
  const pending = new Map();
  const meetingTabs = new Map();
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

  ipcMain.on('meeting:open-companion', (event, appId) => {
    if (!trustedSender(event) || typeof appId !== 'string' || !appIdPattern.test(appId)) {
      console.warn('Rejected invalid meeting-window navigation request.');
      return;
    }
    const meeting = findWindow(event.sender);
    if (!meeting) return;
    meetingTabs.set(meeting, meeting.getTabIdForWebContents?.(event.sender));
    if (!knownMeetings.has(meeting)) {
      knownMeetings.add(meeting);
      meeting.once('closed', () => {
        knownMeetings.delete(meeting);
        meetingTabs.delete(meeting);
        if (lastMeeting === meeting) lastMeeting = null;
        onChange();
      });
    }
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
    lastMeeting = meeting;
    onChange();
    const contents = companion.getTeamsWebContents?.() || companion.webContents;
    if (!contents.isLoadingMainFrame() && isTeamsURL(contents.getURL())) {
      contents.send('meeting:navigate-companion', appId);
    }
    focus(companion);
  });

  ipcMain.on('meeting:companion-result', (event, result) => {
    if (!trustedSender(event)) return;
    const companion = findWindow(event.sender);
    if (!result || pending.get(companion) !== result.appId) return;
    pending.delete(companion);
    if (result.ok !== true) {
      reportError('Could not open Teams view', new Error(
        'The companion window could not open the requested view. Your original meeting window has been kept unchanged. Use Teams > Return to Meeting Window.',
      ));
    }
  });

  return {
    hasMeeting: () => knownMeetings.size > 0,
    focusMeeting: () => {
      const focused = BrowserWindow.getFocusedWindow();
      const meeting = meetings.get(focused) ||
        (knownMeetings.has(focused) ? focused : lastMeeting) ||
        [...knownMeetings].at(-1);
      if (meeting && !meeting.isDestroyed()) {
        const tabId = meetingTabs.get(meeting);
        if (tabId) meeting.tabController?.select(tabId);
        focus(meeting);
      }
    },
  };
}

module.exports = { configureMeetingWindows };
