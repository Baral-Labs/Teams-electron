const { classifyURL, isTeamsURL } = require('./policy.cjs');

const POPUP_CAP = 4;
const popups = new Set();
const owners = new WeakMap();
const reportedLimits = new WeakSet();
const meetingIntents = new WeakMap();

function focus(window) {
  if (!window || window.isDestroyed()) return false;
  if (window.isMinimized()) window.restore();
  window.show();
  window.focus();
  return true;
}

function report(intent, decision) {
  try { intent?.onDecision?.(decision); } catch {}
}

function clearIntent(contents, intent, decision) {
  if (!intent || meetingIntents.get(contents) !== intent) return null;
  meetingIntents.delete(contents);
  clearTimeout(intent.timer);
  contents.removeListener('destroyed', intent.cancel);
  contents.removeListener('did-navigate', intent.cancel);
  if (decision) report(intent, decision);
  return intent;
}

// A Meet now click and its window.open are adjacent in practice. Navigation or
// destruction cancels the narrow exception; the timeout handles an abandoned
// popup request without making a late did-create-window untrackable.
function noteMeetingIntent(contents, onDecision) {
  const previous = meetingIntents.get(contents);
  if (previous) clearIntent(contents, previous, 'intentCancelled');
  const intent = { onDecision, timer: null, cancel: null };
  intent.cancel = () => clearIntent(contents, intent, 'intentCancelled');
  intent.timer = setTimeout(() => clearIntent(contents, intent, 'intentExpired'), 15000);
  meetingIntents.set(contents, intent);
  contents.once('destroyed', intent.cancel);
  contents.once('did-navigate', intent.cancel);
}

function takeMeetingIntent(contents) {
  return clearIntent(contents, meetingIntents.get(contents));
}

function cancelMeetingIntent(contents) {
  return clearIntent(contents, meetingIntents.get(contents), 'intentCancelled');
}

function removeReservation(reservation, decision) {
  if (!popups.delete(reservation)) return;
  clearTimeout(reservation.timer);
  reservation.opener.removeListener('destroyed', reservation.failed);
  reservation.opener.removeListener('did-navigate', reservation.failed);
  if (reservation.meetingIntent && decision) report(reservation.meetingIntent, decision);
}

function configurePopups(contents, { webPreferences, launch, blocked, onCreated = () => {} }) {
  contents.on('did-create-window', (window, details) => {
    const reservation = [...popups].find(popup =>
      popup.opener === contents && !popup.window && popup.url === details.url);
    if (!reservation) return;
    reservation.window = window;
    owners.set(window.webContents, reservation.owner);
    clearTimeout(reservation.timer);
    contents.removeListener('destroyed', reservation.failed);
    contents.removeListener('did-navigate', reservation.failed);
    window.once('closed', () => removeReservation(reservation));
    const meeting = Boolean(reservation.meetingIntent);
    if (meeting) {
      report(reservation.meetingIntent, 'popupAllowed');
      focus(window);
    }
    // The source is supplied only after Electron has created the real window;
    // a reservation alone must never be treated as a live meeting popup.
    onCreated(window, { window, source: contents, meeting, url: reservation.url });
    reservation.meetingIntent = null;
  });
  contents.setWindowOpenHandler(({ url }) => {
    const action = classifyURL(url);
    const trustedOpener = classifyURL(contents.getURL()) === 'internal';
    const authPlaceholder = url === 'about:blank' && trustedOpener;
    if ((action === 'internal' || authPlaceholder) && trustedOpener) {
      // Only an explicit intent from a Teams renderer may make a Teams target
      // (or its about:blank bootstrap) a meeting popup. Auth never consumes it.
      const meetingTarget = isTeamsURL(url) || url === 'about:blank';
      const intent = isTeamsURL(contents.getURL()) && meetingTarget
        ? takeMeetingIntent(contents) : null;
      const owner = owners.get(contents) || contents;
      const kind = intent ? 'meeting' : (isTeamsURL(url) ? 'Teams' : 'sign-in');
      const existingMeeting = intent && [...popups].find(popup =>
        popup.owner === owner && popup.kind === 'meeting');
      const authConflict = kind === 'sign-in' && [...popups].find(popup => popup.kind === 'sign-in');
      const teamsConflict = kind === 'Teams' && [...popups].find(popup =>
        popup.owner === owner && (popup.kind === 'Teams' || popup.kind === 'meeting'));
      const atLimit = popups.size >= POPUP_CAP;
      if (existingMeeting || authConflict || teamsConflict || atLimit) {
        if (intent) {
          if (existingMeeting && focus(existingMeeting.window)) report(intent, 'popupFocused');
          else report(intent, 'popupBlocked');
        }
        const conflict = existingMeeting || authConflict || teamsConflict;
        if (conflict ? !conflict.reported : !reportedLimits.has(contents)) {
          if (conflict) conflict.reported = true;
          else reportedLimits.add(contents);
          console.warn(`Additional ${kind} popup blocked by the popup limit.`);
        }
        return { action: 'deny' };
      }
      const reservation = {
        opener: contents, owner, kind, url, reported: false, window: null,
        meetingIntent: intent, timer: null, failed: null,
      };
      reservation.failed = () => removeReservation(reservation, 'popupBlocked');
      popups.add(reservation);
      contents.once('destroyed', reservation.failed);
      contents.once('did-navigate', reservation.failed);
      // Keep a short-lived reservation long enough for Electron's actual
      // window-created event, while still releasing a cancelled request.
      reservation.timer = setTimeout(reservation.failed, 60000);
      return {
        action: 'allow',
        overrideBrowserWindowOptions: {
          ...(kind === 'sign-in' ? { width: 1000, height: 760 } : {}),
          autoHideMenuBar: true,
          webPreferences: { ...webPreferences, session: contents.session },
        },
      };
    }
    if (action === 'external') launch(url);
    else blocked(url);
    return { action: 'deny' };
  });
}

module.exports = { configurePopups, noteMeetingIntent, cancelMeetingIntent };
