const { classifyURL, isTeamsURL } = require('./policy.cjs');

const popups = new Set();
const owners = new WeakMap();
const reportedLimits = new WeakSet();

function configurePopups(contents, { webPreferences, launch, blocked, onCreated = () => {} }) {
  contents.on('did-create-window', (window, details) => {
    const reservation = [...popups].find(popup =>
      popup.opener === contents && !popup.window && popup.url === details.url);
    if (!reservation) return;
    reservation.window = window;
    owners.set(window.webContents, reservation.owner);
    clearTimeout(reservation.timer);
    contents.removeListener('destroyed', reservation.failed);
    window.once('closed', () => popups.delete(reservation));
    window.webContents.on('did-navigate', (_event, url) => {
      if (isTeamsURL(url)) reservation.kind = 'Teams';
    });
    onCreated(window);
  });
  contents.setWindowOpenHandler(({ url }) => {
    const action = classifyURL(url);
    const trustedOpener = classifyURL(contents.getURL()) === 'internal';
    const authPlaceholder = url === 'about:blank' && trustedOpener;
    if ((action === 'internal' || authPlaceholder) && trustedOpener) {
      const kind = isTeamsURL(url) ? 'Teams' : 'sign-in';
      const owner = owners.get(contents) || contents;
      const conflict = [...popups].find(popup =>
        popup.kind === kind && (kind === 'sign-in' || popup.owner === owner));
      if (conflict || popups.size >= 4) {
        if (conflict ? !conflict.reported : !reportedLimits.has(contents)) {
          if (conflict) conflict.reported = true;
          else reportedLimits.add(contents);
          console.warn(`Additional ${kind} popup blocked by the popup limit.`);
        }
        return { action: 'deny' };
      }
      const reservation = { opener: contents, owner, kind, url, reported: false };
      reservation.failed = () => {
        clearTimeout(reservation.timer);
        popups.delete(reservation);
        contents.removeListener('destroyed', reservation.failed);
      };
      popups.add(reservation);
      contents.once('destroyed', reservation.failed);
      reservation.timer = setTimeout(reservation.failed, 10000);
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

module.exports = { configurePopups };
