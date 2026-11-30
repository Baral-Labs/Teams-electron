const { ipcRenderer } = require('electron');

const teamsHosts = new Set(['teams.cloud.microsoft', 'teams.microsoft.com', 'teams.live.com']);
const appIdPattern = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;
const isTeamsPage = () => location.protocol === 'https:' && !location.port &&
  teamsHosts.has(location.hostname);

if (process.isMainFrame) {
  document.addEventListener('click', (event) => {
    if (!isTeamsPage() || !(event.target instanceof Element)) return;
    const appButton = event.target.closest('[data-tid="app-bar-wrapper"] button[data-tid]');
    const hangup = document.getElementById('hangup-button');
    if (!appButton || !hangup || !hangup.getClientRects().length ||
        getComputedStyle(hangup).visibility === 'hidden') return;
    const appId = appButton.getAttribute('data-tid');
    if (!appIdPattern.test(appId)) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    ipcRenderer.send('meeting:open-companion', appId);
  }, true);

  let cancelNavigation = null;
  ipcRenderer.on('meeting:navigate-companion', (_event, appId) => {
    if (!isTeamsPage() || !appIdPattern.test(appId)) return;
    if (cancelNavigation) cancelNavigation();
    const finish = (ok) => {
      observer.disconnect();
      clearTimeout(timer);
      cancelNavigation = null;
      ipcRenderer.send('meeting:companion-result', { appId, ok });
    };
    const selectApp = () => {
      const button = [...document.querySelectorAll(
        '[data-tid="app-bar-wrapper"] button[data-tid]',
      )].find(element => element.getAttribute('data-tid') === appId);
      if (!button || !button.getClientRects().length || button.disabled) return;
      // Do not redirect navigation into a companion that now has its own meeting.
      if (document.getElementById('hangup-button')?.getClientRects().length) {
        finish(false);
        return;
      }
      button.click();
      finish(true);
    };
    const observer = new MutationObserver(selectApp);
    const timer = setTimeout(() => finish(false), 30000);
    cancelNavigation = () => {
      observer.disconnect();
      clearTimeout(timer);
    };
    observer.observe(document, { childList: true, subtree: true });
    selectApp();
  });
}
