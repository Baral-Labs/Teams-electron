const assert = require('node:assert/strict');
const { mkdtemp, readFile, writeFile, rm } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const { join } = require('node:path');
const { app, BrowserWindow, dialog, Menu, session, shell, systemPreferences, Tray } = require('electron');
const { start } = require('../src/main.cjs');
const { loadSettings } = require('../src/settings.cjs');

let profile;
let closeChoice = 1;
let closePrompts = 0;
let closeDetail;
let meetingTabCloseChoice = 0;
let meetingTabClosePrompts = 0;
let meetingTabCloseOptions;
let meetingNavigationChoice = 0;
let meetingNavigationPrompts = 0;
let meetingNavigationOptions;
app.on('window-all-closed', () => {});
app.commandLine.appendSwitch('use-fake-device-for-media-stream');

async function waitFor(predicate) {
  const deadline = Date.now() + 5000;
  while (!await predicate()) {
    if (Date.now() > deadline) throw new Error('Window shortcut timed out');
    await new Promise((resolve) => setTimeout(resolve, 25));
  }
}

function pressQuit(window) {
  window.getTeamsWebContents().sendInputEvent({ type: 'keyDown', keyCode: 'Q', modifiers: ['meta'] });
  window.getTeamsWebContents().sendInputEvent({ type: 'keyUp', keyCode: 'Q', modifiers: ['meta'] });
}

async function run() {
  profile = await mkdtemp(join(tmpdir(), 'teams-shortcuts-'));
  app.commandLine.appendSwitch('user-data-dir', profile);
  app.setPath('userData', profile);
  app.setPath('sessionData', profile);
  await app.whenReady();
  dialog.showMessageBoxSync = (...args) => {
    const options = args.at(-1);
    if (options.title === 'Repair Teams Preferences') return 0;
    if (options.title === 'Close Meeting Tab?') {
      meetingTabClosePrompts++;
      meetingTabCloseOptions = options;
      return meetingTabCloseChoice;
    }
    if (options.title === 'Leave Teams Meeting?') {
      meetingNavigationPrompts++;
      meetingNavigationOptions = options;
      return meetingNavigationChoice;
    }
    assert.equal(options.title, 'Close Teams Window?');
    closePrompts++;
    closeDetail = options.detail;
    return closeChoice;
  };
  dialog.showErrorBox = (title, message) => { throw new Error(`${title}: ${message}`); };
  await writeFile(join(profile, 'settings.json'), '{damaged');
  const trays = [];
  const setToolTip = Tray.prototype.setToolTip;
  Tray.prototype.setToolTip = function (...args) {
    trays.push(this);
    return setToolTip.apply(this, args);
  };
  let openAtLogin = false;
  app.getLoginItemSettings = () => ({ openAtLogin });
  app.setLoginItemSettings = (settings) => { openAtLogin = settings.openAtLogin; };
  const sidebar = `
      <nav data-tid="app-bar-wrapper">
        <button data-tid="3b64df9d-7e97-4d9c-ac5c-2e0a5d8e6f40"
          onclick="window.selectedApp='chat'"><span>Chat</span></button>
        <button data-tid="ef56c0de-36fc-4ef8-b417-3d82ba9d073c"
          onclick="window.selectedApp='calendar'">Calendar</button>
        <button data-tid="copilot-app" aria-label="Copilot" onclick="window.selectedApp='copilot'; document.querySelector('[data-tid=chat-list]').remove()">Copilot</button>
      </nav>`;
  const chatFixture = `<div data-tid="chat-list">
    <div data-tid="chat-list-item" data-chat-key="sarah" data-title="Sarah Chen" role="treeitem"><a href="#sarah">Sarah Chen</a></div>
    <div data-tid="chat-list-item" data-chat-key="eng" data-title="Engineering" role="treeitem"><a href="#eng">Engineering</a></div>
    <div data-tid="chat-list-item" data-chat-key="ops" data-title="Operations" role="treeitem"><a href="#ops">Operations</a><i data-tid="unread-dot"></i></div>
  </div>`;
  await session.fromPartition('persist:teams').protocol.handle('https', () =>
    new Response(`<title>Teams mock</title><div id="teams-header" style="-webkit-app-region:drag">header</div><main>${chatFixture}</main><script>
      window.__bootNonce = Math.random();
      document.querySelectorAll('[data-chat-key]').forEach(row => row.addEventListener('click', event => {
        event.preventDefault();
        document.querySelectorAll('[data-chat-key]').forEach(item => item.setAttribute('aria-selected', String(item === row)));
        location.hash = row.dataset.chatKey;
        document.title = row.dataset.title + ' | Microsoft Teams';
      }));
      setTimeout(() => { document.querySelector('main').insertAdjacentHTML('beforeend', ${JSON.stringify(sidebar)}); }, 100);
      </script>`, { headers: { 'content-type': 'text/html' } }));
  start();
  await waitFor(() => BrowserWindow.getAllWindows().length === 1);
  const main = BrowserWindow.getAllWindows()[0];
  app.focus({ steal: true });
  // Headless/remote macOS sessions may not grant foreground activation to Electron.
  const nativeFocusedWindow = BrowserWindow.getFocusedWindow;
  BrowserWindow.getFocusedWindow = () => nativeFocusedWindow.call(BrowserWindow) || main;
  await waitFor(() => !main.getTeamsWebContents().isLoading());
  await waitFor(async () => await main.getTeamsWebContents().executeJavaScript(
    '!!document.querySelector("[data-tid=app-bar-wrapper]")',
  ));
  assert.equal(app.getName(), 'Teams');
  assert.equal(trays.length, 0, 'Menu-bar icon must be disabled by default');
  const contents = main.getTeamsWebContents();
  const controller = main.tabController;
  await waitFor(async () => await main.webContents.executeJavaScript('document.querySelectorAll(".tab").length') === 1);
  assert.equal(main.contentView.children.length, 1, 'Only one Teams WebContentsView is mounted');
  assert.equal(main.getTabViewCount(), 1);
  assert.deepEqual(main.contentView.children[0].getBounds(), {
    x: 0, y: 38, width: main.getContentSize()[0], height: main.getContentSize()[1] - 38,
  });
  assert.notEqual(contents.id, main.webContents.id);
  assert.equal(contents.session, session.fromPartition('persist:teams'));
  assert.equal(await main.webContents.executeJavaScript('document.querySelector("#bar").offsetHeight'), 38);
  assert.equal(await contents.executeJavaScript('typeof window.tabbar'), 'undefined');
  const nonce = await contents.executeJavaScript('window.__bootNonce');
  const clickRow = (key, options = {}) => contents.executeJavaScript(`document.querySelector('[data-chat-key="${key}"]')
    .dispatchEvent(new MouseEvent('click', ${JSON.stringify({ bubbles: true, cancelable: true, detail: 1, ...options })}))`);
  await clickRow('sarah');
  await waitFor(() => controller.model.active.chatKey === 'sarah');
  assert.equal(controller.model.active.title, 'Sarah Chen');
  assert.equal(controller.model.tabs.length, 1, 'A single click replaces the active tab');
  await clickRow('eng');
  await waitFor(() => controller.model.active.chatKey === 'eng');
  await contents.executeJavaScript(`(() => { const row = document.querySelector('[data-chat-key="eng"]');
    row.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, detail: 2 }));
    row.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true, detail: 2 })); })()`);
  await waitFor(() => controller.model.tabs.length === 2 && controller.model.active.chatKey === 'eng');
  assert.equal(controller.model.tabs[0].chatKey, 'sarah', 'Double-click preserves the previous tab');
  await clickRow('ops', { metaKey: true });
  await waitFor(() => controller.model.tabs.length === 3 && controller.model.active.chatKey === 'ops');
  await waitFor(() => controller.model.tabs.find(tab => tab.chatKey === 'ops')?.unread);
  const sarah = controller.model.tabs.find(tab => tab.chatKey === 'sarah');
  await main.webContents.executeJavaScript(`document.querySelector('[data-id="${sarah.id}"]').click()`);
  await waitFor(async () => await contents.executeJavaScript('location.hash') === '#sarah');
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce, 'Switching matching rows must not reload Teams');
  await clickRow('ops', { metaKey: true });
  await waitFor(() => controller.model.active.chatKey === 'ops');
  assert.equal(controller.model.tabs.length, 3, 'Opening the same chat focuses its existing tab');
  assert.equal(main.getTabViewCount(), 1);
  await contents.executeJavaScript(`document.querySelector('[data-tid="copilot-app"]').dispatchEvent(new MouseEvent('click', { bubbles:true, cancelable:true, metaKey:true }))`);
  await waitFor(() => controller.model.active.chatKey === 'app:copilot-app');
  const copilotId = controller.model.activeId;
  const copilot = main.getTeamsWebContents();
  assert.equal(main.getTabViewCount(), 2);
  await waitFor(async () => !copilot.isLoading() && await copilot.executeJavaScript('window.selectedApp') === 'copilot');
  assert.equal(await contents.executeJavaScript('location.hash'), '#ops');
  assert.equal(await contents.executeJavaScript('!!document.querySelector("[data-tid=chat-list]")'), true);
  await waitFor(async () => await Promise.all([contents, copilot].map(target => target.executeJavaScript('getComputedStyle(document.getElementById("teams-header")).webkitAppRegion'))).then(styles => styles.every(style => style === 'no-drag')));
  controller.select(sarah.id);
  await waitFor(async () => await contents.executeJavaScript('location.hash') === '#sarah');
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce);
  const copilotView = main.contentView.children.find(view => view.webContents === copilot);
  controller.command('force-close', copilotId);
  await waitFor(() => copilot.isDestroyed());
  assert.equal(main.getTabViewCount(), 1);
  assert.equal(main.contentView.children.includes(copilotView), false);
  controller.select(controller.model.tabs.find(tab => tab.chatKey === 'ops').id);
  await waitFor(() => controller.pending === null);
  const press = (keyCode, modifiers) => {
    const active = main.getTeamsWebContents();
    active.sendInputEvent({ type: 'keyDown', keyCode, modifiers });
    active.sendInputEvent({ type: 'keyUp', keyCode, modifiers });
  };
  press('1', ['meta']);
  await waitFor(() => controller.model.activeId === sarah.id);
  press('9', ['meta']);
  await waitFor(() => controller.model.active.chatKey === 'ops');
  press('Tab', ['control']);
  await waitFor(() => controller.model.activeId === sarah.id);
  press('Tab', ['control', 'shift']);
  await waitFor(() => controller.model.active.chatKey === 'ops');
  for (const key of ['e', 'k', 'g']) {
    let prevented = false;
    contents.emit('before-input-event', { preventDefault: () => { prevented = true; } },
      { type: 'keyDown', key, meta: true, control: false, alt: false, shift: false });
    assert.equal(prevented, false, `Cmd+${key.toUpperCase()} must remain available to Teams`);
  }
  await waitFor(() => !controller.pending);
  // Exercise a different pathname, not just a hash change on the Teams home page.
  await contents.executeJavaScript(`history.replaceState(null, '', '/v2/' + location.hash)`);
  const chatURL = await contents.executeJavaScript('location.href');
  await waitFor(() => controller.model.active.url === chatURL);
  press('T', ['meta']);
  await waitFor(() => controller.model.tabs.length === 4 && !controller.pending && !contents.isLoading());
  assert.equal(contents.getURL(), chatURL, 'Cmd+T must leave the current chat URL alone');
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce, 'Cmd+T must not reload Teams');
  assert.equal(main.getTabViewCount(), 1, 'Cmd+T must reuse the primary chat view');
  assert.equal(controller.model.active.kind, 'chat');
  const newId = controller.model.activeId;
  await main.webContents.executeJavaScript(`window.tabbar.action('pin', '${newId}')`);
  await waitFor(() => controller.model.tabs[0].id === newId && controller.model.active.pinned);
  let pinnedContext;
  const originalBuildMenu = Menu.buildFromTemplate;
  Menu.buildFromTemplate = template => { pinnedContext = template; return { popup: () => {} }; };
  try { controller.command('context', newId); } finally { Menu.buildFromTemplate = originalBuildMenu; }
  let pinnedCloseAction;
  const originalCommand = controller.command;
  controller.command = (action, id) => { pinnedCloseAction = { action, id }; };
  pinnedContext.find(item => item.label === 'Close Tab').click();
  controller.command = originalCommand;
  assert.deepEqual(pinnedCloseAction, { action: 'force-close', id: newId }, 'Pinned context close must retain its force-close behavior');
  press('W', ['meta']);
  await new Promise(resolve => setTimeout(resolve, 100));
  assert.equal(controller.model.tabs.length, 4, 'Cmd+W must not close a pinned tab');
  await main.webContents.executeJavaScript(`window.tabbar.action('pin', '${newId}')`);
  await waitFor(() => !controller.model.active.pinned);
  press('W', ['meta']);
  await waitFor(() => controller.model.tabs.length === 3);
  assert.equal(main.getTabViewCount(), 1);
  await waitFor(() => !controller.pending);
  const beforeReopen = contents.getURL();
  press('T', ['meta', 'shift']);
  await waitFor(() => controller.model.tabs.length === 4 && controller.model.activeId === newId);
  assert.equal(main.getTabViewCount(), 1);
  assert.equal(loadSettings(profile).tabs.tabs.length, 4);
  await waitFor(() => !controller.pending);
  assert.equal(contents.getURL(), beforeReopen, 'Reopening a blank tab must not navigate');
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce);
  const returnToMeeting = Menu.getApplicationMenu().getMenuItemById('return-to-meeting');
  const dockReturn = () => app.dock.getMenu().items.find(item => item.label === 'Return to Meeting Window');
  await waitFor(async () => await main.webContents.executeJavaScript('!!document.getElementById("meeting")'));
  assert.deepEqual(await main.webContents.executeJavaScript(`(() => {
    const meeting = document.getElementById('meeting');
    return { hidden: meeting.hidden, next: meeting.nextElementSibling?.id,
      appRegion: getComputedStyle(meeting).webkitAppRegion };
  })()`), { hidden: true, next: 'new', appRegion: 'no-drag' });
  const meetingWindows = main.meetingWindows;
  assert.ok(meetingWindows, 'Meeting-window coordination must be attached to every Teams window');
  assert.equal(typeof meetingWindows.status, 'function');
  assert.equal(typeof meetingWindows.focusMeeting, 'function');
  assert.equal(typeof meetingWindows.protects, 'function');
  assert.equal(returnToMeeting.enabled, false);
  const previous = controller.model.activeId;
  const absent = controller.model.open({ title: 'Absent', chatKey: 'absent', url: 'https://teams.cloud.microsoft/missing' });
  controller.model.select(previous); controller.publish();
  await contents.executeJavaScript(`const h = document.createElement('button'); h.id = 'hangup-button'; h.textContent = 'Leave'; document.body.append(h)`);
  await waitFor(() => returnToMeeting.enabled);
  assert.equal(dockReturn().enabled, true);
  assert.equal(BrowserWindow.getAllWindows().length, 1, 'Meet Now must not open a window');
  assert.equal(main.getTabViewCount(), 1, 'Meet Now must keep the primary renderer');
  const originalMeetingStatus = meetingWindows.status;
  const originalFocusMeeting = meetingWindows.focusMeeting;
  let tabbarMeetingStatus = 'active';
  let tabbarMeetingFocuses = 0;
  meetingWindows.status = () => tabbarMeetingStatus;
  meetingWindows.focusMeeting = () => { tabbarMeetingFocuses++; };
  controller.publishMeeting();
  await waitFor(async () => await main.webContents.executeJavaScript('document.getElementById("meeting").textContent') === 'Return to meeting');
  assert.deepEqual(await main.webContents.executeJavaScript(`(() => {
    const meeting = document.getElementById('meeting');
    return { hidden: meeting.hidden, disabled: meeting.disabled, tag: meeting.tagName,
      tabIndex: meeting.tabIndex, label: meeting.getAttribute('aria-label') };
  })()`), { hidden: false, disabled: false, tag: 'BUTTON', tabIndex: 0, label: 'Return to meeting' });
  await main.webContents.executeJavaScript('document.getElementById("meeting").click()');
  await waitFor(() => tabbarMeetingFocuses === 1);
  const meetingWidth = await main.webContents.executeJavaScript('document.getElementById("meeting").getBoundingClientRect().width');
  controller.hint('A deliberately long meeting hint that must stay within the tab bar instead of shrinking the return-to-meeting control.');
  await waitFor(async () => await main.webContents.executeJavaScript('!document.getElementById("hint").hidden'));
  const meetingHintLayout = await main.webContents.executeJavaScript(`(() => {
    const meeting = document.getElementById('meeting');
    const hint = document.getElementById('hint');
    return { meetingWidth: meeting.getBoundingClientRect().width, meetingShrink: getComputedStyle(meeting).flexShrink,
      hintWidth: hint.getBoundingClientRect().width, hintMaxWidth: getComputedStyle(hint).maxWidth };
  })()`);
  assert.equal(meetingHintLayout.meetingWidth, meetingWidth, 'Hints must not shrink the meeting pill');
  assert.equal(meetingHintLayout.meetingShrink, '0');
  assert.ok(meetingHintLayout.hintWidth <= 180, 'Hints must be visually capped');
  assert.equal(meetingHintLayout.hintMaxWidth, '180px');
  await main.webContents.executeJavaScript('document.getElementById("hint").hidden = true');
  await main.webContents.executeJavaScript('window.tabbar.action("return-meeting", "not-meeting")');
  await new Promise(resolve => setTimeout(resolve, 25));
  assert.equal(tabbarMeetingFocuses, 1, 'Only the meeting pill ID may request a return');
  tabbarMeetingStatus = 'recovery';
  controller.publishMeeting();
  await waitFor(async () => await main.webContents.executeJavaScript('document.getElementById("meeting").textContent') === 'Find meeting');
  tabbarMeetingStatus = '';
  controller.publishMeeting();
  await waitFor(async () => await main.webContents.executeJavaScript('document.getElementById("meeting").hidden'));
  meetingWindows.status = originalMeetingStatus;
  meetingWindows.focusMeeting = originalFocusMeeting;
  controller.publishMeeting();
  // Simulate Teams unmounting its chat list during the meeting.
  await contents.executeJavaScript(`window.chatList = document.querySelector('[data-tid=chat-list]'); window.chatList.remove()`);
  controller.open({ kind: 'view', chatKey: 'app:copilot-app', title: 'Copilot', url: controller.homeURL() });
  const otherView = controller.model.activeId;
  assert.notEqual(main.getTeamsWebContents(), contents);
  await waitFor(async () => await main.webContents.executeJavaScript('!document.getElementById("meeting").hidden'));
  main.hide();
  returnToMeeting.click(returnToMeeting, main, {});
  assert.equal(controller.pending, null, 'Returning to the meeting must not trigger chat activation');
  await waitFor(() => main.isVisible());
  assert.equal(controller.model.activeId, previous, 'Return must reveal the existing meeting without looking up a chat row');
  assert.equal(main.getTeamsWebContents(), contents);
  await contents.executeJavaScript(`document.getElementById('hangup-button').hidden = true`);
  await waitFor(() => !returnToMeeting.enabled);
  // Switch before the debounced Leave report arrives from the hidden primary view.
  await contents.executeJavaScript(`document.getElementById('hangup-button').hidden = false`);
  controller.select(otherView);
  await waitFor(() => returnToMeeting.enabled);
  returnToMeeting.click(returnToMeeting, main, {});
  assert.equal(controller.model.activeId, previous);
  assert.equal(main.getTeamsWebContents(), contents);
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce);
  controller.command('close', otherView);
  await contents.executeJavaScript(`document.querySelector('main').append(window.chatList)`);
  await main.webContents.executeJavaScript(`document.querySelector('[data-id="${absent.id}"]').click()`);
  await waitFor(async () => await main.webContents.executeJavaScript('!document.getElementById("hint").hidden'));
  await waitFor(() => controller.pending === null);
  assert.equal(controller.model.activeId, previous, 'An unavailable tab must not navigate away from a call');
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce);
  assert.equal(await contents.executeJavaScript('!!document.getElementById("hangup-button")'), true);
  await contents.executeJavaScript('document.getElementById("hangup-button").remove()');
  await waitFor(() => !returnToMeeting.enabled);
  assert.equal(dockReturn().enabled, false);
  controller.command('close-others', sarah.id);
  await waitFor(async () => controller.model.tabs.length === 1 && await contents.executeJavaScript('location.hash') === '#sarah');
  assert.equal(await contents.executeJavaScript('window.__bootNonce'), nonce);
  await main.webContents.executeJavaScript(`document.getElementById('drag').dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))`);
  await waitFor(() => controller.model.tabs.length === 2);
  assert.equal(main.getTabViewCount(), 1);
  controller.command('close', controller.model.activeId);
  await waitFor(() => controller.model.tabs.length === 1);
  const primaryMeetingTab = controller.model.activeId;
  const blockedChat = controller.model.open({ kind: 'chat', chatKey: 'blocked-chat', title: 'Blocked chat' });
  controller.model.select(primaryMeetingTab); controller.publish();
  const originalProtects = meetingWindows.protects;
  const originalActivate = controller.activate;
  let protectedChatActivations = 0;
  controller.activate = (...args) => {
    if (args[0]?.kind === 'chat') protectedChatActivations++;
    return originalActivate(...args);
  };
  meetingWindows.protects = target => target === contents;
  controller.select(blockedChat.id);
  assert.equal(controller.model.activeId, primaryMeetingTab, 'A live primary call must block shared-chat selection before model changes');
  assert.equal(controller.pending, null, 'Guarded chat selection must not activate the primary renderer');
  assert.equal(protectedChatActivations, 0, 'Guarded chat selection must not send tabs:activate-chat');
  controller.command('next');
  controller.command('jump-2');
  assert.equal(controller.model.activeId, primaryMeetingTab, 'Cycle and jump must not leave a live primary call');
  assert.equal(protectedChatActivations, 0, 'Cycle and jump must reveal the call without chat activation');
  const primaryPromptCount = meetingTabClosePrompts;
  controller.command('close', primaryMeetingTab);
  assert.equal(controller.model.activeId, primaryMeetingTab, 'Closing the active primary call must not change chats');
  assert.ok(controller.model.tabs.some(tab => tab.id === primaryMeetingTab));
  assert.equal(meetingTabClosePrompts, primaryPromptCount, 'Primary call tabs must block without a close confirmation');
  controller.open({ kind: 'view', chatKey: 'app:guarded-view', title: 'Guarded view', url: controller.homeURL() });
  const guardedViewTab = controller.model.activeId;
  await waitFor(() => main.getTeamsWebContents() !== contents);
  controller.command('close', primaryMeetingTab);
  assert.equal(controller.model.activeId, guardedViewTab, 'A hidden live primary call must not be closed');
  controller.command('force-close', primaryMeetingTab);
  assert.equal(controller.model.activeId, guardedViewTab, 'A hidden live primary call must not be force-closed');
  assert.ok(controller.model.tabs.some(tab => tab.id === primaryMeetingTab));
  controller.command('close-others', guardedViewTab);
  assert.equal(controller.model.activeId, guardedViewTab, 'Close Other Tabs must not remove a hidden live primary call');
  assert.ok(controller.model.tabs.some(tab => tab.id === primaryMeetingTab));
  assert.equal(meetingTabClosePrompts, primaryPromptCount, 'Hidden primary-call guards must not ask for confirmation');
  controller.command('close', guardedViewTab);
  await waitFor(() => controller.model.activeId === primaryMeetingTab && main.getTeamsWebContents() === contents);
  assert.equal(protectedChatActivations, 0, 'Closing a dedicated view must reveal the protected primary without chat activation');
  controller.select(blockedChat.id);
  assert.equal(controller.model.activeId, primaryMeetingTab, 'A hidden primary call must win over another virtual chat');
  assert.equal(protectedChatActivations, 0, 'Hidden-primary chat switches must use revealMeeting');
  meetingWindows.protects = originalProtects;
  controller.activate = originalActivate;
  controller.command('force-close', blockedChat.id);
  await waitFor(() => controller.model.tabs.length === 1 && controller.model.activeId === primaryMeetingTab);
  const teamsMenu = Menu.getApplicationMenu().items.find((item) =>
    item.submenu?.items.some((entry) => entry.label === 'New Teams Window')).submenu;
  const newWindow = teamsMenu.items.find((item) => item.label === 'New Teams Window');
  assert.equal(newWindow.accelerator, 'CmdOrCtrl+N');
  assert.ok(teamsMenu.items.some((item) => item.label === 'Close Tab or Window'));
  const settingsMenu = Menu.getApplicationMenu().items.find((item) =>
    item.submenu?.items.some((entry) => entry.label === 'Teams Notifications')).submenu;
  const aboutItem = Menu.getApplicationMenu().getMenuItemById('about-teams-electron');
  assert.equal(aboutItem.label, 'About Teams-electron');
  aboutItem.click(aboutItem, main, {});
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const about = BrowserWindow.getAllWindows().find(window => window !== main);
  await waitFor(() => !about.webContents.isLoading());
   await waitFor(async () => await about.webContents.executeJavaScript(
     '!!document.getElementById("about-version").textContent',
   ));
   const aboutLinkBounds = await about.webContents.executeJavaScript(`(() => {
     const { height, bottom } = document.querySelector('#about footer a').getBoundingClientRect();
     return { height, bottom, innerHeight };
   })()`);
   assert.ok(aboutLinkBounds.height > 0, 'The About attribution link must be visible');
   assert.ok(aboutLinkBounds.bottom <= aboutLinkBounds.innerHeight,
     'The About attribution link must fit in the viewport without scrolling');
   assert.equal(await about.webContents.executeJavaScript(
     'document.getElementById("about-version").textContent',
   ), `Version ${app.getVersion()}`);
  assert.deepEqual(await about.webContents.executeJavaScript(`(() => {
    const link = document.querySelector('#about footer a');
    return { text: link.textContent, href: link.getAttribute('href'), tag: link.tagName, tabIndex: link.tabIndex };
  })()`), {
    text: 'Built by Baral Labs', href: 'https://baral-labs.com/', tag: 'A', tabIndex: 0,
  });
  const baralLabsLinks = [];
  const originalAboutOpenExternal = shell.openExternal;
  shell.openExternal = async url => { baralLabsLinks.push(url); };
  const aboutURL = about.webContents.getURL();
  try {
    await about.webContents.executeJavaScript('document.querySelector("#about footer a").click()');
    await waitFor(() => baralLabsLinks.length === 1);
    assert.deepEqual(baralLabsLinks, ['https://baral-labs.com/']);
    assert.equal(about.webContents.getURL(), aboutURL, 'The About panel must not navigate to the attribution site');
    assert.equal(about.isDestroyed(), false, 'Opening the attribution site must leave the About panel unchanged');
  } finally { shell.openExternal = originalAboutOpenExternal; }
  about.close();
  await waitFor(() => about.isDestroyed());
  const notifications = settingsMenu.items.find((item) => item.label === 'Teams Notifications');
  const login = settingsMenu.items.find((item) => item.label === 'Launch at Login');
  assert.equal(login.enabled, false, 'Source Electron runs must not register themselves at login');
  assert.equal(notifications.checked, true);
  assert.equal(await main.getTeamsWebContents().executeJavaScript('Notification.requestPermission()'), 'granted');
  notifications.click(notifications, main, {});
  assert.equal(JSON.parse(await readFile(join(profile, 'settings.json'), 'utf8')).notificationsEnabled, false);
  assert.equal(loadSettings(profile).notificationsEnabled, false);
  assert.equal(await main.getTeamsWebContents().executeJavaScript('Notification.permission'), 'denied');
  assert.equal(await main.getTeamsWebContents().executeJavaScript('Notification.requestPermission()'), 'denied');
  notifications.click(notifications, main, {});
  assert.equal(await main.getTeamsWebContents().executeJavaScript('Notification.permission'), 'granted');

  app.show();
  app.focus({ steal: true });
  main.show();
  main.focus();
  const topItem = Menu.getApplicationMenu().getMenuItemById('always-on-top');
  topItem.click(topItem, main, {});
  assert.equal(main.isAlwaysOnTop(), true);
  const zoomIn = Menu.getApplicationMenu().items.find(item => item.label === 'View')
    .submenu.items.find(item => item.label === 'Zoom In');
  zoomIn.click(zoomIn, main, {});
  assert.ok(Math.abs(main.getTeamsWebContents().getZoomFactor() - 1.2) < 0.001);
  main.setSize(1000, 700);
  assert.deepEqual(main.contentView.children[0].getBounds(), {
    x: 0, y: 38, width: main.getContentSize()[0], height: main.getContentSize()[1] - 38,
  });
  await waitFor(async () => {
    const state = JSON.parse(await readFile(join(profile, 'settings.json'), 'utf8')).windows['1'];
    return state?.bounds.width === 1000 && state.alwaysOnTop && Math.abs(state.zoom - 1.2) < 0.001;
  });
  assert.deepEqual(loadSettings(profile).windows['1'].bounds, main.getNormalBounds());
  main.focus();
  topItem.click(topItem, main, {});
  assert.equal(main.isAlwaysOnTop(), false);

  const promptsBeforeSignIn = closePrompts;
  await main.getTeamsWebContents().executeJavaScript('window.open("https://login.microsoftonline.com/common/oauth2/authorize"); void 0');
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const signIn = BrowserWindow.getAllWindows().find(window => window !== main);
  await waitFor(() => !signIn.webContents.isLoading());
  await signIn.webContents.executeJavaScript('setTimeout(() => window.close(), 50); void 0');
  await waitFor(() => signIn.isDestroyed());
  assert.equal(closePrompts, promptsBeforeSignIn, 'Sign-in callbacks must close their own popup without a call warning');

  const preferencesItem = settingsMenu.items.find(item => item.label === 'Preferences...');
  preferencesItem.click(preferencesItem, main, {});
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const preferences = BrowserWindow.getAllWindows().find(window => window !== main);
  await waitFor(() => !preferences.webContents.isLoading());
  await waitFor(async () => await preferences.webContents.executeJavaScript(
    '!!document.getElementById("version").textContent',
  ));
  assert.deepEqual(await preferences.webContents.executeJavaScript(`(() => {
    const link = document.querySelector('#preferences footer a');
    return { text: link.textContent, href: link.getAttribute('href') };
  })()`), { text: 'Built by Baral Labs', href: 'https://baral-labs.com/' });
  assert.equal(await preferences.webContents.executeJavaScript('typeof require'), 'undefined');
  assert.equal(await preferences.webContents.executeJavaScript(
    'document.getElementById("menu-bar-icon").checked',
  ), false);
  await preferences.webContents.executeJavaScript('document.getElementById("menu-bar-icon").click()');
  await waitFor(() => trays.length === 1);
  await waitFor(async () => loadSettings(profile).showMenuBarIcon);
  assert.equal(trays[0].isDestroyed(), false);
  assert.ok(app.dock.getMenu(), 'Dock shortcuts remain available with the icon enabled');
  await preferences.webContents.executeJavaScript('document.getElementById("menu-bar-icon").click()');
  await waitFor(() => trays[0].isDestroyed());
  assert.equal(loadSettings(profile).showMenuBarIcon, false);
  assert.ok(app.dock.getMenu(), 'Dock shortcuts remain available with the icon disabled');
  await preferences.webContents.executeJavaScript('document.getElementById("menu-bar-icon").click()');
  await waitFor(() => trays.length === 2);
  assert.equal(trays[1].isDestroyed(), false);
  await preferences.webContents.executeJavaScript('document.getElementById("menu-bar-icon").click()');
  await waitFor(() => trays[1].isDestroyed());
  Tray.prototype.setToolTip = setToolTip;
  assert.equal(await main.getTeamsWebContents().executeJavaScript('typeof window.desktop'), 'undefined');
  assert.equal(await preferences.webContents.executeJavaScript(
    'window.desktop.diagnostics().then(() => false, error => /rejected/.test(error.message))',
  ), true, 'Preferences must not access the diagnostics-only IPC');
  const systemLinks = [];
  const originalOpenExternal = shell.openExternal;
  shell.openExternal = async url => { systemLinks.push(url); };
  try {
    await preferences.webContents.executeJavaScript('window.desktop.openSystemSettings("camera")');
    assert.deepEqual(systemLinks, ['x-apple.systempreferences:com.apple.preference.security?Privacy_Camera']);
    assert.equal(await preferences.webContents.executeJavaScript(
      'window.desktop.openSystemSettings("https://example.com").then(() => false, () => true)',
    ), true, 'The privileged settings bridge must not accept arbitrary URLs');
    assert.equal(systemLinks.length, 1);
  } finally { shell.openExternal = originalOpenExternal; }

  const packagedDescriptor = Object.getOwnPropertyDescriptor(app, 'isPackaged');
  Object.defineProperty(app, 'isPackaged', { configurable: true, value: true });
  try {
    await preferences.webContents.executeJavaScript('window.desktop.update({launchAtLogin:true})');
    assert.equal(openAtLogin, true);
    assert.equal(login.checked, true);
    await preferences.webContents.executeJavaScript('window.desktop.update({launchAtLogin:false})');
    assert.equal(openAtLogin, false);
    assert.equal(login.checked, false);
  } finally { Object.defineProperty(app, 'isPackaged', packagedDescriptor); }
  await preferences.webContents.executeJavaScript(`(() => {
    const control = document.getElementById('confirm-close');
    control.checked = false;
    control.dispatchEvent(new Event('change'));
  })()`);
  await waitFor(async () => !JSON.parse(await readFile(join(profile, 'settings.json'), 'utf8')).confirmClose);
  assert.equal(Menu.getApplicationMenu().getMenuItemById('confirm-close').checked, false);
  await preferences.webContents.executeJavaScript('window.desktop.update({confirmClose:true})');
  if (process.env.TEAMS_UI_SCREENSHOT) {
    await writeFile(process.env.TEAMS_UI_SCREENSHOT, (await preferences.webContents.capturePage()).toPNG());
  }
  const promptsBeforePreferencesClose = closePrompts;
  preferences.close();
  await waitFor(() => preferences.isDestroyed());
  assert.equal(closePrompts, promptsBeforePreferencesClose, 'Local utility windows should close without a call warning');

  let metricRequests = 0;
  const originalGetAppMetrics = app.getAppMetrics;
  app.getAppMetrics = () => { metricRequests++; return originalGetAppMetrics.call(app); };
  const diagnosticsItem = settingsMenu.items.find(item => item.label === 'Diagnostics...');
  diagnosticsItem.click(diagnosticsItem, main, {});
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const diagnostics = BrowserWindow.getAllWindows().find(window => window !== main);
  await waitFor(() => !diagnostics.webContents.isLoading());
  assert.deepEqual(await diagnostics.webContents.executeJavaScript(`(() => {
    const link = document.querySelector('#diagnostics footer a');
    return { text: link.textContent, href: link.getAttribute('href') };
  })()`), { text: 'Built by Baral Labs', href: 'https://baral-labs.com/' });
  assert.equal(metricRequests, 0, 'Opening Diagnostics alone must not start monitoring');
  await diagnostics.webContents.executeJavaScript('document.getElementById("monitor").click()');
  await waitFor(async () => await diagnostics.webContents.executeJavaScript(
    'document.querySelectorAll("#metrics tr").length > 0',
  ));
  assert.ok(metricRequests > 0);
  await waitFor(async () => await diagnostics.webContents.executeJavaScript(
    '/^Meeting: [a-zA-Z]+ \\d+/.test(document.getElementById("meeting-diagnostics").textContent)',
  ));
  assert.match(await diagnostics.webContents.executeJavaScript(
    'document.getElementById("meeting-diagnostics").textContent',
  ), /^Meeting: [a-zA-Z]+ \d+/, 'Monitoring must show meeting diagnostics');
  diagnostics.hide();
  if (!await diagnostics.webContents.executeJavaScript('document.hidden')) {
    await diagnostics.webContents.executeJavaScript(`Object.defineProperty(document, 'hidden', { configurable: true, value: true }); document.dispatchEvent(new Event('visibilitychange'));`);
  }
  await waitFor(async () => await diagnostics.webContents.executeJavaScript('document.hidden'));
  const hiddenRequests = metricRequests;
  await new Promise(resolve => setTimeout(resolve, 2200));
  assert.equal(metricRequests, hiddenRequests, 'Monitoring must pause while hidden');
  diagnostics.show();
  if (await diagnostics.webContents.executeJavaScript('document.hidden')) {
    await diagnostics.webContents.executeJavaScript(`Object.defineProperty(document, 'hidden', { configurable: true, value: false }); document.dispatchEvent(new Event('visibilitychange'));`);
  }
  await waitFor(() => metricRequests > hiddenRequests);
  await diagnostics.webContents.executeJavaScript('document.getElementById("monitor").click()');
  const stoppedRequests = metricRequests;
  await new Promise(resolve => setTimeout(resolve, 2200));
  assert.equal(metricRequests, stoppedRequests, 'Stopping monitoring must stop sampling');
  diagnostics.close();
  await waitFor(() => diagnostics.isDestroyed());
  app.getAppMetrics = originalGetAppMetrics;

  assert.equal(returnToMeeting.enabled, false);
  const clickChat = `document.querySelector('[data-tid="app-bar-wrapper"] button span').click()`;
  await main.getTeamsWebContents().executeJavaScript(clickChat);
  assert.equal(await main.getTeamsWebContents().executeJavaScript('window.selectedApp'), 'chat');
  assert.equal(BrowserWindow.getAllWindows().length, 1, 'Ordinary navigation must stay in the same window');

  const originalAsk = systemPreferences.askForMediaAccess;
  systemPreferences.askForMediaAccess = async () => true;
  try {
    await main.getTeamsWebContents().executeJavaScript(`(async () => {
      window.testStream = await navigator.mediaDevices.getUserMedia({ audio: true, video: true });
      const hangup = document.createElement('button');
      hangup.id = 'hangup-button';
      hangup.textContent = 'Leave';
      document.body.append(hangup);
      window.selectedApp = 'meeting';
    })()`);
    await main.getTeamsWebContents().executeJavaScript(clickChat);
    await waitFor(() => BrowserWindow.getAllWindows().length === 2);
    const companion = BrowserWindow.getAllWindows().find(window => window !== main);
    await waitFor(() => !companion.getTeamsWebContents().isLoading());
    await waitFor(async () =>
      await companion.getTeamsWebContents().executeJavaScript('window.selectedApp') === 'chat');
    assert.equal(companion.getTeamsWebContents().session, main.getTeamsWebContents().session);
    assert.ok(Math.abs(main.getTeamsWebContents().getZoomFactor() - 1.2) < 0.001);
    assert.equal(companion.getTeamsWebContents().getZoomFactor(), 1, 'Zoom must be isolated per window');
    assert.equal(await main.getTeamsWebContents().executeJavaScript('window.selectedApp'), 'meeting');
    assert.deepEqual(await main.getTeamsWebContents().executeJavaScript(
      'window.testStream.getTracks().map(track => track.readyState)',
    ), ['live', 'live']);
    assert.equal(returnToMeeting.enabled, true);
    main.hide();
    returnToMeeting.click(returnToMeeting, companion, {});
    await waitFor(() => main.isVisible());

    await main.getTeamsWebContents().executeJavaScript(
      `document.querySelector('[data-tid="ef56c0de-36fc-4ef8-b417-3d82ba9d073c"]').click()`,
    );
    await waitFor(async () =>
      await companion.getTeamsWebContents().executeJavaScript('window.selectedApp') === 'calendar');
    assert.equal(BrowserWindow.getAllWindows().length, 2, 'Sidebar clicks must reuse the companion');
    assert.equal(await companion.getTeamsWebContents().executeJavaScript('window.selectedApp'), 'calendar');
    companion.close();
    await waitFor(() => companion.isDestroyed());
    assert.deepEqual(await main.getTeamsWebContents().executeJavaScript(
      'window.testStream.getTracks().map(track => track.readyState)',
    ), ['live', 'live']);
    await main.getTeamsWebContents().executeJavaScript(`document.getElementById('hangup-button').remove();
      window.testStream.getTracks().forEach(track => track.stop());`);
    await waitFor(() => !returnToMeeting.enabled);
    await main.getTeamsWebContents().executeJavaScript(clickChat);
    assert.equal(await main.getTeamsWebContents().executeJavaScript('window.selectedApp'), 'chat');
    assert.equal(BrowserWindow.getAllWindows().length, 1, 'Navigation must resume after leaving the meeting view');
  } finally {
    systemPreferences.askForMediaAccess = originalAsk;
  }

  controller.open({ kind: 'view', chatKey: 'app:copilot-app', title: 'Copilot', url: controller.homeURL() });
  const meetingTab = controller.model.activeId;
  const meetingView = main.getTeamsWebContents();
  await waitFor(async () => !meetingView.isLoading() && await meetingView.executeJavaScript('!!document.querySelector("[data-tid=app-bar-wrapper]")'));
  await meetingView.executeJavaScript(`const hangup = document.createElement('button'); hangup.id = 'hangup-button'; hangup.textContent = 'Leave'; document.body.append(hangup)`);
  await meetingView.executeJavaScript(clickChat);
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const viewCompanion = BrowserWindow.getAllWindows().find(window => window !== main);
  await waitFor(async () => !viewCompanion.getTeamsWebContents().isLoading() && await viewCompanion.getTeamsWebContents().executeJavaScript('window.selectedApp') === 'chat');
  controller.select(sarah.id);
  await waitFor(() => main.getTeamsWebContents() === contents);
  await waitFor(async () => await main.webContents.executeJavaScript('document.getElementById("meeting").textContent') === 'Return to meeting');
  await main.webContents.executeJavaScript('document.getElementById("meeting").click()');
  await waitFor(() => controller.model.activeId === meetingTab && main.getTeamsWebContents() === meetingView);
  assert.equal(await meetingView.executeJavaScript('!!document.getElementById("hangup-button")'), true);
  assert.equal(meetingWindows.protects(meetingView), true, 'The dedicated call renderer must be protected');
  viewCompanion.close();
  await waitFor(() => viewCompanion.isDestroyed());
  const meetingNonce = await meetingView.executeJavaScript('window.__bootNonce');
  const viewMenu = Menu.getApplicationMenu().items.find(item => item.label === 'View').submenu;
  const reloadItems = ['Reload', 'Hard Reload'].map(label => viewMenu.items.find(item => item.label === label));
  const originalProtectsActive = meetingWindows.protectsActive;
  meetingWindows.protectsActive = () => false;
  try {
    const promptsBeforeReload = meetingNavigationPrompts;
    main.focus();
    for (const item of reloadItems) item.click(item, main, {});
    assert.equal(meetingNavigationPrompts, promptsBeforeReload + 2,
      'Protected pending recovery must confirm both real menu reload actions');
    assert.deepEqual(meetingNavigationOptions.buttons, ['Cancel', 'Reload']);
    assert.equal(meetingNavigationOptions.defaultId, 0);
    assert.equal(meetingNavigationOptions.cancelId, 0);
    assert.equal(await meetingView.executeJavaScript('window.__bootNonce'), meetingNonce,
      'Cancelling a real menu reload must preserve the protected meeting renderer');
    let reloadPrevented = false;
    meetingView.emit('before-input-event', { preventDefault: () => { reloadPrevented = true; } },
      { type: 'keyDown', key: 'r', meta: true, control: false, alt: false, shift: false });
    assert.equal(reloadPrevented, true, 'Cmd+R must be consumed while recovery is protected');
    assert.equal(meetingNavigationPrompts, promptsBeforeReload + 3,
      'Cmd+R must confirm before reloading protected pending recovery');
    assert.equal(await meetingView.executeJavaScript('window.__bootNonce'), meetingNonce,
      'Cancelling Cmd+R must preserve the protected meeting renderer');
  } finally {
    meetingWindows.protectsActive = originalProtectsActive;
  }
  controller.command('back');
  controller.command('forward');
  controller.command('reload');
  controller.command('hard-reload');
  await new Promise(resolve => setTimeout(resolve, 100));
  assert.equal(await meetingView.executeJavaScript('window.__bootNonce'), meetingNonce, 'Protected call views must not navigate or reload');
  const protectedTabCount = controller.model.tabs.length;
  meetingTabCloseChoice = 0;
  meetingTabClosePrompts = 0;
  press('W', ['meta']);
  await new Promise(resolve => setTimeout(resolve, 25));
  assert.equal(meetingTabClosePrompts, 1, 'Cmd+W must confirm before closing a protected meeting tab');
  assert.deepEqual(meetingTabCloseOptions.buttons, ['Cancel', 'Close Tab']);
  assert.equal(meetingTabCloseOptions.defaultId, 0);
  assert.equal(meetingTabCloseOptions.cancelId, 0);
  assert.equal(controller.model.tabs.length, protectedTabCount);
  let meetingContext;
  const buildMenu = Menu.buildFromTemplate;
  Menu.buildFromTemplate = template => { meetingContext = template; return { popup: () => {} }; };
  try { controller.command('context', meetingTab); } finally { Menu.buildFromTemplate = buildMenu; }
  meetingContext.find(item => item.label === 'Close Tab').click();
  assert.equal(meetingTabClosePrompts, 2, 'The tab menu must confirm before closing a protected meeting tab');
  controller.command('close-others', sarah.id);
  assert.equal(meetingTabClosePrompts, 3, 'Close Other Tabs must confirm before destroying a protected meeting tab');
  controller.command('force-close', meetingTab);
  assert.equal(meetingTabClosePrompts, 4, 'Force-close must confirm before destroying a protected meeting tab');
  assert.equal(meetingView.isDestroyed(), false, 'Cancel must preserve the protected meeting renderer');
  assert.equal(controller.model.tabs.length, protectedTabCount);
  meetingTabCloseChoice = 1;
  controller.command('force-close', meetingTab);
  await waitFor(() => meetingView.isDestroyed());
  await waitFor(() => !returnToMeeting.enabled);

  newWindow.click(newWindow, main, {});
  await waitFor(() => BrowserWindow.getAllWindows().length === 2);
  const secondary = BrowserWindow.getAllWindows().find((item) => item !== main);
  await waitFor(() => !secondary.getTeamsWebContents().isLoading());
  const secondaryPrimary = secondary.getPrimaryTeamsWebContents();
  await secondaryPrimary.executeJavaScript(`document.body.insertAdjacentHTML('beforeend', '<button id="hangup-button">Leave</button>')`);
  await waitFor(() => returnToMeeting.enabled);
  closeChoice = 0;
  const promptsBeforeSecondaryShortcut = closePrompts;
  const meetingPromptsBeforeSecondaryShortcut = meetingTabClosePrompts;
  secondary.tabController.command('close-window-or-tab');
  assert.match(closeDetail, /Leave control/, 'Warn specifically about the detected meeting');
  assert.equal(closePrompts, promptsBeforeSecondaryShortcut + 1, 'Secondary close must show one window confirmation');
  assert.equal(meetingTabClosePrompts, meetingPromptsBeforeSecondaryShortcut, 'Secondary close must not add a tab confirmation');
  await secondaryPrimary.executeJavaScript(`document.getElementById('hangup-button').hidden = true`);
  await waitFor(() => !returnToMeeting.enabled);
  assert.equal(secondary.isDestroyed(), false, 'Cancel must preserve the window');
  closeChoice = 1;
  const secondaryChatId = secondary.tabController.model.activeId;
  secondary.tabController.open({ kind: 'view', chatKey: 'app:copilot-app', title: 'Copilot', url: secondary.tabController.homeURL() });
  const secondaryTabId = secondary.tabController.model.activeId;
  const secondaryView = secondary.getTeamsWebContents();
  await waitFor(() => !secondaryView.isLoading());
  secondary.tabController.select(secondaryChatId);
  await waitFor(() => secondary.getTeamsWebContents() === secondaryPrimary);
  await secondary.getTeamsWebContents().executeJavaScript(
    'window.onbeforeunload = event => { event.preventDefault(); event.returnValue = "Do not leave"; }; void 0;',
    true,
  );
  let secondaryPrevented = false;
  secondary.getTeamsWebContents().once('will-prevent-unload', () => { secondaryPrevented = true; });
  secondary.close();
  await waitFor(() => secondaryPrevented);
  assert.equal(secondary.isDestroyed(), false, 'Normal window close must respect page unload protection');
  await waitFor(() => secondaryView.isDestroyed());
  secondary.tabController.select(secondaryTabId);
  const recreated = secondary.getTeamsWebContents();
  assert.notEqual(recreated, secondaryView, 'A view closed before an unload veto must be lazily recreated');
  secondary.tabController.select(secondaryChatId);
  await secondary.getTeamsWebContents().executeJavaScript('window.onbeforeunload = null');
  secondary.close();
  await waitFor(() => secondary.isDestroyed());
  assert.equal(recreated.isDestroyed(), true);
  assert.equal(secondaryPrimary.isDestroyed(), true);
  assert.equal(main.isDestroyed(), false);
  press('W', ['meta']);
  await waitFor(() => !main.isVisible());
  assert.equal(main.isDestroyed(), false);
  await main.getTeamsWebContents().executeJavaScript(
    `window.addEventListener("keydown", event => event.preventDefault());
     window.addEventListener("beforeunload", event => {
       event.preventDefault();
       event.returnValue = "Do not leave";
     });`,
    true,
  );
  let unloadPrevented = false;
  main.getTeamsWebContents().on('will-prevent-unload', () => { unloadPrevented = true; });
  pressQuit(main);
  await waitFor(() => main.isVisible());
  assert.equal(main.isVisible(), true);
  assert.equal(main.isDestroyed(), false);
  assert.equal(main.getTitle(), 'Press Cmd+Q again to quit Teams');
  assert.equal(await main.webContents.executeJavaScript('document.getElementById("quit").hidden'), false);
  const notice = BrowserWindow.getAllWindows().find(window => window.getTitle() === 'Confirm Quit');
  assert.ok(notice, 'First quit should create a visible reminder without moving focus');
  await waitFor(() => notice.isVisible());
  assert.equal(notice.isFocusable(), false);
  main.getTeamsWebContents().sendInputEvent({
    type: 'keyDown', keyCode: 'Q', modifiers: ['meta', 'isautorepeat'],
  });
  await new Promise((resolve) => setTimeout(resolve, 50));
  assert.equal(main.isDestroyed(), false, 'Holding Cmd+Q must not count as a second press');
  await new Promise((resolve) => setTimeout(resolve, 3100));
  assert.match(main.getTitle(), /^Teams - Window \d+$/);
  pressQuit(main);
  await waitFor(() => main.getTitle() === 'Press Cmd+Q again to quit Teams');
  assert.equal(main.isDestroyed(), false, 'An expired first attempt must not quit');
  const quit = new Promise((resolve) => {
    app.once('will-quit', (event) => {
      event.preventDefault();
      resolve();
    });
  });
  pressQuit(main);
  await quit;
  assert.equal(unloadPrevented, true, 'Confirmed quit must bypass a page blocking unload');
  console.log('Window menu, close behavior and quit confirmation verified.');
}

const timeout = setTimeout(() => { console.error('Window shortcut test timed out'); app.exit(1); }, 45000);
run().then(() => finish(0), (error) => {
  console.error(error);
  return finish(1);
});

async function finish(code) {
  clearTimeout(timeout);
  for (const window of BrowserWindow.getAllWindows()) window.destroy();
  try {
    if (app.isReady()) await session.fromPartition('persist:teams').clearStorageData();
    if (profile) await rm(profile, { recursive: true, force: true, maxRetries: 3, retryDelay: 100 });
  } catch (error) {
    console.error('Shortcut test cleanup failed', error);
    code = 1;
  }
  app.exit(code);
}
