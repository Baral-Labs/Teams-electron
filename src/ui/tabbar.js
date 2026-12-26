const tabs = document.getElementById('tabs');
let hintTimer;
let activeId;
window.tabbar.onState(state => {
  const meeting = document.getElementById('meeting');
  const meetingLabel = state.meeting === 'active' ? 'Return to meeting' :
    state.meeting === 'recovery' ? 'Find meeting' : '';
  meeting.hidden = !meetingLabel;
  meeting.disabled = !meetingLabel;
  meeting.textContent = meetingLabel;
  meeting.title = meetingLabel;
  meeting.setAttribute('aria-label', meetingLabel || 'Meeting');
  const scroll = tabs.scrollLeft;
  tabs.replaceChildren(...state.tabs.map(tab => {
    const item = document.createElement('div');
    item.className = `tab${tab.id === state.activeId ? ' active' : ''}`;
    item.setAttribute('role', 'tab'); item.setAttribute('aria-selected', String(tab.id === state.activeId)); item.tabIndex = 0;
    item.dataset.id = tab.id; item.title = tab.title;
    if (tab.pinned) { const pin = document.createElement('span'); pin.className = 'pin'; pin.textContent = '◆'; item.append(pin); }
    if (tab.unread) { const dot = document.createElement('span'); dot.className = 'dot'; dot.title = 'Unread'; item.append(dot); }
    const title = document.createElement('span'); title.className = 'title'; title.textContent = tab.title; item.append(title);
    if (!tab.pinned) {
      const close = document.createElement('button'); close.className = 'close'; close.textContent = '×'; close.title = 'Close tab';
      close.addEventListener('click', event => { event.stopPropagation(); window.tabbar.action('close', tab.id); }); item.append(close);
    }
    item.addEventListener('click', () => window.tabbar.action('select', tab.id));
    item.addEventListener('keydown', event => { if (event.key === 'Enter' || event.key === ' ') { event.preventDefault(); window.tabbar.action('select', tab.id); } });
    item.addEventListener('contextmenu', event => { event.preventDefault(); window.tabbar.action('context', tab.id); });
    return item;
  }));
  tabs.scrollLeft = scroll;
  if (activeId !== state.activeId) tabs.querySelector('.active')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  activeId = state.activeId;
});
window.tabbar.onHint(message => { const hint = document.getElementById('hint'); hint.textContent = message; hint.hidden = false; clearTimeout(hintTimer); hintTimer = setTimeout(() => { hint.hidden = true; }, 3000); });
window.tabbar.onQuitWarning(visible => { document.getElementById('quit').hidden = !visible; });
document.querySelectorAll('[data-action]').forEach(button => button.addEventListener('click', () => window.tabbar.action(button.dataset.action, button.dataset.id)));
document.getElementById('bar').addEventListener('dblclick', event => { if (event.target.id === 'bar' || event.target.id === 'tabs' || event.target.id === 'drag') window.tabbar.action('new'); });
window.tabbar.ready();
