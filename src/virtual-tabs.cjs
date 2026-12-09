const { randomUUID } = require('node:crypto');
const { TEAMS_URL, isTeamsURL } = require('./policy.cjs');

const MAX_SAVED_TABS = 15;
const cleanTitle = title => (typeof title === 'string' ? title : '')
  .replace(/^\s*\(\d+\)\s*/, '').replace(/\s*[|\-]\s*Microsoft Teams\s*$/i, '')
  .trim().slice(0, 160) || 'Teams';
const canonicalURL = (url, allowURL = () => false) => {
  if (!isTeamsURL(url) && !allowURL(url)) return '';
  return new URL(url).href;
};
const text = (value, limit) => typeof value === 'string' ? value.trim().slice(0, limit) : '';

function makeTab(data = {}, allowURL) {
  return {
    id: randomUUID(), title: cleanTitle(data.title),
    kind: data.kind === 'view' || (data.kind !== 'chat' && typeof data.chatKey === 'string' && data.chatKey.startsWith('app:')) ? 'view' : 'chat',
    url: canonicalURL(data.url, allowURL) || TEAMS_URL,
    chatKey: text(data.chatKey, 512) || null,
    pinned: data.pinned === true, unread: data.unread === true,
  };
}

class VirtualTabs {
  constructor(saved, { allowURL } = {}) {
    this.allowURL = allowURL;
    this.tabs = [];
    this.closedStack = [];
    if (saved && Array.isArray(saved.tabs)) {
      for (const item of saved.tabs.slice(0, MAX_SAVED_TABS)) {
        if (!item || typeof item !== 'object' || !canonicalURL(item.url, this.allowURL)) continue;
        const tab = makeTab(item, this.allowURL);
        if (typeof item.id === 'string' && item.id.length <= 100 && !this.tabs.some(t => t.id === item.id)) tab.id = item.id;
        this.tabs.push(tab);
      }
    }
    if (!this.tabs.length) this.tabs.push(makeTab());
    this.sort();
    this.activeId = this.tabs.some(tab => tab.id === saved?.activeId) ? saved.activeId : this.tabs[0].id;
  }
  get active() { return this.tabs.find(tab => tab.id === this.activeId); }
  sort() { this.tabs.sort((a, b) => Number(b.pinned) - Number(a.pinned)); }
  select(id) { if (this.tabs.some(tab => tab.id === id)) this.activeId = id; return this.active; }
  open(data = {}, { deduplicate = false } = {}) {
    const candidate = makeTab(data, this.allowURL);
    const existing = deduplicate && this.tabs.find(tab => tab.kind === candidate.kind && (
      (candidate.chatKey && tab.chatKey === candidate.chatKey) ||
      (!candidate.chatKey?.startsWith('app:') && !tab.chatKey?.startsWith('app:') &&
        (candidate.url !== TEAMS_URL || !candidate.chatKey) && tab.url === candidate.url)));
    if (existing) return this.select(existing.id);
    this.tabs.push(candidate); this.sort(); this.activeId = candidate.id; return candidate;
  }
  update(data) {
    const tab = this.active;
    if (!tab || !data || typeof data !== 'object') return;
    if (typeof data.title === 'string') tab.title = cleanTitle(data.title);
    if (canonicalURL(data.url, this.allowURL)) tab.url = canonicalURL(data.url, this.allowURL);
    if (data.chatKey === null || typeof data.chatKey === 'string') tab.chatKey = text(data.chatKey, 512) || null;
    if (typeof data.unread === 'boolean') tab.unread = data.unread;
  }
  pin(id, pinned) { const tab = this.tabs.find(t => t.id === id); if (tab) { tab.pinned = pinned; this.sort(); } }
  close(id, force = false) {
    const index = this.tabs.findIndex(tab => tab.id === id);
    if (index < 0 || this.tabs.length === 1 || (this.tabs[index].pinned && !force)) return false;
    const [tab] = this.tabs.splice(index, 1);
    this.closedStack.push(tab); if (this.closedStack.length > 30) this.closedStack.shift();
    if (this.activeId === id) this.activeId = this.tabs[Math.min(index, this.tabs.length - 1)].id;
    return true;
  }
  reopen() {
    const tab = this.closedStack.pop();
    if (!tab) return null;
    this.tabs.push(tab); this.sort(); this.activeId = tab.id; return tab;
  }
  jump(number) { return this.select(this.tabs[number === 9 ? this.tabs.length - 1 : number - 1]?.id); }
  cycle(delta) { const index = this.tabs.findIndex(tab => tab.id === this.activeId); return this.select(this.tabs[(index + delta + this.tabs.length) % this.tabs.length].id); }
  serialize() {
    const tabs = this.tabs.slice(0, MAX_SAVED_TABS).map(tab => ({ ...tab }));
    if (!tabs.some(tab => tab.id === this.activeId)) tabs[tabs.length - 1] = { ...this.active };
    tabs.sort((a, b) => Number(b.pinned) - Number(a.pinned));
    return { tabs, activeId: this.activeId };
  }
}

module.exports = { VirtualTabs, cleanTitle, canonicalURL, MAX_SAVED_TABS };
