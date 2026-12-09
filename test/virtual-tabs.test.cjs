const { test } = require('node:test');
const assert = require('node:assert/strict');
const { VirtualTabs, cleanTitle, MAX_SAVED_TABS } = require('../src/virtual-tabs.cjs');
const { TEAMS_URL } = require('../src/policy.cjs');

test('creation and title cleanup', () => {
  const tabs = new VirtualTabs();
  assert.equal(tabs.tabs.length, 1);
  assert.equal(tabs.active.url, TEAMS_URL);
  assert.equal(tabs.active.kind, 'chat');
  assert.equal(cleanTitle('(12) Sarah Chen | Microsoft Teams'), 'Sarah Chen');
  assert.equal(cleanTitle('(1) Calendar - Microsoft Teams'), 'Calendar');
  assert.equal(cleanTitle(''), 'Teams');
  tabs.open({ title: 'Engineering', chatKey: 'eng' });
  assert.equal(tabs.active.title, 'Engineering');
});

test('view tabs deduplicate by app and survive close, reopen and restore', () => {
  const tabs = new VirtualTabs();
  const chat = tabs.open({ chatKey: 'copilot', url: TEAMS_URL });
  const app = tabs.open({ kind: 'view', chatKey: 'app:copilot', title: 'Copilot' }, { deduplicate: true });
  const other = tabs.open({ kind: 'view', chatKey: 'app:loop' }, { deduplicate: true });
  assert.notEqual(other.id, app.id);
  assert.equal(tabs.open({ kind: 'view', chatKey: 'app:copilot' }, { deduplicate: true }).id, app.id);
  assert.notEqual(chat.id, app.id);
  assert.equal(tabs.close(app.id), true);
  assert.equal(tabs.reopen().kind, 'view');
  assert.deepEqual(new VirtualTabs(tabs.serialize()).serialize(), tabs.serialize());
  const legacy = new VirtualTabs({ tabs: [{ id: 'legacy', url: TEAMS_URL, chatKey: 'app:loop' }] });
  assert.equal(legacy.active.kind, 'view', 'Legacy app tabs migrate to dedicated views');
});

test('deduplicates keys and canonical URLs, but permits explicit duplicates', () => {
  const tabs = new VirtualTabs();
  const first = tabs.open({ chatKey: 'one', url: 'https://teams.microsoft.com/chat/1' });
  assert.equal(tabs.open({ chatKey: 'one', url: TEAMS_URL }, { deduplicate: true }).id, first.id);
  assert.equal(tabs.open({ url: 'https://teams.microsoft.com/chat/1' }, { deduplicate: true }).id, first.id);
  assert.equal(tabs.open({ chatKey: 'alias', url: 'https://teams.microsoft.com/chat/1' }, { deduplicate: true }).id, first.id);
  assert.notEqual(tabs.open({ chatKey: 'two', url: TEAMS_URL }, { deduplicate: true }).id, first.id);
  assert.notEqual(tabs.open(first).id, first.id);
});

test('pinned ordering, close and reopen', () => {
  const tabs = new VirtualTabs();
  const a = tabs.active;
  const b = tabs.open({ title: 'B' });
  const c = tabs.open({ title: 'C' });
  tabs.pin(c.id, true);
  tabs.pin(b.id, true);
  assert.deepEqual(tabs.tabs.map(t => t.id), [c.id, b.id, a.id]);
  assert.equal(tabs.close(c.id), false);
  tabs.pin(c.id, false);
  assert.deepEqual(tabs.tabs.map(t => t.id), [b.id, c.id, a.id]);
  assert.equal(tabs.close(c.id), true);
  assert.equal(tabs.reopen().id, c.id);
  assert.equal(tabs.activeId, c.id);
  assert.equal(tabs.close(b.id, true), true);
  assert.equal(tabs.reopen().pinned, true);
});

test('numbered jumps and wrapped tab cycling', () => {
  const tabs = new VirtualTabs();
  for (let i = 0; i < 10; i++) tabs.open({ title: String(i) });
  assert.equal(tabs.jump(1), tabs.tabs[0]);
  assert.equal(tabs.cycle(-1), tabs.tabs.at(-1));
  assert.equal(tabs.cycle(1), tabs.tabs[0]);
  for (let n = 1; n <= 8; n++) assert.equal(tabs.jump(n), tabs.tabs[n - 1]);
  assert.equal(tabs.jump(9), tabs.tabs.at(-1));
});

test('serialization caps and safely restores tabs and active selection', () => {
  const tabs = new VirtualTabs();
  for (let i = 0; i < 20; i++) tabs.open({ title: String(i), url: `https://teams.live.com/${i}` });
  tabs.pin(tabs.activeId, true);
  const saved = tabs.serialize();
  assert.equal(saved.tabs.length, MAX_SAVED_TABS);
  const restored = new VirtualTabs(JSON.parse(JSON.stringify(saved)));
  assert.deepEqual(restored.serialize(), saved);
  assert.equal(restored.active.pinned, true);
  assert.equal(new VirtualTabs({ tabs: [{ url: 'https://evil.example' }] }).active.url, TEAMS_URL);
});
