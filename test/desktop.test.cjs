const assert = require('node:assert/strict');
const { test } = require('node:test');
const { mkdtempSync, readFileSync, writeFileSync, rmSync, readdirSync } = require('node:fs');
const { join } = require('node:path');
const { tmpdir } = require('node:os');
const { loadSettings, saveSettings, resetDamagedSettings } = require('../src/settings.cjs');
const { fitBounds } = require('../src/window-state.cjs');

test('damaged preferences are preserved during an explicit reset without touching sign-in data', () => {
  const directory = mkdtempSync(join(tmpdir(), 'teams-settings-test-'));
  try {
    const damaged = '{ "notificationsEnabled": ';
    writeFileSync(join(directory, 'settings.json'), damaged);
    writeFileSync(join(directory, 'Cookies'), 'untouched');
    assert.throws(() => loadSettings(directory), error => error.code === 'INVALID_SETTINGS');
    const { backup, settings } = resetDamagedSettings(directory);
    assert.equal(readFileSync(backup, 'utf8'), damaged);
    assert.equal(readFileSync(join(directory, 'Cookies'), 'utf8'), 'untouched');
    assert.deepEqual(loadSettings(directory), settings);
    assert.equal(readdirSync(directory).filter(name => name.startsWith('settings.damaged-')).length, 1);
  } finally { rmSync(directory, { recursive: true }); }
});

test('existing preferences migrate, layouts persist, and malformed values are rejected', () => {
  const directory = mkdtempSync(join(tmpdir(), 'teams-settings-test-'));
  try {
    writeFileSync(join(directory, 'settings.json'), '{"notificationsEnabled":false}');
    const settings = loadSettings(directory);
    assert.equal(settings.notificationsEnabled, false);
    assert.equal(settings.confirmClose, true);
    assert.equal(settings.showMenuBarIcon, false);
    settings.showMenuBarIcon = true;
    settings.windows['1'] = {
      bounds: { x: -1200, y: 30, width: 900, height: 700 },
      zoom: 1.2, maximized: false, alwaysOnTop: true,
    };
    saveSettings(directory, settings);
    assert.deepEqual(loadSettings(directory), settings);
    writeFileSync(join(directory, 'settings.json'), '{"confirmClose":"false"}');
    assert.throws(() => loadSettings(directory), error => error.code === 'INVALID_SETTINGS');
    writeFileSync(join(directory, 'settings.json'), '{"showMenuBarIcon":"false"}');
    assert.throws(() => loadSettings(directory), error => error.code === 'INVALID_SETTINGS');
    writeFileSync(join(directory, 'settings.json'), JSON.stringify({
      windows: { 1: { ...settings.windows['1'], zoom: 20 } },
    }));
    assert.throws(() => loadSettings(directory), error => error.code === 'INVALID_SETTINGS');
  } finally { rmSync(directory, { recursive: true }); }
});

test('restored windows fit connected work areas and recover from a disconnected display', () => {
  const primary = { x: 0, y: 30, width: 1440, height: 870 };
  const secondary = { x: -1280, y: 0, width: 1280, height: 800 };
  const saved = { x: -1250, y: 10, width: 900, height: 700 };
  assert.deepEqual(fitBounds(saved, [primary, secondary]), saved);
  const restored = fitBounds(saved, [primary]);
  assert.ok(restored.x >= primary.x && restored.y >= primary.y);
  assert.ok(restored.x + restored.width <= primary.width);
  assert.ok(restored.y + restored.height <= primary.y + primary.height);
  const oversized = fitBounds({ x: 1300, y: 850, width: 2000, height: 1500 }, [primary]);
  assert.deepEqual(oversized, { ...primary });
});
