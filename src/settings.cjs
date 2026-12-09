const { readFileSync, writeFileSync, renameSync } = require('node:fs');
const { join } = require('node:path');
const { randomUUID } = require('node:crypto');
const { VirtualTabs } = require('./virtual-tabs.cjs');

const defaultSettings = () => ({
  notificationsEnabled: true, confirmClose: true, showMenuBarIcon: false, windows: {},
});

function decodeSettings(contents) {
  let value;
  try {
    value = JSON.parse(contents);
  } catch (error) {
    if (!(error instanceof SyntaxError)) throw error;
    throw Object.assign(new Error('The preferences file is not valid JSON.'), { code: 'INVALID_SETTINGS' });
  }
  const invalid = () => {
    throw Object.assign(new Error('The preferences file contains invalid values.'), { code: 'INVALID_SETTINGS' });
  };
  if (!value || Array.isArray(value) || typeof value !== 'object') invalid();
  const settings = defaultSettings();
  for (const key of ['notificationsEnabled', 'confirmClose', 'showMenuBarIcon']) {
    if (value[key] !== undefined) {
      if (typeof value[key] !== 'boolean') invalid();
      settings[key] = value[key];
    }
  }
  if (value.windows !== undefined) {
    if (!value.windows || Array.isArray(value.windows) || typeof value.windows !== 'object') invalid();
    for (const [key, state] of Object.entries(value.windows)) {
      if (!/^[1-9]\d?$/.test(key) || !state || typeof state !== 'object') invalid();
      const bounds = state.bounds;
      if (!bounds || !['x', 'y', 'width', 'height'].every(name => Number.isFinite(bounds[name])) ||
          bounds.width <= 0 || bounds.height <= 0 ||
          !Number.isFinite(state.zoom) || state.zoom < 0.5 || state.zoom > 3 ||
          typeof state.maximized !== 'boolean' || typeof state.alwaysOnTop !== 'boolean') invalid();
      settings.windows[key] = {
        bounds: { x: bounds.x, y: bounds.y, width: bounds.width, height: bounds.height },
        zoom: state.zoom, maximized: state.maximized, alwaysOnTop: state.alwaysOnTop,
      };
    }
  }
  if (value.tabs && typeof value.tabs === 'object' && Array.isArray(value.tabs.tabs)) {
    settings.tabs = new VirtualTabs(value.tabs).serialize();
  }
  return settings;
}

function loadSettings(directory) {
  let contents;
  try {
    contents = readFileSync(join(directory, 'settings.json'), 'utf8');
  } catch (error) {
    if (error.code === 'ENOENT') return defaultSettings();
    throw error;
  }
  return decodeSettings(contents);
}

function saveSettings(directory, settings) {
  const path = join(directory, 'settings.json');
  const temporary = `${path}.tmp`;
  writeFileSync(temporary, `${JSON.stringify(settings, null, 2)}\n`, { mode: 0o600 });
  renameSync(temporary, path);
}

function resetDamagedSettings(directory) {
  const backup = join(directory, `settings.damaged-${randomUUID()}.json`);
  renameSync(join(directory, 'settings.json'), backup);
  const settings = defaultSettings();
  saveSettings(directory, settings);
  return { settings, backup };
}

module.exports = { loadSettings, saveSettings, resetDamagedSettings };
