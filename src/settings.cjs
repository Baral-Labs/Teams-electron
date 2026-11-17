const { readFileSync, writeFileSync, renameSync } = require('node:fs');
const { join } = require('node:path');

function loadSettings(directory) {
  let contents;
  try {
    contents = readFileSync(join(directory, 'settings.json'), 'utf8');
  } catch (error) {
    if (error.code === 'ENOENT') return { notificationsEnabled: true };
    throw error;
  }
  const settings = JSON.parse(contents);
  if (!settings || typeof settings.notificationsEnabled !== 'boolean') {
    throw new Error('Invalid notification setting in settings.json');
  }
  return settings;
}

function saveSettings(directory, settings) {
  const path = join(directory, 'settings.json');
  const temporary = `${path}.tmp`;
  writeFileSync(temporary, `${JSON.stringify(settings, null, 2)}\n`, { mode: 0o600 });
  renameSync(temporary, path);
}

module.exports = { loadSettings, saveSettings };
