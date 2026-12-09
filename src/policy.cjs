const TEAMS_URL = 'https://teams.cloud.microsoft/';
const TEAMS_HOSTS = new Set([
  'teams.cloud.microsoft',
  'teams.microsoft.com',
  'teams.live.com',
]);
const AUTH_HOSTS = new Set([
  'login.microsoftonline.com',
  'login.microsoft.com',
  'login.live.com',
  'account.live.com',
  'accounts.accesscontrol.windows.net',
]);
const EXTERNAL_PROTOCOLS = new Set(['https:', 'http:', 'mailto:', 'tel:']);

function parseURL(value) {
  try {
    return new URL(value);
  } catch {
    return null;
  }
}

function isTrustedHost(url, hosts) {
  return Boolean(url && url.protocol === 'https:' && !url.username &&
    !url.password && !url.port && hosts.has(url.hostname));
}

function isTeamsURL(value) {
  return isTrustedHost(parseURL(value), TEAMS_HOSTS);
}

// Test fixtures are opt-in and limited to an exact loopback origin.
function fixtureOrigin(value) {
  const url = parseURL(value);
  return url && url.protocol === 'http:' && !url.username && !url.password &&
    ['127.0.0.1', 'localhost', '[::1]'].includes(url.hostname) ? url.origin : null;
}

function classifyURL(value) {
  const url = parseURL(value);
  if (isTrustedHost(url, TEAMS_HOSTS) || isTrustedHost(url, AUTH_HOSTS)) {
    return 'internal';
  }
  if (url && EXTERNAL_PROTOCOLS.has(url.protocol) && !url.username && !url.password) {
    return 'external';
  }
  return 'blocked';
}

function browserUserAgent(value) {
  return value.replace(/\s(?:Electron|teams-desktop-wrapper|Teams(?:[ -]Wrapper)?)\/[^\s]+/gi, '');
}

module.exports = { TEAMS_URL, classifyURL, isTeamsURL, browserUserAgent, fixtureOrigin };
