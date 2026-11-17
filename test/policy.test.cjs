const { test } = require('node:test');
const assert = require('node:assert/strict');
const { classifyURL, isTeamsURL, browserUserAgent } = require('../src/policy.cjs');

test('Teams and Microsoft authentication remain inside the app', () => {
  for (const url of [
    'https://teams.cloud.microsoft/v2/',
    'https://teams.microsoft.com/l/chat/123',
    'https://teams.live.com/',
    'https://login.microsoftonline.com/common/oauth2/v2.0/authorize',
    'https://login.microsoft.com/',
    'https://login.live.com/',
    'https://account.live.com/',
    'https://accounts.accesscontrol.windows.net/',
  ]) assert.equal(classifyURL(url), 'internal', url);
});

test('web links and safe link redirects use the default browser', () => {
  for (const url of [
    'https://example.com/doc?a=1#heading', 'http://localhost:3000/',
    'https://tenant.sharepoint.com/document',
    'https://nam01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fexample.com',
    'mailto:someone@example.com', 'tel:+15555550100',
    'https://teams.cloud.microsoft.attacker.example/',
    'https://attacker.example/?next=https://teams.cloud.microsoft',
    'http://teams.cloud.microsoft/', 'https://teams.cloud.microsoft:8443/',
  ]) assert.equal(classifyURL(url), 'external', url);
});

test('dangerous protocols, credentials, malformed URLs and blank popups are blocked', () => {
  for (const url of [
    'javascript:alert(1)', 'file:///etc/passwd', 'data:text/html,hi',
    'ms-teams://meeting', 'about:blank', 'not a url', '',
    'https://teams.cloud.microsoft@evil.example/',
    'https://user:password@teams.cloud.microsoft/',
  ]) assert.equal(classifyURL(url), 'blocked', url);
});

test('only Teams gets device permissions, not authentication pages or lookalikes', () => {
  assert.equal(isTeamsURL('https://teams.cloud.microsoft/v2/'), true);
  for (const url of [
    'https://login.microsoftonline.com/',
    'https://teams.cloud.microsoft.evil.example/',
    'http://teams.cloud.microsoft/', 'https://teams.cloud.microsoft:444/',
  ]) assert.equal(isTeamsURL(url), false);
});

test('user agent retains bundled Chromium identity without Electron app tokens', () => {
  assert.equal(
    browserUserAgent('Mozilla/5.0 Chrome/154.0.0.0 teams-desktop-wrapper/0.1.0 Electron/45.3.3 Safari/537.36'),
    'Mozilla/5.0 Chrome/154.0.0.0 Safari/537.36',
  );
  assert.equal(
    browserUserAgent('Mozilla/5.0 Teams/0.1.0 Chrome/154.0.0.0 Electron/45.3.3 Safari/537.36'),
    'Mozilla/5.0 Chrome/154.0.0.0 Safari/537.36',
  );
});
