const assert = require('node:assert/strict');
const { spawn } = require('node:child_process');
const { mkdtemp, readFile, rm } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const { join, resolve } = require('node:path');
const { classifyURL } = require('../src/policy.cjs');

const delay = milliseconds => new Promise(resolve => setTimeout(resolve, milliseconds));

async function waitFor(probe) {
  const deadline = Date.now() + 20000;
  while (Date.now() < deadline) {
    const result = await probe();
    if (result) return result;
    await delay(100);
  }
  throw new Error('Packaged Teams did not create a responsive window.');
}

async function run() {
  const profile = await mkdtemp(join(tmpdir(), 'teams-packaged-'));
  const executable = resolve(process.argv[2] ||
    `dist/${process.arch === 'arm64' ? 'mac-arm64' : 'mac'}/Teams.app/Contents/MacOS/Teams`);
  const child = spawn(executable, [
    `--user-data-dir=${profile}`,
    '--remote-debugging-address=127.0.0.1',
    '--remote-debugging-port=0',
  ], { stdio: 'ignore' });
  let launchError;
  child.on('error', error => { launchError = error; });
  const running = () => child.pid && child.exitCode === null && child.signalCode === null;
  let socket;
  let shellSocket;
  let evaluationTimeout;
  try {
    const port = await waitFor(async () => {
      if (launchError) throw launchError;
      if (!running()) throw new Error('Packaged Teams exited before startup completed.');
      try {
        return Number((await readFile(join(profile, 'DevToolsActivePort'), 'utf8')).split('\n')[0]);
      } catch (error) {
        if (error.code !== 'ENOENT') throw error;
      }
    });
    const target = await waitFor(async () => {
      const targets = await (await fetch(`http://127.0.0.1:${port}/json/list`)).json();
      return targets.find(item => item.type === 'page' && classifyURL(item.url) === 'internal');
    });
    socket = new WebSocket(target.webSocketDebuggerUrl);
    await new Promise((resolve, reject) => {
      socket.addEventListener('open', resolve, { once: true });
      socket.addEventListener('error', reject, { once: true });
    });
    let requestId = 0;
    const state = await waitFor(async () => {
      const id = ++requestId;
      const result = await new Promise((resolve, reject) => {
        evaluationTimeout = setTimeout(() => reject(new Error('Packaged renderer did not respond.')), 5000);
        const receive = event => {
          const message = JSON.parse(event.data);
          if (message.id !== id) return;
          socket.removeEventListener('message', receive);
          clearTimeout(evaluationTimeout);
          if (message.error) reject(new Error(message.error.message));
          else resolve(message.result.result.value);
        };
        socket.addEventListener('message', receive);
        socket.send(JSON.stringify({
          id, method: 'Runtime.evaluate', params: {
            expression: 'JSON.stringify({url:location.href, node:typeof require, bridge:typeof window.desktop, width:innerWidth, userAgent:navigator.userAgent})',
            returnByValue: true,
          },
        }));
      });
      const value = JSON.parse(result);
      return classifyURL(value.url) === 'internal' && value;
    });
    assert.equal(state.node, 'undefined');
    assert.equal(state.bridge, 'undefined');
    assert.ok(state.width > 0);
    assert.doesNotMatch(state.userAgent, /Electron|Autonomique|Teams Wrapper/i);
    const targets = await (await fetch(`http://127.0.0.1:${port}/json/list`)).json();
    const shells = targets.filter(item => item.type === 'page' && /\/tabbar\.html$/.test(item.url));
    assert.equal(shells.length, 1, 'The packaged window has one local tab bar shell');
    assert.equal(targets.filter(item => item.type === 'page' && classifyURL(item.url) === 'internal').length, 1,
      'The tab bar must not duplicate the Teams renderer');
    shellSocket = new WebSocket(shells[0].webSocketDebuggerUrl);
    await new Promise((resolve, reject) => {
      shellSocket.addEventListener('open', resolve, { once: true });
      shellSocket.addEventListener('error', reject, { once: true });
    });
    const shellState = await new Promise((resolve, reject) => {
      evaluationTimeout = setTimeout(() => reject(new Error('Packaged tab bar did not respond.')), 5000);
      shellSocket.addEventListener('message', event => {
        const message = JSON.parse(event.data);
        if (message.id !== 1) return;
        clearTimeout(evaluationTimeout);
        if (message.error) reject(new Error(message.error.message));
        else resolve(message.result.result.value);
      });
      shellSocket.send(JSON.stringify({ id: 1, method: 'Runtime.evaluate', params: {
        expression: 'JSON.stringify({height:document.getElementById("bar").offsetHeight,node:typeof require,bridge:typeof window.tabbar})', returnByValue: true,
      } }));
    });
    assert.deepEqual(JSON.parse(shellState), { height: 38, node: 'undefined', bridge: 'object' });
    console.log('Packaged Autonomique Teams Wrapper launched with a responsive isolated renderer.');
  } finally {
    clearTimeout(evaluationTimeout);
    socket?.close();
    shellSocket?.close();
    if (running()) {
      child.kill('SIGTERM');
      await delay(300);
      if (running()) child.kill('SIGTERM');
      await delay(700);
      if (running()) {
        const exited = new Promise(resolve => child.once('exit', resolve));
        child.kill('SIGKILL');
        await exited;
      }
    }
    await rm(profile, { recursive: true, force: true });
  }
}

run().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
