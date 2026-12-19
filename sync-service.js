const net = require('node:net');
const fs = require('node:fs/promises');
const path = require('node:path');
const { execFile } = require('node:child_process');
const { promisify } = require('node:util');
const { Mirror } = require('./mirror');
const { formatFor } = require('./office-formats');
const { stateDir, syncUnit } = require('./paths');

const exec = promisify(execFile);
const root = __dirname;
const directory = stateDir;
const socketPath = path.join(directory, 'sync.sock');
const unit = syncUnit;

function request(action, local) {
  return new Promise((resolve, reject) => {
    const socket = net.createConnection(socketPath);
    let data = '';
    socket.setEncoding('utf8');
    socket.setTimeout(120_000, () => socket.destroy(new Error('El servicio de sincronización no respondió')));
    socket.once('connect', () => socket.write(JSON.stringify({ action, local }) + '\n'));
    socket.on('data', chunk => { data += chunk; });
    socket.once('error', reject);
    socket.once('end', () => {
      try {
        const result = JSON.parse(data);
        if (result.error) reject(new Error(result.error));
        else resolve(result);
      } catch (error) { reject(error); }
    });
  });
}

async function startWorker() {
  try {
    await exec('systemd-run', ['--user', `--unit=${unit}`, '--collect', '--property=Restart=on-failure',
      '--setenv=ELECTRON_RUN_AS_NODE=1', `--setenv=OFFICE_WEB_STATE_DIR=${stateDir}`, `--working-directory=${root}`,
      path.join(root, '.runtime/electron/electron'), __filename]);
  } catch (error) {
    try { await exec('systemctl', ['--user', 'is-active', unit]); }
    catch { throw new Error(`No se pudo iniciar el servicio de sincronización: ${error.message.split('\n')[0]}`); }
  }
  for (let attempt = 0; attempt < 30; attempt++) {
    try { await request('ping'); return; } catch { await new Promise(resolve => setTimeout(resolve, 200)); }
  }
  throw new Error('El servicio de sincronización no está disponible');
}

async function openDocument(local) {
  try {
    return await request('open', local);
  } catch (error) {
    if (!['ENOENT', 'ECONNREFUSED'].includes(error.code)) throw error;
    await startWorker();
    return request('open', local);
  }
}

async function stopWorker() {
  await exec('systemctl', ['--user', 'stop', unit]);
}

async function serve() {
  const sessions = new Map();
  function getSession(local) {
    if (sessions.has(local)) return sessions.get(local);
    const state = { mirror: new Mirror(local), ready: false };
    sessions.set(local, state);
    return state;
  }
  function snapshot(state) {
    return { url: state.mirror.item?.webUrl, lastSaved: state.lastSaved, syncError: state.error };
  }
  // Status requests double as a heartbeat. Keep checking for late Office saves
  // even if the editor crashes or GNOME closes it without sending an event.
  function schedule(state, delay) {
    clearTimeout(state.timer);
    state.timer = setTimeout(() => run(state).catch(() => {}), delay);
  }

  function run(state, opening = false) {
    if (state.running) return opening ? state.running.catch(() => {}).then(() => run(state, true)) : state.running;
    clearTimeout(state.timer);
    state.running = (async () => {
      try {
        const changed = opening ? await state.mirror.open() : await state.mirror.sync();
        if (changed) {
          state.activeAt = Date.now();
          state.lastSaved = new Date().toLocaleTimeString();
          console.log(`SYNC ${state.mirror.local} ${state.lastSaved}`);
        }
        if (opening) state.ready = true;
        state.error = undefined;
        return snapshot(state);
      } catch (error) {
        const message = error.message.split('\n')[0];
        if (state.error !== message) console.error(`SYNC ERROR ${state.mirror.local}: ${message}`);
        state.error = message;
        throw new Error(message);
      } finally {
        state.running = undefined;
        if (state.ready) {
          const idle = Date.now() - state.activeAt;
          const delay = idle < 60_000 ? 5000 : Math.min(300_000, Math.floor(idle / 3));
          schedule(state, delay);
        }
      }
    })();
    return state.running;
  }
  async function dispatch({ action, local }) {
    if (action === 'ping') return { ok: true };
    if (typeof local !== 'string' || !path.isAbsolute(local) || !formatFor(local)) throw new Error('Ruta Office no válida');
    if (action === 'open') {
      const state = getSession(local);
      state.activeAt = Date.now();
      if (state.ready && state.mirror.item && !state.error && await state.mirror.canResume()) {
        if (!state.running) schedule(state, 0);
        return snapshot(state);
      }
      return run(state, true);
    }
    const state = sessions.get(local);
    if (!state?.ready) throw new Error('El archivo aún no está vinculado');
    state.activeAt = Date.now();
    if (action === 'sync') return run(state);
    if (action === 'status') return snapshot(state);
    if (action === 'forget') {
      state.ready = false;
      clearTimeout(state.timer);
      await state.running?.catch(() => {});
      sessions.delete(local);
      return { ok: true };
    }
    throw new Error('Operación no válida');
  }

  await fs.mkdir(directory, { recursive: true, mode: 0o700 });
  await fs.unlink(socketPath).catch(error => { if (error.code !== 'ENOENT') throw error; });
  const links = path.join(directory, 'links');
  const files = await fs.readdir(links).catch(error => { if (error.code === 'ENOENT') return []; throw error; });
  for (const file of files.filter(item => item.endsWith('.json'))) {
    const record = JSON.parse(await fs.readFile(path.join(links, file), 'utf8'));
    if (!record.local) continue;
    const state = getSession(record.local);
    state.mirror.restore(record);
    state.ready = true;
    state.activeAt = Date.now();
    schedule(state, 5000);
  }

  const server = net.createServer(socket => {
    let data = '';
    socket.setEncoding('utf8');
    socket.on('error', () => {});
    const receive = async chunk => {
      data += chunk;
      if (data.length > 64 * 1024) return socket.destroy();
      if (!data.includes('\n')) return;
      socket.off('data', receive);
      try { socket.end(JSON.stringify(await dispatch(JSON.parse(data)))); }
      catch (error) { socket.end(JSON.stringify({ error: error.message.split('\n')[0] })); }
    };
    socket.on('data', receive);
  });
  await new Promise((resolve, reject) => { server.once('error', reject); server.listen(socketPath, resolve); });
  await fs.chmod(socketPath, 0o600);

  console.log('Servicio de sincronización iniciado');
}

if (require.main === module) serve().catch(error => { console.error(error.message); process.exitCode = 1; });
module.exports = { request, openDocument, stopWorker };
