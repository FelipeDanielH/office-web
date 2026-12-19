const fs = require('node:fs/promises');
const path = require('node:path');
const { createReadStream, createWriteStream, openAsBlob } = require('node:fs');
const { pipeline } = require('node:stream/promises');
const { randomUUID, createHash } = require('node:crypto');
const { execFile, spawn } = require('node:child_process');
const { promisify } = require('node:util');
const { formatFor } = require('./office-formats');
const { stateDir } = require('./paths');

const exec = promisify(execFile);
const root = __dirname;
const config = path.join(stateDir, 'rclone.conf');
const binary = path.join(root, '.runtime', 'rclone', 'rclone');
const fileLimit = 50 * 1024 * 1024;
const digest = bytes => createHash('sha256').update(bytes).digest('hex');

async function rclone(...args) {
  const { stdout } = await exec(binary, ['--config', config, ...args], {
    encoding: 'utf8', timeout: 45_000
  });
  return stdout;
}

// The app owns this single-remote rclone configuration.
async function settings() {
  const text = await fs.readFile(config, 'utf8').catch(error => {
    if (error.code === 'ENOENT') return '';
    throw error;
  });
  return {
    token: text.match(/^token\s*=\s*(.+)$/m)?.[1],
    drive_id: text.match(/^drive_id\s*=\s*(.+)$/m)?.[1]
  };
}

const accessScopes = 'Files.ReadWrite offline_access';
let pendingAuth;
let authProcess;

async function getDrive(token) {
  const response = await fetch('https://graph.microsoft.com/v1.0/me/drive?$select=id,driveType', {
    headers: { Authorization: `Bearer ${JSON.parse(token).access_token}` },
    signal: AbortSignal.timeout(20_000)
  });
  if (response.status === 401) return null;
  if (!response.ok) throw new Error(`No se pudo localizar OneDrive (HTTP ${response.status})`);
  return response.json();
}

async function saveConfig(token, drive) {
  if (!drive?.id || !drive.driveType) throw new Error('Microsoft no devolvió una unidad de OneDrive válida');
  const contents = [
    '[wordpoc]', 'type = onedrive', `access_scopes = ${accessScopes}`, 'disable_site_permission = true',
    `token = ${JSON.stringify(JSON.parse(token))}`, `drive_id = ${drive.id}`, `drive_type = ${drive.driveType}`, ''
  ].join('\n');
  const temporary = `${config}.${randomUUID()}.tmp`;
  try {
    await fs.writeFile(temporary, contents, { flag: 'wx', mode: 0o600 });
    await fs.rename(temporary, config);
  } finally {
    await fs.rm(temporary, { force: true });
  }
}

function requestToken(onUrl) {
  const options = Buffer.from(JSON.stringify({
    access_scopes: accessScopes, disable_site_permission: 'true'
  })).toString('base64').replace(/=+$/, '');
  return new Promise((resolve, reject) => {
    const child = spawn(binary, ['--config', config, 'authorize', 'onedrive', options, '--auth-no-open-browser'],
      { stdio: ['ignore', 'pipe', 'pipe'] });
    authProcess = child;
    let log = '';
    let output = '';
    let opened = false;
    child.stdout.on('data', data => { output += data.toString(); });
    child.stderr.on('data', data => {
      log += data.toString();
      const link = log.match(/http:\/\/127\.0\.0\.1:\d+\/auth\?state=[\w-]+/);
      if (link && !opened) {
        opened = true;
        onUrl(link[0]);
      }
    });
    child.once('error', reject);
    child.once('close', code => {
      authProcess = undefined;
      if (code !== 0) return reject(new Error('No se completó la autorización de OneDrive.'));
      try {
        const result = output.match(/Paste the following[^\n]*\n([^\n]+)/);
        const token = JSON.parse(Buffer.from(result[1].trim(), 'base64').toString()).token;
        if (!token) throw new Error('Token ausente');
        resolve(token);
      } catch {
        reject(new Error('OneDrive no devolvió una autorización válida.'));
      }
    });
  });
}

async function authorize(onUrl, onAuthorized) {
  if (pendingAuth) return pendingAuth;
  pendingAuth = (async () => {
    const account = await settings();
    if (account.token && account.drive_id) return;
    let token = account.token;
    let drive = token ? await getDrive(token) : null;
    if (!drive) {
      token = await requestToken(onUrl);
      onAuthorized();
      drive = await getDrive(token);
    }
    await saveConfig(token, drive);
  })().finally(() => { pendingAuth = undefined; });
  return pendingAuth;
}

let token;
let refreshing;

async function accessToken() {
  if (token && Date.parse(token.expiry) > Date.now() + 30_000) return token.access_token;
  if (!refreshing) {
    refreshing = (async () => {
      token = JSON.parse((await settings()).token);
      if (Date.parse(token.expiry) <= Date.now() + 30_000) {
        // Let rclone rotate and persist OAuth credentials, once per expiry.
        await rclone('about', 'wordpoc:', '--json');
        token = JSON.parse((await settings()).token);
      }
      return token.access_token;
    })().finally(() => { refreshing = undefined; });
  }
  return refreshing;
}

const conflict = 'El archivo local y OneDrive cambiaron. Sincronización pausada para conservar ambas versiones.';
const invalid = 'El archivo Office no es válido o supera los 50 MB de la POC';

async function graph(route, { headers, ...options } = {}) {
  const auth = await accessToken();
  const response = await fetch(`https://graph.microsoft.com/v1.0/me/drive/${route}`, {
    ...options, headers: { ...headers, Authorization: `Bearer ${auth}` },
    signal: AbortSignal.timeout(45_000)
  });
  if (response.status === 304) return null;
  if (!response.ok) {
    await response.body?.cancel();
    if (response.status === 401) token = undefined;
    if (response.status === 412) throw new Error(conflict);
    const error = new Error(`OneDrive respondió HTTP ${response.status}`);
    error.status = response.status;
    throw error;
  }
  return response.json();
}

async function stamp(file, csv = false) {
  const stat = await fs.stat(file, { bigint: true });
  if (!stat.isFile() || (!csv && stat.size < 4) || stat.size > fileLimit) throw new Error(invalid);
  return `${stat.dev}-${stat.ino}-${stat.ctimeNs}-${stat.mtimeNs}-${stat.size}`;
}

async function fileHash(source, output, requireZip = true) {
  const hash = createHash('sha256');
  let bytes = 0;
  const signature = Buffer.alloc(4);
  function record(chunk) {
    if (bytes < 4) signature.set(chunk.subarray(0, 4 - bytes), bytes);
    bytes += chunk.length;
    if (bytes > fileLimit) throw new Error(invalid);
    hash.update(chunk);
  }
  if (output) {
    await pipeline(source, async function* (chunks) {
      for await (const chunk of chunks) {
        record(chunk);
        yield chunk;
      }
    }, output);
  } else {
    for await (const chunk of createReadStream(source)) record(chunk);
  }
  if (requireZip && signature.readUInt32LE() !== 0x04034b50) throw new Error(invalid);
  return hash.digest('hex');
}

async function convertCsv(...args) {
  try {
    await exec('python3', ['-B', path.join(root, 'csv-workbook.py'), ...args], {
      env: { ...process.env, PYTHONPATH: path.join(root, '.runtime', 'python') },
      timeout: 60_000
    });
  } catch (error) {
    throw new Error(error.stderr?.trim().split('\n')[0] || 'No se pudo convertir el CSV.');
  }
}

class Mirror {
  constructor(local) {
    this.local = local;
    this.format = formatFor(local);
    if (!this.format) throw new Error('Formato de Office no compatible.');
    const key = digest(Buffer.from(local));
    this.stateFile = path.join(stateDir, 'links', `${key}.json`);
    const basename = path.basename(local).replace(/["*:<>?\\|\x00-\x1f]/g, '_');
    const name = this.format.workbook ? basename.replace(/\.csv$/i, '.xlsx') : basename;
    this.remote = `wordpoc:${this.format.name} local POC/${key}/${name}`;
  }

  restore(record) {
    this.remote = record.remote;
    this.hash = record.hash;
    this.remoteHash = record.remoteHash || record.hash;
    this.stamp = record.stamp;
    this.item = record.item;
  }

  async save(item, hash, version, remoteHash = hash) {
    this.validateRemoteFormat(item);
    const url = new URL(item.webUrl);
    if (url.protocol !== 'https:') throw new Error('URL de OneDrive no válida');
    // Never persist the temporary download URL.
    const record = {
      local: this.local, remote: this.remote, hash, stamp: version,
      ...(this.format.workbook && { remoteHash }),
      item: { id: item.id, eTag: item.eTag, webUrl: url.href }
    };
    const temp = `${this.stateFile}.${randomUUID()}.tmp`;
    try {
      await fs.writeFile(temp, JSON.stringify(record), { flag: 'wx', mode: 0o600 });
      await fs.rename(temp, this.stateFile);
      this.restore(record);
    } finally {
      await fs.rm(temp, { force: true });
    }
  }

  get route() {
    if (this.item) return 'items/' + encodeURIComponent(this.item.id);
    return 'root:/' + this.remote.slice('wordpoc:'.length).split('/').map(encodeURIComponent).join('/');
  }

  validateRemoteFormat(item) {
    if (item.name && path.extname(item.name).toLowerCase() !== path.extname(this.remote).toLowerCase()) {
      throw new Error('OneDrive cambió el formato del archivo. Se conserva la copia local.');
    }
  }

  async canResume() {
    return this.stamp === await stamp(this.local, this.format.workbook);
  }

  async open() {
    if (!this.hash) {
      try {
        this.restore(JSON.parse(await fs.readFile(this.stateFile, 'utf8')));
      } catch (error) {
        if (error.code !== 'ENOENT') throw error;
        const version = await stamp(this.local, this.format.workbook);
        await fs.mkdir(path.dirname(this.stateFile), { recursive: true, mode: 0o700 });
        const hash = await fileHash(this.local, undefined, !this.format.workbook);
        return this.upload(hash, version);
      }
    }
    return this.sync(true);
  }

  async upload(hash, version, existing) {
    const route = existing ? 'items/' + encodeURIComponent(existing.id) + '/content'
      : this.route + ':/content?@microsoft.graph.conflictBehavior=fail';
    const temporary = this.format.workbook ? path.join(stateDir, `.${randomUUID()}.xlsx`) : undefined;
    try {
      if (temporary) await convertCsv('encode', this.local, temporary);
      const remoteHash = temporary ? await fileHash(temporary) : hash;
      const body = await openAsBlob(temporary || this.local);
      await this.assertVersion(version);
      const item = await graph(route, {
        method: 'PUT', body, headers: {
          'Content-Type': this.format.workbook ? formatFor('workbook.xlsx').mime : this.format.mime,
          ...(existing && { 'If-Match': existing.eTag })
        }
      });
      await this.assertVersion(version);
      await this.save(item, hash, version, remoteHash);
    } catch (error) {
      // A first upload may have succeeded before the link was saved.
      if (existing || error.status !== 409) throw error;
      const item = await graph(this.route);
      await this.receive(item, hash, version);
    } finally {
      if (temporary) await fs.rm(temporary, { force: true });
    }
    return false;
  }

  async assertVersion(version) {
    if (await stamp(this.local, this.format.workbook) !== version) throw new Error('El archivo local cambió durante la sincronización.');
  }

  async receive(item, localHash, version, opening = false) {
    this.validateRemoteFormat(item);
    if (item.size < 4 || item.size > fileLimit) throw new Error(invalid);
    const link = item['@microsoft.graph.downloadUrl'];
    const response = link
      ? await fetch(link, { signal: AbortSignal.timeout(45_000) })
      : await fetch(`https://graph.microsoft.com/v1.0/me/drive/items/${encodeURIComponent(item.id)}/content`, {
        headers: { Authorization: `Bearer ${await accessToken()}` }, signal: AbortSignal.timeout(45_000)
      });
    if (!response.ok) {
      await response.body?.cancel();
      throw new Error(`Descarga de OneDrive fallida (HTTP ${response.status})`);
    }
    const temp = path.join(path.dirname(this.local), `.${randomUUID()}.${this.format.workbook ? 'xlsx' : this.format.extension}.tmp`);
    const exported = this.format.workbook ? temp + '.csv' : temp;
    try {
      const { mode } = await fs.stat(this.local);
      const remoteHash = await fileHash(response.body, createWriteStream(temp, { flags: 'wx', mode: mode & 0o777 }));
      if ((await fs.stat(temp)).size !== item.size) throw new Error('Descarga incompleta de OneDrive.');
      await this.assertVersion(version);
      if (opening && remoteHash === this.remoteHash && localHash !== this.hash) return this.upload(localHash, version, item);
      if (this.format.workbook && localHash === this.hash && remoteHash === this.remoteHash) {
        await this.save(item, localHash, version, remoteHash);
        return false;
      }
      if (this.format.workbook) {
        await fs.writeFile(exported, '', { flag: 'wx', mode: mode & 0o777 });
        await convertCsv('decode', temp, this.local, exported);
        await this.assertVersion(version);
      }
      const hash = this.format.workbook ? await fileHash(exported, undefined, false) : remoteHash;
      if (hash === localHash) {
        await this.save(item, hash, version, remoteHash);
        return false;
      }
      if (opening && hash === this.hash) return this.upload(localHash, version, item);
      if (localHash !== this.hash) throw new Error(conflict);
      await fs.rename(exported, this.local);
      await this.save(item, hash, await stamp(this.local, this.format.workbook), remoteHash);
      return true;
    } finally {
      await fs.rm(temp, { force: true });
      if (exported !== temp) await fs.rm(exported, { force: true });
    }
  }

  async sync(opening = false) {
    const version = await stamp(this.local, this.format.workbook);
    const unchanged = version === this.stamp;
    if (!unchanged && this.checkedVersion !== version) {
      this.checkedHash = await fileHash(this.local, undefined, !this.format.workbook);
      this.checkedVersion = version;
    }
    const localHash = unchanged ? this.hash : this.checkedHash;
    if (!opening && localHash !== this.hash) throw new Error('Cambio local detectado. Vuelve a abrir el archivo para sincronizar.');
    const item = await graph(this.route, {
      headers: this.item?.eTag ? { 'If-None-Match': this.item.eTag } : {}
    });
    if (item) return this.receive(item, localHash, version, opening);
    if (localHash !== this.hash) return this.upload(localHash, version, this.item);
    if (!unchanged) await this.save(this.item, localHash, version, this.remoteHash);
    return false;
  }
}

function stopAuthorization() { authProcess?.kill(); }

module.exports = { Mirror, authorize, stopAuthorization };
