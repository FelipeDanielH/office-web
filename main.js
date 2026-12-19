const { app, BrowserWindow, Menu, dialog } = require('electron');
const path = require('node:path');
const fs = require('node:fs/promises');
const { authorize, stopAuthorization } = require('./mirror');
const { request, openDocument, stopWorker } = require('./sync-service');
const { LoadingScreen, driveReady, serviceReady } = require('./loading');
const { formats, services, formatFor, officeFile } = require('./office-formats');
const { stateDir } = require('./paths');

app.setName('Office local POC');
app.setPath('userData', path.join(stateDir, 'electron'));
const windows = new Map();
const serviceWindows = new Map();
let homeWindow;
const preferences = { partition: 'persist:wordpoc', sandbox: true, contextIsolation: true, nodeIntegration: false };

async function openFile(file) {
  const local = await fs.realpath(file);
  const format = formatFor(local);
  if (!format) throw new Error('Formato de Office no compatible.');
  if (windows.has(local)) return windows.get(local).focus();
  const name = path.basename(local);
  const win = new BrowserWindow({ width: 1320, height: 900, title: name, backgroundColor: '#f5f8fd', webPreferences: preferences });
  const loading = new LoadingScreen(format);
  let active = win;
  const related = new Set();
  windows.set(local, win);
  let currentStatus = `${format.name} local POC`;
  let timer;
  let ready = false;
  // Give the cached document URL and its navigation a head start.
  const loadingTimer = setTimeout(() => {
    loading.show(active);
    if (ready) loading.watch();
  }, 80);

  function status(message) {
    if (message === currentStatus) return;
    currentStatus = message;
    if (!active.isDestroyed()) active.setTitle(`${name} · ${message}`);
  }

  async function update(action) {
    if (!ready) return;
    const result = await request(action, local);
    if (result.syncError) status(`Error de sincronización · ${result.syncError}`);
    else if (result.lastSaved) status(`${format.extension.toUpperCase()} local actualizado ${result.lastSaved}`);
    else status(`Sincronizado con el ${format.extension.toUpperCase()} local`);
  }

  function destroyRelated() {
    for (const target of related) if (!target.isDestroyed()) target.destroy();
  }

  function track(target) {
    related.add(target);
    target.syncNow = () => update('sync');
    target.on('page-title-updated', event => event.preventDefault());
    target.on('closed', () => {
      related.delete(target);
      if (target === active) destroyRelated();
      if (!related.size) {
        clearInterval(timer);
        clearTimeout(loadingTimer);
        windows.delete(local);
      }
    });
  }

  track(win);
  win.webContents.setWindowOpenHandler(() => ({ action: 'allow', overrideBrowserWindowOptions: {
    width: 1320, height: 900, webPreferences: preferences
  } }));
  win.webContents.on('did-create-window', child => {
    if (!ready || active !== win) return;
    track(child);
    active = child;
    windows.set(local, child);
    child.setTitle(`${name} · ${currentStatus}`);
    if (loading.view) loading.show(child);
    win.hide();
    child.show();
    child.focus();
    console.log(`EDITOR ${name}: ventana ${format.name} vinculada`);
  });

  try {
    status('Conectando con Microsoft…');
    await authorize(url => {
      clearTimeout(loadingTimer);
      loading.hide();
      status('Inicia sesión en Microsoft y autoriza OneDrive');
      if (!win.isDestroyed()) win.loadURL(url).catch(() => {});
    }, () => loading.show(win));
    if (win.isDestroyed()) return;
    status('Sincronizando el archivo con OneDrive…');
    const { url } = await openDocument(local);
    if (win.isDestroyed()) return;
    if (new URL(url).protocol !== 'https:') throw new Error('URL de OneDrive no válida');
    ready = true;
    timer = setInterval(() => update('status').catch(error => status(error.message)), 5000);
    status(`Abriendo ${format.name} web…`);
    loading.watch();
    try {
      await win.loadURL(url);
    } catch (error) {
      if (error.code !== 'ERR_ABORTED' && active === win) throw error;
    }
  } catch (error) {
    clearTimeout(loadingTimer);
    loading.hide();
    console.error(`OPEN ERROR ${name}: ${error.message.split('\n')[0]}`);
    if (!active.isDestroyed()) {
      status('No se pudo abrir el documento');
      await dialog.showMessageBox(active, { type: 'error', message: `No se pudo abrir el archivo en ${format.name} web`, detail: error.message.split('\n')[0] });
    }
    destroyRelated();
  }
}

async function chooseFile() {
  const result = await dialog.showOpenDialog({ properties: ['openFile'], filters: [{ name: 'Microsoft Office', extensions: Object.keys(formats) }] });
  if (!result.canceled) await openFile(result.filePaths[0]);
}

async function openService(id) {
  if (!Object.hasOwn(services, id)) throw new Error('Servicio de Office no disponible.');
  const service = services[id];
  const existing = serviceWindows.get(id);
  if (existing) {
    existing.show();
    existing.focus();
    return;
  }
  const win = new BrowserWindow({ width: 1320, height: 900, title: service.name, backgroundColor: '#f5f8fd', webPreferences: preferences });
  serviceWindows.set(id, win);
  const loading = new LoadingScreen(service, id === 'onedrive' ? driveReady : serviceReady);
  const timer = setTimeout(() => {
    loading.show(win);
    loading.watch();
  }, 80);
  win.once('closed', () => {
    clearTimeout(timer);
    serviceWindows.delete(id);
  });
  win.webContents.setWindowOpenHandler(() => ({ action: 'allow', overrideBrowserWindowOptions: {
    width: 1320, height: 900, webPreferences: preferences
  } }));
  win.setMenu(Menu.buildFromTemplate([
    { label: 'Archivo', submenu: [
      { label: 'Inicio de Office', click: () => openHome().catch(handleError) },
      { role: 'close', label: 'Cerrar' }
    ] },
    { role: 'editMenu' }, { role: 'viewMenu' }
  ]));
  try {
    await win.loadURL(service.homeUrl);
  } catch (error) {
    if (error.code === 'ERR_ABORTED' || win.isDestroyed()) return;
    clearTimeout(timer);
    loading.hide();
    await dialog.showMessageBox(win, { type: 'error', message: `No se pudo abrir ${service.name}`, detail: error.message.split('\n')[0] });
    if (!win.isDestroyed()) win.close();
  }
}

async function openHome() {
  if (homeWindow) {
    homeWindow.show();
    homeWindow.focus();
    return;
  }
  const win = new BrowserWindow({
    width: 1320, height: 900, minWidth: 400, minHeight: 480,
    title: 'Office web', backgroundColor: '#eff3fa', webPreferences: preferences
  });
  homeWindow = win;
  win.once('closed', () => { homeWindow = undefined; });
  win.setMenu(null);

  function followLink(url) {
    if (url === 'https://office.invalid/open-file') {
      chooseFile().catch(handleError);
      return;
    }
    const service = Object.keys(services).find(id => services[id].homeUrl === url);
    if (service) openService(service).catch(handleError);
  }

  win.webContents.on('will-navigate', (event, url) => {
    event.preventDefault();
    followLink(url);
  });
  win.webContents.setWindowOpenHandler(({ url }) => {
    followLink(url);
    return { action: 'deny' };
  });
  await win.loadFile(path.join(__dirname, 'home.html'));
}

function handleError(error) {
  console.error(error.message.split('\n')[0]);
  dialog.showErrorBox('Office local POC', error.message.split('\n')[0]);
}

async function launch(argv) {
  const file = officeFile(argv.slice(1));
  if (file) return openFile(file);
  if (argv.includes('--onedrive')) return openService('onedrive');
  const service = argv.find(arg => arg.startsWith('--service='));
  if (service) return openService(service.slice('--service='.length));
  return openHome();
}

if (!app.requestSingleInstanceLock()) app.quit();
else {
  app.on('second-instance', (_, argv) => {
    launch(argv).catch(handleError);
  });
  app.whenReady().then(async () => {
    Menu.setApplicationMenu(Menu.buildFromTemplate([
      { label: 'Archivo', submenu: [
        { label: 'Abrir archivo…', accelerator: 'Ctrl+O', click: () => chooseFile().catch(handleError) },
        { label: 'Inicio de Office', click: () => openHome().catch(handleError) },
        { label: 'Abrir OneDrive', click: () => openService('onedrive').catch(handleError) },
        { label: 'Sincronizar ahora', click: (_, win) => win?.syncNow?.().catch(handleError) },
        { role: 'close', label: 'Cerrar' },
        { label: 'Salir y detener sincronización', click: async () => {
          try {
            await Promise.all([...windows.values()].map(win => win.syncNow()));
            await stopWorker();
            app.quit();
          } catch (error) { handleError(error); }
        } }
      ] },
      { role: 'editMenu' }, { role: 'viewMenu' }
    ]));
    await launch(process.argv);
    if (!windows.size && !serviceWindows.size && !homeWindow) app.quit();
  }).catch(handleError);
  app.on('before-quit', stopAuthorization);
  app.on('window-all-closed', () => app.quit());
}
