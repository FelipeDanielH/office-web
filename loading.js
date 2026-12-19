const { WebContentsView } = require('electron');
const path = require('node:path');

async function editorReady(contents, format) {
  const host = format.name.toLowerCase();
  const frame = contents.mainFrame.framesInSubtree.find(f =>
    f.url.startsWith(`https://${host}-edit.officeapps.live.com/`) ||
    f.url.startsWith(`https://${host}.officeapps.live.com/`)
  );
  if (!frame) return false;
  return frame.executeJavaScript(
    `Boolean(document.querySelector(${JSON.stringify(format.editorSurface)}) && document.querySelector('[role=tab]'))`
  ).catch(() => false);
}

async function driveReady(contents) {
  const frame = contents.mainFrame;
  if (!frame.url.startsWith('https://onedrive.live.com/')) return false;
  return frame.executeJavaScript(
    `Boolean(document.querySelector('main, [role=main]') && document.querySelector('nav, [role=navigation]'))`
  ).catch(() => false);
}

async function serviceReady(contents, service) {
  const frame = contents.mainFrame;
  if (!frame.url.startsWith(service.homeUrl)) return false;
  return frame.executeJavaScript(
    `Array.from(document.querySelectorAll('button, [role=button], a[href]')).some(control =>
      control.getClientRects().length > 0 &&
      /en blanco|nuevo|nueva|crear|new|blank|create/i.test((control.getAttribute('aria-label') || '') + ' ' + (control.innerText || ''))
    )`
  ).catch(() => false);
}

async function loginRequired(contents) {
  const frame = contents.mainFrame.framesInSubtree.find(f =>
    /^https:\/\/(login\.live\.com|login\.microsoftonline\.com)\//.test(f.url)
  );
  if (!frame) return false;
  return frame.executeJavaScript(
    `Array.from(document.querySelectorAll('input:not([type=hidden]), button, [role=button]')).some(control => control.getClientRects().length > 0)`
  ).catch(() => false);
}

class LoadingScreen {
  constructor(format, isReady = editorReady) {
    this.format = format;
    this.isReady = isReady;
  }

  show(window) {
    if (window.isDestroyed() || this.owner === window) return;
    this.detach();
    if (!this.view) {
      const view = new WebContentsView({ webPreferences: { sandbox: true, nodeIntegration: false, contextIsolation: true } });
      this.view = view;
      view.setBackgroundColor('#f5f8fd');
      view.webContents.loadFile(path.join(__dirname, 'loading.html'), { hash: this.format.theme || this.format.extension }).catch(() => {
        if (this.view === view) this.hide();
      });
    }
    this.owner = window;
    this.resize = () => {
      const { width, height } = window.getContentBounds();
      this.view.setBounds({ x: 0, y: 0, width, height });
    };
    this.closed = () => this.hide();
    window.contentView.addChildView(this.view);
    window.on('resize', this.resize);
    window.once('closed', this.closed);
    this.resize();
  }

  detach() {
    if (!this.owner) return;
    const window = this.owner;
    window.removeListener('resize', this.resize);
    window.removeListener('closed', this.closed);
    if (!window.isDestroyed()) window.contentView.removeChildView(this.view);
    this.owner = undefined;
  }

  watch() {
    if (this.timer || !this.view) return;
    const started = Date.now();
    let checking = false;
    this.timer = setInterval(async () => {
      if (Date.now() - started > 30_000) return this.hide();
      if (checking || !this.owner || this.owner.isDestroyed()) return;
      checking = true;
      const owner = this.owner;
      const view = this.view;
      try {
        const visible = await this.isReady(owner.webContents, this.format) || await loginRequired(owner.webContents);
        if (visible && this.owner === owner && this.view === view) this.hide();
      } catch {
        // Frames can disappear during a Microsoft redirect.
      } finally {
        checking = false;
      }
    }, 500);
  }

  hide() {
    clearInterval(this.timer);
    this.timer = undefined;
    const window = this.owner;
    this.detach();
    if (this.view && !this.view.webContents.isDestroyed()) this.view.webContents.close();
    this.view = undefined;
    if (window && !window.isDestroyed() && window.isFocused()) window.webContents.focus();
  }
}

module.exports = { LoadingScreen, editorReady, driveReady, serviceReady };
