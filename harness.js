// Run as an Electron entry point, with the normal app closed.
const { app } = require('electron');
const { editorReady } = require('./loading');
const { formatFor, officeFile } = require('./office-formats');
const elapsed = () => Math.round(process.uptime() * 1000);
const file = officeFile(process.argv.slice(2));

app.once('browser-window-created', (_, win) => {
  const contents = win.webContents;
  let closing;
  let checking = false;
  const timer = setInterval(async () => {
    if (elapsed() > 60_000) {
      clearInterval(timer);
      console.error('No se detectaron los controles de edición en 60 s.');
      process.exitCode = 1;
      win.close();
      return;
    }
    if (checking || win.isDestroyed()) return;
    checking = true;
    const ready = await editorReady(contents, formatFor(file)).catch(() => false);
    checking = false;
    if (!ready || win.isDestroyed()) return;
    clearInterval(timer);
    console.log('Controles de edición detectados (ms)', elapsed());
    closing = elapsed();
    win.close();
  }, 500);
  win.on('closed', () => {
    clearInterval(timer);
    if (closing) console.log('Cierre de ventana (ms)', elapsed() - closing);
  });
});

if (file) require('./main');
else {
  console.error('Indica un DOCX, XLSX o PPTX de prueba.');
  app.quit();
}
