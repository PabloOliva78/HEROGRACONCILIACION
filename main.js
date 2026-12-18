const { app, BrowserWindow, Menu, ipcMain, dialog } = require('electron');
const path = require('path');
const fs = require('fs');

// Copia de seguridad: UN solo archivo (conta-copia-seguridad.json) que se sustituye cada vez.
// Carpeta por defecto: Documentos\Conta. Se puede elegir otra desde Ajustes.
const cfgFile = () => path.join(app.getPath('userData'), 'conta-config.json');
const leerCfg = () => { try { return JSON.parse(fs.readFileSync(cfgFile(), 'utf8')); } catch (_) { return {}; } };
const carpeta = () => leerCfg().carpeta || path.join(app.getPath('documents'), 'Conta');
const archivo = () => path.join(carpeta(), 'conta-copia-seguridad.json');
ipcMain.handle('conta:ruta', () => archivo());
ipcMain.handle('conta:guardar', (_e, texto) => {
  fs.mkdirSync(carpeta(), { recursive: true });
  const tmp = archivo() + '.tmp';
  fs.writeFileSync(tmp, String(texto), 'utf8');
  fs.renameSync(tmp, archivo()); // sustituye a la anterior
  return { ruta: archivo() };
});
ipcMain.handle('conta:elegir', async (e) => {
  const r = await dialog.showOpenDialog(BrowserWindow.fromWebContents(e.sender), { title: 'Carpeta de la copia de seguridad', defaultPath: carpeta(), properties: ['openDirectory', 'createDirectory'] });
  if (r.canceled || !r.filePaths[0]) return null;
  fs.writeFileSync(cfgFile(), JSON.stringify({ ...leerCfg(), carpeta: r.filePaths[0] }), 'utf8');
  return archivo();
});

// Si el servidor local de Conta (SQLite en DATOS) está encendido, la app se abre desde él y guarda también allí
const http = require('http');
const servidorActivo = () => new Promise(ok => {
  const r = http.get('http://127.0.0.1:8741/api/ping', { timeout: 800 }, res => { let t = ''; res.on('data', d => t += d); res.on('end', () => { try { ok(res.statusCode === 200 && JSON.parse(t).app === 'conta-sqlite'); } catch (_) { ok(false); } }); });
  r.on('error', () => ok(false)); r.on('timeout', () => { r.destroy(); ok(false); });
});

async function crear() {
  Menu.setApplicationMenu(null);
  const w = new BrowserWindow({
    width: 1400, height: 850, title: 'Conta', backgroundColor: '#ffffff', autoHideMenuBar: true,
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false }
  });
  if (await servidorActivo()) w.loadURL('http://127.0.0.1:8741/');
  else w.loadFile(path.join(__dirname, 'app', 'index.html'));
}
app.whenReady().then(crear);
app.on('window-all-closed', () => app.quit());
