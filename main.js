const { app, BrowserWindow, Menu, ipcMain } = require('electron');
const path = require('path');
const fs = require('fs');

// Copia de seguridad: UN solo archivo que se sustituye cada vez (Documentos\Conta\copia-seguridad.json)
const carpeta = () => path.join(app.getPath('documents'), 'Conta');
const archivo = () => path.join(carpeta(), 'copia-seguridad.json');
ipcMain.handle('conta:ruta', () => archivo());
ipcMain.handle('conta:guardar', (_e, texto) => {
  fs.mkdirSync(carpeta(), { recursive: true });
  const tmp = archivo() + '.tmp';
  fs.writeFileSync(tmp, String(texto), 'utf8');
  fs.renameSync(tmp, archivo()); // sustituye a la anterior
  return { ruta: archivo() };
});
ipcMain.handle('conta:leer', () => (fs.existsSync(archivo()) ? fs.readFileSync(archivo(), 'utf8') : null));

function crear() {
  Menu.setApplicationMenu(null);
  const w = new BrowserWindow({
    width: 1400, height: 850, title: 'Conta', backgroundColor: '#ffffff', autoHideMenuBar: true,
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false }
  });
  w.loadFile(path.join(__dirname, 'app', 'index.html'));
}
app.whenReady().then(crear);
app.on('window-all-closed', () => app.quit());
