const { app, BrowserWindow, Menu } = require('electron');
const path = require('path');
function crear() {
  Menu.setApplicationMenu(null);
  const w = new BrowserWindow({ width: 1400, height: 850, title: 'Conta', backgroundColor: '#ffffff', autoHideMenuBar: true });
  w.loadFile(path.join(__dirname, 'app', 'index.html'));
}
app.whenReady().then(crear);
app.on('window-all-closed', () => app.quit());
