// Aviso al terminar una tarea automática: globo de Windows (se ve aunque no haya nadie mirando la consola) + resumen guardado en resultados.json.
// Uso: const { avisar } = require('./aviso'); avisar('Libros IVA D365', { ok: true, texto: '14 libros descargados' });
const fs = require('fs');
const path = require('path');
const { spawn } = require('child_process');
const RUTA = path.join(__dirname, 'resultados.json');

function guardar(tarea, r) {
  let todo = {};
  try { todo = JSON.parse(fs.readFileSync(RUTA, 'utf8')); } catch { /* primera vez */ }
  todo[tarea] = { fecha: new Date().toISOString(), ok: !!r.ok, texto: r.texto || '' };
  try { fs.writeFileSync(RUTA, JSON.stringify(todo, null, 1)); } catch { /* sin permiso: no pasa nada */ }
}

function globo(titulo, texto, error) {
  const esc = (s) => String(s).replace(/'/g, "''").replace(/[\r\n]+/g, ' ').slice(0, 250);
  const ps = `Add-Type -AssemblyName System.Windows.Forms; Add-Type -AssemblyName System.Drawing;
$n = New-Object System.Windows.Forms.NotifyIcon; $n.Icon = [System.Drawing.SystemIcons]::${error ? 'Warning' : 'Information'}; $n.Visible = $true;
$n.BalloonTipTitle = '${esc(titulo)}'; $n.BalloonTipText = '${esc(texto)}'; $n.BalloonTipIcon = '${error ? 'Warning' : 'Info'}'; $n.ShowBalloonTip(20000);
Start-Sleep -Seconds 22; $n.Dispose()`;
  try { spawn('powershell.exe', ['-NoProfile', '-WindowStyle', 'Hidden', '-Command', ps], { detached: true, stdio: 'ignore', windowsHide: true }).unref(); } catch { /* sin aviso visual */ }
}

function avisar(tarea, r) {
  guardar(tarea, r);
  globo(r.ok ? `${tarea}: terminado` : `${tarea}: REVISAR`, r.texto || (r.ok ? 'Sin errores' : 'Hubo errores, mira registro.log'), !r.ok);
}
module.exports = { avisar };
