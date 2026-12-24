// Servidor local de Conta: guarda el estado de la app en SQLite (DATOS\conta.sqlite).
// Solo escucha en 127.0.0.1 (ningún dato sale del equipo) y solo acepta peticiones de la propia app.
// Uso: node servidor\conta-servidor.js   (o doble clic en "Iniciar servidor Conta.bat")
'use strict';
const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');

const PUERTO = +process.env.CONTA_PUERTO || 8741;
const RAIZ = path.resolve(__dirname, '..');
const CARPETA = process.env.CONTA_DATOS ? path.resolve(process.env.CONTA_DATOS) : path.join(RAIZ, 'DATOS');
const APP = path.join(RAIZ, 'app');
const BD = path.join(CARPETA, 'conta.sqlite');
const COPIAS_MAX = 1; // una sola copia de seguridad: la nueva machaca a la anterior
// Orígenes desde los que se permite usar la API (además de la propia página servida por este servidor)
const ORIGENES = new Set([`http://127.0.0.1:${PUERTO}`, `http://localhost:${PUERTO}`, 'https://pablooliva78.github.io']);

const D365 = process.env.D365_OUT || 'G:\\Mi unidad\\LIBROS IVA D365';
const D365_OK = {
  raiz: [D365, /^D365_[A-Za-z0-9]{2,5}_(Repercutido|Soportado|Intrastat|Inventario|LineasCompra|LineasVenta)_\d{4}-\d{2}\.xlsx$/],
  sii: [path.join(D365, 'sii'), /^SII_[A-Za-z0-9]{2,12}_(Emitidas|Recibidas)_\d{4}-\d{2}\.csv$/],
  sumas: [path.join(D365, 'sumas'), /^D365_[A-Za-z0-9]{2,5}_SumasSaldos_\d{4}-\d{2}\.xlsx$/]
};

// PDF de las liquidaciones presentadas (carpeta IMPUESTOS EMPRESAS, una subcarpeta por año): solo lectura y solo los «MOD …» y los de Intrastat
const IMP = path.resolve(process.env.IMPUESTOS_DIR || 'C:\\Users\\PabloOliva\\OneDrive - Grupo Herogra\\IMPUESTOS EMPRESAS');
const IMP_PDF = /^(MOD\s|EXPORTACIONES UE|IMPORTACIONES UE)/i;
function impLista(anio) {
  const salida = [];
  const rec = (dir, rel, prof) => {
    let ents; try { ents = fs.readdirSync(dir, { withFileTypes: true }); } catch { return; }
    for (const e of ents) {
      if (e.isDirectory()) { if (prof < 3 && !/^(D365|NOMINAS)$/i.test(e.name)) rec(path.join(dir, e.name), rel + e.name + '/', prof + 1); }
      else if (/\.pdf$/i.test(e.name) && IMP_PDF.test(e.name)) { const st = fs.statSync(path.join(dir, e.name)); salida.push({ r: anio + '/' + rel + e.name, n: e.name, sz: st.size, mt: st.mtimeMs }); }
    }
  };
  rec(path.join(IMP, anio), '', 0);
  return salida;
}

// DUA de importación (carpeta DUAS, una subcarpeta por año y empresa): solo lectura y solo PDF, para que la app los lea sin soltarlos a mano
const DUAS = path.resolve(process.env.DUAS_DIR || 'C:\\Users\\PabloOliva\\OneDrive - Grupo Herogra\\DUAS');
function duasLista(anio) {
  const salida = [];
  const rec = (dir, rel, prof) => {
    let ents; try { ents = fs.readdirSync(dir, { withFileTypes: true }); } catch { return; }
    for (const e of ents) {
      if (e.isDirectory()) { if (prof < 4) rec(path.join(dir, e.name), rel + e.name + '/', prof + 1); }
      else if (/\.pdf$/i.test(e.name)) { const st = fs.statSync(path.join(dir, e.name)); salida.push({ r: anio + '/' + rel + e.name, n: e.name, sz: st.size, mt: st.mtimeMs }); }
    }
  };
  rec(path.join(DUAS, anio), '', 0);
  return salida;
}

fs.mkdirSync(CARPETA, { recursive: true });
const db = new DatabaseSync(BD);
db.exec(`
 PRAGMA journal_mode=DELETE; PRAGMA synchronous=FULL;
 CREATE TABLE IF NOT EXISTS meta(clave TEXT PRIMARY KEY, valor TEXT NOT NULL);
 CREATE TABLE IF NOT EXISTS empresas(id TEXT PRIMARY KEY, orden INTEGER NOT NULL, datos TEXT NOT NULL);
 CREATE TABLE IF NOT EXISTS libros(empresa TEXT NOT NULL, libro TEXT NOT NULL, datos TEXT NOT NULL, PRIMARY KEY(empresa, libro));
 CREATE TABLE IF NOT EXISTS copias(dia TEXT PRIMARY KEY, fecha TEXT NOT NULL, datos TEXT NOT NULL);
`);
const q = {
  meta: db.prepare('SELECT valor FROM meta WHERE clave=?'),
  setMeta: db.prepare('INSERT INTO meta(clave,valor) VALUES(?,?) ON CONFLICT(clave) DO UPDATE SET valor=excluded.valor'),
  empresas: db.prepare('SELECT id,orden,datos FROM empresas ORDER BY orden'),
  setEmp: db.prepare('INSERT INTO empresas(id,orden,datos) VALUES(?,?,?) ON CONFLICT(id) DO UPDATE SET orden=excluded.orden, datos=excluded.datos'),
  delEmp: db.prepare('DELETE FROM empresas WHERE id=?'),
  libros: db.prepare('SELECT empresa,libro,datos FROM libros'),
  setLib: db.prepare('INSERT INTO libros(empresa,libro,datos) VALUES(?,?,?) ON CONFLICT(empresa,libro) DO UPDATE SET datos=excluded.datos'),
  delLib: db.prepare('DELETE FROM libros WHERE empresa=? AND libro=?'),
  copia: db.prepare('INSERT INTO copias(dia,fecha,datos) VALUES(?,?,?) ON CONFLICT(dia) DO UPDATE SET fecha=excluded.fecha, datos=excluded.datos'),
  podaCopias: db.prepare('DELETE FROM copias WHERE dia NOT IN (SELECT dia FROM copias ORDER BY dia DESC LIMIT ?)')
};
const meta = c => { const r = q.meta.get(c); return r ? r.valor : null; };
// Cache en memoria de los libros (texto JSON tal cual esta en la base): leer 100 MB de la base en Drive tarda decenas de segundos, asi solo se hace una vez
let CL = null;
function cargaCache() { const m = new Map(); for (const r of q.libros.all()) m.set(r.empresa + '\u0000' + r.libro, r.datos); CL = m; }
function cset(k, t) { if (CL) { if (t === null) CL.delete(k); else CL.set(k, t); } }
function leerTxt() {
  const stamp = meta('actualizado');
  if (!stamp) return '{\"actualizado\":null,\"datos\":null}';
  if (!CL) cargaCache();
  const por = new Map();
  for (const [k, t] of CL) { const i = k.indexOf('\u0000'), e = k.slice(0, i), l = k.slice(i + 1); let a = por.get(e); if (!a) por.set(e, a = []); a.push(JSON.stringify(l) + ':' + t); }
  const libs = [...por].map(([e, a]) => JSON.stringify(e) + ':{' + a.join(',') + '}').join(',');
  return '{\"actualizado\":' + JSON.stringify(stamp) + ',\"datos\":{\"ajustes\":' + (meta('ajustes') || '{}') + ',\"libs\":{' + libs + '},\"emp\":[' + q.empresas.all().map(r => r.datos).join(',') + '],\"empa\":' + JSON.stringify(meta('empa') || '') + '}}';
}

// Lee el estado completo con la misma forma que guarda la app: {ajustes, libs:{empresa:{libro:filas}}, emp:[...], empa}
function leer() {
  const stamp = meta('actualizado');
  if (!stamp) return { actualizado: null, datos: null };
  const libs = {};
  for (const r of q.libros.all()) (libs[r.empresa] ??= {})[r.libro] = JSON.parse(r.datos);
  return {
    actualizado: stamp,
    datos: { ajustes: JSON.parse(meta('ajustes') || '{}'), libs, emp: q.empresas.all().map(r => JSON.parse(r.datos)), empa: meta('empa') || '' }
  };
}

// Guarda el estado: solo escribe las filas que han cambiado y guarda una copia diaria completa
function guardar(texto, stamp) {
  const d = JSON.parse(texto);
  if (!d || typeof d !== 'object' || !Array.isArray(d.emp)) throw new Error('Estado no válido');
  if (d.parcial) return guardarParcial(d, stamp);
  db.exec('BEGIN IMMEDIATE');
  try {
    // copia del día ANTES de cambiar nada, para poder volver atrás
    const dia = new Date().toISOString().slice(0, 10);
    const previo = leer();
    if (previo.datos && !db.prepare('SELECT 1 FROM copias WHERE dia=?').get(dia)) { q.copia.run(dia, new Date().toISOString(), JSON.stringify(previo.datos)); q.podaCopias.run(COPIAS_MAX); }
    q.setMeta.run('ajustes', JSON.stringify(d.ajustes || {}));
    q.setMeta.run('empa', String(d.empa || ''));
    const idsEmp = new Set();
    d.emp.forEach((e, i) => { const id = String((e && e.id) ?? '#' + i); idsEmp.add(id); const t = JSON.stringify(e); const a = db.prepare('SELECT datos,orden FROM empresas WHERE id=?').get(id); if (!a || a.datos !== t || a.orden !== i) q.setEmp.run(id, i, t); });
    for (const r of q.empresas.all()) if (!idsEmp.has(r.id)) q.delEmp.run(r.id);
    const actuales = new Map(q.libros.all().map(r => [r.empresa + '\u0000' + r.libro, r.datos]));
    const vistos = new Set();
    for (const [emp, libros] of Object.entries(d.libs || {})) for (const [lib, filas] of Object.entries(libros || {})) {
      const k = emp + '\u0000' + lib; vistos.add(k); const t = JSON.stringify(filas);
      if (actuales.get(k) !== t) { q.setLib.run(emp, lib, t); cset(k, t); }
    }
    for (const k of actuales.keys()) if (!vistos.has(k)) { const [e, l] = k.split('\u0000'); q.delLib.run(e, l); cset(k, null); }
    q.setMeta.run('actualizado', stamp);
    db.exec('COMMIT');
  } catch (e) { db.exec('ROLLBACK'); CL = null; throw e; }
}

// Guardado parcial: la app solo envia los libros que han cambiado (como texto JSON ya hecho) y la lista de los que se mantienen.
// No relee ni compara los libros que no han cambiado, asi que cuesta lo mismo aunque la base pese cientos de MB.
function guardarParcial(d, stamp) {
  db.exec('BEGIN IMMEDIATE');
  try {
    const dia = new Date().toISOString().slice(0, 10);
    if (!db.prepare('SELECT 1 FROM copias WHERE dia=?').get(dia)) {
      const previo = leer();
      if (previo.datos) { q.copia.run(dia, new Date().toISOString(), JSON.stringify(previo.datos)); q.podaCopias.run(COPIAS_MAX); }
    }
    q.setMeta.run('ajustes', JSON.stringify(d.ajustes || {}));
    q.setMeta.run('empa', String(d.empa || ''));
    const idsEmp = new Set();
    d.emp.forEach((e, i) => { const id = String((e && e.id) ?? '#' + i); idsEmp.add(id); const t = JSON.stringify(e); const a = db.prepare('SELECT datos,orden FROM empresas WHERE id=?').get(id); if (!a || a.datos !== t || a.orden !== i) q.setEmp.run(id, i, t); });
    for (const r of q.empresas.all()) if (!idsEmp.has(r.id)) q.delEmp.run(r.id);
    for (const [emp, libros] of Object.entries(d.libs || {})) for (const [lib, texto] of Object.entries(libros || {})) {
      if (typeof texto !== 'string' || !/^[\[{]/.test(texto)) throw new Error('Libro no válido');
      q.setLib.run(emp, lib, texto); cset(emp + '\u0000' + lib, texto);
    }
    const mant = d.mant || {};
    for (const r of db.prepare('SELECT empresa,libro FROM libros').all()) if (!(mant[r.empresa] || []).includes(r.libro)) { q.delLib.run(r.empresa, r.libro); cset(r.empresa + '\u0000' + r.libro, null); }
    q.setMeta.run('actualizado', stamp);
    db.exec('COMMIT');
  } catch (e) { db.exec('ROLLBACK'); CL = null; throw e; }
}

const MIME = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.mjs': 'text/javascript; charset=utf-8', '.pdf': 'application/pdf', '.css': 'text/css; charset=utf-8', '.json': 'application/json', '.png': 'image/png', '.svg': 'image/svg+xml', '.ico': 'image/x-icon', '.woff2': 'font/woff2', '.woff': 'font/woff', '.ttf': 'font/ttf' };
const hostOk = h => h === `127.0.0.1:${PUERTO}` || h === `localhost:${PUERTO}`;

http.createServer((req, res) => {
  const fin = (c, cuerpo, tipo = 'application/json') => { res.writeHead(c, { 'Content-Type': tipo, 'Cache-Control': 'no-store' }); res.end(cuerpo); };
  try {
    if (!hostOk(req.headers.host || '')) return fin(403, '{"error":"host"}');  // contra DNS rebinding
    const origen = req.headers.origin;
    if (origen) {
      if (!ORIGENES.has(origen)) return fin(403, '{"error":"origen"}');
      res.setHeader('Access-Control-Allow-Origin', origen);
      res.setHeader('Vary', 'Origin');
      res.setHeader('Access-Control-Allow-Methods', 'GET,PUT,OPTIONS');
      res.setHeader('Access-Control-Allow-Headers', 'Content-Type,X-Stamp');
      res.setHeader('Access-Control-Allow-Private-Network', 'true');
    }
    if (req.method === 'OPTIONS') return fin(204, '');
    const url = new URL(req.url, 'http://x');
    if (url.pathname === '/api/ping') return fin(200, JSON.stringify({ ok: true, app: 'conta-sqlite', bd: BD, parcial: 1 }));
    if (url.pathname === '/api/estado' && req.method === 'GET') return fin(200, leerTxt());
    if (url.pathname === '/api/estado' && req.method === 'PUT') {
      const trozos = []; let n = 0;
      req.on('data', c => { n += c.length; if (n > 400e6) { req.destroy(); } else trozos.push(c); });
      req.on('end', () => { try { const stamp = String(req.headers['x-stamp'] || new Date().toISOString()); guardar(Buffer.concat(trozos).toString('utf8'), stamp); fin(200, JSON.stringify({ ok: true, actualizado: stamp })); } catch (e) { fin(400, JSON.stringify({ error: e.message })); } });
      return;
    }
    if (req.method !== 'GET') return fin(405, '{"error":"método"}');
    // ficheros que descargan las tareas de D365 y del SII (solo lectura, solo con los nombres de esas descargas): la app los lista y los lee sin soltarlos a mano
    if (url.pathname === '/api/d365/lista') {
      const salida = [];
      for (const [d, [dir, re]] of Object.entries(D365_OK)) { try { for (const n of fs.readdirSync(dir)) if (re.test(n)) { const st = fs.statSync(path.join(dir, n)); salida.push({ d, n, mt: st.mtimeMs, sz: st.size }); } } catch { /* carpeta sin crear */ } }
      return fin(200, JSON.stringify(salida));
    }
    if (url.pathname === '/api/imp/anios') {
      let a = []; try { a = fs.readdirSync(IMP, { withFileTypes: true }).filter(e => e.isDirectory() && /^\d{4}$/.test(e.name)).map(e => +e.name).sort(); } catch { /* carpeta no disponible */ }
      return fin(200, JSON.stringify(a));
    }
    if (url.pathname === '/api/imp/lista') {
      const anio = url.searchParams.get('anio') || '';
      if (!/^\d{4}$/.test(anio)) return fin(400, '{"error":"año"}');
      return fin(200, JSON.stringify(impLista(anio)));
    }
    if (url.pathname === '/api/imp/fichero') {
      const f = path.resolve(IMP, url.searchParams.get('r') || '');
      if (!f.startsWith(IMP + path.sep) || !/\.pdf$/i.test(f) || !IMP_PDF.test(path.basename(f)) || !fs.existsSync(f)) return fin(404, '{"error":"no existe"}');
      return fin(200, fs.readFileSync(f), 'application/pdf');
    }
    if (url.pathname === '/api/dua/lista') {
      const anio = url.searchParams.get('anio') || '';
      if (!/^\d{4}$/.test(anio)) return fin(400, '{"error":"año"}');
      return fin(200, JSON.stringify(duasLista(anio)));
    }
    if (url.pathname === '/api/dua/fichero') {
      const f = path.resolve(DUAS, url.searchParams.get('r') || '');
      if (!f.startsWith(DUAS + path.sep) || !/\.pdf$/i.test(f) || !fs.existsSync(f)) return fin(404, '{"error":"no existe"}');
      return fin(200, fs.readFileSync(f), 'application/pdf');
    }
    if (url.pathname === '/api/d365/fichero') {
      const c = D365_OK[url.searchParams.get('d') || ''], n = url.searchParams.get('n') || '';
      if (!c || !c[1].test(n) || !fs.existsSync(path.join(c[0], n))) return fin(404, '{"error":"no existe"}');
      return fin(200, fs.readFileSync(path.join(c[0], n)), 'application/octet-stream');
    }
    // la propia app, para abrirla en http://127.0.0.1:8741/
    let p = decodeURIComponent(url.pathname); if (p === '/') p = '/index.html';
    const f = path.resolve(APP, '.' + p);
    if (!f.startsWith(APP + path.sep) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) return fin(404, 'No encontrado', 'text/plain; charset=utf-8');
    fin(200, fs.readFileSync(f), MIME[path.extname(f).toLowerCase()] || 'application/octet-stream');
  } catch (e) { fin(500, JSON.stringify({ error: e.message })); }
}).listen(PUERTO, '127.0.0.1', () => { console.log(`Conta: servidor en http://127.0.0.1:${PUERTO}  ·  base de datos: ${BD}`); setTimeout(() => { try { cargaCache(); } catch (e) { _log('precarga: ' + e.message); } }, 200); });

// El servidor no debe caerse por un error suelto: se anota en DATOS\servidor.log y sigue funcionando
const _log = (m) => { try { fs.appendFileSync(path.join(path.dirname(BD), 'servidor.log'), new Date().toISOString() + ' ' + m + '\n'); } catch (_) {} };
process.on('uncaughtException', (e) => _log('error no controlado: ' + (e && e.stack || e)));
process.on('unhandledRejection', (e) => _log('promesa rechazada: ' + (e && e.stack || e)));
_log('arranque pid ' + process.pid);
