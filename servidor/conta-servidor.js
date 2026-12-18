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
const COPIAS_MAX = 30;
// Orígenes desde los que se permite usar la API (además de la propia página servida por este servidor)
const ORIGENES = new Set([`http://127.0.0.1:${PUERTO}`, `http://localhost:${PUERTO}`, 'https://pablooliva78.github.io']);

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
      if (actuales.get(k) !== t) q.setLib.run(emp, lib, t);
    }
    for (const k of actuales.keys()) if (!vistos.has(k)) { const [e, l] = k.split('\u0000'); q.delLib.run(e, l); }
    q.setMeta.run('actualizado', stamp);
    db.exec('COMMIT');
  } catch (e) { db.exec('ROLLBACK'); throw e; }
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
    if (url.pathname === '/api/ping') return fin(200, JSON.stringify({ ok: true, app: 'conta-sqlite', bd: BD }));
    if (url.pathname === '/api/estado' && req.method === 'GET') return fin(200, JSON.stringify(leer()));
    if (url.pathname === '/api/estado' && req.method === 'PUT') {
      const trozos = []; let n = 0;
      req.on('data', c => { n += c.length; if (n > 400e6) { req.destroy(); } else trozos.push(c); });
      req.on('end', () => { try { const stamp = String(req.headers['x-stamp'] || new Date().toISOString()); guardar(Buffer.concat(trozos).toString('utf8'), stamp); fin(200, JSON.stringify({ ok: true, actualizado: stamp })); } catch (e) { fin(400, JSON.stringify({ error: e.message })); } });
      return;
    }
    if (req.method !== 'GET') return fin(405, '{"error":"método"}');
    // la propia app, para abrirla en http://127.0.0.1:8741/
    let p = decodeURIComponent(url.pathname); if (p === '/') p = '/index.html';
    const f = path.resolve(APP, '.' + p);
    if (!f.startsWith(APP + path.sep) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) return fin(404, 'No encontrado', 'text/plain; charset=utf-8');
    fin(200, fs.readFileSync(f), MIME[path.extname(f).toLowerCase()] || 'application/octet-stream');
  } catch (e) { fin(500, JSON.stringify({ error: e.message })); }
}).listen(PUERTO, '127.0.0.1', () => console.log(`Conta: servidor en http://127.0.0.1:${PUERTO}  ·  base de datos: ${BD}`));
