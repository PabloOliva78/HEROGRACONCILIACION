// Servicio local de la app: recibe la petición del botón «🔎 D365» (facturas emitidas) o de un doble clic en proveedor/cliente y lanza abrir-d365.js,
// sin pasar por el enlace d365:// (Chrome puede bloquearlo). Solo escucha en este PC (127.0.0.1) y solo acepta peticiones que vengan de la web de la app.
//   node servidor-d365.js            (lo arranca la tarea «Servidor D365 local» al iniciar sesión en Windows)
const http = require('http');
const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');

const PUERTO = Number(process.env.D365_PUERTO) || 47831;
const ORIGEN = 'https://pablooliva78.github.io';
// la app «Conciliación» también se puede abrir en local desde este mismo servicio: http://127.0.0.1:47831/app/ (solo index.html y js/*.js)
const LOCAL_ORIGEN = `http://127.0.0.1:${PUERTO}`;
// la app nueva «Conta» (HEROGRA CONCILIACION) en local: su servidor SQLite sirve la app en este puerto
const CONTA_ORIGEN = 'http://127.0.0.1:8741';
// copia de seguridad de la app «Conciliación»: sus datos y los archivos que bajan las tareas, todo dentro de esta carpeta
const COPIA_DIR = process.env.CONC_COPIA || 'G:\\Mi unidad\\copias-seguridad\\conciliacion-datos';
const APP_DIR = process.env.CONC_APP || 'G:\\Mi unidad\\CONCILIACION NUEVA';
const TIPOS = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8' };
const origenValido = (d) => [ORIGEN, LOCAL_ORIGEN, CONTA_ORIGEN].some((o) => d === o || d.startsWith(o + '/'));
const LOG = path.join(__dirname, 'servidor-d365.log');
const log = (m) => { try { fs.appendFileSync(LOG, `${new Date().toISOString()} ${m}\n`); } catch { /* sin log */ } };

// una petición cada vez (cada una abre Chrome y D365) y sin repetir la misma mientras está en cola
let cola = Promise.resolve();
const OUT_DIR = process.env.D365_OUT || 'G:\\Mi unidad\\LIBROS IVA D365';
const TRABAJOS = []; let SEQ = 0, colaT = Promise.resolve();
const enCola = new Set();
const servidor = http.createServer((req, res) => {
  const host = String(req.headers.host || '');
  if (host !== `127.0.0.1:${PUERTO}` && host !== `localhost:${PUERTO}`) { res.writeHead(403); return res.end('host no permitido'); } // contra el «DNS rebinding»
  const u0 = new URL(req.url, LOCAL_ORIGEN);
  if (req.method === 'GET' && (u0.pathname === '/app' || u0.pathname.startsWith('/app/'))) {
    if (u0.pathname === '/app') { res.writeHead(301, { Location: '/app/' }); return res.end(); }
    let rel = ''; try { rel = decodeURIComponent(u0.pathname.slice(5)) || 'index.html'; } catch { rel = ''; }
    if (!(rel === 'index.html' || /^js\/[A-Za-z0-9._-]+\.js$/.test(rel))) { res.writeHead(404); return res.end('no existe'); }
    fs.readFile(path.join(APP_DIR, rel), (err, datos) => {
      if (err) { res.writeHead(404); return res.end('no existe'); }
      res.writeHead(200, { 'Content-Type': TIPOS[path.extname(rel)], 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff', 'Access-Control-Allow-Origin': '*' }); res.end(datos); /* código público de la app: el CORS abierto deja que la app, abierta como archivo, compruebe que el servicio la sirve */
    });
    return;
  }
  const og = String(req.headers.origin || '');
  const cabeceras = { 'Access-Control-Allow-Origin': (og === ORIGEN || og === LOCAL_ORIGEN || og === CONTA_ORIGEN) ? og : ORIGEN, 'Access-Control-Allow-Private-Network': 'true', 'Access-Control-Allow-Methods': 'GET, POST, OPTIONS', 'Access-Control-Allow-Headers': '*', 'Vary': 'Origin' };
  if (req.method === 'OPTIONS') { res.writeHead(204, cabeceras); return res.end(); }
  const desde = String(req.headers.origin || req.headers.referer || '');
  // la app abierta desde este mismo servicio lleva «no-referrer» y el navegador no manda «Origin» en un GET al mismo sitio: ahí vale la marca «same-origin» que pone el propio navegador (la página no puede falsearla)
  const mismoSitio = !desde && String(req.headers['sec-fetch-site'] || '') === 'same-origin';
  if (!mismoSitio && !origenValido(desde)) { log(`rechazada (origen «${desde}»)`); res.writeHead(403, cabeceras); return res.end('origen no permitido'); }
  const u = new URL(req.url, `http://127.0.0.1:${PUERTO}`);
  if (u.pathname === '/estado') { res.writeHead(200, { ...cabeceras, 'Content-Type': 'text/plain' }); return res.end('ok'); }
  // estado de las tareas programadas de Windows (última ejecución, resultado, próxima) y final del registro de los scripts: lo muestra Administración › Tareas programadas
  if (u.pathname === '/tareas') {
    const ps = "$ErrorActionPreference='Stop'; Get-ScheduledTask | Where-Object { $_.TaskName -match 'D365|Copia de seguridad' } | ForEach-Object { $i = $_ | Get-ScheduledTaskInfo; [pscustomobject]@{ n = $_.TaskName; e = [string]$_.State; l = $(if ($i.LastRunTime) { $i.LastRunTime.ToUniversalTime().ToString('o') } else { $null }); r = $i.LastTaskResult; x = $(if ($i.NextRunTime) { $i.NextRunTime.ToUniversalTime().ToString('o') } else { $null }) } } | ConvertTo-Json -Compress";
    const hijo = spawn('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', ps], { windowsHide: true });
    let sal = '', err = '';
    hijo.stdout.on('data', (d) => { sal += d; }); hijo.stderr.on('data', (d) => { err += d; });
    const fin = (cod, cuerpo) => { if (res.writableEnded) return; res.writeHead(cod, { ...cabeceras, 'Content-Type': 'application/json' }); res.end(JSON.stringify(cuerpo)); };
    const corte = setTimeout(() => { try { hijo.kill(); } catch { /* ya terminó */ } fin(504, { error: 'tiempo agotado' }); }, 20000);
    hijo.on('error', (e) => { clearTimeout(corte); fin(500, { error: e.message }); });
    hijo.on('close', () => {
      clearTimeout(corte);
      let tareas = []; try { const j = JSON.parse(sal || '[]'); tareas = Array.isArray(j) ? j : [j]; } catch { return fin(500, { error: (err || sal || 'sin datos').slice(0, 300) }); }
      let registro = []; try { registro = fs.readFileSync(path.join(__dirname, 'registro.log'), 'utf8').split(/\r?\n/).filter(Boolean).slice(-60); } catch { /* aún sin registro */ }
      fin(200, { tareas, registro, ahora: new Date().toISOString() });
    });
    return;
  }
  // libros de IVA descargados de D365 (carpeta de la descarga semanal y Descargas): la app los lista y los trae para cargarlos sin soltarlos a mano
  if (u.pathname === '/ficheros' || u.pathname === '/fichero') {
    const CARPETAS = [process.env.D365_OUT || 'G:\\Mi unidad\\LIBROS IVA D365', path.join(process.env.USERPROFILE || '', 'Downloads')];
    const VALIDO = /^D365_[A-Za-z0-9]{2,5}_[A-Za-z]+_\d{4}-\d{2}(-\d{2})?\.xlsx$/;
    const todos = () => CARPETAS.flatMap((d) => { try { return fs.readdirSync(d).filter((n) => VALIDO.test(n)).map((n) => { const st = fs.statSync(path.join(d, n)); return { n, d, mt: st.mtimeMs, sz: st.size }; }); } catch { return []; } });
    if (u.pathname === '/ficheros') { res.writeHead(200, { ...cabeceras, 'Content-Type': 'application/json' }); return res.end(JSON.stringify(todos().map(({ n, mt, sz }) => ({ n, mt, sz })))); }
    const n = String(u.searchParams.get('n') || ''), f = VALIDO.test(n) ? todos().find((x) => x.n === n) : null;
    if (!f) { res.writeHead(404, cabeceras); return res.end('no existe'); }
    res.writeHead(200, { ...cabeceras, 'Content-Type': 'application/octet-stream', 'Content-Length': f.sz });
    return fs.createReadStream(path.join(f.d, f.n)).pipe(res);
  }
  // Tareas lanzadas desde la pestaña «Ejecutar tareas» de la app: una empresa y una tarea cada vez, en cola (comparten el perfil de Chrome).
  //   /lanzar?tarea=libros|cuentas|intrastat|inventario&cif=B1234&mes=AAAA-MM  (libros, Intrastat e inventario)
  //   /lanzar?tarea=cuentas&cif=B1234&desde=AAAA-MM-DD&hasta=AAAA-MM-DD
  //   /trabajo?id=N   estado y últimas líneas  ·  /trabajos   los últimos
  if (u.pathname === '/lanzar') {
    const j = (cod, o) => { res.writeHead(cod, { ...cabeceras, 'Content-Type': 'application/json' }); res.end(JSON.stringify(o)); };
    const tarea = String(u.searchParams.get('tarea') || ''), cif = String(u.searchParams.get('cif') || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    const mes = String(u.searchParams.get('mes') || ''), desde = String(u.searchParams.get('desde') || ''), hasta = String(u.searchParams.get('hasta') || '');
    let emp = null;
    try { emp = JSON.parse(fs.readFileSync(path.join(__dirname, 'empresas.json'), 'utf8').replace(/^\uFEFF/, '')).find((x) => String(x.cif).toUpperCase() === cif); } catch { /* sin lista */ }
    if (!emp && tarea === 'sii' && /^[A-Z]\d{7}[A-Z0-9]$/.test(cif)) emp = { sigla: cif, cif }; // el SII es de la AEAT: no hace falta que la empresa esté en D365
    if (!emp) return j(404, { error: 'Esa empresa no está en D365 (empresas.json): Fertinova usa Business Central.' });
    const F = /^\d{4}-\d{2}-\d{2}$/, M = /^\d{4}-(0[1-9]|1[0-2])$/;
    let script, args, carpeta, patron;
    if (tarea === 'libros') { if (!M.test(mes)) return j(400, { error: 'Falta el mes (AAAA-MM).' }); script = 'semanal.js'; args = ['--manual', `--mes=${mes}`, `--empresa=${emp.sigla}`]; carpeta = OUT_DIR; patron = `D365_${emp.sigla}_(Repercutido|Soportado)_`; }
    else if (tarea === 'cuentas') { if (!F.test(desde) || !F.test(hasta) || desde > hasta) return j(400, { error: 'Fechas no válidas.' }); script = 'cuentas.js'; args = [`--empresa=${emp.sigla}`, `--desde=${desde}`, `--hasta=${hasta}`]; carpeta = path.join(OUT_DIR, 'cuentas'); patron = `D365_${emp.sigla}_Cuentas_`; }
    else if (tarea === 'intrastat') { if (!M.test(mes)) return j(400, { error: 'Falta el mes (AAAA-MM).' }); if (!['HER', 'ESP', 'HIS'].includes(emp.sigla)) return j(400, { error: 'El Intrastat solo se hace en HER, ESP e HIS.' }); script = 'intrastat-mensual.js'; args = [`--empresa=${emp.sigla}`, `--mes=${mes}`, '--forzar']; carpeta = OUT_DIR; patron = `D365_${emp.sigla}_Intrastat_`; }
    else if (tarea === 'sii') { if (!M.test(mes)) return j(400, { error: 'Falta el mes (AAAA-MM).' }); script = 'sii.js'; args = [`--empresa=${emp.cif}`, `--ejercicio=${mes.slice(0, 4)}`, `--periodo=${mes.slice(5)}`]; carpeta = path.join(OUT_DIR, 'sii'); patron = `SII_${emp.sigla}_`; }
    else if (tarea === 'sumas') { if (!M.test(mes)) return j(400, { error: 'Falta el mes (AAAA-MM).' }); script = 'sumas.js'; args = [`--empresa=${emp.sigla}`, `--ejercicio=${mes.slice(0, 4)}`, `--periodo=${mes.slice(5)}`]; carpeta = path.join(OUT_DIR, 'sumas'); patron = `D365_${emp.sigla}_SumasSaldos_`; }
    else if (tarea === 'pendientes') { if (!M.test(mes)) return j(400, { error: 'Falta el mes (AAAA-MM).' }); script = 'pendientes.js'; args = [`--empresa=${emp.sigla}`, `--periodo=${mes}`]; carpeta = path.join(OUT_DIR, 'pendientes', 'original'); patron = `D365_${emp.sigla}_PendientesProveedores_`; }
    else if (tarea === 'inventario') { if (!M.test(mes)) return j(400, { error: 'Falta el mes (AAAA-MM).' }); script = 'inventario.js'; args = [`--empresa=${emp.sigla}`, `--mes=${mes}`]; carpeta = OUT_DIR; patron = `D365_${emp.sigla}_Inventario_`; }
    else if (tarea === 'lineascompra') { if (!M.test(mes)) return j(400, { error: 'Falta el mes (AAAA-MM).' }); script = 'lineas-compra.js'; args = [`--empresa=${emp.sigla}`, `--mes=${mes}`]; carpeta = OUT_DIR; patron = `D365_${emp.sigla}_LineasCompra_`; }
    else if (tarea === 'lineasventa') { if (!M.test(mes)) return j(400, { error: 'Falta el mes (AAAA-MM).' }); script = 'lineas-venta.js'; args = [`--empresa=${emp.sigla}`, `--mes=${mes}`]; carpeta = OUT_DIR; patron = `D365_${emp.sigla}_LineasVenta_`; }
    else if (tarea === 'lineasalbaran') { if (!M.test(mes)) return j(400, { error: 'Falta el mes (AAAA-MM).' }); script = 'lineas-albaran.js'; args = [`--empresa=${emp.sigla}`, `--mes=${mes}`]; carpeta = OUT_DIR; patron = `D365_${emp.sigla}_LineasAlbaran_`; }
    else return j(400, { error: 'Tarea desconocida.' });
    const clave = [tarea, emp.sigla, mes, desde, hasta].join('|');
    const ya = TRABAJOS.find((x) => x.clave === clave && (x.estado === 'cola' || x.estado === 'en marcha'));
    if (ya) return j(200, { id: ya.id, repetida: true });
    const tr = { id: ++SEQ, clave, tarea, sigla: emp.sigla, mes, desde, hasta, estado: 'cola', creado: Date.now(), inicio: null, fin: null, salida: [], ficheros: [], carpeta };
    TRABAJOS.push(tr); while (TRABAJOS.length > 40) TRABAJOS.shift();
    log(`tarea ${tr.id}: ${script} ${args.join(' ')}`);
    colaT = colaT.then(() => new Promise((fin) => {
      tr.estado = 'en marcha'; tr.inicio = Date.now();
      const hijo = spawn(process.execPath, [path.join(__dirname, script), ...args], { cwd: __dirname, windowsHide: true, env: { ...process.env, D365_OUT: OUT_DIR } });
      const linea = (d) => { String(d).split(/\r?\n/).filter(Boolean).forEach((l) => { tr.salida.push(l.slice(0, 300)); if (tr.salida.length > 60) tr.salida.shift(); }); };
      hijo.stdout.on('data', linea); hijo.stderr.on('data', linea);
      const termina = (cod, motivo) => {
        if (tr.fin) return; tr.fin = Date.now(); clearTimeout(corte);
        try { tr.ficheros = fs.readdirSync(carpeta).filter((n) => new RegExp('^' + patron).test(n)).map((n) => ({ n, mt: fs.statSync(path.join(carpeta, n)).mtimeMs })).filter((x) => x.mt >= tr.inicio - 2000).map((x) => x.n); } catch { /* sin carpeta */ }
        tr.estado = cod === 0 ? 'hecho' : 'error'; tr.motivo = motivo || (cod === 0 ? '' : `terminó con código ${cod}`);
        log(`tarea ${tr.id} ${tr.estado} · ${tr.ficheros.length} archivo(s)`); fin();
      };
      // las tareas que abren los documentos de uno en uno (líneas de facturas y pedidos) son largas: 6 h; el resto, 100 min
      const largo = tarea === 'lineasventa' || tarea === 'lineascompra' || tarea === 'lineasalbaran', limite = largo ? 6 * 3600 * 1000 : 6000000;
      const corte = setTimeout(() => { try { hijo.kill(); } catch { /* ya terminó */ } termina(1, `tiempo agotado (${largo ? '6 h' : '100 min'})`); }, limite);
      hijo.on('exit', (c) => termina(c ?? 1)); hijo.on('error', (e) => termina(1, e.message));
    }));
    return j(200, { id: tr.id });
  }
  // copia de seguridad de la app: /copia/leer?n=  ·  POST /copia/escribir?n=  ·  POST /copia/archivo?r=descargas/SIGLA/tarea/nombre
  if (u.pathname === '/copia/leer' || u.pathname === '/copia/escribir' || u.pathname === '/copia/archivo') {
    const no = (cod, m) => { res.writeHead(cod, cabeceras); res.end(m); };
    const NOMBRE = /^(conciliacion-actual|copia-\d{4}-\d{2}-\d{2})\.json$/, SEG = /^[A-Za-z0-9_][A-Za-z0-9._ -]{0,119}$/;
    if (u.pathname === '/copia/leer') {
      const nom = String(u.searchParams.get('n') || ''); if (!NOMBRE.test(nom)) return no(400, 'nombre no válido');
      let d; try { d = fs.readFileSync(path.join(COPIA_DIR, nom)); } catch { return no(404, 'no existe'); }
      res.writeHead(200, { ...cabeceras, 'Content-Type': 'application/json; charset=utf-8' }); return res.end(d);
    }
    if (req.method !== 'POST') return no(405, 'solo POST');
    const trozos = []; let tam = 0, corta = false;
    req.on('data', (c) => { tam += c.length; if (tam > 300 * 1024 * 1024) { corta = true; req.destroy(); } else trozos.push(c); });
    req.on('end', () => {
      if (corta) return;
      const cuerpo = Buffer.concat(trozos);
      try {
        if (u.pathname === '/copia/escribir') {
          const nom = String(u.searchParams.get('n') || ''); if (!NOMBRE.test(nom)) return no(400, 'nombre no válido');
          JSON.parse(cuerpo.toString('utf8')); // solo se guarda un JSON entero
          fs.mkdirSync(COPIA_DIR, { recursive: true }); fs.writeFileSync(path.join(COPIA_DIR, nom), cuerpo);
          try { const lim = Date.now() - 30 * 864e5; for (const n of fs.readdirSync(COPIA_DIR)) { const m = /^copia-(\d{4}-\d{2}-\d{2})\.json$/.exec(n); if (m && new Date(m[1]).getTime() < lim) fs.unlinkSync(path.join(COPIA_DIR, n)); } } catch { /* sin limpiar */ }
          return no(200, 'ok');
        }
        const partes = String(u.searchParams.get('r') || '').split('/');
        if (partes.length < 3 || partes.length > 5 || partes[0] !== 'descargas' || partes.some((p) => !SEG.test(p))) return no(400, 'ruta no válida');
        const dir = path.join(COPIA_DIR, ...partes.slice(0, -1)); fs.mkdirSync(dir, { recursive: true });
        fs.writeFileSync(path.join(dir, partes[partes.length - 1]), cuerpo); log('copia: ' + partes.join('/') + ' (' + cuerpo.length + ' bytes)');
        return no(200, 'ok');
      } catch (e) { return no(400, 'no se pudo guardar'); }
    });
    return;
  }
  // un archivo que dejó una tarea terminada (solo los que figuran en ese trabajo): la app lo trae para cargarlo en su sitio
  if (u.pathname === '/descarga') {
    const x = TRABAJOS.find((q) => q.id === Number(u.searchParams.get('id'))), nom = String(u.searchParams.get('n') || '');
    if (!x || !x.ficheros.includes(nom)) { res.writeHead(404, cabeceras); return res.end('no existe'); }
    const ruta = path.join(x.carpeta, nom); let st; try { st = fs.statSync(ruta); } catch { res.writeHead(404, cabeceras); return res.end('no existe'); }
    res.writeHead(200, { ...cabeceras, 'Content-Type': 'application/octet-stream', 'Content-Length': st.size });
    return fs.createReadStream(ruta).pipe(res);
  }
  if (u.pathname === '/trabajo' || u.pathname === '/trabajos') {
    const ver = (x) => ({ id: x.id, tarea: x.tarea, sigla: x.sigla, mes: x.mes, desde: x.desde, hasta: x.hasta, estado: x.estado, motivo: x.motivo || '', creado: x.creado, inicio: x.inicio, fin: x.fin, ficheros: x.ficheros, carpeta: x.carpeta, salida: x.salida.slice(-8) });
    res.writeHead(200, { ...cabeceras, 'Content-Type': 'application/json' });
    if (u.pathname === '/trabajos') return res.end(JSON.stringify(TRABAJOS.slice(-15).map(ver)));
    const x = TRABAJOS.find((q) => q.id === Number(u.searchParams.get('id')));
    return res.end(JSON.stringify(x ? ver(x) : null));
  }
  // consulta al censo VIES de la Comisión Europea: el PC pregunta directamente a la UE (el navegador no puede, el VIES no admite páginas web). Solo sale el país y el nº de IVA.
  if (u.pathname === '/vies') {
    const pais = (u.searchParams.get('pais') || '').toUpperCase(), nif = (u.searchParams.get('nif') || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    if (!/^(AT|BE|BG|CY|CZ|DE|DK|EE|EL|FI|FR|HR|HU|IE|IT|LT|LU|LV|MT|NL|PL|PT|RO|SE|SI|SK|XI)$/.test(pais) || !/^[A-Z0-9]{2,14}$/.test(nif)) { res.writeHead(400, { ...cabeceras, 'Content-Type': 'application/json' }); return res.end(JSON.stringify({ error: 'pais o nif incorrectos' })); }
    fetch('https://ec.europa.eu/taxation_customs/vies/rest-api/check-vat-number', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ countryCode: pais, vatNumber: nif }), signal: AbortSignal.timeout(20000) })
      .then(async (r) => { const t = await r.text(); res.writeHead(r.status, { ...cabeceras, 'Content-Type': 'application/json' }); res.end(t); })
      .catch(() => { res.writeHead(502, { ...cabeceras, 'Content-Type': 'application/json' }); res.end(JSON.stringify({ error: 'no se pudo consultar el VIES' })); });
    return;
  }
  if (u.pathname !== '/abrir') { res.writeHead(404, cabeceras); return res.end('no existe'); }
  const tipo = String(u.searchParams.get('tipo') || ''), cuenta = String(u.searchParams.get('c') || ''), cmp = String(u.searchParams.get('cmp') || 'HER').toUpperCase();
  if (!/^(prov|cli|fac)$/.test(tipo) || !/^[\w./ -]{1,40}$/.test(cuenta) || !/^[A-Z]{2,5}$/.test(cmp)) { log(`petición no válida: ${tipo} ${cuenta} ${cmp}`); res.writeHead(400, cabeceras); return res.end('datos no válidos'); }
  const enlace = `d365://${tipo}/${encodeURIComponent(cuenta)}?cmp=${cmp}`;
  log(`lanzando ${enlace}`);
  if (enCola.has(enlace)) { res.writeHead(200, { ...cabeceras, 'Content-Type': 'text/plain' }); return res.end('ya en curso'); }
  enCola.add(enlace);
  cola = cola.then(() => new Promise((fin) => {
    const hijo = spawn(process.execPath, [path.join(__dirname, 'abrir-d365.js'), enlace], { cwd: __dirname, stdio: 'ignore', windowsHide: true });
    const listo = () => { enCola.delete(enlace); fin(); };
    hijo.on('exit', listo); hijo.on('error', listo); setTimeout(listo, 240000);
  }));
  res.writeHead(200, { ...cabeceras, 'Content-Type': 'text/plain' });
  res.end('lanzado');
});
servidor.on('error', (e) => { log('ERROR ' + e.message); process.exit(1); });
servidor.listen(PUERTO, '127.0.0.1', () => log(`escuchando en 127.0.0.1:${PUERTO}`));
