// Líneas de los albaranes de venta de D365 (Cuentas a cobrar › Albaranes › «Diario del albarán», mi=CustPackingSlipJournal) para cuadrar bienes y servicios con el Intrastat y el 349.
// La pantalla solo enseña las líneas del albarán seleccionado, así que el script filtra los albaranes del mes por «Fecha de envío»,
// y para cada uno lo selecciona, abre la pestaña «Líneas» y copia sus líneas (pedido, artículo, categoría de ventas, almacén, cantidades).
// Deja un solo fichero:  <salida>\D365_<SIGLA>_LineasAlbaran_<AAAA-MM>.xlsx   (una fila por línea de albarán, con los datos del albarán delante)
// Solo consulta: no cambia nada en D365 (solo los filtros de la rejilla, que D365 recuerda para el usuario). Si algo no cuadra, no guarda nada y avisa.
// Uso: node lineas-albaran.js --empresa=HER [--mes=2026-01] [--max=5] [--sonda]
//   sin --mes: el mes anterior al actual  ·  --max=N: solo los N primeros albaranes y el fichero sale con «_PRUEBA» (la app no lo recoge)  ·  --sonda: solo abre, filtra y deja capturas.
const { chromium } = require('playwright-core');
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const OUT = process.env.D365_OUT || 'G:\\Mi unidad\\LIBROS IVA D365';
const LOG = path.join(__dirname, 'registro.log');
const LOCK = path.join(__dirname, 'semanal.lock');
const args = process.argv.slice(2);
const arg = (n) => (args.find((a) => a.startsWith(`--${n}=`)) || '').slice(n.length + 3);
const SONDA = args.includes('--sonda');
const MAX = Number(arg('max')) || 0;
const p2 = (n) => String(n).padStart(2, '0');
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const log = (m) => { const l = `${new Date().toISOString()} [lineas-albaran] ${m}`; console.log(l); try { fs.appendFileSync(LOG, l + '\n'); } catch { /* sin log */ } };
const vivo = (pid) => { try { process.kill(pid, 0); return true; } catch { return false; } };
async function esperarCandado() {
  const fin = Date.now() + 4 * 3600 * 1000;
  while (fs.existsSync(LOCK) && vivo(Number(fs.readFileSync(LOCK, 'utf8')))) {
    if (Date.now() > fin) throw new Error('Otra ejecución sigue en marcha desde hace más de 4 horas');
    await sleep(60000);
  }
  fs.writeFileSync(LOCK, String(process.pid));
}
const soltarCandado = () => { try { if (Number(fs.readFileSync(LOCK, 'utf8')) === process.pid) fs.unlinkSync(LOCK); } catch { /* ya no existe */ } };

// Celdas de la rejilla visible: texto de cada celda (en D365 el valor está en un <input>)
const FILAS = () => {
  const v = (c) => { const i = c.querySelector('input,textarea'); return ((i ? i.value : c.innerText) || '').trim().replace(/\s+/g, ' '); };
  const g = [...document.querySelectorAll('[role=grid]')].filter((x) => x.offsetParent).pop();
  if (!g) return { cab: [], filas: [] };
  const cab = [...g.querySelectorAll('[role=columnheader]')].map((c) => (c.innerText || '').trim()).filter((c, i, a) => !(c === '' && (i === 0 || i === a.length - 1)));
  const filas = [...g.querySelectorAll('[role=row]')].map((r) => { const cs = [...r.querySelectorAll('[role=gridcell]')]; const b = cs[3] ? cs[3].getBoundingClientRect() : null; return { v: cs.map(v), x: b ? b.x + b.width / 2 : 0, y: b ? b.y + b.height / 2 : 0 }; }).filter((r) => r.v.length && r.v.some(Boolean));
  return { cab, filas };
};
const num = (s) => { const t = String(s ?? '').trim(); if (!/^-?[\d.]+(,\d+)?$/.test(t)) return t; return Number(t.replace(/\./g, '').replace(',', '.')); };
const fechaIso = (s) => { const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(String(s).trim()); return m ? `${m[3]}-${m[2]}-${m[1]}` : ''; };

// Cabecera del diario (columnas, tras la casilla inicial vacía): 1 cuenta de facturación · 2 pedido de ventas · 3 albarán · 4 versión · 5 fecha de envío
const C = { cuenta: 1, pedido: 2, albaran: 3, version: 4, fecha: 5 };

async function filtrarFecha(page, desde, hasta) {
  const cab = page.locator('[role=columnheader]').filter({ hasText: /^\s*Fecha de envío\s*$/ }).first();
  if (!(await cab.count())) throw new Error('la rejilla no tiene la columna «Fecha de envío»');
  await page.evaluate(() => document.querySelectorAll('input').forEach((i) => i.setAttribute('data-pre', '1')));
  await cab.click(); await sleep(2000);
  const ins = await page.evaluate(() => [...document.querySelectorAll('input')].filter((i) => !i.getAttribute('data-pre') && i.offsetParent && i.type !== 'checkbox' && i.type !== 'hidden').map((i) => { const r = i.getBoundingClientRect(); return { x: r.x + r.width / 2, y: r.y + r.height / 2 }; }));
  if (ins.length < 2) throw new Error('no aparece el filtro «entre» de la columna Fecha de envío');
  for (const [i, v] of [desde, hasta].entries()) { await page.mouse.click(ins[i].x, ins[i].y); await page.keyboard.press('Control+A'); await page.keyboard.type(v, { delay: 30 }); }
  const ap = page.getByRole('button', { name: /^Aplicar$/ }).filter({ visible: true });
  if (await ap.count()) { const bb = await ap.first().boundingBox(); await page.mouse.click(bb.x + bb.width / 2, bb.y + bb.height / 2); } else await page.keyboard.press('Enter');
  await sleep(9000);
}

// Albaranes del mes: se baja por la rejilla (D365 solo pinta las filas visibles) y se juntan sin repetir (clave = albarán + versión)
async function leerCabeceras(page) {
  const mapa = new Map(); let sinNuevas = 0;
  for (let k = 0; k < 600 && sinNuevas < 4; k++) {
    const { filas } = await page.evaluate(FILAS);
    let nuevas = 0;
    for (const f of filas) { const a = f.v[C.version]; if (a && !mapa.has(a)) { mapa.set(a, f.v); nuevas++; } }
    sinNuevas = nuevas ? 0 : sinNuevas + 1;
    await page.mouse.move(900, 600); await page.mouse.wheel(0, 700); await sleep(1300);
  }
  await page.mouse.move(900, 600); await page.mouse.wheel(0, -999999); await sleep(1500);
  return [...mapa.values()];
}

// Caja del filtro rápido de la pantalla: por su texto «Filtro»; si no se encuentra, por la posición que tiene en el Diario de facturas
async function filtroRapido(page, texto) {
  const caja = page.locator('input[placeholder*="Filtro" i], input[aria-label*="Filtro" i]').filter({ visible: true }).first();
  if (await caja.count()) { await caja.click(); } else await page.mouse.click(140, 142);
  await page.keyboard.press('Control+A'); await page.keyboard.type(texto, { delay: 20 }); await page.keyboard.press('Enter');
}

(async () => {
  const hoy = new Date(), ant = new Date(hoy.getFullYear(), hoy.getMonth() - 1, 1);
  const mes = arg('mes') || `${ant.getFullYear()}-${p2(ant.getMonth() + 1)}`;
  const m = /^(\d{4})-(0[1-9]|1[0-2])$/.exec(mes);
  if (!m) throw new Error('mes no válido (AAAA-MM)');
  const ult = new Date(Number(m[1]), Number(m[2]), 0).getDate(), desde = `01/${m[2]}/${m[1]}`, hasta = `${p2(ult)}/${m[2]}/${m[1]}`;
  const cod = (arg('empresa') || 'HER').toUpperCase();
  const emp = JSON.parse(fs.readFileSync(path.join(__dirname, 'empresas.json'), 'utf8').replace(/^\uFEFF/, '')).find((x) => x.sigla === cod || String(x.cif).toUpperCase() === cod);
  if (!emp) throw new Error('empresa no encontrada en empresas.json: ' + cod);
  await esperarCandado();
  process.on('exit', soltarCandado);
  log(`=== Inicio · ${emp.sigla} · líneas de albaranes de venta ${mes}${SONDA ? ' · SONDA' : ''}${MAX ? ' · máx ' + MAX : ''}`);
  let errores = 0;
  const ctx = await chromium.launchPersistentContext(path.join(__dirname, 'perfil-d365'), { channel: 'chrome', headless: true, viewport: { width: 1800, height: 1000 }, acceptDownloads: false });
  try {
    const page = ctx.pages()[0] ?? (await ctx.newPage());
    await page.goto(`https://herogra.operations.dynamics.com/?cmp=${emp.cmp}&mi=CustPackingSlipJournal`, { waitUntil: 'commit', timeout: 90000 });
    await page.locator('[role=grid]').first().waitFor({ timeout: 120000 }).catch(() => {});
    await sleep(6000);
    if (!(await page.locator('[role=grid]').count())) throw new Error('no se ve el Diario del albarán (¿sesión caducada? ejecuta login.js)');
    await filtrarFecha(page, desde, hasta);
    log(`  filtro de Fecha de envío ${desde}..${hasta}`);
    if (SONDA) await page.screenshot({ path: path.join(__dirname, 'lineas-albaran-sonda-1.png') });
    let cabs = await leerCabeceras(page);
    const fuera = cabs.filter((c) => fechaIso(c[C.fecha]).slice(0, 7) !== mes);
    if (fuera.length) throw new Error(`el filtro de fecha no se aplicó bien: ${fuera.length} albarán(es) de otro mes (de ${cabs.length}). No se guarda nada.`);
    log(`  albaranes del mes: ${cabs.length}`);
    if (MAX) cabs = cabs.slice(0, MAX);
    const filas = []; let sinLineas = 0, cabL = null; const t0 = Date.now();
    // Punto de control: si la ejecución se corta, la siguiente continúa donde se quedó (solo en ejecuciones completas)
    const CP = path.join(__dirname, `lineas-albaran-${emp.sigla}-${mes}.parcial.json`), usaCP = !SONDA && !MAX;
    const hechas = new Map();
    if (usaCP && fs.existsSync(CP)) {
      try { const j = JSON.parse(fs.readFileSync(CP, 'utf8')); if (j.mes === mes && Array.isArray(j.items)) { for (const it of j.items) hechas.set(it.a, it); cabL = j.cabL || null; log(`  se continúa: ${hechas.size} albaranes ya leídos en una ejecución anterior`); } } catch { /* punto de control ilegible: se empieza de cero */ }
    }
    const guardarCP = () => { if (usaCP) try { fs.writeFileSync(CP, JSON.stringify({ mes, cabL, items: [...hechas.values()] })); } catch { /* sin punto de control */ } };
    // Lee las líneas de un albarán: lo selecciona (filtro rápido por su número) y abre «Líneas»
    const leerAlbaran = async (c) => {
      await page.getByRole('tab', { name: 'Visión general' }).click({ timeout: 15000 }); await sleep(900);
      // el filtro rápido busca en el número de albarán (contiene); de los que salgan se elige el de la versión exacta
      await filtroRapido(page, c[C.albaran]);
      let f1 = [];
      for (let k = 0; k < 16 && f1.length !== 1; k++) { await sleep(700); f1 = (await page.evaluate(FILAS)).filas.filter((f) => f.v[C.version] === c[C.version]); }
      if (f1.length !== 1) throw new Error(`no se pudo seleccionar el albarán ${c[C.albaran]} (versión ${c[C.version]}): ${f1.length} filas`);
      await page.mouse.click(900, 105); await sleep(500); // cierra la lista de sugerencias del filtro rápido, que puede tapar las pestañas
      await page.mouse.click(f1[0].x, f1[0].y); await sleep(1200);
      await page.getByRole('tab', { name: 'Líneas' }).click({ timeout: 15000 });
      let L = { cab: [], filas: [] };
      for (let k = 0; k < 12; k++) { await sleep(900); L = await page.evaluate(FILAS); if (L.filas.length && L.cab.includes('Artículo')) break; }
      if (!L.cab.includes('Artículo')) throw new Error(`la pestaña Líneas del albarán ${c[C.albaran]} no trae la columna Artículo: ${L.cab.join(' | ')}`);
      return L;
    };
    for (const [i, c] of cabs.entries()) {
      let it = hechas.get(c[C.version]);
      if (!it) {
        let L = null;
        for (let intento = 1; !L; intento++) {
          try { L = await leerAlbaran(c); }
          catch (e) {
            if (intento >= 3) { guardarCP(); throw e; }
            log(`  reintento ${intento} del albarán ${c[C.albaran]}: ${e.message.split('\n')[0]}`);
            try { await page.keyboard.press('Escape'); await page.mouse.click(900, 105); } catch { /* nada que cerrar */ }
            await sleep(4000);
          }
        }
        if (!cabL) cabL = L.cab;
        else if (L.cab.join('|') !== cabL.join('|')) throw new Error('las columnas de Líneas cambiaron entre albaranes: ' + L.cab.join(' | '));
        if (!L.filas.length) log(`  sin líneas: ${c[C.albaran]} (${c[C.version]})`);
        it = { a: c[C.version], f: L.filas.map((l) => (l.v[0] === '' ? l.v.slice(1) : l.v).slice(0, cabL.length)) };
        hechas.set(c[C.version], it);
        if (hechas.size % 10 === 0) guardarCP();
      }
      if (!it.f.length) sinLineas++;
      for (const vv of it.f) filas.push([c[C.albaran], c[C.version], c[C.cuenta], c[C.pedido], fechaIso(c[C.fecha]), ...vv.map(num)]);
      if ((i + 1) % 10 === 0 || i === cabs.length - 1) log(`  ${i + 1}/${cabs.length} albaranes · ${filas.length} líneas · ${Math.round((Date.now() - t0) / 1000)} s`);
      if (SONDA && i === 0) await page.screenshot({ path: path.join(__dirname, 'lineas-albaran-sonda-2.png') });
    }
    guardarCP();
    const cab = ['Albarán', 'Versión', 'Cuenta de facturación', 'Pedido de ventas (cabecera)', 'Fecha de envío', ...cabL];
    if (SONDA) log(`  sonda hecha: ${cabs.length} albarán(es), ${filas.length} línea(s); columnas de línea: ${cabL.join(' | ')} (no se guarda nada)`);
    else if (!filas.length) log('  sin líneas en el mes: no se guarda fichero');
    else {
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([cab, ...filas]), 'Lineas');
      fs.mkdirSync(OUT, { recursive: true });
      const dest = path.join(OUT, `D365_${emp.sigla}_LineasAlbaran_${mes}${MAX ? '_PRUEBA' : ''}.xlsx`); XLSX.writeFile(wb, dest);
      log(`  guardado ${path.basename(dest)} · ${cabs.length} albarán(es) · ${filas.length} línea(s) · ${sinLineas} sin líneas`);
      try { fs.unlinkSync(CP); } catch { /* sin punto de control */ }
    }
  } catch (e) {
    errores++; log('  ERROR: ' + e.message.split('\n')[0]);
    try { await ctx.pages()[0]?.screenshot({ path: path.join(__dirname, 'error-lineas-albaran.png') }); } catch { /* sin captura */ }
  } finally { await ctx.close(); soltarCandado(); }
  log(`=== Fin · errores: ${errores}`);
  process.exit(errores ? 1 : 0);
})().catch((e) => { log('ERROR general: ' + e.message); soltarCandado(); process.exit(1); });
