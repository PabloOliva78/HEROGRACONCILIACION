// Líneas de las facturas de proveedor de D365 (Cuentas a pagar › Facturas › «Diario de facturas», mi=VendInvoiceJournal) para el Desglose línea de la app.
// La pantalla solo enseña las líneas de la factura seleccionada, así que el script filtra las facturas del mes por «Fecha» (la de contabilización),
// y para cada una la selecciona, abre la pestaña «Líneas» y copia sus líneas (pedido, artículo, categoría de compras, cantidad, importe…).
// Deja un solo fichero:  <salida>\D365_<SIGLA>_LineasCompra_<AAAA-MM>.xlsx   (una fila por línea de factura, con los datos de la factura delante)
// Solo consulta: no cambia nada en D365 (solo los filtros de la rejilla, que D365 recuerda para el usuario). Si algo no cuadra, no guarda nada y avisa.
// Uso: node lineas-compra.js --empresa=HER [--mes=2026-01] [--max=5] [--sonda]
//   sin --mes: el mes anterior al actual  ·  --max=N: solo las N primeras facturas y el fichero sale con «_PRUEBA» (la app no lo recoge)  ·  --sonda: solo abre, filtra y deja capturas.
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
const log = (m) => { const l = `${new Date().toISOString()} [lineas-compra] ${m}`; console.log(l); try { fs.appendFileSync(LOG, l + '\n'); } catch { /* sin log */ } };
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

async function filtrarFecha(page, desde, hasta) {
  const cab = page.locator('[role=columnheader]').filter({ hasText: /^\s*Fecha\s*$/ }).first();
  if (!(await cab.count())) throw new Error('la rejilla no tiene la columna «Fecha»');
  await page.evaluate(() => document.querySelectorAll('input').forEach((i) => i.setAttribute('data-pre', '1')));
  await cab.click(); await sleep(2000);
  const ins = await page.evaluate(() => [...document.querySelectorAll('input')].filter((i) => !i.getAttribute('data-pre') && i.offsetParent && i.type !== 'checkbox' && i.type !== 'hidden').map((i) => { const r = i.getBoundingClientRect(); return { x: r.x + r.width / 2, y: r.y + r.height / 2 }; }));
  if (ins.length < 2) throw new Error('no aparece el filtro «entre» de la columna Fecha');
  for (const [i, v] of [desde, hasta].entries()) { await page.mouse.click(ins[i].x, ins[i].y); await page.keyboard.press('Control+A'); await page.keyboard.type(v, { delay: 30 }); }
  const ap = page.getByRole('button', { name: /^Aplicar$/ }).filter({ visible: true });
  if (await ap.count()) { const bb = await ap.first().boundingBox(); await page.mouse.click(bb.x + bb.width / 2, bb.y + bb.height / 2); } else await page.keyboard.press('Enter');
  await sleep(9000);
}

// Facturas del mes: se baja por la rejilla (D365 solo pinta las filas visibles) y se juntan sin repetir (clave = asiento)
async function leerCabeceras(page) {
  const mapa = new Map(); let sinNuevas = 0;
  for (let k = 0; k < 400 && sinNuevas < 4; k++) {
    const { filas } = await page.evaluate(FILAS);
    let nuevas = 0;
    for (const f of filas) { const a = f.v[1]; if (a && !mapa.has(a)) { mapa.set(a, f.v); nuevas++; } }
    sinNuevas = nuevas ? 0 : sinNuevas + 1;
    await page.mouse.move(900, 600); await page.mouse.wheel(0, 700); await sleep(1300);
  }
  await page.mouse.move(900, 600); await page.mouse.wheel(0, -999999); await sleep(1500);
  return [...mapa.values()];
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
  log(`=== Inicio · ${emp.sigla} · líneas de facturas de proveedor ${mes}${SONDA ? ' · SONDA' : ''}${MAX ? ' · máx ' + MAX : ''}`);
  let errores = 0;
  const ctx = await chromium.launchPersistentContext(path.join(__dirname, 'perfil-d365'), { channel: 'chrome', headless: true, viewport: { width: 1800, height: 1000 }, acceptDownloads: false });
  try {
    const page = ctx.pages()[0] ?? (await ctx.newPage());
    await page.goto(`https://herogra.operations.dynamics.com/?cmp=${emp.cmp}&mi=VendInvoiceJournal`, { waitUntil: 'commit', timeout: 90000 });
    await page.locator('[role=grid]').first().waitFor({ timeout: 120000 }).catch(() => {});
    await sleep(6000);
    if (!(await page.locator('[role=grid]').count())) throw new Error('no se ve el Diario de facturas (¿sesión caducada? ejecuta login.js)');
    await filtrarFecha(page, desde, hasta);
    log(`  filtro de Fecha ${desde}..${hasta}`);
    if (SONDA) await page.screenshot({ path: path.join(__dirname, 'lineas-compra-sonda-1.png') });
    let cabs = await leerCabeceras(page);
    const fuera = cabs.filter((c) => fechaIso(c[4]).slice(0, 7) !== mes);
    if (fuera.length) throw new Error(`el filtro de fecha no se aplicó bien: ${fuera.length} factura(s) de otro mes (de ${cabs.length}). No se guarda nada.`);
    log(`  facturas del mes: ${cabs.length}`);
    if (MAX) cabs = cabs.slice(0, MAX);
    const filas = []; let sinLineas = 0, cabL = null; const t0 = Date.now();
    // Punto de control: si la ejecución se corta, la siguiente continúa donde se quedó (solo en ejecuciones completas)
    const CP = path.join(__dirname, `lineas-compra-${emp.sigla}-${mes}.parcial.json`), usaCP = !SONDA && !MAX;
    const hechas = new Map();
    if (usaCP && fs.existsSync(CP)) {
      try { const j = JSON.parse(fs.readFileSync(CP, 'utf8')); if (j.mes === mes && Array.isArray(j.items)) { for (const it of j.items) hechas.set(it.a, it); cabL = j.cabL || null; log(`  se continúa: ${hechas.size} facturas ya leídas en una ejecución anterior`); } } catch { /* punto de control ilegible: se empieza de cero */ }
    }
    const guardarCP = () => { if (usaCP) try { fs.writeFileSync(CP, JSON.stringify({ mes, cabL, items: [...hechas.values()] })); } catch { /* sin punto de control */ } };
    // Lee las líneas de una factura: la selecciona (filtro rápido por su número) y abre «Líneas»
    const leerFactura = async (c) => {
      await page.getByRole('tab', { name: 'Visión general' }).click({ timeout: 15000 }); await sleep(900);
      // el filtro rápido de la pantalla busca en el número de factura (contiene); de las que salgan se elige la del asiento
      await page.mouse.click(140, 142); await page.keyboard.press('Control+A'); await page.keyboard.type(c[7], { delay: 20 }); await page.keyboard.press('Enter');
      let f1 = [];
      for (let k = 0; k < 16 && f1.length !== 1; k++) { await sleep(700); f1 = (await page.evaluate(FILAS)).filas.filter((f) => f.v[1] === c[1]); }
      if (f1.length !== 1) throw new Error(`no se pudo seleccionar la factura ${c[7]} (asiento ${c[1]}): ${f1.length} filas`);
      await page.mouse.click(900, 105); await sleep(500); // cierra la lista de sugerencias del filtro rápido, que tapa las pestañas
      await page.mouse.click(f1[0].x, f1[0].y); await sleep(1200);
      await page.getByRole('tab', { name: 'Líneas' }).click({ timeout: 15000 });
      let L = { cab: [], filas: [] };
      for (let k = 0; k < 12; k++) { await sleep(900); L = await page.evaluate(FILAS); if (L.filas.length && L.cab.includes('Artículo')) break; }
      if (!L.cab.includes('Artículo')) throw new Error(`la pestaña Líneas de la factura ${c[7]} no trae la columna Artículo: ${L.cab.join(' | ')}`);
      return L;
    };
    for (const [i, c] of cabs.entries()) {
      let it = hechas.get(c[1]);
      if (!it) {
        let L = null;
        for (let intento = 1; !L; intento++) {
          try { L = await leerFactura(c); }
          catch (e) {
            if (intento >= 3) { guardarCP(); throw e; }
            log(`  reintento ${intento} de la factura ${c[7]}: ${e.message.split('\n')[0]}`);
            try { await page.keyboard.press('Escape'); await page.mouse.click(900, 105); } catch { /* nada que cerrar */ }
            await sleep(4000);
          }
        }
        if (!cabL) cabL = L.cab;
        else if (L.cab.join('|') !== cabL.join('|')) throw new Error('las columnas de Líneas cambiaron entre facturas: ' + L.cab.join(' | '));
        if (!L.filas.length) log(`  sin líneas: ${c[7]} (${c[1]})`);
        it = { a: c[1], f: L.filas.map((l) => (l.v[0] === '' ? l.v.slice(1) : l.v).slice(0, cabL.length)) };
        hechas.set(c[1], it);
        if (hechas.size % 10 === 0) guardarCP();
      }
      if (!it.f.length) sinLineas++;
      for (const vv of it.f) filas.push([c[7], c[6], c[1], c[2], c[3], fechaIso(c[4]), fechaIso(c[5]), num(c[8]), num(c[9]), num(c[10]), ...vv.map(num)]);
      if ((i + 1) % 10 === 0 || i === cabs.length - 1) log(`  ${i + 1}/${cabs.length} facturas · ${filas.length} líneas · ${Math.round((Date.now() - t0) / 1000)} s`);
      if (SONDA && i === 0) await page.screenshot({ path: path.join(__dirname, 'lineas-compra-sonda-2.png') });
    }
    guardarCP();
    const cab = ['Factura', 'Pedido de compra (cabecera)', 'Asiento', 'Cuenta de facturación', 'NIF', 'Fecha', 'Fecha de documento', 'Importe del subtotal', 'Impuestos', 'Importe de la factura', ...cabL];
    if (SONDA) log(`  sonda hecha: ${cabs.length} factura(s), ${filas.length} línea(s); columnas de línea: ${cabL.join(' | ')} (no se guarda nada)`);
    else if (!filas.length) log('  sin líneas en el mes: no se guarda fichero');
    else {
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([cab, ...filas]), 'Lineas');
      fs.mkdirSync(OUT, { recursive: true });
      const dest = path.join(OUT, `D365_${emp.sigla}_LineasCompra_${mes}${MAX ? '_PRUEBA' : ''}.xlsx`); XLSX.writeFile(wb, dest);
      log(`  guardado ${path.basename(dest)} · ${cabs.length} factura(s) · ${filas.length} línea(s) · ${sinLineas} sin líneas`);
      try { fs.unlinkSync(CP); } catch { /* sin punto de control */ }
    }
  } catch (e) {
    errores++; log('  ERROR: ' + e.message.split('\n')[0]);
    try { await ctx.pages()[0]?.screenshot({ path: path.join(__dirname, 'error-lineas-compra.png') }); } catch { /* sin captura */ }
  } finally { await ctx.close(); soltarCandado(); }
  log(`=== Fin · errores: ${errores}`);
  process.exit(errores ? 1 : 0);
})().catch((e) => { log('ERROR general: ' + e.message); soltarCandado(); process.exit(1); });
