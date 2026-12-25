// Líneas de los pedidos de venta de las facturas de cliente de D365 (Cuentas a cobrar › Facturas › «Diario de facturas», mi=CustInvoiceJournal) para el Desglose línea de la app.
// El Diario de facturas de venta NO tiene pestaña «Líneas»: las líneas están en el pedido de ventas (columna «Pedido de ventas» → ficha del pedido).
// El script filtra las facturas del mes por «Fecha» (la de contabilización), saca los pedidos distintos y, por cada uno, abre el pedido y copia sus líneas
// (artículo, categoría de ventas, cantidad, importe neto, estado de línea…). Un pedido puede tener varias facturas: se leen una sola vez y se relacionan por el número de pedido.
// Deja un solo fichero con dos hojas:  <salida>\D365_<SIGLA>_LineasVenta_<AAAA-MM>.xlsx
//    · Facturas: una fila por factura del mes (con su pedido)   · Lineas: una fila por línea de cada pedido (con el pedido delante)
// Solo consulta: no cambia nada en D365 (solo los filtros de la rejilla, que D365 recuerda para el usuario). Si algo no cuadra, no guarda nada y avisa.
// Uso: node lineas-venta.js --empresa=HER [--mes=2026-01] [--max=5] [--sonda]
//   sin --mes: el mes anterior al actual  ·  --max=N: solo los N primeros pedidos y el fichero sale con «_PRUEBA» (la app no lo recoge)  ·  --sonda: solo abre, filtra, lee un pedido y deja capturas.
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
const log = (m) => { const l = `${new Date().toISOString()} [lineas-venta] ${m}`; console.log(l); try { fs.appendFileSync(LOG, l + '\n'); } catch { /* sin log */ } };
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

// Celdas de la rejilla visible: texto de cada celda (en D365 el valor está en un <input>). x,y = centro de la celda «Pedido de ventas» (la 6.ª, índice 5)
const FILAS = () => {
  const v = (c) => { const i = c.querySelector('input,textarea'); return ((i ? i.value : c.innerText) || '').trim().replace(/\s+/g, ' '); };
  const g = [...document.querySelectorAll('[role=grid]')].filter((x) => x.offsetParent).pop();
  if (!g) return { cab: [], filas: [] };
  const cab = [...g.querySelectorAll('[role=columnheader]')].map((c) => (c.innerText || '').trim()).filter((c, i, a) => !(c === '' && (i === 0 || i === a.length - 1)));
  const filas = [...g.querySelectorAll('[role=row]')].map((r) => { const cs = [...r.querySelectorAll('[role=gridcell]')]; const b = cs[5] ? cs[5].getBoundingClientRect() : null; return { v: cs.map(v), x: b ? b.x + b.width / 2 : 0, y: b ? b.y + b.height / 2 : 0, xf: cs[7] ? cs[7].getBoundingClientRect().x + 12 : 0, yf: cs[7] ? cs[7].getBoundingClientRect().y + cs[7].getBoundingClientRect().height / 2 : 0 }; }).filter((r) => r.v.length && r.v.some(Boolean));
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
  for (let k = 0; k < 600 && sinNuevas < 4; k++) {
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
  log(`=== Inicio · ${emp.sigla} · líneas de pedidos de venta ${mes}${SONDA ? ' · SONDA' : ''}${MAX ? ' · máx ' + MAX : ''}`);
  let errores = 0;
  const ctx = await chromium.launchPersistentContext(path.join(__dirname, 'perfil-d365'), { channel: 'chrome', headless: true, viewport: { width: 1800, height: 1000 }, acceptDownloads: false });
  try {
    const page = ctx.pages()[0] ?? (await ctx.newPage());
    const URL_DIARIO = `https://herogra.operations.dynamics.com/?cmp=${emp.cmp}&mi=CustInvoiceJournal`;
    await page.goto(URL_DIARIO, { waitUntil: 'commit', timeout: 90000 });
    await page.locator('[role=grid]').first().waitFor({ timeout: 120000 }).catch(() => {});
    await sleep(6000);
    if (!(await page.locator('[role=grid]').count())) throw new Error('no se ve el Diario de facturas de venta (¿sesión caducada? ejecuta login.js)');
    await filtrarFecha(page, desde, hasta);
    log(`  filtro de Fecha ${desde}..${hasta}`);
    if (SONDA) await page.screenshot({ path: path.join(__dirname, 'lineas-venta-sonda-1.png') });
    const cabs = await leerCabeceras(page);
    const fuera = cabs.filter((c) => fechaIso(c[7]).slice(0, 7) !== mes);
    if (fuera.length) throw new Error(`el filtro de fecha no se aplicó bien: ${fuera.length} factura(s) de otro mes (de ${cabs.length}). No se guarda nada.`);
    // pedidos distintos del mes (la primera factura de cada pedido sirve para entrar)
    const pedidos = new Map();
    for (const c of cabs) { const p = c[5]; if (!p) continue; if (!pedidos.has(p)) pedidos.set(p, []); pedidos.get(p).push(c); }
    const sinPedido = cabs.filter((c) => !c[5]).length;
    log(`  facturas del mes: ${cabs.length} · pedidos distintos: ${pedidos.size} · facturas sin pedido: ${sinPedido}`);
    let lista = [...pedidos.keys()];
    if (MAX) lista = lista.slice(0, MAX);
    if (SONDA) lista = lista.slice(0, 1);

    const CP = path.join(__dirname, `lineas-venta-${emp.sigla}-${mes}.parcial.json`), usaCP = !SONDA && !MAX;
    const hechos = new Map(); let cabL = null; const t0 = Date.now();
    if (usaCP && fs.existsSync(CP)) {
      try { const j = JSON.parse(fs.readFileSync(CP, 'utf8')); if (j.mes === mes && Array.isArray(j.items)) { for (const it of j.items) hechos.set(it.p, it); cabL = j.cabL || null; log(`  se continúa: ${hechos.size} pedidos ya leídos en una ejecución anterior`); } } catch { /* punto de control ilegible: se empieza de cero */ }
    }
    const guardarCP = () => { if (usaCP) try { fs.writeFileSync(CP, JSON.stringify({ mes, cabL, items: [...hechos.values()] })); } catch { /* sin punto de control */ } };

    // Abre el pedido de una de sus facturas (filtro rápido por la factura → clic en «Pedido de ventas» → vínculo de la tarjeta) y lee sus líneas; después vuelve al Diario
    const leerPedido = async (p) => {
      const c = pedidos.get(p)[0];
      // filtro rápido: se busca por su nombre (la caja cambia de sitio según esté desplegada la cinta de opciones, así que no se usan coordenadas)
      const caja = page.locator('input[name="QuickFilter_Input"]').filter({ visible: true }).first();
      await caja.click({ timeout: 15000 }); await page.keyboard.press('Control+A'); await page.keyboard.type(c[6], { delay: 20 }); await page.keyboard.press('Enter');
      let f1 = [];
      for (let k = 0; k < 16 && f1.length !== 1; k++) { await sleep(700); f1 = (await page.evaluate(FILAS)).filas.filter((f) => f.v[1] === c[1]); }
      if (f1.length !== 1) throw new Error(`no se pudo seleccionar la factura ${c[6]} (asiento ${c[1]}): ${f1.length} filas`);
      // si la celda del pedido ya estaba seleccionada, volver a pulsarla no abre la tarjeta: antes se pulsa la celda de la fecha (texto sin vínculo) para sacarle el foco
      const pulsaPedido = async () => { if (f1[0].xf) { await page.mouse.click(f1[0].xf, f1[0].yf); await sleep(400); } await page.mouse.click(f1[0].x, f1[0].y); };
      await pulsaPedido();
      // la tarjeta emergente trae el número de pedido como vínculo: se busca fuera de la rejilla; si la primera pulsación solo selecciona la fila, se pulsa otra vez (hasta 9 s en total)
      let enlace = null;
      for (let k = 0; k < 28 && !enlace; k++) {
        await sleep(500);
        if (k === 6 || k === 12 || k === 20) await pulsaPedido();
        enlace = await page.evaluate((ped) => {
          const g = [...document.querySelectorAll('[role=grid]')].filter((x) => x.offsetParent).pop(); const gr = g ? g.getBoundingClientRect() : null;
          const cand = [...document.querySelectorAll('a,span,div,input')].filter((e) => e.offsetParent && e.children.length === 0 && ((e.value ?? e.innerText) || '').trim() === ped).map((e) => { const r = e.getBoundingClientRect(); return { x: r.x + r.width / 2, y: r.y + r.height / 2, dentro: !!(gr && r.y > gr.y && r.y < gr.bottom && r.x > gr.x && r.x < gr.right && e.closest('[role=grid]')) }; });
          return cand.filter((q) => !q.dentro)[0] || null;
        }, p);
      }
      if (!enlace) throw new Error(`no aparece la tarjeta del pedido ${p}`);
      await page.mouse.click(enlace.x, enlace.y);
      let L = { cab: [], filas: [] };
      for (let k = 0; k < 20; k++) { await sleep(1000); L = await page.evaluate(FILAS); if (L.cab.includes('Código de artículo')) break; }
      if (!L.cab.includes('Código de artículo')) throw new Error(`el pedido ${p} no abrió la rejilla de líneas: ${L.cab.slice(0, 8).join(' | ')}`);
      await sleep(1000); L = await page.evaluate(FILAS);
      if (SONDA) await page.screenshot({ path: path.join(__dirname, 'lineas-venta-sonda-2.png') });
      if (L.filas.length >= 18) log(`  AVISO: el pedido ${p} trae ${L.filas.length} líneas visibles; puede haber más sin leer`);
      // volver al Diario
      await page.getByRole('button', { name: 'Atrás' }).first().click({ timeout: 15000 });
      await page.locator('[role=columnheader]').filter({ hasText: /^\s*Factura\s*$/ }).first().waitFor({ timeout: 60000 });
      await sleep(1500);
      return L;
    };
    for (const [i, p] of lista.entries()) {
      let it = hechos.get(p);
      if (!it) {
        let L = null;
        for (let intento = 1; !L; intento++) {
          try { L = await leerPedido(p); }
          catch (e) {
            // un pedido cuya tarjeta no carga (ficha vacía en D365) se omite y se anota, para no parar todo el mes por una sola ficha
            const omitir = intento >= 3 && /no aparece la tarjeta/.test(e.message);
            if (intento >= 3 && !omitir) { guardarCP(); throw e; }
            if (omitir) { log(`  OMITIDO el pedido ${p} (factura ${pedidos.get(p)[0][6]}): ${e.message.split('\n')[0]}`); L = { cab: [], filas: [], omit: true }; }
            else log(`  reintento ${intento} del pedido ${p}: ${e.message.split('\n')[0]}`);
            try { await page.keyboard.press('Escape'); } catch { /* nada que cerrar */ }
            await sleep(3000);
            if (!(await page.locator('[role=columnheader]').filter({ hasText: /^\s*Factura\s*$/ }).count())) { await page.goto(URL_DIARIO, { waitUntil: 'commit', timeout: 90000 }); await page.locator('[role=grid]').first().waitFor({ timeout: 120000 }).catch(() => {}); await sleep(6000); }
          }
        }
        if (!L.omit) {
          if (!cabL) cabL = L.cab;
          else if (L.cab.join('|') !== cabL.join('|')) throw new Error('las columnas de las líneas cambiaron entre pedidos: ' + L.cab.join(' | '));
          if (!L.filas.length) log(`  sin líneas: pedido ${p}`);
        }
        it = { p, f: L.omit ? [] : L.filas.map((l) => (l.v[0] === '' ? l.v.slice(1) : l.v).slice(0, cabL.length)), ...(L.omit ? { omit: true } : {}) };
        hechos.set(p, it);
        if (hechos.size % 10 === 0) guardarCP();
      }
      if ((i + 1) % 10 === 0 || i === lista.length - 1) log(`  ${i + 1}/${lista.length} pedidos · ${[...hechos.values()].reduce((s, x) => s + x.f.length, 0)} líneas · ${Math.round((Date.now() - t0) / 1000)} s`);
    }
    guardarCP();
    const lineas = [];
    for (const p of lista) for (const vv of hechos.get(p).f) lineas.push([p, ...vv.map(num)]);
    const facts = cabs.filter((c) => !MAX && !SONDA ? true : lista.includes(c[5])).map((c) => [c[6], c[1], c[2], c[3], c[4], c[5], fechaIso(c[7]), c[8], c[9], num(c[10]), num(c[11]), num(c[12]), c[13], c[14]]);
    if (SONDA) log(`  sonda hecha: pedido ${lista[0]}, ${lineas.length} línea(s); columnas de línea: ${(cabL || []).join(' | ')} (no se guarda nada)`);
    else if (!lineas.length) log('  sin líneas en el mes: no se guarda fichero');
    else {
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Factura', 'Asiento', 'Cuenta de cliente', 'NIF', 'Nombre', 'Pedido de ventas', 'Fecha', 'Grupo', 'Grupo de impuestos', 'Importe subtotal', 'Impuestos', 'Importe de la factura', 'Divisa', 'País/región'], ...facts]), 'Facturas');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Pedido de ventas', ...cabL], ...lineas]), 'Lineas');
      const omitidos = lista.filter((p) => hechos.get(p).omit);
      if (omitidos.length) { XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Pedido de ventas', 'Factura', 'Motivo'], ...omitidos.map((p) => [p, pedidos.get(p)[0][6], 'la tarjeta del pedido no carga en D365'])]), 'Omitidos'); log(`  AVISO: ${omitidos.length} pedido(s) omitido(s) por tarjeta vacía: ${omitidos.join(', ')}`); }
      fs.mkdirSync(OUT, { recursive: true });
      const dest = path.join(OUT, `D365_${emp.sigla}_LineasVenta_${mes}${MAX ? '_PRUEBA' : ''}.xlsx`); XLSX.writeFile(wb, dest);
      log(`  guardado ${path.basename(dest)} · ${facts.length} factura(s) · ${lista.length} pedido(s) · ${lineas.length} línea(s)`);
      try { fs.unlinkSync(CP); } catch { /* sin punto de control */ }
    }
  } catch (e) {
    errores++; log('  ERROR: ' + e.message.split('\n')[0]);
    try { await ctx.pages()[0]?.screenshot({ path: path.join(__dirname, 'error-lineas-venta.png') }); } catch { /* sin captura */ }
  } finally { await ctx.close(); soltarCandado(); }
  log(`=== Fin · errores: ${errores}`);
  process.exit(errores ? 1 : 0);
})().catch((e) => { log('ERROR general: ' + e.message); soltarCandado(); process.exit(1); });
