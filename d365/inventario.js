// Transacciones de inventario de D365 (Control de inventario › Consultas › «Transacciones de inventario», mi=InventTransNew) para el Desglose de línea de facturas de la app.
// Filtra «Fecha financiera» = el mes y «Referencia» = Pedido de ventas y, después, Pedido de compra; lo exporta a Excel (una vez por referencia) y deja las dos en un solo fichero:
//   <salida>\D365_<SIGLA>_Inventario_<AAAA-MM>.xlsx   (las mismas columnas que da D365: Factura, Referencia, Número, Código de artículo, Fecha financiera, Cantidad, Importe de coste…)
// Solo consulta: no cambia nada en D365 (solo los filtros de la rejilla, que D365 recuerda para el usuario).
// Antes de guardar comprueba el contenido del Excel: si alguna fila no es de la referencia o del mes pedidos, no guarda nada y avisa.
// Uso: node inventario.js --empresa=HER --mes=2026-01 [--sonda]
//   --sonda: solo abre la pantalla, prueba los filtros y deja capturas (inventario-sonda-*.png); no exporta ni guarda nada.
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
const p2 = (n) => String(n).padStart(2, '0');
const log = (m) => { const l = `${new Date().toISOString()} [inventario] ${m}`; console.log(l); try { fs.appendFileSync(LOG, l + '\n'); } catch { /* sin log */ } };
const vivo = (pid) => { try { process.kill(pid, 0); return true; } catch { return false; } };
async function esperarCandado() {
  const fin = Date.now() + 4 * 3600 * 1000;
  while (fs.existsSync(LOCK) && vivo(Number(fs.readFileSync(LOCK, 'utf8')))) {
    if (Date.now() > fin) throw new Error('Otra ejecución sigue en marcha desde hace más de 4 horas');
    await new Promise((r) => setTimeout(r, 60000));
  }
  fs.writeFileSync(LOCK, String(process.pid));
}
const soltarCandado = () => { try { if (Number(fs.readFileSync(LOCK, 'utf8')) === process.pid) fs.unlinkSync(LOCK); } catch { /* ya no existe */ } };
const REFS = ['Pedido de ventas', 'Pedido de compra'];
const norm = (s) => String(s ?? '').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
const ymDe = (v) => { if (typeof v === 'number') { const d = new Date(Math.round((v - 25569) * 864e5)); return `${d.getUTCFullYear()}-${p2(d.getUTCMonth() + 1)}`; } const m = /^(\d{2})\/(\d{2})\/(\d{4})/.exec(String(v)); return m ? `${m[3]}-${m[2]}` : ''; };

// Filtro de una columna de la rejilla: clic en la cabecera, aparece el cuadro de filtro, se escribe el valor y Enter.
async function filtrarColumna(page, titulo, valor, foto) {
  const vals = Array.isArray(valor) ? valor : [valor];
  const cab = page.locator('[role=columnheader]').filter({ hasText: new RegExp('^\\s*' + titulo + '\\s*$', 'i') }).first();
  if (!(await cab.count())) throw new Error('la rejilla no tiene la columna «' + titulo + '»');
  await cab.scrollIntoViewIfNeeded().catch(() => {});
  await page.evaluate(() => document.querySelectorAll('input').forEach((i) => i.setAttribute('data-pre', '1')));
  const buscar = () => page.evaluate((nv) => {
    const es = [...document.querySelectorAll('input')].filter((i) => !i.getAttribute('data-pre') && i.offsetParent && i.type !== 'checkbox' && i.type !== 'hidden');
    if (!es.length) return null;
    const pt = (e) => { const r = e.getBoundingClientRect(); return { x: r.x + r.width / 2, y: r.y + r.height / 2 }; };
    let ap = null, n = es[0].parentElement;
    for (let k = 0; k < 8 && n && !ap; k++, n = n.parentElement) ap = [...n.querySelectorAll('button')].find((x) => x.offsetParent && /^\s*Aplicar\s*$/.test(x.textContent)) || null;
    return { ins: es.slice(0, nv).map(pt), ap: ap ? pt(ap) : null };
  }, vals.length);
  await cab.click(); await page.waitForTimeout(2000);
  let pos = await buscar();
  if (!pos) { const bb = await cab.boundingBox(); if (bb) await page.mouse.click(bb.x + bb.width - 12, bb.y + bb.height / 2); await page.waitForTimeout(2000); pos = await buscar(); }
  if (SONDA) await page.screenshot({ path: path.join(__dirname, 'inventario-sonda-' + foto + '-cuadro.png') });
  if (!pos || pos.ins.length < vals.length) throw new Error('no aparece el cuadro de filtro de «' + titulo + '»');
  for (let i = 0; i < vals.length; i++) { await page.mouse.click(pos.ins[i].x, pos.ins[i].y); await page.keyboard.press('Control+A'); await page.keyboard.type(vals[i], { delay: 30 }); }
  if (pos.ap) await page.mouse.click(pos.ap.x, pos.ap.y); else await page.keyboard.press('Enter');
  await page.waitForTimeout(7000);
  const apP = page.getByRole('button', { name: /^Aplicar$/ }).filter({ visible: true });
  if (await apP.count()) await apP.last().click();
  await page.waitForTimeout(9000);
  if (SONDA) await page.screenshot({ path: path.join(__dirname, 'inventario-sonda-' + foto + '-aplicado.png') });
}

// Filtros del panel derecho de la pantalla: «Fecha financiera» entre dos fechas y «Referencia» = una opción (el campo se añade con «+ Agregar» la primera vez)
async function filtrarPanel(page, desde, hasta, ref, foto) {
  const campo = (n) => page.locator('input[aria-label^="Campo de filtro: ' + n + '"]').filter({ visible: true });
  if (!(await campo('Referencia').count())) {
    await page.getByRole('button', { name: /Agregar/ }).filter({ visible: true }).first().click(); await page.waitForTimeout(2500);
    await page.mouse.click(1410, 115); await page.keyboard.type('Referencia', { delay: 30 }); await page.keyboard.press('Enter'); await page.waitForTimeout(2500);
    await page.mouse.click(1358, 166); await page.waitForTimeout(800);
    await page.mouse.click(1681, 968); await page.waitForTimeout(3500);
    if (!(await campo('Referencia').count())) throw new Error('no se pudo añadir el filtro «Referencia» al panel');
  }
  const fd = campo('Fecha financiera');
  if ((await fd.count()) < 2) throw new Error('el panel no tiene el filtro «Fecha financiera» entre dos fechas');
  for (const [i, v] of [desde, hasta].entries()) { await fd.nth(i).click(); await page.keyboard.press('Control+A'); await page.keyboard.type(v, { delay: 30 }); await page.keyboard.press('Tab'); }
  const r = campo('Referencia').first(); await r.click(); await page.waitForTimeout(1500);
  if (SONDA) await page.screenshot({ path: path.join(__dirname, 'inventario-sonda-' + foto + '-lista.png') });
  const op = page.getByText(ref, { exact: true }).filter({ visible: true });
  if (!(await op.count())) throw new Error('el desplegable de «Referencia» no ofrece «' + ref + '»');
  await op.first().click(); await page.waitForTimeout(1000);
  await page.getByRole('button', { name: /^Aplicar$/ }).filter({ visible: true }).last().click();
  await page.waitForTimeout(9000);
  if (SONDA) await page.screenshot({ path: path.join(__dirname, 'inventario-sonda-' + foto + '-aplicado.png') });
}

// Misma exportación que el Intrastat: «Abrir en Microsoft Office» › exportar la rejilla › Descargar
async function exportar(page, destino) {
  await page.locator('[name=SystemDefinedOfficeButton]').first().click(); await page.waitForTimeout(1500);
  const items = page.getByRole('menuitem').filter({ visible: true });
  const nombres = await items.allInnerTexts(); log('  menú Office: ' + nombres.join(' / '));
  let it = page.locator('[name="SystemDefinedOfficeButton_Grid_Grid"]').filter({ visible: true });
  if (!(await it.count())) it = items.filter({ hasText: /Exportar a Excel|^\s*Exportar/i });
  if (!(await it.count())) throw new Error('En «Abrir en Microsoft Office» no hay opción de exportar: ' + nombres.join(' / '));
  await it.first().click();
  const [d] = await Promise.all([page.waitForEvent('download', { timeout: 300000 }), page.getByRole('button', { name: /Descargar/ }).filter({ visible: true }).first().click()]);
  await d.saveAs(destino);
}

(async () => {
  const m = /^(\d{4})-(0[1-9]|1[0-2])$/.exec(arg('mes'));
  if (!m) throw new Error('mes no válido (AAAA-MM)');
  const mes = arg('mes'), ult = new Date(Number(m[1]), Number(m[2]), 0).getDate(), rango = `01/${m[2]}/${m[1]}..${ult}/${m[2]}/${m[1]}`;
  const cod = arg('empresa').toUpperCase();
  const emp = JSON.parse(fs.readFileSync(path.join(__dirname, 'empresas.json'), 'utf8').replace(/^\uFEFF/, '')).find((x) => x.sigla === cod || String(x.cif).toUpperCase() === cod);
  if (!emp) throw new Error('empresa no encontrada en empresas.json: ' + cod);
  await esperarCandado();
  process.on('exit', soltarCandado);
  log(`=== Inicio · ${emp.sigla} · inventario ${mes}${SONDA ? ' · SONDA' : ''}`);
  let errores = 0;
  const ctx = await chromium.launchPersistentContext(path.join(__dirname, 'perfil-d365'), { channel: 'chrome', headless: true, viewport: { width: 1800, height: 1000 }, acceptDownloads: true });
  try {
    const page = ctx.pages()[0] ?? (await ctx.newPage());
    await page.goto(`https://herogra.operations.dynamics.com/?cmp=${emp.cmp}&mi=InventTransNew`, { waitUntil: 'commit', timeout: 90000 });
    await page.locator('[role=grid]').first().waitFor({ timeout: 120000 }).catch(() => {});
    await page.waitForTimeout(6000);
    if (!(await page.locator('[role=grid]').count())) throw new Error('no se ve la pantalla de Transacciones de inventario (¿sesión caducada? ejecuta login.js)');
    if (SONDA) await page.screenshot({ path: path.join(__dirname, 'inventario-sonda-0-pantalla.png') });
    const [desde, hasta] = rango.split('..');
    if (SONDA) {
      await filtrarPanel(page, desde, hasta, REFS[0], 1); log(`  filtro de fecha financiera ${rango} y referencia ${REFS[0]}`);
      log('  sonda hecha: capturas en inventario-sonda-*.png (no se exporta nada)');
    } else {
      let cab = null; const filas = [];
      for (const ref of REFS) {
        await filtrarPanel(page, desde, hasta, ref, 2);
        log(`  filtro de fecha financiera ${rango} y referencia: ${ref}`);
        const tmp = path.join(__dirname, `tmp_Inventario_${emp.sigla}.xlsx`);
        await exportar(page, tmp);
        const wb = XLSX.readFile(tmp), f = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: '' });
        fs.unlinkSync(tmp);
        if (!f.length) { log(`  ${ref}: Excel vacío`); continue; }
        const h = f[0].map(norm), iR = h.indexOf('referencia'), iF = h.indexOf('fecha financiera');
        if (iR < 0 || iF < 0) throw new Error('el Excel no trae las columnas Referencia y Fecha financiera: ' + f[0].join(' | '));
        const datos = f.slice(1).filter((r) => r.some((x) => String(x).trim() !== ''));
        const malRef = datos.filter((r) => norm(r[iR]) !== norm(ref)).length, malMes = datos.filter((r) => ymDe(r[iF]) !== mes).length;
        if (malRef || malMes) throw new Error(`el filtro no se aplicó bien en «${ref}»: ${malRef} fila(s) de otra referencia y ${malMes} de otro mes (de ${datos.length}). No se guarda nada.`);
        if (!cab) cab = f[0];
        filas.push(...datos); log(`  ${ref}: ${datos.length} línea(s)`);
      }
      if (!filas.length) log('  sin transacciones de inventario en el mes: no se guarda fichero');
      else {
        const wb2 = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb2, XLSX.utils.aoa_to_sheet([cab, ...filas]), 'Inventario');
        fs.mkdirSync(OUT, { recursive: true });
        const dest = path.join(OUT, `D365_${emp.sigla}_Inventario_${mes}.xlsx`); XLSX.writeFile(wb2, dest);
        log(`  guardado ${path.basename(dest)} · ${filas.length} línea(s)`);
      }
    }
  } catch (e) {
    errores++; log('  ERROR: ' + e.message.split('\n')[0]);
    try { await ctx.pages()[0]?.screenshot({ path: path.join(__dirname, 'error-inventario.png') }); } catch { /* sin captura */ }
  } finally { await ctx.close(); soltarCandado(); }
  log(`=== Fin · errores: ${errores}`);
  process.exit(errores ? 1 : 0);
})().catch((e) => { log('ERROR general: ' + e.message); soltarCandado(); process.exit(1); });
