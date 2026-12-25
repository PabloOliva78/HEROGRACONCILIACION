// Intrastat mensual de D365 (solo HER, ESP e HIS): el día 4 (y el 5 como reintento) saca el mes anterior.
//   1. Transferir (sin «Factura de servicios») con las fechas del mes -> crea las líneas de Intrastat en D365.
//   2. Corrige las líneas del mes: provincia 18, transacción 11, transporte 3, mercancía 31052090, NIF con prefijo de país.
//   3. Borra las líneas con NIF español (solo intracomunitarios) y las demás que no lo son se avisan, no se tocan.
//   4. Exporta a Excel, se queda con las líneas del mes y lo guarda en LIBROS IVA D365 como D365_<SIGLA>_Intrastat_<AAAA-MM>.xlsx
//      (la app lo carga con «Recoger ahora»).
// Es idempotente: si el mes ya está transferido en D365 no vuelve a transferir; continúa con lo que falte.
// Uso: node intrastat-mensual.js [--empresa=ESP] [--mes=2026-10] [--forzar] [--sin-borrar]
//   --forzar: ignora la marca «automático» de config.json y lo que ya se hizo
const { chromium } = require('playwright-core');
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const OUT = process.env.D365_OUT || 'G:\\Mi unidad\\LIBROS IVA D365';
const LOG = path.join(__dirname, 'registro.log');
const LOCK = path.join(__dirname, 'semanal.lock'); // mismo candado que la tarea semanal: comparten el perfil de Chrome
const args = process.argv.slice(2);
const FORZAR = args.includes('--forzar'), SIN_BORRAR = args.includes('--sin-borrar');
const SOLO_EMP = (args.find((a) => a.startsWith('--empresa=')) || '').slice(10).toUpperCase();
const MES_ARG = (args.find((a) => a.startsWith('--mes=')) || '').slice(6);
const SIGLAS = ['HER', 'ESP', 'HIS'];
const URL = (cmp) => `https://herogra.operations.dynamics.com/?cmp=${cmp}&mi=Intrastat`;
const p2 = (n) => String(n).padStart(2, '0');
const log = (m) => { const l = `${new Date().toISOString()} [intrastat] ${m}`; console.log(l); try { fs.appendFileSync(LOG, l + '\n'); } catch { /* sin log */ } };
const leerJson = (f) => JSON.parse(fs.readFileSync(f, 'utf8').replace(/^﻿/, ''));

async function esperarCandado() {
  const vivo = (pid) => { try { process.kill(pid, 0); return true; } catch { return false; } };
  const fin = Date.now() + 4 * 3600 * 1000;
  while (fs.existsSync(LOCK)) {
    const pid = Number(fs.readFileSync(LOCK, 'utf8'));
    if (!vivo(pid)) break;
    if (Date.now() > fin) throw new Error('Otra ejecución sigue en marcha desde hace más de 4 horas');
    await new Promise((r) => setTimeout(r, 60000));
  }
  fs.writeFileSync(LOCK, String(process.pid));
}
const soltarCandado = () => { try { if (Number(fs.readFileSync(LOCK, 'utf8')) === process.pid) fs.unlinkSync(LOCK); } catch { /* ya no existe */ } };

function avisarPorCorreo(asunto, cuerpo) {
  try {
    const aj = leerJson(path.join(__dirname, 'ajustes.json'));
    if (!aj.aviso_email) return;
    const ps = '$o = New-Object -ComObject Outlook.Application; $m = $o.CreateItem(0); $m.To = $env:AVISO_PARA; $m.Subject = $env:AVISO_ASUNTO; $m.Body = $env:AVISO_CUERPO; $m.Send()';
    require('child_process').execFileSync('powershell.exe', ['-NoProfile', '-Command', ps], { env: { ...process.env, AVISO_PARA: aj.aviso_email, AVISO_ASUNTO: asunto, AVISO_CUERPO: cuerpo }, timeout: 60000 });
  } catch (e) { log('No se pudo enviar el aviso por correo: ' + e.message.split('\n')[0]); }
}

// ---------- NIF intracomunitario ----------
const UE = new Set(['AT', 'BE', 'BG', 'CY', 'CZ', 'DE', 'DK', 'EE', 'EL', 'FI', 'FR', 'HR', 'HU', 'IE', 'IT', 'LT', 'LU', 'LV', 'MT', 'NL', 'PL', 'PT', 'RO', 'SE', 'SI', 'SK', 'XI']);
const esNifEspanol = (n) => /^ES/.test(n) || /^[ABCDEFGHJNPQRSUVW]\d{7}[0-9A-J]$/.test(n) || /^\d{8}[A-Z]$/.test(n) || /^[XYZ]\d{7}[A-Z]$/.test(n);
// devuelve {accion:'ok'|'cambiar'|'borrar'|'avisar', nif}
function clasificarNif(nifCrudo, pais) {
  let n = String(nifCrudo ?? '').toUpperCase().replace(/[\s.\-]/g, '');
  if (!n) return { accion: 'avisar', nif: n, motivo: 'NIF vacío' };
  if (/^PRT/.test(n)) return { accion: 'cambiar', nif: 'PT' + n.slice(3) };
  if (esNifEspanol(n) && !/^[A-Z]{2}/.test(n.replace(/^ES/, 'ES'))) return { accion: 'borrar', nif: n };
  if (/^ES/.test(n)) return { accion: 'borrar', nif: n };
  const pre = /^[A-Z]{2}/.exec(n)?.[0];
  if (pre && UE.has(pre)) return { accion: 'ok', nif: n };
  if (esNifEspanol(n)) return { accion: 'borrar', nif: n };
  const p = String(pais ?? '').trim().toUpperCase().replace(/^GR$/, 'EL');
  if (/^\d/.test(n) && UE.has(p)) return { accion: 'cambiar', nif: p + n };
  return { accion: 'avisar', nif: n, motivo: `no reconozco el NIF «${n}» (país «${pais}»)` };
}

// ---------- rejilla de D365 (virtualizada) ----------
const GRID_JS = `
  const g = document.querySelector('[role=grid]');
  const box = g.querySelector('.fixedDataTableLayout_rowsContainer') || g;
  const rows = () => [...g.querySelectorAll('[role=row]')].filter((r) => r.getAttribute('aria-rowindex') && r.querySelector('input'));
  const rd = (r) => { const v = { _i: +r.getAttribute('aria-rowindex') }; r.querySelectorAll('input').forEach((i) => { const a = i.getAttribute('aria-label'); if (a) v[a] = i.value; }); return v; };
  const marcada = (r) => r.getAttribute('aria-selected') === 'true' || !!r.querySelector('[aria-checked="true"]') || /(^|\\s|-|_)selected/i.test(String(r.className));
  const rueda = async (dy, ms) => { box.dispatchEvent(new WheelEvent('wheel', { deltaY: dy, bubbles: true, cancelable: true })); await new Promise((r) => setTimeout(r, ms)); };
  const arriba = async () => { for (let k = 0; k < 120; k++) await rueda(-800, 30); await new Promise((r) => setTimeout(r, 400)); };
`;
async function recorrer(page, soloMarcadas = false) {
  return page.evaluate(`(async () => { ${GRID_JS}
    const datos = new Map(), vistas = new Set(); const leer = () => rows().forEach((r) => { vistas.add(r.getAttribute('aria-rowindex')); if (${soloMarcadas} && !marcada(r)) return; datos.set(r.getAttribute('aria-rowindex'), rd(r)); });
    await arriba(); leer(); let sin = 0, prev = vistas.size;
    for (let k = 0; k < 3000 && sin < 6; k++) { await rueda(1000, 170); leer(); if (vistas.size === prev) sin++; else { sin = 0; prev = vistas.size; } }
    return [...datos.values()]; })()`);
}
// Lleva la fila idx a la vista y devuelve la posición del campo (o de la casilla de selección si label es null)
async function posCelda(page, idx, label) {
  return page.evaluate(`(async () => { ${GRID_JS}
    const buscar = () => rows().find((r) => +r.getAttribute('aria-rowindex') === ${idx});
    const visible = (r) => { const b = r.getBoundingClientRect(); return b.top > 140 && b.bottom < innerHeight - 2; };
    let salto = false;
    for (let k = 0; k < 500; k++) {
      const r = buscar();
      if (!r && !salto) { // lejos de la fila: salta al principio o al final de la lista
        const vis0 = rows().map((x) => +x.getAttribute('aria-rowindex'));
        if (!vis0.length || ${idx} > Math.max(...vis0) + 60) { for (let j = 0; j < 250; j++) await rueda(4000, 25); await new Promise((q) => setTimeout(q, 600)); salto = true; }
        else if (${idx} < Math.min(...vis0) - 60) { await arriba(); salto = true; }
      }
      if (r && visible(r)) {
        const inp = ${JSON.stringify(label)} ? [...r.querySelectorAll('input')].find((i) => i.getAttribute('aria-label') === ${JSON.stringify(label)}) : null;
        if (${JSON.stringify(label)} && !inp) return { sinColumna: true };
        const b = (inp || r).getBoundingClientRect(), gb = g.getBoundingClientRect();
        return { x: ${JSON.stringify(label)} ? b.x + b.width / 2 : gb.x + 14, y: b.y + b.height / 2, valor: inp ? inp.value : null };
      }
      const vis = rows().map((x) => +x.getAttribute('aria-rowindex'));
      const abajo = !vis.length || ${idx} > Math.min(...vis) + (r ? 0 : 6) - (r ? 0 : 6);
      if (r && !visible(r)) { const b = r.getBoundingClientRect(); await rueda(b.top <= 150 ? -120 : 120, 200); }
      else if (!vis.length) await rueda(240, 250);
      else await rueda(${idx} < Math.min(...vis) ? -240 : 240, 200);
    }
    return null; })()`);
}
async function valorCelda(page, idx, label) { const p = await posCelda(page, idx, label); return p ? p.valor : null; }
async function editarCelda(page, idx, label, nuevo) {
  for (let intento = 0; intento < 3; intento++) {
    const p = await posCelda(page, idx, label);
    if (!p) throw new Error(`no encuentro la fila ${idx}`);
    if (p.sinColumna) throw new Error(`la rejilla no tiene la columna «${label}»`);
    if (p.valor === nuevo) return;
    await page.mouse.click(p.x, p.y); await page.waitForTimeout(500);
    await page.mouse.click(p.x, p.y); await page.waitForTimeout(500);
    await page.keyboard.press('Control+A'); await page.keyboard.type(nuevo, { delay: 30 });
    await page.keyboard.press('Tab'); await page.waitForTimeout(900);
    if ((await valorCelda(page, idx, label)) === nuevo) return;
  }
  await page.screenshot({ path: path.join(__dirname, 'error-celda.png') });
  throw new Error(`no consigo poner «${nuevo}» en «${label}» de la fila ${idx}`);
}

const fechaMes = (s, mes) => { const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(String(s).trim()); return !!m && `${m[3]}-${m[2]}` === mes; };

async function cancelarCuadros(page) { for (let k = 0; k < 3; k++) { const b = page.getByRole('button', { name: /^Cancelar$/ }).filter({ visible: true }); if (!(await b.count())) break; await b.last().click().catch(() => {}); await page.waitForTimeout(1200); } }

async function transferir(page, mes) {
  const [A, M] = mes.split('-'), ult = new Date(Number(A), Number(M), 0).getDate(), crit = `01/${M}/${A}..${ult}/${M}/${A}`;
  await page.locator('[name=IntrastatTransfer]').first().click();
  const tog = page.locator('label[data-dyn-controlname="Fld1_1"] .toggle-box');
  await tog.waitFor({ timeout: 30000 });
  if (/S[ií]/.test(await page.locator('label[data-dyn-controlname="Fld1_1"]').innerText())) await tog.click();
  await page.waitForTimeout(600);
  if (/S[ií]/.test(await page.locator('label[data-dyn-controlname="Fld1_1"]').innerText())) throw new Error('No consigo quitar «Factura de servicios»');
  await page.getByRole('button', { name: /^Filtrar$/ }).filter({ visible: true }).last().click();
  await page.waitForFunction(() => [...document.querySelectorAll('input')].some((i) => /^"\d\d\/\d\d\/\d{4}" \.\./.test(i.value)), null, { timeout: 90000 }).catch(() => {});
  await page.waitForTimeout(1500);
  const cuenta =await page.evaluate(() => [...document.querySelectorAll('input')].filter((i) => /^"\d\d\/\d\d\/\d{4}" \.\./.test(i.value)).length);
  if (cuenta !== 2) {
    await page.screenshot({ path: path.join(__dirname, 'error-filtrar.png') });
    const muestra = await page.evaluate(() => [...document.querySelectorAll('input')].filter((i) => i.getBoundingClientRect().x > 250 && i.value).map((i) => i.value).slice(0, 12).join(' | '));
    throw new Error(`En el filtro esperaba 2 criterios de fecha y hay ${cuenta} (campos: ${muestra})`);
  }
  const posiciones = await page.evaluate(() => [...document.querySelectorAll('input')].filter((i) => /^"\d\d\/\d\d\/\d{4}" \.\./.test(i.value)).map((i) => { const b = i.getBoundingClientRect(); return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; }));
  for (const pos of posiciones) {
    await page.mouse.click(pos.x, pos.y); await page.waitForTimeout(500);
    await page.mouse.click(pos.x, pos.y); await page.waitForTimeout(500);
    await page.keyboard.press('Control+A'); await page.keyboard.type(crit, { delay: 30 });
    await page.keyboard.press('Tab'); await page.waitForTimeout(900);
  }
  await page.screenshot({ path: path.join(__dirname, 'ultimo-filtrar.png') });
  const vals = await page.evaluate(() => { const re = /"\d\d\/\d\d\/\d{4}" \.\. "\d\d\/\d\d\/\d{4}"/g; const a = [...document.querySelectorAll('input')].map((i) => i.value).concat(document.body.innerText.match(re) || []); return a.map((v) => v.replace(/\s+/g, ' ')).filter((v) => re.test(v) || /\d\d\/\d\d\/\d{4}/.test(v)).filter((v, i, arr) => v.includes('..')); });
  log(`  criterios de fecha: ${vals.join(' | ')}`);
  const bien = `01/${M}/${A}..${ult}/${M}/${A}`;
  if (vals.length !== 2 || vals.some((v) => v.replace(/["\s]/g, '') !== bien)) throw new Error(`Fechas del filtro incorrectas: ${vals.join(' | ')} (esperaba ${bien})`);
  await page.getByRole('button', { name: /^Aceptar$/ }).filter({ visible: true }).last().click(); // cierra Filtrar
  await page.waitForTimeout(3000);
  await page.getByRole('button', { name: /^Aceptar$/ }).filter({ visible: true }).last().click(); // ejecuta Transferir
  await page.waitForTimeout(25000);
}

async function exportar(page, destino) {
  await page.locator('[name=SystemDefinedOfficeButton]').first().click();
  await page.waitForTimeout(1500);
  const items = page.getByRole('menuitem').filter({ visible: true });
  const nombres = await items.allInnerTexts();
  log('  menú Office: ' + nombres.join(' / '));
  let it = page.locator('[name="SystemDefinedOfficeButton_Grid_Grid"]').filter({ visible: true });
  if (!(await it.count())) it = items.filter({ hasText: /Exportar a Excel|^\s*Exportar/i });
  if (!(await it.count())) it = items.filter({ hasText: /Intrastat/i });
  if (!(await it.count())) throw new Error('En «Abrir en Microsoft Office» no hay opción de exportar: ' + nombres.join(' / '));
  await it.first().click();
  const [d] = await Promise.all([page.waitForEvent('download', { timeout: 240000 }), page.getByRole('button', { name: /Descargar/ }).filter({ visible: true }).first().click()]);
  await d.saveAs(destino);
}

// Deja en el Excel solo las líneas del mes (la lista de D365 trae todos los meses)
function filtrarExcel(origen, destino, mes) {
  const wb = XLSX.readFile(origen, { cellDates: false }), ws = wb.Sheets[wb.SheetNames[0]];
  const filas = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
  const cab = filas[0].map((x) => String(x).trim());
  const iF = cab.findIndex((x) => /^fecha$/i.test(x));
  if (iF < 0) throw new Error('El Excel no tiene columna Fecha: ' + cab.join(' | '));
  const ymDe = (v) => { if (typeof v === 'number') { const d = new Date(Math.round((v - 25569) * 864e5)); return `${d.getUTCFullYear()}-${p2(d.getUTCMonth() + 1)}`; } const m = /^(\d{2})\/(\d{2})\/(\d{4})/.exec(String(v)); return m ? `${m[3]}-${m[2]}` : ''; };
  const buenas = filas.slice(1).filter((f) => ymDe(f[iF]) === mes);
  const wb2 = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb2, XLSX.utils.aoa_to_sheet([filas[0], ...buenas]), 'Intrastat');
  XLSX.writeFile(wb2, destino);
  return { cab, buenas };
}

// La lista de Intrastat debe mostrar estas columnas; si faltan las añade con «Insertar columnas» (D365 lo recuerda para el usuario)
const COLUMNAS = ['País/región', 'Provincia de origen o destino', 'Código de transacción', 'Transporte'];
async function asegurarColumnas(page) {
  const faltan = async () => { const h = await page.evaluate(() => [...document.querySelectorAll('[role=grid]')[0].querySelectorAll('[role=columnheader]')].map((x) => x.innerText.trim())); return COLUMNAS.filter((c) => !h.includes(c)); };
  const f = await faltan();
  if (!f.length) return;
  log(`  añado columnas a la rejilla: ${f.join(', ')}`);
  await page.locator('button[aria-label="Opciones de cuadrícula"]').first().click();
  await page.getByRole('menuitem', { name: /Insertar columnas/ }).first().click();
  await page.getByRole('button', { name: /^Actualizar$/ }).filter({ visible: true }).last().waitFor({ timeout: 60000 });
  await page.waitForTimeout(8000);
  const posF = await page.evaluate(() => { const i = [...document.querySelectorAll('input')].filter((x) => { const b = x.getBoundingClientRect(); return b.width > 100 && b.x > 1000 && b.y > 90 && b.y < 140; })[0]; if (!i) return null; const b = i.getBoundingClientRect(); return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; });
  if (!posF) throw new Error('No encuentro el cuadro Filtro de «Insertar columnas»');
  for (const c of f) {
    await page.mouse.click(posF.x, posF.y); await page.keyboard.press('Control+A'); await page.keyboard.type(c.split(/[\s/]/)[0], { delay: 20 }); await page.keyboard.press('Enter'); await page.waitForTimeout(7000);
    const pos = await page.evaluate((c) => { // casilla de la fila cuyo campo se llama exactamente c (a la izquierda del texto)
      const cand = [...document.querySelectorAll('*')].filter((e) => e.children.length === 0 && e.innerText?.trim() && e.innerText.trim() !== 'Campo' && e.getBoundingClientRect().x > 1380 && e.getBoundingClientRect().x < 1460 && e.getBoundingClientRect().y > 150 && e.getBoundingClientRect().y < 820);
      const t = cand.find((e) => e.innerText.trim() === c) || cand.find((e) => e.innerText.trim().startsWith(c.split(/[\s/]/)[0]) && /origen|destino/i.test(e.innerText) === /origen|destino/i.test(c)) || cand[0];
      if (!t) return null; const b = t.getBoundingClientRect(); return { x: b.x - 43, y: b.y + b.height / 2, nombre: t.innerText.trim(), cand: cand.map((e) => e.innerText.trim()).join(' / ') };
    }, c);
    if (!pos) { await page.screenshot({ path: path.join(__dirname, 'error-columnas.png') }); throw new Error(`«Insertar columnas» no tiene el campo «${c}»`); }
    log(`    columna «${c}» -> campo «${pos.nombre}» (candidatos: ${pos.cand})`);
    await page.mouse.click(pos.x, pos.y);
    await page.waitForTimeout(800);
  }
  await page.getByRole('button', { name: /^Actualizar$/ }).filter({ visible: true }).last().click();
  await page.waitForTimeout(8000);
  const aun = await faltan();
  if (aun.length) throw new Error(`No consigo añadir las columnas: ${aun.join(', ')}`);
}

async function empresaMes(page, emp, mes) {
  const avisos = [];
  await page.goto(URL(emp.cmp), { waitUntil: 'commit', timeout: 90000 });
  await page.locator('[name=IntrastatTransfer]').first().waitFor({ timeout: 90000 });
  await page.waitForTimeout(6000);
  await page.waitForFunction(() => /Intrastat/.test(document.title), null, { timeout: 60000 }).catch(() => {});
  if (!/Intrastat/.test(await page.title())) throw new Error('no se ve D365 (¿sesión caducada? ejecuta login.js)');
  if (!args.includes('--completo')) { // modo sencillo (por defecto): sin correcciones en D365; transfiere si el mes no está, exporta y guarda el Excel tal cual (solo las líneas del mes)
    const tmp = path.join(__dirname, `tmp_Intrastat_${emp.sigla}.xlsx`), fin = path.join(__dirname, `tmp_Intrastat_${emp.sigla}_mes.xlsx`);
    await exportar(page, tmp);
    let r = filtrarExcel(tmp, fin, mes);
    if (r.buenas.length) log(`  ya hay ${r.buenas.length} línea(s) de ${mes} en D365: no se transfiere otra vez`);
    else {
      log('  transfiriendo…');
      await transferir(page, mes);
      await page.goto(URL(emp.cmp), { waitUntil: 'commit', timeout: 90000 });
      await page.locator('[name=IntrastatTransfer]').first().waitFor({ timeout: 90000 });
      await page.waitForTimeout(6000);
      await exportar(page, tmp);
      r = filtrarExcel(tmp, fin, mes);
    }
    if (!r.buenas.length) { fs.unlinkSync(tmp); fs.unlinkSync(fin); log('  sin operaciones intracomunitarias en el mes'); return { avisos, lineas: 0 }; }
    fs.copyFileSync(fin, path.join(OUT, `D365_${emp.sigla}_Intrastat_${mes}.xlsx`));
    fs.unlinkSync(tmp); fs.unlinkSync(fin);
    log(`  guardado D365_${emp.sigla}_Intrastat_${mes}.xlsx con ${r.buenas.length} línea(s) (tal como sale de D365, sin correcciones)`);
    return { avisos, lineas: r.buenas.length };
  }
  await asegurarColumnas(page);
  const rutaCache =path.join(__dirname, `cache-filas-${emp.sigla}.json`);
  let filas = args.includes('--cache') && fs.existsSync(rutaCache) ? leerJson(rutaCache) : (await recorrer(page)).filter((f) => fechaMes(f.Fecha, mes));
  if (filas.length) fs.writeFileSync(rutaCache, JSON.stringify(filas));
  if (filas.length) log(`  ya hay ${filas.length} línea(s) de ${mes} en D365: no se transfiere otra vez, se sigue con la corrección`);
  else {
    log('  transfiriendo…');
    await transferir(page, mes);
    await page.goto(URL(emp.cmp), { waitUntil: 'commit', timeout: 90000 });
    await page.locator('[name=IntrastatTransfer]').first().waitFor({ timeout: 90000 });
    await page.waitForTimeout(6000);
    filas = (await recorrer(page)).filter((f) => fechaMes(f.Fecha, mes));
    log(`  tras transferir hay ${filas.length} línea(s) de ${mes}`);
    if (!filas.length) { log('  sin operaciones intracomunitarias en el mes'); return { avisos, lineas: 0 }; }
  }
  // qué hay que corregir
  const AR = 'Provincia de origen o destino', TR = 'Código de transacción', TP = 'Transporte', MC = 'Código Intrastat de la mercancía';
  const borrar = [], cambios = [];
  for (const f of filas) {
    const c = clasificarNif(f.NIF, f['País/región']);
    if (c.accion === 'borrar') { borrar.push(f._i); continue; }
    if (c.accion === 'avisar') avisos.push(`fila ${f._i}: ${c.motivo}`);
    if (c.accion === 'cambiar') cambios.push([f._i, 'NIF', c.nif]);
    if (f[AR] !== '18') cambios.push([f._i, AR, '18']);
    if (f[TR] !== '11') cambios.push([f._i, TR, '11']);
    if (f[TP] !== '3') cambios.push([f._i, TP, '3']);
    if (f[MC] !== '31052090') cambios.push([f._i, MC, '31052090']);
  }
  log(`  a corregir: ${cambios.length} celda(s); a borrar (NIF español): ${borrar.length}; avisos: ${avisos.length}`);
  if (cambios.length || borrar.length) {
    await page.locator('[name=SystemDefinedViewEditButton]').first().click(); // modo edición
    await page.waitForTimeout(2500);
  }
  for (const [i, campo, val] of cambios) { await editarCelda(page, i, campo, val); }
  if (cambios.length) {
    const guardar = page.getByRole('button', { name: /^Guardar/ }).filter({ visible: true });
    if (await guardar.count()) { await guardar.first().click(); await page.waitForTimeout(6000); log('  pulsado Guardar'); }
    log('  celdas corregidas y verificadas');
  }
  if (borrar.length && !SIN_BORRAR) {
    for (const i of borrar) { const p = await posCelda(page, i, null); if (!p) throw new Error(`no encuentro la fila ${i} para marcarla`); await page.mouse.click(p.x, p.y); await page.waitForTimeout(350); }
    let sel = (await recorrer(page, true)).map((f) => f._i).sort((a, b) => a - b);
    const esp = [...borrar].sort((a, b) => a - b);
    const sobran = sel.filter((i) => !esp.includes(i));
    if (sobran.length && sobran.length <= 5) { // una fila marcada de más: se desmarca y se vuelve a comprobar
      for (const i of sobran) { const p = await posCelda(page, i, null); if (p) { await page.mouse.click(p.x, p.y); await page.waitForTimeout(400); } }
      sel = (await recorrer(page, true)).map((f) => f._i).sort((a, b) => a - b);
    }
    if (JSON.stringify(sel) !== JSON.stringify(esp)) throw new Error(`Selección distinta de la esperada para borrar: marcadas [${sel}] y esperaba [${esp}]. No se borra nada.`);
    await page.getByRole('button', { name: /Eliminar/ }).first().click();
    await page.getByRole('button', { name: /^Sí$/ }).click();
    await page.waitForTimeout(6000);
    log(`  borradas ${borrar.length} línea(s) con NIF español`);
  }
  await page.goto(URL(emp.cmp), { waitUntil: 'commit', timeout: 90000 });
  await page.locator('[name=IntrastatTransfer]').first().waitFor({ timeout: 90000 });
  await page.waitForTimeout(6000);
  const finales = (await recorrer(page)).filter((f) => fechaMes(f.Fecha, mes));
  finales.filter((f) => f[MC] !== '31052090').forEach((f) => avisos.push(`fila ${f._i} (${f.Fecha}, NIF ${f.NIF}): D365 no admite el código de mercancía 31052090; ponlo a mano`));
  const mal = finales.filter((f) => f[AR] !== '18' || f[TR] !== '11' || f[TP] !== '3' || clasificarNif(f.NIF, f['País/región']).accion === 'borrar');
  if (mal.length && !SIN_BORRAR) throw new Error(`Tras corregir quedan ${mal.length} línea(s) sin corregir: ${mal.map((f) => `fila ${f._i} [prov=${f[AR]} trans=${f[TR]} transp=${f[TP]} merc=${f[MC]} nif=${f.NIF} pais=${f['País/región']} fecha=${f.Fecha}]`).join('; ')}`);
  const tmp = path.join(__dirname, `tmp_Intrastat_${emp.sigla}.xlsx`), fin = path.join(__dirname, `tmp_Intrastat_${emp.sigla}_mes.xlsx`);
  await exportar(page, tmp);
  const { buenas } = filtrarExcel(tmp, fin, mes);
  if (buenas.length !== finales.length) throw new Error(`El Excel trae ${buenas.length} línea(s) del mes y en D365 hay ${finales.length}`);
  fs.copyFileSync(fin, path.join(OUT, `D365_${emp.sigla}_Intrastat_${mes}.xlsx`));
  fs.unlinkSync(tmp); fs.unlinkSync(fin);
  log(`  guardado D365_${emp.sigla}_Intrastat_${mes}.xlsx con ${buenas.length} línea(s)`);
  return { avisos, lineas: buenas.length };
}

(async () => {
  await esperarCandado();
  process.on('exit', soltarCandado);
  const hoy = new Date(), ant = new Date(hoy.getFullYear(), hoy.getMonth() - 1, 1);
  const mes = MES_ARG || `${ant.getFullYear()}-${p2(ant.getMonth() + 1)}`;
  log(`=== Inicio · mes ${mes}${FORZAR ? ' · FORZAR' : ''}${SIN_BORRAR ? ' · SIN BORRAR' : ''}`);
  const empresas = leerJson(path.join(__dirname, 'empresas.json')).filter((e) => SIGLAS.includes(e.sigla));
  let cfg = {}; try { cfg = leerJson(path.join(OUT, 'config.json')); } catch { log('Sin config.json en la carpeta de salida'); }
  const rutaEstado = path.join(OUT, 'estado.json');
  let estado = {}; try { estado = leerJson(rutaEstado); } catch { /* primera vez */ }
  estado.hechos ??= {};
  const ctx = await chromium.launchPersistentContext(path.join(__dirname, 'perfil-d365'), { channel: 'chrome', headless: true, viewport: { width: 1800, height: 1300 }, acceptDownloads: true });
  const fallos = [], notas = [];
  try {
    const page = ctx.pages()[0] ?? (await ctx.newPage());
    for (const emp of empresas) {
      if (SOLO_EMP && emp.sigla !== SOLO_EMP) continue;
      const clave = `INTRA|${emp.sigla}|${mes}`;
      if (!FORZAR && !cfg.empresas?.[emp.cif]?.auto) { log(`${emp.sigla}: descarga automática desactivada · no se hace nada`); continue; }
      if (!FORZAR && estado.hechos[clave]) { log(`${emp.sigla} ${mes}: ya hecho el ${estado.hechos[clave]} · no se repite`); continue; }
      log(`${emp.sigla} ${mes}`);
      try {
        const r = await empresaMes(page, emp, mes);
        if (!SIN_BORRAR) estado.hechos[clave] = new Date().toISOString();
        r.avisos.forEach((a) => notas.push(`${emp.sigla}: ${a}`));
      } catch (e) { fallos.push({ empresa: emp.sigla, mes, error: e.message.split('\n')[0] }); log(`  ERROR: ${e.message.split('\n')[0]}`); await cancelarCuadros(page).catch(() => {}); }
    }
  } finally { await ctx.close(); }
  estado.intrastat = { fecha: new Date().toISOString(), mes, errores: fallos.length, fallos, notas };
  try { fs.writeFileSync(rutaEstado, JSON.stringify(estado, null, 1)); } catch (e) { log('No se pudo escribir estado.json: ' + e.message); }
  if (fallos.length || notas.length) avisarPorCorreo(`Intrastat D365 ${mes}: revisar`, [...fallos.map((f) => `FALLO ${f.empresa}: ${f.error}`), ...notas].join('\n'));
  log(`=== Fin · errores: ${fallos.length} · avisos: ${notas.length}`);
  process.exit(fallos.length ? 1 : 0);
})().catch((e) => { log('ERROR general: ' + e.message); process.exit(1); });
