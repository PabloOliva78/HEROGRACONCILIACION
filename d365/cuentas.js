// Informe «Lista de transacciones contables» de D365 de las cuentas 465, 470, 472, 475, 476, 477, 631, 640 y 642: cada lunes saca el de la semana anterior (lunes a domingo)
// de cada empresa y lo guarda en PDF en la carpeta de salida (…\cuentas), donde la app lo recoge y reparte los asientos a las pestañas de cada cuenta.
// Uso: node cuentas.js [--empresa=HER] [--desde=AAAA-MM-DD --hasta=AAAA-MM-DD] [--fecha=AAAA-MM-DD]
const { chromium } = require('playwright-core');
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const OUT = path.join(process.env.D365_OUT || 'G:\\Mi unidad\\LIBROS IVA D365', 'cuentas');
const LOG = path.join(__dirname, 'registro.log');
const LOCK = path.join(__dirname, 'semanal.lock'); // el mismo candado que los libros de IVA: comparten el perfil de Chrome
const args = process.argv.slice(2);
const arg = (n) => (args.find((a) => a.startsWith(`--${n}=`)) || '').slice(n.length + 3);
const SOLO_EMP = arg('empresa').toUpperCase().split(',').filter(Boolean); // --empresa=HER o --empresa=MAX,LYS,GRU
const MAXPAG = Number(arg('maxpag')) || 2000; // más páginas que esto = algo va mal con el filtro de cuentas
const ANADIR = ['465*', '470*', '472*', '475*', '476*', '477*', '631*', '640*', '642*']; // cuentas que deben estar en el filtro de D365; si faltan, se añaden a las que ya haya
// además, las que tenía la empresa antes de una descarga puntual (descargar-472-477.js), por si aquella no llegó a restaurarlas
const delaEmpresa = (sigla) => { try { return String(JSON.parse(fs.readFileSync(path.join(__dirname, 'filtros-originales.json'), 'utf8'))[sigla] || '').split(',').filter(Boolean); } catch { return []; } };
const URL = (cmp) => `https://herogra.operations.dynamics.com/?cmp=${cmp}&mi=DefaultDashboard`; // se parte del panel y se llega al informe con el buscador de páginas

const log = (m) => { const l = `${new Date().toISOString()} [cuentas] ${m}`; console.log(l); try { fs.appendFileSync(LOG, l + '\n'); } catch { /* sin log */ } };
const p2 = (n) => String(n).padStart(2, '0');
const iso = (d) => `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`;
const dmy = (d) => `${p2(d.getDate())}/${p2(d.getMonth() + 1)}/${d.getFullYear()}`;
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

// Semana anterior: del lunes al domingo que preceden a hoy
function semanaAnterior(hoy) {
  const dom = new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate());
  dom.setDate(dom.getDate() - (dom.getDay() === 0 ? 7 : dom.getDay()));
  const lun = new Date(dom); lun.setDate(lun.getDate() - 6);
  return { lun, dom };
}

// Deja en «Registros que incluir» las cuentas del filtro guardado en D365 más las de ANADIR (no quita ninguna)
async function ponerCuentas(page, sigla) {
  const filtrar = page.locator('[name=QuerySelectButton]');
  if (!(await filtrar.isVisible().catch(() => false))) await page.getByRole('button', { name: 'Registros que incluir' }).click({ timeout: 20000 });
  await filtrar.click({ timeout: 20000 });
  await page.locator('[name=OkButton]').waitFor({ state: 'visible', timeout: 60000 });
  await page.waitForTimeout(3000);
  const campos = page.locator('input[aria-label="Campo"]');
  let i = -1;
  for (let k = 0; k < (await campos.count()) && i < 0; k++) if ((await campos.nth(k).inputValue()) === 'Cuenta principal') i = k;
  if (i < 0) throw new Error('El filtro de D365 no tiene la línea «Cuenta principal»: hay que ponerla a mano en esta empresa');
  const criterio = page.locator('input[aria-label="Criterios"]').nth(i);
  const actual = (await criterio.inputValue()).split(',').map((s) => s.trim()).filter(Boolean);
  if (!actual.length) throw new Error('El filtro de cuentas de D365 está vacío en esta empresa: hay que ponerlo a mano');
  const faltan = [...new Set([...ANADIR, ...delaEmpresa(sigla)])].filter((c) => !actual.includes(c));
  if (!faltan.length) { await page.locator('[name=CancelButton]').click(); }
  else {
    const nuevo = [...actual, ...faltan].sort().join(',');
    await criterio.click(); await page.keyboard.press('Control+A'); await page.keyboard.type(nuevo, { delay: 30 }); await page.keyboard.press('Tab');
    await page.waitForTimeout(1500);
    const puesto = await criterio.inputValue();
    if (puesto !== nuevo) throw new Error(`El filtro de cuentas no ha quedado bien escrito: ${puesto}`);
    log(`  filtro de cuentas: ${actual.join(',')} → ${nuevo}`);
    await page.locator('[name=OkButton]').click();
  }
  await page.locator('[name=OkButton]').waitFor({ state: 'hidden', timeout: 60000 });
  await page.waitForTimeout(2000);
}

// Genera el informe de una empresa y lo descarga a `destino` (Excel). La parte de pantallas de D365 se completa con lo que descubre la sonda.
async function generarInforme(page, emp, desde, hasta, destino) {
  const quitarEncuesta = () => page.evaluate(() => document.getElementById('obf-FloodgateDynamicUxContainer')?.remove()).catch(() => {}); // la encuesta de Microsoft tapa el botón Aceptar
  const fecha = async (nombre, valor) => { const c = page.locator(`input[name=${nombre}]`); await c.click(); await page.keyboard.press('Control+A'); await page.keyboard.type(valor); await page.keyboard.press('Tab'); };
  await page.goto(URL(emp.cmp), { waitUntil: 'commit', timeout: 90000 });
  const buscador = page.locator('input[name=NavigationSearchBox_searchBoxInput]');
  await buscador.waitFor({ state: 'visible', timeout: 120000 });
  await page.waitForTimeout(8000);
  const TXT = 'Lista de transacciones contables';
  for (let i = 0; i < 3; i++) { // a veces D365 pierde las primeras letras: se comprueba lo escrito
    await buscador.click(); await page.waitForTimeout(1500);
    await page.keyboard.press('Control+A'); await page.keyboard.type(TXT, { delay: 70 });
    if ((await buscador.inputValue()) === TXT) break;
  }
  const opcion = page.getByRole('option', { name: /^Lista de transacciones contables Contabilidad/i }).first();
  await opcion.waitFor({ state: 'visible', timeout: 30000 });
  await opcion.click();
  await page.locator('input[name=Fld2_1]').waitFor({ state: 'visible', timeout: 60000 });
  await page.waitForTimeout(1500);
  await fecha('Fld2_1', desde); await fecha('Fld3_1', hasta);
  const v = [await page.locator('input[name=Fld2_1]').inputValue(), await page.locator('input[name=Fld3_1]').inputValue()];
  if (v[0] !== desde || v[1] !== hasta) throw new Error(`Fechas del cuadro inesperadas: ${v.join(' - ')}`);
  await quitarEncuesta();
  await ponerCuentas(page, emp.sigla);
  await quitarEncuesta();
  // Destino de impresión: Archivo › Microsoft Excel (igual que pendientes.js). D365 baja el Excel directamente, sin visor de PDF.
  const val = async (n) => (await page.locator(`input[name=${n}]`).first().inputValue().catch(() => '')).trim();
  if (!/\.xlsx/i.test(await val('PrintDestination'))) {
    await page.getByText('Cambiar', { exact: true }).first().click(); await page.waitForTimeout(3000);
    const pos = await page.evaluate(() => { const e = [...document.querySelectorAll('input')].find((x) => x.offsetParent && x.value === 'Archivo'); if (!e) return null; const r = e.getBoundingClientRect(); return { x: r.x + r.width / 2, y: r.y + r.height / 2 }; });
    if (!pos) throw new Error('no veo la opción «Archivo» del destino de impresión');
    await page.mouse.click(pos.x, pos.y); await page.waitForTimeout(4500);
    const nom = page.locator('input[name=FileName]').filter({ visible: true }).first();
    await nom.click(); await page.keyboard.type('TransContables'); await page.keyboard.press('Tab'); await page.waitForTimeout(1000);
    const fmt = page.locator('input[name=FileFormat]'); await fmt.click(); await page.waitForTimeout(1000);
    await page.getByText('Microsoft Excel', { exact: true }).filter({ visible: true }).last().click(); await page.waitForTimeout(1000);
    await page.getByRole('button', { name: /^Aceptar$/ }).filter({ visible: true }).last().click(); await page.waitForTimeout(3500);
  }
  log(`  destino: ${await val('PrintDestination')}`);
  if (!/\.xlsx/i.test(await val('PrintDestination'))) throw new Error('el destino no quedó en Excel');
  await quitarEncuesta();
  // con las 472 / 477 el informe tarda mucho: hasta 25 minutos esperando la descarga
  const [dl] = await Promise.all([page.waitForEvent('download', { timeout: 1500000 }), page.locator('[name=CommandButton]').click({ timeout: 20000 })]);
  await dl.saveAs(destino);
  const wb = XLSX.readFile(destino), filas = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: null });
  if (filas.length < 2) { fs.unlinkSync(destino); log('  sin movimientos en esas fechas: no se guarda el Excel'); return false; }
  log(`  Excel ${filas.length} filas`);
}

(async () => {
  const hoy = arg('fecha') ? new Date(arg('fecha') + 'T12:00:00') : new Date();
  const sem = semanaAnterior(hoy);
  const desde = arg('desde') ? new Date(arg('desde') + 'T12:00:00') : sem.lun, hasta = arg('hasta') ? new Date(arg('hasta') + 'T12:00:00') : sem.dom;
  log(`=== Inicio · del ${iso(desde)} al ${iso(hasta)}`);
  fs.mkdirSync(OUT, { recursive: true });
  const empresas = JSON.parse(fs.readFileSync(path.join(__dirname, 'empresas.json'), 'utf8').replace(/^﻿/, '')).filter((e) => !SOLO_EMP.length || SOLO_EMP.includes(e.sigla));
  await esperarCandado();
  const ctx = await chromium.launchPersistentContext(path.join(__dirname, 'perfil-d365'), { channel: 'chrome', headless: true, viewport: { width: 1800, height: 900 }, acceptDownloads: true });
  let errores = 0;
  try {
    const page = ctx.pages()[0] ?? (await ctx.newPage());
    // un rango manual de más de 13 meses se pide por años naturales: cada informe es más pequeño, tarda menos y, si D365 se cuelga, solo se repite ese año (2 intentos)
    const trozos = [];
    if (arg('desde') && (hasta - desde) / 864e5 > 400) { let a = new Date(desde); while (a <= hasta) { let b = new Date(a.getFullYear(), 11, 31, 12); if (b > hasta) b = new Date(hasta); trozos.push([new Date(a), b]); a = new Date(b.getFullYear() + 1, 0, 1, 12); } } else trozos.push([desde, hasta]);
    for (const emp of empresas) {
      for (const [d0, d1] of trozos) {
        const dest = path.join(OUT, `D365_${emp.sigla}_Cuentas_${iso(d0)}_${iso(d1)}.xlsx`);
        // Con fechas pedidas (botón «Ejecutar ahora» de la app) se vuelve a bajar siempre: puede haber apuntes nuevos en D365. Solo la tarea semanal, sin fechas, no repite.
        if (fs.existsSync(dest) && !(arg('desde') || arg('hasta'))) { log(`${emp.sigla}: ya existe ${path.basename(dest)} · no se repite`); continue; }
        for (let intento = 1; intento <= 2; intento++) {
          try {
            log(`${emp.sigla}: ${dmy(d0)} a ${dmy(d1)}${intento > 1 ? ' (reintento)' : ''}`);
            if (await generarInforme(page, emp, dmy(d0), dmy(d1), dest) !== false) log(`  guardado: ${path.basename(dest)}`);
            break;
          } catch (e) { log(`  ERROR: ${e.message.split('\n')[0]}`); try { await page.screenshot({ path: path.join(__dirname, 'error-cuentas.png') }); } catch { /* sin captura */ } if (intento === 2) errores++; }
        }
      }
    }
  } finally {
    await ctx.close();
    soltarCandado();
  }
  try { require('./aviso').avisar('Cuentas contables D365', { ok: !errores, texto: errores ? `${errores} empresas con error: mira registro.log` : `Informes de ${empresas.length} empresas descargados` }); } catch { /* sin aviso */ }
  log(`=== Fin · errores: ${errores}`);
  process.exit(errores ? 1 : 0);
})().catch((e) => { log(`ERROR general: ${e.message}`); soltarCandado(); try { require('./aviso').avisar('Cuentas contables D365', { ok: false, texto: 'Error general: ' + e.message }); } catch { /* sin aviso */ } process.exit(1); });
