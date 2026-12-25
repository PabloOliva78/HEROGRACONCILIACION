// Transacciones de proveedor pendientes de liquidar (D365: Proveedores › Consultas e informes › «Informe de transacciones de proveedor», con «Incluir transacciones: Abrir»).
// Lo saca a Excel con la fecha de vencimiento desde 01/01/2001 hasta el último día del mes del periodo y lo guarda en <salida>\pendientes como D365_<SIGLA>_PendientesProveedores_<AAAA>-<MM>.xlsx.
// Solo consulta: no cambia nada en D365 (solo el destino/filtro del informe, que D365 recuerda para el usuario).
// Uso: node pendientes.js --empresa=HER --periodo=2026-11
const { chromium } = require('playwright-core');
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const OUT = path.join(process.env.D365_OUT || 'G:\\Mi unidad\\LIBROS IVA D365', 'pendientes');
const LOG = path.join(__dirname, 'registro.log');
const LOCK = path.join(__dirname, 'semanal.lock');
const args = process.argv.slice(2);
const arg = (n) => (args.find((a) => a.startsWith(`--${n}=`)) || '').slice(n.length + 3);
const p2 = (n) => String(n).padStart(2, '0');
const log = (m) => { const l = `${new Date().toISOString()} [pendientes] ${m}`; console.log(l); try { fs.appendFileSync(LOG, l + '\n'); } catch { /* sin log */ } };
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

(async () => {
  const m = /^(\d{4})-(\d{2})$/.exec(arg('periodo'));
  if (!m) throw new Error('periodo no válido (AAAA-MM)');
  const EJ = Number(m[1]), MES = Number(m[2]);
  const cod = arg('empresa').toUpperCase();
  const emp = JSON.parse(fs.readFileSync(path.join(__dirname, 'empresas.json'), 'utf8').replace(/^\uFEFF/, '')).find((x) => x.sigla === cod || String(x.cif).toUpperCase() === cod);
  if (!emp) throw new Error('empresa no encontrada en empresas.json: ' + cod);
  const hasta = `${p2(new Date(EJ, MES, 0).getDate())}/${p2(MES)}/${EJ}`;
  await esperarCandado();
  process.on('exit', soltarCandado);
  log(`=== Inicio · ${emp.sigla} · pendientes hasta ${hasta}`);
  fs.mkdirSync(OUT, { recursive: true });
  let errores = 0;
  const ctx = await chromium.launchPersistentContext(path.join(__dirname, 'perfil-d365'), { channel: 'chrome', headless: true, viewport: { width: 1800, height: 950 }, acceptDownloads: true });
  try {
    const page = ctx.pages()[0] ?? (await ctx.newPage());
    await page.goto(`https://herogra.operations.dynamics.com/?cmp=${emp.cmp}&mi=DefaultDashboard`, { waitUntil: 'commit', timeout: 90000 });
    await page.waitForFunction(() => document.querySelector('[name=NavigationSearchBox_searchBoxInput]') || /Finance and Operations/.test(document.title), null, { timeout: 90000 }).catch(() => {});
    await page.waitForTimeout(12000);
    // Se abre el informe desde el buscador de páginas (el elemento de menú no tiene un nombre de URL conocido)
    await page.keyboard.press('Control+/'); await page.waitForTimeout(1200);
    await page.keyboard.type('Informe de transacciones de proveedor', { delay: 40 }); await page.waitForTimeout(5000);
    const primero = (await page.locator('body').innerText()).split('\n').map((x) => x.trim()).filter(Boolean);
    const i0 = primero.indexOf('Informe de transacciones de proveedor');
    if (i0 < 0 || !/^Proveedores > Consultas e informes$/.test(primero[i0 + 1] ?? '')) throw new Error('no encuentro el informe en el buscador de D365 (¿sesión caducada? ejecuta login.js)');
    await page.keyboard.press('Enter'); // el primer resultado es el informe
    await page.getByText('Incluir transacciones', { exact: false }).first().waitFor({ timeout: 60000 });
    await page.waitForTimeout(2000);
    const val = async (n) => (await page.locator(`input[name=${n}]`).first().inputValue().catch(() => '')).trim();
    log(`  parámetros: incluir transacciones «${await val('Fld3_1')}»`);
    if (!/^abrir$/i.test(await val('Fld3_1'))) throw new Error('«Incluir transacciones» no está en «Abrir»');
    // Destino: Archivo › Microsoft Excel
    if (!/\.xlsx/i.test(await val('PrintDestination'))) {
      await page.getByText('Cambiar', { exact: true }).first().click(); await page.waitForTimeout(3000);
      // las opciones de destino son campos de texto con ese valor: se pulsa «Archivo» por su posición (ventana fija 1800x950)
      const pos = await page.evaluate(() => { const e = [...document.querySelectorAll('input')].find((x) => x.offsetParent && x.value === 'Archivo'); if (!e) return null; const r = e.getBoundingClientRect(); return { x: r.x + r.width / 2, y: r.y + r.height / 2 }; });
      if (!pos) throw new Error('no veo la opción «Archivo» del destino');
      await page.mouse.click(pos.x, pos.y); await page.waitForTimeout(4500);
      const nom = page.locator('input[name=FileName]').filter({ visible: true }).first();
      await nom.click(); await page.keyboard.type('TransProveedor'); await page.keyboard.press('Tab'); await page.waitForTimeout(1000);
      const fmt = page.locator('input[name=FileFormat]'); await fmt.click(); await page.waitForTimeout(1000);
      await page.getByText('Microsoft Excel', { exact: true }).filter({ visible: true }).last().click(); await page.waitForTimeout(1000);
      await page.getByRole('button', { name: /^Aceptar$/ }).filter({ visible: true }).last().click(); await page.waitForTimeout(3500);
    }
    log(`  destino: ${await val('PrintDestination')}`);
    if (!/\.xlsx/i.test(await val('PrintDestination'))) throw new Error('el destino no quedó en Excel');
    // Fecha de vencimiento: de 01/01/2001 al último día del mes del periodo
    await page.getByText('Registros que incluir', { exact: true }).filter({ visible: true }).first().click(); await page.waitForTimeout(2500);
    // el campo del rango de «Fecha de vencimiento» se ve en la propia sección (valor tipo "01/01/2001" .. "31/10/2026")
    await page.getByText('Filtrar', { exact: true }).filter({ visible: true }).first().click(); await page.waitForTimeout(4000);
    // en el cuadro de filtro, la fila «Fecha de vencimiento» tiene su casilla «Criterios»
    const marca = await page.evaluate(() => {
      const campos = [...document.querySelectorAll('input[aria-label="Campo"]')].filter((x) => x.offsetParent), crit = [...document.querySelectorAll('input[aria-label="Criterios"]')].filter((x) => x.offsetParent);
      const i = campos.findIndex((x) => /Fecha de vencimiento/i.test(x.value)); if (i < 0 || !crit[i]) return false; crit[i].setAttribute('data-fv', '1'); return true;
    });
    if (!marca) throw new Error('no encuentro «Fecha de vencimiento» en el filtro');
    const campo = page.locator('input[data-fv="1"]');
    await campo.click(); await page.keyboard.press('Control+A'); await page.keyboard.type(`01/01/2001..${hasta}`); await page.keyboard.press('Tab'); await page.waitForTimeout(2000);
    const puesto = await campo.inputValue(); log(`  fecha de vencimiento: ${puesto}`);
    if (!puesto.includes(hasta)) throw new Error(`la fecha no se puso bien («${puesto}», esperaba hasta ${hasta})`);
    await page.getByRole('button', { name: /^Aceptar$/ }).filter({ visible: true }).last().click(); await page.waitForTimeout(3500);
    const [dl] = await Promise.all([
      page.waitForEvent('download', { timeout: 300000 }),
      page.getByRole('button', { name: /^Aceptar$/ }).filter({ visible: true }).last().click(),
    ]);
    const tmp = path.join(OUT, `tmp_${emp.sigla}.xlsx`);
    await dl.saveAs(tmp);
    const wb = XLSX.readFile(tmp), filas = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: null });
    if (filas.length < 2) throw new Error(`el Excel viene vacío (${filas.length} filas)`);
    // ORIGINAL: tal como lo da D365, en <pendientes>\original, con fecha y hora en el nombre y nunca se sobrescribe (en Google Drive la marca de solo lectura no se conserva) (puede pedirlo un tercero).
    // COPIA DE TRABAJO: <pendientes>\trabajo, para ir haciendo modificaciones; si ya existe no se pisa (guarda lo ya modificado).
    const dirOrig = path.join(OUT, 'original'), dirTrab = path.join(OUT, 'trabajo');
    fs.mkdirSync(dirOrig, { recursive: true }); fs.mkdirSync(dirTrab, { recursive: true });
    const d = new Date(), sello = `${d.getFullYear()}${p2(d.getMonth() + 1)}${p2(d.getDate())}-${p2(d.getHours())}${p2(d.getMinutes())}`;
    const base = `D365_${emp.sigla}_PendientesProveedores_${EJ}-${p2(MES)}`;
    const orig = path.join(dirOrig, `${base}_${sello}.xlsx`);
    fs.copyFileSync(tmp, orig);
    const trab = path.join(dirTrab, `${base}.xlsx`);
    if (fs.existsSync(trab)) log(`  la copia de trabajo ya existe y no se toca: ${path.basename(trab)}`);
    else { fs.copyFileSync(tmp, trab); log(`  copia de trabajo: trabajo\\${path.basename(trab)}`); }
    fs.unlinkSync(tmp);
    log(`  guardado original ${path.basename(orig)} · ${filas.length} filas`);
  } catch (e) {
    errores++; log('  ERROR: ' + e.message.split('\n')[0]);
    try { await ctx.pages()[0]?.screenshot({ path: path.join(__dirname, 'error-pendientes.png') }); } catch { /* sin captura */ }
  } finally { await ctx.close(); soltarCandado(); }
  log(`=== Fin · errores: ${errores}`);
  process.exit(errores ? 1 : 0);
})().catch((e) => { log('ERROR general: ' + e.message); soltarCandado(); process.exit(1); });
