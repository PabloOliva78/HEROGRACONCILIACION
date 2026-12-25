// Sumas y saldos de D365 (pantalla «Saldo de comprobación»): del 1 de enero de un ejercicio al último día de un mes, de una empresa. Lo exporta a Excel y lo guarda en <salida>\sumas
// como D365_<SIGLA>_SumasSaldos_<AAAA>-<MM>.xlsx, donde la app lo recoge («Recoger ahora») y lo incorpora al balance de sumas y saldos. Solo consulta: no cambia nada en D365.
// Uso: node sumas.js --empresa=HER --ejercicio=2026 --periodo=11      (periodo = mes 01..12 hasta el que se saca el saldo)
const { chromium } = require('playwright-core');
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const OUT = path.join(process.env.D365_OUT || 'G:\\Mi unidad\\LIBROS IVA D365', 'sumas');
const LOG = path.join(__dirname, 'registro.log');
const LOCK = path.join(__dirname, 'semanal.lock'); // el mismo candado que los demás scripts de D365: comparten el perfil de Chrome
const args = process.argv.slice(2);
const arg = (n) => (args.find((a) => a.startsWith(`--${n}=`)) || '').slice(n.length + 3);
const p2 = (n) => String(n).padStart(2, '0');
const log = (m) => { const l = `${new Date().toISOString()} [sumas] ${m}`; console.log(l); try { fs.appendFileSync(LOG, l + '\n'); } catch { /* sin log */ } };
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
  const EJ = Number(arg('ejercicio')), MES = Number(arg('periodo'));
  if (!(EJ > 2000 && EJ < 2100) || !(MES >= 1 && MES <= 12)) throw new Error('ejercicio o periodo no válidos');
  const cod = arg('empresa').toUpperCase();
  const emp = JSON.parse(fs.readFileSync(path.join(__dirname, 'empresas.json'), 'utf8').replace(/^\uFEFF/, '')).find((x) => x.sigla === cod || String(x.cif).toUpperCase() === cod);
  if (!emp) throw new Error('empresa no encontrada en empresas.json: ' + cod);
  const desde = `01/01/${EJ}`, hasta = `${p2(new Date(EJ, MES, 0).getDate())}/${p2(MES)}/${EJ}`;
  await esperarCandado();
  process.on('exit', soltarCandado);
  log(`=== Inicio · ${emp.sigla} · ${desde} a ${hasta}`);
  fs.mkdirSync(OUT, { recursive: true });
  let errores = 0;
  const ctx = await chromium.launchPersistentContext(path.join(__dirname, 'perfil-d365'), { channel: 'chrome', headless: true, viewport: { width: 1800, height: 950 }, acceptDownloads: true });
  try {
    const page = ctx.pages()[0] ?? (await ctx.newPage());
    await page.goto(`https://herogra.operations.dynamics.com/?cmp=${emp.cmp}&mi=LedgerTrialBalanceListPage`, { waitUntil: 'commit', timeout: 90000 });
    await page.waitForFunction(() => /comprobaci/i.test(document.title), null, { timeout: 90000 }).catch(() => {});
    if (!/comprobaci/i.test(await page.title())) throw new Error('no se ve D365 (¿sesión caducada? ejecuta login.js)');
    await page.getByRole('button', { name: /^Mostrar saldos$/ }).waitFor({ timeout: 60000 });
    await page.waitForTimeout(4000);
    // Antes de sacar los saldos se pulsa «Actualizar saldos» (D365 los guarda calculados y se quedan viejos): bloquea la pantalla mientras trabaja, se espera a que termine
    const edad = async () => { await page.locator('[name=GeneralLedgerBalanceUpdateBalance]').click(); await page.waitForTimeout(2000); const t = (await page.locator('body').innerText().catch(() => '')).match(/Saldos hace[^\n]*/)?.[0] ?? '(sin dato)'; return t; };
    const antes = await edad();
    await page.locator('[name=UpdateButton]').click({ timeout: 20000 });
    await page.waitForTimeout(3000);
    await page.waitForFunction(() => { const b = document.getElementById('ShellBlockingDiv'); return !b || b.offsetParent === null || getComputedStyle(b).display === 'none'; }, null, { timeout: 900000 });
    await page.waitForTimeout(3000);
    const despues = await edad();
    log(`  actualizar saldos: antes «${antes}» · después «${despues}»`);
    if (!/hace\s+[01]\s+minuto/i.test(despues)) throw new Error('D365 no ha actualizado los saldos (sigue en «' + despues + '»)');
    const fijar = async (nombre, valor) => {
      const c = page.locator(`input[name=${nombre}]`).first();
      await c.click(); await page.keyboard.press('Control+A'); await page.keyboard.type(valor); await page.keyboard.press('Tab'); await page.waitForTimeout(1000);
    };
    await fijar('StartDate', desde); await fijar('EndDate', hasta);
    const leer = async (n) => (await page.locator(`input[name=${n}]`).first().inputValue().catch(() => '')).trim();
    const [d1, d2] = [await leer('StartDate'), await leer('EndDate')];
    log(`  fechas en pantalla: ${d1} a ${d2}`);
    if (d1 !== desde || d2 !== hasta) throw new Error(`las fechas no se han puesto bien (${d1} / ${d2}, esperaba ${desde} / ${hasta})`);
    await page.getByRole('button', { name: /^Mostrar saldos$/ }).click();
    await page.waitForFunction(() => document.querySelectorAll('[role=row]').length > 4, null, { timeout: 120000 });
    await page.waitForTimeout(8000);
    const aviso = await page.locator('body').innerText().then((t) => (/Saldos hace [^\n]+/.exec(t) || [''])[0]).catch(() => '');
    if (aviso) log('  D365 dice: ' + aviso);
    await page.getByRole('button', { name: /Abrir en Microsoft Office/ }).filter({ visible: true }).last().click();
    await page.getByRole('menuitem', { name: /Saldo de comprobación/ }).or(page.getByRole('button', { name: /^Saldo de comprobación$/ }).filter({ visible: true })).last().click();
    const [dl] = await Promise.all([page.waitForEvent('download', { timeout: 180000 }), page.getByRole('button', { name: /Descargar/ }).filter({ visible: true }).first().click()]);
    const tmp = path.join(OUT, `tmp_${emp.sigla}.xlsx`);
    await dl.saveAs(tmp);
    const filas = XLSX.utils.sheet_to_json(XLSX.readFile(tmp).Sheets[XLSX.readFile(tmp).SheetNames[0]], { header: 1, defval: null });
    if (!/^MainAccount$/i.test(String(filas[0]?.[0] ?? '')) || filas.length < 3) throw new Error(`el Excel no parece un saldo de comprobación (${filas.length} filas)`);
    const dst = path.join(OUT, `D365_${emp.sigla}_SumasSaldos_${EJ}-${p2(MES)}.xlsx`);
    fs.copyFileSync(tmp, dst); fs.unlinkSync(tmp);
    log(`  guardado ${path.basename(dst)} · ${filas.length - 1} cuentas`);
  } catch (e) {
    errores++; log('  ERROR: ' + e.message.split('\n')[0]);
    try { await ctx.pages()[0]?.screenshot({ path: path.join(__dirname, 'error-sumas.png') }); } catch { /* sin captura */ }
  } finally { await ctx.close(); soltarCandado(); }
  log(`=== Fin · errores: ${errores}`);
  process.exit(errores ? 1 : 0);
})().catch((e) => { log('ERROR general: ' + e.message); soltarCandado(); process.exit(1); });


