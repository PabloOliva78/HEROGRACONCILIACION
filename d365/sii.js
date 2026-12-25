// Libros registro del SII de la AEAT (facturas emitidas y recibidas) de una empresa: entra en la Sede con el certificado de esa empresa (elegido por una regla de Chrome
// que fija aeat-certificado.ps1), pone ejercicio y periodo, deja vacío el Nº de serie, pulsa Buscar y «Exportacion sin Limite», y guarda el CSV en <salida>\sii.
// Solo CONSULTA: no da de alta, modifica ni anula ninguna factura. Al terminar quita la regla del certificado.
// Uso: node sii.js --empresa=HER [--ejercicio=2026] [--periodo=11] [--libro=E|R]      (sin --libro: emitidas y recibidas)
const { chromium } = require('playwright-core');
const AdmZip = require('adm-zip');
const { execFileSync } = require('child_process');
const fs = require('fs');
const path = require('path');

const OUT = path.join(process.env.D365_OUT || 'G:\\Mi unidad\\LIBROS IVA D365', 'sii');
const LOG = path.join(__dirname, 'registro.log');
const LOCK = path.join(__dirname, 'sii.lock');
const args = process.argv.slice(2);
const arg = (n) => (args.find((a) => a.startsWith(`--${n}=`)) || '').slice(n.length + 3);
const p2 = (n) => String(n).padStart(2, '0');
const hoy = new Date();
const EJ = arg('ejercicio') || String(hoy.getFullYear()), PER = arg('periodo') || p2(hoy.getMonth() + 1), SOLO = arg('libro').toUpperCase();
const log = (m) => { const l = `${new Date().toISOString()} [sii] ${m}`; console.log(l); try { fs.appendFileSync(LOG, l + '\n'); } catch { /* sin log */ } };
const PS = path.join(__dirname, 'aeat-certificado.ps1');
const regla = (...a) => execFileSync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', PS, ...a], { encoding: 'utf8' }).trim();
const LIBROS = [
  { id: 'E', nombre: 'Emitidas', serv: 'SvFExpedidasQuery', pref: 'FLFE', serie: 'FLFE_SERIENUM_FAC_EMI' },
  { id: 'R', nombre: 'Recibidas', serv: 'SvFRecibidasQuery', pref: 'FLFR', serie: 'FLFR_SERIENUM_FAC_EMI' },
];

(async () => {
  if (!/^\d{4}$/.test(EJ) || !/^(0[1-9]|1[0-2]|[1-4]T)$/.test(PER)) throw new Error('ejercicio o periodo no válidos');
  const cod = arg('empresa').toUpperCase();
  let emp = null;
  try { emp = JSON.parse(fs.readFileSync(path.join(__dirname, 'empresas.json'), 'utf8').replace(/^\uFEFF/, '')).find((x) => x.sigla === cod || String(x.cif).toUpperCase() === cod); } catch { /* sin lista */ }
  if (!emp && /^[A-Z]\d{7}[A-Z0-9]$/.test(cod)) emp = { sigla: cod, cif: cod }; // empresas que no están en D365 (Fertinova): se pide por CIF
  if (!emp) throw new Error('empresa no encontrada: ' + cod);
  if (fs.existsSync(LOCK)) { const pid = Number(fs.readFileSync(LOCK, 'utf8')); let vivo = false; try { process.kill(pid, 0); vivo = true; } catch { /* no vive */ } if (vivo) throw new Error('ya hay otra descarga del SII en marcha'); }
  fs.writeFileSync(LOCK, String(process.pid));
  const soltar = () => { try { fs.unlinkSync(LOCK); } catch { /* ya no está */ } };
  process.on('exit', soltar);
  log(`=== Inicio · ${emp.sigla} (${emp.cif}) · ${EJ}-${PER}`);
  fs.mkdirSync(OUT, { recursive: true });
  log('  ' + regla('-Cif', emp.cif));
  let errores = 0, ctx;
  try {
    ctx = await chromium.launchPersistentContext(path.join(__dirname, 'perfil-aeat'), { channel: 'chrome', headless: false, viewport: { width: 1500, height: 1000 }, acceptDownloads: true });
    const page = ctx.pages()[0] ?? (await ctx.newPage());
    for (const L of LIBROS.filter((x) => !SOLO || x.id === SOLO)) {
      try {
        await page.goto(`https://sede.agenciatributaria.gob.es/static_files/common/html/selector_acceso/SelectorAccesos.html?ref=%2Fwlpl%2FSSII-FACT%2F${L.serv}&aut=CPE`, { waitUntil: 'domcontentloaded', timeout: 90000 });
        await page.getByText(/Certificado o DNI electr/i).first().click({ timeout: 30000 });
        await page.waitForSelector(`select[name=${L.pref}_EJERCICIO]`, { timeout: 60000 }); await page.waitForTimeout(5000); // la página termina de preparar el formulario después de pintarlo
        const nif = (await page.inputValue(`input[name=${L.pref}_NIF_TITULAR]`)).toUpperCase();
        if (nif !== emp.cif.toUpperCase()) throw new Error(`el certificado ha entrado como ${nif}, no como ${emp.cif}`);
        await page.selectOption(`select[name=${L.pref}_EJERCICIO]`, EJ);
        await page.selectOption(`select[name=${L.pref}_PERIODO]`, PER);
        await page.fill(`input[name=${L.serie}]`, ''); // sin Nº de serie: salen todas las facturas del periodo
        if (!(await page.isChecked(`input[name=${L.pref}_CHECK_TODOS]`))) await page.check(`input[name=${L.pref}_CHECK_TODOS]`); // todas las columnas
        await page.click('input[name=Buscar]');
        let hay = false;
        for (let i = 0; i < 30 && !hay; i++) { await page.waitForTimeout(1000); hay = (await page.locator('[id^=query_enlace], [name^=query_enlace]').count()) > 0; }
        if (!hay) { await page.screenshot({ path: path.join(__dirname, `sii-sin-${L.id}.png`) }); log(`  ${L.nombre}: sin facturas en ${EJ}-${PER} (captura sii-sin-${L.id}.png)`); continue; }
        const [dl] = await Promise.all([page.waitForEvent('download', { timeout: 180000 }), page.click('text=Exportacion sin Limite')]);
        const zip = path.join(OUT, `tmp_${emp.sigla}_${L.nombre}.zip`);
        await dl.saveAs(zip);
        const ent = new AdmZip(zip).getEntries().find((e) => /\.csv$/i.test(e.entryName));
        fs.unlinkSync(zip);
        if (!ent) throw new Error('el ZIP no trae ningún CSV');
        const dst = path.join(OUT, `SII_${emp.sigla}_${L.nombre}_${EJ}-${PER}.csv`);
        fs.writeFileSync(dst, ent.getData());
        log(`  ${L.nombre}: guardado ${path.basename(dst)} (${Math.round(fs.statSync(dst).size / 1024)} KB)`);
      } catch (e) { errores++; log(`  ${L.nombre}: ERROR ${e.message.split('\n')[0]}`); }
    }
  } finally {
    try { await ctx?.close(); } catch { /* ya cerrado */ }
    try { regla('-Quitar'); } catch (e) { log('  no se pudo quitar la regla del certificado: ' + e.message.split('\n')[0]); }
    soltar();
  }
  log(`=== Fin · errores: ${errores}`);
  process.exit(errores ? 1 : 0);
})().catch((e) => { log('ERROR ' + e.message); try { regla('-Quitar'); } catch { /* sin regla */ } process.exit(1); });


