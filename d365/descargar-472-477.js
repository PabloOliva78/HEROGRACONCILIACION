// Descarga puntual: «Lista de transacciones contables» solo de las cuentas 472 y 477, de 2022 al 30/11/2026, a la carpeta Descargas.
// Pone en D365 el filtro «472*,477*» y al terminar deja en cada empresa el filtro que tenía (queda apuntado en filtros-originales.json).
// Se puede relanzar: lo ya descargado no se repite. Si un informe falla, se parte en trozos más pequeños (año → trimestre → mes).
// Uso: node descargar-472-477.js [--empresa=HER,ESP] [--solo=2026-01-01_2026-03-31]
const { chromium } = require('playwright-core');
const fs = require('fs'), path = require('path');
const OUT = 'C:\\Users\\PabloOliva\\Downloads\\CUENTAS 472-477 2022-2026';
const LOG = path.join(OUT, '_registro.log'), ESTADO = path.join(OUT, '_estado.json');
const ORIG = path.join(__dirname, 'filtros-originales.json'), LOCK = path.join(__dirname, 'semanal.lock');
const FILTRO = '472*,477*';
const GRANDES = ['HER', 'ESP', 'HIS', 'LYS', 'MAX', 'GRU']; // por trimestres; el resto, por años
const args = process.argv.slice(2);
const arg = (n) => (args.find((a) => a.startsWith(`--${n}=`)) || '').slice(n.length + 3);
const SOLO_EMP = arg('empresa').toUpperCase().split(',').filter(Boolean), SOLO = arg('solo');
fs.mkdirSync(OUT, { recursive: true });
const log = (m) => { const l = `${new Date().toLocaleString('es-ES')} ${m}`; console.log(l); fs.appendFileSync(LOG, l + '\r\n'); };
const leer = (f, d) => { try { return JSON.parse(fs.readFileSync(f, 'utf8').replace(/^\uFEFF/, '')); } catch { return d; } };
const guardar = (f, d) => fs.writeFileSync(f, JSON.stringify(d, null, 1));
const vivo = (pid) => { try { process.kill(pid, 0); return true; } catch { return false; } };
const p2 = (n) => String(n).padStart(2, '0');
const ult = (y, m) => new Date(Date.UTC(y, m, 0)).getUTCDate();
const rango = (y, m1, m2) => ({ y, m1, m2, desde: `${y}-${p2(m1)}-01`, hasta: `${y}-${p2(m2)}-${p2(ult(y, m2))}` });
const dmy = (s) => s.split('-').reverse().join('/');
const iniciales = (sig) => [2022, 2023, 2024, 2025, 2026].flatMap((y) => {
  const fin = y === 2026 ? 11 : 12;
  return GRANDES.includes(sig) ? [[1, 3], [4, 6], [7, 9], [10, 12]].map(([a, b]) => rango(y, a, Math.min(b, fin))) : [rango(y, 1, fin)];
});
const partir = (r) => {
  if (r.m2 === r.m1) return [];
  const paso = r.m2 - r.m1 + 1 > 3 ? 3 : 1, out = [];
  for (let m = r.m1; m <= r.m2; m += paso) out.push(rango(r.y, m, Math.min(m + paso - 1, r.m2)));
  return out;
};

async function informe(page, emp, desde, hasta, destino, filtro) {
  const quitarEncuesta = () => page.evaluate(() => document.getElementById('obf-FloodgateDynamicUxContainer')?.remove()).catch(() => {});
  const fecha = async (nombre, valor) => { const c = page.locator(`input[name=${nombre}]`); await c.click(); await page.keyboard.press('Control+A'); await page.keyboard.type(valor); await page.keyboard.press('Tab'); };
  await page.goto(`https://herogra.operations.dynamics.com/?cmp=${emp.cmp}&mi=DefaultDashboard`, { waitUntil: 'commit', timeout: 90000 });
  const buscador = page.locator('input[name=NavigationSearchBox_searchBoxInput]');
  await buscador.waitFor({ state: 'visible', timeout: 120000 });
  await page.waitForTimeout(8000);
  const TXT = 'Lista de transacciones contables';
  for (let i = 0; i < 3; i++) { await buscador.click(); await page.waitForTimeout(1500); await page.keyboard.press('Control+A'); await page.keyboard.type(TXT, { delay: 70 }); if ((await buscador.inputValue()) === TXT) break; }
  await page.getByRole('option', { name: /^Lista de transacciones contables Contabilidad/i }).first().click({ timeout: 30000 });
  await page.locator('input[name=Fld2_1]').waitFor({ state: 'visible', timeout: 60000 });
  await page.waitForTimeout(1500);
  await fecha('Fld2_1', desde); await fecha('Fld3_1', hasta);
  const v = [await page.locator('input[name=Fld2_1]').inputValue(), await page.locator('input[name=Fld3_1]').inputValue()];
  if (v[0] !== desde || v[1] !== hasta) throw new Error(`Fechas del cuadro inesperadas: ${v.join(' - ')}`);
  await quitarEncuesta();
  // filtro de cuentas
  const filtrar = page.locator('[name=QuerySelectButton]');
  if (!(await filtrar.isVisible().catch(() => false))) await page.getByRole('button', { name: 'Registros que incluir' }).click({ timeout: 20000 });
  await filtrar.click({ timeout: 20000 });
  await page.locator('[name=OkButton]').waitFor({ state: 'visible', timeout: 60000 });
  await page.waitForTimeout(3000);
  const campos = page.locator('input[aria-label="Campo"]');
  let i = -1;
  for (let k = 0; k < (await campos.count()) && i < 0; k++) if ((await campos.nth(k).inputValue()) === 'Cuenta principal') i = k;
  if (i < 0) throw new Error('El filtro de D365 no tiene la línea «Cuenta principal»');
  const criterio = page.locator('input[aria-label="Criterios"]').nth(i);
  const actual = (await criterio.inputValue()).trim();
  const originales = leer(ORIG, {});
  if (!originales[emp.sigla] && actual && actual !== FILTRO) { originales[emp.sigla] = actual; guardar(ORIG, originales); log(`  filtro que tenía ${emp.sigla}: ${actual}`); }
  if (actual === filtro) await page.locator('[name=CancelButton]').click();
  else {
    await criterio.click(); await page.keyboard.press('Control+A'); await page.keyboard.type(filtro, { delay: 30 }); await page.keyboard.press('Tab');
    await page.waitForTimeout(1500);
    if ((await criterio.inputValue()) !== filtro) throw new Error('El filtro de cuentas no ha quedado bien escrito');
    await page.locator('[name=OkButton]').click();
  }
  await page.locator('[name=OkButton]').waitFor({ state: 'hidden', timeout: 60000 });
  await page.waitForTimeout(2000); await quitarEncuesta();
  await page.locator('[name=CommandButton]').click({ timeout: 20000 });
  await page.waitForTimeout(8000);
  await page.getByText(/Procesando operación/).first().waitFor({ state: 'hidden', timeout: 1500000 });
  let visor = null;
  for (let k = 0; k < 90 && !visor; k++) { visor = page.frames().find((f) => /pdfjs\/web\/viewer/.test(f.url())) ?? null; if (!visor) await page.waitForTimeout(2000); }
  if (!visor) { const aviso = await page.evaluate(() => [...document.querySelectorAll('[role=alert], [class*=messageBar], [class*=MessageBar]')].map((x) => (x.innerText || '').replace(/\s+/g, ' ').trim()).filter(Boolean).join(' | ')).catch(() => ''); throw new Error('No ha aparecido el visor del informe' + (aviso ? ': ' + aviso.slice(0, 300) : '')); }
  const boton = visor.locator('#download');
  await boton.waitFor({ state: 'visible', timeout: 900000 });
  await page.waitForTimeout(3000);
  if (await visor.getByText(/No hay datos disponibles/).count()) return { vacio: true };
  const np = Number(((await visor.locator('#numPages').innerText().catch(() => '')) || '').replace(/\D/g, '')) || 0;
  const [d] = await Promise.all([page.waitForEvent('download', { timeout: 900000 }), boton.click()]);
  await d.saveAs(destino);
  const b = fs.readFileSync(destino);
  if (b.length < 1500 || b.slice(0, 4).toString() !== '%PDF') { fs.unlinkSync(destino); throw new Error('El archivo descargado no es un PDF válido'); }
  return { np, kb: Math.round(b.length / 1024) };
}

(async () => {
  if (fs.existsSync(LOCK) && vivo(Number(fs.readFileSync(LOCK, 'utf8')))) throw new Error('Hay otra descarga de D365 en marcha');
  fs.writeFileSync(LOCK, String(process.pid));
  const orden = ['PDF', 'FTC', 'TCP', 'BSR', 'MOT', 'FCH', 'PAS', 'MAX', 'GRU', 'HIS', 'ESP', 'LYS', 'HER'];
  const empresas = leer(path.join(__dirname, 'empresas.json'), []).filter((e) => !SOLO_EMP.length || SOLO_EMP.includes(e.sigla)).sort((a, b) => orden.indexOf(a.sigla) - orden.indexOf(b.sigla));
  const estado = leer(ESTADO, {});
  let ctx = null, page = null, fallos = 0;
  const abrir = async () => { await ctx?.close().catch(() => {}); ctx = await chromium.launchPersistentContext(path.join(__dirname, 'perfil-d365'), { channel: 'chrome', headless: true, viewport: { width: 1800, height: 900 }, acceptDownloads: true }); page = ctx.pages()[0] ?? (await ctx.newPage()); };
  try {
    await abrir();
    log(`=== Inicio · ${empresas.map((e) => e.sigla).join(', ')}`);
    for (const emp of empresas) {
      const cola = SOLO ? [(() => { const [a, b] = SOLO.split('_'); return rango(+a.slice(0, 4), +a.slice(5, 7), +b.slice(5, 7)); })()] : iniciales(emp.sigla);
      while (cola.length) {
        const r = cola.shift(), nombre = `D365_${emp.sigla}_Cuentas_472-477_${r.desde}_${r.hasta}.pdf`, destino = path.join(OUT, nombre);
        if (estado[nombre]?.partido) { cola.unshift(...partir(r)); continue; }
        if (estado[nombre] && (estado[nombre].vacio || fs.existsSync(destino))) continue;
        let hecho = false, error = '';
        for (let intento = 1; intento <= 2 && !hecho; intento++) {
          const t0 = Date.now();
          try {
            const x = await informe(page, emp, dmy(r.desde), dmy(r.hasta), destino, FILTRO);
            estado[nombre] = x; guardar(ESTADO, estado); hecho = true;
            log(`${emp.sigla} ${dmy(r.desde)}-${dmy(r.hasta)}: ${x.vacio ? 'sin movimientos' : `${x.np} páginas, ${x.kb} KB`} (${Math.round((Date.now() - t0) / 1000)} s)`);
          } catch (e) {
            error = e.message.split('\n')[0]; log(`${emp.sigla} ${dmy(r.desde)}-${dmy(r.hasta)}: intento ${intento} fallido: ${error}`);
            try { await page.screenshot({ path: path.join(__dirname, 'error-472-477.png') }); } catch { /* sin captura */ }
            await abrir();
            if (partir(r).length && intento === 1 && /Procesando|visor|download|PDF|Timeout.*(1500000|900000)/i.test(e.message)) break; // demasiado grande: se parte ya
          }
        }
        if (!hecho) {
          const trozos = partir(r);
          if (trozos.length) { estado[nombre] = { partido: true }; guardar(ESTADO, estado); log(`  se parte en ${trozos.length} trozos`); cola.unshift(...trozos); } else { fallos++; log(`  SIN DESCARGAR: ${nombre} (${error})`); }
        }
      }
    }
  } finally {
    // dejar en cada empresa el filtro que tenía
    const originales = leer(ORIG, {});
    for (const emp of empresas) {
      if (!originales[emp.sigla]) continue;
      for (let intento = 1; intento <= 3; intento++) {
        try {
          await abrir();
          const tmp = path.join(OUT, '_restaurar.pdf');
          await informe(page, emp, '30/11/2026', '30/11/2026', tmp, originales[emp.sigla]);
          fs.rmSync(tmp, { force: true });
          log(`${emp.sigla}: filtro restaurado (${originales[emp.sigla]})`);
          break;
        } catch (e) { log(`${emp.sigla}: no se pudo restaurar el filtro (intento ${intento}): ${e.message.split('\n')[0]}`); }
      }
    }
    await ctx?.close().catch(() => {});
    try { fs.unlinkSync(LOCK); } catch { /* ya no está */ }
    log(`=== Fin · trozos sin descargar: ${fallos}`);
  }
})().catch((e) => { log(`ERROR general: ${e.message}`); process.exit(1); });
