// Descarga a la carpeta Descargas los libros de IVA que YA existen en D365 de una empresa (no crea ni borra nada).
// Uso: node descargar-libros.js --empresa=LYS [--libro=SOPORTADO] [--salida=C:\Users\...\Downloads]
const { chromium } = require('playwright-core');
const AdmZip = require('adm-zip');
const fs = require('fs');
const path = require('path');

const args = process.argv.slice(2);
const arg = (n, d = '') => (args.find((a) => a.startsWith(`--${n}=`)) || '').slice(n.length + 3) || d;
const CMP = arg('empresa', 'LYS').toUpperCase();
const LIBRO = arg('libro', 'SOPORTADO').toUpperCase();
const SALIDA = arg('salida', path.join(process.env.USERPROFILE, 'Downloads'));
const AN = arg('anios', '').split('-').map(Number); // p. ej. --anios=2021-2025\nconst LOG = path.join(__dirname, 'registro.log');
const LOCK = path.join(__dirname, 'semanal.lock');
const URL = (cmp) => `https://herogra.operations.dynamics.com/?cmp=${cmp}&mi=TaxReportTable`;
const log = (m) => { const l = `${new Date().toISOString()} [descarga] ${m}`; console.log(l); try { fs.appendFileSync(LOG, l + '\n'); } catch { /* sin log */ } };
const vivo = (pid) => { try { process.kill(pid, 0); return true; } catch { return false; } };

async function leerFilas(page) {
  const box = await page.locator('[role=grid]').first().boundingBox();
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
  for (let i = 0; i < 12; i++) await page.mouse.wheel(0, -4000);
  await page.waitForTimeout(600);
  const vistas = new Map();
  for (let paso = 0; paso < 70; paso++) {
    const filas = await page.evaluate(() => [...document.querySelectorAll('[role=row]')].map((r) => { const v = {}; r.querySelectorAll('input').forEach((i) => { const a = i.getAttribute('aria-label'); if (a) v[a] = i.value; }); return v; }).filter((v) => v['Libro de IVA']));
    filas.forEach((v) => vistas.set(`${v['Libro de IVA']}|${v['Desde fecha']}|${v['Descripción']}`, v));
    await page.mouse.wheel(0, 350); await page.waitForTimeout(300);
  }
  return [...vistas.values()];
}

// misma selección que usa semanal.js: desplaza la rejilla, hace clic en la fila esperada y comprueba que es la correcta
async function seleccionar(page, libro, desde, desc) {
  const box = await page.locator('[role=grid]').first().boundingBox();
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
  for (let i = 0; i < 12; i++) await page.mouse.wheel(0, -4000);
  await page.waitForTimeout(600);
  const leerActiva = () => page.evaluate(() => { const r = document.activeElement?.closest('[role=row]'); if (!r) return null; const v = {}; r.querySelectorAll('input').forEach((i) => { const a = i.getAttribute('aria-label'); if (a) v[a] = i.value; }); return v; });
  for (let paso = 0; paso < 70; paso++) {
    const pos = await page.evaluate(({ libro, desde }) => {
      for (const r of document.querySelectorAll('[role=row]')) {
        const v = {}; let cel = null;
        r.querySelectorAll('input').forEach((i) => { const a = i.getAttribute('aria-label'); if (a) v[a] = i.value; if (a === 'Desde fecha') cel = i; });
        if (v['Libro de IVA'] === libro && v['Desde fecha'] === desde && cel) { const b = cel.getBoundingClientRect(); if (b.width > 5 && b.height > 5 && b.top > 60 && b.bottom < innerHeight) return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; }
      }
      return null;
    }, { libro, desde });
    if (pos) {
      await page.mouse.click(pos.x, pos.y);
      await page.waitForTimeout(800);
      const act = await leerActiva();
      if (act && act['Libro de IVA'] === libro && act['Desde fecha'] === desde && act['Descripción'] === desc) return true;
      throw new Error(`La fila seleccionada no es la esperada: ${JSON.stringify(act)}`);
    }
    await page.mouse.wheel(0, 300); await page.waitForTimeout(350);
  }
  return false;
}

async function exportar(page, destino, tipoEsperado) {
  await page.getByRole('button', { name: /^Líneas de informes de IVA/ }).first().click();
  await page.waitForTimeout(7000);
  const botones = page.getByRole('button', { name: /Abrir en Microsoft Office/ }).filter({ visible: true });
  await botones.last().click();
  await page.getByRole('menuitem', { name: /Líneas de informes de IVA/ }).or(page.getByRole('button', { name: /^Líneas de informes de IVA$/ }).filter({ visible: true })).last().click();
  const [desc] = await Promise.all([page.waitForEvent('download', { timeout: 180000 }), page.getByRole('button', { name: /Descargar/ }).filter({ visible: true }).first().click()]);
  await desc.saveAs(destino);
  const z = new AdmZip(destino);
  const ss = z.readAsText('xl/sharedStrings.xml'), sh = z.readAsText('xl/worksheets/sheet.xml');
  const filas = (sh.match(/<(\w+:)?row[ >]/g) || []).length;
  const aviso = filas > 1 && !ss.includes(tipoEsperado) ? ` · AVISO: sin líneas de «${tipoEsperado}»` : '';
  log(`  guardado ${path.basename(destino)} (${filas} filas)${aviso}`);
  return filas;
}
async function irALista(page) {
  await page.goto(URL(CMP), { waitUntil: 'commit', timeout: 90000 });
  await page.getByRole('button', { name: /^Crear nuevo/ }).first().waitFor({ timeout: 90000 });
  await page.waitForTimeout(6000);
}

(async () => {
  const fin = Date.now() + 4 * 3600 * 1000;
  while (fs.existsSync(LOCK) && vivo(Number(fs.readFileSync(LOCK, 'utf8')))) { if (Date.now() > fin) throw new Error('otra ejecución sigue en marcha'); await new Promise((r) => setTimeout(r, 15000)); }
  fs.writeFileSync(LOCK, String(process.pid));
  process.on('exit', () => { try { if (Number(fs.readFileSync(LOCK, 'utf8')) === process.pid) fs.unlinkSync(LOCK); } catch { /* */ } });
  fs.mkdirSync(SALIDA, { recursive: true });
  log(`=== Inicio · ${CMP} · libros ${LIBRO} · destino ${SALIDA} (no se crea ni se borra nada en D365)`);
  const ctx = await chromium.launchPersistentContext(path.join(__dirname, 'perfil-d365'), { channel: 'chrome', headless: true, viewport: { width: 1800, height: 900 }, acceptDownloads: true });
  let hechos = 0, errores = 0;
  try {
    const page = ctx.pages()[0] ?? (await ctx.newPage());
    await irALista(page);
    const filas = (await leerFilas(page)).filter((v) => v['Libro de IVA'].toUpperCase().startsWith(LIBRO)).filter((v) => { if (!AN[0]) return true; const a = Number(v['Desde fecha'].split('/')[2]); return a >= AN[0] && a <= (AN[1] || AN[0]); });
    filas.sort((a, b) => a['Desde fecha'].split('/').reverse().join('').localeCompare(b['Desde fecha'].split('/').reverse().join('')));
    log(`${filas.length} libros ${LIBRO} en D365: ${filas.map((v) => v['Desde fecha']).join(', ')}`);
    for (const v of filas) {
      const desde = v['Desde fecha'], desc = v['Descripción'], [d, m, a] = desde.split('/');
      const destino = path.join(SALIDA, `D365_${CMP}_${LIBRO}_${a}-${m}-${d}.xlsx`);
      if (fs.existsSync(destino)) { log(`${desde} ${desc}: ya estaba descargado · se salta`); hechos++; continue; }
      log(`${desde} ${desc}`);
      try {
        if (!(await seleccionar(page, v['Libro de IVA'], desde, desc))) throw new Error('no encuentro la fila en la lista');
        await exportar(page, destino, /SOPORT/.test(LIBRO) ? 'Impuestos soportados' : 'Impuestos repercutidos');
        hechos++;
        await irALista(page); // vuelve a la lista (sin borrar nada)
      } catch (e) { errores++; log(`  ERROR: ${e.message.split('\n')[0]}`); await page.goto(URL(CMP), { waitUntil: 'commit' }).catch(() => {}); await page.waitForTimeout(8000); }
    }
  } finally { await ctx.close(); }
  log(`=== Fin · descargados ${hechos} · errores ${errores}`);
  process.exit(errores ? 1 : 0);
})().catch((e) => { log('ERROR general: ' + e.message); process.exit(1); });
