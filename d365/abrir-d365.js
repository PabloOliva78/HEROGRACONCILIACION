// Abre en D365 las TRANSACCIONES de un proveedor o cliente, con Chrome y clics reales (D365 ignora los simulados desde la web).
// Lo lanza Windows cuando la app abre un enlace  d365://prov/00173?cmp=ESP  (ver registrar-enlace.ps1).
//   node abrir-d365.js "d365://prov/00173?cmp=ESP"      (prov = proveedor, cli = cliente)
//   node abrir-d365.js "d365://fac/A%2F011936%2F21?cmp=HER"  (fac = factura emitida de cliente: la filtra en el diario de facturas y abre su vista previa en PDF)
// Usa un Chrome propio con perfil ./perfil-d365-abrir (distinto del de semanal.js e intrastat-mensual.js: no se estorban).
// Ese Chrome queda abierto con el puerto 9333 y cada enlace nuevo abre una pestaña nueva en él.
// La primera vez (o si caduca la sesión) pide iniciar sesión en D365 en esa ventana: el script espera hasta 10 minutos.
const { chromium } = require('playwright-core');
const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');

const PUERTO = 9333;
const PERFIL = path.join(__dirname, 'perfil-d365-abrir');
const LOG = path.join(__dirname, 'abrir-d365.log');
const log = (m) => { try { fs.appendFileSync(LOG, `${new Date().toISOString()} ${m}\n`); } catch { /* sin log */ } };
const CHROME = ['C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe', 'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe', path.join(process.env.LOCALAPPDATA || '', 'Google\\Chrome\\Application\\chrome.exe')].find((p) => fs.existsSync(p));

// d365://prov/00173?cmp=ESP
function leerEnlace(arg) {
  const m = /^d365:\/{0,2}(prov|cli|fac)\/([^?]+)(?:\?(.*))?$/i.exec(String(arg || '').trim());
  if (!m) throw new Error(`Enlace no válido: ${arg}`);
  const q = new URLSearchParams(m[3] || '');
  return { tipo: m[1].toLowerCase(), cuenta: decodeURIComponent(m[2]), cmp: (q.get('cmp') || 'HER').toUpperCase() };
}

async function conectar() {
  const url = `http://127.0.0.1:${PUERTO}`;
  const probar = async () => { try { return await chromium.connectOverCDP(url, { timeout: 4000 }); } catch { return null; } };
  let b = await probar(); if (b) return b;
  if (!CHROME) throw new Error('No encuentro Google Chrome');
  spawn(CHROME, [`--remote-debugging-port=${PUERTO}`, `--user-data-dir=${PERFIL}`, '--no-first-run', '--no-default-browser-check', 'about:blank'], { detached: true, stdio: 'ignore' }).unref();
  for (let i = 0; i < 30; i++) { await new Promise((r) => setTimeout(r, 1000)); b = await probar(); if (b) return b; }
  throw new Error('Chrome no arrancó con el puerto de control');
}

// Factura emitida de cliente: diario de facturas (mi=CustInvoiceJournal) → filtro de la columna «Factura» (es exactamente, Aplicar) → Factura › Ver › Vista previa de original → visor del PDF
async function abrirFactura(page, num, cmp, reutilizada) {
  await page.bringToFront();
  const filtro = page.locator('input[name=QuickFilter_Input]');
  if (reutilizada) { // pestaña de una petición anterior: si está en la vista previa se vuelve al diario (sin recargar D365, que es lo que más tarda)
    try {
      if (/Mostrar la factura/i.test(await page.title())) await page.locator('button[id$="_SystemDefinedCloseButton"]:visible').first().click({ timeout: 8000 });
      await filtro.waitFor({ state: 'visible', timeout: 20000 });
      log('pestaña de D365 reutilizada');
    } catch { reutilizada = false; }
  }
  if (!reutilizada) {
    await page.goto(`https://herogra.operations.dynamics.com/?cmp=${cmp}&mi=CustInvoiceJournal`, { waitUntil: 'commit', timeout: 120000 });
    const fin = Date.now() + 10 * 60 * 1000;
    while (Date.now() < fin) { if (await filtro.isVisible().catch(() => false)) break; await page.waitForTimeout(500); }
    if (!(await filtro.isVisible().catch(() => false))) throw new Error('No llegó al diario de facturas de D365 (¿sesión sin iniciar?)');
  }
  // en cuanto la cuadrícula tiene filas se sigue (antes se esperaban 6 s fijos)
  await page.locator('input[aria-label="Factura"]').first().waitFor({ state: 'visible', timeout: 60000 }).catch(() => {});
  await page.waitForTimeout(700);
  await page.getByRole('columnheader', { name: /^Factura$/ }).first().click();
  const aplicar = page.getByRole('button', { name: 'Aplicar', exact: true }).first();
  await aplicar.waitFor({ state: 'visible', timeout: 20000 });
  const entrada = page.locator('div, section').filter({ has: aplicar }).filter({ hasText: 'es exactamente' }).last().locator('input').last();
  // D365 a veces se come las primeras letras si se escribe nada más hacer clic: se comprueba lo escrito y, si no coincide, se repite
  for (let i = 0; i < 4; i++) {
    await entrada.click(); await page.waitForTimeout(500);
    await page.keyboard.press('Control+A'); await page.keyboard.type(num, { delay: 25 });
    await page.waitForTimeout(250);
    if ((await entrada.inputValue().catch(() => '')) === num) break;
    log(`texto del filtro incorrecto, se repite (intento ${i + 1})`);
  }
  await aplicar.click();
  const celda = page.locator('input[aria-label="Factura"]').first();
  let hallada = false;
  for (let i = 0; i < 160 && !hallada; i++) { await page.waitForTimeout(250); hallada = (await celda.inputValue().catch(() => '')) === num; } // la búsqueda no es inmediata
  if (!hallada) { log(`Factura ${num} no encontrada en ${cmp}`); return false; }
  await page.waitForTimeout(400);
  await celda.click(); // selecciona la fila
  await page.waitForTimeout(400);
  // en la ventana de verdad hay dos botones «Factura» (uno oculto): se usa el visible; si la cinta ya está abierta, no se vuelve a pulsar la pestaña (la cerraría)
  const ver = page.locator('button[id$="_View_button"]:visible').first();
  const original = page.getByText('Vista previa de original', { exact: true }).first();
  // la cinta de D365 tarda en asentarse al abrir la ventana: se reintenta (si «Ver» no responde, se vuelve a abrir la pestaña Factura)
  let menu = false;
  for (let i = 0; i < 4 && !menu; i++) {
    try {
      if (!(await ver.isVisible().catch(() => false))) { await page.locator('button[id$="_Invoice_button"]:visible').first().click({ timeout: 8000 }); await page.waitForTimeout(900); }
      await ver.click({ timeout: 8000 });
      await original.waitFor({ state: 'visible', timeout: 6000 });
      menu = true;
    } catch (e) { log(`cinta de D365 aún no lista, se repite (intento ${i + 1})`); await page.keyboard.press('Escape').catch(() => {}); await page.waitForTimeout(1200); }
  }
  if (!menu) throw new Error('No se pudo abrir el menú Ver de D365');
  await original.click();
  for (let intento = 1; intento <= 2; intento++) {
    const t0 = Date.now();
    while (Date.now() - t0 < 60000) { if (page.frames().some((f) => /pdfjs\/web\/viewer/.test(f.url()))) return true; await page.waitForTimeout(500); }
    if (intento === 1) { // si D365 se quedó en «Procesando operación…», se cancela y se pide otra vez
      log('la vista previa tarda más de 60 s: se cancela y se repite');
      await page.getByRole('button', { name: 'Cancelar', exact: true }).first().click().catch(() => {});
      await page.waitForTimeout(1500);
      await ver.click().catch(() => {});
      await original.waitFor({ state: 'visible', timeout: 10000 }).catch(() => {});
      await original.click().catch(() => {});
    }
  }
  throw new Error('D365 no abrió la vista previa de la factura');
}

(async () => {
  const { tipo, cuenta, cmp } = leerEnlace(process.argv[2]);
  log(`Petición: ${tipo} ${cuenta} (${cmp})`);
  const browser = await conectar();
  const ctx = browser.contexts()[0];
  let page = null, reutilizada = false;
  if (tipo === 'fac') { // se reutiliza una pestaña del diario de facturas de la misma empresa (o su vista previa) y se cierran las demás de peticiones anteriores
    for (const p of ctx.pages()) {
      const t = await p.title().catch(() => ''), u = p.url();
      if (!/Diario de facturas|Mostrar la factura/i.test(t)) continue;
      await p.close().catch(() => {}); // (reutilizar la pestaña daba fallos en este Chrome auxiliar; la reutilización la hace la extensión de Chrome)
    }
  }
  if (!page) page = await ctx.newPage();
  await page.bringToFront();
  if (tipo === 'fac') {
    const ok = await abrirFactura(page, cuenta, cmp, reutilizada);
    log(ok ? `OK fac ${cuenta}` : `fac ${cuenta}: sin resultados`);
    await browser.close().catch(() => {});
    process.exit(0);
  }
  const lista = tipo === 'prov' ? 'VendTableListPage' : 'CustTableListPage';
  await page.goto(`https://herogra.operations.dynamics.com/?cmp=${cmp}&mi=${lista}`, { waitUntil: 'commit', timeout: 120000 });

  // si pide iniciar sesión, espera a que la persona la haga (hasta 10 min)
  const fin = Date.now() + 10 * 60 * 1000;
  const filtro = page.locator('input[name^="QuickFilterControl"][name$="_Input"]').first();
  while (Date.now() < fin) {
    if (await filtro.isVisible().catch(() => false)) break;
    await page.waitForTimeout(1500);
  }
  if (!(await filtro.isVisible().catch(() => false))) throw new Error('No llegó a la lista de D365 (¿sesión sin iniciar?)');
  await page.waitForTimeout(1200);
  await filtro.click();
  await filtro.fill(cuenta);
  await page.keyboard.press('Enter');

  // espera a que la lista quede filtrada con ESA cuenta, y pulsa «Transacciones» (clic real); si D365 aún no estaba listo y no cambia de pantalla, reintenta
  await page.getByText(cuenta, { exact: true }).first().waitFor({ state: 'visible', timeout: 30000 });
  const boton = page.getByRole('button', { name: 'Transacciones', exact: true }).first();
  await boton.waitFor({ state: 'visible', timeout: 30000 });
  let abierto = false;
  for (let intento = 1; intento <= 4 && !abierto; intento++) {
    await page.waitForTimeout(2500 + intento * 1000); // D365 tarda en dar por seleccionado el registro
    await boton.click();
    for (let i = 0; i < 12 && !abierto; i++) { await page.waitForTimeout(700); abierto = /Transacciones de (proveedor|cliente)/i.test(await page.title().catch(() => '')); }
    if (!abierto) log(`intento ${intento}: no cambió de pantalla`);
  }
  if (!abierto) throw new Error('D365 no abrió las transacciones');
  log(`OK ${tipo} ${cuenta}`);
  await browser.close().catch(() => {}); // solo se desconecta de Chrome; la ventana sigue abierta
  process.exit(0);
})().catch((e) => { log('ERROR ' + e.message); console.error('ERROR', e.message); process.exit(1); });
