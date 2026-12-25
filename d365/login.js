// Abre D365 con un perfil de Chrome propio para iniciar sesión UNA vez. La sesión queda guardada en ./perfil-d365
// La ventana se cierra sola cuando detecta la pantalla "Informes de IVA españoles".
const { chromium } = require('playwright-core');
const path = require('path');

(async () => {
  const ctx = await chromium.launchPersistentContext(path.join(__dirname, 'perfil-d365'), {
    channel: 'chrome',
    headless: false,
    viewport: null,
  });
  const page = ctx.pages()[0] ?? (await ctx.newPage());
  await page.goto('https://herogra.operations.dynamics.com/?cmp=HER&mi=TaxReportTable', { waitUntil: 'commit', timeout: 120000 });
  console.log('Inicia sesión en la ventana de Chrome; se cerrará sola al llegar a D365.');
  const fin = Date.now() + 10 * 60 * 1000;
  while (Date.now() < fin) {
    await new Promise((r) => setTimeout(r, 3000));
    try {
      const t = await page.title();
      if (/Informes de IVA/i.test(t) && /herogra\.operations\.dynamics\.com/.test(page.url())) {
        await page.waitForTimeout(5000);
        console.log('Sesión detectada y guardada.');
        break;
      }
    } catch { /* la página está navegando */ }
  }
  await ctx.close();
})().catch((e) => { console.error('ERROR', e.message); process.exit(1); });
