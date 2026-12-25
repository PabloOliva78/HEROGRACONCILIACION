// Libros de IVA de D365 (REPERCUTIDO y SOPORTADOS): cada lunes crea el libro del mes en curso (y el del mes de la semana
// terminada si es otro), exporta las líneas a Excel, las guarda en la carpeta de salida y borra el libro de D365.
//   - Solo trabaja las empresas con la marca «Descarga automática semanal» en config.json (la escribe la app).
//   - No toca los meses con «Liquidación de IVA hecha».
//   - Primero comprueba si el libro del mes ya está creado en D365: si lo está (con nombre de mes), no lo crea otra vez y sigue su curso (exporta y borra); si no, lo crea como siempre. Otros libros (trimestres presentados…) no se tocan.
// Uso: node semanal.js [--forzar] [--fecha=AAAA-MM-DD] [--sin-borrar]
const { chromium } = require('playwright-core');
const AdmZip = require('adm-zip');
const fs = require('fs');
const path = require('path');

const OUT = process.env.D365_OUT || 'G:\\Mi unidad\\LIBROS IVA D365';
const LOG = path.join(__dirname, 'registro.log');
const args = process.argv.slice(2);
const FORZAR = args.includes('--forzar');
const SIN_BORRAR = args.includes('--sin-borrar');
const MANUAL = args.includes('--manual'); // lo lanza el botón de la app: ignora la marca «automático», pero respeta los meses liquidados y no toca lo «hecho» de la semana
const SOLO_BORRAR = args.includes('--solo-borrar'); // limpieza: borra los libros de D365 de esos meses (si existen) sin crear nada
const fArg = (args.find((a) => a.startsWith('--fecha=')) || '').slice(8);
const URL = (cmp) => `https://herogra.operations.dynamics.com/?cmp=${cmp}&mi=TaxReportTable`;
// Código del libro en D365: REPERCUTID en todas las empresas; el soportado es SOPORTADOS salvo donde empresas.json diga otro (HIS y LYS: SOPORTADO)
const librosDe = (emp) => [{ d365: emp.repercutido || 'REPERCUTID', nombre: 'Repercutido', tipo: 'Impuestos repercutidos' }, { d365: emp.soportado || 'SOPORTADOS', nombre: 'Soportado', tipo: 'Impuestos soportados' }];
const SOLO_EMP = (args.find((a) => a.startsWith('--empresa=')) || '').slice(10).toUpperCase(); // probar una sola empresa: --empresa=HIS
const MES_ARG = (args.find((a) => a.startsWith('--mes=')) || '').slice(6); // sacar un mes entero concreto (AAAA-MM) en vez del de la semana: --mes=2026-10
const LOCK = path.join(__dirname, 'semanal.lock');
// Candado: el perfil de Chrome solo admite una ejecución a la vez; si hay otra en marcha, espera a que termine (hasta 4 horas)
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
const MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];

const log = (m) => { const l = `${new Date().toISOString()} ${m}`; console.log(l); try { fs.appendFileSync(LOG, l + '\n'); } catch { /* sin log */ } };
const p2 = (n) => String(n).padStart(2, '0');
const ym = (d) => `${d.getFullYear()}-${p2(d.getMonth() + 1)}`;
function semanaISO(d) { const t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate())); t.setUTCDate(t.getUTCDate() + 4 - (t.getUTCDay() || 7)); return Math.ceil(((t - new Date(Date.UTC(t.getUTCFullYear(), 0, 1))) / 864e5 + 1) / 7); }

// Semana terminada: del lunes al domingo anteriores a hoy
function semanaTerminada(hoy) {
  const dom = new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate());
  dom.setDate(dom.getDate() - (dom.getDay() === 0 ? 7 : dom.getDay()));
  const lun = new Date(dom); lun.setDate(lun.getDate() - 6);
  return { lun, dom };
}

// Aviso por correo con Outlook (si no se puede, solo queda el aviso en la app y en registro.log). Destinatario: ajustes.json → aviso_email
function avisarPorCorreo(asunto, cuerpo) {
  try {
    const aj = JSON.parse(fs.readFileSync(path.join(__dirname, 'ajustes.json'), 'utf8').replace(/^﻿/, ''));
    if (!aj.aviso_email) return;
    const ps = `$o = New-Object -ComObject Outlook.Application; $m = $o.CreateItem(0); $m.To = $env:AVISO_PARA; $m.Subject = $env:AVISO_ASUNTO; $m.Body = $env:AVISO_CUERPO; $m.Send()`;
    require('child_process').execFileSync('powershell.exe', ['-NoProfile', '-Command', ps], { env: { ...process.env, AVISO_PARA: aj.aviso_email, AVISO_ASUNTO: asunto, AVISO_CUERPO: cuerpo }, timeout: 60000 });
    log('Aviso enviado por correo a ' + aj.aviso_email);
  } catch (e) { log('No se pudo enviar el aviso por correo: ' + e.message.split('\n')[0]); }
}

async function filaVisible(page, libro, desde) {
  return page.evaluateHandle(({ libro, desde }) => {
    for (const r of document.querySelectorAll('[role=row]')) {
      const v = {}; r.querySelectorAll('input').forEach((i) => { const a = i.getAttribute('aria-label'); if (a) v[a] = i.value; });
      if (v['Libro de IVA'] === libro && v['Desde fecha'] === desde) return r;
    }
    return null;
  }, { libro, desde });
}
async function buscarFila(page, libro, desde) {
  const box = await page.locator('[role=grid]').first().boundingBox();
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
  for (let i = 0; i < 12; i++) await page.mouse.wheel(0, -4000);
  await page.waitForTimeout(500);
  for (let i = 0; i < 40; i++) {
    const h = await filaVisible(page, libro, desde);
    if (await h.evaluate((e) => !!e)) return h.asElement();
    await page.mouse.wheel(0, 350);
    await page.waitForTimeout(350);
  }
  return null;
}
async function actualizar(page) { await page.getByRole('button', { name: /^Actualizar/ }).first().click(); await page.waitForTimeout(2500); }


// Si algo falla, deja en el registro el mensaje que enseña D365 (barra de mensajes o cuadro de aviso) y una captura (error-ultimo.png) para saber por qué
async function diagnostico(page, quien) {
  try {
    const t = await page.evaluate(() => [...document.querySelectorAll('[role="alertdialog"], [role="alert"], [class*="messageBar"], [class*="MessageBar"], [class*="infoBar"], .dyn-messageBar-message, [id*="MessageBar"]')]
      .map((x) => (x.innerText || '').replace(/\s+/g, ' ').trim()).filter(Boolean).join(' | '));
    log('  mensaje de D365: ' + (t ? t.slice(0, 700) : '(ninguno visible)'));
    await page.screenshot({ path: require('path').join(process.cwd(), 'error-ultimo.png') });
    log('  captura guardada: error-ultimo.png (' + quien + ')');
  } catch (err) { log('  no se pudo hacer el diagnóstico: ' + err.message); }
}

async function crear(page, libro, desde, desc) {
  await page.getByRole('button', { name: /^Crear nuevo/ }).first().click();
  const fLibro = page.locator('input[name="Fld3_1_TaxBook"]');
  await fLibro.waitFor({ timeout: 60000 });
  await fLibro.fill(libro.d365);
  await page.locator('input[name="Fld4_1"]').click();
  await page.locator('input[name="Fld4_1"]').fill(desc);
  const fFecha = page.locator('input[name="Fld6_1"]');
  await fFecha.click(); await fFecha.press('Control+A'); await fFecha.pressSequentially(desde);
  await page.locator('input[name="Fld4_1"]').click();
  const v = { libro: await fLibro.inputValue(), fecha: await fFecha.inputValue(), desc: await page.locator('input[name="Fld4_1"]').inputValue(), per: await page.locator('input[name="Fld5_1"]').inputValue() };
  if (v.libro !== libro.d365 || v.fecha !== desde || v.desc !== desc) throw new Error(`Diálogo con valores inesperados: ${JSON.stringify(v)}`);
  log(`  diálogo ok: ${JSON.stringify(v)}`);
  await page.getByRole('button', { name: /Aceptar/ }).last().click();
  await fLibro.waitFor({ state: 'hidden', timeout: 120000 });
  await page.waitForTimeout(1500);
}

// Desplaza la rejilla y, en cuanto la fila esperada está a la vista, hace clic en ella y comprueba que es la correcta.
async function seleccionar(page, libro, desde, desc) {
  const box = await page.locator('[role=grid]').first().boundingBox();
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
  for (let i = 0; i < 12; i++) await page.mouse.wheel(0, -4000);
  await page.waitForTimeout(600);
  const leerActiva = () => page.evaluate(() => {
    const r = document.activeElement?.closest('[role=row]'); if (!r) return null;
    const v = {}; r.querySelectorAll('input').forEach((i) => { const a = i.getAttribute('aria-label'); if (a) v[a] = i.value; }); return v;
  });
  for (let paso = 0; paso < 40; paso++) {
    const pos = await page.evaluate(({ libro, desde }) => {
      for (const r of document.querySelectorAll('[role=row]')) {
        const v = {}; let cel = null;
        r.querySelectorAll('input').forEach((i) => { const a = i.getAttribute('aria-label'); if (a) v[a] = i.value; if (a === 'Desde fecha') cel = i; });
        if (v['Libro de IVA'] === libro && v['Desde fecha'] === desde && cel) { const b = cel.getBoundingClientRect(); if (b.width > 5 && b.height > 5 && b.top > 60 && b.bottom < innerHeight) return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; }
      }
      return null;
    }, { libro: libro.d365, desde });
    if (pos) {
      await page.mouse.click(pos.x, pos.y);
      await page.waitForTimeout(800);
      const act = await leerActiva();
      if (act && act['Libro de IVA'] === libro.d365 && act['Desde fecha'] === desde && act['Descripción'] === desc) return true;
      throw new Error(`La fila seleccionada no es la esperada: ${JSON.stringify(act)}`);
    }
    await page.mouse.wheel(0, 300);
    await page.waitForTimeout(350);
  }
  return false;
}

async function exportar(page, destino, tipoEsperado, cmp) {
  await page.getByRole('button', { name: /^Líneas de informes de IVA/ }).first().click();
  await page.waitForTimeout(4000);
  const botones = page.getByRole('button', { name: /Abrir en Microsoft Office/ }).filter({ visible: true });
  await botones.last().click();
  await page.getByRole('menuitem', { name: /Líneas de informes de IVA/ }).or(page.getByRole('button', { name: /^Líneas de informes de IVA$/ }).filter({ visible: true })).last().click();
  const [desc] = await Promise.all([page.waitForEvent('download', { timeout: 180000 }), page.getByRole('button', { name: /Descargar/ }).filter({ visible: true }).first().click()]);
  await desc.saveAs(destino);
  const z = new AdmZip(destino);
  const ss = z.readAsText('xl/sharedStrings.xml'), sh = z.readAsText('xl/worksheets/sheet.xml');
  const filas = (sh.match(/<(\w+:)?row[ >]/g) || []).length;
  if (filas > 1 && !ss.includes(tipoEsperado)) {
    // libro con pocas líneas y ninguna del tipo esperado (p. ej. solo retenciones): no hay facturas que guardar, pero el libro SÍ se borra de D365 para no dejar restos
    if (filas <= 10) { log(`  AVISO: el Excel (${filas} filas) no tiene líneas de «${tipoEsperado}»: no se guarda archivo`); await irALista(page, cmp); return 1; }
    throw new Error(`El Excel exportado no contiene «${tipoEsperado}»`);
  } // con solo la cabecera (libro sin facturas) no hay nada que comprobar
  log(`  exportado: ${path.basename(destino)} (${filas} filas)`);
  await irALista(page, cmp);
  return filas;
}
async function irALista(page, cmp) {
  await page.goto(URL(cmp), { waitUntil: 'commit', timeout: 90000 });
  await page.getByRole('button', { name: /^Crear nuevo/ }).first().waitFor({ timeout: 90000 });
  await page.waitForTimeout(2500);
}

async function borrar(page, libro, desde, desc) {
  await actualizar(page);
  if (!(await seleccionar(page, libro, desde, desc))) throw new Error('No encuentro el libro para borrarlo');
  await page.getByRole('button', { name: /Eliminar/ }).first().click();
  await page.getByRole('button', { name: /^Sí$/ }).click();
  await page.waitForTimeout(2500);
  await actualizar(page);
  const sigue = await buscarFila(page, libro.d365, desde);
  log(sigue ? '  AVISO: el libro sigue en D365 tras borrarlo' : '  libro borrado de D365');
}

(async () => {
  const hoy = fArg ? new Date(`${fArg}T12:00:00`) : new Date();
  const { lun, dom } = semanaTerminada(hoy);
  const sem = semanaISO(dom), meses = MES_ARG ? [MES_ARG] : [...new Set([ym(lun), ym(dom)])];
  await esperarCandado();
  process.on('exit', soltarCandado);
  const iso = (d) => `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`;
  log(`=== Inicio · hoy ${iso(hoy)} · semana ${sem} (${iso(lun)} a ${iso(dom)}) · meses ${meses.join(', ')}${FORZAR ? ' · FORZAR' : ''}${SIN_BORRAR ? ' · SIN BORRAR' : ''}`);
  const leerJson = (f) => JSON.parse(fs.readFileSync(f, 'utf8').replace(/^﻿/, ''));
  const empresas = leerJson(path.join(__dirname, 'empresas.json'));
  let cfg = {};
  try { cfg = leerJson(path.join(OUT, 'config.json')); } catch { log('Sin config.json en la carpeta de salida'); }
  fs.mkdirSync(path.join(OUT, 'historico'), { recursive: true });

  const ctx = await chromium.launchPersistentContext(path.join(__dirname, 'perfil-d365'), { channel: 'chrome', headless: true, viewport: { width: 1800, height: 900 }, acceptDownloads: true });
  let errores = 0;
  const fallos = [];
  const rutaEstado = path.join(OUT, 'estado.json');
  let estado = {}; try { estado = leerJson(rutaEstado); } catch { /* primera vez */ }
  estado.hechos ??= {};
  try {
    const page = ctx.pages()[0] ?? (await ctx.newPage());
    let trimsHechos = null;
    for (const emp of empresas) {
      if (SOLO_EMP && emp.sigla !== SOLO_EMP) continue;
      const x = cfg.empresas?.[emp.cif];
      if (!FORZAR && !MANUAL && !x?.auto) { log(`${emp.sigla}: descarga automática desactivada o sin configurar (CIF «${emp.cif}») · no se hace nada`); continue; }
      // Si ni config.json ni empresas.json dicen si es gran empresa o pyme, se deduce de los libros que ya tiene en D365: si hay libros «Nº TRIMESTRE», el IVA es trimestral
      let tipoDet = '';
      if (!(x?.tipo || emp.tipo) && !SOLO_BORRAR) {
        try {
          await page.goto(URL(emp.cmp), { waitUntil: 'commit', timeout: 90000 });
          await page.getByRole('button', { name: /^Crear nuevo/ }).first().waitFor({ timeout: 90000 });
          await page.waitForTimeout(6000);
          tipoDet = await page.evaluate(() => ([...document.querySelectorAll('[role=row] input')].some((i) => i.getAttribute('aria-label') === 'Descripción' && /TRIMESTRE/i.test(i.value)) ? 'PYME' : 'GE'));
          log(`${emp.sigla}: IVA ${tipoDet === 'PYME' ? 'trimestral (pyme)' : 'mensual'}, deducido de los libros de D365`);
        } catch (e) { log(`${emp.sigla}: no se pudo deducir el tipo (${e.message.split('\n')[0]}); se trata como mensual`); }
      }
      for (const mes of meses) {
        if (!FORZAR && (x?.liquidados ?? []).includes(mes)) { log(`${emp.sigla} ${mes}: liquidación de IVA hecha · no se hace nada`); continue; }
        const [A, M] = mes.split('-');
        // Pymes (IVA trimestral): D365 coloca el libro en el trimestre entero, así que se crea el del trimestre («4º TRIMESTRE 2026», desde el día 1 del trimestre), con todo lo contabilizado hasta hoy
        const pyme = String(x?.tipo || emp.tipo || tipoDet || '').toUpperCase() === 'PYME', q = Math.ceil(Number(M) / 3);
        const desde = pyme ? `01/${p2((q - 1) * 3 + 1)}/${A}` : `01/${M}/${A}`, desc = pyme ? `${q}º TRIMESTRE ${A}` : `${MESES[Number(M) - 1]} ${A}`;
        if (pyme) { trimsHechos ??= new Set(); const k = `${emp.sigla}|${A}-T${q}`; if (trimsHechos.has(k)) { log(`${emp.sigla} ${mes}: mismo trimestre que el anterior · no se repite`); continue; } trimsHechos.add(k); }
        const clave = (libro) => `${MES_ARG ? 'MES' : `${dom.getFullYear()}-S${p2(sem)}`}|${emp.sigla}|${mes}|${libro.nombre}`;
        const pendientes = librosDe(emp).filter((l) => FORZAR || MANUAL || SOLO_BORRAR || !estado.hechos[clave(l)]);
        if (!pendientes.length) { log(`${emp.sigla} ${mes}: ya hecho esta semana · no se repite`); continue; }
        try {
          await page.goto(URL(emp.cmp), { waitUntil: 'commit', timeout: 90000 });
          await page.getByRole('button', { name: /^Crear nuevo/ }).first().waitFor({ timeout: 90000 });
          await page.waitForTimeout(6000);
          await page.waitForFunction(() => /Informes de IVA/.test(document.title), null, { timeout: 40000 }).catch(() => {}); // el título tarda a veces más de 6 s en aparecer
          if (!/Informes de IVA/.test(await page.title())) throw new Error('no se ve D365 (¿sesión caducada? ejecuta login.js)');
        } catch (e) { errores++; log(`${emp.sigla} ${mes}: ERROR al abrir D365: ${e.message}`); pendientes.forEach((l) => fallos.push({ empresa: emp.sigla, mes, libro: l.nombre, error: e.message })); continue; }
        for (const libro of pendientes) {
          log(`${emp.sigla} ${mes} ${libro.nombre}`);
          for (let intento = 1; intento <= 2; intento++) try { // si D365 se cuelga, un segundo intento: el libro ya creado sigue su curso (se exporta y se borra) en lugar de dejarlo a medias
            if (SOLO_BORRAR) { if (await buscarFila(page, libro.d365, desde)) await borrar(page, libro, desde, desc); else log('  no existe en D365'); break; }
            let ya = await buscarFila(page, libro.d365, desde), existe = false;
            if (ya) { // restos de otras ejecuciones (libros con nombre de mes, que son los que crea este script): se borran; cualquier otro libro (trimestres presentados…) no se toca
              const dr = await ya.evaluate((r) => { let v = ''; r.querySelectorAll('input').forEach((i) => { if (i.getAttribute('aria-label') === 'Descripción') v = i.value; }); return v; });
              if (/^(ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE) \d{4}$/.test(dr)) { log(`  ya creado en D365 («${dr}»): sigue su curso (se exporta y se borra, sin crearlo otra vez)`); existe = true; }
            }
            if (ya && !existe) { log('  ya existe en D365 (no es un libro de este script): no se crea ni se borra'); errores++; fallos.push({ empresa: emp.sigla, mes, libro: libro.nombre, error: 'El libro ya existía en D365 (bórralo a mano si es un resto)' }); break; }
            if (!existe) { await crear(page, libro, desde, desc); await actualizar(page); }
            if (!(await seleccionar(page, libro, desde, desc))) throw new Error('El libro creado no aparece en la lista');
            const base = `D365_${emp.sigla}_${libro.nombre}_${mes}.xlsx`;
            const tmp = path.join(__dirname, 'tmp_' + base);
            const nFilas = await exportar(page, tmp, libro.tipo, emp.cmp);
            if (nFilas > 1) {
              fs.copyFileSync(tmp, path.join(OUT, base));
              fs.copyFileSync(tmp, path.join(OUT, 'historico', `${libro.nombre.toUpperCase()}_${MES_ARG ? 'MES' : p2(sem)}-${M}-${A}.xlsx`));
            } else log('  libro sin facturas: no se guarda archivo');
            fs.unlinkSync(tmp);
            if (!SIN_BORRAR) await borrar(page, libro, desde, desc);
            if (!FORZAR && !MANUAL) estado.hechos[clave(libro)] = new Date().toISOString(); // así el reintento del martes no repite lo que ya salió bien
            break;
          } catch (e) { if (intento < 2) { log(`  ERROR (intento ${intento}): ${e.message.split('\n')[0]} → se reintenta`); await page.goto(URL(emp.cmp), { waitUntil: 'commit' }).catch(() => {}); await page.getByRole('button', { name: /^Crear nuevo/ }).first().waitFor({ timeout: 90000 }).catch(() => {}); continue; } errores++; fallos.push({ empresa: emp.sigla, mes, libro: libro.nombre, error: e.message }); log(`  ERROR: ${e.message} (si el libro quedó creado en D365, bórralo a mano)`); await diagnostico(page, `${emp.sigla}-${mes}-${libro.nombre}`); await page.goto(URL(emp.cmp), { waitUntil: 'commit' }).catch(() => {}); await page.waitForTimeout(8000); }
        }
      }
    }
  } finally {
    await ctx.close();
  }
  // Estado para la app (la lee desde la carpeta) y aviso por correo si algo ha fallado
  const ahora = new Date().toISOString();
  Object.keys(estado.hechos).sort().slice(0, -400).forEach((k) => delete estado.hechos[k]);
  estado.ultima = { fecha: ahora, semana: sem, anio: dom.getFullYear(), meses, errores: fallos.length, fallos };
  estado.aviso = fallos.length ? `Descarga de D365: falló ${fallos.map((f) => `${f.empresa} ${f.libro} ${f.mes}`).join(', ')}. Vuelve a lanzarlo desde Ejecutar tareas.` : null;
  if (!SOLO_BORRAR) { try { fs.writeFileSync(rutaEstado, JSON.stringify(estado, null, 1)); } catch (e) { log('No se pudo escribir estado.json: ' + e.message); } }
  if (fallos.length && !FORZAR && !MANUAL && !SOLO_BORRAR) avisarPorCorreo(`Libros de IVA D365: hay empresas sin descargar (semana ${sem})`, estado.aviso + '\n\n' + fallos.map((f) => `- ${f.empresa} ${f.libro} ${f.mes}: ${f.error}`).join('\n') + '\n\nDetalle: ' + LOG);
  try { require('./aviso').avisar('Libros IVA D365', { ok: !errores, texto: errores ? (estado.aviso || `Hubo ${errores} errores`) : `Semana ${sem}: descarga terminada sin errores` }); } catch { /* sin aviso */ }
  log(`=== Fin · errores: ${errores}`);
  process.exit(errores ? 1 : 0);
})().catch((e) => { log('ERROR general: ' + e.message); try { require('./aviso').avisar('Libros IVA D365', { ok: false, texto: 'Error general: ' + e.message }); } catch { /* sin aviso */ } process.exit(1); });
