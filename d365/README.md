# Tareas de D365 (servicio local)

Scripts que leen D365 (solo consulta) y dejan Excel/CSV en `G:\Mi unidad\LIBROS IVA D365` para que la app los recoja con el botón «Recoger de D365».
Corren en el PC del usuario con Playwright y una sesión de Chrome ya iniciada (`login.js`); la app los lanza a través de `servidor-d365.js` (solo escucha en 127.0.0.1 y solo acepta peticiones de la propia app).

| Tarea | Script | Resultado |
|---|---|---|
| Libros de IVA | `descargar-libros.js`, `semanal.js` | `D365_<SIGLA>_Repercutido/Soportado_AAAA-MM.xlsx` |
| Cuentas 472/477 y mayores | `cuentas.js`, `descargar-472-477.js` | libros de cuentas |
| Intrastat | `intrastat-mensual.js` | `D365_<SIGLA>_Intrastat_AAAA-MM.xlsx` |
| SII | `sii.js` | `sii\SII_<SIGLA>_Emitidas/Recibidas_AAAA-MM.csv` |
| Sumas y saldos | `sumas.js` | `sumas\D365_<SIGLA>_SumasSaldos_AAAA-MM.xlsx` |
| Pendientes | `pendientes.js` | pendientes de cobro y pago |
| Transacciones de inventario | `inventario.js` | `D365_<SIGLA>_Inventario_AAAA-MM.xlsx` |
| Líneas de facturas de proveedor | `lineas-compra.js` | `D365_<SIGLA>_LineasCompra_AAAA-MM.xlsx` |
| Líneas de pedidos de venta | `lineas-venta.js` | `D365_<SIGLA>_LineasVenta_AAAA-MM.xlsx` (hojas Facturas y Lineas) |

## Puesta en marcha
1. `npm install` (adm-zip, playwright-core, xlsx) y Chrome instalado.
2. Copia `empresas.EJEMPLO.json` a `empresas.json` y rellénalo con las empresas reales (ese fichero no se sube).
3. `node login.js` e inicia sesión en D365 una vez; la sesión queda en la carpeta `perfil-d365` (tampoco se sube).
4. Arranca el servicio con `servidor-d365.vbs` (tarea de Windows «Servidor D365 local»).

Los scripts no guardan contraseñas ni códigos. Si un script falla, no guarda fichero y lo deja en `registro.log`.