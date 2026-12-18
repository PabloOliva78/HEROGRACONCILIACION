# Conta

Programa de contabilidad local. Funciona sin internet; los datos se guardan en el equipo (localStorage).

## Uso rápido (navegador)
Abre `app/index.html` con Chrome, Edge o Firefox.

## Ejecutable de Windows
```bash
npm install
npm run build:win
```
Genera `dist/Conta-win32-x64/Conta.exe`. Para actualizar, sustituye esa carpeta por la nueva.

## Módulos
- Contabilidad: Cuentas contables, Libro facturas cliente, Libro facturas proveedor
- Fiscal: Libro SII emitidas, Libro SII recibidas, Autoliquidaciones (111, 115, 123, 202, 303, 349), Informativas (180, 190, 193, 232 e Intrastat, este con carga del fichero del ERP); Laboral: Nómina mes y Nómina anual (Excel de la gestoría), Calendario fiscal
- Configuración: Ajustes

## Exportar a la AEAT

Cada modelo (salvo el 303) tiene un botón **Exportar fichero para la AEAT**:

| Modelo | Fichero | Diseño usado |
|---|---|---|
| 111, 115, 123, 202 | `NNN.txt` (registro con etiquetas `<T…>`) | Diseño de registro de la sede de la AEAT |
| 232 | `232.txt` | DR232 ejercicio 2026 y siguientes |
| 349, 180, 190, 193 | `NNN.txt` (registros de 500 posiciones) | Diseños lógicos de cada modelo |
| Intrastat | `INTRASTAT_*.txt` (EDIFACT CUSDEC/INSTAT) | Guía de usuario EDIFACT de Intrastat v3.0 |

Los ficheros se generan en ANSI (ISO-8859-1). **No están validados contra la AEAT**: importa cada fichero en el formulario de la sede antes de presentar.

## Copia de seguridad

En **Ajustes** se ve dónde se ejecuta la app (web o local) y dónde se guarda la copia. Es **una sola copia** (`copia-seguridad.json`) que cada día sustituye a la anterior.

- **Programa de Windows (.exe):** `Documentos\Conta\copia-seguridad.json`, automática (necesita `main.js` y `preload.js` de este repositorio).
- **Chrome o Edge:** eliges el archivo una vez con «Elegir dónde guardarla»; el navegador puede pedir permiso de escritura al empezar cada sesión.
- **Otros navegadores:** «Guardar copia ahora» descarga el archivo.

Opciones: copia diaria automática y guardado de la copia tras cada cambio. «Restaurar desde una copia…» sustituye todos los datos por los del archivo.
