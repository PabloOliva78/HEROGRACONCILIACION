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

En **Ajustes** se ve si la app está en web o en local, y dónde se guarda la copia. Es **una sola copia** (`conta-copia-seguridad.json`) que se hace sola una vez al día y sustituye a la anterior.

- **Programa de Windows (.exe):** por defecto en `Documentos\Conta`; «Elegir carpeta…» abre el selector de Windows (usa `main.js` y `preload.js`).
- **Chrome o Edge:** «Elegir carpeta…» una vez; el navegador puede pedir permiso al empezar cada sesión.
- **Otros navegadores:** «Guardar ahora» descarga el archivo.

«Restaurar…» sustituye todos los datos por los del archivo elegido.

## Modo de trabajo

En **Ajustes** se elige entre **Local** (datos en este equipo) y **Web con repositorio**: la copia de seguridad diaria se guarda en un archivo de un repositorio de GitHub (propietario/nombre, rama y archivo) con un token de acceso. El repositorio puede ser público o privado. Si es **público**, los datos se suben **cifrados** (AES-256, contraseña que eliges tú) y, sin contraseña, no se sube nada. El token y la contraseña se guardan solo en el navegador; guarda la contraseña aparte, porque sin ella no se recuperan los datos.
