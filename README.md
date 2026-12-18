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
- Fiscal: Libro SII emitidas, Libro SII recibidas, Autoliquidaciones (111, 115, 123, 202, 303, 349), Informativas (180, 190, 193, 232 e Intrastat, este con carga del fichero del ERP), Calendario fiscal
- Configuración: Ajustes
