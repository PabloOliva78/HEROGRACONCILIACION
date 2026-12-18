# Reglas del libro repercutido (facturas de cliente)

Origen: documento `CODIGOS_DYNAMICS_CLAUDE.xlsx` y muestra `Líneas de informes de IVA` (marzo 2026, 2.373 líneas).

## Catálogo de códigos
| Grupo | Código | % IVA |
|---|---|---|
| Ventas sujetas y no exentas | R.NC.NR / RD / RDN / SR / SRN | 21 / 10 / 5 / 4 / 2 |
| | R.RC.NR / RD / SR (recargo de equivalencia) | 5,2 / 1,4 / 0,5 |
| Ventas sujetas y exentas | R.NC.EX (art. 20), R.EX (art. 21), R.UE (art. 25), R.ISP | 0 |
| Ventas no sujetas | R.NAC.NS (art. 7 y 14), R.UE.S (N.S.R.L.), R.EX.S | 0 |
| Autorrepercutido · cargo revertido | R.UE.NR / RD / SR (bienes) | 21 / 10 / 4 |
| | R.UE.NR.SR, R.UE.NR.S / R.UE.RD.SR, R.UE.RD.S / R.UE.SR.SR (servicios) | 21 / 10 / 4 |
| | S.NC.ISP.A, R.ISP.NR, R.ISP.RD | 21 / 21 / 10 |
| Retenciones (modelo 200) | R.I.ALQ, R.I.INT | -19 |

## Reglas
**Errores (rojo)**
- R1 Código reconocido: debe estar en el catálogo.
- R2 Porcentaje acorde al código (en autorrepercutidos se admite el signo contrario).
- R3 Cuota = base × % (tolerancia 0,011 €).
- R4 Exentas, no sujetas, exportación e intracomunitarias: % 0 y cuota 0.
- R5 Base y cuota con el mismo signo (abonos). No aplica a autorrepercutidos ni retenciones.
- R6 Autorrepercutidos: mismo signo en base y cuota que su homónimo del libro proveedor (mismo asiento y factura, misma base).
- R10 NIF vacío.

**Avisos (ámbar)**
- R6 Autorrepercutido sin línea gemela en el proveedor (solo cuando ya hay libro proveedor cargado).
- R7 Retenciones: la cuota cambia de signo (negativa).
- R8 Recargo de equivalencia (R.RC.*) sin su línea R.NC.* en la misma factura y con la misma base.
- R9 Base 0.
- R10 NIF con espacios, guiones o caracteres invisibles; R.UE / R.UE.S sin NIF-IVA de otro país UE con prefijo; R.EX con NIF de país UE o NIF español de la península (solo Canarias, Ceuta y Melilla); códigos nacionales con NIF extranjero.
- R11 Fecha de factura posterior a la contable; fecha fuera del ejercicio de Ajustes.
- R12 Línea duplicada (misma factura, código, base y cuota).

## Lectura del archivo
- Las líneas de tipo de libro «Impuestos soportados» con códigos autorrepercutidos se aceptan en el repercutido.
- Resultado en la muestra: 0 errores y 125 avisos (30 base 0, 88 R.UE sin prefijo de país, 6 NIF con formato raro, 1 exportación con NIF francés).
