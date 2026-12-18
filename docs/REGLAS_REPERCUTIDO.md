# Reglas de los libros de IVA (repercutido = facturas de cliente, soportado = facturas de proveedor)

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

## Resultado cruzando la muestra del repercutido con la del soportado
- 8 líneas autorrepercutidas del repercutido (5 `S.NC.ISP.A`, 2 `R.UE.RD`, 1 `R.UE.NR.SR`) vienen con % y cuota **negativos**, mientras que su gemela del soportado (`S.NC.ISP`, `S.UE.RD`, `S.UE.NR.SR`) va en positivo. Incumplen R6 (error). El botón **Corregir signos** del control las iguala a su homónimo.
- 3 líneas de retención (`I.ALQ` ×1, `I.INT` ×2) vienen en el fichero del soportado con tipo de libro «repercutidos»: se quedan en el soportado (ver reglas de retenciones).

# Libro soportado (facturas de proveedor)

## Catálogo
| Grupo | Códigos | % IVA |
|---|---|---|
| Compras sujetas y no exentas | S.NC.NR / RD / RDN / SR / SRN | 21 / 10 / 5 / 4 / 2 |
| | S.NC.ISP, S.ISP.NR, S.ISP.RD (inversión sujeto pasivo) | 21 / 21 / 10 |
| | IN.NR / RD / SR (bienes de inversión) | 21 / 10 / 4 |
| Compras sujetas y exentas | S.UE.NR / RD / SR (adquisiciones intracom. bienes) | 21 / 10 / 4 |
| | S.UE.NR.SR, NR.S, RD.SR, RD.S, SR.SR (servicios) | 21 / 21 / 10 / 10 / 4 |
| | S.NC.EX (art. 20), S.EX.NR / RD / SR (importaciones de bienes, art. 21) | 0 |
| Compras no sujetas | S.NAC.NS7-14, S.NAC.NS | 0 |
| | S.EX.NR.S / S.EX.RD.S (importaciones de servicios, N.S.R.L.) | 21 / 10 |
| IVA diferido (DUA) | DUA, DUARED, DUALCNR, DUALCRED | 21 / 10 / 21 / 10 |
| Retenciones modelo 111 | I.PR.GN, I.PR.PRA, I.PR.SR, I.NM | -15 / -7 / -1 / 0 |
| Retenciones modelo 115 | I.ALQ | -19 |
| Retenciones modelo 123 | I.INT, I.DV, I.DV.E | -19 / -19 / 0 |

## Reglas
Son las mismas R1 a R12 del repercutido, con estas diferencias:
- **R7 Retenciones (error):** la cuota va con el signo cambiado: cuota = −(base × %) (con % −19: base positiva → cuota positiva; abono → negativa).
- **R6 Homónimo (aviso):** `S.NC.ISP`, `S.ISP.NR/RD` y `S.UE.*` deben tener su gemela en el libro cliente (`S.NC.ISP.A`, `R.ISP.*`, `R.UE.*`). Solo se comprueba cuando ya hay autorrepercutidos en el libro cliente.
- **R10 NIF:** `S.UE.*` exige NIF-IVA de otro país UE con prefijo; `S.EX.*` (importación) avisa si el NIF es de un país UE o español; nacionales con NIF extranjero. Las líneas DUA no se comprueban (llevan el NIF propio).
- **R11:** también avisa de factura sin fecha, y de facturas de un ejercicio anterior contabilizadas en el actual.
- **R12:** la duplicada incluye el NIF.

## Resultado en la muestra del soportado (609 líneas)
- 5 errores R1: código `S.UE.EX` (no está en el documento de códigos).
- Avisos: 23 de fechas (4 sin fecha de factura, 2 con factura posterior a la contable, el resto facturas de 2025), 4 NIF de importación, 2 NIF UE sin prefijo, 1 base cero, 1 NIF con puntos (`CHE116.289.746`).
- Cuotas y % correctos en todas las líneas.

## Retenciones: a qué libro van y cambio de signo
- Los códigos `I.*` (`I.ALQ`, `I.INT`, `I.PR.GN`, `I.PR.PRA`, `I.PR.SR`, `I.NM`, `I.DV`, `I.DV.E`) son **siempre libro soportado**: si vienen en el fichero del repercutido, pasan al soportado.
- `R.I.ALQ` y `R.I.INT` son **siempre repercutido**.
- A **todas** las líneas de retención (`I.*` y `R.I.*`) se les **cambia el signo de la cuota** al cargarlas (− pasa a +, + pasa a −). El % queda como en el catálogo (−19, −15…). Se hace una sola vez; al recargar el mismo fichero no se duplican.

# Libros SII y Modelo 303 (desde el SII)
Origen: CSV de la sede de la AEAT (emitidas y recibidas) y los documentos «Bloques funcionales» (IVA devengado, IVA deducible, Información adicional).
- **Cruce con el libro:** por número de factura. Emitidas: base, cuota, recargo, exenta y no sujeto. Recibidas: base y cuota totales (el SII reparte ISP / no ISP de otra forma que el libro).
- **Modelo 303 (calculado):** devengado 150-152, 01-03, 04-06, 07-09, 10-11 (AIB), 12-13 (ISP), 14-15 (abonos y rectificativas), recargos 19-21, 22-24, 156-158 y 168-170, 25-26; total 27. Deducible 28-29, 30-31, 32-33, 34-35, 36-37, 38-39, 40-41; total 45. Resultado 46 = 27 − 45. Información adicional 59, 60, 120 y 122.
- Emitidas: fecha de operación (o de expedición) dentro del periodo; solo líneas con cuota > 0 en 01-09; líneas con cuota negativa a 14-15.
- Recibidas: periodo de la factura = periodo del modelo; si la cuota deducible es 0, la base es 0; facturas a deducir en periodo posterior solo en ese periodo; DUA (F5) a 32-35 y clave 09 a 10-11 y 36-39.
- Comprobación con la muestra de marzo 2026: el total a deducir (casilla 45) coincide con la suma de «Cuota Deducible» del SII (1.915.703,76 €).

## Contraste con el 303 presentado (HEROGRA FERTILIZANTES, 2026-03)
Con la fecha de presentación (15-04-2026) como corte de registro, las 30 casillas comprobadas coinciden al céntimo con el modelo oficial: 04/06, 07/09, 10 a 15, 19/21, 27, 28/29, 32/33, 36/37, 40/41, 45, 46, 59, 60, 64, 66, 69 y 71.
- Una factura recibida del periodo 03 (registrada el 16-04, después de presentar) no entró en el modelo: por eso existe el filtro «Excluir las recibidas registradas después del…».
- Las AIB e ISP con cuota negativa, no rectificativas, van a las casillas 14/15 del devengado.
- IVA a la importación liquidado por la Aduana (77) = cuota de las casillas 33 y 35; el resultado (69) es 66 + 77 − 78 + 68 + 108.
