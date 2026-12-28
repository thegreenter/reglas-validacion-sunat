# Versiones

Cada versión corresponde a una publicación del Excel "Reglas de validación" de SUNAT y tiene un tag
con su fecha (`AAAA.MM.DD`). El Excel "Validaciones GRE" de la guía de remisión se publica por separado:
sus versiones van con el prefijo `gre-` (`gre-AAAA.MM.DD`).

## 2026.12.17

Excel publicado por SUNAT el 17/12/2026 como `AjustesValidacionesCPEv20261217.xlsx`
(`fuente/excel/Reglasdevalidacion-17.12.2026.xlsx`). Incluye los ajustes del 25/11/2026 y del 17/12/2026:
8 entradas nuevas en el control de cambios (570). No cambia el número de reglas, códigos ni catálogos.

- **Tasa especial del IGV de 15 %**, vigente desde el 01/01/2027:
  - Factura y boleta (3291, 4290, 4439, 3279, 4310): los cálculos usan 18 % o 15 % (antes 18 % o 10.5 %).
  - Notas de crédito y débito (3291, 4290, 4439): 10, 10.5, 15 o 18 %, según la fecha de emisión del
    documento que se modifica. La 4439 solo aplica si ese documento es factura o boleta.
  - 2993 (factura, boleta y notas): la tasa de la línea debe ser la vigente; antes solo se exigía que no
    fuera 0. Cambian los mensajes de 2993 y 3462.
- **Resumen diario**, vigente desde el 01/01/2027: la 3504 compara con la tasa vigente en lugar de una lista
  fija; la 4019 calcula con la tasa declarada, baja la tolerancia de 5 a 1 y vale también para las notas. Se
  eliminan `RC-4019-2` y `RC-4019-4`; las dos que quedan se reescribieron y pasan de `RC-4019-1` y `RC-4019-3`
  a `RC-4019-5` y `RC-4019-6`.
- **Código de producto SUNAT** (3496 y 3506): se posterga del 01/01/2027 al 01/01/2028. En la factura, la
  boleta y las notas, `severidadPorFecha` de la 3496 pasa a 2028-01-01.
- El Excel dice "FAC, BOL, NC, NC y LC" en el cambio `cc-2026-12-17-1`: parece una errata por "NC y ND", pero
  se conserva como está, así que `comprobantes` no incluye `nota-debito`.
- Extractor: al emparejar reglas con la versión anterior, los empates se resuelven por campo y los textos
  largos se comparan completos; antes se intercambiaban o perdían ids.

## gre-2026.11.06

Se agrega la guía de remisión electrónica en `datos/gre/`, extraída del Excel "Validaciones GRE"
publicado por SUNAT el 06/11/2026 (`fuente/excel/ValidacionesGREv20261106_publicacion_v1.0.xlsx`).

- Hojas General, Guía-Remitente2_0 y Guía-Transportista2_0 (801 reglas, prefijos de id `GREGEN`,
  `GRER` y `GRET`), 2 040 códigos de retorno, 15 catálogos (incluido el D-37, propio de la GRE),
  69 palabras clave y 76 entradas del control de cambios.
- Nuevo en el formato: `validadaEn` (columna "REST o XSL") en las reglas, `palabras-clave.json`,
  catálogos con número `D-NN`, listados que solo nombra la GRE, tipo de cambio `aclaracion`,
  `conjuntos` en `datos/manifest.json` y `conjunto` en `datos/gre/manifest.json`.
- El visor web muestra la GRE en `#/gre/`.
- Avisos del extractor: el catálogo 62 repite filas idénticas de las partidas 2602000000 (3 veces) y
  2611000000 (2 veces).

## 2026.08.26

Primera versión. Excel publicado por SUNAT el 26/08/2026 (`fuente/excel/Reglasdevalidacion-26.08.2026.xlsx`).

- 18 hojas de reglas (3 992 reglas), 2 077 códigos de retorno, 45 catálogos, 11 listados,
  24 parámetros y 562 entradas del control de cambios.
- Avisos del extractor: el catálogo 25.3 (tachado) repite el código 24122004; la regla
  `DAESEAE-2022-1` aparece como "~~OBSERV~~ ERROR" sin fecha de paso a error en el control de cambios.
