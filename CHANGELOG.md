# Versiones

Cada versión corresponde a una publicación del Excel "Reglas de validación" de SUNAT y tiene un tag
con su fecha (`AAAA.MM.DD`). El Excel "Validaciones GRE" de la guía de remisión se publica por separado:
sus versiones van con el prefijo `gre-` (`gre-AAAA.MM.DD`).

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
