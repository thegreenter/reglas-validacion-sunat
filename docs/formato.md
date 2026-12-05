# Formato de los datos

Descripción de los archivos de [`datos/`](../datos), cómo se relacionan y qué parte es interpretación
del extractor. Los esquemas que los validan están en [`esquemas/`](../esquemas).

## Estructura

| Archivo | Contenido | Esquema |
|---|---|---|
| `manifest.json` | versión (fecha de publicación SUNAT), archivo fuente con su sha256, hojas extraídas y conteos | `manifest` |
| `comprobantes.json` | hoja del Excel ↔ comprobante (clave, prefijo de ids, tipo de documento) | `comprobantes` |
| `reglas/<comprobante>.json` | secciones → campos → elementos (tag UBL) → reglas, una por hoja del Excel | `reglas` |
| `codigos-retorno.json` | hoja CódigosRetorno: código, descripción, categoría (excepción/error/observación) | `codigos-retorno` |
| `catalogos/indice.json` | lista de catálogos, su archivo y número de entradas | `catalogos-indice` |
| `catalogos/<NN>.json` | un catálogo: columnas declaradas y entradas | `catalogo` |
| `catalogos/25.csv` | entradas del catálogo 25 (≈53 000; el JSON apunta aquí con `entradasEn`) | — |
| `listados.json` | estructura de los listados de SUNAT (padrones, contribuyentes…); los datos son internos de SUNAT | `listados` |
| `parametros.json` | estructura de los parámetros de SUNAT (argumento y valor) | `parametros` |
| `control-cambios.json` | hoja Control de Cambios normalizada, con el texto original | `control-cambios` |

Los esquemas están en [`esquemas/`](../esquemas) (JSON Schema 2020-12, `$id` `urn:reglas-sunat:<nombre>`;
`comun.schema.json` tiene las definiciones compartidas).

### Conjuntos de datos: CPE y GRE

SUNAT publica dos Excel independientes, cada uno con su versión, sus códigos de retorno, sus catálogos
y su control de cambios. Cada uno se extrae en su carpeta con los mismos archivos y esquemas:

| Carpeta | Excel | Comprobantes (prefijo de ids) |
|---|---|---|
| `datos/` | "Reglas de validación" (comprobantes de pago electrónicos) | los 18 de `comprobantes.json` |
| `datos/gre/` | "Validaciones GRE" (guía de remisión electrónica) | `gre-general` (`GREGEN`), `guia-remitente` (`GRER`, tipo 09), `guia-transportista` (`GRET`, tipo 31) |

- `datos/manifest.json` lista los demás conjuntos en `conjuntos` (`{"gre": "gre"}`) y
  `datos/gre/manifest.json` lleva `"conjunto": "gre"`.
- Un código o un catálogo se busca **en su conjunto**: el Excel de la GRE trae su propia hoja
  CódigosRetorno (algunas descripciones difieren del de CPE, p. ej. 3419 o 4383) y sus catálogos
  (el 61 y el 65 tienen más entradas; el D-37 solo existe en la GRE).
- El Excel de la GRE no tiene hojas Listados ni Parámetros: `datos/gre/` no trae `listados.json` ni
  `parametros.json`. Las claves de listado y los parámetros que comparte con CPE se describen en los de
  `datos/`; los listados que solo nombra la GRE (`padron-reniec`, `placas-mtc`, `detalle-dam-ds`...)
  no tienen estructura publicada.
- `datos/gre/palabras-clave.json` (esquema `palabras-clave`) es la hoja Palabras Clave: descripciones
  aceptadas para el motivo de traslado "Otros", cada una con su tipo de búsqueda (exacta y/o dentro del
  texto). La usan las reglas con el listado `palabras-clave`.
- Los catálogos externos (03, 13, 25) salen de los mismos archivos del SFS; el 25 de la GRE apunta al
  CSV del conjunto principal (`"entradasEn": "../catalogos/25.csv"`, ruta relativa a `datos/gre/`).

### Reglas

```
secciones[]            "Datos de la nota de crédito", "Datos del emisor"...
  campos[]             fila N° / DATO del Excel (id, numeros, dato, nivel global|item)
    elementos[]        un tag UBL o atributo (ruta completa, condición M/C/O, tipo y longitud, formato)
      reglas[]         una fila de VALIDACIÓN: id, codigo, tipo ERR|OBS, condicion, estado...
```

- El **mensaje** de una regla no se repite: es la descripción de su código en `codigos-retorno.json`
  (en el Excel es un BUSCARV).
- Una regla en celdas combinadas que abarca varios tags aparece en cada elemento con el mismo `id`.
- `listados`, `catalogos` y `parametros` de cada regla salen de la columna LISTADOS y referencian
  `listados.json` (por `clave`), `catalogos/<NN>.json` y `parametros.json` (por código).
- Texto tachado = eliminado: la regla queda con `estado: "eliminada"` y el fragmento tachado en
  `condicionEliminada`. Un tipo tachado (`~~OBSERV~~ ERROR`) se guarda como `tipoAnterior`.
- Solo GRE: `validadaEn` es la columna "REST o XSL" (`XSL`: validación del XML; `REST`: la hace el
  servicio de SUNAT con sus datos; `null` si la celda está vacía).
- Una fila con VALIDACIÓN propia pero con la celda CÓDIGO combinada con la fila anterior es una nota
  que continúa el texto de esa regla (se agrega a `condicion` en otra línea).

### Catálogos

Cada catálogo declara sus `columnas` (la llave siempre es `codigo`); una columna con `referencia`
contiene códigos de otro catálogo (p. ej. el `codigoTributo` del catálogo 07 apunta al 05).
Los catálogos que el Excel solo nombra (ISO 4217, UN/ECE Rec 20, UBIGEO, UNSPSC: 02, 03, 04, 13 y
25) tienen `fuente.tipo = "externa"` y sus entradas se toman de los `cat_XX.xml` del SFS de SUNAT
copiados en [`fuente/externos/`](../fuente/externos) (`fuente.datos`). Los subcatálogos tachados (25.1, 25.2, 25.3) quedan con
`estado: "eliminado"`.

## Identificadores

Los ids son estables entre versiones del Excel, para poder enlazarlos (web, issues, código):

- **Regla:** `<PREFIJO>-<codigo>-<n>`, p. ej. `NC-2073-1` o `GRER-3441-1`. `SC` cuando la regla no tiene
  código. Los prefijos no se repiten entre conjuntos.
- **Campo:** `<PREFIJO>.<dato-normalizado>`, p. ej. `NC.version-de-la-estructura-del-documento`.
- **Cambio:** `cc-<fechaVersion>-<n>`, p. ej. `cc-2026-08-26-1`; único dentro de su conjunto (`datos/` o `datos/gre/`).

Al regenerar, cada regla se empareja con la de la versión anterior (mismo código y tag, texto igual o
parecido) y conserva su id; una regla nueva recibe el siguiente `n` libre. `origen` (hoja y fila)
solo sirve para auditar: cambia entre versiones.

## Extraído y derivado

Casi todo se copia del Excel. Lo **derivado** (interpretado por el extractor) es:

| Campo | Cómo se obtiene |
|---|---|
| `elementos[].tagUbl` | ruta XPath limpia: sin la descripción entre paréntesis (va a `descripcionTag`), `cbc:ID@schemeID` → `cbc:ID/@schemeID`, atributos sueltos (`@currencyID`) resueltos contra el último elemento; el texto original queda en `tagUblOriginal` |
| `tipoLongitud.{tipo,min,max}` | parseo de `an..100`, `n3`... (el texto queda en `texto`; los montos como `n(12,2)` van en `formato`) |
| `reglas[].aplicaOse` | `false` si el texto dice "Validación no aplica para OSE" |
| `reglas[].severidadPorFecha` | reglas OBSERV → ERROR: fecha desde la que es error, tomada del Control de Cambios (`fuente` = id del cambio) |
| `reglas[].listados/catalogos/parametros` | normalización de la columna LISTADOS (el texto queda en `listadosOriginal`) |
| `codigos[].categoria` | rango del código: < 2000 excepción, < 4000 error, resto observación |
| `control-cambios`: `tipoCambio`, `comprobantes`, `vigencias` | normalización de textos libres (el texto queda en `original`); en la GRE la columna DOCUMENTO (`GRE-R`, `GRE-T`) da `guia-remitente` / `guia-transportista` |
| catálogo 51 `comprobantesAsociados.comprobantes` | normalización del texto a claves de comprobante |
