# Reglas de validación de SUNAT en datos abiertos

El Excel **"Reglas de validación"** que SUNAT publica para los comprobantes de pago electrónicos,
convertido a JSON con esquemas: reglas por comprobante, códigos de retorno, catálogos (Anexo 8),
listados, parámetros y control de cambios. Sirve a cualquier implementación (XSL, Java, .NET,
JavaScript, una página web) y se versiona por fecha de publicación de SUNAT.

La **guía de remisión electrónica** (GRE remitente y transportista) tiene su propio Excel,
**"Validaciones GRE"**, con sus propios códigos de retorno, catálogos y control de cambios: se
extrae aparte, con el mismo formato, en [`datos/gre/`](datos/gre).

> **No es una publicación oficial.** La fuente son los Excel publicados por SUNAT en
> [cpe.sunat.gob.pe](https://cpe.sunat.gob.pe). Ante cualquier diferencia vale el Excel. Los archivos
> de `datos/` se generan con [`scripts/extraer_datos.py`](scripts/extraer_datos.py) y **no se editan
> a mano**.

Versión actual: **2026.12.17** (Excel publicado el 17/12/2026): 18 comprobantes, 3 977 reglas,
2 077 códigos de retorno, 45 catálogos y 570 entradas del control de cambios.

GRE: **2026.11.06** (Excel "Validaciones GRE" publicado el 06/11/2026): remitente, transportista y
General, 801 reglas, 2 040 códigos de retorno, 15 catálogos, 69 palabras clave y 76 entradas del
control de cambios.

## Contenido

```
datos/                         generado desde el Excel (ver docs/formato.md)
  manifest.json                versión, Excel fuente (sha256) y conteos
  comprobantes.json            hoja del Excel <-> comprobante
  reglas/<comprobante>.json    secciones -> campos -> elementos (tag UBL) -> reglas
  codigos-retorno.json         códigos de error y observación
  catalogos/indice.json        catálogos del Anexo 8
  catalogos/<NN>.json          un catálogo (el 25 también en 25.csv)
  listados.json                estructura de los listados de SUNAT
  parametros.json              estructura de los parámetros de SUNAT
  control-cambios.json         historial de cambios normalizado
  gre/                         guía de remisión (Excel "Validaciones GRE"): mismos archivos, salvo
                               listados y parámetros, más palabras-clave.json
esquemas/                      JSON Schema 2020-12 de cada archivo
fuente/excel/                  Excel originales de SUNAT (CPE y GRE), sin modificar
fuente/externos/               catálogos que el Excel solo nombra (02, 03, 04, 13 y 25), del SFS de SUNAT
docs/formato.md                formato de los datos, identificadores y campos derivados
scripts/                       extractor y armado del sitio web
web/                           visor web estático
```

## Usar los datos

Los archivos se pueden leer directamente desde GitHub, fijando la versión con un tag:

```
https://raw.githubusercontent.com/thegreenter/reglas-validacion-sunat/<tag>/datos/reglas/factura.json
```

Cada regla tiene un id estable entre versiones (`FAC-3496-1`, `NC-2073-1`, `GRER-3441-1`), y cada
campo y cambio también; ver [docs/formato.md](docs/formato.md#identificadores). El mensaje de una
regla es la descripción de su código en el `codigos-retorno.json` de su conjunto (`datos/` o
`datos/gre/`: algunos códigos tienen otra descripción en el Excel de la GRE).

Ejemplo en Python, las reglas vigentes de error de la nota de crédito:

```python
import json

datos = json.load(open("datos/reglas/nota-credito.json", encoding="utf-8"))
for seccion in datos["secciones"]:
    for campo in seccion["campos"]:
        for elemento in campo["elementos"]:
            for regla in elemento["reglas"]:
                if regla["estado"] == "vigente" and regla["tipo"] == "ERR":
                    print(regla["id"], elemento["tagUbl"], regla["condicion"])
```

## Visor web

[`web/`](web/README.md) es una página estática que muestra los datos con búsqueda, filtros y enlaces
por id de regla, código o catálogo; la guía de remisión está en `#/gre/`. Para verla en local:

```bash
python3 scripts/construir_web.py
python3 -m http.server -d _site 8000
```

El workflow [`web.yml`](.github/workflows/web.yml) la publica en GitHub Pages desde `main`
(activar una vez **Settings → Pages → Source: GitHub Actions**).

## Actualizar a una versión nueva del Excel

1. Guardar el Excel en `fuente/excel/` con la fecha en el nombre (`Reglasdevalidacion-DD.MM.AAAA.xlsx`;
   SUNAT puede publicarlo con otro nombre, p. ej. `AjustesValidacionesCPEvAAAAMMDD.xlsx`;
   el de la GRE con el nombre de SUNAT, `ValidacionesGREvAAAAMMDD_publicacion_v1.0.xlsx`) y borrar el
   anterior del mismo conjunto. Las versiones anteriores se recuperan de los tags.
2. Regenerar y revisar los avisos (el conjunto, CPE o GRE, se deduce del nombre del Excel):
   ```bash
   pip install -r scripts/requirements.txt
   python3 scripts/extraer_datos.py fuente/excel/Reglasdevalidacion-DD.MM.AAAA.xlsx --avisos
   python3 scripts/extraer_datos.py fuente/excel/ValidacionesGREvAAAAMMDD_publicacion_v1.0.xlsx --avisos
   ```
   Los ids de reglas se conservan emparejando cada regla con la de la versión anterior.
3. Si SUNAT actualizó los catálogos externos (`cat_02/03/04/13/25.xml` del SFS), reemplazarlos en
   `fuente/externos/`.
4. Revisar el diff de `datos/`, anotar la versión en [CHANGELOG.md](CHANGELOG.md), hacer commit y
   crear el tag `AAAA.MM.DD` con la fecha de publicación (`gre-AAAA.MM.DD` para el Excel de la GRE).

El CI ([`ci.yml`](.github/workflows/ci.yml)) regenera los dos conjuntos y falla si `datos/` no
coincide con los Excel o no cumple los esquemas.

## Proyectos que lo usan

- [thegreenter/sunat-xsl-reglas](https://github.com/thegreenter/sunat-xsl-reglas): XSL de validación
  de los comprobantes; sincroniza sus catálogos XML con `datos/catalogos/`.
