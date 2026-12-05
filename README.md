# Reglas de validación de SUNAT en datos abiertos

El Excel **"Reglas de validación"** que SUNAT publica para los comprobantes de pago electrónicos,
convertido a JSON con esquemas: reglas por comprobante, códigos de retorno, catálogos (Anexo 8),
listados, parámetros y control de cambios. Sirve a cualquier implementación (XSL, Java, .NET,
JavaScript, una página web) y se versiona por fecha de publicación de SUNAT.

> **No es una publicación oficial.** La fuente es el Excel publicado por SUNAT en
> [cpe.sunat.gob.pe](https://cpe.sunat.gob.pe). Ante cualquier diferencia vale el Excel. Los archivos
> de `datos/` se generan con [`scripts/extraer_datos.py`](scripts/extraer_datos.py) y **no se editan
> a mano**.

Versión actual: **2026.08.26** (Excel publicado el 26/08/2026): 18 comprobantes, 3 992 reglas,
2 077 códigos de retorno, 45 catálogos y 562 entradas del control de cambios.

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
esquemas/                      JSON Schema 2020-12 de cada archivo
fuente/excel/                  Excel original de SUNAT, sin modificar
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

Cada regla tiene un id estable entre versiones (`FAC-3496-1`, `NC-2073-1`), y cada campo y cambio
también; ver [docs/formato.md](docs/formato.md#identificadores). El mensaje de una regla es la
descripción de su código en `codigos-retorno.json`.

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
por id de regla, código o catálogo. Para verla en local:

```bash
python3 scripts/construir_web.py
python3 -m http.server -d _site 8000
```

El workflow [`web.yml`](.github/workflows/web.yml) la publica en GitHub Pages desde `main`
(activar una vez **Settings → Pages → Source: GitHub Actions**).

## Actualizar a una versión nueva del Excel

1. Guardar el Excel en `fuente/excel/` con la fecha en el nombre (`Reglasdevalidacion-DD.MM.AAAA.xlsx`).
   Las versiones anteriores se recuperan de los tags, no hace falta conservarlas en la carpeta.
2. Regenerar y revisar los avisos:
   ```bash
   pip install -r scripts/requirements.txt
   python3 scripts/extraer_datos.py fuente/excel/Reglasdevalidacion-DD.MM.AAAA.xlsx --avisos
   ```
   Los ids de reglas se conservan emparejando cada regla con la de la versión anterior.
3. Si SUNAT actualizó los catálogos externos (`cat_02/03/04/13/25.xml` del SFS), reemplazarlos en
   `fuente/externos/`.
4. Revisar el diff de `datos/`, anotar la versión en [CHANGELOG.md](CHANGELOG.md), hacer commit y
   crear el tag `AAAA.MM.DD` con la fecha de publicación.

El CI ([`ci.yml`](.github/workflows/ci.yml)) regenera todo y falla si `datos/` no coincide con el
Excel o no cumple los esquemas.

## Proyectos que lo usan

- [thegreenter/sunat-xsl-reglas](https://github.com/thegreenter/sunat-xsl-reglas): XSL de validación
  de los comprobantes; sincroniza sus catálogos XML con `datos/catalogos/`.
