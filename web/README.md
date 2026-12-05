# Visor web de las reglas de validación

Página estática (HTML, CSS y JavaScript sin dependencias ni compilación) que muestra el contenido
de [`datos/`](../docs/formato.md): reglas por comprobante, códigos de retorno, catálogos, control de
cambios, listados y parámetros. Lee los JSON en el navegador; no necesita servidor de aplicación.

## Verlo en local

```bash
python3 scripts/construir_web.py               # arma _site/ con web/ y datos/
python3 -m http.server -d _site 8000           # http://localhost:8000
```

El visor busca los datos en `datos/` junto a `index.html`; con `?datos=<url>` se puede apuntar a
otra copia de los datos.

## Rutas

Cada vista tiene una URL que se puede compartir; los filtros quedan en la URL.

| Ruta | Vista |
|---|---|
| `#/` | comprobantes y resumen |
| `#/reglas/<comprobante>?q=&tipo=&estado=` | reglas de un comprobante (`factura`, `nota-credito`...) |
| `#/regla/<id>` | una regla por su id estable (`NC-2073-1`) |
| `#/codigos`, `#/codigo/<código>` | códigos de retorno y en qué reglas se usa cada uno |
| `#/catalogos`, `#/catalogo/<número>` | catálogos (el 25 se carga desde el CSV) |
| `#/cambios?v=&c=&t=` | control de cambios por versión, comprobante y tipo |
| `#/listados`, `#/parametros` | estructura de los listados y parámetros de SUNAT |

## Publicar

`.github/workflows/web.yml` publica el sitio en GitHub Pages al actualizar `datos/` o `web/` en
`main` (o a mano con *Run workflow*). Hay que activar una vez **Settings → Pages → Source:
GitHub Actions**. El sitio ocupa unos 8 MB (el catálogo 25 son 2,2 MB y se carga solo al abrirlo).
