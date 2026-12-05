#!/usr/bin/env python3
"""Arma el sitio estatico del visor: copia web/ y datos/ en una carpeta lista para publicar.

  _site/index.html, app.js, estilos.css
  _site/datos/...   (los JSON y el CSV que lee el visor)

Uso:
  python3 scripts/construir_web.py                 # genera _site/
  python3 scripts/construir_web.py --salida /tmp/sitio
  python3 -m http.server -d _site 8000             # verlo en http://localhost:8000
"""
import argparse
import shutil
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
OMITIR_WEB = {"README.md"}


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--salida", default=str(RAIZ / "_site"))
    args = ap.parse_args()
    salida = Path(args.salida)
    if salida.exists():
        shutil.rmtree(salida)
    salida.mkdir(parents=True)
    for archivo in (RAIZ / "web").iterdir():
        if archivo.is_file() and archivo.name not in OMITIR_WEB:
            shutil.copy2(archivo, salida / archivo.name)
    shutil.copytree(RAIZ / "datos", salida / "datos")
    (salida / ".nojekyll").write_text("")
    total = sum(f.stat().st_size for f in salida.rglob("*") if f.is_file())
    print("Sitio en %s (%.1f MB)" % (salida, total / 1e6))


if __name__ == "__main__":
    main()
