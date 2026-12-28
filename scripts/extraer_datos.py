#!/usr/bin/env python3
"""Extrae de los Excel de reglas de validacion de SUNAT los datos estructurados de datos/.

Hay dos conjuntos de datos, cada uno con su Excel y su version:
  cpe  datos/       Excel "Reglas de validacion" de los comprobantes de pago electronicos
  gre  datos/gre/   Excel "Validaciones GRE" de la guia de remision electronica (remitente y
                    transportista); no tiene hojas Listados ni Parametros, y agrega palabras-clave.json

Genera en cada conjunto (ver docs/formato.md y los esquemas en esquemas/):
  manifest.json             version, fuente (sha256) y conteos
  comprobantes.json         hojas del Excel <-> comprobante
  reglas/<comprobante>.json secciones -> campos -> elementos (tag UBL) -> reglas
  codigos-retorno.json      hoja CodigosRetorno
  catalogos/indice.json     lista de catalogos
  catalogos/<NN>.json       un archivo por catalogo (el 25 tambien en 25.csv)
  listados.json             estructura de los listados de SUNAT (hoja Listados)
  parametros.json           estructura de los parametros de SUNAT (hoja Parametros)
  control-cambios.json      hoja Control de Cambios normalizada
  palabras-clave.json       (solo GRE) hoja Palabras Clave

Los identificadores de reglas y campos se conservan entre ejecuciones: si ya existe
datos/reglas/<comprobante>.json, cada regla se empareja con la anterior (codigo, tag
y texto) y mantiene su id. Las reglas nuevas reciben un id nuevo.

Los catalogos externos (02, 03, 04, 13, 25: el Excel solo nombra el estandar) se leen de los
cat_XX.xml del SFS de SUNAT copiados en fuente/externos/.

Uso:
  python3 scripts/extraer_datos.py                            # todos los conjuntos, Excel de cada manifest
  python3 scripts/extraer_datos.py fuente/excel/Reglasdevalidacion-DD.MM.AAAA.xlsx   # version nueva (CPE)
  python3 scripts/extraer_datos.py fuente/excel/ValidacionesGREvAAAAMMDD_publicacion_v1.0.xlsx   # (GRE)
  python3 scripts/extraer_datos.py --conjunto gre             # solo un conjunto
  python3 scripts/extraer_datos.py --conjunto cpe --hojas NotaCredito2_0 Factura2_0
  python3 scripts/extraer_datos.py --verificar                # CI: datos/ esta al dia

Requiere: openpyxl, jsonschema (pip install -r scripts/requirements.txt)
"""
import argparse
import csv
import datetime as dt
import difflib
import hashlib
import io
import json
import re
import sys
import unicodedata
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree

ROOT = Path(__file__).resolve().parent.parent
DATOS = ROOT / "datos"
ESQUEMAS = ROOT / "esquemas"
EXTERNOS = ROOT / "fuente" / "externos"
VERSION_EXTRACTOR = "0.1.0"

# Hoja -> comprobante. tipoDocumento = catalogo 01 (None si no aplica)
COMPROBANTES = [
    ("General ", "general", "GEN", None),
    ("Firma", "firma", "FIRMA", None),
    ("Retenciones1_0", "retencion", "RET", "20"),
    ("Percepciones1_0", "percepcion", "PER", "40"),
    ("Comunicación de Baja1_0", "comunicacion-baja", "RA", None),
    ("Resumen Diario1_1", "resumen-diario", "RC", None),
    ("Resumen de reversiones1_0", "resumen-reversiones", "RR", None),
    ("Factura2_0", "factura", "FAC", "01"),
    ("Boleta2_0", "boleta", "BOL", "03"),
    ("NotaCredito2_0", "nota-credito", "NC", "07"),
    ("NotaDebito2_0", "nota-debito", "ND", "08"),
    ("LiquidacionCompra2_0", "liquidacion-compra", "LIQ", "04"),
    ("DAE-Adquirente2_0", "dae-adquirente", "DAEADQ", None),
    ("DAE-Operador2_0", "dae-operador", "DAEOP", None),
    ("DAE-SEAE", "dae-seae", "DAESEAE", None),
    ("DOAE-Atribución", "doae-atribucion", "DOAE", None),
    ("CDR-OSE-Resumen", "cdr-ose-resumen", "CDRRES", None),
    ("CDR-OSE-Comprobante", "cdr-ose-comprobante", "CDRCPE", None),
]

# Como aparece cada comprobante en textos libres (Control de Cambios, catalogo 51).
# Orden: primero los nombres largos para que "Boleta de venta" no se lea como "Boleta".
ALIAS_COMPROBANTES = [
    (r"resumen de reversiones", "resumen-reversiones"),
    (r"resumen diario", "resumen-diario"),
    (r"comunicaci[oó]n de baja", "comunicacion-baja"),
    (r"liquidaci[oó]n(es)? de compras?", "liquidacion-compra"),
    (r"notas? de cr[eé]dito", "nota-credito"),
    (r"notas? de d[eé]bito", "nota-debito"),
    (r"boletas? de venta", "boleta"),
    (r"boletas?", "boleta"),
    (r"facturas?", "factura"),
    (r"cdr-ose-?\s*comprobante", "cdr-ose-comprobante"),
    (r"cdr-ose-resumen", "cdr-ose-resumen"),
    (r"dae-seae", "dae-seae"),
    (r"dae-doae|doae-atribuci[oó]n", "doae-atribucion"),
    (r"dae-op", "dae-operador"),
    (r"dae-adq?", "dae-adquirente"),
    (r"retenciones", "retencion"),
    (r"percepciones", "percepcion"),
    (r"gu[ií]as?", "guia-remision"),
    (r"servicios p[uú]blicos", "servicios-publicos"),
    (r"cat[aá]logos?", "catalogos"),
    (r"general(es)?", "general"),
    (r"varios", "varios"),
    (r"lce?", "liquidacion-compra"),
    (r"fac", "factura"),
    (r"bol", "boleta"),
    (r"nc", "nota-credito"),
    (r"nd", "nota-debito"),
    (r"rc", "resumen-diario"),
]
CLAVES_EXTRA = ["guia-remision", "servicios-publicos", "catalogos", "varios"]

# Excel de la guia de remision electronica (GRE): hoja -> comprobante
COMPROBANTES_GRE = [
    ("General", "gre-general", "GREGEN", None),
    ("Guía-Remitente2_0", "guia-remitente", "GRER", "09"),
    ("Guía-Transportista2_0", "guia-transportista", "GRET", "31"),
]
# Columna DOCUMENTO del Control de Cambios de la GRE ("GRE-R", "GRE-T", "GRE-R y GRE-T")
ALIAS_COMPROBANTES_GRE = [
    (r"gre-r|gu[ií]as? (de )?remisi[oó]n( electr[oó]nica)? remitente", "guia-remitente"),
    (r"gre-t|gu[ií]as? (de )?remisi[oó]n( electr[oó]nica)? transportista", "guia-transportista"),
]

# Cada conjunto de datos sale de su propio Excel y se escribe en su carpeta (relativa a datos/).
# hojas: nombre de la hoja de cada parte (None = el Excel no la tiene).
CONJUNTOS = {
    "cpe": {
        "carpeta": "",
        "comprobantes": COMPROBANTES,
        "alias": ALIAS_COMPROBANTES,
        "clavesAdicionales": CLAVES_EXTRA,
        "hojas": {"codigos": "CódigosRetorno", "catalogos": "Catálogos", "listados": "Listados",
                  "parametros": "Parámetros", "cambios": "Control de Cambios", "palabrasClave": None},
    },
    "gre": {
        "carpeta": "gre",
        "comprobantes": COMPROBANTES_GRE,
        "alias": ALIAS_COMPROBANTES_GRE,
        "clavesAdicionales": [],
        "hojas": {"codigos": "CódigosRetorno", "catalogos": "Catálogos", "listados": None,
                  "parametros": None, "cambios": "Control de Cambios", "palabrasClave": "Palabras Clave"},
    },
}

# Columna LISTADOS de las hojas de reglas -> clave de listados.json. Las primeras solo aparecen en el
# Excel de la GRE, que no describe su estructura (no tiene hoja Listados).
ALIAS_LISTADOS = [
    (r"detalle de mani\w*fiestos? de carga", "detalle-manifiestos-carga"),
    (r"n[uú]mero de mani\w*fiestos? de carga", "numero-manifiesto-carga"),
    (r"detalle de (la )?dam y (la )?ds", "detalle-dam-ds"),
    (r"n[uú]mero de (la )?dam y (la )?ds", "numero-dam-ds"),
    (r"detalle gu[ií]a (de )?remisi[oó]n electr[oó]nica", "detalle-gre"),
    (r"padr[oó]n reniec", "padron-reniec"),
    (r"informaci[oó]n de registro mtc", "registro-mtc"),
    (r"placas del mtc", "placas-mtc"),
    (r"licencias( del)? mtc", "licencias-mtc"),
    (r"afectaci[oó]n", "afectacion"),
    (r"constancias de dep[oó]sito( detracciones)?( / ivap)?", "constancias-deposito"),
    (r"administrador portuario", "administrador-portuario"),
    (r"partidas? arancelarias?", "partidas-arancelarias"),
    (r"firmas digitales vigentes", "firmas-digitales"),
    (r"palabras? claves?", "palabras-clave"),
    (r"padrones? con vigencia", "padrones-con-vigencia"),
    (r"contribuyentes asociados( a (los )?emisores)?", "contribuyentes-asociados"),
    (r"padrones?(\s+de)?(\s+los)?\s+contribuyentes", "padrones"),
    (r"padrones?", "padrones"),
    (r"certificados( del emisor)?", "certificados-emisor"),
    (r"comprobantes? de pagos? electr[oó]nicos?", "comprobantes-electronicos"),
    (r"autorizaciones de (rangos de )?(comprobantes )?contingencia", "autorizaciones-contingencia"),
    (r"autorizaciones de comprobantes( de pago)? f[ií]sicos", "autorizaciones-fisicos"),
    (r"establecimientos anexos", "establecimientos-anexos"),
    (r"otros documentos electr[oó]nicos", "otros-documentos-electronicos"),
    (r"contribuyentes", "contribuyentes"),
]
# Titulo del bloque en la hoja Listados -> clave
TITULOS_LISTADOS = [
    (r"padrones con vigencia", "padrones-con-vigencia"),
    (r"padrones de los contribuyentes", "padrones"),
    (r"asociados a los emisores", "contribuyentes-asociados"),
    (r"certificados", "certificados-emisor"),
    (r"comprobantes de pago electr", "comprobantes-electronicos"),
    (r"pago f[ií]sicos", "autorizaciones-fisicos"),
    (r"contingencia", "autorizaciones-contingencia"),
    (r"^par[aá]metros", "parametros"),
    (r"establecimientos", "establecimientos-anexos"),
    (r"otros documentos", "otros-documentos-electronicos"),
    (r"listado de contribuyentes", "contribuyentes"),
]

TIPOS_CAMBIO = [
    (r"(obs\w*|observaci[oó]n) a error", "cambio-obs-a-err"),
    (r"error a (obs\w*|observaci[oó]n)", "cambio-err-a-obs"),
    (r"agrega validaci", "agrega-validacion"),
    (r"eliminaci[oó]n parcial", "modifica-validacion"),
    (r"eliminaci[oó]n de validaci|elimina validaci", "elimina-validacion"),
    (r"texto de la validaci|texto del tag", "modifica-texto-validacion"),
    (r"descripci[oó]n|texto del error", "modifica-descripcion-retorno"),
    (r"modificaci[oó]n (de|del) c[oó]digo", "modifica-codigo"),
    (r"desactiva validaci", "elimina-validacion"),
    (r"precisi[oó]n de la validaci", "modifica-texto-validacion"),
    (r"agrega c[oó]digo", "agrega-codigo"),
    (r"elimina c[oó]digo", "elimina-codigo"),
    (r"agrega campo", "agrega-campo"),
    (r"eliminaci[oó]n de campo", "elimina-campo"),
    (r"longitud|formato", "modifica-formato"),
    (r"actualizaci[oó]n de cat", "actualiza-catalogo"),
    (r"modif\w* de (la )?validaci|condici[oó]n|modifica validaci", "modifica-validacion"),
    (r"nueva (observaci[oó]n|validaci[oó]n|error)", "agrega-validacion"),
    (r"aclaraci[oó]n", "aclaracion"),
]

# Titulo de columna de catalogo -> clave
TITULOS_CATALOGO = {
    "codigo": "codigo",
    "descripcion": "descripcion",
    "nombre": "nombre",
    "codigo internacional": "codigoInternacional",
    "codigo de tributo": "codigoTributo",
    "porcentaje %": "porcentaje",
    "servicio aplicable": "servicioAplicable",
    "n.°": "numero",
    "codigo de producto sunat": "codigoProductoSunat",
    "descripcion producto sunat": "descripcion",
    "partidas arancelarias referenciales para identificar los bienes": "partidasArancelarias",
    "bien sujeto a detraccion": "descripcion",
    "bien sujeto a percepcion": "descripcion",
    "tipo de comprobante asociado": "comprobantesAsociados",
    "nivel": "nivel",
    "gre aplicable": "greAplicable",
    "partida arancelaria": "partidaArancelaria",
    "ubigeo": "ubigeo",
    "codigo de tarifa": "codigoTarifa",
    "abreviatura": "abreviatura",
}
# (catalogo, clave) que colisionan con la columna llave
CLAVES_CATALOGO_ESPECIALES = {("24", "codigo"): "tarifa"}
REFERENCIAS_CATALOGO = {"codigoTributo": "05", "ubigeo": "13", "codigoProductoSunat": "25"}
# Catalogos cuyos datos no estan en el Excel (solo se nombra el estandar): se toman del SFS
CATALOGOS_EXTERNOS_SFS = {"02": "cat_02.xml", "03": "cat_03.xml", "04": "cat_04.xml",
                          "13": "cat_13.xml", "25": "cat_25.xml"}
CATALOGOS_CSV = {"25"}

COLORES_SIN_CAMBIO = {None, "00000000", "FFFFFFFF", "FFD9D9D9"}


# --------------------------------------------------------------------------- utilidades
def sin_acentos(texto):
    return "".join(c for c in unicodedata.normalize("NFD", texto) if unicodedata.category(c) != "Mn")


def slug(texto):
    return re.sub(r"[^a-z0-9]+", "-", sin_acentos(texto).lower()).strip("-")


def texto_multilinea(valor):
    """Normaliza espacios conservando los saltos de linea."""
    if valor is None:
        return ""
    s = str(valor).replace("\xa0", " ").replace("\r\n", "\n").replace("\r", "\n")
    lineas = [re.sub(r"[ \t]+", " ", l).strip() for l in s.split("\n")]
    s = "\n".join(lineas)
    return re.sub(r"\n{3,}", "\n\n", s).strip()


def texto_linea(valor):
    return re.sub(r"\s+", " ", texto_multilinea(valor)).strip()


def valor_texto(valor):
    """Valor de celda como texto: 2 -> '2', 0.5 -> '0.5', fechas ISO."""
    if valor is None:
        return ""
    if isinstance(valor, bool):
        return str(valor)
    if isinstance(valor, int):
        return str(valor)
    if isinstance(valor, float):
        return str(int(valor)) if valor.is_integer() else repr(valor)
    if isinstance(valor, (dt.datetime, dt.date)):
        return valor.strftime("%Y-%m-%d")
    return texto_multilinea(valor)


def color(celda):
    try:
        if celda.fill is not None and celda.fill.fill_type:
            rgb = celda.fill.fgColor.rgb
            return rgb if isinstance(rgb, str) else None
    except AttributeError:
        pass
    return None


def resaltada(celda):
    return color(celda) not in COLORES_SIN_CAMBIO


def coincidencias(texto, alias):
    """Claves de una lista (regex, clave) presentes en el texto, en orden y sin repetir.
    Devuelve (claves, resto_no_reconocido)."""
    resto = " " + re.sub(r"\s+", " ", sin_acentos(texto.lower())) + " "
    encontradas = []
    for patron, clave in alias:
        regex = re.compile(r"(?<![a-z0-9])(" + sin_acentos(patron) + r")(?![a-z0-9])")
        for m in regex.finditer(resto):
            encontradas.append((m.start(), clave))
        resto = regex.sub(lambda m: " " * len(m.group(0)), resto)
    claves = []
    for _, clave in sorted(encontradas):
        if clave not in claves:
            claves.append(clave)
    resto = re.sub(r"\b(y|e|o|ó|de)\b|[,;/\-\n()]", " ", resto)
    return claves, re.sub(r"\s+", " ", resto).strip()


def fecha_ddmmaaaa(texto):
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", texto.strip())
    if not m:
        return None
    try:
        return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1))).isoformat()
    except ValueError:
        return None


def fechas(valor):
    """Lista de fechas ISO de una celda (fecha de Excel o texto dd/mm/aaaa, una o varias)."""
    if isinstance(valor, (dt.datetime, dt.date)):
        return [valor.strftime("%Y-%m-%d")]
    res = []
    for parte in re.findall(r"\d{1,2}/\d{1,2}/\d{4}", str(valor or "")):
        f = fecha_ddmmaaaa(parte)
        if f:
            res.append(f)
    return res


def codigo_retorno(valor):
    if valor is None:
        return None
    if isinstance(valor, (int, float)):
        return "%04d" % int(valor)
    s = texto_linea(valor)
    return s if re.fullmatch(r"\d{4}", s) else None


def numero_catalogo(texto):
    """'005' -> '05', '25.1' -> '25.1', '013' -> '13', 'D-37' -> 'D-37' (catalogo propio de la GRE)."""
    texto = texto.strip()
    if re.fullmatch(r"\d+", texto):
        return "%02d" % int(texto)
    return texto


class Libro:
    """Acceso a las celdas con valores calculados, texto enriquecido (tachado parcial)
    y celdas combinadas resueltas a su celda superior izquierda."""

    def __init__(self, excel):
        import openpyxl
        self.wb = openpyxl.load_workbook(excel, data_only=True, rich_text=True)
        self._combinadas = {}

    def hoja(self, nombre):
        return self.wb[nombre]

    def origen(self, ws, fila, col):
        """Coordenada (fila, col) de la celda que aporta el valor (resuelve combinadas)."""
        mapa = self._combinadas.get(ws.title)
        if mapa is None:
            mapa = {}
            for rango in ws.merged_cells.ranges:
                for f in range(rango.min_row, rango.max_row + 1):
                    for c in range(rango.min_col, rango.max_col + 1):
                        mapa[(f, c)] = (rango.min_row, rango.min_col)
            self._combinadas[ws.title] = mapa
        return mapa.get((fila, col), (fila, col))

    def celda(self, ws, fila, col):
        return ws.cell(*self.origen(ws, fila, col))

    def texto(self, ws, fila, col):
        """(vigente, eliminado): partes del texto sin tachar y tachadas."""
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        c = self.celda(ws, fila, col)
        v = c.value
        tachada = bool(c.font and c.font.strike)
        if isinstance(v, CellRichText):
            vig, eli, previo = [], [], None
            for bloque in v:
                if isinstance(bloque, TextBlock):
                    t, st = bloque.text, bool(bloque.font.strike) if bloque.font.strike is not None else tachada
                else:
                    t, st = str(bloque), tachada
                if st:
                    # fragmentos tachados no contiguos se separan con " … "
                    if previo is False and eli and t.strip():
                        eli.append(" … ")
                    eli.append(t)
                else:
                    vig.append(t)
                if t.strip():
                    previo = st
            return texto_multilinea("".join(vig)), texto_multilinea("".join(eli)).strip(" …")
        t = valor_texto(v)
        return ("", t) if tachada else (t, "")

    def valor(self, ws, fila, col):
        from openpyxl.cell.rich_text import CellRichText
        v = self.celda(ws, fila, col).value
        return str(v) if isinstance(v, CellRichText) else v


# --------------------------------------------------------------------------- reglas
ENCABEZADOS_REGLAS = [
    ("numero", r"^n°$|^no\.?$"),
    ("dato", r"^dato$"),
    ("nivel", r"^nivel$"),
    ("condicion", r"^condicion informatica"),
    ("tipoLongitud", r"^tipo y longitud"),
    ("formato", r"^formato"),
    ("tag", r"^tag (ubl|xml)"),
    ("uso", r"^uso del campo"),
    ("validacion", r"^validacion"),
    ("tipo", r"^tipo de\s*retorno$|^tipo$"),
    ("codigo", r"^codigo"),
    ("mensaje", r"^mensaje|^descripcion|^desciocion|^descipcion"),
    ("listados", r"^listados"),
    ("validadaEn", r"^rest o xsl"),  # solo en el Excel de la GRE
]


def columnas_reglas(ws):
    for fila in range(1, 11):
        mapa = {}
        for col in range(1, ws.max_column + 1):
            t = sin_acentos(texto_linea(ws.cell(fila, col).value).lower())
            for clave, patron in ENCABEZADOS_REGLAS:
                if clave not in mapa and t and re.search(patron, t):
                    mapa[clave] = col
                    break
        if "validacion" in mapa and "codigo" in mapa:
            return fila, mapa
    return None, {}


def normalizar_tag(tag):
    """'/X/cbc:ID@schemeID (Tipo de documento)' -> ('/X/cbc:ID/@schemeID', 'Tipo de documento').
    El Excel agrega al tag una descripcion entre parentesis (a veces sin cerrar o antes de la ruta),
    omite la '/' del atributo o pone varias rutas en la misma celda. Varias rutas distintas se unen
    con ' | ' (union XPath) y sus descripciones con '; '."""
    rutas, descripciones = [], []
    for parte in re.split(r"(?<=\))\s+(?=/)", tag.strip()):
        descripcion = None
        m = re.fullmatch(r"([^/@(]*\s[^/@(]*?)\s*(/[A-Za-z]+/.+)", parte, re.DOTALL)
        if m:  # descripcion antes de la ruta
            descripcion, parte = texto_linea(m.group(1)), m.group(2)
        m = re.fullmatch(r"(.*?)\s*\((.*?)\)?\s*", parte, re.DOTALL)  # a veces falta el ')'
        if m:  # solo descripcion ('(Catalogo N.° 02)') -> sin ruta
            parte = m.group(1)
            if texto_linea(m.group(2)):
                descripcion = texto_linea(m.group(2)) if not descripcion else descripcion + " - " + texto_linea(m.group(2))
        parte = re.sub(r"\s+", "", parte)
        parte = re.sub(r"(?<=[^/])@", "/@", parte)
        if parte and parte not in rutas:
            rutas.append(parte)
        if descripcion:
            descripciones.append(descripcion)
    return " | ".join(rutas) or None, "; ".join(descripciones) or None


def tipo_longitud(texto):
    res = {"texto": texto}
    m = re.fullmatch(r"(an|a|n)(\.\.)?(\d+)", texto.replace(" ", ""))
    if m:
        res["tipo"] = m.group(1)
        res["max"] = int(m.group(3))
        if not m.group(2):
            res["min"] = int(m.group(3))
        return res
    m = re.fullmatch(r"(n)\((\d+),(\d+)\)", texto.replace(" ", ""))
    if m:
        res.update(tipo="n", enteros=int(m.group(2)), decimales=int(m.group(3)))
    return res


def tipo_retorno(vigente, eliminado):
    """('ERROR', '') -> ('ERR', None, False); ('ERROR', 'OBSERV') -> ('ERR', 'OBS', False);
    ('OBSERV\nERROR', '') -> ('OBS', None, True) = observacion que pasa a error en una fecha."""
    def corto(t):
        t = t.upper()
        return [x for x, p in (("OBS", "OBSERV"), ("ERR", "ERROR")) if p in t]
    vig, eli = corto(vigente), corto(eliminado)
    if len(vig) == 2:
        return "OBS", None, True
    tipo = vig[0] if vig else None
    anterior = eli[0] if eli and eli[0] != tipo else None
    return tipo, anterior, False


def leer_listados_celda(texto):
    """Columna LISTADOS -> (listados, catalogos, parametros, no_reconocido)."""
    catalogos, parametros = [], []
    resto = texto
    # "Catálogo (005)", "Catálogo (025)\n(025.1 025.2)", "Catálogo 055"
    patron_cat = r"cat[aá]logos?\s*((?:\([^)]*\)(?:\s*(?:,|\by\b|\bó\b)?\s*))+|\d+(?:\.\d+)?)"
    for m in re.finditer(patron_cat, texto, re.IGNORECASE):
        for n in re.findall(r"D-\d+|\d+(?:\.\d+)?", m.group(1)):
            n = numero_catalogo(n.lstrip("0") if "." in n else n)
            if n not in catalogos:
                catalogos.append(n)
    resto = re.sub(patron_cat, " ", resto, flags=re.IGNORECASE)
    for m in re.finditer(r"par[aá]metros?\s*\(([^)]*)\)", resto, re.IGNORECASE):
        parametros += re.findall(r"\d{3}", m.group(1))
    resto = re.sub(r"par[aá]metros?\s*\([^)]*\)(\s*plazos excepcionales)?", " ", resto, flags=re.IGNORECASE)
    listados, no_rec = coincidencias(resto, ALIAS_LISTADOS)
    no_rec = re.sub(r"\b(listado|del?|los|las)\b", " ", no_rec)
    return listados, catalogos, parametros, re.sub(r"\s+", " ", no_rec).strip()


def leer_hoja_reglas(libro, hoja, prefijo, avisos):
    ws = libro.hoja(hoja)
    fila_enc, col = columnas_reglas(ws)
    if fila_enc is None:
        avisos.append("%s: no se encontro el encabezado de reglas" % hoja)
        return None
    secciones = []
    seccion = campo = elemento = None
    tag_base = ""
    origen_campo = origen_elemento = None
    ultima_regla = None
    regla_previa = None  # (elemento, celda de CODIGO, regla)

    padre = None

    def nueva_seccion(titulo):
        nonlocal seccion, padre
        if re.match(r"^[a-z]\)\s", titulo):
            # subseccion "a) ...", "b) ...": se antepone la seccion que la contiene
            if seccion is not None and not seccion["campos"] and not re.match(r"^[a-z]\)\s", seccion["titulo"]):
                padre = seccion["titulo"]
            titulo = "%s / %s" % (padre, titulo) if padre else titulo
        else:
            padre = None
        seccion = {"titulo": titulo, "campos": []}
        secciones.append(seccion)

    def txt(fila, clave, multilinea=False):
        if clave not in col:
            return "", ""
        vig, eli = libro.texto(ws, fila, col[clave])
        if not multilinea:
            vig, eli = texto_linea(vig), texto_linea(eli)
        return vig, eli

    for fila in range(fila_enc + 1, ws.max_row + 1):
        numero, _ = txt(fila, "numero")
        dato, _ = txt(fila, "dato")
        tag, _ = txt(fila, "tag")
        validacion, validacion_eli = txt(fila, "validacion", True)
        codigo_v = libro.valor(ws, fila, col["codigo"])
        codigo = codigo_retorno(codigo_v)
        o_num = libro.origen(ws, fila, col["numero"]) if "numero" in col else None

        # Titulo de seccion: texto en N° sin dato (p.ej. "Datos de la nota de credito")
        misma_celda = "dato" in col and libro.origen(ws, fila, col["dato"]) == o_num
        if numero and not re.fullmatch(r"[\d\s]+", numero) and (not dato or misma_celda) and numero != "-":
            if o_num != origen_campo:
                nueva_seccion(numero)
                campo = elemento = None
                origen_campo = o_num
            continue
        if not validacion and not validacion_eli and codigo is None:
            continue
        if validacion.startswith("<<<") or (validacion in ("", "-") and codigo is None and not validacion_eli):
            continue
        if seccion is None:
            nueva_seccion("")

        # Campo: cambia cuando cambia la celda (o celda combinada) de N° / DATO
        clave_campo = o_num if "numero" in col else libro.origen(ws, fila, col["dato"]) if "dato" in col else None
        if campo is None or (clave_campo != origen_campo and (numero or dato)):
            origen_campo = clave_campo
            nivel, _ = txt(fila, "nivel")
            dato_ml, _ = txt(fila, "dato", True)
            campo = {
                "id": None,
                # una celda combinada puede agrupar varios N° ("30\n\n31")
                "numeros": [int(n) for n in numero.split()] if re.fullmatch(r"[\d\s]+", numero) else [],
                "dato": dato_ml,
                "nivel": {"global": "global", "item": "item"}.get(sin_acentos(nivel.lower())),
                "elementos": [],
            }
            seccion["campos"].append(campo)
            elemento, origen_elemento, tag_base = None, None, ""

        # Elemento: cambia cuando cambia la celda del TAG UBL
        o_tag = libro.origen(ws, fila, col["tag"]) if "tag" in col else None
        if elemento is None or (tag and o_tag != origen_elemento):
            origen_elemento = o_tag
            ruta, descripcion_tag = normalizar_tag(tag)
            if ruta and ruta.startswith("@") and tag_base:
                ruta = tag_base + "/" + ruta
            elif ruta and ruta.startswith("/") and " | " not in ruta:
                tag_base = ruta.split("/@")[0]  # los atributos siguientes son del elemento
            condicion, _ = txt(fila, "condicion")
            tl, _ = txt(fila, "tipoLongitud")
            formato, _ = txt(fila, "formato", True)
            uso, _ = txt(fila, "uso")
            elemento = {
                "tagUbl": ruta or None,
                "tagUblOriginal": tag or None,
                "descripcionTag": descripcion_tag,
                "condicion": condicion if condicion in ("M", "C", "O") else None,
                "tipoLongitud": tipo_longitud(tl) if tl and tl != "-" else None,
                "formato": formato if formato and formato != "-" else None,
                "uso": uso if uso and uso != "-" else None,
                "reglas": [],
            }
            campo["elementos"].append(elemento)

        # Regla. Una celda combinada de VALIDACION/CODIGO que abarca varias filas del mismo elemento
        # es una sola regla; si abarca varios tags, la regla se repite en cada elemento.
        firma = (id(elemento), libro.origen(ws, fila, col["validacion"]), libro.origen(ws, fila, col["codigo"]))
        if firma == ultima_regla:
            continue
        ultima_regla = firma
        o_cod = libro.origen(ws, fila, col["codigo"])
        if (regla_previa and regla_previa[0] is elemento and regla_previa[1] == o_cod and o_cod[0] != fila
                and validacion and not validacion_eli):
            # CODIGO combinado con la fila anterior y VALIDACION en otra celda: es una nota que
            # continua el texto de la misma regla (General de la GRE: "(Donde: RRRRRRRRRR: RUC...)")
            regla_previa[2]["condicion"] += "\n" + validacion
            continue
        if not codigo and re.fullmatch(r"<<\s*sin validaci[oó]n\s*>>", validacion.strip(), re.IGNORECASE):
            continue  # marcador del Excel: el elemento no tiene validaciones
        tipo_vig, tipo_eli = txt(fila, "tipo")
        tipo, anterior, por_fecha = tipo_retorno(tipo_vig, tipo_eli)
        listados_txt, _ = txt(fila, "listados", True)
        listados, catalogos, parametros, no_rec = leer_listados_celda(
            "" if listados_txt in ("", "-") else listados_txt)
        if no_rec:
            avisos.append("%s fila %d: LISTADOS no reconocido: %r" % (hoja, fila, no_rec))
        c_val = libro.celda(ws, fila, col["validacion"])
        c_cod = libro.celda(ws, fila, col["codigo"])
        eliminada = (not validacion and bool(validacion_eli)) or bool(c_cod.font and c_cod.font.strike)
        if eliminada and tipo is None and anterior:
            tipo, anterior = anterior, None
        regla = {
            "id": None,
            "codigo": codigo,
            "tipo": tipo,
            "condicion": validacion if not eliminada else validacion_eli,
            "estado": "eliminada" if eliminada else "vigente",
            "resaltada": resaltada(c_val) or resaltada(c_cod),
            "aplicaOse": not re.search(r"no aplica (para|a) (el )?ose", validacion + validacion_eli, re.IGNORECASE),
            "listados": listados,
            "catalogos": catalogos,
            "parametros": parametros,
            "origen": {"hoja": hoja, "fila": fila},
        }
        if validacion_eli and not eliminada:
            regla["condicionEliminada"] = validacion_eli
        if anterior:
            regla["tipoAnterior"] = anterior
        if por_fecha:
            regla["severidadPorFecha"] = None  # se completa con el Control de Cambios
        if listados_txt not in ("", "-"):
            regla["listadosOriginal"] = listados_txt
        if "validadaEn" in col:
            donde, _ = txt(fila, "validadaEn")
            regla["validadaEn"] = donde.upper() if donde.upper() in ("XSL", "REST") else None
        elemento["reglas"].append(regla)
        regla_previa = (elemento, o_cod, regla)
    return [s for s in secciones if s["campos"]]


def iterar_reglas(secciones):
    for s in secciones:
        for c in s["campos"]:
            for e in c["elementos"]:
                for r in e["reglas"]:
                    yield c, e, r


def normal(texto):
    return re.sub(r"\s+", " ", sin_acentos((texto or "").lower())).strip()


def asignar_ids(secciones, prefijo, anterior):
    """Asigna ids estables. 'anterior' = secciones de la version previa (o None)."""
    previas = list(iterar_reglas(anterior)) if anterior else []
    usados, max_n = set(), {}
    for _, _, r in previas:
        m = re.fullmatch(r".*-(\w+)-(\d+)", r["id"])
        if m:
            max_n[m.group(1)] = max(max_n.get(m.group(1), 0), int(m.group(2)))

    def mejor(regla, campo, tag, candidatos, umbral):
        """La regla previa mas parecida; con el mismo parecido, la del mismo campo y luego la primera."""
        best, score = None, (umbral, False)
        for c, e, r in candidatos:
            if r["id"] in usados or (tag is not None and e["tagUbl"] != tag):
                continue
            # autojunk=False: en textos de mas de 200 caracteres descarta letras frecuentes y falsea el parecido
            s = difflib.SequenceMatcher(None, normal(regla["condicion"]), normal(r["condicion"]), autojunk=False).ratio()
            clave = (s, normal(c["dato"]) == normal(campo["dato"]))
            if clave > score or (best is None and clave == score):
                best, score = r, clave
        return best

    actuales = list(iterar_reglas(secciones))
    # 1) mismo codigo, tag y texto; 2) mismo codigo y tag, texto parecido; 3) mismo codigo, texto muy parecido
    for paso in (1, 2, 3):
        for c, e, r in actuales:
            if r["id"]:
                continue
            cand = [x for x in previas if x[2]["codigo"] == r["codigo"]]
            if paso == 1:
                hit = next((x[2] for x in cand if x[2]["id"] not in usados and x[1]["tagUbl"] == e["tagUbl"]
                            and normal(x[2]["condicion"]) == normal(r["condicion"])), None)
            elif paso == 2:
                hit = mejor(r, c, e["tagUbl"], cand, 0.6)
            else:
                hit = mejor(r, c, None, cand, 0.8)
            if hit:
                r["id"] = hit["id"]
                usados.add(hit["id"])
    for _, _, r in actuales:
        if not r["id"]:
            base = r["codigo"] or "SC"
            max_n[base] = max_n.get(base, 0) + 1
            r["id"] = "%s-%s-%d" % (prefijo, base, max_n[base])

    # Campos: por dato normalizado (y primer tag) contra la version previa
    campos_prev = [c for s in (anterior or []) for c in s["campos"]]
    ids_campo = set()
    for s in secciones:
        for c in s["campos"]:
            tag0 = c["elementos"][0]["tagUbl"] if c["elementos"] else None
            prev = next((p for p in campos_prev if p["id"] not in ids_campo and normal(p["dato"]) == normal(c["dato"])
                         and (p["elementos"][0]["tagUbl"] if p["elementos"] else None) == tag0), None) \
                or next((p for p in campos_prev if p["id"] not in ids_campo and normal(p["dato"]) == normal(c["dato"])), None)
            if prev:
                c["id"] = prev["id"]
            else:
                sl = slug(c["dato"])
                if len(sl) > 60:
                    sl = sl[:61].rsplit("-", 1)[0]
                base = "%s.%s" % (prefijo, sl or "campo")
                cid, n = base, 1
                while cid in ids_campo or any(p["id"] == cid for p in campos_prev):
                    n += 1
                    cid = "%s-%d" % (base, n)
                c["id"] = cid
            ids_campo.add(c["id"])


def completar_severidad(secciones, control, clave, avisos):
    """severidadPorFecha: la fecha sale del Control de Cambios ('Cambio de OBS a ERROR' mas reciente
    que incluye el codigo y el comprobante, ultima fecha de vigencia)."""
    for _, _, r in iterar_reglas(secciones):
        if r["estado"] != "vigente":
            continue
        if "severidadPorFecha" in r:
            antes, despues = "OBS", "ERR"
        elif r.get("tipoAnterior") and r["tipo"]:
            antes, despues = r["tipoAnterior"], r["tipo"]
        else:
            continue
        cambio = "cambio-obs-a-err" if antes == "OBS" else "cambio-err-a-obs"
        entradas = [c for c in control if c["tipoCambio"] == cambio and c["vigencias"]
                    and any(x["codigo"] == r["codigo"] for x in c["codigos"])
                    and (not c["comprobantes"] or clave in c["comprobantes"])]
        if not entradas:
            avisos.append("%s: sin fecha en el Control de Cambios para el cambio %s->%s" % (r["id"], antes, despues))
            if "severidadPorFecha" in r:
                r["severidadPorFecha"] = [{"desde": None, "tipo": antes}, {"desde": None, "tipo": despues}]
            continue
        cc = max(entradas, key=lambda c: (c["fechaVersion"] or "", c["id"]))
        tramo = {"desde": max(cc["vigencias"]), "tipo": despues, "fuente": cc["id"]}
        if len(cc["vigencias"]) > 1:
            tramo["fechasEnFuente"] = cc["vigencias"]
        r["severidadPorFecha"] = [{"desde": None, "tipo": antes}, tramo]


def metadatos_comprobante(libro, hoja, clave, prefijo, tipo_doc, secciones):
    raiz = version_ubl = None
    for _, e, r in iterar_reglas(secciones or []):
        if e["tagUbl"] and not raiz:
            m = re.match(r"/([A-Za-z]+)", e["tagUbl"])
            raiz = m.group(1) if m else None
        if e["tagUbl"] and e["tagUbl"].endswith("cbc:UBLVersionID") and e["formato"]:
            m = re.search(r"\d\.\d", e["formato"])
            version_ubl = m.group(0) if m else None
    m = re.search(r"(\d)_(\d)$", hoja)
    return {
        "clave": clave,
        "hoja": hoja.strip(),
        "prefijo": prefijo,
        "tipoDocumento": tipo_doc,
        "versionEstructura": "%s.%s" % m.groups() if m else None,
        "versionUbl": version_ubl,
        "elementoRaiz": raiz,
        "reglasExtraidas": secciones is not None,
    }


# --------------------------------------------------------------------------- codigos de retorno
def leer_codigos_retorno(libro, hoja):
    ws = libro.hoja(hoja)
    res = []
    for fila in range(2, ws.max_row + 1):
        codigo = codigo_retorno(libro.valor(ws, fila, 1))
        if codigo is None:
            continue
        desc_vig, desc_eli = libro.texto(ws, fila, 2)
        n = int(codigo)
        c = ws.cell(fila, 1)
        res.append({
            "codigo": codigo,
            "descripcion": desc_vig or desc_eli,
            "categoria": "excepcion" if n < 2000 else "error" if n < 4000 else "observacion",
            "estado": "eliminado" if (c.font and c.font.strike) or (desc_eli and not desc_vig) else "vigente",
            "resaltado": resaltada(c) or resaltada(ws.cell(fila, 2)),
        })
    return res


# --------------------------------------------------------------------------- catalogos
def clave_columna(numero, titulo, es_llave):
    if es_llave:
        return "codigo"
    t = sin_acentos(texto_linea(titulo).lower())
    clave = TITULOS_CATALOGO.get(t)
    if clave is None:
        partes = slug(titulo).split("-")
        clave = partes[0] + "".join(p.capitalize() for p in partes[1:])
    return CLAVES_CATALOGO_ESPECIALES.get((numero, clave), clave)


def leer_sfs(archivo):
    raiz = ElementTree.parse(EXTERNOS / archivo).getroot()
    vistos, entradas, duplicados = set(), [], 0
    for c in raiz.iter("c"):
        cod = (c.get("id") or "").strip()
        if not cod:
            continue
        if cod in vistos:
            duplicados += 1
            continue
        vistos.add(cod)
        entradas.append({"codigo": cod, "descripcion": texto_linea(c.text)})
    entradas.sort(key=lambda e: e["codigo"])
    return entradas, duplicados


def leer_catalogos(libro, hoja, alias, avisos):
    ws = libro.hoja(hoja)
    inicios = [f for f in range(1, ws.max_row + 1) if texto_linea(ws.cell(f, 1).value) == "No."]
    catalogos = []
    for i, ini in enumerate(inicios):
        fin = inicios[i + 1] if i + 1 < len(inicios) else ws.max_row + 1
        numero = numero_catalogo(valor_texto(libro.valor(ws, ini, 2)))
        nombre_vig, nombre_eli = libro.texto(ws, ini + 1, 2)
        eliminado = bool(ws.cell(ini, 2).font.strike) or (not nombre_vig and bool(nombre_eli))
        enc = ini + 2
        cols = [(c, libro.texto(ws, enc, c)) for c in range(1, ws.max_column + 1)]
        cols = [(c, texto_linea(v or e)) for c, (v, e) in cols if (v or e)]
        llave = next((c for c, t in cols if sin_acentos(t.lower()) not in ("n.°", "n°")), cols[0][0])
        columnas, vistos = [], set()
        for c, titulo in cols:
            clave = clave_columna(numero, titulo, c == llave)
            while clave in vistos:
                clave += "2"
            vistos.add(clave)
            col = {"clave": clave, "titulo": titulo}
            if clave in REFERENCIAS_CATALOGO and REFERENCIAS_CATALOGO[clave] != numero:
                col["referencia"] = REFERENCIAS_CATALOGO[clave]
            columnas.append((c, col))
        titulos = {sin_acentos(t.lower()) for _, t in cols}
        entradas, referencias, sueltas, grupo = [], [], [], None
        for f in range(enc + 1, fin):
            valores = {c: libro.texto(ws, f, c) for c, _ in columnas}
            if not any(v or e for v, e in valores.values()):
                continue
            llave_vig, llave_eli = valores[llave]
            llave_txt = texto_linea(llave_vig or llave_eli)
            if sin_acentos(llave_txt.lower()) in titulos:
                continue  # sub-encabezado (celdas combinadas del encabezado)
            origenes = {libro.origen(ws, f, c) for c, _ in columnas}
            if not llave_txt or (len(columnas) > 1 and len(origenes) == 1):
                otros = {texto_linea(v or e) for v, e in valores.values() if (v or e)}
                if len(otros) == 1:
                    # titulo de grupo (25.1: "Bienes", "Oro"...) o, si el catalogo no tiene
                    # entradas, nombre del estandar/URL de un catalogo externo (se decide al final)
                    grupo = otros.pop()
                    sueltas.append(grupo)
                continue
            if " " in llave_txt or llave_txt.lower().startswith("http"):
                referencias.append(llave_txt)  # catalogo externo: nombre del estandar o URL
                continue
            entrada = {}
            tachada = False
            for c, col in columnas:
                v, e = valores[c]
                if not v and e:
                    tachada = True
                texto = texto_linea(v or e) if col["clave"] != "descripcion" else texto_multilinea(v or e)
                if col["clave"] == "comprobantesAsociados" and texto:
                    claves, _ = coincidencias(texto, alias)
                    entrada[col["clave"]] = {"texto": texto, "comprobantes": claves}
                elif texto:
                    entrada[col["clave"]] = texto
            if grupo:
                entrada["grupo"] = grupo
            entrada["estado"] = "eliminada" if tachada or eliminado else "vigente"
            entrada["resaltada"] = any(resaltada(libro.celda(ws, f, c)) for c, _ in columnas)
            entradas.append(entrada)
        cat = {
            "numero": numero,
            "nombre": texto_linea(nombre_vig or nombre_eli),
            "estado": "eliminado" if eliminado else "vigente",
            "columnas": [col for _, col in columnas],
        }
        if "." in numero:
            cat["padre"] = numero.split(".")[0]
        if not entradas:
            referencias = sueltas + referencias
        if referencias and not entradas:
            archivo = CATALOGOS_EXTERNOS_SFS.get(numero)
            cat["fuente"] = {"tipo": "externa", "referencias": referencias}
            if archivo:
                entradas_sfs, dup = leer_sfs(archivo)
                cat["fuente"]["datos"] = {"origen": "SFS", "archivo": "fuente/externos/" + archivo,
                                          "duplicadosOmitidos": dup}
                entradas = [dict(e, estado="vigente", resaltada=False) for e in entradas_sfs]
            else:
                avisos.append("Catalogo %s: externo sin datos" % numero)
        else:
            cat["fuente"] = {"tipo": "excel", "hoja": hoja, "fila": ini}
        if not entradas:
            avisos.append("Catalogo %s: sin entradas" % numero)
        cuenta = Counter(e["codigo"] for e in entradas)
        dups = sorted(c for c, n in cuenta.items() if n > 1)
        if dups:
            avisos.append("Catalogo %s: codigos repetidos %s" % (numero, ", ".join(dups[:10])))
        cat["entradas"] = entradas
        catalogos.append(cat)
    return catalogos


# --------------------------------------------------------------------------- listados y parametros
def leer_listados(libro, hoja, avisos):
    ws = libro.hoja(hoja)
    res, actual, encabezado = [], None, None
    for f in range(1, ws.max_row + 1):
        vals = [texto_linea(libro.valor(ws, f, c)) for c in range(1, 7)]
        a = vals[0]
        if not any(vals):
            continue
        if a and all(v in ("", a) for v in vals[1:]) and a.lower() != "campo":  # titulo (puede estar combinado)
            clave = next((k for p, k in TITULOS_LISTADOS if re.search(p, sin_acentos(a.lower()))), None)
            if clave is None:
                avisos.append("Listados: titulo no reconocido %r" % a)
                clave = slug(a)
            actual = {"clave": clave, "nombre": a, "alcance": None, "campos": []}
            res.append(actual)
            encabezado = None
        elif actual is None:
            continue
        elif a.lower().startswith("alcance"):
            actual["alcance"] = next((v for v in vals[1:] if v), None)
        elif a.lower() == "campo":
            encabezado = [sin_acentos(v.lower()) for v in vals]
        elif encabezado:
            campo = {"nombre": a}
            for col, (titulo, v) in enumerate(zip(encabezado[1:], vals[1:]), start=2):
                if not titulo or not v:
                    continue
                if titulo == "pk":
                    campo["pk"] = v.strip().lower() in ("si", "sí")
                elif titulo in ("formato", "observaciones"):
                    campo[titulo] = texto_multilinea(libro.valor(ws, f, col))
                elif titulo in ("descripcion", "tipo"):
                    campo[titulo] = v
                else:
                    avisos.append("Listados: columna no reconocida %r" % titulo)
            actual["campos"].append(campo)
    return res


def leer_parametros(libro, hoja):
    ws = libro.hoja(hoja)
    res = []
    for f in range(4, ws.max_row + 1):
        a = texto_linea(libro.valor(ws, f, 1))
        m = re.match(r"(\d{3})\s*:\s*(.+)", a)
        if not m:
            continue
        def t(c):
            return texto_multilinea(libro.valor(ws, f, c)) or None
        par = {
            "codigo": m.group(1),
            "nombre": m.group(2).strip(),
            "argumento": {"descripcion": t(2), "tipo": t(3), "formato": t(4)},
            "valor": {"descripcion": t(5), "tipo": t(6), "formato": t(7)},
        }
        mc = re.search(r"cat[aá]logo\s*(\d+)", m.group(2), re.IGNORECASE)
        if mc:
            par["catalogo"] = numero_catalogo(mc.group(1))
        res.append(par)
    return res


# --------------------------------------------------------------------------- control de cambios
ENCABEZADOS_CAMBIOS = [
    ("version", r"^version"),
    ("codigos", r"^error"),
    ("campo", r"^campo"),
    ("tipo", r"^tipo"),
    ("detalle", r"^detalle"),
    ("comprobantes", r"^comprobante|^documento"),
    ("versionUbl", r"^version ubl"),
    ("vigencia", r"^fecha vigencia"),
]


def columnas_cambios(ws):
    """Fila de encabezado y columna de cada dato del Control de Cambios. El Excel de la GRE no
    tiene VERSION UBL y llama DOCUMENTO a la columna de comprobantes."""
    for fila in range(1, 6):
        mapa = {}
        for c in range(1, ws.max_column + 1):
            t = sin_acentos(texto_linea(ws.cell(fila, c).value).lower())
            for clave, patron in ENCABEZADOS_CAMBIOS:
                if clave not in mapa and t and re.search(patron, t) and not (clave == "version" and "ubl" in t):
                    mapa[clave] = c
                    break
        if {"version", "codigos", "tipo", "vigencia"} <= set(mapa):
            return fila, mapa
    sys.exit("%s: no se encontro el encabezado del Control de Cambios" % ws.title)


def leer_control_cambios(libro, hoja, alias, avisos):
    ws = libro.hoja(hoja)
    fila_enc, col = columnas_cambios(ws)
    vacia = ("", "")
    res, por_version, fecha_prev = [], {}, None
    for f in range(fila_enc + 1, ws.max_row + 1):
        celdas = {k: libro.texto(ws, f, c) for k, c in col.items()}
        if not any(v or e for v, e in celdas.values()):
            continue
        version_val = libro.valor(ws, f, col["version"])
        fv = fechas(version_val)
        fecha_version = fv[0] if fv else fecha_prev
        fecha_prev = fecha_version
        cod_vig, cod_eli = celdas["codigos"]
        codigos, tipo_actual = [], None
        for m in re.finditer(r"(ERR(?:OR(?:ES)?)?|OBS(?:ERV\w*)?)|(\d{4})", cod_vig, re.IGNORECASE):
            if m.group(1):
                tipo_actual = "ERR" if m.group(1).upper().startswith("ERR") else "OBS"
            else:
                c = {"tipo": tipo_actual, "codigo": m.group(2)}
                if c not in codigos:
                    codigos.append(c)
        tipo_txt = texto_linea(celdas["tipo"][0] or celdas["tipo"][1])
        tipo_cambio = next((k for p, k in TIPOS_CAMBIO if re.search(p, sin_acentos(tipo_txt.lower()))), "otro") \
            if tipo_txt and tipo_txt != "-" else None
        comp_txt = texto_linea(celdas.get("comprobantes", vacia)[0] or celdas.get("comprobantes", vacia)[1])
        comprobantes, no_rec = coincidencias("" if comp_txt == "-" else comp_txt, alias)
        if no_rec:
            avisos.append("%s fila %d: comprobante no reconocido %r" % (hoja, f, no_rec))
        vig_val = libro.valor(ws, f, col["vigencia"])
        ubl = celdas.get("versionUbl", vacia)
        n = por_version[fecha_version] = por_version.get(fecha_version, 0) + 1
        campo, detalle = celdas.get("campo", vacia), celdas.get("detalle", vacia)
        entrada = {
            "id": "cc-%s-%d" % (fecha_version or "sin-fecha", n),
            "fechaVersion": fecha_version,
            "codigos": codigos,
            "campo": texto_multilinea(campo[0] or campo[1]) or None,
            "tipoCambio": tipo_cambio,
            "detalle": texto_multilinea(detalle[0]) or None,
            "comprobantes": comprobantes,
            "versionUbl": texto_linea(ubl[0] or ubl[1]) or None,
            "vigencias": fechas(vig_val),
            "original": {
                "fechaVersion": valor_texto(version_val) or None,
                "codigos": cod_vig or None,
                "tipoCambio": tipo_txt or None,
                "comprobantes": comp_txt or None,
                "vigencia": valor_texto(vig_val) or None,
            },
            "origen": {"hoja": hoja, "fila": f},
        }
        eliminado = {k: celdas[k][1] for k in ("version", "codigos", "campo", "tipo", "detalle")
                     if k in celdas and celdas[k][1]}
        eliminado = {{"version": "fechaVersion", "tipo": "tipoCambio"}.get(k, k): v for k, v in eliminado.items()}
        if eliminado:
            entrada["textoEliminado"] = eliminado
        res.append(entrada)
    return res


# --------------------------------------------------------------------------- palabras clave (GRE)
def leer_palabras_clave(libro, hoja, avisos):
    """Hoja Palabras Clave: palabras que la GRE acepta como descripcion del motivo de traslado
    'Otros' (13), cada una con su tipo de busqueda (exacta y/o dentro del texto)."""
    ws = libro.hoja(hoja)
    titulo, col_palabra, cols_tipo, palabras = None, None, {}, []
    for f in range(1, ws.max_row + 1):
        vals = {c: texto_linea(libro.valor(ws, f, c)) for c in range(1, ws.max_column + 1)}
        normal_ = {c: sin_acentos(v.lower()) for c, v in vals.items()}
        if col_palabra is None:
            c = next((c for c, v in normal_.items() if v.startswith("palabra")), None)
            if c is not None:
                col_palabra = c
            elif titulo is None and any(vals.values()):
                titulo = next(v for v in vals.values() if v)
            continue
        if not cols_tipo:
            cols_tipo = {c: {"exacta": "busquedaExacta", "dentro del texto": "dentroDelTexto"}[v]
                         for c, v in normal_.items() if v in ("exacta", "dentro del texto")}
            if cols_tipo:
                continue
        palabra = vals.get(col_palabra, "")
        if not palabra:
            continue
        entrada = {"palabra": palabra}
        for c, clave in cols_tipo.items():
            entrada[clave] = vals.get(c, "").upper() == "X"
        palabras.append(entrada)
    if not cols_tipo:
        avisos.append("%s: no se encontraron las columnas de tipo de busqueda" % hoja)
    return {"titulo": titulo, "hoja": hoja, "palabras": palabras}


# --------------------------------------------------------------------------- escritura
def volcar(obj):
    return json.dumps(obj, ensure_ascii=False, indent=2) + "\n"


def leer_json(ruta):
    try:
        return json.loads(ruta.read_text(encoding="utf-8"))
    except (FileNotFoundError, ValueError):
        return None


def version_de(excel):
    """Fecha de publicacion segun el nombre del Excel: 'DD.MM.AAAA' (CPE) o 'vAAAAMMDD' (GRE)."""
    nombre = Path(excel).name
    m = re.search(r"(\d{2})\.(\d{2})\.(\d{4})", nombre)
    if m:
        d, mth, a = m.groups()
    else:
        m = re.search(r"v(\d{4})(\d{2})(\d{2})", nombre)
        if not m:
            sys.exit("El nombre del Excel debe incluir la fecha DD.MM.AAAA o vAAAAMMDD")
        a, mth, d = m.groups()
    return "%s.%s.%s" % (a, mth, d), "%s-%s-%s" % (a, mth, d)


def generar(excel, hojas, anterior_dir, conjunto="cpe"):
    """Archivos de un conjunto de datos (rutas relativas a su carpeta) y avisos."""
    cfg = CONJUNTOS[conjunto]
    partes = cfg["hojas"]
    avisos = []
    libro = Libro(excel)
    archivos = {}

    control = leer_control_cambios(libro, partes["cambios"], cfg["alias"], avisos)
    comprobantes, total_reglas = [], 0
    for hoja, clave, prefijo, tipo_doc in cfg["comprobantes"]:
        if hoja not in libro.wb.sheetnames:
            avisos.append("No existe la hoja %r" % hoja)
            continue
        secciones = None
        if hoja.strip() in hojas:
            secciones = leer_hoja_reglas(libro, hoja, prefijo, avisos)
            previo = leer_json(anterior_dir / "reglas" / ("%s.json" % clave))
            asignar_ids(secciones, prefijo, previo["secciones"] if previo else None)
            completar_severidad(secciones, control, clave, avisos)
            n = sum(1 for _ in iterar_reglas(secciones))
            total_reglas += n
            archivos["reglas/%s.json" % clave] = volcar({"comprobante": clave, "hoja": hoja.strip(),
                                                         "secciones": secciones})
        comprobantes.append(metadatos_comprobante(libro, hoja, clave, prefijo, tipo_doc, secciones))
    archivos["comprobantes.json"] = volcar({"comprobantes": comprobantes, "clavesAdicionales": cfg["clavesAdicionales"]})

    codigos = leer_codigos_retorno(libro, partes["codigos"])
    archivos["codigos-retorno.json"] = volcar({"codigos": codigos})

    catalogos = leer_catalogos(libro, partes["catalogos"], cfg["alias"], avisos)
    indice = []
    for cat in catalogos:
        nombre = "%s.json" % cat["numero"]
        indice.append({k: cat[k] for k in ("numero", "nombre", "estado") if k in cat}
                      | {"fuente": cat["fuente"]["tipo"], "archivo": "catalogos/" + nombre,
                         "cantidad": len(cat["entradas"])} | ({"padre": cat["padre"]} if "padre" in cat else {}))
        if cat["numero"] in CATALOGOS_CSV:
            csv_ruta = "catalogos/%s.csv" % cat["numero"]
            if cfg["carpeta"] and cat["fuente"].get("datos"):
                # mismo archivo del SFS que el conjunto principal: se comparte su CSV
                csv_ruta = "../" * len(Path(cfg["carpeta"]).parts) + csv_ruta
            else:
                buf = io.StringIO()
                w = csv.writer(buf, lineterminator="\n")
                w.writerow(["codigo", "descripcion"])
                for e in cat["entradas"]:
                    w.writerow([e["codigo"], e.get("descripcion", "")])
                archivos[csv_ruta] = buf.getvalue()
            cat = dict(cat, entradas=[], entradasEn=csv_ruta)
        archivos["catalogos/" + nombre] = volcar(cat)
    archivos["catalogos/indice.json"] = volcar({"catalogos": indice})

    conteos = {"reglas": total_reglas, "codigosRetorno": len(codigos), "catalogos": len(catalogos)}
    if partes["listados"]:
        listados = leer_listados(libro, partes["listados"], avisos)
        archivos["listados.json"] = volcar({"listados": listados})
        conteos["listados"] = len(listados)
    if partes["parametros"]:
        archivos["parametros.json"] = volcar({"parametros": leer_parametros(libro, partes["parametros"])})
    if partes["palabrasClave"]:
        palabras = leer_palabras_clave(libro, partes["palabrasClave"], avisos)
        archivos["palabras-clave.json"] = volcar(palabras)
        conteos["palabrasClave"] = len(palabras["palabras"])
    archivos["control-cambios.json"] = volcar({"cambios": control})
    conteos["cambios"] = len(control)

    version, fecha = version_de(excel)
    sha = hashlib.sha256(Path(excel).read_bytes()).hexdigest()
    manifest = {
        "version": version,
        "publicacionSunat": fecha,
        "fuente": {"archivo": str(Path(excel).resolve().relative_to(ROOT)) if Path(excel).resolve().is_relative_to(ROOT)
                   else Path(excel).name, "sha256": sha},
        "extractor": VERSION_EXTRACTOR,
        "hojasExtraidas": sorted(hojas),
        "conteos": conteos,
    }
    if cfg["carpeta"]:
        manifest = {"conjunto": conjunto} | manifest
    else:
        manifest["conjuntos"] = {k: c["carpeta"] for k, c in CONJUNTOS.items() if c["carpeta"]}
    archivos["manifest.json"] = volcar(manifest)
    return archivos, avisos


def validar(archivos):
    """Valida cada archivo JSON contra su esquema. Devuelve la lista de errores."""
    from jsonschema import Draft202012Validator
    from referencing import Registry, Resource
    registro = Registry()
    esquemas = {}
    for f in sorted(ESQUEMAS.glob("*.schema.json")):
        doc = json.loads(f.read_text(encoding="utf-8"))
        registro = registro.with_resource(doc["$id"], Resource.from_contents(doc))
        esquemas[f.name] = doc
    errores = []
    for ruta, contenido in sorted(archivos.items()):
        if not ruta.endswith(".json"):
            continue
        if ruta.startswith("reglas/"):
            nombre = "reglas.schema.json"
        elif ruta == "catalogos/indice.json":
            nombre = "catalogos-indice.schema.json"
        elif ruta.startswith("catalogos/"):
            nombre = "catalogo.schema.json"
        else:
            nombre = ruta.replace(".json", ".schema.json")
        if nombre not in esquemas:
            errores.append("%s: no hay esquema %s" % (ruta, nombre))
            continue
        validador = Draft202012Validator(esquemas[nombre], registry=registro)
        for e in sorted(validador.iter_errors(json.loads(contenido)), key=lambda e: list(e.path))[:20]:
            errores.append("%s: %s: %s" % (ruta, "/".join(map(str, e.path)), e.message[:200]))
    return errores


def conjunto_de(excel):
    """Conjunto de datos de un Excel segun su nombre: el de la GRE se llama 'ValidacionesGRE...'."""
    return "gre" if re.search(r"gre", Path(excel).name, re.IGNORECASE) else "cpe"


def procesar(conjunto, excel, hojas_arg, todas, raiz, verificar, ver_avisos):
    """Extrae, valida y escribe (o verifica) un conjunto. Devuelve 0 si todo esta bien."""
    cfg = CONJUNTOS[conjunto]
    salida = raiz / cfg["carpeta"]
    previo = leer_json(salida / "manifest.json")
    if not excel:
        if not previo:
            print("%s: indicar el Excel: no hay %s" % (conjunto, salida / "manifest.json"))
            return 1
        excel = str(ROOT / previo["fuente"]["archivo"])
    if todas:
        hojas = {h.strip() for h, *_ in cfg["comprobantes"]}
    elif hojas_arg:
        hojas = set(hojas_arg)
    else:
        hojas = set(previo["hojasExtraidas"]) if previo else {h.strip() for h, *_ in cfg["comprobantes"]}

    print("[%s] %s" % (conjunto, Path(excel).name))
    archivos, avisos = generar(excel, hojas, salida, conjunto)
    errores = validar(archivos)
    for e in errores:
        print("ESQUEMA:", e)
    if avisos:
        print("%d avisos%s" % (len(avisos), "" if ver_avisos else " (--avisos para verlos)"))
        if ver_avisos:
            for a in avisos:
                print("  -", a)
    if errores:
        return 1

    otras = [salida / c["carpeta"] for k, c in CONJUNTOS.items()
             if k != conjunto and c["carpeta"] and (raiz / c["carpeta"]).is_relative_to(salida)]
    if verificar:
        distintos = [r for r, c in archivos.items()
                     if not (salida / r).is_file() or (salida / r).read_text(encoding="utf-8") != c]
        existentes = {p.relative_to(salida).as_posix() for p in salida.rglob("*")
                      if p.is_file() and p.name != "README.md" and not any(p.is_relative_to(o) for o in otras)}
        sobrantes = sorted(existentes - set(archivos))
        faltan = [r for r in archivos if r.endswith(".json") and "entradasEn" in archivos[r]
                  and not (salida / json.loads(archivos[r])["entradasEn"]).is_file()]
        for r in distintos:
            print("DESACTUALIZADO:", (salida / r).relative_to(ROOT) if salida.is_relative_to(ROOT) else r)
        for r in sobrantes:
            print("SOBRA:", r)
        for r in faltan:
            print("FALTA el CSV de", r)
        if distintos or sobrantes or faltan:
            print("Regenerar con: python3 scripts/extraer_datos.py")
            return 1
        print("%s al dia (%d archivos)" % (salida.relative_to(ROOT) if salida.is_relative_to(ROOT) else salida,
                                           len(archivos)))
        return 0

    for ruta, contenido in archivos.items():
        destino = salida / ruta
        destino.parent.mkdir(parents=True, exist_ok=True)
        destino.write_text(contenido, encoding="utf-8")
    print("%d archivos escritos en %s" % (len(archivos), salida))
    return 0


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("excel", nargs="?", help="Excel de SUNAT (por defecto el del manifest de cada conjunto)")
    ap.add_argument("--conjunto", choices=sorted(CONJUNTOS),
                    help="conjunto de datos (por defecto: segun el nombre del Excel, o todos)")
    ap.add_argument("--hojas", nargs="+", help="hojas de reglas a extraer (por defecto: las del manifest, o todas)")
    ap.add_argument("--todas", action="store_true", help="extraer todas las hojas de reglas")
    ap.add_argument("--salida", default=str(DATOS), help="carpeta de salida (por defecto datos/; la GRE va en <salida>/gre)")
    ap.add_argument("--verificar", action="store_true",
                    help="no escribe: falla si los archivos de la salida no coinciden con lo generado")
    ap.add_argument("--avisos", action="store_true", help="mostrar todos los avisos")
    args = ap.parse_args()

    if args.conjunto:
        conjuntos = [args.conjunto]
    elif args.excel:
        conjuntos = [conjunto_de(args.excel)]
    else:
        conjuntos = list(CONJUNTOS)
    if args.hojas and len(conjuntos) > 1:
        ap.error("--hojas requiere un solo conjunto (--conjunto o un Excel)")
    raiz = Path(args.salida)
    estado = 0
    for conjunto in conjuntos:
        estado |= procesar(conjunto, args.excel, args.hojas, args.todas, raiz, args.verificar, args.avisos)
    return estado


if __name__ == "__main__":
    sys.exit(main())
