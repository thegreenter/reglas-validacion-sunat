/* Visor de las reglas de validacion de SUNAT. Lee los JSON de datos/ (sin servidor ni compilacion).
   Rutas: #/  #/reglas/<comprobante>  #/regla/<id>  #/codigos  #/codigo/<codigo>  #/catalogos
          #/catalogo/<numero>  #/cambios  #/listados  #/parametros
   Guia de remision (datos/gre/, Excel aparte): las mismas rutas con el prefijo #/gre/ y #/gre/palabras */
'use strict';

const NOMBRES = {
  general: 'General', firma: 'Firma digital', factura: 'Factura', boleta: 'Boleta de venta',
  'nota-credito': 'Nota de crédito', 'nota-debito': 'Nota de débito', 'liquidacion-compra': 'Liquidación de compra',
  retencion: 'Comprobante de retención', percepcion: 'Comprobante de percepción',
  'comunicacion-baja': 'Comunicación de baja', 'resumen-diario': 'Resumen diario',
  'resumen-reversiones': 'Resumen de reversiones', 'dae-adquirente': 'DAE - Adquirente',
  'dae-operador': 'DAE - Operador', 'dae-seae': 'DAE - SEAE', 'doae-atribucion': 'DOAE - Atribución',
  'cdr-ose-resumen': 'CDR OSE - Resumen', 'cdr-ose-comprobante': 'CDR OSE - Comprobante',
  'guia-remision': 'Guía de remisión', 'servicios-publicos': 'Servicios públicos', catalogos: 'Catálogos', varios: 'Varios',
  'gre-general': 'General', 'guia-remitente': 'Guía de remisión remitente', 'guia-transportista': 'Guía de remisión transportista',
};
const LISTADOS = {
  contribuyentes: 'Contribuyentes', padrones: 'Padrones', 'contribuyentes-asociados': 'Contribuyentes asociados',
  'certificados-emisor': 'Certificados del emisor', 'comprobantes-electronicos': 'Comprobantes electrónicos',
  'autorizaciones-fisicos': 'Autorizaciones (físicos)', 'autorizaciones-contingencia': 'Autorizaciones (contingencia)',
  parametros: 'Parámetros', 'establecimientos-anexos': 'Establecimientos anexos',
  'padrones-con-vigencia': 'Padrones con vigencia', 'otros-documentos-electronicos': 'Otros documentos electrónicos',
  // solo nombrados en el Excel de la GRE (sin estructura publicada)
  'detalle-manifiestos-carga': 'Detalle de manifiestos de carga', 'numero-manifiesto-carga': 'Número de manifiesto de carga',
  'detalle-dam-ds': 'Detalle de DAM y DS', 'numero-dam-ds': 'Número de DAM y DS', 'detalle-gre': 'Detalle de GRE',
  'padron-reniec': 'Padrón RENIEC', 'registro-mtc': 'Registro MTC', 'placas-mtc': 'Placas del MTC',
  'licencias-mtc': 'Licencias MTC', afectacion: 'Afectación', 'constancias-deposito': 'Constancias de depósito',
  'administrador-portuario': 'Administrador portuario', 'partidas-arancelarias': 'Partidas arancelarias',
  'firmas-digitales': 'Firmas digitales vigentes', 'palabras-clave': 'Palabras clave',
};
// Listados descritos en datos/listados.json (hoja Listados del Excel de CPE)
const LISTADOS_DESCRITOS = new Set(['contribuyentes', 'padrones', 'contribuyentes-asociados', 'certificados-emisor',
  'comprobantes-electronicos', 'autorizaciones-fisicos', 'autorizaciones-contingencia', 'parametros',
  'establecimientos-anexos', 'padrones-con-vigencia', 'otros-documentos-electronicos']);
const TIPOS_CAMBIO = {
  'cambio-obs-a-err': 'Observación → error', 'cambio-err-a-obs': 'Error → observación',
  'agrega-validacion': 'Agrega validación', 'modifica-validacion': 'Modifica validación',
  'elimina-validacion': 'Elimina validación', 'modifica-texto-validacion': 'Modifica texto',
  'modifica-descripcion-retorno': 'Modifica mensaje', 'modifica-codigo': 'Modifica código',
  'agrega-codigo': 'Agrega código', 'elimina-codigo': 'Elimina código', 'agrega-campo': 'Agrega campo',
  'elimina-campo': 'Elimina campo', 'modifica-formato': 'Modifica formato',
  'actualiza-catalogo': 'Actualiza catálogo', aclaracion: 'Aclaración', otro: 'Otro',
};
const CATEGORIAS = { excepcion: 'Excepción', error: 'Error', observacion: 'Observación' };

// Conjuntos de datos: cada uno sale de su propio Excel de SUNAT (datos/manifest.json -> conjuntos)
const CONJUNTOS = {
  cpe: {
    corto: 'CPE', marca: 'Reglas de validación CPE', excel: 'Reglas de validación',
    titulo: 'Reglas de validación de comprobantes electrónicos', inicio: 'Comprobantes',
    menu: [['', 'Comprobantes'], ['codigos', 'Códigos'], ['catalogos', 'Catálogos'], ['cambios', 'Cambios'],
      ['listados', 'Listados'], ['parametros', 'Parámetros']],
  },
  gre: {
    corto: 'GRE', marca: 'Reglas de validación GRE', excel: 'Validaciones GRE',
    titulo: 'Reglas de validación de la guía de remisión electrónica', inicio: 'Guías',
    menu: [['', 'Guías'], ['codigos', 'Códigos'], ['catalogos', 'Catálogos'], ['cambios', 'Cambios'],
      ['palabras', 'Palabras clave']],
  },
};

const contenido = document.getElementById('contenido');
let RAIZ = 'datos/';
let conjunto = 'cpe';
const carpetas = { cpe: '' };
const cache = new Map();
const manifests = {};

// ---------------------------------------------------------------- utilidades
const esc = (v) => String(v == null ? '' : v).replace(/[&<>"']/g, (c) => (
  { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const norm = (v) => String(v == null ? '' : v).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
const nombreComp = (clave) => NOMBRES[clave] || clave;
const fmt = (n) => Number(n).toLocaleString('es-PE');
// enlace dentro del conjunto actual (o de otro): h('codigo/2111') -> '#/gre/codigo/2111' en la GRE
const h = (camino = '', conj = conjunto) => '#/' + (conj === 'cpe' ? '' : conj + '/') + camino;
const base = (conj = conjunto) => RAIZ + (carpetas[conj] ? carpetas[conj] + '/' : '');

function cargar(ruta, tipo = 'json', conj = conjunto) {
  const url = base(conj) + ruta;
  if (!cache.has(url)) {
    cache.set(url, fetch(url).then((r) => {
      if (!r.ok) throw new Error(ruta + ': HTTP ' + r.status);
      return tipo === 'json' ? r.json() : r.text();
    }).catch((e) => { cache.delete(url); throw e; }));
  }
  return cache.get(url);
}

async function detectarBase() {
  const param = new URLSearchParams(location.search).get('datos');
  const candidatos = param ? [param.replace(/\/?$/, '/')] : ['datos/', '../datos/'];
  for (const b of candidatos) {
    try {
      const r = await fetch(b + 'manifest.json');
      if (r.ok) { RAIZ = b; return r.json(); }
    } catch (e) { /* siguiente */ }
  }
  throw new Error('No se encontró datos/manifest.json');
}

function parsearCSV(texto) {
  const filas = [];
  let fila = [], campo = '', comillas = false;
  for (let i = 0; i < texto.length; i++) {
    const c = texto[i];
    if (comillas) {
      if (c === '"') {
        if (texto[i + 1] === '"') { campo += '"'; i++; } else comillas = false;
      } else campo += c;
    } else if (c === '"') comillas = true;
    else if (c === ',') { fila.push(campo); campo = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && texto[i + 1] === '\n') i++;
      fila.push(campo); filas.push(fila); fila = []; campo = '';
    } else campo += c;
  }
  if (campo || fila.length) { fila.push(campo); filas.push(fila); }
  return filas;
}

function ruta() {
  const h = location.hash.replace(/^#\/?/, '').split('#')[0];
  const [camino, q] = h.split('?');
  return { partes: camino.split('/').filter(Boolean).map(decodeURIComponent), query: new URLSearchParams(q || '') };
}

function fijarQuery(params) {
  const { partes } = ruta();
  const q = new URLSearchParams();
  for (const [k, v] of Object.entries(params)) if (v) q.set(k, v);
  const nuevo = '#/' + partes.map(encodeURIComponent).join('/') + (q.toString() ? '?' + q : '');
  history.replaceState(null, '', nuevo);
}

function titulo(t) {
  const marca = CONJUNTOS[conjunto].marca;
  document.title = t ? t + ' · ' + marca : marca;
}

function marcarMenu(seccion) {
  document.querySelectorAll('.menu a').forEach((a) => a.classList.toggle('activo', a.dataset.ruta === seccion));
}

function tipoBadge(t) { return t ? `<span class="tipo ${esc(t)}">${t === 'ERR' ? 'ERROR' : 'OBSERV'}</span>` : ''; }
function enlaceCodigo(c) { return c ? `<a class="mono" href="${h('codigo/' + esc(c))}">${esc(c)}</a>` : ''; }

async function cargarManifest(conj) {
  if (!manifests[conj]) manifests[conj] = await cargar('manifest.json', 'json', conj);
  return manifests[conj];
}

// cabecera, menu y pie del conjunto actual
async function pintarMarco() {
  const m = await cargarManifest(conjunto);
  const c = CONJUNTOS[conjunto];
  const marca = document.querySelector('.marca');
  marca.textContent = c.marca; marca.href = h();
  document.getElementById('version').textContent = 'Excel ' + m.publicacionSunat;
  document.getElementById('conjuntos').innerHTML = Object.keys(carpetas).map((k) => `<a href="${h('', k)}"${
    k === conjunto ? ' class="activo" aria-current="true"' : ''} title="${esc(CONJUNTOS[k].titulo)}">${esc(CONJUNTOS[k].corto)}</a>`).join('');
  document.querySelector('.menu').innerHTML = c.menu.map(([r, t]) => `<a href="${h(r)}" data-ruta="${r}">${esc(t)}</a>`).join('');
  document.getElementById('pie').innerHTML = `Datos extraídos del Excel "${esc(c.excel)}" de SUNAT
    (${esc(m.fuente.archivo.split('/').pop())}, sha256 <span class="mono">${esc(m.fuente.sha256.slice(0, 12))}…</span>)
    con el extractor ${esc(m.extractor)}. No es una publicación oficial: ante cualquier diferencia vale el Excel.`;
}

function debounce(fn, ms = 150) {
  let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); };
}

async function codigosPorNumero(conj = conjunto) {
  const d = await cargar('codigos-retorno.json', 'json', conj);
  if (!d._mapa) d._mapa = new Map(d.codigos.map((c) => [c.codigo, c]));
  return d._mapa;
}

async function comprobantes(conj = conjunto) { return (await cargar('comprobantes.json', 'json', conj)).comprobantes; }

// ---------------------------------------------------------------- inicio
async function vistaInicio() {
  marcarMenu(''); titulo('');
  const comps = (await comprobantes()).filter((c) => c.reglasExtraidas);
  const m = await cargarManifest(conjunto);
  const conf = CONJUNTOS[conjunto];
  const otros = await Promise.all(Object.keys(carpetas).filter((k) => k !== conjunto)
    .map(async (k) => ({ k, m: await cargarManifest(k).catch(() => null) })));
  const ejemplo = conjunto === 'gre' ? 'GRER-2111-1' : 'NC-2073-1';
  contenido.innerHTML = `
    <h1>${esc(conf.titulo)}</h1>
    <p class="subtitulo">Versión del Excel "${esc(conf.excel)}" de SUNAT publicada el ${esc(m.publicacionSunat)}.</p>
    <div class="cifras">
      <a class="cifra" href="${h()}"><b>${fmt(m.conteos.reglas)}</b><span>reglas</span></a>
      <a class="cifra" href="${h('codigos')}"><b>${fmt(m.conteos.codigosRetorno)}</b><span>códigos de retorno</span></a>
      <a class="cifra" href="${h('catalogos')}"><b>${fmt(m.conteos.catalogos)}</b><span>catálogos</span></a>
      <a class="cifra" href="${h('cambios')}"><b>${fmt(m.conteos.cambios)}</b><span>cambios registrados</span></a>
      ${m.conteos.palabrasClave != null ? `<a class="cifra" href="${h('palabras')}"><b>${fmt(m.conteos.palabrasClave)}</b><span>palabras clave</span></a>` : ''}
    </div>
    <h2>${esc(conf.inicio)}</h2>
    <div class="rejilla">${comps.map((c) => `
      <a class="tarjeta" href="${h('reglas/' + esc(c.clave))}">
        <h3>${esc(nombreComp(c.clave))}</h3>
        <div class="meta">${c.tipoDocumento ? 'Tipo ' + esc(c.tipoDocumento) + ' · ' : ''}${c.versionUbl ? 'UBL ' + esc(c.versionUbl) + ' · ' : ''}hoja ${esc(c.hoja)}</div>
      </a>`).join('')}
    </div>
    ${otros.filter((o) => o.m).map((o) => `<h2>${esc(CONJUNTOS[o.k].titulo)}</h2>
    <div class="rejilla"><a class="tarjeta" href="${h('', o.k)}">
      <h3>${esc(CONJUNTOS[o.k].marca)}</h3>
      <div class="meta">Excel "${esc(CONJUNTOS[o.k].excel)}" publicado el ${esc(o.m.publicacionSunat)} · ${fmt(o.m.conteos.reglas)} reglas</div>
    </a></div>`).join('')}
    <h2>Buscar una regla o un código</h2>
    <form class="filtros" id="buscar-id" style="position:static">
      <input type="search" name="q" placeholder="Código de retorno (2111) o id de regla (${ejemplo})" aria-label="Código o id de regla">
      <button type="submit">Ir</button>
    </form>
    <p class="aviso">No es una publicación oficial. Los datos se extraen automáticamente del Excel
    "${esc(conf.excel)}" publicado por SUNAT; ante cualquier diferencia vale el Excel.</p>`;
  document.getElementById('buscar-id').addEventListener('submit', (ev) => {
    ev.preventDefault();
    const v = ev.target.q.value.trim().toUpperCase();
    if (/^\d{4}$/.test(v)) location.hash = h('codigo/' + v);
    else if (/^[A-Z]+-(\d{4}|SC)-\d+$/.test(v)) location.hash = h('regla/' + v);
  });
}

// ---------------------------------------------------------------- reglas de un comprobante
function iterarReglas(datos, fn) {
  for (const s of datos.secciones) for (const c of s.campos) for (const e of c.elementos) for (const r of e.reglas) fn(r, e, c, s);
}

function textoSeveridad(r) {
  if (!r.severidadPorFecha) return '';
  const partes = r.severidadPorFecha.map((t) => (t.desde ? `${t.tipo} desde ${t.desde}` : t.tipo));
  const fuente = r.severidadPorFecha.find((t) => t.fuente);
  return `<div class="severidad">Severidad por fecha de emisión: ${esc(partes.join(' → '))}${
    fuente ? ` (<a href="${h('cambios?q=' + esc(fuente.fuente))}">${esc(fuente.fuente)}</a>)` : ''}</div>`;
}

function chipsRegla(r) {
  const chips = [];
  if (r.validadaEn === 'REST') chips.push('<span class="chip" title="Columna REST o XSL: la valida el servicio de SUNAT con sus datos, no la XSL">REST</span>');
  else if (r.validadaEn === 'XSL') chips.push('<span class="chip" title="Columna REST o XSL: validación del XML">XSL</span>');
  for (const l of r.listados) {
    const nombre = 'listado: ' + esc(LISTADOS[l] || l);
    if (l === 'palabras-clave') chips.push(`<a class="chip" href="${h('palabras')}">${nombre}</a>`);
    // la estructura de los listados solo esta en el Excel de CPE (datos/listados.json)
    else if (LISTADOS_DESCRITOS.has(l)) chips.push(`<a class="chip" href="${h('listados', 'cpe')}#${esc(l)}" title="Requiere un listado de SUNAT">${nombre}</a>`);
    else chips.push(`<span class="chip" title="Requiere un listado de SUNAT (el Excel no describe su estructura)">${nombre}</span>`);
  }
  for (const c of r.catalogos) chips.push(`<a class="chip" href="${h('catalogo/' + esc(c))}">catálogo ${esc(c)}</a>`);
  for (const p of r.parametros) chips.push(`<a class="chip" href="${h('parametros', 'cpe')}#p${esc(p)}">parámetro ${esc(p)}</a>`);
  if (!r.aplicaOse) chips.push('<span class="chip">no aplica a OSE</span>');
  return chips.length ? `<div class="chips">${chips.join('')}</div>` : '';
}

function htmlRegla(r, codigos, anclas) {
  const msg = r.codigo && codigos.get(r.codigo);
  const ancla = anclas.has(r.id) ? '' : ` id="r-${esc(r.id)}"`;
  anclas.add(r.id);
  const anterior = r.tipoAnterior ? `<span class="eliminado-txt tipo ${esc(r.tipoAnterior)}" title="Tipo anterior">${r.tipoAnterior === 'ERR' ? 'ERROR' : 'OBSERV'}</span>` : '';
  return `<li class="regla${r.estado === 'eliminada' ? ' eliminada' : ''}"${ancla}>
    <div class="lado">${anterior}${tipoBadge(r.tipo)}${enlaceCodigo(r.codigo)}${r.resaltada ? '<span class="marca-cambio" title="Celda resaltada en el Excel">● cambio</span>' : ''}</div>
    <div class="cuerpo">
      <div class="texto">${esc(r.condicion)}${r.condicionEliminada ? ` <span class="eliminado-txt" title="Texto tachado en el Excel">${esc(r.condicionEliminada)}</span>` : ''}</div>
      ${msg ? `<div class="mensaje">${esc(msg.descripcion)}</div>` : ''}
      ${textoSeveridad(r)}${chipsRegla(r)}
      <a class="rid mono" href="${h('regla/' + esc(r.id))}">${esc(r.id)}</a>${r.estado === 'eliminada' ? ' <span class="rid">· eliminada</span>' : ''}
    </div></li>`;
}

function htmlElemento(e, reglas, codigos, anclas) {
  const chips = [];
  if (e.condicion) chips.push(`<span class="chip" title="Condición informática">${{ M: 'Mandatorio', C: 'Condicional', O: 'Opcional' }[e.condicion]}</span>`);
  if (e.tipoLongitud) chips.push(`<span class="chip" title="Tipo y longitud">${esc(e.tipoLongitud.texto)}</span>`);
  if (e.formato) chips.push(`<span class="chip" title="Formato / valor">${esc(e.formato)}</span>`);
  if (e.uso) chips.push(`<span class="chip" title="Uso del campo">uso ${esc(e.uso)}</span>`);
  return `<div class="elemento">
    ${e.tagUbl ? `<code class="tag" title="${esc(e.tagUblOriginal)}">${esc(e.tagUbl)}</code>` : (e.tagUblOriginal ? `<code class="tag">${esc(e.tagUblOriginal)}</code>` : '')}
    ${e.descripcionTag ? `<div class="meta">${esc(e.descripcionTag)}</div>` : ''}
    ${chips.length ? `<div class="chips">${chips.join('')}</div>` : ''}
    ${reglas.length ? `<ul class="reglas">${reglas.map((r) => htmlRegla(r, codigos, anclas)).join('')}</ul>` : '<p class="vacio">Sin validaciones.</p>'}
  </div>`;
}

async function vistaReglas(clave, query, foco) {
  marcarMenu('');
  const comps = await comprobantes();
  const comp = comps.find((c) => c.clave === clave);
  if (!comp || !comp.reglasExtraidas) { contenido.innerHTML = '<p class="error">Comprobante no encontrado.</p>'; return; }
  titulo(nombreComp(clave));
  contenido.innerHTML = '<p class="cargando">Cargando reglas…</p>';
  const [datos, codigos] = await Promise.all([cargar(`reglas/${clave}.json`), codigosPorNumero()]);
  let total = 0, vigentes = 0;
  const vistos = new Set();
  iterarReglas(datos, (r) => { if (!vistos.has(r.id)) { vistos.add(r.id); total++; if (r.estado === 'vigente') vigentes++; } });

  const f = {
    q: query.get('q') || '', tipo: query.get('tipo') || '', estado: query.get('estado') || (foco ? 'todas' : 'vigentes'),
    cambios: query.get('cambios') === '1', seccion: query.get('seccion') || '',
  };
  contenido.innerHTML = `
    <div class="migas"><a href="${h()}">${esc(CONJUNTOS[conjunto].inicio)}</a></div>
    <h1>${esc(nombreComp(clave))}</h1>
    <p class="subtitulo">Hoja <b>${esc(comp.hoja)}</b>${comp.tipoDocumento ? ' · tipo de documento ' + esc(comp.tipoDocumento) : ''}${comp.elementoRaiz ? ' · elemento raíz <code>' + esc(comp.elementoRaiz) + '</code>' : ''} · ${fmt(vigentes)} reglas vigentes de ${fmt(total)}</p>
    <form class="filtros" onsubmit="return false">
      <input type="search" name="q" placeholder="Buscar en reglas, tags, códigos…" value="${esc(f.q)}" aria-label="Buscar">
      <select name="tipo" aria-label="Tipo de retorno"><option value="">ERROR y OBSERV</option><option value="ERR">Solo ERROR</option><option value="OBS">Solo OBSERV</option></select>
      <select name="estado" aria-label="Estado"><option value="vigentes">Vigentes</option><option value="eliminadas">Eliminadas</option><option value="todas">Todas</option></select>
      <select name="seccion" aria-label="Sección"><option value="">Todas las secciones</option>${datos.secciones.map((s, i) => `<option value="${i}">${esc(s.titulo)}</option>`).join('')}</select>
      <label><input type="checkbox" name="cambios"> Solo resaltadas</label>
      <span class="contador" aria-live="polite"></span>
    </form>
    <div id="lista"></div>`;
  const form = contenido.querySelector('form');
  form.tipo.value = f.tipo; form.estado.value = f.estado; form.seccion.value = f.seccion; form.cambios.checked = f.cambios;
  const lista = document.getElementById('lista');
  const contador = form.querySelector('.contador');

  const pintar = () => {
    const q = norm(form.q.value.trim());
    const tipo = form.tipo.value, estado = form.estado.value, soloCambios = form.cambios.checked, sec = form.seccion.value;
    fijarQuery({ q: form.q.value.trim(), tipo, estado: estado === 'vigentes' ? '' : estado, seccion: sec, cambios: soloCambios ? '1' : '' });
    const pasa = (r) => (!tipo || r.tipo === tipo)
      && (estado === 'todas' || (estado === 'vigentes') === (r.estado === 'vigente'))
      && (!soloCambios || r.resaltada);
    const coincide = (r) => !q || norm([r.id, r.codigo, r.condicion, r.condicionEliminada, r.codigo && codigos.get(r.codigo)?.descripcion].join(' ')).includes(q);
    const anclas = new Set(), contadas = new Set();
    const html = [];
    datos.secciones.forEach((s, i) => {
      if (sec !== '' && String(i) !== sec) return;
      const campos = [];
      for (const c of s.campos) {
        const elems = [];
        const qCampo = q && norm(c.dato + ' ' + c.id).includes(q);
        for (const e of c.elementos) {
          const qElem = qCampo || (q && norm([e.tagUbl, e.tagUblOriginal, e.descripcionTag].join(' ')).includes(q));
          const rs = e.reglas.filter((r) => pasa(r) && (qElem || coincide(r)));
          const sinFiltro = !tipo && !soloCambios && estado !== 'eliminadas';
          if (rs.length || (!e.reglas.length && sinFiltro && (!q || qElem))) {
            rs.forEach((r) => contadas.add(r.id));
            elems.push(htmlElemento(e, rs, codigos, anclas));
          }
        }
        if (elems.length) {
          campos.push(`<article class="campo" id="c-${esc(c.id)}">
            <div class="campo-cab">${c.numeros.length ? `<span class="num">N° ${c.numeros.join(', ')}</span>` : ''}
              <h3>${esc(c.dato || '(sin dato)')}</h3>${c.nivel ? `<span class="nivel">${c.nivel === 'item' ? 'Ítem' : 'Global'}</span>` : ''}</div>
            ${elems.join('')}</article>`);
        }
      }
      if (campos.length) html.push(`<h2 class="seccion-titulo">${esc(s.titulo)}</h2>${campos.join('')}`);
    });
    lista.innerHTML = html.join('') || '<p class="vacio">Ninguna regla coincide con los filtros.</p>';
    contador.textContent = `${fmt(contadas.size)} reglas`;
  };
  form.addEventListener('input', debounce(pintar));
  form.addEventListener('change', pintar);
  pintar();
  if (foco) {
    const el = document.getElementById('r-' + foco);
    if (el) { el.classList.add('foco'); el.scrollIntoView({ block: 'center' }); } else {
      lista.insertAdjacentHTML('afterbegin', `<p class="error">No se encontró la regla ${esc(foco)}.</p>`);
    }
  }
}

async function vistaRegla(id) {
  const prefijo = id.split('-')[0];
  const comp = (await comprobantes()).find((c) => c.prefijo === prefijo);
  if (!comp) {
    // el id puede ser del otro conjunto (GRER-..., NC-...)
    for (const k of Object.keys(carpetas).filter((x) => x !== conjunto)) {
      const otros = await comprobantes(k).catch(() => []);
      if (otros.some((c) => c.prefijo === prefijo)) { location.replace(h('regla/' + id, k)); return; }
    }
    contenido.innerHTML = `<p class="error">No hay un comprobante con el prefijo ${esc(prefijo)}.</p>`;
    return;
  }
  await vistaReglas(comp.clave, new URLSearchParams('estado=todas'), id);
}

// ---------------------------------------------------------------- codigos de retorno
async function vistaCodigos(query) {
  marcarMenu('codigos'); titulo('Códigos de retorno');
  const { codigos } = await cargar('codigos-retorno.json');
  contenido.innerHTML = `
    <h1>Códigos de retorno</h1>
    <p class="subtitulo">Hoja CódigosRetorno del Excel "${esc(CONJUNTOS[conjunto].excel)}": 0100–1999 excepción, 2000–3999 error, 4000 en adelante observación.</p>
    <form class="filtros" onsubmit="return false">
      <input type="search" name="q" placeholder="Buscar código o descripción" value="${esc(query.get('q') || '')}" aria-label="Buscar">
      <select name="cat" aria-label="Categoría"><option value="">Todas las categorías</option>${Object.entries(CATEGORIAS).map(([k, v]) => `<option value="${k}">${v}</option>`).join('')}</select>
      <span class="contador"></span>
    </form>
    <div class="tabla-cont"><table><thead><tr><th>Código</th><th>Descripción</th><th>Categoría</th></tr></thead><tbody></tbody></table></div>`;
  const form = contenido.querySelector('form');
  form.cat.value = query.get('cat') || '';
  const cuerpo = contenido.querySelector('tbody');
  const pintar = () => {
    const q = norm(form.q.value.trim()), cat = form.cat.value;
    fijarQuery({ q: form.q.value.trim(), cat });
    const filas = codigos.filter((c) => (!cat || c.categoria === cat) && (!q || norm(c.codigo + ' ' + c.descripcion).includes(q)));
    cuerpo.innerHTML = filas.map((c) => `<tr class="${c.estado === 'vigente' ? '' : 'eliminada'}"><td>${enlaceCodigo(c.codigo)}</td><td>${esc(c.descripcion)}</td><td>${CATEGORIAS[c.categoria] || ''}</td></tr>`).join('');
    form.querySelector('.contador').textContent = `${fmt(filas.length)} códigos`;
  };
  form.addEventListener('input', debounce(pintar));
  pintar();
}

async function todasLasReglas() {
  const comps = (await comprobantes()).filter((c) => c.reglasExtraidas);
  const datos = await Promise.all(comps.map((c) => cargar(`reglas/${c.clave}.json`)));
  return comps.map((c, i) => ({ comp: c, datos: datos[i] }));
}

async function vistaCodigo(codigo) {
  marcarMenu('codigos'); titulo('Código ' + codigo);
  const mapa = await codigosPorNumero();
  const c = mapa.get(codigo);
  // el mismo codigo en el otro Excel (las descripciones pueden diferir)
  const enOtros = [];
  for (const k of Object.keys(carpetas).filter((x) => x !== conjunto)) {
    const otro = (await codigosPorNumero(k).catch(() => new Map())).get(codigo);
    if (otro) enOtros.push(`<a href="${h('codigo/' + esc(codigo), k)}">en el Excel de ${esc(CONJUNTOS[k].corto)}</a>${
      norm(otro.descripcion) !== norm(c?.descripcion) ? ` (descripción distinta: «${esc(otro.descripcion)}»)` : ''}`);
  }
  contenido.innerHTML = `<div class="migas"><a href="${h('codigos')}">Códigos de retorno</a></div>
    <h1>Código ${esc(codigo)}</h1>
    ${c ? `<p class="subtitulo">${esc(CATEGORIAS[c.categoria] || '')}${c.estado !== 'vigente' ? ' · eliminado' : ''}</p><p>${esc(c.descripcion)}</p>` : '<p class="error">No está en la hoja CódigosRetorno.</p>'}
    ${enOtros.length ? `<p class="subtitulo">Ver también ${enOtros.join(' · ')}</p>` : ''}
    <h2>Reglas que lo usan</h2><div id="uso"><p class="cargando">Buscando en todos los comprobantes…</p></div>
    <h2>Control de cambios</h2><div id="cc"></div>`;
  const [todas, cc] = await Promise.all([todasLasReglas(), cargar('control-cambios.json')]);
  const bloques = [];
  for (const { comp, datos } of todas) {
    const items = [], vistos = new Set();
    iterarReglas(datos, (r, e, campo) => {
      if (r.codigo !== codigo || vistos.has(r.id)) return;
      vistos.add(r.id);
      items.push(`<li class="${r.estado === 'eliminada' ? 'eliminado-txt' : ''}">${tipoBadge(r.tipo)} <a class="mono" href="${h('regla/' + esc(r.id))}">${esc(r.id)}</a> · ${esc(campo.dato.split('\n')[0] || e.tagUbl || '')}</li>`);
    });
    if (items.length) bloques.push(`<h3>${esc(nombreComp(comp.clave))}</h3><ul class="lista-uso">${items.join('')}</ul>`);
  }
  document.getElementById('uso').innerHTML = bloques.join('') || '<p class="vacio">Ninguna regla usa este código.</p>';
  const cambios = cc.cambios.filter((x) => x.codigos.some((k) => k.codigo === codigo));
  document.getElementById('cc').innerHTML = cambios.length ? tablaCambios(cambios) : '<p class="vacio">Sin entradas.</p>';
}

// ---------------------------------------------------------------- catalogos
async function vistaCatalogos() {
  marcarMenu('catalogos'); titulo('Catálogos');
  const { catalogos } = await cargar('catalogos/indice.json');
  contenido.innerHTML = `<h1>Catálogos</h1>
    <p class="subtitulo">Anexo 8 del Excel "${esc(CONJUNTOS[conjunto].excel)}". Los catálogos externos (estándares ISO, UN/ECE, INEI, UNSPSC) toman sus datos del SFS de SUNAT.</p>
    <div class="tabla-cont"><table><thead><tr><th>N°</th><th>Nombre</th><th>Fuente</th><th class="num">Entradas</th></tr></thead><tbody>
    ${catalogos.map((c) => `<tr class="${c.estado === 'vigente' ? '' : 'eliminada'}"><td class="mono"><a href="${h('catalogo/' + esc(c.numero))}">${esc(c.numero)}</a></td>
      <td><a href="${h('catalogo/' + esc(c.numero))}">${esc(c.nombre)}</a></td><td>${c.fuente === 'externa' ? 'externa' : 'Excel'}</td><td class="num">${fmt(c.cantidad)}</td></tr>`).join('')}
    </tbody></table></div>`;
}

function valorCelda(col, v) {
  if (v == null) return '';
  if (typeof v === 'object') return esc(v.texto);
  if (col.referencia) return `<a class="mono" href="${h('catalogo/' + esc(col.referencia))}?q=${encodeURIComponent(v)}">${esc(v)}</a>`;
  return esc(v);
}

async function vistaCatalogo(numero, query) {
  marcarMenu('catalogos'); titulo('Catálogo ' + numero);
  contenido.innerHTML = '<p class="cargando">Cargando catálogo…</p>';
  const cat = await cargar(`catalogos/${numero}.json`);
  let entradas = cat.entradas;
  if (cat.entradasEn) {
    const filas = parsearCSV(await cargar(cat.entradasEn, 'text'));
    const cab = filas.shift();
    entradas = filas.filter((f) => f.length === cab.length).map((f) => Object.assign(Object.fromEntries(cab.map((k, i) => [k, f[i]])), { estado: 'vigente' }));
  }
  const fuente = cat.fuente;
  const conGrupo = entradas.some((e) => e.grupo);
  contenido.innerHTML = `<div class="migas"><a href="${h('catalogos')}">Catálogos</a>${cat.padre ? ` · <a href="${h('catalogo/' + esc(cat.padre))}">catálogo ${esc(cat.padre)}</a>` : ''}</div>
    <h1>Catálogo ${esc(cat.numero)}: ${esc(cat.nombre)}</h1>
    <p class="subtitulo">${cat.estado === 'eliminado' ? 'Catálogo eliminado (tachado en el Excel) · ' : ''}${fmt(entradas.length)} entradas${
      fuente.tipo === 'externa' ? ` · datos de ${esc(fuente.datos ? fuente.datos.origen + ' (' + fuente.datos.archivo + ')' : 'fuente externa')}` : ''}</p>
    ${fuente.tipo === 'externa' ? `<p class="aviso">El Excel solo referencia el estándar: ${fuente.referencias.map((r) => /^https?:/.test(r) ? `<a href="${esc(r)}" rel="noopener">${esc(r)}</a>` : esc(r)).join(' · ')}</p>` : ''}
    <form class="filtros" onsubmit="return false">
      <input type="search" name="q" placeholder="Buscar código o texto" value="${esc(query.get('q') || '')}" aria-label="Buscar">
      <label><input type="checkbox" name="eli"> Incluir eliminadas</label>
      <span class="contador"></span>
    </form>
    <div class="tabla-cont"><table><thead><tr>${cat.columnas.map((c) => `<th>${esc(c.titulo)}</th>`).join('')}</tr></thead><tbody></tbody></table></div>
    <div class="mas"></div>`;
  const form = contenido.querySelector('form');
  form.eli.checked = cat.estado === 'eliminado';
  const cuerpo = contenido.querySelector('tbody'), mas = contenido.querySelector('.mas');
  let limite = 300;
  const pintar = () => {
    const q = norm(form.q.value.trim()), eli = form.eli.checked;
    fijarQuery({ q: form.q.value.trim() });
    const filas = entradas.filter((e) => (eli || e.estado === 'vigente')
      && (!q || norm(cat.columnas.map((c) => (typeof e[c.clave] === 'object' ? e[c.clave]?.texto : e[c.clave])).join(' ') + ' ' + (e.grupo || '')).includes(q)));
    const html = [];
    let grupo = null;
    for (const e of filas.slice(0, limite)) {
      if (conGrupo && e.grupo !== grupo) { grupo = e.grupo; html.push(`<tr class="grupo"><td colspan="${cat.columnas.length}">${esc(grupo || '')}</td></tr>`); }
      html.push(`<tr class="${e.estado === 'vigente' ? '' : 'eliminada'}">${cat.columnas.map((c) => `<td class="pre">${valorCelda(c, e[c.clave])}</td>`).join('')}</tr>`);
    }
    cuerpo.innerHTML = html.join('') || `<tr><td colspan="${cat.columnas.length}" class="vacio">Sin resultados.</td></tr>`;
    form.querySelector('.contador').textContent = `${fmt(filas.length)} entradas`;
    mas.innerHTML = filas.length > limite ? `<button type="button">Mostrar más (${fmt(filas.length - limite)} restantes)</button>` : '';
  };
  mas.addEventListener('click', () => { limite += 1000; pintar(); });
  form.addEventListener('input', debounce(() => { limite = 300; pintar(); }));
  pintar();
}

// ---------------------------------------------------------------- control de cambios
function tablaCambios(cambios) {
  return `<div class="tabla-cont"><table><thead><tr><th>Versión</th><th>Códigos</th><th>Campo / detalle</th><th>Tipo de cambio</th><th>Comprobantes</th><th>Vigencia</th></tr></thead><tbody>
    ${cambios.map((x) => `<tr id="${esc(x.id)}"><td class="mono">${esc(x.fechaVersion || 's/f')}</td>
      <td>${x.codigos.map((k) => `${k.tipo ? `<span class="tipo ${k.tipo}">${k.tipo}</span> ` : ''}${enlaceCodigo(k.codigo)}`).join('<br>')}</td>
      <td class="pre">${x.campo ? `<b>${esc(x.campo)}</b>\n` : ''}${esc(x.detalle)}</td>
      <td>${esc(TIPOS_CAMBIO[x.tipoCambio] || x.original.tipoCambio || '')}</td>
      <td>${x.comprobantes.map((c) => esc(nombreComp(c))).join(', ') || esc(x.original.comprobantes || '')}</td>
      <td class="mono">${x.vigencias.map(esc).join('<br>')}</td></tr>`).join('')}
    </tbody></table></div>`;
}

async function vistaCambios(query) {
  marcarMenu('cambios'); titulo('Control de cambios');
  const { cambios } = await cargar('control-cambios.json');
  const orden = [...cambios].sort((a, b) => (b.fechaVersion || '').localeCompare(a.fechaVersion || '')
    || Number(a.id.split('-').pop()) - Number(b.id.split('-').pop()));
  const versiones = [...new Set(orden.map((x) => x.fechaVersion).filter(Boolean))];
  const comps = [...new Set(cambios.flatMap((x) => x.comprobantes))].sort();
  const tipos = [...new Set(cambios.map((x) => x.tipoCambio).filter(Boolean))];
  contenido.innerHTML = `<h1>Control de cambios</h1>
    <p class="subtitulo">Historial de la hoja "Control de Cambios" del Excel "${esc(CONJUNTOS[conjunto].excel)}", con textos normalizados.</p>
    <form class="filtros" onsubmit="return false">
      <input type="search" name="q" placeholder="Buscar código, campo o detalle" value="${esc(query.get('q') || '')}" aria-label="Buscar">
      <select name="v" aria-label="Versión"><option value="">Todas las versiones</option>${versiones.map((v) => `<option>${v}</option>`).join('')}</select>
      <select name="c" aria-label="Comprobante"><option value="">Todos los comprobantes</option>${comps.map((c) => `<option value="${esc(c)}">${esc(nombreComp(c))}</option>`).join('')}</select>
      <select name="t" aria-label="Tipo de cambio"><option value="">Todos los tipos</option>${tipos.map((t) => `<option value="${t}">${esc(TIPOS_CAMBIO[t] || t)}</option>`).join('')}</select>
      <span class="contador"></span>
    </form><div id="tabla"></div>`;
  const form = contenido.querySelector('form');
  form.v.value = query.get('v') || ''; form.c.value = query.get('c') || ''; form.t.value = query.get('t') || '';
  const pintar = () => {
    const q = norm(form.q.value.trim()), v = form.v.value, c = form.c.value, t = form.t.value;
    fijarQuery({ q: form.q.value.trim(), v, c, t });
    const filas = orden.filter((x) => (!v || x.fechaVersion === v) && (!c || x.comprobantes.includes(c)) && (!t || x.tipoCambio === t)
      && (!q || norm([x.id, x.campo, x.detalle, x.codigos.map((k) => k.codigo).join(' '), x.original.codigos].join(' ')).includes(q)));
    document.getElementById('tabla').innerHTML = filas.length ? tablaCambios(filas) : '<p class="vacio">Sin resultados.</p>';
    form.querySelector('.contador').textContent = `${fmt(filas.length)} cambios`;
  };
  form.addEventListener('input', debounce(pintar));
  form.addEventListener('change', pintar);
  pintar();
}

// ---------------------------------------------------------------- listados y parametros
async function vistaListados() {
  marcarMenu('listados'); titulo('Listados');
  const { listados } = await cargar('listados.json');
  contenido.innerHTML = `<h1>Listados de SUNAT</h1>
    <p class="subtitulo">Bases de datos internas de SUNAT que usan algunas reglas (solo su estructura). Las reglas que dependen de ellas no se pueden validar sin acceso a esos datos.</p>
    ${listados.map((l) => `<h2 id="${esc(l.clave)}">${esc(l.nombre)}</h2>${l.alcance ? `<p class="subtitulo">Alcance: ${esc(l.alcance)}</p>` : ''}
      <div class="tabla-cont"><table><thead><tr><th>Campo</th><th>Descripción</th><th>PK</th><th>Tipo</th><th>Formato / observaciones</th></tr></thead><tbody>
      ${l.campos.map((c) => `<tr><td class="mono">${esc(c.nombre)}</td><td>${esc(c.descripcion)}</td><td>${c.pk ? 'Sí' : ''}</td><td class="mono">${esc(c.tipo)}</td><td class="pre">${esc(c.formato || c.observaciones || '')}</td></tr>`).join('')}
      </tbody></table></div>`).join('')}`;
}

async function vistaParametros() {
  marcarMenu('parametros'); titulo('Parámetros');
  const { parametros } = await cargar('parametros.json');
  const def = (d) => [d.descripcion, d.tipo && `(${d.tipo})`, d.formato].filter(Boolean).map(esc).join(' ');
  contenido.innerHTML = `<h1>Parámetros de SUNAT</h1>
    <p class="subtitulo">Tablas de parámetros que usan algunas reglas (solo su estructura).</p>
    <div class="tabla-cont"><table><thead><tr><th>Código</th><th>Nombre</th><th>Argumento</th><th>Valor</th></tr></thead><tbody>
    ${parametros.map((p) => `<tr id="p${esc(p.codigo)}"><td class="mono">${esc(p.codigo)}</td><td>${esc(p.nombre)}${p.catalogo ? ` · <a href="${h('catalogo/' + esc(p.catalogo))}">catálogo ${esc(p.catalogo)}</a>` : ''}</td><td class="pre">${def(p.argumento)}</td><td class="pre">${def(p.valor)}</td></tr>`).join('')}
    </tbody></table></div>`;
}

async function vistaPalabras(query) {
  marcarMenu('palabras'); titulo('Palabras clave');
  const datos = await cargar('palabras-clave.json');
  contenido.innerHTML = `<h1>Palabras clave</h1>
    <p class="subtitulo">Hoja "${esc(datos.hoja)}": ${esc(datos.titulo || '')}. La usan las reglas con el listado «Palabras clave» (motivo de traslado 13 - Otros).</p>
    <form class="filtros" onsubmit="return false">
      <input type="search" name="q" placeholder="Buscar palabra" value="${esc(query.get('q') || '')}" aria-label="Buscar">
      <span class="contador"></span>
    </form>
    <div class="tabla-cont"><table><thead><tr><th>Palabra(s) clave</th><th>Búsqueda exacta</th><th>Dentro del texto</th></tr></thead><tbody></tbody></table></div>`;
  const form = contenido.querySelector('form');
  const cuerpo = contenido.querySelector('tbody');
  const pintar = () => {
    const q = norm(form.q.value.trim());
    fijarQuery({ q: form.q.value.trim() });
    const filas = datos.palabras.filter((p) => !q || norm(p.palabra).includes(q));
    cuerpo.innerHTML = filas.map((p) => `<tr><td>${esc(p.palabra)}</td><td>${p.busquedaExacta ? 'Sí' : ''}</td><td>${p.dentroDelTexto ? 'Sí' : ''}</td></tr>`).join('')
      || '<tr><td colspan="3" class="vacio">Sin resultados.</td></tr>';
    form.querySelector('.contador').textContent = `${fmt(filas.length)} palabras`;
  };
  form.addEventListener('input', debounce(pintar));
  pintar();
}

// ---------------------------------------------------------------- enrutador
async function enrutar() {
  const { partes, query } = ruta();
  conjunto = carpetas[partes[0]] && partes[0] !== 'cpe' ? partes.shift() : 'cpe';
  const [seccion, arg] = partes;
  const ancla = location.hash.split('#')[2];
  try {
    await pintarMarco();
    if (!seccion) await vistaInicio();
    else if (seccion === 'reglas' && arg) await vistaReglas(arg, query);
    else if (seccion === 'regla' && arg) await vistaRegla(arg);
    else if (seccion === 'codigos') await vistaCodigos(query);
    else if (seccion === 'codigo' && arg) await vistaCodigo(arg);
    else if (seccion === 'catalogos') await vistaCatalogos();
    else if (seccion === 'catalogo' && arg) await vistaCatalogo(arg, query);
    else if (seccion === 'cambios') await vistaCambios(query);
    else if (seccion === 'listados' && conjunto === 'cpe') await vistaListados();
    else if (seccion === 'parametros' && conjunto === 'cpe') await vistaParametros();
    else if (seccion === 'palabras' && conjunto === 'gre') await vistaPalabras(query);
    else contenido.innerHTML = '<p class="error">Página no encontrada.</p>';
    if (ancla) document.getElementById(ancla)?.scrollIntoView();
    else if (!(seccion === 'regla')) window.scrollTo(0, 0);
  } catch (e) {
    contenido.innerHTML = `<p class="error">No se pudieron cargar los datos: ${esc(e.message)}</p>`;
    console.error(e);
  }
}

let ultimaRuta = null;
window.addEventListener('hashchange', () => {
  // los filtros solo cambian la query (replaceState); una ruta nueva vuelve a pintar la vista
  const camino = location.hash.split('?')[0];
  if (camino !== ultimaRuta) { ultimaRuta = camino; enrutar(); }
});

(async () => {
  try {
    manifests.cpe = await detectarBase();
  } catch (e) {
    contenido.innerHTML = `<p class="error">${esc(e.message)}. Sirve esta carpeta junto a datos/ (ver web/README.md).</p>`;
    return;
  }
  for (const [k, carpeta] of Object.entries(manifests.cpe.conjuntos || {})) if (CONJUNTOS[k]) carpetas[k] = carpeta;
  ultimaRuta = location.hash.split('?')[0];
  enrutar();
})();
