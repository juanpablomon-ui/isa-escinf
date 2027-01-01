// ISA ESCINF: consulta rápida de las investigaciones sumarias desde el Excel del S-1 (o el PowerPoint de la exposición).
(function () {
  'use strict';

  const CLAVE = 'isa_escinf_datos';
  const SEMAFORO = {
    vencida: { texto: 'Vencida', punto: '🔴' },
    por_vencer: { texto: 'Vence en 5 días hábiles', punto: '🟡' },
    al_dia: { texto: 'Al día', punto: '🟢' },
    sin_fecha: { texto: 'Sin fecha de vencimiento', punto: '⚪' },
    cerrada: { texto: 'Cerrada', punto: '⚪' },
    revision: { texto: 'En revisión · no hay más prórrogas', punto: '🔵' }
  };
  const PLAZO = { atrasado: '🔴', semana: '🟡', al_dia: '🟢' };

  const $ = (id) => document.getElementById(id);
  const estado = { datos: null, vista: 'tablero', expo: 0 };
  const { normal, fechaMilitar, diasEntre } = LeerPpt;
  const { semaforo, diasAbierta } = Plazos;
  const esc = (t) => String(t == null ? '' : t).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const hoy = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
  const vacio = (t) => !String(t || '').trim() || /^-\.?-$/.test(String(t).trim());
  const deExcel = () => estado.datos && estado.datos.fuente === 'excel';
  const numero = (f) => (deExcel() ? 'N.° ' : 'Lámina ') + f.lamina;
  const avisos = (f, h) => [...LeerPpt.revisar(Plazos.conVenceEfectivo(f), h, Plazos.HABILES), ...Plazos.revisar(f, h)];
  const INICIO = () => fechaMilitar(Plazos.REGLAS.inicioControl);
  // «1 año y 3 meses», «4 meses», «12 días»
  function duracion(dias) {
    if (dias == null) return '—';
    if (dias < 60) return plural(dias, 'día');
    const meses = Math.floor(dias / 30.44), anios = Math.floor(meses / 12), resto = meses % 12;
    if (!anios) return plural(meses, 'mes', 'meses');
    return plural(anios, 'año') + (resto ? ' y ' + plural(resto, 'mes', 'meses') : '');
  }
  // Tareas que exigen algo (las «programadas» son solo recordatorio)
  const atrasos = (f, h) => Plazos.tareas(f, h).filter((t) => t.estado === 'atrasado' && t.regla !== 'programada');
  const plural = (n, s, p) => n + ' ' + (n === 1 ? s : p || s + 's');
  // Todos los plazos se cuentan en días hábiles
  const habiles = (n) => plural(n, 'día hábil', 'días hábiles');
  const cuando = (dias) => dias < 0 ? `atrasado ${habiles(-dias)}` : dias === 0 ? 'hoy' : `en ${habiles(dias)}`;

  // ---------- Guardar / recuperar (solo si el usuario lo pide) ----------
  function guardar(datos) {
    try { localStorage.setItem(CLAVE, JSON.stringify(datos)); } catch (e) { /* sin memoria: igual se muestra */ }
  }
  function recuperar() {
    try { return JSON.parse(localStorage.getItem(CLAVE) || 'null'); } catch (e) { return null; }
  }
  function olvidar() {
    try { localStorage.removeItem(CLAVE); } catch (e) { /* nada */ }
  }

  // ---------- Cargar el Excel o el PowerPoint ----------
  async function inflar(datos) {
    const flujo = new Blob([datos]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(flujo).arrayBuffer());
  }
  async function cargarArchivo(archivo) {
    if (!archivo) return;
    const esExcel = /\.xlsx$/i.test(archivo.name), esPpt = /\.pptx$/i.test(archivo.name);
    if (!esExcel && !esPpt) { alert('Cargue el Excel (.xlsx) de las ISA, o el PowerPoint (.pptx) de la exposición.\n\nSi está en formato antiguo (.xls o .ppt), ábralo y guárdelo como .xlsx o .pptx.'); return; }
    try {
      const bytes = new Uint8Array(await archivo.arrayBuffer());
      let datos;
      if (esExcel) {
        datos = ExcelIsa.leer(XLSX, XLSX.read(bytes, { type: 'array' }), archivo.name);
        if (!datos.fichas.length) throw new Error('La hoja «ISA» no tiene filas con N.° y nombre.');
      } else {
        if (typeof DecompressionStream === 'undefined') throw new Error('Este navegador es muy antiguo para leer el PowerPoint. Use Chrome, Edge o Safari actualizados.');
        datos = await LeerPpt.leer(bytes, inflar, archivo.name);
        if (!datos.fichas.length) throw new Error('No encontré láminas de ISA (con casillas «TIPO DE ISA» o «FISCAL»).');
        datos.fuente = 'ppt';
        const anio = +(datos.fechaExpo || hoy()).slice(0, 4);
        datos.fichas.forEach((f) => Plazos.completar(f, anio));
      }
      if ($('recordar').checked) guardar(datos); else olvidar();
      mostrarDatos(datos);
      if (datos.sinIsa && datos.sinIsa.length) alert(`Hay ${plural(datos.sinIsa.length, 'diligencia')} con un N.° de ISA que no está en la hoja «ISA» (${[...new Set(datos.sinIsa)].join(', ')}). No se muestran.`);
    } catch (e) {
      alert('No pude leer el archivo.\n\n' + e.message);
    }
  }

  // ---------- Mostrar ----------
  function mostrarDatos(datos) {
    Plazos.REGLAS.feriadosExtra = datos.feriados || [];
    estado.datos = datos;
    $('bienvenida').hidden = true;
    document.body.classList.add('con-datos');
    $('secciones').hidden = false;
    $('mas').hidden = false;
    $('btnInfografia').hidden = false;
    $('pasarExcel').hidden = deExcel();
    $('olvidar').hidden = !recuperar();
    $('fuente').textContent = (datos.archivo || 'Archivo cargado') + (datos.fechaExpo ? ' · exposición del ' + fechaMilitar(datos.fechaExpo) : '') +
      (deExcel() ? '' : ' · ⚠️ desde PowerPoint: los tipos de diligencia son adivinados');
    $('pestanaJudiciales').hidden = !datos.tablas.length;
    $('ahoraRevisar').innerHTML = `Corrija esto en el ${deExcel() ? 'Excel' : 'PowerPoint'} y vuelva a cargarlo.`;

    const opciones = (sel, titulo, valores) => {
      const antes = sel.value;
      sel.innerHTML = `<option value="">${titulo}</option>` + valores.map(([v, t]) => `<option value="${esc(v)}">${esc(t)}</option>`).join('');
      if ([...sel.options].some((o) => o.value === antes)) sel.value = antes;
    };
    const unicos = (fn) => [...new Set(datos.fichas.map(fn).filter(Boolean))].sort();
    opciones($('filtroEstado'), 'Estado: todos', unicos((f) => f.estadoGrupo).map((v) => [v, v]));
    opciones($('filtroTipo'), 'Tipo: todos', unicos((f) => f.tipoGrupo).map((v) => [v, v]));
    const fis = fiscales().map((g) => [g.clave, g.nombre]);
    opciones($('filtroFiscal'), 'Fiscal: todos', fis);
    opciones($('agendaFiscal'), 'Fiscal: todos', fis);

    const h = hoy();
    $('nRevisar').textContent = datos.fichas.filter((f) => avisos(f, h).some((a) => a.nivel !== 'info')).length || '';
    $('nAtrasos').textContent = datos.fichas.filter((f) => atrasos(f, h).length).length || '';
    cambiarVista(estado.vista);
  }

  function cambiarVista(v) {
    estado.vista = v;
    document.querySelectorAll('#pestanas button').forEach((b) => {
      const activa = b.dataset.vista === v;
      b.classList.toggle('activa', activa);
      if (activa) { $('iconoSeccion').textContent = b.querySelector('i').textContent; $('nombreSeccion').textContent = b.querySelector('span').textContent; }
    });
    document.querySelectorAll('.vista').forEach((s) => { s.hidden = s.id !== 'vista-' + v; });
    ({ tablero: verTablero, agenda: verAgenda, estadistica: verEstadistica, buscar: verLista, fiscales: verFiscales, judiciales: verJudiciales, revisar: verRevisar }[v] || (() => {}))();
    window.scrollTo(0, 0);
  }

  // Una ISA en una línea de la lista
  function tarjeta(f, resaltar) {
    const h = hoy(), s = semaforo(f, h);
    const marcar = (t) => {
      let html = esc(t);
      for (const p of resaltar || []) {
        const re = new RegExp('(' + p.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').split('').map((c) => c + '[̀-ͯ]?').join('') + ')', 'gi');
        html = html.replace(re, '<mark>$1</mark>');
      }
      return html;
    };
    let derecha;
    if (s === 'cerrada') derecha = '<b>Cerrada</b>';
    else if (s === 'revision') derecha = '<b class="txt-azul">🔵 En revisión</b><small>sin más prórrogas</small>';
    else if (!f.vence) derecha = '<b>Sin fecha</b><small>de vencimiento</small>';
    else {
      const ve = Plazos.venceEfectivo(f), d = ve < h ? -Math.max(1, -Plazos.diasHabiles(h, ve)) : Plazos.diasHabiles(h, ve);
      const txt = (ve !== f.vence ? `<span class="ayuda">venció antes del ${INICIO()}</span><br>` : '') + (ve < h ? `<span class="txt-rojo">venció hace ${habiles(-d)}</span>` : ve === h ? '<span class="txt-amarillo">vence hoy</span>' : d <= Plazos.REGLAS.semana ? `<span class="txt-amarillo">vence en ${habiles(d)}</span>` : `vence en ${habiles(d)}`);
      derecha = `<b>${SEMAFORO[s].punto} ${fechaMilitar(f.vence)}</b><small>${txt}</small>`;
    }
    const atr = atrasos(f, h).filter((t) => !t.regla.startsWith('prórroga'));
    const prox = f.proximas[0], abierta = diasAbierta(f, h);
    const notas = [marcar(f.unidad), esc(f.tipoGrupo), f.estadoGrupo === 'Abierta' || s === 'revision' || s === 'cerrada' ? '' : esc(f.estadoGrupo), 'Fiscal: ' + marcar(f.fiscal || '—')].filter(Boolean);
    const tiempos = [abierta != null ? 'abierta hace ' + duracion(abierta) : '', f.prorrogas != null ? plural(f.prorrogas, 'prórroga') : ''].filter(Boolean);
    return `<button class="item ${s}" data-id="${f.id}">
      <span class="nombre">${marcar(f.titulo)}</span>
      <span class="derecha">${derecha}</span>
      <span class="linea">${notas.join(' · ')}</span>
      ${tiempos.length ? `<span class="linea">${tiempos.join(' · ').replace(/^./, (c) => c.toUpperCase())}</span>` : ''}
      ${atr.length ? `<span class="proxima txt-rojo">${esc(atr[0].que)} (${cuando(atr[0].dias)})</span>` : prox ? `<span class="proxima">Sigue: ${marcar(prox.resto || prox.texto)}${f.proximas.length > 1 ? ` <small class="ayuda">(+${f.proximas.length - 1})</small>` : ''}</span>` : ''}
    </button>`;
  }

  // grupo: qué se filtra al tocar la barra (tipo, estado, cse, tramo, fiscal, unidad)
  const barraHtml = (t, n, max, grupo, soloAbiertas) => `<button class="barra-dato" data-grupo="${grupo}" data-valor="${esc(t)}"${soloAbiertas ? ' data-abiertas="1"' : ''} title="Ver cuáles son"><span>${esc(t)}</span><div class="fondo-barra"><div class="relleno" style="width:${(100 * n) / max}%"></div></div><span class="num">${n}</span></button>`;
  function barras(destino, pares, grupo, soloAbiertas) {
    const max = Math.max(1, ...pares.map((p) => p[1]));
    $(destino).innerHTML = pares.map(([t, n]) => barraHtml(t, n, max, grupo, soloAbiertas)).join('') || '<p class="ayuda">—</p>';
  }

  // Ir a «Buscar» mostrando solo las ISA de un grupo (al tocar una barra o una fila de la estadística)
  const TRAMOS = [['Menos de 3 meses', 0, 91], ['3 a 6 meses', 91, 183], ['6 meses a 1 año', 183, 366], ['Más de 1 año', 366, 1e9]];
  const etapaDe = (f, h) => Plazos.etapaCse(f, h).etapa || 'Sin trámite en la CSE';
  function verGrupo(grupo, valor, soloAbiertas) {
    const h = hoy(), tramo = TRAMOS.find((x) => x[0] === valor);
    const prueba = {
      tipo: (f) => f.tipoGrupo === valor,
      estado: (f) => f.estadoGrupo === valor,
      cse: (f) => etapaDe(f, h) === valor,
      fiscal: (f) => (f.fiscal || '—') === valor,
      unidad: (f) => (f.unidad || '—') === valor,
      tramo: (f) => tramo && diasAbierta(f, h) != null && diasAbierta(f, h) >= tramo[1] && diasAbierta(f, h) < tramo[2]
    }[grupo];
    if (!prueba) return;
    const nombre = { tipo: 'Tipo', estado: 'Estado', cse: 'CSE', fiscal: 'Fiscal', unidad: 'Unidad', tramo: 'Abierta' }[grupo];
    estado.extra = {
      etiqueta: `${nombre}: ${valor}${soloAbiertas || grupo === 'cse' || grupo === 'tramo' ? ' (solo abiertas)' : ''}`,
      prueba: soloAbiertas || grupo === 'cse' ? (f) => f.estadoGrupo !== 'Cerrada' && prueba(f) : prueba
    };
    ['busqueda', 'filtroEstado', 'filtroTipo', 'filtroFiscal', 'filtroSemaforo'].forEach((id) => { $(id).value = ''; });
    $('orden').value = grupo === 'tramo' ? 'inicio' : 'vence';
    cambiarVista('buscar');
  }
  const contar = (lista, fn) => {
    const c = {};
    for (const f of lista) { const k = fn(f); if (k) c[k] = (c[k] || 0) + 1; }
    return Object.entries(c).sort((a, b) => b[1] - a[1]);
  };
  const ordenVence = (a, b) => (a.estadoGrupo === 'Cerrada') - (b.estadoGrupo === 'Cerrada') || (a.vence || '9999').localeCompare(b.vence || '9999');

  // ---------- Tablero ----------
  function verTablero() {
    const fs = estado.datos.fichas, h = hoy();
    const por = (s) => fs.filter((f) => semaforo(f, h) === s).length;
    const abiertas = fs.filter((f) => f.estadoGrupo !== 'Cerrada');
    const conAtraso = fs.filter((f) => atrasos(f, h).length);
    const urge = (f) => ['vencida', 'por_vencer'].includes(semaforo(f, h)) || conAtraso.includes(f);
    const urgentes = abiertas.filter(urge).sort(ordenVence), resto = abiertas.filter((f) => !urge(f)).sort(ordenVence);
    $('hoyTexto').textContent = `Hoy, ${fechaMilitar(h)}`;
    $('titular').textContent = urgentes.length ? `${urgentes.length} ISA necesita${urgentes.length === 1 ? '' : 'n'} atención` : 'Todo al día';
    const boton = (clase) => ([filtro, n, t, c]) => `<button class="${clase} ${n ? c : ''}" data-filtro="${filtro}"><b>${n}</b> <span>${t}</span></button>`;
    $('cifras').innerHTML = [
      ['vencida', por('vencida'), por('vencida') === 1 ? 'vencida' : 'vencidas', 'rojo'],
      ['por_vencer', por('por_vencer'), 'vencen en 5 días hábiles', 'amarillo'],
      ['atrasos', conAtraso.length, 'con plazos atrasados', 'rojo']
    ].map(boton('cifra')).join('');
    $('otrasCifras').innerHTML = [
      ['', fs.length, 'en total', ''], ['abiertas', abiertas.length, 'abiertas', ''],
      ['revision', por('revision'), 'en revisión', ''], ['cerrada', por('cerrada'), por('cerrada') === 1 ? 'cerrada' : 'cerradas', '']
    ].map(boton('cifra menor')).join('');
    const grupo = (t, l) => l.length ? `<h3>${t}</h3><div class="lista">${l.map((f) => tarjeta(f)).join('')}</div>` : '';
    $('listaVencimientos').innerHTML = grupo('Necesitan atención', urgentes) + grupo('Las demás abiertas', resto) || '<p class="ayuda">No hay ISA abiertas.</p>';
    barras('barrasTipo', contar(fs, (f) => f.tipoGrupo), 'tipo');
    barras('barrasEstado', contar(fs, (f) => f.estadoGrupo), 'estado');
    barras('barrasCse', contar(abiertas, (f) => etapaDe(f, h)), 'cse', true);
    $('listaProrrogas').innerHTML = abiertas.filter((f) => f.prorrogas != null)
      .sort((a, b) => b.prorrogas - a.prorrogas).slice(0, 5)
      .map((f) => `<button class="item ${semaforo(f, h)}" data-id="${f.id}"><span class="nombre">${esc(f.titulo)}</span><span class="derecha"><b>${f.prorrogas}</b></span><span class="linea">Desde ${f.inicio ? fechaMilitar(f.inicio) : esc(f.inicioTexto)} · ${esc(f.fiscal)}</span></button>`).join('');
  }

  // ---------- Agenda ----------
  function agendaDe(filtroFiscal, filtroEstado) {
    const h = hoy();
    return fiscales().filter((g) => !filtroFiscal || g.clave === filtroFiscal).map((g) => {
      const tareas = [];
      for (const f of g.fichas) {
        for (const t of Plazos.tareas(f, h)) {
          if (filtroEstado === 'atrasado' && t.estado !== 'atrasado') continue;
          if (filtroEstado === 'urgente' && t.estado === 'al_dia') continue;
          tareas.push({ ...t, f });
        }
      }
      tareas.sort((a, b) => a.limite.localeCompare(b.limite));
      return { ...g, tareas };
    }).filter((g) => g.tareas.length);
  }
  function verAgenda() {
    const grupos = agendaDe($('agendaFiscal').value, $('agendaEstado').value);
    $('agenda').innerHTML = grupos.map((g) => {
      const atr = g.tareas.filter((t) => t.estado === 'atrasado').length;
      return `<div class="panel">
        <h3>👤 ${esc(g.nombre)} <small class="ayuda">${plural(g.tareas.length, 'tarea')}${atr ? ` · <span class="txt-rojo">${atr} atrasada${atr === 1 ? '' : 's'}</span>` : ''}</small></h3>
        <div class="tareas">${g.tareas.map((t) => `
          <button class="tarea ${t.estado}" data-id="${t.f.id}">
            <span class="cuando">${PLAZO[t.estado]} <b>${fechaMilitar(t.limite)}</b><small>${cuando(t.dias)}</small></span>
            <span class="que"><b>${esc(t.f.titulo)}</b><span>${esc(t.que)}</span><small class="ayuda">${esc(t.regla)}</small></span>
          </button>`).join('')}</div>
      </div>`;
    }).join('') || '<p class="panel">✅ No hay plazos con este filtro.</p>';
  }

  // ---------- Buscar ----------
  function verLista() {
    const fs = estado.datos.fichas, h = hoy();
    const palabras = normal($('busqueda').value).split(/\s+/).filter(Boolean);
    const fe = $('filtroEstado').value, ft = $('filtroTipo').value, ff = $('filtroFiscal').value, fsem = $('filtroSemaforo').value;
    const extra = estado.extra;
    $('filtroExtra').innerHTML = extra ? `<span class="chip-extra">Mostrando: <b>${esc(extra.etiqueta)}</b> <button id="quitarExtra" title="Quitar este filtro">✕ Ver todas</button></span>` : '';
    let lista = fs.filter((f) => {
      if (extra && !extra.prueba(f)) return false;
      if (fe && f.estadoGrupo !== fe) return false;
      if (ft && f.tipoGrupo !== ft) return false;
      if (ff && f.fiscalClave !== ff) return false;
      if (fsem === 'abiertas') { if (f.estadoGrupo === 'Cerrada') return false; }
      else if (fsem === 'atrasos') { if (!atrasos(f, h).length) return false; }
      else if (fsem && semaforo(f, h) !== fsem) return false;
      if (!palabras.length) return true;
      const texto = normal([f.titulo, f.unidad, f.tipo, f.estado, f.fiscal, f.secretario, f.resumen, f.notas, ...f.diligencias.map((d) => d.texto)].join(' '));
      return palabras.every((p) => texto.includes(p));
    });
    const cmp = {
      vence: ordenVence,
      lamina: (a, b) => a.lamina - b.lamina,
      prorrogas: (a, b) => (b.prorrogas || 0) - (a.prorrogas || 0),
      inicio: (a, b) => (a.inicio || '9999').localeCompare(b.inicio || '9999'),
      nombre: (a, b) => a.titulo.localeCompare(b.titulo, 'es')
    }[$('orden').value];
    lista = lista.sort(cmp);
    $('contador').textContent = lista.length === fs.length ? `${fs.length} ISA` : `${lista.length} de ${fs.length} ISA`;
    $('lista').innerHTML = lista.map((f) => tarjeta(f, palabras)).join('') || '<p class="ayuda">No hay ISA con esa búsqueda. Pruebe con menos palabras o quite los filtros.</p>';
  }

  // ---------- Por fiscal ----------
  function fiscales() {
    const g = {};
    for (const f of estado.datos.fichas) {
      const k = f.fiscalClave || '(sin fiscal)';
      g[k] = g[k] || { clave: f.fiscalClave, nombre: '', fichas: [] };
      if ((f.fiscal || '').length > g[k].nombre.length) g[k].nombre = f.fiscal;
      g[k].fichas.push(f);
    }
    return Object.values(g).map((x) => ({ ...x, nombre: x.nombre || '(sin fiscal)' })).sort((a, b) => b.fichas.length - a.fichas.length || a.nombre.localeCompare(b.nombre));
  }
  function verFiscales() {
    const h = hoy();
    $('tarjetasFiscales').innerHTML = fiscales().map((g) => {
      const abiertas = g.fichas.filter((f) => f.estadoGrupo !== 'Cerrada');
      const venc = abiertas.filter((f) => semaforo(f, h) === 'vencida').length;
      const conAtraso = abiertas.filter((f) => atrasos(f, h).length).length;
      const filas = g.fichas.slice().sort(ordenVence)
        .map((f) => { const s = semaforo(f, h); return `<div class="fila"><span>${esc(f.titulo)}</span><span>${SEMAFORO[s].punto} ${f.vence ? fechaMilitar(f.vence) : esc(SEMAFORO[s].texto)}</span></div>`; }).join('');
      return `<button class="tarjeta" data-fiscal="${esc(g.clave)}">
        <h3>${esc(g.nombre)}</h3>
        <div class="cuenta">${g.fichas.length} ISA (${abiertas.length} abierta${abiertas.length === 1 ? '' : 's'})${venc ? ` · <span class="txt-rojo">${venc} vencida${venc === 1 ? '' : 's'}</span>` : ''}${conAtraso ? ` · <span class="txt-rojo">${conAtraso} con plazos atrasados</span>` : ''}</div>
        ${filas}
      </button>`;
    }).join('');
  }

  // ---------- Procesos judiciales ----------
  function verJudiciales() {
    const palabras = normal($('busquedaJudicial').value).split(/\s+/).filter(Boolean);
    $('tablasJudiciales').innerHTML = estado.datos.tablas.map((t) => {
      const filas = t.filas.filter((fila) => { const tx = normal(fila.join(' ')); return palabras.every((p) => tx.includes(p)); });
      return `<h3>${esc(t.titulo)}${t.lamina ? ` <small class="ayuda">(lámina ${t.lamina})</small>` : ''}</h3>
        <div class="tabla-scroll"><table><thead><tr>${t.titulos.map((c) => `<th>${esc(c)}</th>`).join('')}</tr></thead>
        <tbody>${filas.map((fila) => `<tr>${t.titulos.map((c, i) => `<td>${esc(fila[i])}</td>`).join('')}</tr>`).join('') || `<tr><td colspan="${t.titulos.length}">Nada con esa búsqueda.</td></tr>`}</tbody></table></div>`;
    }).join('');
  }

  // ---------- Revisar planilla ----------
  function verRevisar() {
    const h = hoy();
    const conAvisos = estado.datos.fichas.map((f) => ({ f, av: avisos(f, h) })).filter((x) => x.av.length);
    const peso = (av) => (av.some((a) => a.nivel === 'rojo') ? 0 : av.some((a) => a.nivel === 'amarillo') ? 1 : 2);
    conAvisos.sort((a, b) => peso(a.av) - peso(b.av) || a.f.lamina - b.f.lamina);
    const icono = { rojo: '🔴', amarillo: '🟡', info: 'ℹ️' };
    $('listaRevisar').innerHTML = conAvisos.length ? conAvisos.map(({ f, av }) => `
      <div class="bloque ${['rojo', 'amarillo', ''][peso(av)]}">
        <h4 data-id="${f.id}">${numero(f)} · ${esc(f.titulo)}</h4>
        <ul>${av.map((a) => `<li>${icono[a.nivel]} ${esc(a.texto)}</li>`).join('')}</ul>
      </div>`).join('') : '<p class="panel">✅ No hay nada que revisar. ¡Bien!</p>';
  }

  // ---------- Estadística (solo las ISA abiertas) ----------
  function estadisticaHtml() {
    const h = hoy(), abiertas = estado.datos.fichas.filter((f) => f.estadoGrupo !== 'Cerrada');
    const conDias = abiertas.filter((f) => diasAbierta(f, h) != null);
    const prom = (lista, fn) => { const v = lista.map(fn).filter((x) => x != null); return v.length ? Math.round(v.reduce((a, b) => a + b, 0) / v.length) : null; };
    const promDias = prom(conDias, (f) => diasAbierta(f, h));
    const masAntigua = conDias.slice().sort((a, b) => diasAbierta(b, h) - diasAbierta(a, h));
    const tramos = TRAMOS
      .map(([t, a, b]) => [t, conDias.filter((f) => diasAbierta(f, h) >= a && diasAbierta(f, h) < b).length]);
    const max = Math.max(1, ...tramos.map((x) => x[1]));
    const tabla = (titulo, clave, grupo) => {
      const g = {};
      for (const f of abiertas) { const k = clave(f) || '—'; (g[k] = g[k] || []).push(f); }
      const filas = Object.entries(g).sort((a, b) => b[1].length - a[1].length || (prom(b[1], (f) => diasAbierta(f, h)) || 0) - (prom(a[1], (f) => diasAbierta(f, h)) || 0));
      return `<div class="panel"><h3>${titulo}</h3><div class="tabla-scroll"><table><thead><tr><th></th><th>ISA abiertas</th><th>Abierta (promedio)</th><th>Prórrogas (promedio)</th><th>Vencidas</th><th>Con plazos atrasados</th></tr></thead><tbody>${filas.map(([k, l]) => {
        const v = l.filter((f) => semaforo(f, h) === 'vencida').length, a = l.filter((f) => atrasos(f, h).length).length;
        return `<tr data-grupo="${grupo}" data-valor="${esc(k)}" data-abiertas="1" title="Ver cuáles son"><td><b>${esc(k)}</b> <span class="ayuda">›</span></td><td>${l.length}</td><td>${duracion(prom(l, (f) => diasAbierta(f, h)))}</td><td>${prom(l, (f) => f.prorrogas) ?? '—'}</td><td>${v ? `<span class="txt-rojo">${v}</span>` : 0}</td><td>${a ? `<span class="txt-rojo">${a}</span>` : 0}</td></tr>`;
      }).join('')}</tbody></table></div></div>`;
    };
    return `
      <div class="resumen">
        <div class="cifra"><b>${abiertas.length}</b><span>ISA abiertas</span></div>
        <div class="cifra"><b>${promDias != null ? duracion(promDias) : '—'}</b><span>tiempo abierta en promedio</span></div>
        <div class="cifra"><b>${masAntigua.length ? duracion(diasAbierta(masAntigua[0], h)) : '—'}</b><span>la más antigua</span></div>
        <div class="cifra"><b>${prom(abiertas, (f) => f.prorrogas) ?? '—'}</b><span>prórrogas en promedio</span></div>
      </div>
      <div class="panel"><h3>⏳ Cuánto tiempo llevan abiertas</h3>
        ${tramos.map(([t, n]) => barraHtml(t, n, max, 'tramo', true)).join('')}
      </div>
      <div class="panel"><h3>🏆 Ranking de tiempo abierta</h3>
        <p class="ayuda">De la que lleva más tiempo abierta a la más nueva. Toque una para ver su ficha.</p>
        <div class="tabla-scroll"><table class="ranking"><thead><tr><th>N.°</th><th>Afectado / ISA</th><th>Abierta</th><th>Desde</th><th>Tipo</th><th>Prórrogas</th><th>Fiscal</th><th>Vence</th></tr></thead><tbody>
        ${masAntigua.map((f, i) => { const sm = semaforo(f, h); return `<tr data-id="${f.id}"><td class="puesto">${i + 1}</td><td><b>${esc(f.titulo)}</b></td><td><b>${duracion(diasAbierta(f, h))}</b><br><small class="ayuda">${plural(diasAbierta(f, h), 'día')}</small></td><td>${fechaMilitar(f.inicio)}</td><td>${esc(f.tipoGrupo)}</td><td>${f.prorrogas ?? '—'}</td><td>${esc(f.fiscal)}</td><td>${SEMAFORO[sm].punto} ${f.vence ? fechaMilitar(f.vence) : ''}</td></tr>`; }).join('')}
        </tbody></table></div>
        ${abiertas.length > conDias.length ? `<p class="ayuda">${plural(abiertas.length - conDias.length, 'ISA abierta')} sin fecha de inicio no entra${abiertas.length - conDias.length === 1 ? '' : 'n'} al ranking.</p>` : ''}
      </div>
      <p class="ayuda">👉 Toque una barra o una fila de las tablas para ver cuáles son.</p>
      ${tabla('📂 Por tipo de ISA', (f) => f.tipoGrupo, 'tipo')}
      ${tabla('🏥 Por etapa en la CSE', (f) => etapaDe(f, h), 'cse')}
      ${tabla('👤 Por fiscal', (f) => f.fiscal, 'fiscal')}
      ${tabla('🏢 Por unidad', (f) => f.unidad, 'unidad')}`;
  }
  function verEstadistica() { $('estadistica').innerHTML = estadisticaHtml(); }
  function imprimirEstadistica() {
    $('impresion').innerHTML = `<h1>Investigaciones sumarias ESCINF — estadística al ${fechaMilitar(hoy())}</h1><p>${esc(estado.datos.archivo)} · solo ISA abiertas</p>` + estadisticaHtml();
    window.print();
  }

  // ---------- Ficha ----------
  // Las próximas diligencias, en un recuadro destacado al comienzo de la ficha
  function proximasDestacadas(f, h) {
    if (f.estadoGrupo === 'Cerrada' && !f.proximas.length) return '';
    const filas = f.proximas.map((p) => {
      let cuandoTxt = '';
      if (p.fecha) {
        const d = diasEntre(h, p.fecha);
        cuandoTxt = d < 0 ? `<span class="cuando-prox pasada">fecha ya pasada</span>` : `<span class="cuando-prox">${d === 0 ? 'hoy' : 'en ' + habiles(Plazos.diasHabiles(h, p.fecha))}</span>`;
      }
      return `<li><div class="fecha-prox">${p.fecha ? fechaMilitar(p.fecha) : 'Sin fecha'}${cuandoTxt}</div><div class="texto-prox">${esc(p.fecha ? p.resto || p.texto : p.texto)}<span class="etiqueta">${esc(p.tipo)}</span></div></li>`;
    }).join('');
    return `<div class="proximas-destacadas${f.proximas.length ? '' : ' vacia'}"><h3>➡️ PRÓXIMAS DILIGENCIAS</h3>${filas ? `<ul>${filas}</ul>` : '<p>⚠️ No hay próximas diligencias anotadas.</p>'}</div>`;
  }

  // modo: 'ficha' (pantalla), 'expo' (lámina: últimas 4 diligencias) o 'foto' (para enviar: sin avisos)
  function contenidoFicha(f, modo) {
    const enExpo = modo === 'expo';
    const h = hoy(), s = semaforo(f, h);
    const dato = (t, v) => `<div class="dato"><small>${t}</small><b>${esc(vacio(v) ? '—' : v)}</b></div>`;
    const casilla = (t, v) => `<span class="casilla">${t}:<b>${esc(vacio(v) ? '—' : v)}</b></span>`;
    const tiempo = (lista, clase) => lista.length ? `<ul class="tiempo ${clase}">${lista.map((d) => {
      const pasada = clase === 'proximas' && d.fecha && d.fecha < h;
      return `<li class="${pasada ? 'pasada' : ''}">${d.fecha ? `<span class="fecha">${fechaMilitar(d.fecha)}</span>` : ''}<span class="etiqueta">${esc(d.tipo)}</span> ${esc(d.fecha ? d.resto || d.texto : d.texto)}${pasada ? ' <span class="txt-amarillo">(fecha ya pasada)</span>' : ''}</li>`;
    }).join('')}</ul>` : '<p class="ayuda">— (no hay)</p>';
    let venceTxt = '—';
    if (f.vence) {
      const d = diasEntre(h, Plazos.venceEfectivo(f));
      venceTxt = fechaMilitar(f.vence) + (s === 'cerrada' ? '' : s === 'revision' ? ' — no aplica: la ISA está en revisión' : Plazos.venceEfectivo(f) !== f.vence ? ` (venció antes del ${INICIO()}; se cuenta desde ese día${d < 0 ? ': atrasado ' + habiles(Math.max(1, -Plazos.diasHabiles(h, Plazos.venceEfectivo(f)))) : ''})` : d < 0 ? ` (venció hace ${habiles(Math.max(1, -Plazos.diasHabiles(h, f.vence)))})` : d === 0 ? ' (hoy)' : ` (en ${plural(Plazos.diasHabiles(h, f.vence), 'día hábil', 'días hábiles')}; ${plural(d, 'día')} corridos)`);
    }
    const cse = Plazos.etapaCse(f, h).etapa;
    const tareas = Plazos.tareas(f, h);
    const ultimas = enExpo ? f.ultimas.slice(-4) : f.ultimas;
    const av = avisos(f, h);
    if (modo === 'ficha') {
      const d = (t, v) => `<div><dt>${t}</dt><dd>${esc(vacio(v) ? '—' : v)}</dd></div>`;
      const [toca, ...resto] = tareas, luego = resto.filter((t) => t.regla !== 'programada');
      return `
      <span class="estado-ficha ${s}">${esc(SEMAFORO[s].texto)}</span>
      <h2>${esc(f.titulo)}</h2>
      <p class="ayuda">${numero(f)} · ${esc(f.unidad)} · Fiscal: ${esc(f.fiscal || '—')}</p>
      ${toca ? `<div class="toca ${toca.estado}"><small>Lo que toca ahora</small><b>${PLAZO[toca.estado]} ${fechaMilitar(toca.limite)} · ${cuando(toca.dias)}</b><p>${esc(toca.que)}</p></div>` : ''}
      ${luego.length ? `<section><h3>Después</h3>${luego.map((t) => `<div class="tarea-linea"><b>${PLAZO[t.estado]} ${fechaMilitar(t.limite)}</b><span>${esc(t.que)} <small class="ayuda">${cuando(t.dias)} · ${esc(t.regla)}</small></span></div>`).join('')}</section>` : ''}
      <section><h3>Próximas diligencias</h3>${f.proximas.length ? f.proximas.map((p) => `<div class="tarea-linea"><b>${p.fecha ? fechaMilitar(p.fecha) : 'Sin fecha'}</b><span>${esc(p.fecha ? p.resto || p.texto : p.texto)} <small class="ayuda">${!p.fecha ? '' : p.fecha < h ? 'fecha ya pasada · ' : cuando(Plazos.diasHabiles(h, p.fecha)) + ' · '}${esc(p.tipo)}</small></span></div>`).join('') : '<p class="ayuda">No hay próximas diligencias anotadas.</p>'}</section>
      <section><h3>Datos</h3><dl class="datos-lista">
        ${d('Vence la prórroga', venceTxt)}${d('Prórrogas', f.prorrogas)}${d('Lleva abierta', diasAbierta(f, h) != null ? duracion(diasAbierta(f, h)) + ' (' + plural(diasAbierta(f, h), 'día') + ')' : '')}${d('Inicio', f.inicio ? fechaMilitar(f.inicio) + (f.inicioSinAnio ? ' (sin año)' : '') : f.inicioTexto)}
        ${d('Tipo', f.tipo)}${d('Estado', f.estado)}${d('Secretario', f.secretario)}${d('En qué va con la CSE', cse)}${d('CS DIVEDUC', f.csDiveduc)}${d('CSE', f.cse)}${d('Dictamen', f.dictamen)}
      </dl></section>
      <section><h3>Resumen del hecho</h3>${f.resumen.split('\n').map((p) => `<p>${esc(p)}</p>`).join('')}</section>
      <section><h3>Últimas diligencias</h3>${tiempo(ultimas, 'ultimas')}</section>
      ${f.notas ? `<section><h3>Notas</h3><p>${esc(f.notas)}</p></section>` : ''}
      ${av.length ? `<div class="avisos-ficha"><b>⚠️ Para revisar en la planilla</b><ul>${av.map((a) => `<li>${esc(a.texto)}</li>`).join('')}</ul></div>` : ''}`;
    }
    return `
      <span class="estado-ficha ${s}">${SEMAFORO[s].punto} ${esc(SEMAFORO[s].texto)}</span>
      <h2>${esc(f.titulo)}</h2>
      <p class="ayuda">${numero(f)}${cse ? ` · CSE: <b>${esc(cse)}</b>` : ''}</p>
      <div class="datos-ficha">
        ${dato('Unidad', f.unidad)}${dato('Tipo de ISA', f.tipo)}${dato('Estado', f.estado)}
        ${dato('Fecha de inicio', f.inicio ? fechaMilitar(f.inicio) + (f.inicioSinAnio ? ' (sin año)' : '') : f.inicioTexto)}
        ${dato('Fiscal', f.fiscal)}${dato('Secretario', f.secretario)}
        ${dato('Prórrogas', f.prorrogas)}${dato('Vence la prórroga', venceTxt)}${dato('Lleva abierta', diasAbierta(f, h) != null ? duracion(diasAbierta(f, h)) + ' (' + plural(diasAbierta(f, h), 'día') + ')' : '')}
      </div>
      <div class="casillas">${casilla('CS DIVEDUC', f.csDiveduc)}${casilla('CSE', f.cse)}${casilla('Dictamen', f.dictamen)}</div>
      ${proximasDestacadas(f, h)}
      ${tareas.length ? `<div class="plazos-ficha"><h3>📅 Plazos</h3>${tareas.map((t) => `<div class="tarea-linea ${t.estado}">${PLAZO[t.estado]} <b>${fechaMilitar(t.limite)}</b> <small>(${cuando(t.dias)})</small> — ${esc(t.que)} <small class="ayuda">· ${esc(t.regla)}</small></div>`).join('')}</div>` : ''}
      <div class="seccion-ficha">
        <h3>📝 Resumen del hecho</h3>${f.resumen.split('\n').map((p) => `<p>${esc(p)}</p>`).join('') || '<p class="ayuda">—</p>'}
        <h3>✅ Últimas diligencias${enExpo && f.ultimas.length > 4 ? ' (las 4 más recientes)' : ''}</h3>${tiempo(ultimas, 'ultimas')}
        ${f.notas ? `<h3>🗒 Notas</h3><p>${esc(f.notas)}</p>` : ''}
      </div>
      ${modo === 'ficha' && av.length ? `<div class="avisos-ficha"><b>⚠️ Para revisar</b><ul>${av.map((a) => `<li>${esc(a.texto)}</li>`).join('')}</ul></div>` : ''}`;
  }
  function abrirFicha(id) {
    const f = estado.datos.fichas.find((x) => x.id === id);
    if (!f) return;
    $('fichaContenido').innerHTML = contenidoFicha(f, 'ficha');
    $('ficha').showModal();
    $('ficha').scrollTop = 0;
    prepararFoto(f);
  }

  // ---------- Enviar la ficha como foto (WhatsApp, correo…) ----------
  // La imagen se arma apenas se abre la ficha: así, al tocar el botón, el teléfono deja compartirla de inmediato.
  const foto = { id: null, archivo: null, listo: null };
  function prepararFoto(f) {
    const boton = $('enviarFoto');
    foto.id = f.id; foto.archivo = null;
    boton.disabled = true; boton.textContent = '📷 Preparando foto…';
    if (typeof html2canvas === 'undefined') { boton.hidden = true; return; }
    const caja = document.createElement('div');
    caja.className = 'foto-ficha';
    caja.innerHTML = `<div class="foto-encabezado">📁 ISA ESCINF · al ${fechaMilitar(hoy())}</div>` + contenidoFicha(f, 'foto');
    document.body.appendChild(caja);
    const id = f.id;
    foto.listo = html2canvas(caja, { scale: 2, backgroundColor: '#ffffff', logging: false })
      .then((lienzo) => new Promise((ok) => lienzo.toBlob(ok, 'image/png')))
      .then((blob) => {
        if (foto.id !== id) return;
        const nombre = 'ISA ' + f.titulo.replace(/[\\/:*?"<>|.]+/g, ' ').replace(/\s+/g, ' ').trim() + '.png';
        foto.archivo = new File([blob], nombre, { type: 'image/png' });
        boton.disabled = false; boton.textContent = '📷 Enviar como foto';
      })
      .catch(() => { boton.textContent = '📷 No se pudo armar la foto'; })
      .finally(() => caja.remove());
  }
  const enviarFoto = () => compartirArchivo(foto.archivo, 'La foto');
  // Compartir una imagen: menú «Compartir» del teléfono o de Safari (WhatsApp); si no se puede, copiarla y descargarla
  async function compartirArchivo(a, queEs) {
    if (!a) return;
    // Teléfono (y Safari del Mac): menú «Compartir» → WhatsApp
    if (navigator.canShare && navigator.canShare({ files: [a] })) {
      try { await navigator.share({ files: [a], title: a.name }); return; } catch (e) { if (e.name === 'AbortError') return; }
    }
    // Si no se puede compartir: copiar (para pegar en WhatsApp con ⌘V) y descargar
    let copiada = false;
    try { await navigator.clipboard.write([new ClipboardItem({ 'image/png': a })]); copiada = true; } catch (e) { /* sin permiso */ }
    const url = URL.createObjectURL(a), enlace = document.createElement('a');
    enlace.href = url; enlace.download = a.name; document.body.appendChild(enlace); enlace.click(); enlace.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    alert((copiada ? `${queEs} quedó copiada: en WhatsApp pégela con ⌘V (o Ctrl+V).\n\n` : '') + `También se guardó «${a.name}» en Descargas, para adjuntarla.`);
  }
  function guardarArchivo(a) {
    if (!a) return;
    const url = URL.createObjectURL(a), enlace = document.createElement('a');
    enlace.href = url; enlace.download = a.name; document.body.appendChild(enlace); enlace.click(); enlace.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  // ---------- Infografía para mensaje (WhatsApp) ----------
  const GRADO = /^(CBO|CB1|CB2|SG1|SG2|SOF|SLD|CAB|ALF|SBTE|TTE|CAP|MAY|TCL|CRL|ECP|PAC|EC)$/;
  const mayuscula = (w) => w.charAt(0) + w.slice(1).toLowerCase();
  const fechaCorta = (iso) => fechaMilitar(iso).slice(0, 5);
  const recortar = (t, n) => (t.length > n ? t.slice(0, n - 1).trim() + '…' : t);
  // «SOF. PABLO AGUILERA MIRANDA» → nombre «SOF. P. Aguilera M.» y apellido «Aguilera»
  function nombreDe(f, sinNombres) {
    if (sinNombres) return { nombre: 'ISA N.° ' + f.lamina, apellido: 'N.° ' + f.lamina };
    const p = f.titulo.split(/\s+/);
    if (!GRADO.test(normal(p[0]).replace(/[.°º]/g, ''))) {
      const t = mayuscula(f.titulo.replace(/^ISA\s+/i, ''));
      return { nombre: t, apellido: t };
    }
    const r = p.slice(1);
    if (r.length < 3) return { nombre: p[0] + ' ' + r.map(mayuscula).join(' '), apellido: mayuscula(r[r.length - 1] || '') };
    const ap = r[r.length - 2];
    return { nombre: `${p[0]} ${r.slice(0, -2).map((n) => n[0] + '.').join(' ')} ${mayuscula(ap)} ${r[r.length - 1][0]}.`, apellido: mayuscula(ap) };
  }
  // «TTE. E. PEREZ B.» → «TTE. E. Perez B.»
  const fiscalCorto = (t) => String(t || '—').split(/\s+/).map((w) => (/^[A-ZÁÉÍÓÚÑ]{3,}$/.test(w) && !GRADO.test(normal(w)) ? mayuscula(w) : w)).join(' ');

  function infografiaHtml(fiscal, sinNombres) {
    const h = hoy(), todas = estado.datos.fichas;
    const fichas = fiscal ? todas.filter((f) => f.fiscalClave === fiscal) : todas;
    const abiertas = fichas.filter((f) => f.estadoGrupo !== 'Cerrada');
    const cuenta = (s) => abiertas.filter((f) => semaforo(f, h) === s).length;
    const nombreFiscal = fiscal ? fiscalCorto((fiscales().find((g) => g.clave === fiscal) || {}).nombre) : '';
    const linea = (f, conFiscal) => `<div class="ig-fila"><b>${fechaCorta(f.vence)}</b> · ${esc(nombreDe(f, sinNombres).nombre)}${conFiscal ? ` · <span class="ig-suave">${esc(fiscalCorto(f.fiscal))}</span>` : ''}</div>`;
    const lista = (titulo, clase, fs) => fs.length ? `<div class="ig-seccion ${clase}"><h3>${titulo}</h3>${fs.sort((a, b) => a.vence.localeCompare(b.vence)).map((f) => linea(f, !fiscal)).join('')}</div>` : '';
    const partes = [['vencida', '#e24b4a'], ['por_vencer', '#ef9f27'], ['al_dia', '#639922'], ['revision', '#378add'], ['sin_fecha', '#b4b2a9']]
      .map(([s, color]) => [s, color, cuenta(s)]).filter((x) => x[2]);
    const total = Math.max(1, abiertas.length);

    // Qué tiene que hacer cada fiscal (atrasados primero)
    const grupos = agendaDe(fiscal, 'urgente').map((g) => ({ ...g, atr: g.tareas.some((t) => t.estado === 'atrasado') }))
      .sort((a, b) => b.atr - a.atr || a.tareas[0].limite.localeCompare(b.tareas[0].limite));
    const maxGrupos = fiscal ? 1 : 5, maxTareas = fiscal ? 40 : 4;
    const tareaHtml = (t) => `<div class="ig-fila">${PLAZO[t.estado]} <b>${fechaCorta(t.limite)}</b> ${esc(nombreDe(t.f, sinNombres).apellido)} · ${esc(recortar(t.corto || t.que, 46))}</div>`;
    const tareas = grupos.length ? grupos.slice(0, maxGrupos).map((g) => `
      <div class="ig-fiscal${g.atr ? ' atrasado' : ''}">${fiscal ? '' : `<div class="ig-nombre">${esc(fiscalCorto(g.nombre))}</div>`}
        ${g.tareas.slice(0, maxTareas).map(tareaHtml).join('')}
        ${g.tareas.length > maxTareas ? `<div class="ig-suave">+ ${g.tareas.length - maxTareas} más</div>` : ''}
      </div>`).join('') + (grupos.length > maxGrupos ? `<div class="ig-suave">… y ${plural(grupos.length - maxGrupos, 'fiscal', 'fiscales')} más, cada uno con sus tareas</div>` : '')
      : '<div class="ig-fila">✅ Nada pendiente para los próximos 5 días hábiles.</div>';

    // Al final: tiempo abiertas (general) o la lista de sus ISA (por fiscal)
    let pie;
    const conDias = abiertas.filter((f) => diasAbierta(f, h) != null);
    if (fiscal) {
      pie = `<div class="ig-seccion"><h3>Sus ISA abiertas</h3>${abiertas.slice().sort(ordenVence).map((f) => `<div class="ig-fila">${SEMAFORO[semaforo(f, h)].punto} ${esc(nombreDe(f, sinNombres).nombre)} · ${semaforo(f, h) === 'revision' ? 'en revisión' : f.vence ? 'vence ' + fechaCorta(f.vence) : 'sin fecha'}${diasAbierta(f, h) != null ? ` · <span class="ig-suave">abierta ${duracion(diasAbierta(f, h))}</span>` : ''}</div>`).join('') || '<div class="ig-fila">No tiene ISA abiertas.</div>'}</div>`;
    } else {
      const prom = conDias.length ? Math.round(conDias.reduce((s, f) => s + diasAbierta(f, h), 0) / conDias.length) : null;
      const tramos = TRAMOS.map(([t, a, b]) => [t, conDias.filter((f) => diasAbierta(f, h) >= a && diasAbierta(f, h) < b).length]);
      const max = Math.max(1, ...tramos.map((x) => x[1]));
      pie = `<div class="ig-seccion"><h3>Tiempo que llevan abiertas${prom != null ? ' · promedio ' + duracion(prom) : ''}</h3>
        ${tramos.map(([t, n]) => `<div class="ig-tramo"><span>${t}</span><div class="ig-barrita"><div style="width:${(100 * n) / max}%"></div></div><b>${n}</b></div>`).join('')}</div>`;
    }
    return `
      <div class="ig-encabezado"><div class="ig-titulo">${fiscal ? 'Agenda de ISA · ' + esc(nombreFiscal) : 'Investigaciones sumarias ESCINF'}</div>
        <div class="ig-sub">Situación al ${fechaMilitar(h)} · plazos en días hábiles</div></div>
      <div class="ig-cifras">
        <div class="ig-cifra azul"><b>${abiertas.length}</b><span>abiertas</span></div>
        <div class="ig-cifra rojo"><b>${cuenta('vencida')}</b><span>vencida${cuenta('vencida') === 1 ? '' : 's'}</span></div>
        <div class="ig-cifra amarillo"><b>${cuenta('por_vencer')}</b><span>vencen en 5 días háb.</span></div>
      </div>
      <div class="ig-barra">${partes.map(([s, color, n]) => `<div style="width:${(100 * n) / total}%;background:${color}"></div>`).join('')}</div>
      <div class="ig-leyenda">${partes.map(([s, , n]) => `<span>${SEMAFORO[s].punto} ${n}${s === 'revision' ? ' en revisión' : s === 'sin_fecha' ? ' sin fecha' : ''}</span>`).join('')}</div>
      ${lista(cuenta('vencida') === 1 ? 'Vencida' : 'Vencidas', 'rojo', abiertas.filter((f) => semaforo(f, h) === 'vencida'))}
      ${lista('Vencen esta semana', 'amarillo', abiertas.filter((f) => semaforo(f, h) === 'por_vencer'))}
      <div class="ig-seccion"><h3>${fiscal ? 'Qué tiene que hacer' : 'Qué tiene que hacer cada fiscal'}</h3>
        <div class="ig-suave ig-nota">Hasta el ${fechaMilitar(Plazos.sumarHabiles(h, Plazos.REGLAS.semana))} (5 días hábiles) · 🔴 atrasado · 🟡 esta semana</div>
        ${tareas}</div>
      ${pie}
      <div class="ig-pie">ISA ESCINF · documento de trabajo del S-1</div>`;
  }

  const info = { archivo: null, turno: 0, url: null };
  function generarInfografia() {
    const fiscal = $('infoPara').value, sinNombres = $('infoSinNombres').checked, turno = ++info.turno;
    info.archivo = null;
    $('infoEnviar').disabled = true; $('infoGuardar').disabled = true;
    $('infoEstado').textContent = '🖼 Armando la infografía…';
    if (typeof html2canvas === 'undefined') { $('infoEstado').textContent = 'No se pudo cargar la herramienta de imágenes.'; return; }
    const caja = document.createElement('div');
    caja.className = 'infografia';
    caja.innerHTML = infografiaHtml(fiscal, sinNombres);
    document.body.appendChild(caja);
    html2canvas(caja, { scale: 2, backgroundColor: '#ffffff', logging: false })
      .then((lienzo) => new Promise((ok) => lienzo.toBlob(ok, 'image/png')))
      .then((blob) => {
        if (turno !== info.turno) return;
        const quien = fiscal ? ' - ' + fiscalCorto((fiscales().find((g) => g.clave === fiscal) || {}).nombre).replace(/[\\/:*?"<>|.]+/g, ' ').replace(/\s+/g, ' ').trim() : '';
        info.archivo = new File([blob], `ISA ESCINF ${fechaMilitar(hoy())}${quien}.png`, { type: 'image/png' });
        if (info.url) URL.revokeObjectURL(info.url);
        info.url = URL.createObjectURL(blob);
        $('infoImagen').src = info.url;
        $('infoEnviar').disabled = false; $('infoGuardar').disabled = false;
        $('infoEstado').textContent = '';
      })
      .catch(() => { $('infoEstado').textContent = 'No se pudo armar la infografía.'; })
      .finally(() => caja.remove());
  }
  function abrirInfografia() {
    const sel = $('infoPara'), antes = sel.value;
    sel.innerHTML = '<option value="">General (para el mando)</option>' + fiscales().filter((g) => g.clave).map((g) => `<option value="${esc(g.clave)}">Para ${esc(fiscalCorto(g.nombre))}</option>`).join('');
    if ([...sel.options].some((o) => o.value === antes)) sel.value = antes;
    $('dlgInfografia').showModal();
    generarInfografia();
  }

  // ---------- Imprimir ----------
  function imprimirResumen() {
    const d = estado.datos, h = hoy();
    const orden = d.fichas.slice().sort(ordenVence);
    const por = (s) => d.fichas.filter((f) => semaforo(f, h) === s).length;
    const ultimaDe = (f) => f.ultimas.filter((u) => u.fecha).sort((a, b) => a.fecha.localeCompare(b.fecha)).pop() || f.ultimas[f.ultimas.length - 1];
    $('impresion').innerHTML = `
      <h1>Investigaciones sumarias ESCINF — resumen al ${fechaMilitar(h)}</h1>
      <p>${esc(d.archivo)} · ${d.fichas.length} ISA · ${por('vencida')} vencidas · ${por('por_vencer')} vencen en 5 días hábiles · ${por('al_dia')} al día · ${por('cerrada')} cerradas</p>
      <table><thead><tr><th></th><th>Afectado / ISA</th><th>Unidad</th><th>Tipo</th><th>Estado</th><th>Fiscal</th><th>Prór.</th><th>Vence</th><th>Abierta</th><th>Última diligencia</th><th>Próxima diligencia</th><th>Plazos atrasados</th></tr></thead>
      <tbody>${orden.map((f) => { const s = semaforo(f, h), u = ultimaDe(f); return `<tr><td>${SEMAFORO[s].punto}</td><td>${esc(f.titulo)}</td><td>${esc(f.unidad)}</td><td>${esc(f.tipoGrupo)}</td><td>${esc(f.estadoGrupo)}</td><td>${esc(f.fiscal)}</td><td>${f.prorrogas ?? ''}</td><td>${f.vence ? fechaMilitar(f.vence) : ''}</td><td>${diasAbierta(f, h) != null ? plural(diasAbierta(f, h), 'día') : ''}</td><td>${u ? (u.fecha ? fechaMilitar(u.fecha) + ' ' : '') + esc(u.resto || u.texto) : ''}</td><td>${esc(f.proximas.map((p) => p.texto).join('\n'))}</td><td>${esc(atrasos(f, h).map((t) => t.que).join('\n'))}</td></tr>`; }).join('')}</tbody></table>`;
    window.print();
  }
  function imprimirAgenda() {
    const h = hoy();
    const grupos = agendaDe($('agendaFiscal').value, $('agendaEstado').value === 'atrasado' ? 'atrasado' : 'urgente');
    if (!grupos.length) { alert('No hay plazos atrasados ni de esta semana para imprimir.'); return; }
    $('impresion').innerHTML = grupos.map((g) => `
      <div class="pagina">
        <h1>Agenda de ISA — ${esc(g.nombre)}</h1>
        <p>Al ${fechaMilitar(h)} · plazos atrasados y de los próximos 5 días hábiles · Reglas (en días hábiles): prórroga hasta 20; CSE cada 30 hasta que lo citen; demás gestiones cada 15.</p>
        <table><thead><tr><th>✔</th><th>Plazo</th><th>ISA</th><th>Qué hacer</th><th>Regla</th></tr></thead>
        <tbody>${g.tareas.map((t) => `<tr><td>☐</td><td>${PLAZO[t.estado]} ${fechaMilitar(t.limite)}<br>${cuando(t.dias)}</td><td>${esc(t.f.titulo)}</td><td>${esc(t.que)}</td><td>${esc(t.regla)}</td></tr>`).join('')}</tbody></table>
        <h2>Sus ISA</h2>
        <table><thead><tr><th></th><th>Afectado / ISA</th><th>Estado</th><th>Prórrogas</th><th>Vence</th><th>Abierta</th><th>CSE</th></tr></thead>
        <tbody>${g.fichas.slice().sort(ordenVence).map((f) => { const s = semaforo(f, h); return `<tr><td>${SEMAFORO[s].punto}</td><td>${esc(f.titulo)}</td><td>${esc(f.estadoGrupo)}</td><td>${f.prorrogas ?? ''}</td><td>${f.vence ? fechaMilitar(f.vence) : ''}</td><td>${diasAbierta(f, h) != null ? plural(diasAbierta(f, h), 'día') : ''}</td><td>${esc(Plazos.etapaCse(f, h).etapa)}</td></tr>`; }).join('')}</tbody></table>
      </div>`).join('');
    window.print();
  }

  // ---------- Pasar a Excel ----------
  function pasarExcel() {
    const bytes = ExcelIsa.escribir(ExcelIsa.armarLibro(estado.datos));
    const url = URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    const a = document.createElement('a');
    a.href = url;
    a.download = 'ISA ESCINF.xlsx';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    alert('Listo: se guardó «ISA ESCINF.xlsx» en Descargas.\n\nÁbralo, revise la columna «Revisar» de la hoja «Diligencias» y desde ahora cargue ese Excel.');
  }

  // ---------- Exponer ----------
  function laminasExpo() {
    const d = estado.datos, h = hoy();
    const por = (s) => d.fichas.filter((f) => semaforo(f, h) === s).length;
    const lams = [`<div class="portada"><h1>INVESTIGACIONES SUMARIAS</h1><p class="fecha-portada">${fechaMilitar(h)}</p>
      <div class="resumen">${[[d.fichas.length, 'ISA'], [d.fichas.filter((f) => f.estadoGrupo !== 'Cerrada').length, 'abiertas'], [por('vencida'), 'vencidas'], [por('por_vencer'), 'vencen en 5 días hábiles'], [d.fichas.filter((f) => atrasos(f, h).length).length, 'con plazos atrasados']]
        .map(([n, t]) => `<div class="cifra"><b>${n}</b><span>${t}</span></div>`).join('')}</div></div>`];
    lams.push('<h2>📈 Estadística de las ISA abiertas</h2>' + estadisticaHtml());
    for (const f of d.fichas.slice().sort((a, b) => a.lamina - b.lamina)) lams.push(contenidoFicha(f, 'expo'));
    for (const t of d.tablas) {
      lams.push(`<h2>${esc(t.titulo)}</h2><table><thead><tr>${t.titulos.map((c) => `<th>${esc(c)}</th>`).join('')}</tr></thead><tbody>${t.filas.map((fila) => `<tr>${t.titulos.map((c, i) => `<td>${esc(fila[i])}</td>`).join('')}</tr>`).join('')}</tbody></table>`);
    }
    return lams;
  }
  function verExpo() {
    const lams = laminasExpo();
    estado.expo = Math.max(0, Math.min(estado.expo, lams.length - 1));
    $('expoLamina').innerHTML = lams[estado.expo];
    $('expoLamina').scrollTop = 0;
    $('expoNumero').textContent = `${estado.expo + 1} / ${lams.length}`;
  }
  function exponer() {
    estado.expo = 0;
    $('expo').hidden = false;
    verExpo();
    const el = $('expo');
    if (el.requestFullscreen) el.requestFullscreen().catch(() => {});
    else if (el.webkitRequestFullscreen) el.webkitRequestFullscreen();
  }
  function salirExpo() {
    $('expo').hidden = true;
    if (document.fullscreenElement && document.exitFullscreen) document.exitFullscreen().catch(() => {});
    else if (document.webkitFullscreenElement && document.webkitExitFullscreen) document.webkitExitFullscreen();
  }
  const moverExpo = (n) => { estado.expo += n; verExpo(); };

  // ---------- Eventos ----------
  $('archivo').addEventListener('change', (e) => { cargarArchivo(e.target.files[0]); e.target.value = ''; });
  $('imprimir').addEventListener('click', imprimirResumen);
  $('imprimirAgenda').addEventListener('click', imprimirAgenda);
  $('imprimirEstadistica').addEventListener('click', imprimirEstadistica);
  $('enviarFoto').addEventListener('click', (e) => { e.preventDefault(); enviarFoto(); });
  $('pasarExcel').addEventListener('click', pasarExcel);
  $('exponer').addEventListener('click', exponer);
  $('btnInfografia').addEventListener('click', abrirInfografia);
  $('infoPara').addEventListener('input', generarInfografia);
  $('infoSinNombres').addEventListener('input', generarInfografia);
  $('infoEnviar').addEventListener('click', () => compartirArchivo(info.archivo, 'La infografía'));
  $('infoGuardar').addEventListener('click', () => guardarArchivo(info.archivo));
  $('dlgInfografia').addEventListener('click', (e) => { if (e.target === $('dlgInfografia')) $('dlgInfografia').close(); });
  $('expoSalir').addEventListener('click', salirExpo);
  $('expoAtras').addEventListener('click', () => moverExpo(-1));
  $('expoAdelante').addEventListener('click', () => moverExpo(1));
  document.addEventListener('keydown', (e) => {
    if ($('expo').hidden) return;
    if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'PageDown') { e.preventDefault(); moverExpo(1); }
    else if (e.key === 'ArrowLeft' || e.key === 'PageUp') { e.preventDefault(); moverExpo(-1); }
    else if (e.key === 'Escape') salirExpo();
  });
  // Al salir de pantalla completa con Esc del navegador, cerrar también la exposición
  ['fullscreenchange', 'webkitfullscreenchange'].forEach((ev) => document.addEventListener(ev, () => {
    if (!document.fullscreenElement && !document.webkitFullscreenElement) $('expo').hidden = true;
  }));
  $('olvidar').addEventListener('click', () => {
    if (!confirm('¿Borrar los datos guardados en este computador? La próxima vez habrá que cargar el archivo de nuevo.')) return;
    olvidar();
    location.reload();
  });
  // Menús desplegables de la barra: uno abierto a la vez; se cierran al elegir, al tocar fuera o con Esc
  const abrirMenu = (cual) => document.querySelectorAll('.desplegable').forEach((d) => {
    d.classList.toggle('abierto', d === cual);
    d.querySelector('[aria-expanded]').setAttribute('aria-expanded', d === cual);
  });
  document.addEventListener('click', (e) => {
    const boton = e.target.closest('[aria-expanded]'), d = boton && boton.closest('.desplegable');
    abrirMenu(d && !d.classList.contains('abierto') ? d : null);
  });
  document.addEventListener('keydown', (e) => {
    const abierto = e.key === 'Escape' && document.querySelector('.desplegable.abierto');
    if (abierto) { abrirMenu(null); abierto.querySelector('[aria-expanded]').focus(); }
  });
  $('verAgenda').addEventListener('click', () => cambiarVista('agenda'));
  $('menuAgenda').addEventListener('click', imprimirAgenda);
  $('menuEstadistica').addEventListener('click', imprimirEstadistica);
  $('pestanas').addEventListener('click', (e) => { const b = e.target.closest('button'); if (b) cambiarVista(b.dataset.vista); });
  ['busqueda', 'filtroEstado', 'filtroTipo', 'filtroFiscal', 'filtroSemaforo', 'orden'].forEach((id) => $(id).addEventListener('input', verLista));
  ['agendaFiscal', 'agendaEstado'].forEach((id) => $(id).addEventListener('input', verAgenda));
  $('busquedaJudicial').addEventListener('input', verJudiciales);

  document.addEventListener('click', (e) => {
    if (!$('expo').hidden) return;
    const isa = e.target.closest('[data-id]');
    if (isa) { abrirFicha(isa.dataset.id); return; }
    if (e.target.closest('#quitarExtra')) { estado.extra = null; verLista(); return; }
    const grupo = e.target.closest('[data-grupo]');
    if (grupo) { verGrupo(grupo.dataset.grupo, grupo.dataset.valor, !!grupo.dataset.abiertas); return; }
    const cifra = e.target.closest('.cifra');
    if (cifra && cifra.dataset.filtro != null) {
      estado.extra = null;
      $('busqueda').value = ''; $('filtroEstado').value = ''; $('filtroTipo').value = ''; $('filtroFiscal').value = '';
      $('filtroSemaforo').value = cifra.dataset.filtro;
      cambiarVista('buscar');
      return;
    }
    const fiscal = e.target.closest('[data-fiscal]');
    if (fiscal) {
      estado.extra = null;
      $('busqueda').value = ''; $('filtroEstado').value = ''; $('filtroTipo').value = ''; $('filtroSemaforo').value = '';
      $('filtroFiscal').value = fiscal.dataset.fiscal;
      cambiarVista('buscar');
    }
  });
  // Cerrar la ficha tocando fuera de ella
  $('ficha').addEventListener('click', (e) => { if (e.target === $('ficha')) $('ficha').close(); });

  // Arrastrar el archivo a la ventana
  const zona = $('zonaCarga');
  ['dragenter', 'dragover'].forEach((ev) => document.addEventListener(ev, (e) => { e.preventDefault(); zona.classList.add('encima'); }));
  ['dragleave', 'drop'].forEach((ev) => document.addEventListener(ev, (e) => { e.preventDefault(); zona.classList.remove('encima'); }));
  document.addEventListener('drop', (e) => { const a = e.dataTransfer && e.dataTransfer.files[0]; if (a) cargarArchivo(a); });

  // Al abrir: lo que quedó guardado (si el usuario pidió recordarlo)
  const guardado = recuperar();
  $('recordar').checked = !!guardado;
  if (guardado && guardado.fichas) {
    guardado.fichas.forEach((f) => Plazos.completar(f, +(guardado.fechaExpo || hoy()).slice(0, 4)));
    mostrarDatos(guardado);
  }

  // Instalable y sin internet (solo publicada; abierta con doble clic no hace falta)
  if ('serviceWorker' in navigator && location.protocol !== 'file:') navigator.serviceWorker.register('sw.js').catch(() => {});
})();
