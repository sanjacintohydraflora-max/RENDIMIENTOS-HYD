// Interfaz de la app: registro en campo, registros del día, ajustes y arranque.
(() => {
  const $ = id => document.getElementById(id);
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const hoyStr = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
  const ahoraStr = () => { const d = new Date(); return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`; };
  const fmt = (x, d = 0) => Number(x || 0).toLocaleString('es-CO', { maximumFractionDigits: d, minimumFractionDigits: d });
  const uid = () => (crypto.randomUUID ? crypto.randomUUID() : `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`);
  const numSort = (a, b) => parseFloat(String(a).replace(/[^\d.]/g, '')) - parseFloat(String(b).replace(/[^\d.]/g, '')) || String(a).localeCompare(String(b));

  const S = {
    empleados: [], empMap: {}, labores: [], camas: [], cfg: { ...Calc.CONFIG_BASE },
    sel: [], labor: null, camasSel: new Set(), lotesSel: new Set(), bloqueLotes: '', tramos: [], editId: null, cantManual: false, editOriginal: null, area: '', camasTodas: [], cadena: null, verAbiertos: false, diaPendiente: null,
  };

  function toast(msg, ms = 2600) {
    const t = $('toast');
    t.textContent = msg;
    t.classList.remove('hidden');
    clearTimeout(toast._t);
    toast._t = setTimeout(() => t.classList.add('hidden'), ms);
  }

  // ---------- Carga de catálogos ----------
  async function cargarJSON(url) {
    try { const r = await fetch(url, { cache: 'no-cache' }); return r.ok ? r.json() : null; } catch { return null; }
  }

  async function cargarCatalogos() {
    const guardada = await DB.getMeta('config', {});
    // Los días ordinarios llevan pausa de 10 min: los horarios guardados antes sin pausa pasan a 10 min y 8,23 h.
    if (guardada.pausaMin === 0 && !guardada.pausa10) {
      Object.assign(guardada, { pausaMin: 10, pausa10: true });
      if (guardada.jornada === 8.4) guardada.jornada = 8.23;
      if (guardada.jornadaSabado === 8.4) guardada.jornadaSabado = 8.23;
      await DB.setMeta('config', guardada);
    }
    S.cfg = { ...Calc.CONFIG_BASE, ...guardada };
    S.labores = await DB.getMeta('labores', []);
    // El catálogo anterior no tenía áreas: se cambia por el de todas las áreas.
    if (!S.labores.some(l => l.area)) {
      S.labores = (await cargarJSON('data/labores.json')) || [];
      if (S.labores.length) await DB.setMeta('labores', S.labores);
    }
    S.camasTodas = await DB.getMeta('camas', []);
    if (!S.camasTodas.length) {
      const c = await cargarJSON('data/camas.json');
      S.camasTodas = c?.camas || [];
      if (S.camasTodas.length) await DB.setMeta('camas', S.camasTodas);
    }
    filtrarCamas();
    S.empleados = await DB.getMeta('empleados', []);
    if (!S.empleados.length) {
      // Solo existe en copias de prueba; en producción la lista llega del servidor o del Excel.
      const e = await cargarJSON('local/empleados.json');
      if (e?.length) { S.empleados = e; await DB.setMeta('empleados', e); }
    }
    // Una hoja con la columna de lugar renombrada devolvía el texto "undefined".
    S.empleados.forEach(e => { if (e.lugar === 'undefined') e.lugar = ''; });
    S.empMap = Object.fromEntries(S.empleados.map(e => [String(e.cedula), e]));
    llenarBloques();
  }

  // ---------- Área ----------
  // Cada cultivo usa su plano; poscosecha, tintas y comercializadora no llevan bloque ni lote.
  function filtrarCamas() {
    const sede = Calc.areaInfo(S.area).sede;
    S.camas = sede ? S.camasTodas.filter(c => Calc.sedeCama(c) === sede) : [];
  }
  const areaReg = r => Calc.AREA_ANTES[r.area] || r.area || Calc.AREA_BASE;
  const delArea = r => areaReg(r) === S.area;
  // Horario del área elegida y de un registro (cada área tiene el suyo).
  const cfgA = () => Calc.cfgDe(S.cfg, S.area);
  const cfgReg = r => Calc.cfgDe(S.cfg, areaReg(r));
  // Sin plano (Manzanares) las labores en plantas se registran solo por tiempo.
  const ajustarLabor = l => (!Calc.tienePlano(S.area) && Calc.tipoMedida(l.medida) === 'plantas' ? { ...l, medida: 'Tiempo' } : l);
  const laboresDelArea = () => S.labores.filter(l => Calc.laborEnArea(l, S.area)).map(ajustarLabor);
  const laborDelArea = nombre => laboresDelArea().find(l => l.nombre === nombre);
  // Entrada y salida del área para una fecha (o las del lunes si ese día no hay horario).
  const horarioFecha = f => (f && Calc.horarioDia(cfgA(), f)) || cfgA().dias?.[1] || ['06:15', '15:30'];

  const titulo = t => t.toLowerCase().replace(/(^|\s)\S/g, x => x.toUpperCase());
  function pintarInicio() {
    $('areasLista').innerHTML = Calc.AREAS.map(a => {
      const resto = a.id.slice(a.grupo.length).trim();
      return `<button type="button" class="area-btn${a.id === S.area ? ' on' : ''}" data-area="${a.id}">
      <b>${esc(titulo(a.grupo))}</b>${resto ? `<small>${esc(titulo(resto))}</small>` : ''}</button>`;
    }).join('');
  }

  async function elegirArea(area) {
    S.area = area;
    await DB.setMeta('area', area);
    const lider = $('liderInicio').value.trim();
    if (lider) { $('lider').value = lider; await DB.setMeta('lider', lider); }
    S.cadena = null;
    filtrarCamas();
    $('bloque').value = ''; llenarBloques();
    $('areaActual').textContent = area;
    $('zonaCultivo').classList.toggle('hidden', !Calc.tienePlano(area));
    pintarMinutosDescuento();
    limpiarFormulario(false);
    mostrar('registrar');
  }

  // ---------- Autocompletado ----------
  function marcar(texto, q) {
    let out = esc(texto);
    Calc.norm(q).split(/\s+/).filter(Boolean).forEach(t => {
      const n = Calc.norm(texto);
      const i = n.indexOf(t);
      if (i >= 0) {
        const orig = texto.slice(i, i + t.length);
        out = out.replace(esc(orig), `<mark>${esc(orig)}</mark>`);
      }
    });
    return out;
  }

  function autocompletar(input, box, buscarFn, pintarFn, elegirFn) {
    let items = [], hl = 0;
    const pintar = () => {
      if (!items.length) { box.classList.add('hidden'); box.innerHTML = ''; return; }
      box.innerHTML = items.map((it, i) => `<button type="button" data-i="${i}" class="${i === hl ? 'hl' : ''}">${pintarFn(it, input.value)}</button>`).join('');
      box.classList.remove('hidden');
    };
    const actualizar = () => { items = buscarFn(input.value); hl = 0; pintar(); };
    input.addEventListener('input', actualizar);
    input.addEventListener('focus', actualizar);
    input.addEventListener('keydown', ev => {
      if (box.classList.contains('hidden')) return;
      if (ev.key === 'ArrowDown') { hl = Math.min(items.length - 1, hl + 1); pintar(); ev.preventDefault(); }
      else if (ev.key === 'ArrowUp') { hl = Math.max(0, hl - 1); pintar(); ev.preventDefault(); }
      else if (ev.key === 'Enter') { if (items[hl]) { elegirFn(items[hl]); items = []; pintar(); } ev.preventDefault(); }
      else if (ev.key === 'Escape') { items = []; pintar(); }
    });
    // pointerdown para elegir antes de que el input pierda el foco
    box.addEventListener('pointerdown', ev => {
      const b = ev.target.closest('button[data-i]');
      if (!b) return;
      ev.preventDefault();
      elegirFn(items[+b.dataset.i]);
      items = []; pintar();
    });
    input.addEventListener('blur', () => setTimeout(() => { items = []; pintar(); }, 150));
  }

  function buscarEmpleados(q) {
    const activos = S.empleados.filter(e => Calc.norm(e.estado) !== 'RETIRADO' && !S.sel.includes(String(e.cedula)));
    if (!Calc.norm(q)) return [];
    const res = Calc.buscar(activos, q, 'nombre', ['cedula']);
    // Primero las personas del área que se está registrando (el texto del área de la base se parece al del área de la app).
    const claves = Calc.norm(S.area).split(/\s+/).map(w => w.slice(0, 4));
    const campo = e => { const a = Calc.norm(e.area); return a && claves.every(k => a.includes(k)) ? 0 : /CULTIVO|MIPE PRODUCCION/.test(a) && Calc.esCultivo(S.area) ? 1 : 2; };
    return res.sort((a, b) => campo(a) - campo(b) || a.nombre.localeCompare(b.nombre)).slice(0, 8);
  }

  function buscarLabores(q) {
    const lista = laboresDelArea();
    if (!Calc.norm(q)) return lista;
    return Calc.buscar(lista, q, 'nombre');
  }

  function badgeMedida(medida) {
    const t = Calc.tipoMedida(medida);
    const cls = t === 'plantas' ? 'plantas' : t === 'tallos' || t === 'unidades' ? 'tallos' : Calc.esGrupalPorMedida(medida) ? 'gr' : '';
    return `<span class="badge ${cls}">${esc(medida)}</span>`;
  }

  // ---------- Formulario ----------
  function marcarSinElegir(id, errId, revisar) {
    const mal = revisar && !!$(id).value.trim();
    $(id).classList.toggle('invalido', mal);
    $(errId).classList.toggle('hidden', !mal);
  }

  function elegirLabor(l) {
    S.labor = l;
    $('laborInput').value = l.nombre;
    marcarSinElegir('laborInput', 'laborErr', false);
    actualizarLabor();
  }

  function actualizarLabor() {
    const l = S.labor;
    const tipo = l ? Calc.tipoMedida(l.medida) : 'tiempo';
    $('laborInfo').innerHTML = l
      ? `${badgeMedida(l.medida)} ${tipo === 'plantas' ? 'Requiere bloque, lote, camas y plantas.' : tipo === 'tallos' ? 'Requiere número de tallos.' : tipo === 'unidades' ? 'Requiere número de unidades.' : soloBloqueLote() ? 'Se mide en tiempo; requiere bloque y lote.' : Calc.tienePlano(S.area) ? 'Se mide en tiempo; camas opcionales.' : 'Se mide en tiempo.'}${Calc.esGrupalPorMedida(l.medida) ? ' Labor grupal: agrega a todos los participantes.' : ''}`
      : '';
    const reqPl = tipo === 'plantas';
    const soloBL = soloBloqueLote();
    ['bloqueLbl', 'loteLbl', 'camasLbl'].forEach(id => $(id).classList.toggle('req', reqPl || (soloBL && id !== 'camasLbl')));
    $('camasZona').classList.toggle('hidden', soloBL);
    // Si la labor deja de ser de varios lotes, lo marcado se conserva en la lista.
    if (!soloBL && S.lotesSel.size) { guardarLotesDelBloque(); pintarTramos(); }
    if (soloBL && $('bloque').value && S.bloqueLotes !== $('bloque').value) {
      const l = $('lote').value;
      tomarBloque($('bloque').value);
      if (l) S.lotesSel.add(l);
    }
    pintarLotesGrid(); pintarTramos();
    if (soloBL && S.camasSel.size) { S.camasSel = new Set(); pintarCamas(); }
    // Con la calculadora no se abre el teclado del celular: tocar la casilla abre la calculadora.
    const calc = usaCalculadora();
    $('cantidad').readOnly = calc;
    $('cantidad').setAttribute('inputmode', calc ? 'none' : 'numeric');
    $('cantidad').placeholder = calc ? 'Toca para calcular' : '';
    $('cantField').classList.toggle('hidden', tipo === 'tiempo');
    $('cantLbl').textContent = { tallos: 'Tallos', unidades: 'Unidades' }[tipo] || 'Plantas';
    $('cantLbl').classList.toggle('req', tipo !== 'tiempo');
    if (tipo === 'plantas' && !S.cantManual) autoPlantas();
    // Vacaciones, incapacidades y ausencias por días: rango de fechas y jornada completa.
    const porDias = !!l && Calc.esPorDias(l.nombre) && !S.editId;
    $('rangoField').classList.toggle('hidden', !porDias);
    if (porDias) {
      [$('hInicio').value, $('hFin').value] = horarioFecha($('fecha').value);
      aplicarDescuentosAuto();
      pintarRango();
    } else $('fechaHasta').value = '';
    actualizarCantHint();
    recalcular();
  }

  function diasRango() {
    const desde = $('fecha').value, hasta = $('fechaHasta').value;
    if (!desde || !hasta || hasta <= desde) return [desde].filter(d => d && !Calc.motivoExtra(d));
    return Calc.diasDelRango(desde, hasta, false);
  }

  function pintarRango() {
    const dias = diasRango();
    $('rangoHint').textContent = $('fechaHasta').value && $('fechaHasta').value > $('fecha').value
      ? `Se crearán ${dias.length} registros, uno por día hábil (lunes a viernes, sin festivos), con el horario de cada día del área.`
      : 'Para varios días, pon el último día. Si es un solo día, déjalo vacío.';
  }

  function pintarChips() {
    pintarCadena(); pintarAbiertos();
    $('empChips').innerHTML = S.sel.map(c => {
      const e = S.empMap[c];
      return `<span class="chip">${esc(e ? e.nombre : c)}<button type="button" data-quitar="${esc(c)}" aria-label="Quitar">×</button></span>`;
    }).join('');
    $('empHint').textContent = S.sel.length > 1
      ? `Labor grupal: ${S.sel.length} personas. La cantidad se reparte en partes iguales.`
      : '';
    recalcular();
  }

  function elegirEmpleado(e) {
    const c = String(e.cedula);
    if (!S.sel.includes(c)) S.sel.push(c);
    $('empInput').value = ''; marcarSinElegir('empInput', 'empErr', false);
    pintarChips();
    $('empInput').focus();
  }

  function llenarBloques() {
    const bloques = [...new Set(S.camas.map(c => c[0]))].sort(numSort);
    const cur = $('bloque').value;
    $('bloque').innerHTML = '<option value="">—</option>' + bloques.map(b => `<option>${esc(b)}</option>`).join('');
    if (bloques.includes(cur)) $('bloque').value = cur;
  }

  function llenarLotes() {
    const b = $('bloque').value;
    const lotes = [...new Set(S.camas.filter(c => c[0] === b).map(c => c[1]))].sort(numSort);
    $('lote').innerHTML = '<option value="">—</option>' + lotes.map(l => `<option value="${esc(l)}">Lote ${esc(l)}</option>`).join('');
  }

  const camasDelLote = () => S.camas.filter(c => c[0] === $('bloque').value && c[1] === $('lote').value).sort((a, b) => a[2] - b[2]);

  function pintarCamas() {
    const lista = camasDelLote();
    const grid = $('camasGrid');
    if (!lista.length) {
      grid.innerHTML = '';
      $('camasHint').textContent = $('bloque').value ? 'Elige el lote para ver sus camas.' : 'Elige bloque y lote para ver las camas.';
      return;
    }
    grid.innerHTML = lista.map(c => `<button type="button" class="cama ${S.camasSel.has(c[2]) ? 'on' : ''}" data-cama="${c[2]}" title="${esc(c[4])}">${c[2]}<small>${fmt(c[3])}</small></button>`).join('');
    const total = lista.reduce((s, c) => s + c[3], 0);
    const variedades = [...new Set(lista.map(c => c[4]))].join(', ');
    $('camasHint').textContent = `${lista.length} camas, ${fmt(total)} plantas (${variedades}). Toca las camas realizadas; el número pequeño son las plantas.`;
  }

  function camasCambiaron(desdeTexto = false) {
    if (!desdeTexto) $('camasText').value = Calc.formatCamas([...S.camasSel]);
    document.querySelectorAll('#camasGrid .cama').forEach(b => b.classList.toggle('on', S.camasSel.has(+b.dataset.cama)));
    if (S.labor && Calc.tipoMedida(S.labor.medida) === 'plantas' && !S.cantManual) autoPlantas();
    actualizarCantHint();
    recalcular();
  }

  // Cortar flor (tallos), fumigar y herbicida piden bloque y lote, sin camas. En ellas se elige un bloque
  // y después uno o varios de sus lotes a la vez; al pasar a otro bloque, los lotes elegidos quedan en la lista.
  const soloBloqueLote = () => !!S.labor && Calc.tienePlano(S.area)
    && (Calc.tipoMedida(S.labor.medida) === 'tallos' || /FUMIG|HERBIC|HERVIC/.test(Calc.norm(S.labor.nombre)));

  const lotesActuales = () => (S.bloqueLotes ? [...S.lotesSel].sort(numSort).map(l => ({ bloque: S.bloqueLotes, lote: l, camas: [], plantas: 0 })) : []);

  // Pasa los lotes marcados del bloque actual a la lista del registro.
  function guardarLotesDelBloque() {
    const nuevos = lotesActuales().filter(t => !S.tramos.some(x => x.bloque === t.bloque && x.lote === t.lote));
    S.tramos.push(...nuevos);
    S.lotesSel = new Set(); S.bloqueLotes = '';
  }

  // Al elegir un bloque, los lotes que ya tenía en la lista vuelven a quedar marcados para poder cambiarlos.
  function tomarBloque(b) {
    S.bloqueLotes = b;
    S.lotesSel = new Set(S.tramos.filter(t => t.bloque === b).map(t => t.lote));
    S.tramos = S.tramos.filter(t => t.bloque !== b);
  }

  function pintarLotesGrid() {
    const soloBL = soloBloqueLote();
    $('loteField').classList.toggle('hidden', soloBL);
    $('lotesField').classList.toggle('hidden', !soloBL);
    if (!soloBL) return;
    const b = $('bloque').value;
    const lotes = b ? [...new Set(S.camas.filter(c => c[0] === b).map(c => c[1]))].sort(numSort) : [];
    $('lotesGrid').innerHTML = lotes.map(l => `<button type="button" class="cama lote-btn ${S.lotesSel.has(l) ? 'on' : ''}" data-lote="${esc(l)}">${esc(l)}</button>`).join('');
    $('lotesHint').textContent = !b ? 'Elige primero el bloque.'
      : S.lotesSel.size ? `${S.lotesSel.size} lote${S.lotesSel.size > 1 ? 's' : ''} de ${b}. Para seguir con otro bloque, elígelo arriba.`
        : `Toca uno o varios lotes de ${b}.`;
  }
  // Tallos y unidades se digitan con la calculadora.
  const usaCalculadora = () => !!S.labor && ['tallos', 'unidades'].includes(Calc.tipoMedida(S.labor.medida));

  function tramoActual() {
    const bloque = $('bloque').value, lote = $('lote').value;
    if (!bloque || !lote) return null;
    const lista = camasDelLote();
    const camas = [...S.camasSel].sort((a, b) => a - b);
    const plantas = lista.filter(c => S.camasSel.has(c[2])).reduce((s, c) => s + c[3], 0);
    return { bloque, lote, camas, plantas, faltan: camas.filter(n => !lista.some(c => c[2] === n)) };
  }

  function tramosFormulario() {
    if (soloBloqueLote()) return [...S.tramos, ...lotesActuales()];
    const t = tramoActual();
    const extra = t && (t.camas.length || soloBloqueLote() || !S.tramos.length) ? [{ bloque: t.bloque, lote: t.lote, camas: t.camas, plantas: t.plantas }] : [];
    return [...S.tramos, ...extra];
  }

  function plantasPlano() {
    const t = tramoActual();
    const todos = [...S.tramos, ...(t ? [t] : [])];
    return {
      total: todos.reduce((s, x) => s + (Number(x.plantas) || 0), 0),
      n: todos.reduce((s, x) => s + x.camas.length, 0),
      faltan: t ? t.faltan : [],
    };
  }

  function pintarTramos() {
    $('tramosBox').classList.toggle('hidden', !S.tramos.length);
    // En labores de varios lotes se muestra un chip por bloque con todos sus lotes.
    if (soloBloqueLote() && S.tramos.every(t => !t.camas.length)) {
      const bloques = [...new Set(S.tramos.map(t => t.bloque))].sort(numSort);
      $('tramosChips').innerHTML = bloques.map(bq => {
        const i = S.tramos.findIndex(t => t.bloque === bq);
        const lotes = S.tramos.filter(t => t.bloque === bq).map(t => t.lote).sort(numSort);
        return `<span class="chip"><button type="button" data-tramo="${i}" style="font-size:14px;padding:0;color:var(--text)">${esc(bq)} · Lote${lotes.length > 1 ? 's' : ''} ${esc(lotes.join(', '))}</button><button type="button" data-quitar-bloque="${esc(bq)}" aria-label="Quitar">×</button></span>`;
      }).join('');
    } else $('tramosChips').innerHTML = S.tramos.map((t, i) => `<span class="chip"><button type="button" data-tramo="${i}" style="font-size:14px;padding:0;color:var(--text)">${esc(t.bloque)} · Lote ${esc(t.lote)}${t.camas.length ? ` · camas ${esc(Calc.formatCamas(t.camas))}` : ''}${t.plantas ? ` · ${fmt(t.plantas)} pl.` : ''}</button><button type="button" data-quitar-tramo="${i}" aria-label="Quitar">×</button></span>`).join('');
    $('tramoAdd').textContent = soloBloqueLote() ? '+ Añadir estos lotes y elegir otro bloque'
      : S.tramos.length ? '+ Añadir este bloque y seguir con otro' : '+ Añadir otro bloque o lote';
  }

  function anadirTramo() {
    if (soloBloqueLote()) {
      if (!S.lotesSel.size) { toast('Elige el bloque y uno o varios lotes.'); return false; }
      guardarLotesDelBloque();
      $('bloque').value = '';
      pintarTramos(); pintarLotesGrid(); recalcular();
      return true;
    }
    const t = tramoActual();
    if (!t || (!t.camas.length && !soloBloqueLote())) { toast(soloBloqueLote() ? 'Elige bloque y lote antes de añadir.' : 'Elige bloque, lote y camas antes de añadir.'); return false; }
    S.tramos.push({ bloque: t.bloque, lote: t.lote, camas: t.camas, plantas: t.plantas });
    S.camasSel = new Set();
    $('lote').value = '';
    pintarTramos(); pintarCamas(); camasCambiaron();
    return true;
  }

  function editarTramo(i) {
    if (soloBloqueLote()) {
      const b = S.tramos[i].bloque;
      guardarLotesDelBloque();
      $('bloque').value = b; tomarBloque(b);
      pintarTramos(); pintarLotesGrid(); recalcular();
      return;
    }
    const actual = tramoActual();
    if (actual && actual.camas.length) S.tramos.push({ bloque: actual.bloque, lote: actual.lote, camas: actual.camas, plantas: actual.plantas });
    const [t] = S.tramos.splice(i, 1);
    $('bloque').value = t.bloque; llenarLotes(); $('lote').value = t.lote;
    S.camasSel = new Set(t.camas);
    pintarTramos(); pintarCamas(); camasCambiaron();
  }

  function autoPlantas() {
    const p = plantasPlano();
    $('cantidad').value = p.total || '';
  }

  function actualizarCantHint() {
    const tipo = S.labor ? Calc.tipoMedida(S.labor.medida) : 'tiempo';
    if (tipo !== 'plantas') { $('cantHint').innerHTML = ''; return; }
    const p = plantasPlano();
    let h = p.n ? `Plano: ${fmt(p.total)} plantas en ${p.n} camas.` : 'Marca camas para calcular las plantas del plano.';
    if (S.cantManual && p.n) h += ` <a href="#" id="usarPlano">Usar plano</a>`;
    if (p.faltan.length) h += ` Camas fuera del plano: ${p.faltan.join(', ')}.`;
    $('cantHint').innerHTML = h;
  }

  function aplicarDescuentosAuto() {
    const d = Calc.descuentosAuto($('hInicio').value, $('hFin').value, cfgA());
    $('dDesayuno').checked = d.desayuno;
    $('dAlmuerzo').checked = d.almuerzo;
    $('dPausa').checked = d.pausa;
  }

  function pintarMinutosDescuento() {
    const c = cfgA();
    $('dDesayunoMin').textContent = `${c.desayunoMin} min`;
    $('dAlmuerzoMin').textContent = `${c.almuerzoMin} min`;
    $('dPausaMin').textContent = `${c.pausaMin} min`;
    $('dPausa').closest('.check').classList.toggle('hidden', !(c.pausaMin > 0));
  }

  function leerFormulario() {
    const reg = {
      id: S.editId || uid(),
      fecha: $('fecha').value,
      lider: $('lider').value.trim(),
      area: S.editOriginal?.area || S.area,
      labor: S.labor?.nombre || '',
      medida: S.labor?.medida || '',
      empleados: S.sel.slice(),
      nombres: Object.fromEntries(S.sel.map(c => [c, S.empMap[c]?.nombre || c])),
      horaInicio: $('hInicio').value,
      horaFin: $('hFin').value,
      desayuno: $('dDesayuno').checked,
      almuerzo: $('dAlmuerzo').checked,
      pausa: $('dPausa').checked,
      extras: $('extras').checked,
      tramos: tramosFormulario(),
      cantidad: $('cantidad').value === '' ? null : Number($('cantidad').value),
      obs: $('obs').value.trim(),
    };
    // Vacaciones, incapacidades y ausencias: jornada completa con desayuno, almuerzo y pausa descontados.
    if (S.labor && Calc.esPorDias(S.labor.nombre)) Object.assign(reg, { desayuno: true, almuerzo: true, pausa: true });
    return reg;
  }

  // Avisa cuando la hora de fin pasa la salida: entonces "Horas extras" es obligatoria.
  function pintarExtras(reg) {
    const extra = Calc.minutosExtra(reg, cfgA());
    const h = reg.fecha && Calc.horarioDia(cfgA(), reg.fecha);
    const falta = extra > 0 && !reg.extras;
    $('extrasLbl').classList.toggle('falta', falta);
    $('extrasHint').classList.toggle('falta', falta);
    const motivo = Calc.motivoExtra(reg.fecha);
    $('extrasHint').textContent = motivo ? `Es ${motivo}: todo el tiempo trabajado es extra.${falta ? ' Marca Horas extras para poder guardar.' : ''}`
      : extra > 0 ? `Pasa ${extra} min la salida de las ${h[1]}.${falta ? ' Marca Horas extras para poder guardar.' : ''}`
      : h ? `Salida del horario: ${h[1]}. Después de esa hora es obligatorio marcar Horas extras.` : '';
  }

  function recalcular() {
    const reg = leerFormulario();
    pintarExtras(reg);
    const box = $('calc');
    if (!reg.labor || !reg.empleados.length || !reg.horaInicio || !reg.horaFin) {
      box.innerHTML = `<div class="empty" style="padding:8px">${reg.horaInicio && !reg.horaFin ? 'Sin hora de fin: puedes guardarlo sin terminar y completarlo después.' : 'Completa la labor, las personas y el horario.'}</div>`;
      return;
    }
    const c = Calc.calcular(reg, cfgA(), S.empMap);
    const unidad = c.tipo === 'tiempo' ? 'plantas' : c.tipo;
    const desc = [c.desayuno && `desayuno ${fmt(c.desayuno, 2)}`, c.almuerzo && `almuerzo ${fmt(c.almuerzo, 2)}`, c.pausa && `pausa ${fmt(c.pausa, 2)}`].filter(Boolean).join(', ');
    const rend = c.tipo !== 'tiempo'
      ? `<div class="calc-rend">${fmt(c.rendimiento, 1)} <small>${unidad}/h por persona</small></div>` : '';
    box.innerHTML = `${rend}<div class="calc-line"><b>${fmt(c.tiempoLab, 2)} h</b> laboradas de ${fmt(c.horasTotales, 2)} h${desc ? ` · menos ${desc}` : ''}${c.tipo !== 'tiempo' ? ` · ${fmt(c.total)} ${unidad}${c.n > 1 ? ` entre ${c.n} (${fmt(c.porPersona, 1)} c/u)` : ''}` : ''}</div>`;
  }

  function limpiarFormulario(mantener = true) {
    const fin = $('hFin').value;
    S.sel = []; S.labor = null; S.camasSel = new Set(); S.lotesSel = new Set(); S.bloqueLotes = ''; S.tramos = []; S.editId = null; S.cantManual = false; S.editOriginal = null;
    $('laborInput').value = ''; $('empInput').value = ''; $('cantidad').value = ''; $('obs').value = '';
    marcarSinElegir('laborInput', 'laborErr', false); marcarSinElegir('empInput', 'empErr', false);
    $('camasText').value = ''; $('extras').checked = false;
    $('bloque').value = ''; llenarLotes();
    $('hInicio').value = mantener && fin ? fin : '';
    $('hFin').value = '';
    $('editBanner').classList.add('hidden');
    $('saveBtn').textContent = 'Guardar registro';
    $('savePartial').classList.remove('hidden'); $('partialHint').classList.remove('hidden');
    $('saveNext').classList.remove('hidden');
    $('formErr').textContent = '';
    pintarChips(); pintarTramos(); actualizarLabor(); pintarCamas(); aplicarDescuentosAuto();
    pintarAbiertos();
  }

  async function cargarEnFormulario(id) {
    const r = await DB.getRegistro(id);
    if (!r) return;
    S.editId = r.id; S.editOriginal = r;
    $('fecha').value = r.fecha; $('lider').value = r.lider || '';
    S.labor = laborDelArea(r.labor) || { nombre: r.labor, medida: r.medida };
    $('laborInput').value = r.labor;
    S.sel = r.empleados.slice();
    r.empleados.forEach(c => { if (!S.empMap[c]) S.empMap[c] = { nombre: r.nombres?.[c] || c, cedula: c }; });
    $('hInicio').value = r.horaInicio; $('hFin').value = r.horaFin || '';
    S.tramos = Calc.tramosDe(r).map(t => ({ ...t, camas: [...(t.camas || [])] }));
    S.lotesSel = new Set(); S.bloqueLotes = '';
    $('bloque').value = ''; llenarLotes();
    S.camasSel = new Set();
    pintarTramos();
    S.cantManual = r.cantidad != null && r.estado !== 'abierto';
    $('cantidad').value = r.cantidad ?? '';
    $('obs').value = r.obs || '';
    pintarCamas(); camasCambiaron();
    $('dDesayuno').checked = !!r.desayuno; $('dAlmuerzo').checked = !!r.almuerzo; $('dPausa').checked = !!r.pausa;
    $('extras').checked = !!r.extras;
    pintarChips(); actualizarLabor();
    const abierto = r.estado === 'abierto';
    $('editBanner').classList.remove('hidden');
    $('editBanner').querySelector('.badge').textContent = abierto ? 'Terminando registro' : 'Editando registro';
    $('saveBtn').textContent = abierto ? 'Terminar registro' : 'Guardar cambios';
    $('savePartial').classList.remove('hidden'); $('partialHint').classList.remove('hidden');
    $('saveNext').classList.remove('hidden');
    if (abierto && !r.horaFin) setTimeout(() => $('hFin').focus(), 50);
    pintarAbiertos();
    mostrar('registrar');
    window.scrollTo(0, 0);
  }

  async function guardar(ev, parcial = false, seguir = false) {
    ev?.preventDefault();
    // Si escribió una labor exacta sin elegirla de la lista, se acepta.
    if (!S.labor && $('laborInput').value) {
      const l = S.labores.find(x => Calc.laborEnArea(x, S.area) && Calc.norm(x.nombre) === Calc.norm($('laborInput').value));
      if (l) S.labor = l;
    }
    const reg = leerFormulario();
    reg.estado = parcial ? 'abierto' : 'completo';
    if (parcial) reg.horaFin = '';
    const errores = Calc.validar(reg, cfgA(), { parcial });
    if (!parcial && soloBloqueLote() && (!reg.tramos.length || reg.tramos.some(t => !t.bloque || !t.lote))) errores.push(`${S.labor.nombre}: elige bloque y lote.`);
    if ($('laborInput').value && !S.labor) {
      const i = errores.indexOf('Elige una labor de la lista.');
      if (i >= 0) errores.splice(i, 1);
      errores.unshift(`"${$('laborInput').value.trim()}" no está elegida; toca la labor en la lista de sugerencias.`);
    }
    if ($('empInput').value.trim()) {
      const i = errores.indexOf('Agrega al menos un empleado.');
      if (i >= 0) errores.splice(i, 1);
      errores.unshift(`"${$('empInput').value.trim()}" no está elegido; toca a la persona en la lista o borra el texto.`);
    }
    marcarSinElegir('laborInput', 'laborErr', !S.labor); marcarSinElegir('empInput', 'empErr', true);
    const todos = await DB.allRegistros();
    const dias = !parcial && !S.editId && S.labor && Calc.esPorDias(S.labor.nombre) ? diasRango() : [reg.fecha];
    if ($('fechaHasta').value && $('fechaHasta').value < reg.fecha && dias.length <= 1) errores.push('La fecha final del rango es anterior a la fecha inicial.');
    if (!dias.length) errores.push('Vacaciones, incapacidades y ausencias por días no se registran en sábados, domingos ni festivos.');
    // No se empieza otro día mientras queden registros sin terminar de días anteriores.
    const nombre = c => S.empMap[c]?.nombre || reg.nombres?.[c] || c;
    // Mientras haya un día incompleto (antes o después), no se escribe en otra fecha.
    if (!S.editId && dias.length) {
      const bloq = Calc.diasQueBloquean(todos.filter(delArea), dias[0], cfgA(), reg.id);
      if (bloq.length) errores.unshift(`Hay ${bloq.length > 1 ? 'días incompletos' : 'un día incompleto'}: ${bloq.map(d => `${fechaCorta(d.fecha)} (${d.personas.length} persona${d.personas.length > 1 ? 's' : ''})`).join(', ')}. Complétalo desde el aviso de arriba antes de registrar el ${fechaCorta(dias[0])}.`);
    }
    const copias = dias.map((f, i) => (i === 0 ? Object.assign(reg, { fecha: f }) : { ...reg, id: uid(), fecha: f }));
    // Un rango de vacaciones o incapacidad toma la entrada y salida de cada día según el horario del área.
    if (copias.length > 1) copias.forEach(cp => { [cp.horaInicio, cp.horaFin] = horarioFecha(cp.fecha); });
    copias.forEach(cp => errores.push(...Calc.cruces(cp, todos, nombre).map(m => (copias.length > 1 ? `${cp.fecha}: ${m}` : m))));
    if (errores.length) { $('formErr').innerHTML = [...new Set(errores)].map(esc).join('<br>'); return; }
    const ahora = new Date().toISOString();
    copias.forEach(cp => {
      cp.creado = (cp === reg && S.editOriginal?.creado) || ahora;
      cp.actualizado = ahora;
      cp.sincronizado = false;
    });
    await DB.putRegistros(copias);
    if (reg.lider) await DB.setMeta('lider', reg.lider);
    const editando = !!S.editId;
    toast(parcial ? 'Guardado sin terminar. Aparece arriba cuando eliges a esa persona.'
      : editando ? (S.editOriginal?.estado === 'abierto' ? 'Registro terminado' : 'Cambios guardados')
        : copias.length > 1 ? `Se registraron ${copias.length} días, del ${copias[0].fecha} al ${copias[copias.length - 1].fecha}`
          : `Registro guardado${reg.empleados.length > 1 ? ` para ${reg.empleados.length} personas` : ''}`, 3500);
    // Varias labores seguidas de la misma persona: quedan las mismas personas y la hora de inicio es la de fin.
    if (seguir) S.cadena = S.sel.slice();
    limpiarFormulario(seguir || (!editando && !parcial));
    if (S.cadena) {
      await continuarCadena();
      if (seguir) toast(`Guardado. Sigue la próxima labor desde las ${$('hInicio').value}.`, 3500);
    }
    actualizarSyncPill();
    Sync.sincronizar({ catalogos: false });
  }

  // ---------- Labores del día de la persona que se está registrando ----------
  async function registrosCadena() {
    const ced = S.cadena || S.sel;
    if (!ced.length || !$('fecha').value) return [];
    return (await DB.registrosPorFecha($('fecha').value)).filter(r => delArea(r) && r.empleados.some(c => ced.includes(c)))
      .sort((a, b) => (a.horaInicio || '').localeCompare(b.horaInicio || ''));
  }

  async function pintarCadena() {
    const regs = await registrosCadena();
    $('cadenaCard').classList.toggle('hidden', !regs.length);
    $('cadenaFin').classList.toggle('hidden', !S.cadena);
    if (!regs.length) return;
    const ced = S.cadena || S.sel;
    const nombres = ced.map(c => S.empMap[c]?.nombre || c);
    $('cadenaTitulo').textContent = `Hoy · ${nombres.length > 1 ? `${nombres.length} personas` : nombres[0]}`;
    let total = 0;
    $('cadenaLista').innerHTML = regs.map(r => {
      const c = Calc.calcular(r, cfgA(), null);
      total += c.tiempoLab;
      const cant = c.tipo !== 'tiempo' && r.cantidad ? ` · ${fmt(r.cantidad)} ${c.tipo === 'plantas' ? 'pl.' : c.tipo}` : '';
      const lugar = Calc.tramosDe(r).map(t => `${t.bloque} L${t.lote}`).join(', ');
      return `<div class="cad-item${r.id === S.editId ? ' on' : ''}">
        <span class="cad-h">${esc(r.horaInicio)}–${esc(r.horaFin || '…')}</span>
        <span class="cad-l"><b>${esc(r.labor)}</b><small>${r.estado === 'abierto' ? '<span class="flag-low">sin terminar</span>' : `${fmt(c.tiempoLab, 2)} h`}${cant}${lugar ? ` · ${esc(lugar)}` : ''}</small></span>
        ${r.id === S.editId ? '<span class="badge gr">Editando</span>'
          : r.estado === 'abierto' ? `<button type="button" class="btn small primary" data-editar="${r.id}">Completar</button><button type="button" class="btn small danger" data-borrar="${r.id}" aria-label="Eliminar">✕</button>`
            : `<button type="button" class="btn small" data-editar="${r.id}">Editar</button><button type="button" class="btn small danger" data-borrar="${r.id}" aria-label="Eliminar">✕</button>`}
      </div>`;
    }).join('');
    const jornada = Calc.jornadaDia(cfgA(), $('fecha').value);
    const falta = jornada - total;
    $('cadenaTotal').textContent = `${fmt(total, 2)} h laboradas${!jornada ? '' : falta > 0.02 ? ` · faltan ${fmt(falta, 2)} h para la jornada de ${fmt(jornada, 2)} h` : ' · jornada completa'}`;
  }

  // Después de guardar o editar, vuelve a dejar las mismas personas desde la última hora de fin.
  async function continuarCadena() {
    S.sel = S.cadena.slice();
    const fines = (await registrosCadena()).map(r => r.horaFin).filter(Boolean).sort();
    if (fines.length) $('hInicio').value = fines[fines.length - 1];
    $('hFin').value = '';
    pintarChips(); aplicarDescuentosAuto(); recalcular();
    // En el celular se sube al inicio para ver las labores guardadas y los pendientes (sin abrir el teclado).
    if (matchMedia('(max-width: 700px)').matches) setTimeout(() => window.scrollTo({ top: 0, behavior: 'smooth' }), 80);
    else setTimeout(() => $('laborInput').focus(), 50);
  }

  // ---------- Registros sin terminar ----------
  // Sin persona elegida solo se muestra el conteo (se puede abrir la lista). Con persona elegida se
  // muestran sus pendientes de otros días; los del mismo día salen en "Hoy" junto a sus otras labores.
  const fechaCorta = f => (f ? f.split('-').reverse().join('/') : '');

  // Aviso del día anterior incompleto: quién no completó la jornada o dejó labores sin terminar.
  async function pintarDia(regs) {
    const bloq = S.editId ? [] : Calc.diasQueBloquean(regs, $('fecha').value || hoyStr(), cfgA());
    $('diaCard').classList.toggle('hidden', !bloq.length);
    S.diaPendiente = bloq.length ? bloq[0].fecha : null;
    const extras = S.editId ? [] : pintarExtrasPend(regs);
    const cruces = S.editId ? [] : await pintarCruces();
    const bloquea = !!(bloq.length || extras.length || cruces.length);
    // Bloquea la escritura: solo se puede cambiar la fecha o completar desde el aviso.
    $('form').classList.toggle('bloqueado', bloquea);
    $('form').querySelectorAll('input, select, textarea, button').forEach(el => { if (el.id !== 'fecha') el.disabled = bloquea; });
    if (!bloq.length) return;
    const n = bloq.reduce((s, d) => s + d.personas.length, 0);
    $('diaTitulo').textContent = bloq.length > 1 ? `${bloq.length} días incompletos · ${n} pendientes` : `Día ${fechaCorta(bloq[0].fecha)} incompleto · ${n} persona${n > 1 ? 's' : ''}`;
    $('diaLista').innerHTML = bloq.map((d, i) => `${bloq.length > 1 ? `<div class="dia-sub">${fechaCorta(d.fecha)}</div>` : ''}${d.personas.map(p => `<div class="cad-item">
        <span class="cad-l"><b>${esc(S.empMap[p.ced]?.nombre || p.nombre)}</b>
        <small>${p.abiertos.length ? `<span class="flag-low">${p.abiertos.length} sin terminar</span> · ` : ''}${fmt(p.horas, 2)} h de ${fmt(p.meta, 2)}${p.horas < p.meta ? ` · faltan ${fmt(p.meta - p.horas, 2)} h` : ''}</small></span>
        ${i === 0 ? `<button type="button" class="btn small primary" data-dia-ced="${esc(p.ced)}" data-dia-fecha="${d.fecha}">Completar</button>` : ''}
      </div>`).join('')}`).join('');
  }

  // Horas extras de días anteriores que el líder debe confirmar antes de seguir.
  function pintarExtrasPend(regs) {
    const lista = Calc.extrasPorConfirmar(regs, $('fecha').value || hoyStr(), cfgA());
    S.extrasPend = lista;
    $('extrasCard').classList.toggle('hidden', !lista.length);
    if (!lista.length) return lista;
    $('extrasTitulo').textContent = `Horas extras por confirmar (${lista.length})`;
    $('extrasTodas').classList.toggle('hidden', lista.length < 2);
    $('extrasLista').innerHTML = lista.map((p, i) => `<div class="cad-item">
        <span class="cad-h">${fechaCorta(p.fecha).slice(0, 5)}</span>
        <span class="cad-l"><b>${esc(S.empMap[p.ced]?.nombre || p.nombre)}</b>
        <small>${fmt(p.horas, 2)} h laboradas${p.meta ? ` de ${fmt(p.meta, 2)}` : ` (${Calc.motivoExtra(p.fecha) || 'sin jornada'})`} · <span class="flag-low">${fmt(p.extra, 2)} h extras</span></small></span>
        <button type="button" class="btn small" data-extras-editar="${i}">Editar</button>
        <button type="button" class="btn small primary" data-extras="${i}">Confirmar</button>
      </div>`).join('');
    return lista;
  }

  async function confirmarExtras(lista) {
    const ahora = new Date().toISOString();
    const porId = new Map();
    lista.forEach(p => p.regs.forEach(r => {
      const x = porId.get(r.id) || porId.set(r.id, { ...r, extrasOk: { ...(r.extrasOk || {}) } }).get(r.id);
      x.extrasOk[p.ced] = ahora;
    }));
    const cambios = [...porId.values()].map(r => ({ ...r, actualizado: ahora, sincronizado: false }));
    await DB.putRegistros(cambios);
    toast(lista.length > 1 ? `Se confirmaron las horas extras de ${lista.length} personas` : 'Horas extras confirmadas');
    pintarAbiertos(); actualizarSyncPill();
    Sync.sincronizar({ catalogos: false });
  }

  // Registros de otro líder con las mismas personas y días, encontrados al sincronizar.
  async function pintarCruces() {
    const lista = await DB.getMeta('cruces', []);
    $('crucesCard').classList.toggle('hidden', !lista.length);
    if (!lista.length) return lista;
    const lideres = [...new Set(lista.map(c => c.lider))];
    $('crucesTitulo').textContent = `${lideres.length > 1 ? 'Otros líderes registraron' : `${lideres[0]} registró`} a las mismas personas`;
    S.crucesPend = lista;
    $('crucesLista').innerHTML = lista.map((c, i) => `<div class="cad-item">
        <span class="cad-h">${fechaCorta(c.fecha).slice(0, 5)} ${esc(c.inicio)}</span>
        <span class="cad-l"><b>${esc(S.empMap[c.ced]?.nombre || c.nombre)}</b>
        <small>${esc(c.labor)} ${esc(c.inicio)}–${esc(c.fin)} · registró <b>${esc(c.lider)}</b>${c.area ? ` (${esc(c.area)})` : ''}${c.cruza ? ' · <span class="flag-high">horario cruzado con el tuyo</span>' : ''}</small></span>
        <button type="button" class="btn small" data-cruce-editar="${i}">Editar</button>
      </div>`).join('');
    return lista;
  }

  async function crucesRevisados() {
    const lista = await DB.getMeta('cruces', []);
    const vistos = await DB.getMeta('crucesVistos', []);
    await DB.setMeta('crucesVistos', [...new Set([...vistos, ...lista.map(c => c.id)])].slice(-2000));
    await DB.setMeta('cruces', []);
    pintarAbiertos();
  }

  // Desde un aviso: abre el día de esa persona y carga para editar su labor (la que se cruza, si se indica).
  async function editarDePersona(ced, fecha, ini, fin) {
    await completarDia(ced, fecha);
    if (S.editId) return;
    const regs = await registrosCadena();
    const a = Calc.minutos(ini), b = Calc.minutos(fin);
    const r = regs.find(x => a != null && b != null && Calc.minutos(x.horaInicio) < b && a < (Calc.minutos(x.horaFin) ?? 1440))
      || (regs.length === 1 ? regs[0] : null);
    if (r) cargarEnFormulario(r.id);
    else toast('Elige en la lista de arriba la labor que quieres editar.', 3500);
  }

  // Lleva el formulario al día pendiente con esa persona elegida.
  async function completarDia(ced, fecha) {
    S.volverA = S.volverA || $('fecha').value || hoyStr();
    limpiarFormulario(false);
    $('fecha').value = fecha;
    S.cadena = [ced];
    await continuarCadena();
    await pintarAbiertos();
    const abierto = (await registrosCadena()).find(r => r.estado === 'abierto');
    if (abierto) cargarEnFormulario(abierto.id);
    window.scrollTo(0, 0);
  }

  async function pintarAbiertos() {
    const regs = (await DB.allRegistros()).filter(delArea);
    await pintarDia(regs);
    const ced = S.cadena || S.sel;
    // Los del día pendiente ya salen en su propio aviso.
    const todos = regs.filter(r => r.estado === 'abierto' && r.id !== S.editId && (ced.length || r.fecha !== S.diaPendiente))
      .sort((a, b) => a.fecha.localeCompare(b.fecha) || a.horaInicio.localeCompare(b.horaInicio));
    const conPersona = ced.length > 0;
    const deLaPersona = r => r.empleados.some(c => ced.includes(c));
    const sinTerminar = conPersona ? todos.filter(r => r.fecha !== $('fecha').value && deLaPersona(r)) : todos;
    // Labores ya guardadas (p. ej. con "Guardar y otra labor") de quien aún no completa la jornada del día.
    const f = $('fecha').value;
    const delDia = f && f !== S.diaPendiente ? regs.filter(r => r.fecha === f) : [];
    const faltan = Object.fromEntries(Calc.incompletosDelDia(delDia, f, cfgA()).map(p => [p.ced, p]));
    const guardadas = delDia.filter(r => r.estado !== 'abierto' && r.id !== S.editId && r.empleados.some(c => faltan[c]) && (!conPersona || deLaPersona(r)));
    const abiertos = [...sinTerminar, ...guardadas];
    // Una fila por persona y día: el detalle de sus labores sale en "Hoy" al tocar Completar.
    const grupos = new Map();
    abiertos.forEach(r => r.empleados.filter(c => !conPersona || ced.includes(c)).forEach(c => {
      if (r.estado !== 'abierto' && !(r.fecha === f && faltan[c])) return;
      // Con la persona elegida, su día actual ya se ve en "Hoy".
      if (conPersona && r.fecha === f) return;
      const k = `${r.fecha}|${c}`;
      const g = grupos.get(k) || grupos.set(k, { fecha: r.fecha, ced: c, nombre: S.empMap[c]?.nombre || r.nombres?.[c] || c, abiertos: 0 }).get(k);
      if (r.estado === 'abierto') g.abiertos++;
    }));
    const lista = [...grupos.values()].map(g => {
      const delGrupo = regs.filter(r => r.fecha === g.fecha && r.empleados.includes(g.ced));
      const horas = delGrupo.filter(r => r.estado !== 'abierto').reduce((a, r) => a + Calc.calcular(r, cfgA(), null).tiempoLab, 0);
      return { ...g, labores: delGrupo.length, horas, meta: Calc.jornadaDia(cfgA(), g.fecha) };
    }).sort((a, b) => a.fecha.localeCompare(b.fecha) || a.nombre.localeCompare(b.nombre));
    $('abiertosCard').classList.toggle('hidden', !lista.length);
    if (!lista.length) return;
    $('abiertosTitulo').textContent = conPersona ? `Días incompletos de esta persona (${lista.length})`
      : `Incompletos: ${lista.length} persona${lista.length > 1 ? 's' : ''}`;
    const abierta = conPersona || S.verAbiertos || lista.length <= 8;
    $('abiertosVer').classList.toggle('hidden', conPersona || lista.length <= 8);
    $('abiertosVer').textContent = S.verAbiertos ? 'Ocultar' : 'Ver';
    $('abiertosLista').classList.toggle('hidden', !abierta);
    $('abiertosLista').innerHTML = !abierta ? '' : lista.map(g => `<div class="cad-item">
        <span class="cad-h">${esc(fechaCorta(g.fecha).slice(0, 5))}</span>
        <span class="cad-l"><b>${esc(g.nombre)}</b><small>${g.labores} labor${g.labores > 1 ? 'es' : ''} · ${fmt(g.horas, 2)} h${g.meta ? ` de ${fmt(g.meta, 2)}` : ''}${g.meta && g.horas < g.meta - 0.02 ? ` · <span class="flag-low">faltan ${fmt(g.meta - g.horas, 2)} h</span>` : ''}${g.abiertos ? ` · <span class="flag-low">${g.abiertos} sin terminar</span>` : ''}</small></span>
        <button type="button" class="btn small primary" data-completar-ced="${esc(g.ced)}" data-completar-fecha="${g.fecha}">Completar</button>
      </div>`).join('');
  }

  // ---------- Registros del día ----------
  async function pintarHoy() {
    const f = $('hoyFecha').value || hoyStr();
    const delDia = (await DB.registrosPorFecha(f)).sort((a, b) => (a.horaInicio || '').localeCompare(b.horaInicio || ''));
    const regs = delDia.filter(delArea);
    // Los de otras áreas en este celular también ocupan el horario de la persona: se muestran aparte.
    const otras = delDia.filter(r => !delArea(r));
    const lista = $('hoyLista');
    const otrasHtml = otras.length ? `<div class="dia-sub" style="margin-top:14px">Registrados en otras áreas en este celular (${otras.length})</div>${otras.map(r => itemReg(r, true)).join('')}` : '';
    if (!regs.length) {
      lista.innerHTML = '<div class="empty">No hay registros de esta área en este día.</div>' + otrasHtml;
      $('hoyHoras').innerHTML = '<div class="empty">Sin datos.</div>';
      return;
    }
    lista.innerHTML = regs.map(r => itemReg(r)).join('') + otrasHtml;
    pintarHorasDia(regs, f);
  }

  function itemReg(r, conArea = false) {
      const c = Calc.calcular(r, cfgReg(r), S.empMap);
      const nombres = r.empleados.map(x => S.empMap[x]?.nombre || r.nombres?.[x] || x).join(', ');
      const unidad = c.tipo === 'tiempo' ? 'plantas' : c.tipo;
      const abierto = r.estado === 'abierto';
      const det = [
        abierto ? `desde las ${r.horaInicio}, sin terminar` : `${r.horaInicio}–${r.horaFin} (${fmt(c.tiempoLab, 2)} h)`,
        ...Calc.tramosDe(r).map(t => `${t.bloque} lote ${t.lote}${t.camas?.length ? ` camas ${Calc.formatCamas(t.camas)}` : ''}`),
        !abierto && c.tipo !== 'tiempo' && `${fmt(c.total)} ${unidad} · ${fmt(c.rendimiento, 1)} ${unidad}/h por persona`,
      ].filter(Boolean).join(' · ');
      return `<div class="reg">
        <div class="r-main">
          <div class="r-t">${esc(r.labor)} ${conArea ? `<span class="badge">${esc(areaReg(r))}</span> ` : ''}${r.empleados.length > 1 ? `<span class="badge gr">Grupo ${r.empleados.length}</span>` : ''}${r.extras ? ' <span class="badge tallos">Horas extras</span>' : ''}</div>
          <div class="r-s">${esc(nombres)}</div>
          <div class="r-s">${esc(det)}</div>
          ${r.obs ? `<div class="r-s">${esc(r.obs)}</div>` : ''}
        </div>
        <div class="r-a">
          ${abierto ? '<span class="st pend">Sin terminar</span>' : `<span class="st ${r.sincronizado ? 'ok' : 'pend'}">${r.sincronizado ? 'Sincronizado' : 'Pendiente'}</span>`}
          <button type="button" class="btn small ${abierto ? 'primary' : ''}" data-editar="${r.id}">${abierto ? 'Completar' : 'Editar'}</button>
          <button type="button" class="btn small danger" data-borrar="${r.id}">Borrar</button>
        </div>
      </div>`;
  }

  // Horas por persona y cruces de horario
  function pintarHorasDia(regs, f) {
    const porPersona = {};
    regs.forEach(r => {
      const c = Calc.calcular(r, cfgReg(r), S.empMap);
      r.empleados.forEach(ced => {
        const p = porPersona[ced] ||= { nombre: S.empMap[ced]?.nombre || r.nombres?.[ced] || ced, horas: 0, tramos: [] };
        p.horas += c.tiempoLab;
        if (r.estado === 'abierto') p.abierto = true;
        else p.tramos.push([Calc.minutos(r.horaInicio), Calc.minutos(r.horaFin)]);
      });
    });
    const jornada = Calc.jornadaDia(cfgA(), f);
    const filas = Object.values(porPersona).sort((a, b) => a.nombre.localeCompare(b.nombre)).map(p => {
      p.tramos.sort((a, b) => a[0] - b[0]);
      const cruce = p.tramos.some((t, i) => i > 0 && t[0] < p.tramos[i - 1][1]);
      const bajo = jornada > 0 && p.horas < jornada - 0.02;
      const nota = p.abierto ? '<span class="flag-low">Labor sin terminar</span>' : cruce ? '<span class="flag-high">Horarios cruzados</span>' : bajo ? `<span class="flag-low">Faltan ${fmt(jornada - p.horas, 2)} h</span>` : 'Completo';
      return `<tr><td>${esc(p.nombre)}</td><td class="n">${fmt(p.horas, 2)}</td><td>${nota}</td></tr>`;
    }).join('');
    $('hoyHoras').innerHTML = `<div class="table-scroll"><table class="hours-table"><thead><tr><th>Persona</th><th class="n">Horas lab.</th><th>Revisión (jornada ${jornada ? `${fmt(jornada, 2)} h` : 'sin horario ese día'})</th></tr></thead><tbody>${filas}</tbody></table></div>`;
  }

  async function borrar(id) {
    if (!confirm('¿Borrar este registro? Se borra también del servidor al sincronizar.')) return;
    await DB.deleteRegistro(id);
    const b = await DB.getMeta('borrados', []);
    b.push(id);
    await DB.setMeta('borrados', b);
    toast('Registro borrado');
    if (S.editId === id) limpiarFormulario(false);
    pintarHoy(); pintarAbiertos(); pintarCadena(); actualizarSyncPill();
    Sync.sincronizar({ catalogos: false });
  }

  // ---------- Estado de sincronización ----------
  async function actualizarSyncPill(st) {
    st = st || await Sync.estado();
    const pill = $('syncPill');
    pill.classList.remove('pend', 'off');
    let txt;
    if (st.tipo === 'sincronizando') txt = 'Sincronizando…';
    else if (st.tipo === 'sin-servidor') { txt = st.pendientes ? `${st.pendientes} en el celular` : 'Solo local'; pill.classList.add('pend'); }
    else if (st.tipo === 'sin-senal') { txt = st.pendientes ? `Sin señal · ${st.pendientes} pend.` : 'Sin señal'; pill.classList.add('off'); }
    else if (st.error) { txt = `Error · ${st.pendientes} pend.`; pill.classList.add('off'); }
    else if (st.pendientes) { txt = `${st.pendientes} pendientes`; pill.classList.add('pend'); }
    else txt = 'Al día';
    $('syncText').textContent = txt;
    pill.title = st.error ? `Último error: ${st.error}` : st.ultima ? `Última sincronización: ${new Date(st.ultima).toLocaleString('es-CO')}` : 'Sincronizar ahora';
  }

  // ---------- Importación de Excel ----------
  function leerExcel(file) {
    return new Promise((resolve, reject) => {
      const fr = new FileReader();
      fr.onload = () => { try { resolve(XLSX.read(fr.result, { type: 'array', cellDates: true })); } catch (e) { reject(e); } };
      fr.onerror = () => reject(fr.error);
      fr.readAsArrayBuffer(file);
    });
  }

  // Busca la hoja y la fila de encabezados que contienen las columnas pedidas.
  // `preferida` puede ser un nombre o una lista en orden de preferencia (se busca primero en esas hojas).
  function tabla(wb, preferida, requeridas) {
    const prefs = [].concat(preferida);
    const rango = n => { const i = prefs.findIndex(p => Calc.norm(n).replace(/\s+/g, '').includes(p)); return i < 0 ? prefs.length : i; };
    const hojas = [...wb.SheetNames].sort((a, b) => rango(a) - rango(b));
    for (const nombre of hojas) {
      const filas = XLSX.utils.sheet_to_json(wb.Sheets[nombre], { header: 1, defval: '', raw: true });
      for (let i = 0; i < Math.min(15, filas.length); i++) {
        const enc = filas[i].map(h => Calc.norm(h).replace(/\s+/g, ' '));
        const idx = {};
        for (const [k, pats] of Object.entries(requeridas)) idx[k] = enc.findIndex(h => pats.some(p => h.startsWith(p)));
        if (Object.values(idx).every(v => v >= 0)) return { filas: filas.slice(i + 1), idx, enc };
      }
    }
    return null;
  }

  async function importarEmpleados(file) {
    const wb = await leerExcel(file);
    // El control de ausentismos trae la base completa (activos y retirados) en la hoja BDCecos.
    const t = tabla(wb, ['BDCECOS', 'EMPLEADO'], { nombre: ['NOMBRE'], cedula: ['CEDULA'], estado: ['ESTADO'] });
    if (!t) throw new Error('No encontré una hoja con columnas NOMBRE, ESTADO y CEDULA.');
    const col = p => t.enc.findIndex(h => h.startsWith(p));
    const iL = col('LUGAR'), iC = col('CARGO'), iA = col('AREA'), iF = col('FECHA DEL CAMBIO'), iI = col('FECHA DE INGRESO');
    const fechaNum = v => (v instanceof Date ? v.getTime() : typeof v === 'number' ? v * 864e5 : Date.parse(v) || 0);
    const filas = t.filas.filter(f => String(f[t.idx.nombre]).trim() && String(f[t.idx.cedula]).trim()).map(f => ({
      nombre: String(f[t.idx.nombre]).trim().replace(/\s+/g, ' '),
      estado: String(f[t.idx.estado]).trim().toUpperCase(),
      cedula: String(f[t.idx.cedula]).trim().replace(/\.0$/, ''),
      lugar: iL >= 0 ? String(f[iL]).trim() : '',
      cargo: iC >= 0 ? String(f[iC]).trim() : '',
      area: iA >= 0 ? String(f[iA]).trim() : '',
      _orden: [iF >= 0 ? fechaNum(f[iF]) : 0, iI >= 0 ? fechaNum(f[iI]) : 0],
    }));
    // Una cédula puede venir varias veces (cambios de centro de costo o reingresos): queda la más
    // reciente según la fecha del cambio de CECO, luego la de ingreso y, si empatan, la fila de más abajo.
    const porCed = new Map();
    filas.forEach(e => {
      const y = porCed.get(e.cedula);
      if (!y || e._orden[0] > y._orden[0] || (e._orden[0] === y._orden[0] && e._orden[1] >= y._orden[1])) porCed.set(e.cedula, e);
    });
    porCed.forEach(e => delete e._orden);
    const lista = [...porCed.values()];
    if (!lista.length) throw new Error('La hoja de empleados está vacía.');
    // Conserva a quienes ya no están en el Excel como RETIRADO para no perder su historial.
    const nuevos = new Set(lista.map(e => e.cedula));
    const salieron = S.empleados.filter(e => !nuevos.has(String(e.cedula))).map(e => ({ ...e, estado: 'RETIRADO' }));
    const todos = [...lista, ...salieron];
    await DB.setMeta('empleados', todos);
    S.empleados = todos;
    S.empMap = Object.fromEntries(todos.map(e => [String(e.cedula), e]));
    return { activos: lista.filter(e => e.estado !== 'RETIRADO').length, retirados: todos.length - lista.filter(e => e.estado !== 'RETIRADO').length, todos };
  }

  async function importarLabores(file) {
    const wb = await leerExcel(file);
    const t = tabla(wb, 'LABOR', { nombre: ['LABOR'], medida: ['MEDIDA'] });
    if (!t) throw new Error('No encontré una hoja con columnas LABORES y MEDIDA.');
    const iA = t.enc.findIndex(h => h.startsWith('AREA'));
    const lista = t.filas.filter(f => String(f[t.idx.nombre]).trim()).map(f => ({
      area: iA >= 0 ? String(f[iA]).trim().toUpperCase() || 'TODAS' : 'CULTIVO',
      nombre: String(f[t.idx.nombre]).trim(), medida: String(f[t.idx.medida]).trim() || 'Tiempo',
    }));
    await DB.setMeta('labores', lista);
    S.labores = lista;
    return lista;
  }

  async function importarPlano(file, sede) {
    const wb = await leerExcel(file);
    const t = tabla(wb, 'DATA', { bloque: ['BLOQUE'], lote: ['LOTE'], era: ['ERA', 'CAMA'], plantas: ['CANTIDAD DE PLANTA', 'PLANTAS'] });
    if (!t) throw new Error('No encontré una hoja con BLOQUE, LOTE, ERA y CANTIDAD DE PLANTAS.');
    const iV = t.enc.findIndex(h => h.startsWith('VARIEDAD'));
    const lista = t.filas.filter(f => String(f[t.idx.bloque]).trim() && f[t.idx.era] !== '').map(f => {
      const lote = f[t.idx.lote];
      return [String(f[t.idx.bloque]).trim(), typeof lote === 'number' && Number.isInteger(lote) ? String(lote) : String(lote).trim(), Number(f[t.idx.era]), Number(f[t.idx.plantas]) || 0, iV >= 0 ? String(f[iV]).trim() : '', sede];
    }).filter(c => Number.isFinite(c[2]));
    if (!lista.length) throw new Error('El plano está vacío.');
    // Reemplaza solo el plano de ese cultivo.
    S.camasTodas = [...S.camasTodas.filter(c => Calc.sedeCama(c) !== sede), ...lista];
    await DB.setMeta('camas', S.camasTodas);
    filtrarCamas();
    llenarBloques();
    return lista;
  }

  async function pintarAjustes() {
    const act = S.empleados.filter(e => Calc.norm(e.estado) !== 'RETIRADO').length;
    $('empStatus').textContent = `${act} empleados activos y ${S.empleados.length - act} retirados en la lista.`;
    const plano = sede => {
      const cs = S.camasTodas.filter(c => Calc.sedeCama(c) === sede);
      return cs.length ? `${new Set(cs.map(c => c[0])).size} bloques, ${fmt(cs.length)} camas, ${fmt(cs.reduce((s, c) => s + c[3], 0))} plantas` : 'sin cargar';
    };
    $('catStatus').textContent = `${S.labores.length} labores de todas las áreas. Plano San Jacinto: ${plano('SAN JACINTO')}. Plano La Ceja: ${plano('LA CEJA')}.`;
    $('cHorario').value = Calc.areaInfo(S.area).horario || 'GENERAL';
    pintarHorario();
    const s = await DB.getMeta('sync', { url: '', key: '' });
    $('cUrl').value = s.url; $('cKey').value = s.key;
    const regs = await DB.allRegistros();
    const pend = regs.filter(r => !r.sincronizado).length;
    $('localInfo').textContent = `${regs.length} registros guardados en este celular, ${pend} sin sincronizar.`;
    const ult = await DB.getMeta('ultimaSync', null);
    $('syncInfo').textContent = ult ? `Última sincronización: ${new Date(ult).toLocaleString('es-CO')}` : '';
  }

  async function filasLocales() {
    const regs = (await DB.allRegistros()).filter(r => r.estado !== 'abierto');
    return regs.flatMap(r => Calc.calcular(r, cfgReg(r), S.empMap).filas);
  }

  function descargarExcel(filas, nombre) {
    const ws = XLSX.utils.json_to_sheet(filas, { header: Calc.COLUMNAS });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'RENDIMIENTOS');
    XLSX.writeFile(wb, nombre);
  }

  // Vuelve a enviar todo lo terminado (el servidor reemplaza por registro, no duplica).
  // Se usa una vez cuando una corrección cambia lo que se manda a la hoja.
  // Los registros de antes del módulo de áreas son del cultivo San Jacinto; se reenvían con su área.
  async function areaRegistrosViejos() {
    const viejos = (await DB.allRegistros()).filter(r => !r.area || Calc.AREA_ANTES[r.area]);
    if (!viejos.length) return;
    viejos.forEach(r => { r.area = Calc.AREA_ANTES[r.area] || Calc.AREA_BASE; if (r.estado !== 'abierto') r.sincronizado = false; });
    await DB.putRegistros(viejos);
  }

  async function reenviarUnaVez(marca) {
    const hechas = await DB.getMeta('reenvios', []);
    if (hechas.includes(marca)) return;
    const regs = (await DB.allRegistros()).filter(r => r.estado !== 'abierto' && r.sincronizado);
    regs.forEach(r => { r.sincronizado = false; });
    if (regs.length) await DB.putRegistros(regs);
    await DB.setMeta('reenvios', [...hechas, marca]);
  }

  // ---------- Compartir la conexión ----------
  // El enlace lleva la URL y la clave después del #, que el navegador nunca envía a GitHub.
  const codificar = o => btoa(unescape(encodeURIComponent(JSON.stringify(o))));
  const decodificar = t => JSON.parse(decodeURIComponent(escape(atob(t))));

  async function enlaceConexion() {
    const s = await DB.getMeta('sync', { url: '', key: '' });
    if (!s.url) return null;
    return `${location.origin}${location.pathname}#conectar=${encodeURIComponent(codificar({ u: s.url, k: s.key }))}`;
  }

  async function mostrarCompartir() {
    const link = await enlaceConexion();
    if (!link) { toast('Primero conecta este equipo al servidor (Guardar y probar).'); return; }
    const qr = qrcode(0, 'M');
    qr.addData(link);
    qr.make();
    $('shareQr').innerHTML = qr.createSvgTag({ cellSize: 4, margin: 2, scalable: true });
    const svg = $('shareQr').querySelector('svg');
    if (svg) { svg.style.width = '240px'; svg.style.maxWidth = '100%'; svg.style.height = 'auto'; svg.style.display = 'block'; }
    $('shareLink').value = link;
    $('shareSend').classList.toggle('hidden', !navigator.share);
    $('shareBox').classList.remove('hidden');
  }

  async function conectarDesdeEnlace() {
    const m = location.hash.match(/^#conectar=(.+)$/);
    if (!m) return false;
    history.replaceState(null, '', location.pathname);
    let datos;
    try { datos = decodificar(decodeURIComponent(m[1])); } catch { toast('El enlace de conexión está incompleto. Pide uno nuevo.', 5000); return false; }
    if (!datos?.u) return false;
    if (!confirm('¿Conectar este celular al servidor de rendimientos Hydraflora?')) return false;
    await DB.setMeta('sync', { url: datos.u, key: datos.k || '' });
    const r = await Sync.sincronizar();
    await cargarCatalogos();
    toast(r?.error ? `No se pudo conectar: ${r.error}` : 'Celular conectado. Ya bajaron empleados, labores y plano.', 5000);
    return true;
  }

  // ---------- Calculadora de tallos y unidades ----------
  let calcExpr = '';
  const bonito = e => e.replace(/\*/g, '×').replace(/\//g, '÷').replace(/-/g, '−').replace(/\./g, ',');
  function pintarCalc() {
    const v = Calc.evaluar(calcExpr);
    $('calcExpr').textContent = bonito(calcExpr) || ' ';
    $('calcRes').textContent = calcExpr === '' ? '0' : v == null ? '…' : fmt(v, Number.isInteger(v) ? 0 : 2);
    $('calcUsar').disabled = v == null || v < 0;
  }
  function abrirCalc() {
    if (!usaCalculadora()) return;
    calcExpr = $('cantidad').value || '';
    $('calcTitulo').textContent = `Calculadora · ${Calc.tipoMedida(S.labor.medida) === 'tallos' ? 'tallos' : 'unidades'}`;
    pintarCalc();
    $('calcModal').classList.add('abierto'); $('calcFondo').classList.add('abierto');
  }
  const cerrarCalc = () => { $('calcModal').classList.remove('abierto'); $('calcFondo').classList.remove('abierto'); };
  function teclaCalc(k) {
    if (k === 'C') calcExpr = '';
    else if (k === 'B') calcExpr = calcExpr.slice(0, -1);
    else if (k === '=') { const v = Calc.evaluar(calcExpr); if (v != null) calcExpr = String(v); }
    else calcExpr += k;
    pintarCalc();
  }

  // ---------- Horarios por área (Ajustes) ----------
  const DIAS = ['', 'Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado'];
  function leerHorario() {
    const dias = {};
    for (let d = 1; d <= 6; d++) {
      const a = $(`cDia${d}i`).value, b = $(`cDia${d}f`).value;
      if (a && b && b > a) dias[d] = [a, b];
    }
    return {
      desayunoHora: $('cDesH').value || '08:30', desayunoMin: Number($('cDesM').value) || 0,
      almuerzoHora: $('cAlmH').value || '12:00', almuerzoMin: Number($('cAlmM').value) || 0,
      pausaHora: $('cPauH').value || '10:00', pausaMin: Number($('cPauM').value) || 0,
      dias,
    };
  }

  // Muestra el horario elegido; con `vivo` solo recalcula las horas productivas mientras se edita.
  function pintarHorario(vivo = false) {
    const k = $('cHorario').value;
    const h = vivo ? { ...S.cfg, ...Calc.HORARIOS[k], ...leerHorario() } : { ...Calc.HORARIOS[k], ...(S.cfg.horarios?.[k] || {}) };
    if (!vivo) {
      $('cDesH').value = h.desayunoHora; $('cDesM').value = h.desayunoMin;
      $('cAlmH').value = h.almuerzoHora; $('cAlmM').value = h.almuerzoMin;
      $('cPauH').value = h.pausaHora; $('cPauM').value = h.pausaMin;
      $('cDias').innerHTML = DIAS.slice(1).map((n, i) => `<tr><td>${n}</td>
        <td><input type="time" id="cDia${i + 1}i" value="${h.dias[i + 1]?.[0] || ''}"></td>
        <td><input type="time" id="cDia${i + 1}f" value="${h.dias[i + 1]?.[1] || ''}"></td>
        <td class="n" id="cDia${i + 1}h"></td></tr>`).join('');
    }
    const cfg = { ...S.cfg, ...h };
    let total = 0;
    for (let d = 1; d <= 6; d++) {
      const dia = h.dias[d];
      const horas = dia ? Calc.r2(Calc.calcular({ horaInicio: dia[0], horaFin: dia[1], ...Calc.descuentosAuto(dia[0], dia[1], cfg), empleados: [] }, cfg, null).tiempoLab) : 0;
      total += horas;
      $(`cDia${d}h`).textContent = dia ? fmt(horas, 2) : '—';
    }
    $('cHorarioTotal').textContent = `Horas productivas en la semana: ${fmt(total, 2)} h. Áreas: ${Calc.AREAS.filter(a => a.horario === k).map(a => titulo(a.id)).join(', ')}.`;
  }

  // ---------- Navegación ----------
  function mostrar(vista) {
    if (vista === 'registrar' && !S.area) vista = 'inicio';
    if (vista === 'inicio') { pintarInicio(); $('liderInicio').value = $('lider').value; }
    document.querySelectorAll('main[id^="view-"]').forEach(m => m.classList.toggle('hidden', m.id !== `view-${vista}`));
    document.querySelectorAll('#tabs button').forEach(b => b.classList.toggle('active', b.dataset.view === vista));
    if (vista === 'hoy') pintarHoy();
    if (vista === 'registrar') pintarAbiertos();
    if (vista === 'ajustes') pintarAjustes();
    if (vista === 'dashboard') Dashboard.abrir({ filasLocales, empMap: () => S.empMap, camas: () => S.camasTodas, area: () => S.area, jornada: (area, fecha) => Calc.jornadaDia(Calc.cfgDe(S.cfg, area), fecha), descargarExcel, toast });
    if (vista !== 'inicio') try { localStorage.setItem('vista', vista); } catch { /* sin almacenamiento */ }
  }

  // ---------- Eventos ----------
  function enlazar() {
    document.querySelectorAll('#tabs button').forEach(b => b.addEventListener('click', () => mostrar(b.dataset.view)));

    autocompletar($('laborInput'), $('laborSuggest'), buscarLabores,
      (l, q) => `<div class="s-main">${marcar(l.nombre, q)}</div><div class="s-sub">${esc(l.medida)}</div>`, elegirLabor);
    $('laborInput').addEventListener('input', () => { if (S.labor && S.labor.nombre !== $('laborInput').value) { S.labor = null; actualizarLabor(); } });
    // Se busca escribiendo parte del nombre, pero la labor y la persona solo cuentan si se eligen de la lista.
    $('laborInput').addEventListener('blur', () => setTimeout(() => marcarSinElegir('laborInput', 'laborErr', !S.labor), 200));
    $('laborInput').addEventListener('input', () => marcarSinElegir('laborInput', 'laborErr', false));
    $('empInput').addEventListener('blur', () => setTimeout(() => marcarSinElegir('empInput', 'empErr', true), 200));
    $('empInput').addEventListener('input', () => marcarSinElegir('empInput', 'empErr', false));

    autocompletar($('empInput'), $('empSuggest'), buscarEmpleados,
      (e, q) => `<div class="s-main">${marcar(e.nombre, q)}</div><div class="s-sub">${marcar(e.cedula, q)} · ${esc(e.cargo || '')} · ${esc(e.area || e.lugar || '')}</div>`, elegirEmpleado);
    $('empChips').addEventListener('click', ev => {
      const b = ev.target.closest('[data-quitar]');
      if (b) { S.sel = S.sel.filter(c => c !== b.dataset.quitar); pintarChips(); }
    });

    document.querySelectorAll('[data-now]').forEach(b => b.addEventListener('click', () => {
      $(b.dataset.now).value = ahoraStr(); aplicarDescuentosAuto(); recalcular();
    }));
    ['hInicio', 'hFin'].forEach(id => $(id).addEventListener('change', () => { aplicarDescuentosAuto(); recalcular(); }));
    ['dDesayuno', 'dAlmuerzo', 'dPausa', 'extras'].forEach(id => $(id).addEventListener('change', recalcular));

    $('bloque').addEventListener('change', () => {
      if (soloBloqueLote()) {
        guardarLotesDelBloque();
        if ($('bloque').value) tomarBloque($('bloque').value);
        llenarLotes(); pintarTramos(); pintarLotesGrid(); recalcular();
        return;
      }
      llenarLotes(); S.camasSel = new Set(); pintarCamas(); camasCambiaron();
    });
    $('lotesGrid').addEventListener('click', ev => {
      const b = ev.target.closest('[data-lote]');
      if (!b || !$('bloque').value) return;
      S.bloqueLotes = $('bloque').value;
      const l = b.dataset.lote;
      if (S.lotesSel.has(l)) S.lotesSel.delete(l); else S.lotesSel.add(l);
      pintarLotesGrid(); recalcular();
    });
    $('lote').addEventListener('change', () => { S.camasSel = new Set(); pintarCamas(); camasCambiaron(); });
    $('camasGrid').addEventListener('click', ev => {
      const b = ev.target.closest('.cama');
      if (!b) return;
      const n = +b.dataset.cama;
      S.camasSel.has(n) ? S.camasSel.delete(n) : S.camasSel.add(n);
      camasCambiaron();
    });
    $('camasText').addEventListener('input', () => { S.camasSel = new Set(Calc.parseCamas($('camasText').value)); camasCambiaron(true); });
    $('camasAll').addEventListener('click', () => { S.camasSel = new Set(camasDelLote().map(c => c[2])); camasCambiaron(); });
    $('camasNone').addEventListener('click', () => { S.camasSel = new Set(); camasCambiaron(); });
    ['click', 'focus'].forEach(ev => $('cantidad').addEventListener(ev, () => { if (usaCalculadora()) { $('cantidad').blur(); abrirCalc(); } }));
    $('calcTeclas').addEventListener('click', ev => { const b = ev.target.closest('[data-k]'); if (b) teclaCalc(b.dataset.k); });
    $('calcCerrar').addEventListener('click', cerrarCalc);
    $('calcFondo').addEventListener('click', cerrarCalc);
    $('calcUsar').addEventListener('click', () => {
      const v = Calc.evaluar(calcExpr);
      if (v == null) return;
      $('cantidad').value = Math.round(v);
      $('cantidad').dispatchEvent(new Event('input'));
      cerrarCalc();
    });
    $('cantidad').addEventListener('input', () => { S.cantManual = $('cantidad').value !== ''; actualizarCantHint(); recalcular(); });
    $('cantHint').addEventListener('click', ev => {
      if (ev.target.id === 'usarPlano') { ev.preventDefault(); S.cantManual = false; autoPlantas(); actualizarCantHint(); recalcular(); }
    });
    $('obs').addEventListener('input', recalcular);
    $('fecha').addEventListener('change', recalcular);
    $('form').addEventListener('submit', ev => guardar(ev, false));
    $('savePartial').addEventListener('click', () => guardar(null, true));
    $('saveNext').addEventListener('click', () => guardar(null, false, true));
    $('tramoAdd').addEventListener('click', anadirTramo);
    $('tramosChips').addEventListener('click', ev => {
      const q = ev.target.closest('[data-quitar-tramo]');
      if (q) { S.tramos.splice(+q.dataset.quitarTramo, 1); pintarTramos(); camasCambiaron(); return; }
      const qb = ev.target.closest('[data-quitar-bloque]');
      if (qb) { S.tramos = S.tramos.filter(t => t.bloque !== qb.dataset.quitarBloque); pintarTramos(); recalcular(); return; }
      const e = ev.target.closest('[data-tramo]');
      if (e) editarTramo(+e.dataset.tramo);
    });
    $('abiertosLista').addEventListener('click', ev => {
      const c = ev.target.closest('[data-completar-ced]');
      if (c) { completarDia(c.dataset.completarCed, c.dataset.completarFecha); return; }
      const e = ev.target.closest('[data-editar]'); if (e) cargarEnFormulario(e.dataset.editar);
      const d = ev.target.closest('[data-borrar]'); if (d) borrar(d.dataset.borrar);
    });
    $('cancelEdit').addEventListener('click', () => { limpiarFormulario(false); if (S.cadena) continuarCadena(); });
    $('cadenaFin').addEventListener('click', () => {
      S.cadena = null; limpiarFormulario(false);
      // Si se estaba completando un día pendiente, vuelve a la fecha que se iba a registrar.
      if (S.volverA) { $('fecha').value = S.volverA; S.volverA = null; pintarAbiertos(); }
    });
    $('cadenaLista').addEventListener('click', ev => {
      const e = ev.target.closest('[data-editar]'); if (e) cargarEnFormulario(e.dataset.editar);
      const d = ev.target.closest('[data-borrar]'); if (d) borrar(d.dataset.borrar);
    });
    $('extrasLista').addEventListener('click', ev => {
      const b = ev.target.closest('[data-extras]'); if (b) confirmarExtras([S.extrasPend[+b.dataset.extras]]);
      const e = ev.target.closest('[data-extras-editar]');
      if (e) { const p = S.extrasPend[+e.dataset.extrasEditar]; editarDePersona(p.ced, p.fecha); }
    });
    $('crucesLista').addEventListener('click', ev => {
      const e = ev.target.closest('[data-cruce-editar]');
      if (e) { const c = S.crucesPend[+e.dataset.cruceEditar]; editarDePersona(c.ced, c.fecha, c.inicio, c.fin); }
    });
    $('extrasTodas').addEventListener('click', () => confirmarExtras(S.extrasPend));
    $('crucesOk').addEventListener('click', crucesRevisados);
    $('diaLista').addEventListener('click', ev => {
      const b = ev.target.closest('[data-dia-ced]'); if (b) completarDia(b.dataset.diaCed, b.dataset.diaFecha);
    });
    $('abiertosVer').addEventListener('click', () => { S.verAbiertos = !S.verAbiertos; pintarAbiertos(); });
    $('fecha').addEventListener('change', () => { pintarCadena(); pintarAbiertos(); });
    $('areasLista').addEventListener('click', ev => { const b = ev.target.closest('[data-area]'); if (b) elegirArea(b.dataset.area); });
    $('cambiarArea').addEventListener('click', () => mostrar('inicio'));

    $('hoyFecha').addEventListener('change', pintarHoy);
    $('hoySync').addEventListener('click', async () => { const r = await Sync.sincronizar(); toast(r?.error ? `No se pudo sincronizar: ${r.error}` : 'Sincronización completa'); pintarHoy(); });
    $('hoyLista').addEventListener('click', ev => {
      const e = ev.target.closest('[data-editar]'); if (e) cargarEnFormulario(e.dataset.editar);
      const d = ev.target.closest('[data-borrar]'); if (d) borrar(d.dataset.borrar);
    });
    $('syncPill').addEventListener('click', async () => {
      const st = await Sync.estado();
      if (st.tipo === 'sin-servidor') { toast('Configura el servidor en Ajustes para sincronizar.'); return; }
      const r = await Sync.sincronizar();
      if (r?.error) toast(`No se pudo sincronizar: ${r.error}`);
    });

    const subir = (btn, input, fn, ok) => {
      $(btn).addEventListener('click', () => $(input).click());
      $(input).addEventListener('change', async () => {
        const f = $(input).files[0];
        $(input).value = '';
        if (!f) return;
        try {
          const res = await fn(f);
          toast(ok(res), 4000);
          pintarAjustes();
        } catch (e) { toast(`Error: ${e.message}`, 5000); }
      });
    };
    // Rendimientos históricos: se convierten y se envían directo a la hoja de Google.
    $('btnHist').addEventListener('click', async () => {
      const s = await DB.getMeta('sync', { url: '' });
      if (!s.url) { toast('Primero configura la conexión con la hoja de Google (más abajo).', 4000); return; }
      $('fileHist').click();
    });
    $('fileHist').addEventListener('change', async () => {
      const f = $('fileHist').files[0];
      $('fileHist').value = '';
      if (!f) return;
      const st = $('histStatus');
      $('btnHist').disabled = true;
      try {
        st.textContent = `Leyendo ${f.name}…`;
        const buf = await f.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array', sheets: ['RENDIMIENTOS'] });
        const r = Historico.convertir(wb.SheetNames.length ? wb : XLSX.read(buf, { type: 'array' }), f.name, S.labores);
        if (!r.registros.length) throw new Error('no encontré filas de rendimientos.');
        const areas = Object.entries(r.porArea).map(([a, n]) => `${a}: ${n.toLocaleString('es-CO')}`).join(' · ');
        if (!confirm(`Se enviarán ${r.registros.length.toLocaleString('es-CO')} filas del ${r.desde} al ${r.hasta} a la hoja de Google.\n${areas}\n¿Continuar?`)) { st.textContent = ''; return; }
        await Historico.enviar(r.registros, (n, t) => { st.textContent = `Enviando a la hoja… ${n.toLocaleString('es-CO')} de ${t.toLocaleString('es-CO')} filas`; });
        st.textContent = `Listo: ${r.registros.length.toLocaleString('es-CO')} filas del ${r.desde} al ${r.hasta} quedaron en la hoja (${areas}).${r.omitidas ? ` ${r.omitidas} filas incompletas no se cargaron.` : ''}`;
        toast('Rendimientos históricos cargados. Ya se ven en el dashboard.', 4000);
      } catch (e) {
        st.textContent = `No se pudo cargar: ${e.message}. Lo que alcanzó a enviarse quedó en la hoja; puedes volver a cargar el archivo sin duplicar.`;
      } finally { $('btnHist').disabled = false; }
    });
    const alServidor = async (tipo, datos) => {
      const s = await DB.getMeta('sync', { url: '' });
      if (!s.url || !navigator.onLine) return ' Se subirá a la hoja de Google al conectar la sincronización.';
      try { await Sync.subirCatalogo(tipo, datos); return ' También quedó en el servidor.'; } catch (e) { return ` No se pudo enviar al servidor: ${e.message}`; }
    };
    subir('btnEmp', 'fileEmp', async f => { const r = await importarEmpleados(f); r.nota = await alServidor('empleados', r.todos); return r; },
      r => `Empleados cargados: ${r.activos} activos, ${r.retirados} retirados.${r.nota}`);
    subir('btnLab', 'fileLab', async f => { const r = await importarLabores(f); return { n: r.length, nota: await alServidor('labores', r) }; },
      r => `${r.n} labores cargadas.${r.nota}`);
    subir('btnPlano', 'filePlano', async f => { const r = await importarPlano(f, 'SAN JACINTO'); return { n: r.length, nota: await alServidor('camas', S.camasTodas) }; },
      r => `${r.n} camas cargadas del plano de San Jacinto.${r.nota}`);
    subir('btnPlanoCeja', 'filePlanoCeja', async f => { const r = await importarPlano(f, 'LA CEJA'); return { n: r.length, nota: await alServidor('camas', S.camasTodas) }; },
      r => `${r.n} camas cargadas del plano de La Ceja.${r.nota}`);

    ['fecha', 'fechaHasta', 'hInicio', 'hFin'].forEach(id => $(id).addEventListener('change', pintarRango));

    $('cHorario').addEventListener('change', () => pintarHorario());
    $('horarioForm').addEventListener('input', () => pintarHorario(true));
    $('saveCfg').addEventListener('click', async () => {
      const k = $('cHorario').value;
      S.cfg.horarios = { ...(S.cfg.horarios || {}), [k]: leerHorario() };
      await DB.setMeta('config', S.cfg);
      pintarMinutosDescuento(); recalcular(); pintarAbiertos();
      toast('Horario guardado. Aplica a los registros nuevos y a los que edites.');
    });
    $('resetCfg').addEventListener('click', async () => {
      const k = $('cHorario').value;
      if (S.cfg.horarios) delete S.cfg.horarios[k];
      await DB.setMeta('config', S.cfg);
      pintarHorario(); pintarMinutosDescuento(); recalcular(); pintarAbiertos();
      toast('Horario restaurado.');
    });
    $('saveSync').addEventListener('click', async () => {
      await DB.setMeta('sync', { url: $('cUrl').value.trim(), key: $('cKey').value.trim() });
      $('syncInfo').textContent = 'Probando conexión…';
      const r = await Sync.sincronizar();
      $('syncInfo').textContent = r?.error ? `No se pudo conectar: ${r.error}` : `Conectado. ${r?.enviados || 0} registros enviados y catálogos actualizados.`;
      await cargarCatalogos();
      pintarAjustes();
    });
    $('shareSync').addEventListener('click', mostrarCompartir);
    $('shareHide').addEventListener('click', () => $('shareBox').classList.add('hidden'));
    $('shareCopy').addEventListener('click', async () => {
      try { await navigator.clipboard.writeText($('shareLink').value); toast('Enlace copiado'); }
      catch { $('shareLink').select(); document.execCommand('copy'); toast('Enlace copiado'); }
    });
    $('shareSend').addEventListener('click', () => navigator.share({ title: 'Rendimientos Hydraflora', text: 'Abre este enlace para conectar la app de rendimientos:', url: $('shareLink').value }).catch(() => {}));
    $('limpiarBtn').addEventListener('click', async () => {
      const hasta = $('limpiarHasta').value;
      if (!hasta) { toast('Elige hasta qué día borrar.'); return; }
      const regs = (await DB.allRegistros()).filter(r => r.fecha <= hasta);
      if (!regs.length) { toast('No hay registros hasta ese día en este celular.'); return; }
      const sinEnviar = regs.filter(r => !r.sincronizado && r.estado !== 'abierto').length;
      const hoja = $('limpiarHoja').checked;
      if (!confirm(`¿Borrar ${regs.length} registros de este celular con fecha hasta el ${fechaCorta(hasta)}?${hoja ? ' También se borrarán de la hoja de Google al sincronizar.' : ''}${sinEnviar ? ` ${sinEnviar} todavía no se habían enviado a la hoja.` : ''} No se puede deshacer.`)) return;
      for (const r of regs) await DB.deleteRegistro(r.id);
      if (hoja) await DB.setMeta('borrados', [...new Set([...(await DB.getMeta('borrados', [])), ...regs.map(r => r.id)])]);
      toast(`${regs.length} registros borrados de este celular.`, 4000);
      limpiarFormulario(false); pintarAjustes(); actualizarSyncPill();
      if (hoja) Sync.sincronizar({ catalogos: false });
    });
    $('exportLocal').addEventListener('click', async () => descargarExcel(await filasLocales(), `rendimientos-celular-${hoyStr()}.xlsx`));

    Sync.onCambio(st => { actualizarSyncPill(st); if (st.tipo !== 'sincronizando') { cargarCatalogos(); pintarAbiertos(); } });
  }

  async function iniciar() {
    if ('serviceWorker' in navigator) {
      // Cuando llega una versión nueva de la app, recarga una vez para mostrarla.
      const habiaControlador = !!navigator.serviceWorker.controller;
      let recargado = false;
      navigator.serviceWorker.addEventListener('controllerchange', () => {
        if (!habiaControlador || recargado) return;
        // No recarga si hay un registro a medio llenar: se perdería lo escrito.
        if (S.sel.length || S.labor || $('laborInput').value || $('empInput').value) { toast('Hay una versión nueva de la app. Se verá la próxima vez que la abras.', 4000); return; }
        recargado = true;
        location.reload();
      });
      navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' })
        .then(reg => { document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') reg.update().catch(() => {}); }); })
        .catch(() => {});
    }
    await cargarCatalogos();
    await reenviarUnaVez('lugar-trabajo-2026-10-29');
    await areaRegistrosViejos();
    enlazar();
    $('fecha').value = hoyStr();
    $('hoyFecha').value = hoyStr();
    $('lider').value = await DB.getMeta('lider', '');
    S.area = await DB.getMeta('area', '');
    S.area = Calc.AREA_ANTES[S.area] || S.area;
    filtrarCamas(); llenarBloques();
    $('areaActual').textContent = S.area;
    $('zonaCultivo').classList.toggle('hidden', !Calc.tienePlano(S.area));
    pintarMinutosDescuento();
    limpiarFormulario(false);
    actualizarSyncPill();
    let vista = 'registrar';
    try { vista = localStorage.getItem('vista') || vista; } catch { /* sin almacenamiento */ }
    if (location.hash === '#dashboard') vista = 'dashboard';
    const conectado = await conectarDesdeEnlace();
    // Al abrir, primero se elige el área (queda marcada la última); el enlace del dashboard entra directo.
    mostrar(location.hash === '#dashboard' ? 'dashboard' : conectado || vista === 'registrar' ? 'inicio' : vista);
    if (!conectado) Sync.sincronizar();
  }

  document.addEventListener('DOMContentLoaded', iniciar);
})();
