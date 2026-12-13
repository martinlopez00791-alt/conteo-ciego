// App de conteo ciego — Burriolis Pizza.
// Todo se guarda en el teléfono (localStorage). Al terminar se exporta un Excel con el
// formato que lee `python scripts/inventario.py -s SUC importar-conteo ARCHIVO.xlsx`.
// Si hay servidor (SERVIDOR_URL en config.js, Apps Script + Google Sheets), el conteo
// terminado se envía solo a la oficina:
// Link de sucursal (?suc=humaya): la sucursal queda fija en ese teléfono (?general la quita).
// Sin servidor (lo normal): al terminar se comparte el Excel por WhatsApp/correo a la oficina.
//   - link de sucursal con clave (?suc=humaya&k=CLAVE): envía con su clave y
//     ve "Enviados a la oficina" (solo los suyos, con descarga de Excel);
//   - link general: el administrador envía y entra al panel con su código de 4 dígitos.
(() => {
  'use strict';
  const CLAVE = 'burriolis_conteo_ciego_v1';
  const PRODUCTOS = CATALOGO.productos;
  const AREAS = [...new Set(PRODUCTOS.map((p) => p.area))];
  const $app = document.getElementById('app');

  // ------------------------------------------------------------ datos
  let db = cargar();
  let vista = { pantalla: 'inicio', id: null, filtro: 'Todos' };

  function cargar() {
    try {
      const d = JSON.parse(localStorage.getItem(CLAVE));
      if (d && d.conteos) return d;
    } catch (e) { /* datos dañados: empezar de nuevo */ }
    return { conteos: {}, ultimo: {} };
  }
  function guardar() {
    try { localStorage.setItem(CLAVE, JSON.stringify(db)); }
    catch (e) { aviso('No se pudo guardar en el teléfono'); }
  }

  // ------------------------------------------------------------ utilidades
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const hoyISO = () => {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  };
  const hora = (iso) => iso ? new Date(iso).toLocaleTimeString('es-MX', { hour: '2-digit', minute: '2-digit', hour12: false }) : '';
  const fechaLarga = (f) => {
    const [a, m, d] = f.split('-').map(Number);
    return new Date(a, m - 1, d).toLocaleDateString('es-MX', { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' });
  };
  const slug = (s) => s.normalize('NFKD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, '');

  // "" → null (sin dato); "2,5" o "2.5" → 2.5; texto inválido → NaN
  function num(s) {
    const t = String(s ?? '').trim().replace(/\s/g, '').replace(',', '.');
    if (t === '') return null;
    if (!/^\d*\.?\d*$/.test(t) || t === '.') return NaN;
    return Number(t);
  }
  const redondear = (x) => Math.round(x * 10000) / 10000;
  function fmt(x, p) {
    if (x === null || x === undefined || Number.isNaN(x)) return '—';
    return p && p.entero ? String(x) : x.toLocaleString('es-MX', { maximumFractionDigits: 3 });
  }
  const uniCorta = (p) => (p.unidad === 'pieza' ? 'pza' : p.unidad === 'litro' ? 'L' : p.unidad);
  const MASC = ['galón', 'paquete', 'bulto'];
  // "3 bolsas cerradas", "1 galón cerrado"
  function cerradosTxt(env, n) {
    const pl = n === 1 ? env : env.endsWith('ón') ? env.replace(/ón$/, 'ones') : env + 's';
    return `${n} ${pl} cerrad${MASC.includes(env) ? 'o' : 'a'}${n === 1 ? '' : 's'}`;
  }

  const fechaHora = (iso) => iso ? new Date(iso).toLocaleString('es-MX', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit', hour12: false }) : '';

  // ------------------------------------------------------------ servidor y modo
  const SERVIDOR = (typeof SERVIDOR_URL === 'string' && SERVIDOR_URL) || '';
  const MODO = leerModo();   // {suc, k, nombre} con link de sucursal; null con link general
  let pinSesion = null;      // código del administrador, solo en memoria mientras la app está abierta

  function leerModo() {
    const q = new URLSearchParams(location.search);
    if (q.has('general')) localStorage.removeItem('conteo_modo');   // volver al modo de administrador
    if (q.get('suc')) {
      const nombre = CATALOGO.sucursales.find((x) => slug(x) === q.get('suc'));
      if (nombre) {
        const m = { suc: q.get('suc'), k: q.get('k') || '', nombre };
        localStorage.setItem('conteo_modo', JSON.stringify(m));
        return m;
      }
    }
    try { return JSON.parse(localStorage.getItem('conteo_modo')) || null; } catch (e) { return null; }
  }

  async function api(accion, datos) {
    if (!SERVIDOR) throw new Error('No hay servidor configurado');
    let r;
    try {
      r = await fetch(SERVIDOR, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ accion, ...datos }) });
    } catch (e) { throw new Error('Sin conexión a internet'); }
    if (!r.ok) throw new Error(`El servidor respondió ${r.status}`);
    const j = await r.json();
    if (!j.ok) {
      if (/administrador incorrecto|intentos/.test(j.error || '')) pinSesion = null;
      throw new Error(j.error || 'Error del servidor');
    }
    return j;
  }

  function renglones(c) {
    return PRODUCTOS.map((p) => {
      const it = c.items[p.codigo] || {};
      const t = total(p, it);
      return { n: p.n, codigo: p.codigo, producto: p.producto, unidad: p.unidad, valor: t.valor,
        obs: [it.obs && it.obs.trim(), t.detalle].filter(Boolean).join(' · ') };
    });
  }

  // Envía un conteo terminado. silencioso = reintento automático (sin pedir código ni avisos).
  async function enviarConteo(c, silencioso) {
    if (!SERVIDOR) return false;
    let auth = MODO ? { suc: MODO.suc, k: MODO.k } : pinSesion ? { pin: pinSesion } : null;
    if (!auth) {
      if (silencioso) return false;
      if (!(await pedirPin(`Enviar el conteo de ${c.sucursal} a la oficina`))) return false;
      auth = { pin: pinSesion };
    }
    try {
      const r = await api('enviar', { ...auth, conteo: { id: c.id, sucursal: c.sucursal, fecha: c.fecha,
        inicio: c.inicio, fin: c.fin, conto: c.conto, superviso: c.superviso, catalogo: c.catalogo,
        capturados: capturados(c), items: c.items, renglones: renglones(c) } });
      c.envio = 'enviado';
      c.enviadoEn = new Date().toISOString();
      c.version = r.version;
      c.envioError = null;
      guardar();
      if (!silencioso) aviso('✓ Enviado a la oficina');
      return true;
    } catch (e) {
      c.envio = 'pendiente';
      c.envioError = e.message;
      guardar();
      if (!silencioso) aviso('No se envió: ' + e.message);
      return false;
    }
  }

  let reintentando = false;
  async function reintentarPendientes() {
    if (!SERVIDOR || reintentando) return;
    reintentando = true;
    let alguno = false;
    for (const c of Object.values(db.conteos)) {
      if (c.estado === 'terminado' && c.envio === 'pendiente') alguno = (await enviarConteo(c, true)) || alguno;
    }
    reintentando = false;
    if (alguno && ['inicio', 'revision'].includes(vista.pantalla)) render();
  }

  // Total contado de un producto: {valor (número|null), error (texto|null), detalle}
  function total(p, it) {
    it = it || {};
    if (p.envase) {
      const c = num(it.cerrados), s = num(it.suelto);
      if (Number.isNaN(c) || Number.isNaN(s)) return { valor: null, error: 'Número no válido' };
      if (c === null && s === null) return { valor: null };
      if (c !== null && !Number.isInteger(c)) return { valor: null, error: `Los cerrados van en enteros` };
      const v = redondear((c || 0) * p.envase.cantidad + (s || 0));
      let detalle = '';
      if (c) detalle = `${cerradosTxt(p.envase.nombre, c)} × ${fmt(p.envase.cantidad)} ${uniCorta(p)} + ${fmt(s || 0)} ${uniCorta(p)} abierto`;
      if (p.entero && !Number.isInteger(v)) return { valor: v, error: 'Las piezas van en enteros', detalle };
      return { valor: v, detalle };
    }
    const v = num(it.valor);
    if (Number.isNaN(v)) return { valor: null, error: 'Número no válido' };
    if (v !== null && p.entero && !Number.isInteger(v)) return { valor: v, error: 'Las piezas van en enteros' };
    return { valor: v };
  }
  const capturados = (c) => PRODUCTOS.filter((p) => total(p, c.items[p.codigo]).valor !== null).length;

  let avisoT;
  function aviso(txt) {
    const el = document.getElementById('aviso');
    el.textContent = txt;
    el.classList.add('ver');
    clearTimeout(avisoT);
    avisoT = setTimeout(() => el.classList.remove('ver'), 2200);
  }
  function ir(pantalla, extra = {}) {
    vista = { ...vista, pantalla, ...extra };
    render();
    window.scrollTo(0, 0);
  }

  // ------------------------------------------------------------ pantallas
  function render() {
    ({ inicio, nuevo, captura, revision, ver, panel })[vista.pantalla]();
  }

  function chipLocal(c) {
    if (c.estado !== 'terminado') return '<span class="chip curso">En curso</span>';
    if (c.envio === 'enviado') return '<span class="chip listo">Enviado ✓</span>';
    if (c.envio === 'pendiente') return '<span class="chip curso">Sin enviar</span>';
    return '<span class="chip listo">Terminado</span>';
  }
  function chipRemoto(r) {
    if (r.estado === 'reabierto') return '<span class="chip curso">Reabierto: corregir</span>';
    return '<span class="chip listo">Recibido</span>';
  }

  function inicio() {
    const lista = Object.values(db.conteos).filter((c) => !MODO || c.sucursal === MODO.nombre)
      .sort((a, b) => (b.fecha + b.inicio).localeCompare(a.fecha + a.inicio));
    const enCurso = lista.filter((c) => c.estado !== 'terminado');
    // Con link de sucursal, lo ya enviado se muestra desde la oficina (sección de abajo).
    const conRemotos = SERVIDOR && MODO;
    const listos = lista.filter((c) => c.estado === 'terminado' && !(conRemotos && c.envio === 'enviado'));
    const fila = (c) => `
      <div class="tarjeta conteo-item">
        <button class="info abrir" data-abrir="${c.id}"><b>${esc(c.sucursal)}</b>
          <span>${fechaLarga(c.fecha)} · ${capturados(c)}/${PRODUCTOS.length} productos</span>
          ${chipLocal(c)}</button>
        <button class="eliminar" data-eliminar="${c.id}" aria-label="Eliminar conteo">${c.estado === 'terminado' ? '🔒 ' : ''}Eliminar</button>
      </div>`;
    const nada = !lista.length && !conRemotos;
    $app.innerHTML = `
      <header class="barra"><h1>Conteo ciego<small>${MODO ? 'Sucursal ' + esc(MODO.nombre) : 'Burriolis Pizza'}</small></h1>
        ${SERVIDOR && !MODO ? '<button class="claro" id="panel">Panel</button>' : ''}</header>
      <main>
        ${nada ? `<div class="vacio">Aún no hay conteos en este teléfono.<br>Toca <b>Nuevo conteo</b> para empezar.</div>` : ''}
        ${enCurso.length ? `<h2>En curso</h2>${enCurso.map(fila).join('')}` : ''}
        ${listos.length ? `<h2>${conRemotos ? 'Terminados sin enviar' : 'Terminados'}</h2>${listos.slice(0, 30).map(fila).join('')}` : ''}
        ${conRemotos ? `<h2>Enviados a la oficina</h2><div id="remotos"><div class="vacio">Cargando…</div></div>` : ''}
        <p style="text-align:center;color:var(--suave);font-size:12px;margin-top:24px">
          ${PRODUCTOS.length} productos · catálogo ${CATALOGO_VERSION}${SERVIDOR ? ' · conectada a la oficina' : ''}</p>
      </main>
      <div class="fijo-abajo"><button class="boton" id="nuevo">＋ Nuevo conteo</button></div>`;
    $app.querySelector('#nuevo').onclick = () => ir('nuevo');
    const bp = $app.querySelector('#panel');
    if (bp) bp.onclick = async () => { if (pinSesion || (await pedirPin('Panel de administrador'))) ir('panel', { panel: null }); };
    $app.querySelectorAll('[data-abrir]').forEach((b) => {
      b.onclick = () => {
        const c = db.conteos[b.dataset.abrir];
        ir(c.estado === 'terminado' ? 'revision' : 'captura', { id: c.id, filtro: 'Todos' });
      };
    });
    $app.querySelectorAll('[data-eliminar]').forEach((b) => {
      b.onclick = () => eliminar(db.conteos[b.dataset.eliminar]);
    });
    if (conRemotos) cargarRemotos(lista.filter((c) => c.estado === 'terminado' && c.envio === 'enviado'), fila);
  }

  async function cargarRemotos(enviadosLocales, fila) {
    const cont = () => $app.querySelector('#remotos');
    try {
      const r = await api('listar', { suc: MODO.suc, k: MODO.k });
      if (!cont()) return;
      cont().innerHTML = r.conteos.length ? r.conteos.map((x, i) => `
        <button class="tarjeta conteo-item remoto" data-remoto="${i}">
          <div class="info"><b>${fechaLarga(x.fecha)}</b>
            <span>${esc(x.conto || 'Sin nombre')} · ${x.capturados}/${PRODUCTOS.length} productos · recibido ${fechaHora(x.recibido)}</span>
            ${chipRemoto(x)}</div>
        </button>`).join('') : '<div class="vacio">Todavía no hay conteos enviados.</div>';
      cont().querySelectorAll('[data-remoto]').forEach((b) => {
        b.onclick = () => ir('ver', { remoto: r.conteos[b.dataset.remoto], origen: 'inicio' });
      });
    } catch (e) {
      if (!cont()) return;
      cont().innerHTML = `<div class="alerta gris">No se pudo consultar la oficina (${esc(e.message)}).</div>` +
        enviadosLocales.map(fila).join('');
      cont().querySelectorAll('[data-abrir]').forEach((b) => {
        b.onclick = () => ir('revision', { id: b.dataset.abrir });
      });
      cont().querySelectorAll('[data-eliminar]').forEach((b) => {
        b.onclick = () => eliminar(db.conteos[b.dataset.eliminar]);
      });
    }
  }

  // ------------------------------------------------------------ administrador
  // Reabrir o eliminar un conteo TERMINADO pide el código de administrador de 4 dígitos.
  // Solo se guarda su huella SHA-256 (ADMIN_PIN_HASH, en productos.js).
  async function huella(pin) {
    const b = await crypto.subtle.digest('SHA-256', new TextEncoder().encode('burriolis-conteo:' + pin));
    return [...new Uint8Array(b)].map((x) => x.toString(16).padStart(2, '0')).join('');
  }

  function pedirPin(titulo) {
    return new Promise((resolver) => {
      if (typeof ADMIN_PIN_HASH === 'undefined' || !ADMIN_PIN_HASH) {
        aviso('Falta configurar el código de administrador');
        return resolver(false);
      }
      const bloqueo = Number(localStorage.getItem('conteo_pin_bloqueo') || 0);
      if (Date.now() < bloqueo) {
        aviso(`Demasiados intentos. Espera ${Math.ceil((bloqueo - Date.now()) / 1000)} s`);
        return resolver(false);
      }
      const capa = document.createElement('div');
      capa.className = 'modal';
      capa.innerHTML = `
        <div class="caja" role="dialog" aria-modal="true">
          <b>${esc(titulo)}</b>
          <p>Escribe el código de administrador</p>
          <input class="pin" type="password" inputmode="numeric" pattern="[0-9]*" maxlength="4" autocomplete="off" aria-label="Código de administrador">
          <div class="pin-error"></div>
          <div class="botones"><button class="boton sec" data-no>Cancelar</button><button class="boton" data-si>Aceptar</button></div>
        </div>`;
      document.body.appendChild(capa);
      const inp = capa.querySelector('.pin');
      const err = capa.querySelector('.pin-error');
      const cerrar = (ok) => { capa.remove(); resolver(ok); };
      const revisar = async () => {
        if (!/^\d{4}$/.test(inp.value)) { err.textContent = 'Son 4 dígitos'; return; }
        if (await huella(inp.value) === ADMIN_PIN_HASH) {
          localStorage.removeItem('conteo_pin_fallos');
          pinSesion = inp.value;
          return cerrar(inp.value);
        }
        const fallos = Number(localStorage.getItem('conteo_pin_fallos') || 0) + 1;
        localStorage.setItem('conteo_pin_fallos', fallos);
        inp.value = '';
        if (fallos >= 5) {
          localStorage.setItem('conteo_pin_bloqueo', Date.now() + 5 * 60 * 1000);
          localStorage.removeItem('conteo_pin_fallos');
          aviso('Código incorrecto 5 veces. Bloqueado 5 minutos');
          return cerrar(false);
        }
        err.textContent = `Código incorrecto (${5 - fallos} intentos más)`;
      };
      inp.addEventListener('input', () => {
        inp.value = inp.value.replace(/\D/g, '').slice(0, 4);
        err.textContent = '';
        if (inp.value.length === 4) revisar();
      });
      inp.addEventListener('keydown', (e) => { if (e.key === 'Enter') revisar(); });
      capa.querySelector('[data-si]').onclick = revisar;
      capa.querySelector('[data-no]').onclick = () => cerrar(false);
      setTimeout(() => inp.focus(), 50);
    });
  }

  async function eliminar(c) {
    if (!c) return;
    const terminado = c.estado === 'terminado';
    if (terminado && !(await pedirPin(`Eliminar conteo de ${c.sucursal} del ${c.fecha}`))) return;
    if (!confirm(`¿Eliminar el conteo de ${c.sucursal} del ${c.fecha}?${terminado ? '\n\nSi ya enviaste el Excel, esa copia no se borra.' : ''}\n\nEsto no se puede deshacer.`)) return;
    delete db.conteos[c.id];
    guardar();
    aviso('Conteo eliminado');
    ir('inicio');
  }

  async function reabrir(c) {
    if (!(await pedirPin(`Reabrir conteo de ${c.sucursal} del ${c.fecha}`))) return;
    c.estado = 'en_curso';
    c.reabierto = new Date().toISOString();
    guardar();
    aviso('Conteo reabierto: corrige y vuelve a terminar');
    ir('captura', { id: c.id, filtro: 'Todos' });
  }

  function nuevo() {
    const u = db.ultimo || {};
    $app.innerHTML = `
      <header class="barra"><button id="volver">‹</button><h1>Nuevo conteo</h1></header>
      <main>
        <div class="tarjeta">
          <label class="campo">Sucursal
            ${MODO ? `<select id="suc" disabled><option selected>${esc(MODO.nombre)}</option></select>`
              : `<select id="suc"><option value="">Elige la sucursal…</option>
              ${CATALOGO.sucursales.map((s) => `<option ${s === u.sucursal ? 'selected' : ''}>${esc(s)}</option>`).join('')}
            </select>`}</label>
          <label class="campo">Fecha del conteo<input type="date" id="fecha" value="${hoyISO()}"></label>
          <label class="campo">Contó (nombre)<input id="conto" autocomplete="name" value="${esc(u.conto || '')}" placeholder="Quién cuenta"></label>
          <label class="campo" style="margin-bottom:0">Supervisó (nombre)<input id="sup" value="${esc(u.superviso || '')}" placeholder="Quién supervisa"></label>
        </div>
        ${MODO && !SERVIDOR ? '<div class="alerta gris">Al terminar, la app arma el Excel del conteo para que lo mandes a la oficina por WhatsApp o correo.</div>' : ''}
        <div class="alerta gris">La hora de inicio se anota al empezar y la de fin al terminar.
          No se muestra lo que marca el sistema: cuenta solo lo que hay físicamente.</div>
      </main>
      <div class="fijo-abajo"><button class="boton" id="empezar">Empezar a contar</button></div>`;
    $app.querySelector('#volver').onclick = () => ir('inicio');
    $app.querySelector('#empezar').onclick = () => {
      const sucursal = $app.querySelector('#suc').value;
      const fecha = $app.querySelector('#fecha').value;
      const conto = $app.querySelector('#conto').value.trim();
      const superviso = $app.querySelector('#sup').value.trim();
      if (!sucursal) return aviso('Elige la sucursal');
      if (!fecha) return aviso('Pon la fecha');
      const repetido = Object.values(db.conteos).find((c) => c.sucursal === sucursal && c.fecha === fecha);
      if (repetido && confirm(`Ya hay un conteo de ${sucursal} del ${fecha} en este teléfono. ¿Abrir ese en lugar de crear otro?\n\n(Cancelar = crear uno nuevo de todos modos)`)) {
        return ir(repetido.estado === 'terminado' ? 'revision' : 'captura', { id: repetido.id, filtro: 'Todos' });
      }
      const id = `${slug(sucursal)}_${fecha}_${Date.now().toString(36)}`;
      db.conteos[id] = { id, sucursal, fecha, conto, superviso, inicio: new Date().toISOString(), fin: null,
        estado: 'en_curso', catalogo: CATALOGO_VERSION, items: {} };
      db.ultimo = { sucursal, conto, superviso };
      guardar();
      ir('captura', { id, filtro: 'Todos' });
    };
  }

  function captura() {
    const c = db.conteos[vista.id];
    if (!c) return ir('inicio');
    const conteoArea = (a) => PRODUCTOS.filter((p) => p.area === a);
    const faltan = () => PRODUCTOS.filter((p) => total(p, c.items[p.codigo]).valor === null);
    const visibles = vista.filtro === 'Todos' ? PRODUCTOS
      : vista.filtro === 'Faltan' ? faltan() : conteoArea(vista.filtro);

    const tarjeta = (p) => {
      const it = c.items[p.codigo] || {};
      const u = uniCorta(p);
      const dec = p.entero ? 'numeric' : 'decimal';
      const entradas = p.envase
        ? `<label class="entrada"><small>${esc(cerradosTxt(p.envase.nombre, 2).slice(2).replace(/^./, (x) => x.toUpperCase()))}</small>
             <input class="num-in" data-c="${p.codigo}" data-k="cerrados" inputmode="numeric" enterkeyhint="next" value="${esc(it.cerrados ?? '')}" placeholder="0"></label>
           <label class="entrada"><small>Abierto (${u})</small>
             <input class="num-in" data-c="${p.codigo}" data-k="suelto" inputmode="${dec}" enterkeyhint="next" value="${esc(it.suelto ?? '')}" placeholder="0"></label>`
        : `<label class="entrada"><small>Cantidad (${u})</small>
             <input class="num-in" data-c="${p.codigo}" data-k="valor" inputmode="${dec}" enterkeyhint="next" value="${esc(it.valor ?? '')}" placeholder="—"></label>`;
      return `
        <div class="prod" data-prod="${p.codigo}">
          <div class="cab"><span class="num">${p.n}</span><span class="nom">${esc(p.producto)}</span><span class="uni">${u}</span></div>
          ${p.como ? `<div class="como">${esc(p.como)}</div>` : ''}
          <div class="entradas">${entradas}<button class="cero" data-cero="${p.codigo}">No hay</button></div>
          <div class="total" data-total="${p.codigo}"></div>
          ${it.obs ? '' : `<button class="obs-btn" data-obsbtn="${p.codigo}">＋ Observación</button>`}
          <input class="obs" data-c="${p.codigo}" data-k="obs" value="${esc(it.obs ?? '')}" placeholder="Observación" ${it.obs ? '' : 'hidden'}>
        </div>`;
    };

    const chips = ['Todos', ...AREAS, 'Faltan'].map((f) => {
      const n = f === 'Todos' ? PRODUCTOS.length : f === 'Faltan' ? faltan().length : conteoArea(f).length;
      return `<button class="${vista.filtro === f ? 'activo' : ''}" data-filtro="${esc(f)}">${esc(f)}<em>${n}</em></button>`;
    }).join('');

    $app.innerHTML = `
      <header class="barra" id="cab"><button id="volver">‹</button>
        <h1>${esc(c.sucursal)}<small>${fechaLarga(c.fecha)} · inicio ${hora(c.inicio)}</small></h1>
        <button class="claro" id="revisar">Revisar</button></header>
      <div class="progreso" id="prog">
        <div class="linea"><span>Capturados <b id="n-cap"></b></span><span id="n-faltan"></span></div>
        <div class="barra-prog"><i id="barra"></i></div>
        <div class="filtros">${chips}</div>
      </div>
      <main>
        ${visibles.length ? visibles.map(tarjeta).join('') : `<div class="vacio">✓ No falta ningún producto.</div>`}
      </main>
      <div class="fijo-abajo"><button class="boton" id="revisar2">Revisar y terminar</button></div>`;

    $app.querySelector('#prog').style.top = $app.querySelector('#cab').offsetHeight + 'px';
    PRODUCTOS.forEach((p) => pintarTotal(c, p));
    pintarProgreso(c);

    $app.querySelector('#volver').onclick = () => ir('inicio');
    $app.querySelector('#revisar').onclick = $app.querySelector('#revisar2').onclick = () => ir('revision');
    $app.querySelectorAll('[data-filtro]').forEach((b) => { b.onclick = () => ir('captura', { filtro: b.dataset.filtro }); });

    const entradas = [...$app.querySelectorAll('input.num-in')];
    $app.querySelectorAll('input[data-c]').forEach((inp) => {
      inp.addEventListener('input', () => {
        const it = (c.items[inp.dataset.c] = c.items[inp.dataset.c] || {});
        it[inp.dataset.k] = inp.value;
        guardar();
        const p = PRODUCTOS.find((x) => x.codigo === inp.dataset.c);
        pintarTotal(c, p);
        pintarProgreso(c);
      });
      if (inp.classList.contains('num-in')) {
        inp.addEventListener('keydown', (e) => {
          if (e.key !== 'Enter') return;
          e.preventDefault();
          const sig = entradas[entradas.indexOf(inp) + 1];
          if (sig) sig.focus(); else inp.blur();
        });
        inp.addEventListener('focus', () => inp.select());
      }
    });
    $app.querySelectorAll('[data-cero]').forEach((b) => {
      b.onclick = () => {
        const p = PRODUCTOS.find((x) => x.codigo === b.dataset.cero);
        const it = (c.items[p.codigo] = c.items[p.codigo] || {});
        if (p.envase) { it.cerrados = '0'; it.suelto = '0'; } else { it.valor = '0'; }
        guardar();
        const card = b.closest('.prod');
        card.querySelectorAll('input.num-in').forEach((i) => { i.value = '0'; });
        pintarTotal(c, p);
        pintarProgreso(c);
      };
    });
    $app.querySelectorAll('[data-obsbtn]').forEach((b) => {
      b.onclick = () => {
        const inp = b.parentElement.querySelector('input.obs');
        inp.hidden = false; b.remove(); inp.focus();
      };
    });
  }

  function pintarTotal(c, p) {
    const el = $app.querySelector(`[data-total="${p.codigo}"]`);
    if (!el) return;
    const card = el.closest('.prod');
    const t = total(p, c.items[p.codigo]);
    card.classList.toggle('hecho', t.valor !== null && !t.error);
    card.classList.toggle('error', !!t.error);
    card.querySelectorAll('input.num-in').forEach((i) => i.classList.toggle('mal', Number.isNaN(num(i.value))));
    if (t.error) el.innerHTML = `<span style="color:#c0392b">⚠ ${esc(t.error)}</span>`;
    else if (p.envase && t.valor !== null) el.innerHTML = `Total: <b>${fmt(t.valor, p)} ${uniCorta(p)}</b>`;
    else el.innerHTML = '';
  }
  function pintarProgreso(c) {
    const n = capturados(c);
    const cap = $app.querySelector('#n-cap');
    if (!cap) return;
    cap.textContent = `${n} de ${PRODUCTOS.length}`;
    $app.querySelector('#n-faltan').textContent = n === PRODUCTOS.length ? '✓ Completo' : `Faltan ${PRODUCTOS.length - n}`;
    $app.querySelector('#barra').style.width = (100 * n / PRODUCTOS.length) + '%';
  }

  // Tabla de productos de un conteo (local o recibido de la oficina)
  function tablaConteo(c) {
    const filas = PRODUCTOS.map((p) => ({ p, t: total(p, (c.items || {})[p.codigo]) }));
    let html = '', areaAnt = '';
    for (const { p, t } of filas) {
      if (p.area !== areaAnt) { html += `<tr class="area"><td colspan="2">${esc(p.area)}</td></tr>`; areaAnt = p.area; }
      const obs = ((c.items || {})[p.codigo] || {}).obs;
      html += `<tr class="${t.valor === null || t.error ? 'falta' : ''}" data-ir="${p.area}">
        <td>${p.n}. ${esc(p.producto)}${t.detalle ? `<br><small style="color:var(--suave)">${esc(t.detalle)}</small>` : ''}${obs ? `<br><small style="color:var(--suave)">“${esc(obs)}”</small>` : ''}${t.error ? `<br><small>⚠ ${esc(t.error)}</small>` : ''}</td>
        <td class="v">${t.valor === null ? 'Sin dato' : `${fmt(t.valor, p)} ${uniCorta(p)}`}</td></tr>`;
    }
    return { html, faltan: filas.filter((f) => f.t.valor === null), errores: filas.filter((f) => f.t.error) };
  }
  function datosConteo(c) {
    return `<div class="tarjeta"><dl class="datos">
          <dt>Sucursal</dt><dd>${esc(c.sucursal)}</dd>
          <dt>Fecha</dt><dd>${esc(c.fecha)}</dd>
          <dt>Horario</dt><dd>${hora(c.inicio)} – ${c.fin ? hora(c.fin) : '(al terminar)'}</dd>
          <dt>Contó</dt><dd>${esc(c.conto || '—')}</dd>
          <dt>Supervisó</dt><dd>${esc(c.superviso || '—')}</dd>
        </dl></div>`;
  }

  function revision() {
    const c = db.conteos[vista.id];
    if (!c) return ir('inicio');
    const { html: tabla, faltan, errores } = tablaConteo(c);
    const terminado = c.estado === 'terminado';
    let envio = '';
    if (terminado && SERVIDOR) {
      envio = c.envio === 'enviado'
        ? `<div class="alerta verde"><b>✓ Enviado a la oficina</b> ${fechaHora(c.enviadoEn)}${c.version > 1 ? ` (versión ${c.version})` : ''}</div>`
        : `<div class="alerta amarilla"><b>Falta enviar a la oficina.</b> Se envía solo cuando haya internet.${c.envioError ? `<br><small>${esc(c.envioError)}</small>` : ''}
            <button class="boton sec" id="reenviar" style="margin-top:10px">Enviar ahora</button></div>`;
    }
    $app.innerHTML = `
      <header class="barra"><button id="volver">‹</button>
        <h1>${terminado ? 'Conteo terminado' : 'Revisar conteo'}<small>${esc(c.sucursal)} · ${fechaLarga(c.fecha)}</small></h1></header>
      <main>
        ${envio}
        ${faltan.length ? `<div class="alerta roja"><b>Faltan ${faltan.length} productos.</b> Si no hay, anota 0 (botón “No hay”); los que queden sin dato no se toman en cuenta.</div>` : ''}
        ${errores.length ? `<div class="alerta roja"><b>${errores.length} con error</b>: ${errores.map((f) => esc(f.p.producto)).join(', ')}</div>` : ''}
        ${!faltan.length && !errores.length ? `<div class="alerta verde"><b>✓ Los ${PRODUCTOS.length} productos tienen dato.</b></div>` : ''}
        ${datosConteo(c)}
        <div class="tarjeta"><table class="rev">${tabla}</table></div>
        ${terminado ? `<h2>Administrador</h2>
          <div class="tarjeta">
            <p style="margin:0 0 12px;color:var(--suave);font-size:14px">Para reabrir o eliminar un conteo terminado se pide el código de administrador.</p>
            <button class="boton sec" id="reabrir">🔒 Reabrir para recontar o corregir</button>
            <button class="boton peligro" id="borrar">🔒 Eliminar conteo</button>
          </div>` : `<button class="boton peligro" id="borrar" style="margin-top:10px">Eliminar este conteo</button>`}
      </main>
      <div class="fijo-abajo">
        <button class="boton" id="exportar">${terminado ? (SERVIDOR ? 'Descargar Excel' : 'Enviar Excel otra vez')
          : (SERVIDOR ? 'Terminar y enviar a la oficina' : 'Terminar y enviar Excel')}</button>
      </div>`;

    $app.querySelector('#volver').onclick = () => ir(terminado ? 'inicio' : 'captura');
    if (!terminado) {
      $app.querySelectorAll('[data-ir]').forEach((tr) => { tr.onclick = () => ir('captura', { filtro: tr.dataset.ir }); });
    }
    const re = $app.querySelector('#reabrir');
    if (re) re.onclick = () => reabrir(c);
    $app.querySelector('#borrar').onclick = () => eliminar(c);
    const rv = $app.querySelector('#reenviar');
    if (rv) rv.onclick = async () => { rv.disabled = true; rv.textContent = 'Enviando…'; await enviarConteo(c); render(); };
    $app.querySelector('#exportar').onclick = async () => {
      if (errores.length) return aviso('Corrige los productos con error primero');
      if (!terminado) {
        if (faltan.length && !confirm(`Faltan ${faltan.length} productos sin dato. ¿Terminar de todos modos?`)) return;
        c.fin = new Date().toISOString();
        c.estado = 'terminado';
        guardar();
        if (SERVIDOR) {
          c.envio = 'pendiente';
          guardar();
          render();
          await enviarConteo(c);
          return render();
        }
      }
      await compartir(c);
      render();
    };
  }

  // ------------------------------------------------------------ conteo recibido por la oficina
  function ver() {
    const r = vista.remoto;
    if (!r) return ir('inicio');
    const admin = vista.origen === 'panel';
    const { html, faltan } = tablaConteo(r);
    $app.innerHTML = `
      <header class="barra"><button id="volver">‹</button>
        <h1>${esc(r.sucursal)}<small>${fechaLarga(r.fecha)} · ${r.estado === 'reabierto' ? 'reabierto' : 'recibido'}</small></h1></header>
      <main>
        ${r.estado === 'reabierto' ? `<div class="alerta amarilla"><b>La oficina reabrió este conteo.</b> ${admin ? 'La sucursal puede corregirlo y volver a enviarlo.' : 'Corrígelo y vuelve a enviarlo.'}</div>` : ''}
        <div class="alerta gris">Recibido ${fechaHora(r.recibido)}${r.version > 1 ? ` · versión ${r.version}` : ''}${r.enviado_por === 'administrador' ? ' · enviado por el administrador' : ''} · ${r.capturados}/${PRODUCTOS.length} productos${faltan.length ? ` (faltan ${faltan.length})` : ''}</div>
        ${datosConteo(r)}
        <div class="tarjeta"><table class="rev">${html}</table></div>
        ${admin ? `<h2>Administrador</h2><div class="tarjeta">
            ${r.estado !== 'reabierto' ? '<button class="boton sec" id="r-reabrir">Reabrir para que la sucursal corrija</button>' : ''}
            <button class="boton peligro" id="r-eliminar">Eliminar conteo</button></div>` : ''}
        ${!admin && r.estado === 'reabierto' ? '<button class="boton sec" id="r-corregir">Corregir este conteo</button>' : ''}
      </main>
      <div class="fijo-abajo"><button class="boton" id="r-excel">Descargar Excel</button></div>`;
    $app.querySelector('#volver').onclick = () => ir(admin ? 'panel' : 'inicio');
    $app.querySelector('#r-excel').onclick = () => compartir(r);
    const accion = async (nombre, pregunta, hecho) => {
      if (!confirm(pregunta)) return;
      try {
        await api(nombre, { pin: pinSesion, id: r.id });
        aviso(hecho);
        ir('panel', { panel: null });
      } catch (e) { aviso(e.message); if (!pinSesion) ir('inicio'); }
    };
    const re = $app.querySelector('#r-reabrir');
    if (re) re.onclick = () => accion('admin_reabrir', `¿Reabrir el conteo de ${r.sucursal} del ${r.fecha}? La sucursal podrá corregirlo y reenviarlo.`, 'Conteo reabierto');
    const el = $app.querySelector('#r-eliminar');
    if (el) el.onclick = () => accion('admin_eliminar', `¿Eliminar el conteo de ${r.sucursal} del ${r.fecha}? Queda registrado en la hoja como eliminado.`, 'Conteo eliminado');
    const co = $app.querySelector('#r-corregir');
    if (co) co.onclick = () => {
      db.conteos[r.id] = { id: r.id, sucursal: r.sucursal, fecha: r.fecha, conto: r.conto, superviso: r.superviso,
        inicio: r.inicio, fin: null, estado: 'en_curso', catalogo: r.catalogo, items: r.items || {}, envio: null };
      guardar();
      ir('captura', { id: r.id, filtro: 'Todos' });
    };
  }

  // ------------------------------------------------------------ panel del administrador
  async function panel() {
    if (!pinSesion) return ir('inicio');
    $app.innerHTML = `
      <header class="barra"><button id="volver">‹</button><h1>Panel de administrador<small>Conteos recibidos</small></h1>
        <button class="claro" id="actualizar">Actualizar</button></header>
      <main id="panel-main"><div class="vacio">Cargando…</div></main>`;
    $app.querySelector('#volver').onclick = () => ir('inicio');
    $app.querySelector('#actualizar').onclick = () => ir('panel', { panel: null });
    let d = vista.panel;
    if (!d) {
      try {
        d = await api('admin_listar', { pin: pinSesion });
        vista.panel = d;
      } catch (e) {
        aviso(e.message);
        return ir('inicio');
      }
    }
    const main = $app.querySelector('#panel-main');
    if (!main) return;
    const filtro = vista.filtroSuc || '';
    const ultimo = {};
    d.conteos.forEach((c) => { if (!ultimo[c.sucursal] || c.fecha > ultimo[c.sucursal].fecha) ultimo[c.sucursal] = c; });
    const lista = d.conteos.filter((c) => !filtro || c.sucursal === filtro);
    main.innerHTML = `
      <h2>Último conteo por sucursal</h2>
      <div class="resumen">${CATALOGO.sucursales.map((s) => `
        <button class="${filtro === s ? 'activo' : ''}" data-suc="${esc(s)}"><b>${esc(s)}</b>
          <span>${ultimo[s] ? fechaLarga(ultimo[s].fecha) : 'Sin conteos'}</span></button>`).join('')}</div>
      <h2>${filtro ? 'Conteos de ' + esc(filtro) : 'Todos los conteos'} (${lista.length})
        ${filtro ? '<button class="quitar" id="todas">Ver todas</button>' : ''}</h2>
      ${lista.length ? lista.map((c) => `
        <button class="tarjeta conteo-item remoto" data-id="${esc(c.id)}">
          <div class="info"><b>${esc(c.sucursal)} · ${fechaLarga(c.fecha)}</b>
            <span>${esc(c.conto || 'Sin nombre')} · ${c.capturados}/${PRODUCTOS.length} · recibido ${fechaHora(c.recibido)}${c.version > 1 ? ` · versión ${c.version}` : ''}</span>
            ${chipRemoto(c).replace('Reabierto: corregir', 'Reabierto')}</div>
        </button>`).join('') : '<div class="vacio">No hay conteos.</div>'}
      <h2>Links de sucursales</h2>
      <div class="tarjeta">
        <p style="margin:0 0 10px;color:var(--suave);font-size:14px">Cada sucursal usa su propio link. No los compartas fuera de cada sucursal.</p>
        ${d.links.map((l, i) => `<div class="link-suc"><b>${esc(l.sucursal)}</b>
          <button data-copiar="${i}">Copiar</button><button data-compartir="${i}">Enviar</button></div>`).join('')}
      </div>`;
    main.querySelectorAll('[data-suc]').forEach((b) => {
      b.onclick = () => { vista.filtroSuc = filtro === b.dataset.suc ? '' : b.dataset.suc; panel(); window.scrollTo(0, 0); };
    });
    const todas = main.querySelector('#todas');
    if (todas) todas.onclick = () => { vista.filtroSuc = ''; panel(); };
    main.querySelectorAll('[data-id]').forEach((b) => {
      b.onclick = () => ir('ver', { remoto: d.conteos.find((c) => c.id === b.dataset.id), origen: 'panel' });
    });
    main.querySelectorAll('[data-copiar]').forEach((b) => {
      b.onclick = async () => {
        try { await navigator.clipboard.writeText(d.links[b.dataset.copiar].link); aviso('Link copiado'); }
        catch (e) { prompt('Copia el link:', d.links[b.dataset.copiar].link); }
      };
    });
    main.querySelectorAll('[data-compartir]').forEach((b) => {
      b.onclick = async () => {
        const l = d.links[b.dataset.compartir];
        const texto = `Link para el conteo ciego de ${l.sucursal}. Ábrelo en el celular y agrégalo a la pantalla de inicio:`;
        if (navigator.share) { try { await navigator.share({ title: 'Conteo ciego ' + l.sucursal, text: texto, url: l.link }); } catch (e) { /* cancelado */ } }
        else { try { await navigator.clipboard.writeText(texto + ' ' + l.link); aviso('Mensaje copiado'); } catch (e) { prompt('Copia el link:', l.link); } }
      };
    });
  }

  // ------------------------------------------------------------ Excel
  function excel(c) {
    const filas = [
      [{ v: 'Burriolis Pizza — Conteo físico ciego', b: true }],
      ['Sucursal:', c.sucursal],
      ['Fecha:', c.fecha],
      ['Hora de inicio y fin:', `${hora(c.inicio)} – ${hora(c.fin)}`],
      ['Contó (nombre):', c.conto || ''],
      ['Supervisó (nombre):', c.superviso || ''],
      ['Capturado con:', `App de conteo ciego (catálogo ${c.catalogo || CATALOGO_VERSION})`],
      [],
      ['#', 'Código', 'Producto', 'Área', 'Unidad', 'Cómo contar', 'Conteo físico', 'Observaciones'].map((v) => ({ v, b: true })),
    ];
    for (const p of PRODUCTOS) {
      const it = (c.items || {})[p.codigo] || {};
      const t = total(p, it);
      const obs = [it.obs && it.obs.trim(), t.detalle].filter(Boolean).join(' · ');
      filas.push([p.n, Number(p.codigo), p.producto, p.area, p.unidad, p.como,
        t.valor === null ? '' : t.valor, obs]);
    }
    return XLSX_MIN.crear([{ nombre: 'Conteo', filas, anchos: [5, 10, 30, 18, 8, 50, 14, 40] }]);
  }

  async function compartir(c) {
    const nombre = `conteo_${c.fecha}_${slug(c.sucursal)}.xlsx`;
    const blob = excel(c);
    const archivo = new File([blob], nombre, { type: blob.type });
    if (navigator.canShare && navigator.canShare({ files: [archivo] })) {
      try {
        await navigator.share({ files: [archivo], title: nombre, text: `Conteo ciego ${c.sucursal} ${c.fecha}` });
        return;
      } catch (e) {
        if (e.name === 'AbortError') return;
      }
    }
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = nombre;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
    aviso('Excel descargado');
  }

  // ------------------------------------------------------------ arranque
  window.addEventListener('beforeunload', guardar);
  if ('serviceWorker' in navigator && location.protocol.startsWith('http')) {
    navigator.serviceWorker.register('sw.js').catch(() => {});
  }
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
  render();
  reintentarPendientes();
  window.addEventListener('online', reintentarPendientes);
  window.__conteo = { excel: (id) => excel(db.conteos[id]), db: () => db };
})();
