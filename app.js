/* Toma de inventario · F4.0 — servidor Supabase (Fase 3c). Datos pegados desde Excel; sin Google Sheets. */
(function () {
  'use strict';
  var CFG = window.CONFIG, VERSION = 'F4.25';
  var S = { ses: null, vista: 'login', datos: null, tab: null, zona: null, adminTab: 'avance', usuarios: null, historial: null,
            informe: null, modoCarga: 'normal', pegado: '', pegadoBarras: '', nombreToma: '', ocupado: false, lentos: 0, errCarga: '', online: navigator.onLine, aviso: '', filtroHist: '' };
  var $app = document.getElementById('app'), $capa = document.getElementById('capa'), $aviso = document.getElementById('aviso');

  // ---------- utilidades ----------
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function ls(k, v) {
    try { if (v === undefined) return localStorage.getItem(k); if (v === null) localStorage.removeItem(k); else localStorage.setItem(k, v); } catch (e) { return null; }
  }
  function fecha(iso) {
    if (!iso) return '—'; var d = new Date(iso); if (isNaN(d)) return String(iso);
    return d.toLocaleString('es-PE', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit', hour12: false });
  }
  function hace(iso) {
    if (!iso) return ''; var m = Math.round((Date.now() - new Date(iso).getTime()) / 60000);
    if (isNaN(m)) return ''; if (m < 1) return 'hace un momento'; if (m < 60) return 'hace ' + m + ' min';
    var h = Math.floor(m / 60); return h < 24 ? 'hace ' + h + ' h' : 'hace ' + Math.floor(h / 24) + ' d';
  }
  function toast(msg) {
    $aviso.textContent = msg; $aviso.className = 'on'; clearTimeout(toast.t); toast.t = setTimeout(function () { $aviso.className = ''; }, 3600);
  }
  function cargando() {
    if (S.errCarga) return '<div class="vacio"><h2>No se pudo conectar</h2><p>' + esc(S.errCarga) + '</p><button class="btn rel" data-a="recargar">Reintentar</button></div>';
    return '<div class="centro"><span class="cargando" role="img" aria-label="Cargando"></span><div style="margin-top:10px">Cargando…</div></div>'; }
  function esActivo(v) { return v === true || String(v).toLowerCase() === 'true'; }

  // ---------- comunicación con el servicio ----------
  var LECTURAS = { cruces: 1, datosAjuste: 1, avance: 1, cambiosUnidad: 1, articulos: 1, posicionesUnidad: 1, yo: 1, listarUnidades: 1, listarUsuarios: 1, historial: 1, validarDatos: 1, listarTomas: 1, excelToma: 1, paqueteToma: 1 };
  var ESPERAS = [2000, 4000, 8000];            // pausas entre reintentos de lecturas (servidor dormido o celular sin red aún)
  function espera(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  function pintarEstado() { var e = document.getElementById('estado'); if (e) e.className = S.lentos > 0 ? 'on' : ''; }
  // Una petición. Reintenta sola: "ocupado" (el servidor no hizo nada, es seguro) y lecturas que no llegaron.
  // Las escrituras que no llegan NO se repiten a ciegas: podrían haberse hecho ya.
  function intento(accion, p, n) {
    var body = { accion: accion, token: S.ses ? S.ses.token : undefined };
    for (var k in (p || {})) body[k] = p[k];
    var ctl = ('AbortController' in window) ? new AbortController() : null, to = setTimeout(function () { if (ctl) ctl.abort(); }, 30000);
    return fetch(CFG.API_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(body), signal: ctl ? ctl.signal : undefined, redirect: 'follow' })
      .then(function (r) { return r.json(); })
      .then(function (j) {
        clearTimeout(to); S.online = true;
        if (j && j.error === 'ocupado' && n < 2) return espera(1500 * (n + 1)).then(function () { return intento(accion, p, n + 1); });
        if (j && accion !== 'login' && (j.error === 'sin_sesion' || j.error === 'sesion_vencida' || j.error === 'inactivo')) { salirLocal(j.mensaje); }
        return j || { ok: false, mensaje: 'Respuesta vacía.' };
      })
      .catch(function () {
        clearTimeout(to);
        if (LECTURAS[accion] && n < ESPERAS.length) return espera(ESPERAS[n]).then(function () { return intento(accion, p, n + 1); });
        S.online = false; return { ok: false, error: 'red', mensaje: 'Sin conexión con el servidor. Revisa tu señal e inténtalo otra vez.' };
      });
  }
  // Si tarda más de 4 s, avisa "Conectando…" en vez de dejar la pantalla muda.
  function api(accion, p) {
    var visible = false, t = setTimeout(function () { visible = true; S.lentos++; pintarEstado(); }, 4000);
    function fin() { clearTimeout(t); if (visible) { S.lentos--; pintarEstado(); } }
    return intento(accion, p, 0).then(function (r) { fin(); return r; }, function (e) { fin(); throw e; });
  }
  // Bloquea el botón y muestra qué está pasando mientras el servidor responde (evita dobles toques).
  function ocupar(b, txt) { if (!b) return; b.disabled = true; b.dataset.txt = b.textContent; b.textContent = txt; }
  function liberarBoton(b) { if (!b) return; b.disabled = false; if (b.dataset.txt) b.textContent = b.dataset.txt; }

  // ---------- sesión ----------
  function guardarSesion() { ls('ses2', S.ses ? JSON.stringify(S.ses) : null); }
  function salirLocal(msg) {
    S.ses = null; CM = {}; CT.datos = null; S.errCarga = ''; S.datos = null; S.usuarios = null; S.historial = null; S.informe = null; guardarSesion();
    S.vista = 'login'; S.aviso = msg || ''; cerrarModal(); render();
  }
  function entrar() {
    S.datos = null; S.tab = null;
    S.vista = S.ses.debe ? 'pin' : 'home'; S.adminTab = 'avance'; render();
    if (!S.ses.debe) cargarSegunVista();
    cargarLocal();
  }

  // ---------- carga de datos ----------
  function cargarUnidades(silencioso) {
    var estabaOn = S.online;
    return api('listarUnidades').then(function (r) {
      if (!r.ok) {
        if (!S.datos) { S.errCarga = r.mensaje || 'No se pudo cargar.'; render(); }
        else { if (!silencioso) toast(r.mensaje || 'No se pudo cargar.'); if (estabaOn !== S.online) renderFondo(); }
        return r;
      }
      S.errCarga = '';
      var antes = JSON.stringify(S.datos); S.datos = r;
      if (antes !== JSON.stringify(r) || !silencioso) renderFondo();
      return r;
    });
  }
  function cargarSegunVista(silencioso) {
    if (!S.ses || S.vista !== 'home') return;
    if (S.ses.rol === 'ajustador' || (S.ses.rol === 'administrador' && (S.adminTab === 'vivo' || S.adminTab === 'ajuste'))) cargarCruces(silencioso);
    if (S.ses.rol === 'administrador') {
      if (S.adminTab === 'usuarios') return api('listarUsuarios').then(function (r) { if (r.ok) { S.errCarga = ''; S.usuarios = r.usuarios; renderConScroll(); } else if (!S.usuarios) { S.errCarga = r.mensaje; render(); } else toast(r.mensaje); });
      if (S.adminTab === 'historial') return buscarHistorial();
      if (S.adminTab === 'vivo') return api('enVivo').then(function (r) { if (r.ok) { var igual = !!S.vivo && !S.errCarga && JSON.stringify(r) === JSON.stringify(S.vivo); S.errCarga = ''; S.vivo = r; if (!igual || !silencioso) renderConScroll(); } else if (!S.vivo) { S.errCarga = r.mensaje; render(); } });
      if (S.adminTab === 'avance') api('avance').then(function (r) { if (r.ok && r.toma_activa) { S.av = r; renderConScroll(); } });
      if (S.adminTab === 'carga') api('listarTomas').then(function (r) { if (r.ok && JSON.stringify(r.tomas) !== JSON.stringify(S.tomas)) { S.tomas = r.tomas; renderFondo(); } });
    }
    return cargarUnidades(silencioso);
  }
  // ---------- CRUCES MAL UBICADOS (Decisión 86): un código SOBRA en un lugar y FALTA en otro de la misma toma ----------
  // Lo ven el administrador (En vivo y Ajuste) y el ajustador; el contador nunca (trae el stock del sistema). Lo que se guarda es solo el estado.
  function cargarCruces() {
    return api('cruces').then(function (r) {
      if (!r.ok) return;
      var igual = JSON.stringify(r) === JSON.stringify(S.cruces); S.cruces = r; S.cruceFila = {};
      (r.cruces || []).forEach(function (c) { if (c.estado === 'No es cruce') return; c.sobrantes.concat(c.faltantes).forEach(function (p) { S.cruceFila[p.fila_id] = c; }); });
      if (!igual) renderFondo();
    });
  }
  function cruceChip(id) {
    var c = S.cruceFila && S.cruceFila[id]; if (!c) return '';
    return ' <span class="pill am" title="El código ' + esc(c.codigo) + ' sobra en un lugar y falta en otro">' + (c.estado === 'Movido' ? 'cruce movido' : c.estado === 'Tomado' ? 'cruce · ' + esc(c.tomado_por) : 'cruce') + '</span>';
  }
  function cruceLado(arr) {
    return arr.map(function (p) { return '<li><span class="mono">' + esc(p.lugar) + ' · ' + esc(p.celda) + ' · UDC ' + esc(String(p.udc)) + ' · POS ' + esc(String(p.pos)) + '</span> (' + (p.dif > 0 ? '+' : '') + p.dif + (p.contador ? ' · contó ' + esc(p.contador) : '') + (p.lote ? ' · lote ' + esc(p.lote) : '') + ')</li>'; }).join('');
  }
  function cruceCaja(c) {
    var yo = S.ses.usuario, adm = S.ses.rol === 'administrador', mio = c.tomado_por === yo, b = function (a, t, e) { return '<button class="btn peq" data-a="' + a + '" data-id="' + esc(c.codigo) + '"' + (e ? ' data-e="' + e + '"' : '') + '>' + t + '</button>'; };
    var acc = c.estado === 'Pendiente' ? b('tomarCruce', 'Tomar') + (adm ? b('marcarCruce', 'Movido', 'Movido') + b('marcarCruce', 'No es cruce', 'No es cruce') : '')
      : c.estado === 'Tomado' ? (mio || adm ? b('marcarCruce', 'Movido', 'Movido') + b('marcarCruce', 'No es cruce', 'No es cruce') + b('marcarCruce', 'Soltar', 'Pendiente') : '<span class="pie">Lo atiende ' + esc(c.tomado_por) + '</span>')
      : (adm || mio ? b('marcarCruce', 'Reabrir', 'Pendiente') : '');
    return '<div class="cruce" data-cruce="' + esc(c.codigo) + '"><div class="cr1"><b class="mono">' + esc(c.codigo) + '</b> <span>' + esc(c.descripcion || '') + '</span> <span class="pill ' + (c.estado === 'Pendiente' ? 'am' : c.estado === 'Tomado' ? 'ad' : '') + '">' + esc(c.estado) + (c.estado === 'Tomado' ? ' · ' + esc(c.tomado_por) : '') + '</span></div>' +
      '<div class="cr2"><div><b>Sobran ' + c.sobran + '</b><ul>' + cruceLado(c.sobrantes) + '</ul></div><div><b>Faltan ' + c.faltan + '</b><ul>' + cruceLado(c.faltantes) + '</ul></div></div>' +
      '<div class="cr3">Cruce de <b>' + c.cruce + '</b>' + (c.resto ? '; quedan ' + c.resto + (c.sobran > c.faltan ? ' de más' : ' de menos') + ' que no se compensan' : '') + '.' + (c.lote_distinto ? ' <span class="pill am">lote distinto</span> Al mover, corrige el lote en el sistema.' : '') + '</div>' +
      '<div class="acc">' + acc + '</div></div>';
  }
  // la caja compacta recuerda si está abierta aunque la pantalla se redibuje (el evento toggle no burbujea: se escucha en la captura)
  document.addEventListener('toggle', function (e) { var d = e.target; if (d && d.matches && d.matches('details.cruces')) S.crAbierto = d.open; }, true);
  // compacta = en «En vivo» (ahí manda la tabla): una sola línea que se despliega; en las listas de ajuste va abierta
  function cajaCruces(compacta) {
    var d = S.cruces; if (!d || !d.toma_activa || !d.cruces.length) return '';
    var vivos = d.cruces.filter(function (c) { return c.estado === 'Pendiente' || c.estado === 'Tomado'; }), cerr = d.cruces.filter(function (c) { return c.estado !== 'Pendiente' && c.estado !== 'Tomado'; });
    var titulo = 'Cruces mal ubicados · ' + vivos.length + ' por resolver', cuerpo = '<p class="pie">Un código sobra en un lugar y falta en otro: lo normal es mover el físico y no ajustar cada lado por separado.</p>' +
      (vivos.map(cruceCaja).join('') || '<p class="pie">Ninguno pendiente.</p>') +
      (cerr.length ? '<details><summary>Resueltos (' + cerr.length + ')</summary>' + cerr.map(cruceCaja).join('') + '</details>' : '');
    return compacta ? '<details class="cruces"' + (S.crAbierto ? ' open' : '') + '><summary>' + (vivos.length ? '⚠ ' : '') + titulo + '</summary>' + cuerpo + '</details>'
      : '<section class="cruces" aria-label="Cruces mal ubicados"><h3>' + titulo + '</h3>' + cuerpo + '</section>';
  }
  function buscarHistorial() {
    return api('historial', { filtro: S.filtroHist }).then(function (r) { if (r.ok) { S.errCarga = ''; S.historial = r.eventos; renderConScroll(); } else if (!S.historial) { S.errCarga = r.mensaje; render(); } else toast(r.mensaje); });
  }

  // ---------- piezas de pantalla ----------
  function cabecera(titulo, sub, teal, atras) {
    var ini = S.ses ? esc(S.ses.usuario.charAt(0).toUpperCase()) : '';
    return '<header class="cab' + (teal ? ' teal' : '') + '">' +
      (!atras ? '<svg class="cubo-m" aria-hidden="true"><use href="#cubo"/></svg>' : '') +
      (atras ? '<button class="batras" data-a="atras" aria-label="Volver atrás"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M19 12H5M11 6l-6 6 6 6"/></svg><span>Atrás</span></button>' : '') +
      '<div class="t"><h1>' + esc(titulo) + '</h1><small>' + esc(sub || '') + '</small></div>' +
      (S.ses && S.vista === 'home' ? '<button class="ibtn" data-a="recargar" aria-label="Actualizar">↻</button>' : '') +
      '<span id="chip" class="' + chipTxt().c + '">' + esc(chipTxt().t) + '</span>' +
      (S.ses ? '<button class="ibtn" data-a="menu" aria-label="Menú de ' + esc(S.ses.usuario) + '">' + ini + '</button>' : '') + '</header>';
  }
  function modal(html, fija) {
    $capa.innerHTML = '<div class="hoja" role="dialog" aria-modal="true">' + html + '</div>'; $capa.className = 'on'; $capa.dataset.fija = fija ? '1' : '';
    var f = $capa.querySelector('input,select,button'); if (f) setTimeout(function () { try { f.focus(); } catch (e) {} }, 30);
  }
  function cerrarModal() { if (typeof detenerCamara === 'function') detenerCamara(); $capa.className = ''; $capa.innerHTML = ''; }
  $capa.addEventListener('click', function (e) { if (e.target === $capa && !$capa.dataset.fija) cerrarModal(); });
  // Excel quita el 0 inicial de los códigos que son solo números: el servidor completa los de 5 dígitos y lo avisa (datos y catálogo).
  // Este aviso nunca desaparece solo: el administrador tiene que verlo, porque otro administrador pudo pegar los datos.
  function htmlCompletados(avisos) {
    var l = (avisos || []).filter(function (a) { return a.cantidad && /completados$/.test(a.clave); });
    if (!l.length) return '';
    return '<b>Se completaron códigos con un 0 al inicio.</b>' + l.map(function (a) { return '<div style="margin-top:6px"><b>' + esc(a.cantidad) + '</b> ' + esc(a.texto) + '</div>'; }).join('') +
      '<div style="margin-top:6px">Excel quita el 0 de los códigos que son solo números; los de 5 dígitos quedan con 6. Revisa que sean los correctos.</div>';
  }
  function avisoCompletados(r) {
    var h = htmlCompletados(r.avisos);
    if (h) modal('<h3>Códigos corregidos</h3><div class="aviso">' + h + '</div><div class="botones"><button class="btn amb" data-a="cerrarModal">Entendido</button></div>', true);
  }

  function ordenNat(a, b) { return String(a).localeCompare(String(b), 'es', { numeric: true }); }

  // ---------- LOGIN y PIN ----------
  function vistaLogin() {
    return '<main class="pantalla portada"><div class="pc"><svg class="cubo" aria-hidden="true"><use href="#cubo"/></svg><h1>BenitoStock</h1><span class="bar"></span><p class="lema">Cuenta<i>·</i>Escanea<i>·</i>Confirma</p></div>' +
      '<form class="form" data-f="login" autocomplete="on" novalidate>' +
      (S.aviso ? '<div class="aviso" role="alert">' + esc(S.aviso) + '</div>' : '') +
      '<div class="campo"><label for="u">Usuario</label><input id="u" name="usuario" autocomplete="username" autocapitalize="none" autocorrect="off" spellcheck="false" required></div>' +
      '<div class="campo"><label for="p">PIN</label><input id="p" class="pin" name="pin" type="password" inputmode="numeric" autocomplete="current-password" maxlength="10" required></div>' +
      '<div id="msg"></div><button class="btn rel ancho" type="submit">Entrar</button>' +
      // El aviso de datos va justo debajo de Entrar: más abajo queda fuera de la pantalla en un celular normal y casi nadie lo lee.
      '<p class="pie datos">Esta app guarda quién cuenta cada posición y a qué hora.<button type="button" class="enlace" data-a="avisoDatos">Más información</button></p>' +
      '<p class="pie">¿No tienes usuario o olvidaste tu PIN? Pídelo al administrador.</p></form><footer class="firma"><svg aria-hidden="true"><use href="#cubo"/></svg></footer></main>';
  }
  function vistaPin() {
    var forzado = S.ses.debe;
    return '<main class="pantalla">' + cabecera('Cambiar PIN', forzado ? 'Obligatorio en tu primer ingreso' : S.ses.usuario, false, !forzado) +
      '<form class="form" data-f="pin" novalidate>' +
      (forzado ? '<div class="aviso">Tu PIN actual es temporal. Elige uno nuevo de 6 a 10 dígitos que solo tú conozcas.</div>' : '') +
      '<div class="campo"><label for="p0">PIN actual</label><input id="p0" class="pin" name="actual" type="password" inputmode="numeric" maxlength="10" autocomplete="current-password" required></div>' +
      '<div class="campo"><label for="p1">PIN nuevo (6 a 10 dígitos)</label><input id="p1" class="pin" name="nuevo" type="password" inputmode="numeric" maxlength="10" autocomplete="new-password" required></div>' +
      '<div class="campo"><label for="p2">Repite el PIN nuevo</label><input id="p2" class="pin" name="rep" type="password" inputmode="numeric" maxlength="10" autocomplete="new-password" required></div>' +
      '<div id="msg"></div><button class="btn rel ancho" type="submit">Guardar PIN</button>' +
      (forzado ? '<button class="btn gr ancho" type="button" data-a="salir">Cerrar sesión</button>' : '') + '</form></main>';
  }

  // ---------- CONTADOR / lista de unidades ----------
  function agrupar(un) {
    var tabs = [], naves = {}, hayTorres = false, hayPunt = false;
    un.forEach(function (u) {
      if (u.tipo === 'torre') hayTorres = true; else if (u.tipo === 'puntual') hayPunt = true; else naves[u.nave] = 1;
    });
    if (hayPunt) tabs.push({ id: 'PUN', nombre: 'Puntuales' });
    if (hayTorres) tabs.push({ id: 'MOD', nombre: 'Modula' });
    Object.keys(naves).sort(ordenNat).forEach(function (n) { tabs.push({ id: 'N' + n, nombre: 'Nave ' + n }); });
    return tabs;
  }
  function unidadesDeTab(un, tab) {
    return un.filter(function (u) { return tab === 'PUN' ? u.tipo === 'puntual' : tab === 'MOD' ? u.tipo === 'torre' : (u.tipo === 'pasillo' && 'N' + u.nave === tab); })
      .sort(function (a, b) { return ordenNat(etq(a).rotulo, etq(b).rotulo); });
  }
  function tabDe(u) { return u.tipo === 'puntual' ? 'PUN' : u.tipo === 'torre' ? 'MOD' : 'N' + u.nave; }
  // cómo se llama una unidad según su tipo: pasillo, torre Modula o lista de un código puntual
  function etq(u) {
    var zona = u.zona ? u.zona.charAt(0) + u.zona.slice(1).toLowerCase() : '';
    if (u.tipo === 'torre') return { titulo: 'Torre ' + u.torre, sub: 'Modula', rotulo: String(u.torre), corto: 'la torre ' + u.torre, cierre: 'torre' };
    if (u.tipo === 'puntual') {
      var cod = String(u.id || '').replace(/^RC\d+-/, '').replace(/^P-/, '');
      return { titulo: 'Puntual ' + cod, sub: String(u.nombre || '').split(' · ').slice(1).join(' · ') || 'Puntual', rotulo: cod, corto: 'la lista ' + cod, cierre: 'lista' };
    }
    return { titulo: 'Pasillo ' + u.pasillo, sub: 'Nave ' + u.nave + (zona ? ' · ' + zona : ''), rotulo: String(u.pasillo), corto: 'el pasillo ' + u.pasillo, cierre: 'pasillo' };
  }
  function filaUnidad(u, modo, bloqueado) {
    var torre = u.tipo === 'torre', E = etq(u), rotulo = u.reconteo ? 'RC' : E.rotulo;
    var cls = 'u' + (u.mia ? ' mia' : '') + (u.estado === 'Cerrado' || u.estado === 'Ajustado' ? ' cerrado' : '') + (u.estado === 'En conteo' && !u.mia ? ' otro' : '');
    var det = torre ? (u.udcs + ' UDC · ' + u.filas + ' posiciones') : u.tipo === 'puntual' ? (E.sub + ' · ' + u.filas + ' ubicaciones') : (u.filas + ' posiciones');
    var sub, acc = '';
    if (u.estado === 'En conteo') sub = '<b>En conteo</b> · ' + esc(u.mia ? 'tú' : u.operador); else sub = esc(det);
    if (u.estado === 'En conteo') det = det + (u.ultimo_movimiento ? ' · ' + hace(u.ultimo_movimiento) : '');
    if (modo === 'contador') {
      if (u.mia) acc = '<button class="btn rel" data-a="tomar" data-id="' + esc(u.id) + '">Continuar</button>';
      else if (u.estado === 'Pendiente' && u.reconteo && u.puedes_tomar === false) acc = '<span class="est">Lo cuenta otra persona</span>';
      else if (u.estado === 'Pendiente') acc = '<button class="btn" data-a="pedirTomar" data-id="' + esc(u.id) + '"' + (bloqueado && (u.reconteo ? bloqueado.r : bloqueado.p) ? ' disabled' : '') + '>Tomar</button>';
      else if (u.estado === 'Cerrado' || u.estado === 'Ajustado' || u.estado === 'En ajuste') acc = '<span class="est ok">' + esc(u.estado) + '</span>';
      else acc = '<span class="est">Bloqueado</span>';
    } else if (modo === 'admin') {
      var hechas = S.av && S.av.contadas ? (S.av.contadas[u.id] || 0) : null, id = esc(u.id);
      var aMedias = u.estado === 'Pendiente' && !u.reconteo && hechas > 0;          // liberado con parte contada
      if (hechas !== null && (u.estado === 'En conteo' || u.estado === 'Cerrado' || aMedias)) sub += ' · ' + hechas + ' de ' + u.filas;      if (u.estado === 'En conteo') acc = '<div class="acc"><button class="btn peq" data-a="pedirCerrarAdm" data-id="' + id + '">Cerrar</button><button class="btn gr peq" data-a="verCambios" data-id="' + id + '">Cambios</button><button class="btn pel peq" data-a="pedirLiberar" data-id="' + id + '">Liberar</button></div>';
      else if (u.estado === 'Cerrado') {
        if (u.ajustador) sub += ' · ' + (u.ajuste_estado === 'ajustado' ? 'Ajustado por ' : 'Ajusta ') + esc(u.ajustador);
        acc = '<div class="acc"><span class="est ok">Cerrado</span><button class="btn gr peq" data-a="verCambios" data-id="' + id + '">Cambios</button>' +
          (u.ajustador ? '<button class="btn pel peq" data-a="pedirLiberarAjuste" data-id="' + id + '">Liberar ajuste</button>' : '<button class="btn peq" data-a="pedirReabrir" data-id="' + id + '">Reabrir</button>') + '</div>';
      }
      else if (aMedias) acc = '<div class="acc"><span class="est">Pendiente</span><button class="btn peq" data-a="pedirCerrarContado" data-id="' + id + '">Cerrar con lo contado</button></div>';
      else acc = '<span class="est' + (u.estado === 'Pendiente' ? '' : ' ok') + '">' + esc(u.estado) + '</span>';
    } else if (modo === 'ajuste') {
      var yo = S.ses.usuario, ae = u.ajuste_estado, uid = esc(u.id), ver = '<button class="btn gr peq" data-a="abrirAjuste" data-id="' + uid + '">Ver</button>';
      if (u.estado === 'Pendiente') acc = '<span class="est">Pendiente</span>';
      else if (u.estado !== 'Cerrado') acc = ver;                                  // todavía se cuenta: solo mirar
      else if (ae === 'en_ajuste' && u.ajustador === yo) acc = '<button class="btn rel" data-a="abrirAjuste" data-id="' + uid + '">Continuar</button>';
      else if (ae === 'sin_tomar') acc = '<div class="acc">' + ver + '<button class="btn peq" data-a="tomarAjuste" data-id="' + uid + '"' + (bloqueado ? ' disabled' : '') + '>Tomar</button></div>';
      else acc = '<div class="acc"><span class="est' + (ae === 'ajustado' ? ' ok' : '') + '">' + (ae === 'ajustado' ? 'Ajustado' : 'Ajusta') + ' · ' + esc(u.ajustador) + '</span>' + ver + '</div>';
    } else { acc = '<span class="est' + (u.estado === 'Pendiente' ? '' : ' ok') + '">' + esc(u.estado) + '</span>'; }
    return '<li class="' + cls + '"><div class="letra' + (torre ? ' torre' : '') + (u.tipo === 'puntual' && !u.reconteo ? ' cod' : '') + '" aria-hidden="true">' + esc(rotulo) + '</div>' +
      '<div class="info"><div class="nom">' + esc((u.reconteo ? 'Reconteo RC-' + u.pedido_n + ' · ' : '') + (u.tipo === 'pasillo' ? E.titulo + (u.zona ? ' · ' + u.zona.charAt(0) + u.zona.slice(1).toLowerCase() : '') : E.titulo)) + '</div><div class="det">' + sub + (u.estado === 'En conteo' ? ' · ' + esc(hace(u.ultimo_movimiento)) : '') + '</div></div>' + acc + '</li>';
  }
  function vacioToma() {
    return '<div class="vacio"><h2>No hay nada por hacer</h2><p>Todavía no hay una toma de inventario abierta. Cuando el administrador la abra, aparecerá aquí.</p><button class="btn" data-a="recargar">Actualizar</button></div>';
  }
  function resumenBarra(un) {
    un = un.filter(function (u) { return !u.reconteo; });          // los reconteos no cuentan en el avance de la toma
    var tot = un.length, cer = un.filter(function (u) { return u.estado === 'Cerrado' || u.estado === 'En ajuste' || u.estado === 'Ajustado'; }).length;
    var seg = un.length > 80 ? '' : un.map(function (u) { return '<i class="' + (u.estado === 'Pendiente' ? '' : u.estado === 'En conteo' ? 'a' : 'v') + '"></i>'; }).join('');
    return '<section class="resumen"><h2>' + cer + ' de ' + tot + ' cerradas</h2><div class="sub">' + (tot - cer) + ' por contar</div>' +
      (seg ? '<div class="barra" aria-hidden="true">' + seg + '</div>' : '') + '</section>';
  }
  function listaPorTabs(modo) {
    var un = S.datos.unidades.filter(function (u) { return modo !== 'ajuste' || !u.reconteo; }), tabs = agrupar(un);   // el ajustador ve las unidades originales; los reconteos van dentro
    if (!tabs.length) return vacioToma();
    if (!S.tab || !tabs.some(function (t) { return t.id === S.tab; })) {
      var mia = un.filter(function (u) { return u.mia && !u.reconteo; })[0] || un.filter(function (u) { return u.mia; })[0];
      S.tab = mia ? tabDe(mia) : tabs[0].id; S.zona = null;
    }
    var lista = unidadesDeTab(un, S.tab), zonas = [];
    lista.forEach(function (u) { if (u.zona && u.tipo === 'pasillo' && zonas.indexOf(u.zona) < 0) zonas.push(u.zona); });
    if (zonas.length > 1) { if (!S.zona || zonas.indexOf(S.zona) < 0) S.zona = zonas[0]; lista = lista.filter(function (u) { return u.zona === S.zona; }); }
    // un contador puede tener su pasillo y, además, un reconteo en conteo (Decisión 82)
    var miUnidad = un.filter(function (u) { return u.mia && !u.reconteo; })[0], miRec = un.filter(function (u) { return u.mia && u.reconteo; })[0];
    var bloqueado = modo === 'contador' ? { p: !!miUnidad, r: !!miRec } : false;
    var miAjuste = modo === 'ajuste' ? un.filter(function (u) { return u.ajustador === S.ses.usuario && u.ajuste_estado === 'en_ajuste'; })[0] : null;
    if (miAjuste) bloqueado = true;
    return '<nav class="tabs" role="tablist">' + tabs.map(function (t) { return '<button class="tab" role="tab" aria-selected="' + (t.id === S.tab) + '" data-a="tab" data-id="' + t.id + '">' + esc(t.nombre) + '</button>'; }).join('') + '</nav>' +
      (zonas.length > 1 ? '<div class="seg" role="group">' + zonas.map(function (z) { return '<button aria-pressed="' + (z === S.zona) + '" data-a="zona" data-id="' + z + '">' + z.charAt(0) + z.slice(1).toLowerCase() + '</button>'; }).join('') + '</div>' : '') +
      (modo === 'contador' && miUnidad ? '<div class="aviso" style="margin:12px 14px 0">Tienes en conteo <b>' + esc(miUnidad.nombre) + '</b>. Termínala antes de tomar otra. Un reconteo sí puedes tomarlo sin cerrarla.</div>' : '') +
      (modo === 'contador' && miRec ? '<div class="aviso" style="margin:12px 14px 0">Tienes el reconteo <b>' + esc(nombreUnidad(miRec)) + '</b>. Termínalo antes de tomar otro.</div>' : '') +
      (miAjuste ? '<div class="aviso" style="margin:12px 14px 0">Estás ajustando <b>' + esc(miAjuste.nombre) + '</b>. Termina de ajustar ese pasillo antes de tomar otro.</div>' : '') +
      '<ul class="lista">' + lista.map(function (u) { return filaUnidad(u, modo, bloqueado); }).join('') + '</ul>' +
      (modo === 'contador' ? '<p class="pie">Un pasillo tomado queda bloqueado para los demás.</p>' : '');
  }
  function vistaContador() {
    var d = S.datos, cuerpo;
    if (!d) cuerpo = cargando(); else if (!d.toma_activa) cuerpo = vacioToma(); else cuerpo = resumenBarra(d.unidades) + listaPorTabs('contador');
    return '<main class="pantalla">' + cabecera('Pasillos', S.ses.usuario + ' · contador') + '<div class="cuerpo">' + cuerpo + '</div></main>';
  }
  // ---------- AJUSTADOR (Fase 4b): lista de pasillos, tabla de ajustes con reconteo y Excel ----------
  function vistaAjustador() {
    var d = S.datos, cuerpo;
    if (!d) cuerpo = cargando(); else if (!d.toma_activa) cuerpo = vacioToma();
    else cuerpo = cajaCruces() + listaPorTabs('ajuste') + '<p class="pie">Toma un pasillo ya contado para ajustarlo: queda a tu nombre y nadie más puede anotar en él. Con «Ver» solo miras.</p>';
    return '<main class="pantalla">' + cabecera('Ajustes', S.ses.usuario + ' · ajustador') + '<div class="cuerpo">' + cuerpo + '</div></main>';
  }
  var AJ = { id: '', datos: null, sel: {}, filtro: 'todas', cur: null, err: '', verCompletos: false };
  function aCant(v) { return v === null || v === undefined ? '' : String(v); }
  function aClase(v, s) { return v === null || v === undefined ? '' : (v < s ? ' menos' : (v > s ? ' mas' : '')); }    // rojo: contado menor · azul: mayor · sin color: igual
  function aRecon(f) { var r = f.reconteos.filter(function (x) { return x.cantidad !== null && x.cantidad !== undefined; }); return r.length ? r[r.length - 1] : null; }
  function aEnRecon(f) { return f.reconteos.some(function (x) { return x.estado === 'Pendiente' || x.estado === 'En conteo'; }); }
  function aVig(f) { if (f.vigente !== undefined) return f.vigente; var r = aRecon(f); return r ? r.cantidad : f.contado; }          // valor que vale: último reconteo cerrado o, si no hay, el primer conteo
  function aConforme(f) { var v = aVig(f); return v !== null && v !== undefined && v === f.sistema; }                              // cuadra con el sistema: no hay nada que ajustar
  function aDif(f) { var v = aVig(f); return v !== null && v !== undefined && v !== f.sistema; }
  function aMarca(f) { return f.estado && f.estado !== 'Conforme' ? f.estado : ''; }                                             // un «Conforme» viejo (la cantidad cambió después) no vale
  function aEstado(f) { return aMarca(f) || (aConforme(f) ? 'Conforme' : ''); }
  function aFaltan(d) { return d.filas.filter(function (f) { return aMuestra(f) && aDif(f) && !aMarca(f); }).length; }
  function aEditable(d) { var u = d.unidad; return u.estado === 'Cerrado' && u.ajustador === S.ses.usuario && !u.ajuste_terminado_en; }
  // Decisión 61: producto que el contador registró en una posición vacía; lo corrige quien ajusta el pasillo (o el administrador) mientras la toma esté abierta
  function aPuedeCorregir(d, f) { return d.unidad.estado === 'Cerrado' && !!f.codigo_reg && !aEnRecon(f) && (S.ses.rol === 'administrador' || aEditable(d)); }
  // El servidor deja en `codigo` el artículo que el sistema tenía en la posición (también cuando está vacía: stock 0) y manda en `codigo_reg` lo que el contador REGISTRÓ ahí: lo que vale es lo registrado.
  function aCod(f) { return f.codigo_reg || f.codigo || ''; }
  function aLote(f) { return f.codigo_reg ? (f.lote_reg || '') : f.lote; }
  function aVcto(f) { return f.codigo_reg ? f.vcto_reg : f.vcto; }
  function aDesc(f) { return f.codigo_reg ? descDe(f.codigo_reg) : (f.descripcion || ''); }   // la descripción de `f.descripcion` es la del artículo anterior: bajo el código registrado va la del catálogo, o vacía
  function aMuestra(f) { return !!f.codigo || !!f.codigo_reg || (f.contado !== null && f.contado > 0); }   // las posiciones vacías sin nada no se muestran
  function aFiltra(f) {
    if (!aMuestra(f)) return false;
    if (AJ.filtro === 'dif') return aDif(f);
    if (AJ.filtro === 'lote') return !!(f.lote_real || f.vcto_real);
    if (AJ.filtro === 'sin') return aDif(f) && !aMarca(f);   // pendientes de marcar = con diferencia vigente y sin Estado (lo que impide terminar)
    return true;
  }
  function aFila(f, ed) {
    var r = aRecon(f), puede = ed && f.contado !== null && !aEnRecon(f), cod = aCod(f), conf = aConforme(f);
    return '<tr data-fila="' + esc(f.id) + '"' + (AJ.cur === f.id ? ' class="sel"' : '') + '>' +
      '<td class="ck"><input type="checkbox" data-k="' + esc(f.id) + '"' + (AJ.sel[f.id] ? ' checked' : '') + (puede ? '' : ' disabled') + ' aria-label="Recontar ' + esc(cod) + '"></td>' +
      '<td class="mono">' + esc(cod) + (!f.codigo && cod ? ' <span class="pill am">nuevo</span>' : '') + cruceChip(f.id) + '</td>' +
      '<td>' + esc(aDesc(f) || (f.codigo_reg ? 'Registrado por el contador' : '')) + '</td><td>' + esc(f.udc) + '</td><td>' + esc(f.celda) + '</td><td>' + esc(f.pos) + '</td>' +
      '<td>' + esc(aLote(f)) + '</td><td>' + esc(aVcto(f) ? fmtVcto(aVcto(f)) : '') + '</td>' +
      '<td class="n">' + aCant(f.sistema) + '</td><td class="n' + aClase(f.contado, f.sistema) + '">' + aCant(f.contado) + '</td>' +
      '<td class="n' + (r ? aClase(r.cantidad, f.sistema) : '') + '">' + (r ? r.cantidad : (aEnRecon(f) ? '<span class="pill am">en reconteo</span>' : '')) + '</td>' +
      '<td class="' + (f.lote_real ? 'real' : '') + '">' + esc(f.lote_real || '') + '</td><td class="' + (f.vcto_real ? 'real' : '') + '">' + esc(f.vcto_real ? fmtVcto(f.vcto_real) : '') + '</td>' +
      '<td class="an">' + (conf ? '<span class="pill ok">Conforme</span>' : ed ? '<select data-e="' + esc(f.id) + '" aria-label="Estado"><option value="">—</option><option' + (aMarca(f) === 'Ajustado' ? ' selected' : '') + '>Ajustado</option><option' + (aMarca(f) === 'No ajustado' ? ' selected' : '') + '>No ajustado</option></select>' : esc(aMarca(f))) + '</td>' +
      '<td class="an">' + (ed ? '<input type="text" data-o="' + esc(f.id) + '" maxlength="200" value="' + esc(f.obs || '') + '" aria-label="Observación">' : esc(f.obs || '')) + '</td></tr>';
  }
  function aLectura(f) {
    var r = aRecon(f), x = '';
    if (f.contado === null) x = 'Esta posición aún no se contó.';
    else if (!r) x = f.contado === f.sistema ? 'Sin diferencia.' : 'Aún sin reconteo. Si no estás seguro, marca la casilla Recontar.';
    else if (r.cantidad === f.sistema && f.contado !== f.sistema) x = 'El primer conteo se equivocó: el reconteo coincide con el sistema. No hay nada que ajustar.';
    else if (r.cantidad === f.contado) x = f.contado === f.sistema ? 'Sin diferencia: el reconteo confirma el conteo.' : 'Diferencia confirmada: los dos conteos coinciden y difieren del sistema. Se puede ajustar.';
    else x = 'Los conteos no coinciden entre sí ni con el sistema. Decide tú o pide otro reconteo.';
    if (f.lote_real || f.vcto_real) x += ' El contador anotó un lote o vencimiento distinto (Lote real ' + (f.lote_real || '—') + ' · Vcto real ' + (f.vcto_real ? fmtVcto(f.vcto_real) : '—') + ').';
    if (f.obs_contador) x += ' Observación del contador: ' + f.obs_contador + '.';
    if (f.corregido_por) x += ' ' + (f.codigo_reg ? 'Corregido' : 'Anulado') + ' por ' + f.corregido_por + ': ' + (f.motivo_correccion || '') + '.';
    return x;
  }
  function ajDetalle(d) {
    var f = d.filas.filter(function (x) { return x.id === AJ.cur; })[0];
    if (!f) return '<p class="pie" style="padding:0">Toca una fila para ver su detalle.</p>';
    var rs = f.reconteos.map(function (r) {
      return '<div><small>Reconteo ' + r.n + ' · ' + (r.cantidad === null ? (r.estado === 'En conteo' ? 'se está contando' : 'pendiente') : esc(r.usuario)) + '</small><b>' + (r.cantidad === null ? '—' : r.cantidad) + '</b></div>';
    }).join('');
    return '<b>' + esc(aCod(f)) + ' · ' + esc(aDesc(f)) + '</b><div class="ajg"><div><small>Sistema</small><b>' + aCant(f.sistema) + '</b></div><div><small>1.er conteo' + (f.contado_por ? ' · ' + esc(f.contado_por) : '') + '</small><b>' + (f.contado === null ? '—' : f.contado) + '</b></div>' + rs + '</div><div class="lect">' + esc(aLectura(f)) + '</div>' +
      (aPuedeCorregir(d, f) ? '<button class="btn gr peq" data-a="corregirReg" data-id="' + esc(f.id) + '">Anular o corregir registro</button>' : '');
  }
  function ajRecuento(d) {
    var ed = aEditable(d), n = Object.keys(AJ.sel).filter(function (k) { return AJ.sel[k]; }).length;
    // Solo se muestran los pedidos que faltan (pendientes o en conteo); los completos se esconden y se ven con el interruptor.
    var completos = d.pedidos.filter(function (p) { return p.estado === 'Cerrado'; }).length;
    var pe = d.pedidos.filter(function (p) { return AJ.verCompletos || p.estado !== 'Cerrado'; }).map(function (p) { return '<div class="ped">RC-' + p.n + ' · ' + p.posiciones + ' posición(es) · <b>' + (p.estado === 'Cerrado' ? 'Completo' : esc(p.estado)) + '</b>' + (p.contador ? ' · ' + esc(p.contador) : '') + '</div>'; }).join('');
    var u = d.unidad, solo = u.estado !== 'Cerrado'
      ? 'Todavía no está cerrado' + (u.estado === 'En conteo' && u.operador ? ': lo está contando ' + esc(u.operador) : '') + '. Cuando el contador lo cierre y lo tomes, podrás pedir reconteos.'
      : !u.ajustador ? 'Toma este pasillo para pedir reconteos.'
      : 'Solo lectura: este pasillo ' + (u.ajuste_terminado_en ? 'ya está ajustado' : 'lo ajusta ' + esc(u.ajustador)) + '.';
    return '<div>' + (!ed ? solo : n ? n + ' posición(es) marcada(s) con la casilla Recontar.' : 'Marca con la casilla las posiciones que no te dan seguridad.') + '</div>' +
      '<button class="btn rel" data-a="enviarReconteo"' + (n && ed ? '' : ' disabled') + '>' + (n ? 'Enviar ' + n + ' a reconteo' : 'Enviar a reconteo') + '</button>' +
      (d.pedidos.length ? '<div class="sec" style="padding:10px 0 4px">Pedidos enviados</div>' + (pe || '<div class="ped">No hay pedidos pendientes.</div>') +
        (completos ? '<label class="ped" style="display:flex;gap:8px;align-items:center;margin-top:6px"><input type="checkbox" data-vc' + (AJ.verCompletos ? ' checked' : '') + '> Ver también los completos (' + completos + ')</label>' : '') : '');
  }
  function ajusteCuerpo(d) {
    var filas = d.filas.filter(aMuestra), vis = filas.filter(aFiltra), u = d.unidad, ed = aEditable(d), yo = S.ses.usuario;
    var dif = filas.filter(aDif), sin = aFaltan(d), conf = filas.filter(function (f) { return aConforme(f) && f.contado !== null; }).length;
    var aviso = '';
    if (u.estado === 'En conteo') aviso = 'Esta unidad todavía se está contando (' + esc(u.operador) + '). Los números pueden cambiar.';
    else if (!u.ajustador) aviso = (S.ses.rol === 'ajustador' || S.ses.rol === 'administrador') ? 'Nadie ajusta este pasillo. Tómalo para anotar y pedir reconteos. <button class="btn peq" data-a="tomarAjusteAqui">Tomar este pasillo</button>' : 'Nadie ajusta este pasillo todavía.';
    else if (u.ajuste_terminado_en) aviso = (u.ajustador === yo ? 'Terminaste' : esc(u.ajustador) + ' terminó') + ' de ajustar este pasillo. Solo lectura. Si hay que corregir algo, el administrador libera el ajuste.';
    else if (u.ajustador !== yo) aviso = 'Este pasillo lo ajusta <b>' + esc(u.ajustador) + '</b>. Solo puedes mirarlo.';
    var chips = [['todas', 'Todas'], ['dif', 'Solo diferencias'], ['lote', 'Lote o vcto distinto'], ['sin', 'Sin marcar']].map(function (x) {
      return '<button data-a="ajfiltro" data-id="' + x[0] + '" aria-pressed="' + (AJ.filtro === x[0]) + '">' + x[1] + '</button>'; }).join('');
    return (aviso ? '<div class="aviso" style="margin:12px 14px 0">' + aviso + '</div>' : '') +
      '<div class="ajbar"><div class="seg" role="group">' + chips + '</div><button class="btn gr" data-a="excel">Descargar Excel</button>' + (ed ? '<button class="btn rel" data-a="pedirTerminarAjuste">Terminar de ajustar</button>' : '') + '<button class="ibtn" data-a="ajrecargar" aria-label="Actualizar">↻</button></div>' +
      '<div class="pie" style="padding:0 14px 8px">' + filas.length + ' posiciones · ' + conf + ' conformes · ' + dif.length + ' con diferencia · <b>' + sin + ' sin marcar</b></div>' +
      '<div class="ajw"><table class="ajt"><thead><tr><th class="ck">Recontar</th><th>Código</th><th>Descripción</th><th>UDC</th><th>Celda</th><th>POS</th><th>Lote</th><th>Vcto</th><th class="n">Sistema</th><th class="n">Contado</th><th class="n">Reconteo</th><th>Lote real</th><th>Vcto real</th><th>Estado</th><th>Obs</th></tr></thead><tbody>' +
      (vis.length ? vis.map(function (f) { return aFila(f, ed); }).join('') : '<tr><td colspan="15" class="pie">No hay filas con este filtro.</td></tr>') + '</tbody></table></div>' +
      '<div class="ajpie"><section class="bx"><h3>Detalle de la fila elegida</h3><div id="ajdet">' + ajDetalle(d) + '</div></section><section class="bx"><h3>Reconteo</h3><div id="ajrec">' + ajRecuento(d) + '</div></section></div>';
  }
  function vistaAjuste() {
    var d = AJ.datos, u = d && d.unidad, cuerpo;
    var titulo = u ? etq(u).titulo : 'Ajustes';
    var sub = u ? etq(u).sub : '';
    if (AJ.err && !d) cuerpo = '<div class="vacio"><h2>No se pudo cargar</h2><p>' + esc(AJ.err) + '</p><button class="btn rel" data-a="ajrecargar">Reintentar</button></div>';
    else if (!d) cuerpo = cargando(); else cuerpo = ajusteCuerpo(d);
    return '<main class="pantalla">' + cabecera(titulo + ' · Ajustes', sub + (sub ? ' · ' : '') + S.ses.usuario, false, true) + '<div class="cuerpo">' + cuerpo + '</div></main>';
  }
  function cargarAjuste(silencioso) {
    var id = AJ.id; cargarCruces();
    return api('datosAjuste', { id: id }).then(function (r) {
      if (S.vista !== 'ajuste' || AJ.id !== id) return;
      if (!r.ok) { if (!AJ.datos) { AJ.err = r.mensaje || 'No se pudo cargar.'; render(); } else if (!silencioso) toast(r.mensaje || 'No se pudo actualizar.'); return; }
      var antes = JSON.stringify(AJ.datos); AJ.err = ''; AJ.datos = r;
      r.filas.forEach(function (f) { if (AJ.sel[f.id] && aEnRecon(f)) delete AJ.sel[f.id]; });
      if (!AJ.cur) { var p = r.filas.filter(aFiltra)[0]; AJ.cur = p ? p.id : null; }
      if (antes === JSON.stringify(r) && silencioso) return;
      var a = document.activeElement; if (silencioso && a && a.matches && a.matches('input[type=text],select')) return;   // no se redibuja mientras escribe
      renderConScroll();
    });
  }
  // Excel: ExcelJS se carga solo al pedirlo (con huella SRI, para que nadie pueda cambiar el archivo de la librería)
  var EXCELJS = { url: 'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js', sri: 'sha512-dlPw+ytv/6JyepmelABrgeYgHI0O+frEwgfnPdXDTOIZz+eDgfW07QXG02/O8COfivBdGNINy+Vex+lYmJ5rxw==' };
  function cargarExcelJS() {
    if (window.ExcelJS) return Promise.resolve();
    return new Promise(function (ok, mal) {
      var s = document.createElement('script'); s.src = EXCELJS.url; s.integrity = EXCELJS.sri; s.crossOrigin = 'anonymous';
      s.onload = function () { ok(); }; s.onerror = function () { mal(new Error('No se pudo cargar la librería de Excel. Revisa tu conexión.')); };
      document.head.appendChild(s);
    });
  }
  // piezas comunes de los dos Excel (el del ajustador y el final de la toma)
  function encabezado(ws, cols) {
    ws.columns = cols.map(function (c) { return { header: c[0], width: c[1] }; });
    var h = ws.getRow(1); h.height = 30; h.alignment = { vertical: 'middle', wrapText: true };
    h.eachCell(function (c) { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF12275A' } }; });
  }
  function pinta(c, argb, letra) { c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb } }; c.font = { color: { argb: letra } }; }
  function cantidad(c, v, s) { if (v === null || v === undefined) return; if (v < s) pinta(c, 'FFF7C1C1', 'FF791F1F'); else if (v > s) pinta(c, 'FFB5D4F4', 'FF0C447C'); }   // rojo: menor · azul: mayor · sin color: igual
  // ---------- marca de agua y ID de descarga ----------
  // Los Excel que baja la app (respaldo, TOMA, MAESTRO y el del ajustador) llevan la marca en capas: imagen de fondo, encabezado y pie al imprimir, propiedades del archivo y,
  // en las hojas de datos de la TOMA y el MAESTRO, la columna Origen de cada fila. Sirve para saber de dónde viene un archivo si lo reenvían; no es una protección (el fondo se quita y no viaja al copiar celdas).
  var MARCA = { grande: 'BenitoStock', chica: 'generado con la app' };
  function ahoraLima() { return new Date(Date.now() - 5 * 3600000); }       // Lima es UTC-5 todo el año: la fecha se lee con los métodos UTC de este objeto
  function idDescarga() {                                                    // D-AAAAMMDD-HHMM-XXXX: hora de Lima + 4 caracteres al azar (sin 0, O, 1, I)
    var d = ahoraLima().toISOString(), ABC = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', r = new Uint8Array(4), s = '', i;
    try { crypto.getRandomValues(r); } catch (e) { for (i = 0; i < 4; i++) r[i] = Math.floor(Math.random() * 256); }
    for (i = 0; i < 4; i++) s += ABC.charAt(r[i] % 32);
    return 'D-' + d.slice(0, 10).replace(/-/g, '') + '-' + d.slice(11, 16).replace(':', '') + '-' + s;
  }
  function marcaPng() {                      // tira de fondo: texto gris muy claro en diagonal que Excel repite en mosaico. null si el navegador no puede dibujarla
    try {
      var cv = document.createElement('canvas'), x, u; cv.width = 420; cv.height = 260; x = cv.getContext('2d'); if (!x) return null;
      x.fillStyle = '#ffffff'; x.fillRect(0, 0, 420, 260); x.translate(210, 130); x.rotate(-Math.PI / 7); x.textAlign = 'center'; x.fillStyle = '#e6e6e3';
      x.font = 'bold 34px Arial'; x.fillText(MARCA.grande, 0, 0); x.font = '15px Arial'; x.fillText(MARCA.chica, 0, 26);
      u = cv.toDataURL('image/png'); return /^data:image\/png;base64,.{100,}/.test(u) ? u : null;    // un navegador que bloquea el canvas puede dar una imagen vacía: así no se mete en el archivo
    } catch (e) { return null; }
  }
  function marcar(wb, titulo, archivo, id) {  // se llama cuando el libro ya tiene todas sus hojas
    var png = marcaPng(), img = png ? wb.addImage({ base64: png, extension: 'png' }) : null;
    var enc = String(titulo).slice(0, 80).replace(/&/g, '&&');   // en el encabezado y pie de Excel «&» abre un código (&P = página): uno de verdad se escribe doble. Se corta ANTES de duplicarlo
    wb.worksheets.forEach(function (ws) {
      if (img !== null) ws.addBackgroundImage(img);
      ws.headerFooter.oddHeader = '&C&"Arial,Bold"BenitoStock · ' + enc;
      ws.headerFooter.oddFooter = '&L' + archivo + ' · descarga ' + id + '&RPágina &P de &N';
    });
    wb.creator = 'BenitoStock ' + VERSION; wb.lastModifiedBy = 'BenitoStock'; wb.company = 'BenitoStock'; wb.title = titulo;
    wb.description = 'Generado con BenitoStock ' + VERSION + ' · ID de descarga ' + id;
  }
  function archivoToma(prefijo, toma) {
    var nom = String(toma.nombre).replace(/[^A-Za-z0-9]+/g, '_').replace(/^_|_$/g, '').slice(0, 40) || 'toma';
    return prefijo + nom + '_' + ahoraLima().toISOString().slice(0, 10) + '.xlsx';
  }
  function armarExcel(d, archivo, idd) {
    var ws, wb = new window.ExcelJS.Workbook(); ws = wb.addWorksheet('Ajustes', { views: [{ state: 'frozen', ySplit: 1 }] });
    var cols = [['Código', 12], ['Descripción', 34], ['UDC', 10], ['Celda', 9], ['POS', 7], ['Lote', 13], ['Vcto', 12], ['Cant. sistema', 13], ['Cant. contada', 13], ['Cant. reconteo', 14], ['Lote real', 13], ['Vcto real', 12], ['Estado', 14], ['Obs', 32], ['CLAVE', 22]];
    encabezado(ws, cols);
    d.filas.filter(aMuestra).forEach(function (f) {
      var r = aRecon(f);
      var row = ws.addRow([aCod(f), aDesc(f), String(f.udc), f.celda, f.pos, aLote(f), aVcto(f) ? fmtVcto(aVcto(f)) : '', f.sistema, f.contado, r ? r.cantidad : null, f.lote_real || '', f.vcto_real ? fmtVcto(f.vcto_real) : '', aEstado(f), f.obs || '', f.id]);
      cantidad(row.getCell(9), f.contado, f.sistema); if (r) cantidad(row.getCell(10), r.cantidad, f.sistema);
      if (f.lote_real) pinta(row.getCell(11), 'FFFAEEDA', 'FF633806'); if (f.vcto_real) pinta(row.getCell(12), 'FFFAEEDA', 'FF633806');
      pinta(row.getCell(13), 'FFE6F1FB', 'FF0C447C'); pinta(row.getCell(14), 'FFE6F1FB', 'FF0C447C');
      row.getCell(13).dataValidation = { type: 'list', allowBlank: true, formulae: ['"Ajustado,No ajustado"'] };
    });
    ws.getColumn(15).hidden = true;                       // CLAVE: identifica la posición; el ajustador no la ve
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 15 } };
    marcar(wb, 'Ajustes · ' + ((d.unidad && d.unidad.nombre) || ''), archivo, idd);
    return wb.xlsx.writeBuffer();
  }
  // Paquete de análisis de una toma: un Excel con varias hojas, para guardarlo y analizarlo (trazabilidad, tiempos, incidencias).
  //   Resumen · Toma (una fila por posición) · Versiones (cada vez que alguien guardó una cantidad) · Unidades (quién y cuánto tardó) · Eventos · Anotaciones · Por artículo (falta o sobra por código)
  var FMT_HORA = 'dd/mm/yyyy hh:mm:ss';
  function horaExcel(s) {     // "2026-10-28 09:00:00" (hora de Lima) -> fecha de Excel que muestra esa misma hora
    var m = /^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2}):(\d{2})$/.exec(s || '');
    return m ? new Date(Date.UTC(+m[1], m[2] - 1, +m[3], +m[4], +m[5], +m[6])) : null;
  }
  function hojaDe(wb, nombre, cols, filas, arreglo) {
    var ws = wb.addWorksheet(nombre, { views: [{ state: 'frozen', ySplit: 1 }] });
    encabezado(ws, cols);
    filas.forEach(function (f) { var row = ws.addRow(arreglo(f)); row.eachCell(function (c) { if (c.value instanceof Date) c.numFmt = FMT_HORA; }); });
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: cols.length } };
    return ws;
  }
  // Falta o sobra por código en TODA la toma (suma de todas sus ubicaciones). Solo cuenta las posiciones contadas; el reconteo se muestra aparte, no se impone cuál vale.
  function porArticulo(filas) {
    var g = {}, lista = [];
    filas.forEach(function (f) {
      var cod = aCod(f); if (!cod) return;
      var a = g[cod]; if (!a) { a = g[cod] = { cod: cod, desc: '', ubic: 0, sis: 0, con: 0, falt: 0, sobr: 0, nfalt: 0, nsobr: 0, sin: 0, rec: 0 }; lista.push(a); }
      if (!a.desc && aDesc(f)) a.desc = aDesc(f);
      a.ubic++; if (f.n_reconteos) a.rec++;
      if (f.contado === null || f.contado === undefined) { a.sin++; return; }
      var d = f.contado - f.sistema; a.sis += f.sistema; a.con += f.contado;
      if (d < 0) { a.falt -= d; a.nfalt++; } else if (d > 0) { a.sobr += d; a.nsobr++; }
    });
    lista.forEach(function (a) {
      a.neto = a.con - a.sis;
      a.res = a.sin === a.ubic ? 'Sin contar' : a.neto < 0 ? 'Falta' : a.neto > 0 ? 'Sobra' : (a.nfalt || a.nsobr) ? 'Cuadra (se compensa entre ubicaciones)' : 'Cuadra';
    });
    lista.sort(function (x, y) { return x.neto - y.neto || ordenNat(x.cod, y.cod); });       // lo que más falta, primero
    return lista;
  }
  function armarPaquete(toma, res, filas, d, archivo, idd) {
    var wb = new window.ExcelJS.Workbook(), rs = wb.addWorksheet('Resumen'), hoy = ahoraLima().toISOString().slice(0, 16).split('T');
    rs.columns = [{ width: 38 }, { width: 24 }];
    function par(a, b, neg) { var r = rs.addRow([a, b]); if (neg) r.getCell(1).font = { bold: true }; }
    par('Toma', toma.nombre, true); par('ID de la toma', toma.id); par('Estado', toma.estado === 'abierta' ? 'Abierta' : 'Cerrada'); par('Abierta por', toma.abierta_por || ''); par('Abierta el', toma.abierta_en || ''); par('Cerrada el', toma.cerrada_en || '—');
    par('Paquete bajado el', fmtVcto(hoy[0]) + ' ' + hoy[1]); par('ID de descarga', idd); rs.addRow([]);
    par('Posiciones', res.total, true); par('Contadas', res.contadas); par('Sin contar', res.sin_contar); par('Contadas como vacías', res.vacias);
    par('Con menos que el sistema (rojo)', res.menos); par('Con más que el sistema (azul)', res.mas); par('Con lote o vencimiento distinto', res.lote_vcto); par('Reconteos pedidos', res.reconteos);
    if (res.conformes !== undefined) { par('Conformes (cuadran con el sistema)', res.conformes); par('Ajustadas', res.ajustadas); par('No ajustadas', res.no_ajustadas); par('Con diferencia sin revisar', res.sin_revisar); }   // toma archivada con una versión anterior: no trae estas cifras
    par('Unidades', Object.keys(res.unidades).map(function (k) { return k + ': ' + res.unidades[k]; }).join(' · ')); rs.addRow([]);
    par('Última persona que contó cada posición', 'Posiciones', true); res.contadores.forEach(function (c) { par(c.usuario, c.posiciones); }); rs.addRow([]);
    par('Cómo leer este archivo', '', true);
    par('Toma', 'Una fila por posición. Diferencia = contado − sistema (rojo: menos · azul: más). El reconteo se muestra aparte.');
    par('Versiones', 'Cada vez que alguien guardó una cantidad, con la anterior, la hora del celular y la del servidor. Para trazabilidad y tiempos.');
    par('Unidades', 'Cada pasillo, torre o reconteo: quién lo contó, cuándo lo tomó y cuándo lo cerró (minutos); y quién lo ajustó, cuándo lo tomó y cuándo terminó.');
    par('Estado ajuste', 'Conforme = el valor que vale (último reconteo, si no el primer conteo) cuadra con el sistema. Ajustado / No ajustado = lo que anotó el ajustador.');
    par('Corregido por', 'Quien anuló o corrigió un producto que el contador registró por error, cuándo y por qué. El contador original sigue en «Contó»; la versión anterior y la nueva están en la hoja Versiones.');
    par('Eventos y Anotaciones', 'Lo que pasó en la toma (liberaciones con su motivo, reconteos) y todo lo que anotó el ajustador.');
    par('Por artículo', 'Falta o sobra por código sumando todas sus ubicaciones. Guarda el paquete de cada toma: un código que falta o sobra toma tras toma es lo que hay que investigar.');
    par('Clave de ubicación', 'Identifica la posición entre tomas (pasillo|UDC|POS). Sirve mientras el WMS no cambie sus códigos.');
    par('Tiempos', 'Al calcular velocidad ignora pausas de más de 10 minutos entre dos guardados (almuerzo, descanso).');
    par('Marca de agua', 'Cada hoja lleva de fondo «' + MARCA.grande + '» y, al imprimir, el nombre del archivo y el ID de descarga. Sirve para saber de dónde viene el archivo si lo reenvían; no es una protección: el fondo se puede quitar.');
    par('Confidencial', 'Contiene datos del almacén y de las personas que contaron. Úsalo para mejorar el proceso, no como prueba por sí solo.');

    var ws = wb.addWorksheet('Toma', { views: [{ state: 'frozen', ySplit: 1 }] });
    encabezado(ws, [['Nave', 8], ['Pasillo / Torre', 14], ['UDC', 10], ['Celda', 9], ['POS', 7], ['Código', 12], ['Descripción', 34], ['Lote', 13], ['Vcto', 12], ['Stock sistema', 13], ['Contado', 11], ['Diferencia', 12],
      ['Reconteo', 11], ['Dif. reconteo', 13], ['Lote real', 13], ['Vcto real', 12], ['Situación', 12], ['Contó', 12], ['Hora', 17], ['Reconteo por', 13], ['Estado ajuste', 14], ['Obs ajustador', 30], ['Ajustó', 12], ['Hora ajuste', 17], ['Obs contador', 30],
      ['Corregido por', 13], ['Hora corrección', 17], ['Motivo corrección', 30], ['Clave ubicación', 26], ['ID toma', 18], ['CLAVE', 22]]);
    filas.forEach(function (f) {
      var torre = f.torre !== null && f.torre !== undefined, sinRec = f.reconteo === null || f.reconteo === undefined;
      var row = ws.addRow([torre ? 'Modula' : f.nave, torre ? 'Torre ' + f.torre : f.pasillo, String(f.udc), f.celda, f.pos, aCod(f), aDesc(f), aLote(f), aVcto(f) ? fmtVcto(aVcto(f)) : '', f.sistema,
        f.contado, f.contado === null ? '' : f.contado - f.sistema, sinRec ? null : f.reconteo, sinRec ? '' : f.reconteo - f.sistema, f.lote_real || '', f.vcto_real ? fmtVcto(f.vcto_real) : '',
        f.contado === null ? 'Sin contar' : (f.vacia ? 'Vacía' : 'Contada'), f.contado_por || '', f.contado_en || '', f.reconteo_por || '', f.estado || '', f.obs || '', f.ajustador || '', f.ajuste_hora || '', f.obs_contador || '', f.corregido_por || '', f.corregido_en || '', f.motivo_correccion || '', f.clave || '', toma.id, f.id]);
      cantidad(row.getCell(11), f.contado, f.sistema); if (!sinRec) cantidad(row.getCell(13), f.reconteo, f.sistema);
      if (f.lote_real) pinta(row.getCell(15), 'FFFAEEDA', 'FF633806'); if (f.vcto_real) pinta(row.getCell(16), 'FFFAEEDA', 'FF633806');
    });
    ws.getColumn(31).hidden = true;                       // CLAVE: identifica la posición dentro de la toma (útil para otro sistema); no estorba a la vista
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 31 } };

    hojaDe(wb, 'Versiones', [['ID toma', 18], ['Clave ubicación', 26], ['Unidad', 22], ['UDC', 10], ['POS', 7], ['Código', 12], ['Contador', 13], ['Cantidad', 10], ['Cantidad anterior', 11], ['N.º versión', 9], ['Vacía', 8],
      ['Hora (celular)', 20], ['Hora (servidor)', 20], ['Segundos desde su guardado anterior', 16], ['Lote real', 13], ['Vcto real', 12], ['Obs', 28], ['Es reconteo', 10], ['N.º pedido', 9], ['Corregido por', 13], ['Hora corrección', 20], ['Motivo corrección', 30]], d.versiones, function (v) {
        return [toma.id, v.clave || '', v.unidad || '', v.udc ? String(v.udc) : '', v.pos || '', v.codigo || '', v.usuario, v.cantidad, v.antes === null || v.antes === undefined ? null : v.antes, v.version, v.vacia ? 'Sí' : 'No',
          horaExcel(v.hora), horaExcel(v.hora_srv), v.seg === null || v.seg === undefined ? null : v.seg, v.lote_real || '', v.vcto_real ? fmtVcto(v.vcto_real) : '', v.obs || '', v.reconteo ? 'Sí' : 'No', v.pedido_n === null || v.pedido_n === undefined ? null : v.pedido_n,
          v.corregido_por || '', horaExcel(v.corregido_en), v.motivo_correccion || '']; });
    hojaDe(wb, 'Unidades', [['ID toma', 18], ['Unidad', 24], ['Tipo', 9], ['Zona', 12], ['Nave', 7], ['Pasillo / Torre', 14], ['Estado', 12], ['Contador', 13], ['Tomada', 20], ['Cerrada por', 13], ['Cerrada', 20], ['Minutos', 9],
      ['Posiciones', 10], ['Contadas', 10], ['Versiones', 10], ['Reconteo de', 14], ['N.º pedido', 9], ['Pedido por', 13], ['Pedido el', 20], ['Último movimiento', 20], ['Ajustador', 13], ['Ajuste tomado', 20], ['Ajuste terminado', 20], ['Minutos de ajuste', 10]], d.unidades, function (u) {
        var torre = u.torre !== null && u.torre !== undefined;
        return [toma.id, u.nombre, u.tipo, u.zona || '', torre || u.tipo === 'puntual' ? '' : u.nave, torre ? 'Torre ' + u.torre : u.tipo === 'puntual' ? etq(u).rotulo : u.pasillo, u.estado, u.operador || '', horaExcel(u.tomado_en), u.cerrado_por || '', horaExcel(u.cerrado_en),
          u.minutos === null || u.minutos === undefined ? null : u.minutos, u.posiciones, u.contadas, u.versiones, u.reconteo_de || '', u.pedido_n === null || u.pedido_n === undefined ? null : u.pedido_n, u.pedido_por || '', horaExcel(u.pedido_en), horaExcel(u.ultimo_movimiento),
          u.ajustador || '', horaExcel(u.ajuste_tomado_en), horaExcel(u.ajuste_terminado_en), u.ajuste_minutos === null || u.ajuste_minutos === undefined ? null : u.ajuste_minutos]; });
    hojaDe(wb, 'Eventos', [['ID toma', 18], ['Hora', 20], ['Usuario', 14], ['Acción', 24], ['Detalle', 70]], d.eventos, function (e) { return [toma.id, horaExcel(e.ts), e.usuario || '', e.accion, e.detalle || '']; });
    hojaDe(wb, 'Anotaciones', [['ID toma', 18], ['Hora', 20], ['Ajustador', 13], ['Clave ubicación', 26], ['Unidad', 22], ['UDC', 10], ['POS', 7], ['Código', 12], ['Estado', 14], ['Obs', 40]], d.anotaciones, function (a) {
      return [toma.id, horaExcel(a.ts), a.ajustador, a.clave || '', a.unidad || '', a.udc ? String(a.udc) : '', a.pos || '', a.codigo || '', a.estado || '', a.obs || '']; });
    var pa = hojaDe(wb, 'Por artículo', [['ID toma', 18], ['Código', 12], ['Descripción', 36], ['Ubicaciones', 11], ['Stock sistema (contadas)', 14], ['Contado', 11], ['Diferencia neta', 12], ['Falta (u)', 10], ['Sobra (u)', 10],
      ['Ubic. con falta', 10], ['Ubic. con sobra', 10], ['Ubic. sin contar', 10], ['Ubic. con reconteo', 10], ['Resultado', 34]], porArticulo(filas), function (a) {
        return [toma.id, a.cod, a.desc, a.ubic, a.sis, a.con, a.neto, a.falt, a.sobr, a.nfalt, a.nsobr, a.sin, a.rec, a.res]; });
    pa.eachRow(function (row, n) { if (n > 1) { var r = row.getCell(14).value; if (r === 'Falta') pinta(row.getCell(14), 'FFF7C1C1', 'FF791F1F'); else if (r === 'Sobra') pinta(row.getCell(14), 'FFB5D4F4', 'FF0C447C'); } });
    marcar(wb, 'Paquete de ' + toma.nombre, archivo, idd);
    return wb.xlsx.writeBuffer();
  }
  // ---------- hoja POSICIONES (antes se bajaba suelta como «BASE»): todo lo contado de UNA toma ----------
  // 24 columnas fijas y en este orden (las 22 primeras no se mueven: hay dashboards que las pegan; es el contrato con quien la pega en su Excel o su Power BI), una fila por posición, sin nombres de personas ni observaciones libres.
  // Sale de las mismas filas que la hoja «Toma» del respaldo: una prueba compara las dos posición por posición.
  var BASE_COLS = ['ID toma', 'Fecha toma', 'Nave', 'Pasillo / Torre', 'UDC', 'Celda', 'POS', 'Código', 'Descripción', 'Lote', 'Vcto', 'Stock sistema', 'Contado', 'Diferencia', 'Reconteo', 'Dif. reconteo', 'Lote real', 'Vcto real', 'Situación', 'Estado ajuste', 'Clave ubicación', 'Origen', 'Corregido', 'Motivo corrección'];
  var BASE_ANCHOS = [20, 12, 9, 13, 9, 8, 6, 10, 30, 10, 12, 9, 9, 10, 10, 10, 10, 12, 11, 13, 26, 42, 11, 34];
  var F_FECHA = 'dd/mm/yyyy';
  var F_DIF = '[Blue]+0;[Red]-0;0';     // secciones: positivo;negativo;cero. En la del negativo Excel muestra el valor ABSOLUTO, por eso el «-» va escrito a mano. Rojo = menos, azul = más.
  var BASE_FORMATOS = { 2: F_FECHA, 11: F_FECHA, 14: F_DIF, 16: F_DIF, 18: F_FECHA };
  function fechaDe(s) {     // «27/10/2026 09:00» (como la entrega el servidor) o «2029-06-18» -> fecha de Excel (medianoche UTC: Excel muestra ese mismo día). null si no se entiende
    var m = /^(\d{2})\/(\d{2})\/(\d{4})/.exec(s || '');
    if (m) return new Date(Date.UTC(+m[3], m[2] - 1, +m[1]));
    m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s || ''); return m ? new Date(Date.UTC(+m[1], m[2] - 1, +m[3])) : null;
  }
  function filaBase(toma, f, origen, fecha) {       // todo lo vacío va como null (una celda vacía), no como texto vacío; undefined saltaría la celda y perdería su formato
    var torre = f.torre !== null && f.torre !== undefined, sin = f.contado === null || f.contado === undefined, sinRec = f.reconteo === null || f.reconteo === undefined;
    return [toma.id, fecha, torre ? 'Modula' : f.nave ? 'Nave ' + f.nave : null, torre ? 'Torre ' + f.torre : f.pasillo || null, String(f.udc), f.celda || null, f.pos, aCod(f), aDesc(f), aLote(f) || null, fechaDe(aVcto(f)),
      f.sistema, sin ? null : f.contado, sin ? null : f.contado - f.sistema, sinRec ? null : f.reconteo, sinRec ? null : f.reconteo - f.sistema, f.lote_real || null, fechaDe(f.vcto_real),
      sin ? 'Sin contar' : (f.vacia ? 'Vacía' : 'Contada'), f.estado || null, f.clave || null, origen, f.corregido_por ? 'Sí' : null, f.motivo_correccion || null];
  }
  // Hoja plana (la usan POSICIONES y UNIDADES del archivo TOMA): encabezado amarillo fijo, pestaña naranja y el formato de cada columna puesto en la columna (lo heredan también las celdas vacías).
  function hojaPlana(wb, nombre, cols, anchos, formatos) {
    var ws = wb.addWorksheet(nombre, { views: [{ state: 'frozen', ySplit: 1 }], properties: { tabColor: { argb: 'FFFF7A1A' } } }), h = ws.getRow(1);
    cols.forEach(function (n, i) { var c = ws.getColumn(i + 1); c.width = anchos[i]; if (formatos[i + 1]) c.numFmt = formatos[i + 1]; });
    cols.forEach(function (n, i) { var c = h.getCell(i + 1); c.value = n; c.font = { bold: true, color: { argb: 'FF14161B' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFC21A' } }; c.alignment = { wrapText: true, vertical: 'middle' }; });
    h.height = 30; return ws;
  }
  function hojaLeeme(wb, titulo, pares) {
    var ley = wb.addWorksheet('LÉEME'); ley.getColumn(1).width = 24; ley.getColumn(2).width = 120;
    ley.addRow([titulo]); ley.getRow(1).font = { bold: true, size: 14 };
    pares.forEach(function (p) {
      var r = ley.addRow(p); r.getCell(1).font = { bold: true }; r.getCell(1).alignment = { vertical: 'top' }; r.getCell(2).alignment = { wrapText: true, vertical: 'top' };
    });
  }
  // ---------- hoja UNIDADES: una fila por pasillo, torre, puntual o reconteo de UNA toma (quién lo contó, cuánto tardó, quién lo ajustó) ----------
  // 23 columnas fijas (el archivo TOMA les agrega 8 de tiempos). Nave y Pasillo / Torre se escriben igual que en POSICIONES (Nave 3, Modula, Torre 2) para poder filtrar las dos hojas por lo mismo. Sale de la hoja «Unidades» del respaldo
  // (paqueteToma): una prueba compara las dos fila por fila. Lleva códigos de usuario (quién contó y quién ajustó): es confidencial; POSICIONES no los lleva.
  var UNI_COLS = ['ID toma', 'Fecha toma', 'Unidad', 'Tipo', 'Zona', 'Nave', 'Pasillo / Torre', 'Estado', 'Contador', 'Tomada', 'Cerrada', 'Minutos', 'Posiciones', 'Contadas', 'Reconteo de', 'N.º pedido', 'Pedido por', 'Pedido el', 'Ajustador', 'Ajuste tomado', 'Ajuste terminado', 'Minutos de ajuste', 'Origen'];
  var UNI_ANCHOS = [20, 12, 32, 10, 13, 9, 13, 11, 13, 19, 19, 9, 10, 10, 16, 9, 13, 19, 13, 19, 19, 10, 42];
  var UNI_FORMATOS = { 2: F_FECHA, 10: FMT_HORA, 11: FMT_HORA, 18: FMT_HORA, 20: FMT_HORA, 21: FMT_HORA };
  function filaExcelUnidad(toma, u, origen, fecha) {      // (filaUnidad ya existe: dibuja la fila de la lista de unidades)
    var torre = u.torre !== null && u.torre !== undefined, n = function (x) { return x === null || x === undefined ? null : x; };
    return [toma.id, fecha, u.nombre, u.tipo, u.zona || null, torre ? 'Modula' : u.nave ? 'Nave ' + u.nave : null, torre ? 'Torre ' + u.torre : u.pasillo || null, u.estado, u.operador || null, horaExcel(u.tomado_en), horaExcel(u.cerrado_en),
      n(u.minutos), u.posiciones, u.contadas, u.reconteo_de || null, n(u.pedido_n), u.pedido_por || null, horaExcel(u.pedido_en), u.ajustador || null, horaExcel(u.ajuste_tomado_en), horaExcel(u.ajuste_terminado_en), n(u.ajuste_minutos), origen];
  }
  // ---------- archivo TOMA: todo lo de UNA toma en 7 hojas, para pegarlo en la plantilla MAESTRO (Decisión 77, Fase 3a) ----------
  // POSICIONES (24 columnas) · UNIDADES (23 columnas + 8 de tiempos del contador) · INCIDENCIAS · POR CÓDIGO · FRANJAS · PAUSAS · LÉEME. Solo valores: las cuentas las hace el MAESTRO.
  // Sale de excelToma (posiciones), paqueteToma 'unidades' y tiemposToma. NO es el respaldo: no se registra y no habilita Archivar. Las hojas con personas (UNIDADES, INCIDENCIAS, FRANJAS, PAUSAS) son confidenciales.
  var UMBRAL_PAUSA = 5;      // minutos: un hueco entre dos guardados cuenta si lo SUPERA (exactamente 5,0 no); el servidor guarda además todo hueco de 3 min o más en PAUSAS
  var UNI_TOMA_COLS = UNI_COLS.concat(['1.er guardado', 'Último guardado', 'Min. abierta', 'Huecos > ' + UMBRAL_PAUSA + ' min', 'Min. en pausa', 'Mayor hueco (min)', 'Ritmo mediano (s)', 'Con diferencia']);
  var UNI_TOMA_ANCHOS = UNI_ANCHOS.concat([19, 19, 10, 10, 10, 10, 10, 10]);
  var UNI_TOMA_FORMATOS = { 2: F_FECHA, 10: FMT_HORA, 11: FMT_HORA, 18: FMT_HORA, 20: FMT_HORA, 21: FMT_HORA, 24: FMT_HORA, 25: FMT_HORA };
  var INC_COLS = ['ID toma', 'Tipo', 'Incidencia', 'Unidad', 'Código', 'Clave ubicación', 'Detalle', 'Cantidad', 'Responsable', 'Origen'];
  var PC_COLS = ['ID toma', 'Código', 'Descripción', 'Ubicaciones contadas', 'Diferencia neta', 'Origen'];
  var FRA_COLS = ['ID toma', 'Contador', 'Unidad', 'Franja inicio', 'Franja n.º', 'Guardados', 'Origen'];
  var PAU_COLS = ['ID toma', 'Contador', 'Unidad', 'Tipo', 'Desde', 'Hasta', 'Min', 'Desde servidor', 'Hasta servidor', 'Confirma servidor', 'Antes (UDC·POS)', 'Después (UDC·POS)', 'Origen'];
  // lo que hay que mirar de la toma, una fila por cosa y en orden de tipo: c diferencia grande · d reconteo · e corrección de registro · f lote o vcto distinto · g sin contar al cerrar la unidad · h «No ajustado»
  function incidenciasToma(toma, filas, origen) {
    var T = { c: [], d: [], e: [], f: [], g: [], h: [] }, resp = toma.abierta_por || '', hay = function (x) { return x !== null && x !== undefined; };
    function fila(t, nombre, f, detalle, cant) { T[t].push([toma.id, t, nombre, f.unidad || null, aCod(f) || null, f.clave || null, detalle, cant, resp, origen]); }
    filas.forEach(function (f) {
      var sin = !hay(f.contado), dif = sin ? 0 : f.contado - f.sistema, partes = [];
      if (!sin && difGrande(dif, f.sistema)) fila('c', 'Diferencia grande ⚠', f, 'sistema ' + f.sistema + ' → contado ' + f.contado, Math.abs(dif));
      if (hay(f.reconteo)) fila('d', 'Reconteo pedido', f, '1.º ' + (sin ? '—' : f.contado) + ' · reconteo ' + f.reconteo, 1);
      if (f.corregido_por) fila('e', 'Corrección de registro', f, f.motivo_correccion || '', 1);
      if (f.lote_real) partes.push('lote ' + (aLote(f) || '—') + ' → ' + f.lote_real);
      if (f.vcto_real) partes.push('vcto ' + (fmtVcto(aVcto(f)) || '—') + ' → ' + fmtVcto(f.vcto_real));
      if (partes.length) fila('f', 'Lote o vencimiento distinto', f, partes.join(' · '), 1);
      if (sin && f.u_estado === 'Cerrado' && aCod(f)) fila('g', 'Sin contar al cerrar la unidad', f, 'la unidad se cerró sin contar esta posición', 1);
      if (f.estado === 'No ajustado') fila('h', 'No ajustado', f, 'diferencia ' + (dif > 0 ? '+' : '') + dif, Math.abs(dif));
    });
    return T.c.concat(T.d, T.e, T.f, T.g, T.h);
  }
  // Decisión 87: cruces mal ubicados (sobra en un lugar y falta en otro), sobrantes y faltantes FINALES de la toma. La cuenta la hace maestro.js (la misma que prueba el generador de ejemplos); el estado de cada cruce
  // (Pendiente, Tomado, Movido, No es cruce) lo guarda el servidor. Si la app no cargó maestro.js, se detiene con un mensaje en vez de bajar un archivo sin estas hojas.
  function crucesToma(toma, filas, estados, origen) {
    var M = window.Maestro;
    if (!M || !M.cruzar) throw new Error('No se cargó el módulo del MAESTRO. Cierra y abre la app e inténtalo de nuevo.');
    return M.filasCruces(M.cruzar(filas, estados, {
      cod: aCod, desc: aDesc, lote: function (f) { return f.lote_real || aLote(f) || ''; },
      lugar: function (f) { var torre = f.torre !== null && f.torre !== undefined; return { nave: torre ? 'Modula' : f.nave ? 'Nave ' + f.nave : null, pasillo: torre ? 'Torre ' + f.torre : f.pasillo || null, udc: String(f.udc), celda: f.celda || null, pos: f.pos, clave: f.clave || null }; }
    }), toma.id, origen);
  }
  // las nueve hojas de datos de una toma, las mismas para el archivo TOMA y para el MAESTRO; devuelve cada una por su nombre corto (uni, pa y pc las usa el MAESTRO para sus columnas de ayuda)
  function hojasDatosToma(wb, toma, filas, unidades, tiempos, idd, estados) {
    var fecha = fechaDe(toma.abierta_en), origen = MARCA.grande + ' · ' + toma.id + ' · ' + idd, vacio = function (x) { return x === null || x === undefined ? null : x; }, op = {}, h = {};
    function hoja(nombre, cols, anchos, formatos, datos) {
      var ws = hojaPlana(wb, nombre, cols, anchos, formatos); datos.forEach(function (r) { ws.addRow(r); });
      ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: cols.length } }; return ws;
    }
    tiempos.unidades.forEach(function (t) { if (t.es_operador) op[t.unidad] = t; });      // el tiempo de cada unidad es el de su contador (el que la tomó), no el de quien guardó una posición suelta
    h.pos = hoja('POSICIONES', BASE_COLS, BASE_ANCHOS, BASE_FORMATOS, filas.map(function (f) { return filaBase(toma, f, origen, fecha); }));
    h.uni = hoja('UNIDADES', UNI_TOMA_COLS, UNI_TOMA_ANCHOS, UNI_TOMA_FORMATOS, unidades.map(function (u) {
      var t = op[u.id], r = filaExcelUnidad(toma, u, origen, fecha);
      return r.concat(t ? [horaExcel(t.primero), horaExcel(t.ultimo), vacio(t.min_abierta), vacio(t.huecos), vacio(t.min_pausa), vacio(t.mayor_hueco), vacio(t.ritmo_seg), vacio(t.con_dif)] : [null, null, null, null, null, null, null, null]);
    }));
    h.inc = hoja('INCIDENCIAS', INC_COLS, [20, 7, 30, 24, 10, 26, 40, 10, 13, 42], {}, incidenciasToma(toma, filas, origen));
    h.pc = hoja('POR CÓDIGO', PC_COLS, [20, 10, 34, 12, 12, 42], { 5: F_DIF }, porArticulo(filas).filter(function (a) { return a.sin < a.ubic; })
      .sort(function (x, y) { return x.cod < y.cod ? -1 : x.cod > y.cod ? 1 : 0; }).map(function (a) { return [toma.id, a.cod, a.desc, a.ubic - a.sin, a.neto, origen]; }));
    h.fr = hoja('FRANJAS', FRA_COLS, [20, 13, 32, 19, 10, 10, 42], { 4: FMT_HORA }, tiempos.franjas.map(function (x) { return [toma.id, x.contador, x.nombre, horaExcel(x.inicio), x.n, x.guardados, origen]; }));
    h.pa = hoja('PAUSAS', PAU_COLS, [20, 13, 32, 10, 19, 19, 8, 19, 19, 10, 14, 14, 42], { 5: FMT_HORA, 6: FMT_HORA, 8: FMT_HORA, 9: FMT_HORA }, tiempos.pausas.map(function (x) {
      return [toma.id, x.contador, x.nombre, x.tipo, horaExcel(x.desde), horaExcel(x.hasta), vacio(x.min), horaExcel(x.desde_srv), horaExcel(x.hasta_srv), x.confirma, x.antes || null, x.despues || null, origen]; }));
    var cz = crucesToma(toma, filas, estados, origen), CC = window.Maestro.COLS_CRUCES, ancho = [20, 10, 30, 10, 9, 13, 9, 9, 6, 10, 11, 12, 11, 14, 26, 42];
    h.cru = hoja('CRUCES', CC.CRUCES, [20, 10, 30, 8, 8, 8, 12, 10, 12, 12, 42], {}, cz.cruces);
    h.sob = hoja('SOBRANTES', CC.SOBRANTES, ancho, {}, cz.sobrantes);
    h.fal = hoja('FALTANTES', CC.FALTANTES, ancho, {}, cz.faltantes);
    return h;
  }
  function armarToma(toma, filas, unidades, tiempos, archivo, idd, estados) {
    var wb = new window.ExcelJS.Workbook(), abierta = toma.estado !== 'cerrada';
    hojasDatosToma(wb, toma, filas, unidades, tiempos, idd, estados);
    hojaLeeme(wb, 'TOMA de «' + toma.nombre + '»', [
      ['Qué es', 'Todo lo de UNA toma en un solo archivo, para pegarlo en tu plantilla MAESTRO: nueve hojas de datos (POSICIONES, UNIDADES, INCIDENCIAS, POR CÓDIGO, FRANJAS, PAUSAS, CRUCES, SOBRANTES y FALTANTES) con siempre las mismas columnas en el mismo orden. Son valores, sin fórmulas: las cuentas las hace el MAESTRO.'],
      ['Estado de la toma', abierta ? 'Se bajó con la toma ABIERTA: es una foto de este momento, no un cierre. Cuando la cierres, descárgala otra vez.' : 'La toma estaba cerrada cuando se bajó.'],
      ['Cómo usarla', 'En el MAESTRO, pega cada hoja debajo de la hoja del mismo nombre (sin la fila de títulos). La columna «ID toma» dice de qué toma es cada fila y permite detectar una toma pegada dos veces.'],
      ['POSICIONES', 'Una fila por posición, siempre las mismas 24 columnas en el mismo orden (las 22 primeras no cambian: hay dashboards que las pegan; al final van «Corregido» y «Motivo corrección»): stock del sistema, contado, diferencia, reconteo, lote y vencimiento reales, situación y estado del ajuste. Sin nombres de personas ni observaciones libres, salvo el motivo de una corrección.'],
      ['Diferencia', 'Contado − sistema (rojo: menos · azul: más). «Reconteo» y «Dif. reconteo» se llenan solo si esa posición se recontó. Las posiciones «Sin contar» no traen contado ni diferencia.'],
      ['Situación', 'Contada, Vacía (el contador la marcó vacía) o Sin contar (nadie la contó todavía).'],
      ['Estado ajuste', 'Conforme (el valor que vale cuadra con el sistema), Ajustado o No ajustado (lo que anotó el ajustador). Vacío si todavía no hay nada que decir.'],
      ['Celda', 'En un inventario puntual (por código) la celda lleva delante el lugar, por ejemplo «N3-B-MIN · 3BA1», y Nave y Pasillo quedan vacíos. En Modula, Pasillo / Torre dice «Torre 2» y la celda va vacía.'],
      ['Clave ubicación', 'Identifica la posición entre tomas (pasillo|UDC|POS). Sirve mientras el WMS no cambie sus códigos.'],
      ['Corregido', '«Sí» si el ajustador o el administrador anuló o corrigió un producto que el contador registró por error; el motivo va en la columna siguiente. Quién lo corrigió no va en esta hoja (está en el respaldo).'],
      ['UNIDADES', 'Una fila por pasillo, torre, puntual o reconteo: quién lo contó, cuándo lo tomó y lo cerró, cuántos minutos tardó, cuántas posiciones tenía, y quién lo ajustó y cuánto tardó, más 8 columnas de tiempos del contador de la unidad (1.er y último guardado, minutos abierta, huecos de más de ' + UMBRAL_PAUSA + ' minutos, minutos en pausa, mayor hueco, ritmo mediano en segundos entre guardados y posiciones con diferencia). Vacías si esa unidad no tiene guardados.'],
      ['Contador y Ajustador', 'Son el código de usuario con el que entra cada persona (por ejemplo «AndyGu»); la app no guarda nombres reales. Contador = quién contó la unidad; Ajustador = quién la ajustó. En un reconteo, Contador es quien lo recontó.'],
      ['Minutos', 'Tomada y Cerrada son la hora de Lima. Minutos = de que se tomó a que se cerró (incluye pausas). Minutos de ajuste = de que se tomó el ajuste a que se terminó. Posiciones y Contadas sirven para calcular posiciones por hora.'],
      ['Nave y Pasillo / Torre', 'Se escriben igual en POSICIONES y en UNIDADES: «Nave 3» y el pasillo; en Modula, Nave dice «Modula» y Pasillo / Torre dice «Torre 2». Un inventario puntual (por código) no tiene nave ni pasillo: su lugar va en la columna Unidad.'],
      ['Reconteo de, N.º pedido, Pedido por', 'Solo se llenan en las unidades de reconteo: de qué unidad viene, el número del pedido, quién lo pidió y cuándo.'],
      ['INCIDENCIAS', 'Lo que conviene mirar, una fila por cosa. Tipo c = diferencia grande ⚠ (20 unidades o más, o la mitad del stock con 5 como mínimo), d = reconteo pedido, e = corrección de un registro, f = lote o vencimiento distinto, g = posición sin contar en una unidad ya cerrada, h = diferencia que el ajustador dejó «No ajustado». Responsable = quien abrió la toma.'],
      ['POR CÓDIGO', 'Diferencia neta de cada código en esta toma, sumando sus ubicaciones contadas (lo que nadie contó no aparece). Sirve para ver qué códigos repiten falta o sobra de una toma a otra.'],
      ['FRANJAS', 'Cuántos guardados hizo cada contador en cada franja de 15 minutos (hora de Lima), desde que tomó la unidad hasta su último guardado; incluye las franjas sin guardados.'],
      ['PAUSAS', 'El arranque (de que tomó la unidad al primer guardado) y cada hueco de 3 minutos o más entre dos guardados del mismo contador, con la hora del celular y la del servidor (Confirma servidor = «Sí» si coinciden en ±1 minuto) y entre qué posiciones ocurrió. El MAESTRO decide cuáles cuentan según su umbral.'],
      ['CRUCES, SOBRANTES y FALTANTES', 'Un cruce mal ubicado es un código que SOBRA en un lugar y FALTA en otro de la misma toma: lo correcto es mover el físico, no ajustar cada lado por separado. CRUCES: una fila por código con pareja (sobran, faltan, cuánto se cruza, estado: Pendiente, Tomado, Movido o No es cruce, y quién lo atendió). SOBRANTES y FALTANTES: lo que queda sin pareja, con código, lote, nave, pasillo o torre, UDC, celda, POS y cantidad; «Sobrante final» / «Faltante final» ya descuenta lo que se cruza (se calcula como si todos los cruces posibles se hicieran; la columna Estado del cruce dice cuáles ya se movieron). La cantidad del código va solo en la primera fila de cada código: se puede sumar la columna sin repetir.'],
      ['Qué no incluyen', 'El cruce se arma solo por código y solo con posiciones CONTADAS: si una posición sin contar tenía el faltante, el sobrante puede seguir cruzándose con ella. Las posiciones que el ajustador ya marcó Ajustado o No ajustado no entran (están en POSICIONES). Un sobrante no prueba una pérdida ni un robo: puede ser un error del WMS, un movimiento no registrado o una ubicación mal leída.'],
      ['Límites de los tiempos', 'Un hueco prueba que no hubo guardados, no el porqué (descanso, buscar un producto, una falla de señal o de equipo). No ve qué hace la persona fuera de la app. Úsalo para mejorar el proceso, no como prueba por sí solo.'],
      ['Origen', 'Marca de la app en cada fila: «' + MARCA.grande + ' · ID de la toma · ID de descarga». Viaja con los datos aunque copies solo las filas; el fondo y el encabezado, no.'],
      ['Marca de agua', 'Cada hoja lleva de fondo «' + MARCA.grande + '» y, al imprimir, el nombre del archivo y el ID de descarga. Sirve para saber de dónde viene el archivo si lo reenvían; no es una protección: el fondo se puede quitar.'],
      ['Confidencial', 'UNIDADES, INCIDENCIAS, FRANJAS y PAUSAS dicen qué código de usuario contó o ajustó cada cosa y a qué hora: son datos de personas (Ley 29733). POSICIONES y POR CÓDIGO no llevan personas. No lo reenvíes sin permiso.']]);
    marcar(wb, 'TOMA de ' + toma.nombre, archivo, idd);
    return wb.xlsx.writeBuffer();
  }
  // ---------- archivo MAESTRO: la plantilla con las cuentas ya armada y los datos de ESTA toma (Decisión 77, Fase 3b) ----------
  // Las cuatro hojas con fórmulas (Dashboard, TIEMPOS, LÍNEA y TOMAS) las construye maestro.js, el MISMO módulo con el que el generador de analisis/ arma y prueba los ejemplos; las seis de datos son las del archivo TOMA.
  // La app no calcula las fórmulas (HyperFormula es GPL y solo se usa en las pruebas): el archivo sale sin resultados guardados y Excel los calcula al abrirlo. En «Vista protegida» Excel NO calcula, por eso el aviso
  // de la fila 3 del Dashboard lleva guardado el texto «Habilitar edición». NO es el respaldo: no se registra y no habilita Archivar.
  function armarMaestro(toma, filas, unidades, tiempos, archivo, idd, estados) {
    if (!window.Maestro) throw new Error('No se cargó el módulo del MAESTRO. Cierra y abre la app e inténtalo de nuevo.');
    var abierta = toma.estado !== 'cerrada', wb = new window.ExcelJS.Workbook(), M, h;
    // las fórmulas miran las hojas de datos por la LETRA de la columna: si el contrato de la app cambió, esto falla ANTES de bajar un archivo que calcularía mal
    window.Maestro.verificar({ POSICIONES: BASE_COLS, UNIDADES: UNI_TOMA_COLS, INCIDENCIAS: INC_COLS, 'POR CÓDIGO': PC_COLS, FRANJAS: FRA_COLS, PAUSAS: PAU_COLS, CRUCES: window.Maestro.COLS_CRUCES.CRUCES, SOBRANTES: window.Maestro.COLS_CRUCES.SOBRANTES, FALTANTES: window.Maestro.COLS_CRUCES.FALTANTES });
    M = window.Maestro.crear(window.Maestro.TAM_REAL, { vistaProtegida: true }); wb.calcProperties.fullCalcOnLoad = true;
    M.hojas(wb); h = hojasDatosToma(wb, toma, filas, unidades, tiempos, idd, estados); M.completar(wb, h);
    hojaLeeme(wb, 'MAESTRO de «' + toma.nombre + '»', [
      ['Qué es', 'La plantilla MAESTRO con los datos de ESTA toma ya cargados: cuatro hojas con fórmulas (Dashboard, TIEMPOS, LÍNEA y TOMAS) y nueve de datos (POSICIONES, UNIDADES, INCIDENCIAS, POR CÓDIGO, FRANJAS, PAUSAS, CRUCES, SOBRANTES y FALTANTES, las mismas del archivo TOMA). Para ver la historia, pega debajo las demás tomas desde sus archivos TOMA.'],
      ['Estado de la toma', abierta ? 'Se bajó con la toma ABIERTA: es una foto de este momento, no un cierre. Cuando la cierres, descárgalo otra vez.' : 'La toma estaba cerrada cuando se bajó.'],
      ['Habilitar edición', 'Las cuentas son fórmulas: Excel las calcula al abrir el archivo, pero NO mientras esté en «Vista protegida» (le pasa a todo archivo descargado). Pulsa «Habilitar edición», arriba, y el Dashboard se llena; hasta entonces se ve vacío.']]
      .concat(M.leeme(), [
        ['Origen', 'Marca de la app en cada fila de las hojas de datos: «' + MARCA.grande + ' · ID de la toma · ID de descarga». Viaja con los datos aunque copies solo las filas; el fondo y el encabezado, no.'],
        ['Marca de agua', 'Cada hoja lleva de fondo «' + MARCA.grande + '» y, al imprimir, el nombre del archivo y el ID de descarga. Sirve para saber de dónde viene el archivo si lo reenvían; no es una protección: el fondo se puede quitar.'],
        ['Confidencial', 'Contiene datos del almacén y códigos de usuario (quién contó y quién ajustó): guárdalo donde corresponde y no lo reenvíes sin permiso.']]));
    marcar(wb, 'MAESTRO de ' + toma.nombre, archivo, idd);
    return wb.xlsx.writeBuffer();
  }
  // lo que piden el archivo TOMA y el MAESTRO: las posiciones, las unidades y los tiempos de una toma (el servidor los entrega por separado)
  function leerTomaCompleta(id) {
    return Promise.all([cargarExcelJS(), traerPaginas(id, 'excelToma', {}, null), traerPaginas(id, 'paqueteToma', { hoja: 'unidades' }, null), api('tiemposToma', { id: id, umbral: UMBRAL_PAUSA }), api('crucesToma', { id: id })]).then(function (v) {
      if (!v[3].ok) throw new Error(v[3].mensaje || 'No se pudieron leer los tiempos de la toma.');
      if (!v[4].ok) throw new Error(v[4].mensaje || 'No se pudieron leer los cruces de la toma.');
      return { toma: v[1].primero.toma, posiciones: v[1].filas, unidades: v[2].filas, tiempos: v[3], estados: v[4].estados };
    });
  }
  // El servidor entrega cada hoja por trozos de hasta 2.000 filas; aquí se juntan. Las usan el respaldo, la TOMA y el MAESTRO.
  function traerPaginas(id, accion, extra, alTerminar) {
    var filas = [], primero = null;
    function pagina(desde) {
      var cuerpo = { id: id, desde: desde, limite: 2000 }; for (var k in extra) cuerpo[k] = extra[k];
      return api(accion, cuerpo).then(function (r) {
        if (!r.ok) throw new Error(r.mensaje || 'No se pudo leer la toma.');
        if (!primero) primero = r; filas = filas.concat(r.filas);
        if (r.siguiente !== null && r.siguiente !== undefined) return pagina(r.siguiente);
        if (alTerminar) alTerminar();
        return { primero: primero, filas: filas };
      });
    }
    return pagina(0);
  }
  // Aviso que se queda en pantalla hasta que la persona lo cierra (un toast de 3 s se pierde si miras otra cosa)
  function avisoPaquete(titulo, archivo, texto, malo) {
    modal('<h3>' + esc(titulo) + '</h3>' + (archivo ? '<p><b>' + esc(archivo) + '</b></p>' : '') + '<p>' + esc(texto) + '</p>' + (archivo && !malo ? '<p class="ayuda">Búscalo en la carpeta de Descargas de este dispositivo.</p>' : '') + '<div class="botones"><button class="btn rel" data-a="cerrarModal">Entendido</button></div>');
  }
  function descargarArchivo(buf, nombre) {
    var a = document.createElement('a'), url = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    a.href = url; a.download = nombre; document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 1500);
  }

  // ---------- ADMINISTRADOR ----------
  var ICONOS = {
    avance: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/></svg>',
    carga: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 16V4M7 9l5-5 5 5M4 20h16"/></svg>',
    usuarios: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="9" cy="8" r="3.5"/><path d="M2.5 20c0-3.6 2.9-6 6.5-6s6.5 2.4 6.5 6M17 4.5a3.5 3.5 0 010 7M21.5 20c0-2.8-1.5-4.7-3.8-5.6"/></svg>',
    ajuste: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M9 11l3 3 8-8M20 12v7a2 2 0 01-2 2H6a2 2 0 01-2-2V6a2 2 0 012-2h9"/></svg>',
    vivo: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="3"/><path d="M5.6 5.6a9 9 0 000 12.8M18.4 5.6a9 9 0 010 12.8M8.5 8.5a5 5 0 000 7M15.5 8.5a5 5 0 010 7"/></svg>',
    historial: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 12a9 9 0 109-9 9 9 0 00-7 3.4M3 4v4h4M12 7v5l3 2"/></svg>'
  };
  function navAdmin() {
    var t = [['avance', 'Avance'], ['vivo', 'En vivo'], ['carga', 'Carga'], ['ajuste', 'Ajuste'], ['usuarios', 'Usuarios'], ['historial', 'Historial']];
    return '<nav class="nav" role="tablist">' + t.map(function (x) { return '<button role="tab" aria-selected="' + (S.adminTab === x[0]) + '" data-a="admtab" data-id="' + x[0] + '">' + ICONOS[x[0]] + x[1] + '</button>'; }).join('') + '</nav>';
  }
  function adminAvance() {
    var d = S.datos; if (!d) return cargando(); if (!d.toma_activa) return vacioToma().replace('Cuando el administrador la abra, aparecerá aquí.', 'Ve a la pestaña Carga para validar los datos y abrir la toma.');
    var un = d.unidades, c = { Pendiente: 0, 'En conteo': 0, cer: 0 };
    un.forEach(function (u) { if (u.estado === 'Pendiente') c.Pendiente++; else if (u.estado === 'En conteo') c['En conteo']++; else c.cer++; });
    var tabs = agrupar(un), secciones = tabs.map(function (t) {
      return '<div class="sec">' + esc(t.nombre) + '</div><ul class="lista">' + unidadesDeTab(un, t.id).map(function (u) { return filaUnidad(u, 'admin'); }).join('') + '</ul>';
    }).join('');
    var av = S.av, tot = av ? '<section class="resumen"><h2>' + av.total_contadas + ' de ' + av.total_filas + ' posiciones contadas</h2><div class="sub">' + (av.total_filas ? Math.round(av.total_contadas * 100 / av.total_filas) : 0) + ' % de la toma</div><div class="prbar"><i style="width:' + (av.total_filas ? Math.min(100, Math.round(av.total_contadas * 100 / av.total_filas)) : 0) + '%"></i></div></section>' : '';
    var ops = av && av.operadores && av.operadores.length ? '<div class="sec">Contadores</div><ul class="lista">' + av.operadores.map(function (o) {
      return '<li class="fila"><div class="info"><div class="nom">' + esc(o.usuario) + '</div><div class="det">' + o.en_conteo + ' en conteo · ' + o.cerradas + ' cerradas</div></div><b class="mono">' + o.posiciones + '</b></li>'; }).join('') + '</ul>' : '';
    return resumenBarra(un) + tot + '<div class="tarjetas"><div class="tj"><small>Pendientes</small><b>' + c.Pendiente + '</b></div><div class="tj amb"><small>En conteo</small><b>' + c['En conteo'] + '</b></div>' +
      '<div class="tj ver"><small>Cerradas</small><b>' + c.cer + '</b></div><div class="tj"><small>Unidades</small><b>' + un.length + '</b></div></div>' + ops + secciones;
  }
  // el administrador ajusta como un ajustador: toma un pasillo contado y queda a su nombre (misma lista y misma tabla que el ajustador)
  function adminAjuste() {
    var d = S.datos; if (!d) return cargando(); if (!d.toma_activa) return vacioToma();
    return cajaCruces() + listaPorTabs('ajuste') + '<p class="pie">Toma un pasillo ya contado para ajustarlo: queda a tu nombre y nadie más puede anotar en él. Con «Ver» solo miras.</p>';
  }
  function kb(n) { return Math.max(1, Math.round(n / 1024)) + ' KB'; }
  function cajaPegado(id, titulo, ayuda, valor) {
    if (valor) return '<div class="ok"><b>' + titulo + ':</b> ' + valor.split('\n').length + ' líneas · ' + kb(valor.length) + ' <button class="btn gr" data-a="borrarPegado" data-id="' + id + '" style="margin-left:8px;min-height:36px;padding:0 12px">Cambiar</button></div>';
    return '<div class="campo"><label for="' + id + '">' + titulo + '</label><textarea id="' + id + '" rows="5" placeholder="' + ayuda + '" spellcheck="false" autocomplete="off" autocapitalize="none"></textarea></div>';
  }
  function adminCarga() {
    var d = S.datos, abierta = d && d.toma_activa, inf = S.informe, h = '<div class="form">';
    if (!d) return cargando();
    var pun = S.modoCarga === 'puntual';
    h += '<div class="seg" role="group" style="margin:0 0 12px"><button data-a="modoCarga" data-id="normal" aria-pressed="' + !pun + '">Toma general</button><button data-a="modoCarga" data-id="puntual" aria-pressed="' + pun + '">Puntuales (por código)</button></div>';
    if (pun) h += '<div class="aviso">' + (abierta ? 'Para sumar más códigos a la toma abierta: pega las filas del WMS, valida y toca <b>Agregar a la toma</b>. ' : 'Pega las filas del WMS de los códigos que buscaron (todas sus ubicaciones). ') + 'Se crea <b>una lista por código</b>; una sola persona cuenta todas sus ubicaciones. Si no hay toma abierta, abrirla crea una toma solo de puntuales.</div>';
    if (abierta) {
      h += '<div class="ok"><b>Hay una toma abierta</b> con ' + d.unidades.length + ' unidades.</div>' +
        '<div class="aviso">Para sumar más naves o pasillos: pega los datos (solo lo nuevo, o todo de nuevo), valida y toca <b>Agregar a la toma</b>. Lo que ya se está contando no se toca.</div>';
    } else {
      h += '<div class="aviso">En Excel, copia las celdas de tus datos <b>con la fila de títulos</b> y pégalas abajo. Luego valida y abre la toma.</div>';
    }
    h += cajaPegado('pegado', pun ? 'Filas de los códigos puntuales' : 'Datos del sistema', 'Pega aquí las celdas copiadas de Excel', S.pegado);
    h += cajaPegado('pegadoBarras', 'Catálogo de códigos de barra (opcional)', 'CODIGO, DESCRIPCION, CODIGO DE BARRA UNIDAD, CODIGO DE BARRA CAJA (con la fila de títulos)', S.pegadoBarras);
    if (!abierta) h += '<div class="campo"><label for="nombreToma">Nombre de la toma (opcional)</label><input id="nombreToma" value="' + esc(S.nombreToma) + '" maxlength="60" autocomplete="off"></div>';
    h += '<button class="btn amb ancho" data-a="validar"' + (S.ocupado || !S.pegado ? ' disabled' : '') + '>' + (S.ocupado ? 'Validando…' : 'Validar datos') + '</button>';
    if (S.pegadoBarras) h += '<button class="btn amb ancho" data-a="agregarCatalogo">Agregar al catálogo</button>' +
      '<button class="btn gr ancho" data-a="pedirReemplazarCatalogo">Reemplazar todo el catálogo</button>' +
      '<p class="pie" style="padding:0 0 8px"><b>Agregar</b> suma los códigos nuevos y completa o actualiza la descripción y las barras de los que vuelvas a pegar; lo que dejes vacío no borra lo guardado. <b>Reemplazar</b> deja solo lo pegado aquí.</p>';
    if (inf) {
      h += '<div class="tarjetas" style="padding:0"><div class="tj"><small>Filas leídas</small><b>' + inf.informe.filas_leidas + '</b></div><div class="tj"><small>Unidades</small><b>' + inf.informe.unidades_conteo + '</b></div>' +
        (inf.informe.puntuales ? '<div class="tj"><small>Listas por código</small><b>' + inf.informe.puntuales + '</b></div>' : '<div class="tj"><small>Pasillos</small><b>' + inf.informe.pasillos + '</b></div><div class="tj"><small>Torres Modula</small><b>' + inf.informe.torres + '</b></div>') + '</div>';
      var ne = inf.informe.total_errores != null ? inf.informe.total_errores : inf.informe.errores.length;
      if (ne) {
        h += '<div class="err"><b>' + ne + ' error(es) que corregir:</b><ul style="margin:8px 0 0;padding-left:18px">' +
          inf.informe.errores.slice(0, 30).map(function (e) { return '<li>' + (e.fila ? 'Fila ' + esc(e.fila) + ': ' : '') + esc(e.msg) + '</li>'; }).join('') + '</ul>' +
          (ne > 30 ? '<div style="margin-top:6px">…y ' + (ne - 30) + ' más.</div>' : '') + '<div style="margin-top:8px">Corrige en Excel, copia de nuevo y pega (botón Cambiar).</div></div>';
      } else if (abierta && inf.previa) {
        var pv = inf.previa;
        h += '<div class="ok">' + (pv.nuevas || pv.actualizar ? 'Se agregarán <b>' + pv.nuevas + '</b> unidades nuevas (' + pv.filas_nuevas + ' posiciones)' + (pv.actualizar ? ' y se actualizarán <b>' + pv.actualizar + '</b> pendientes' : '') + '.' : 'No hay unidades nuevas para agregar.') +
          (pv.intactas ? ' <b>' + pv.intactas + '</b> ya están en curso o cerradas y no se tocan.' : '') + '</div>';
      } else {
        h += '<div class="ok">Los datos están bien.' + (abierta ? '' : ' Puedes abrir la toma.') + '</div>';
      }
      var c0 = htmlCompletados(inf.informe.advertencias), otros = inf.informe.advertencias.filter(function (a) { return !/completados$/.test(a.clave); });
      if (c0) h += '<div class="aviso cod0" style="margin:8px 0">' + c0 + '</div>';
      if (otros.length) {
        h += '<div class="sec" style="padding:6px 0">Avisos (no bloquean)</div>' + otros.map(function (a) {
          return '<div class="fila" style="padding:8px 0"><div class="info">' + esc(a.texto) + '</div><b class="mono">' + esc(a.cantidad) + '</b></div>'; }).join('');
      }
      if (abierta) h += '<button class="btn rel ancho" data-a="pedirAgregar"' + (inf.ok && inf.previa && (inf.previa.nuevas || inf.previa.actualizar) ? '' : ' disabled') + '>Agregar a la toma</button>';
      else h += '<button class="btn rel ancho" data-a="pedirAbrir"' + (inf.ok ? '' : ' disabled') + '>Abrir toma</button>';
    }
    if (abierta) h += '<div class="sec" style="padding:14px 0 6px">Terminar todo el inventario</div><p class="pie" style="padding:0 0 8px">Cierra la toma cuando ya no se vaya a contar más. Los datos quedan guardados hasta que se archive la toma.</p><button class="btn pel ancho" data-a="pedirCerrarToma">Cerrar toma</button>';
    return h + paquetesToma() + '</div>';
  }
  // Lista de tomas con su paquete de análisis (se puede bajar en cualquier momento, aunque la toma siga abierta).
  // Una toma cerrada con el paquete al día se puede archivar: se borra de la nube y queda lo que bajaste.
  function paquetesToma() {
    var t = S.tomas; if (!t || !t.length) return '';
    return '<div class="sec" style="padding:14px 0 6px">Descargas de la toma</div><p class="pie" style="padding:0 0 8px"><b>Descargar MAESTRO</b>: la plantilla ya armada, con las cuentas y los datos de esta toma; ábrela en Excel de escritorio y pulsa «Habilitar edición» para que calcule. <b>Descargar TOMA</b>: todo lo de la toma en un archivo de 7 hojas (posiciones, unidades con tiempos, incidencias, por código, franjas y pausas), para pegarlo debajo de las tomas anteriores en tu MAESTRO y armar la historia. Los dos dicen qué código de usuario contó o ajustó cada cosa: son confidenciales. <b>Respaldo (para archivar)</b>: el paquete completo, con historial, versiones y eventos; guárdalo, no lo cargues en la plantilla maestra. Cuando la toma esté cerrada y el respaldo bajado, podrás archivarla (se borra de la nube). El MAESTRO y la TOMA no cuentan para archivar, y después de archivar ya no se pueden bajar: guarda uno de los dos antes.</p><ul class="lista" style="margin:0 -14px">' +
      t.slice(0, 5).map(function (x) {
        var arch = !!x.archivada_en, cerr = x.estado === 'cerrada', pq = x.paquete, det;
        if (arch) det = 'Archivada el ' + fecha(x.archivada_en) + ' · ' + x.filas + ' posiciones';
        else det = (cerr ? 'Cerrada' : 'Abierta') + ' · ' + fecha(x.abierta_en) + ' · ' + x.filas + ' posiciones' + (cerr ? (pq ? (pq.al_dia ? ' · paquete bajado ' + hace(pq.bajado_en) : ' · cambió después de bajar el paquete') : ' · paquete sin bajar') : '');
        return '<li class="fila toma"><div class="info"><div class="nom">' + esc(x.nombre) + '</div><div class="det">' + esc(det) + '</div></div><div class="acc">' +
          (arch ? '' : '<button class="btn peq rel" data-a="maestro" data-id="' + esc(x.id) + '">Descargar MAESTRO</button>' +
            '<button class="btn peq gr" data-a="toma" data-id="' + esc(x.id) + '">Descargar TOMA</button>' +
            '<button class="btn peq gr" data-a="paquete" data-id="' + esc(x.id) + '">Respaldo (para archivar)</button>' +
            (cerr ? '<button class="btn peq pel" data-a="pedirArchivar" data-id="' + esc(x.id) + '"' + (pq && pq.al_dia ? '' : ' disabled') + '>Archivar</button>' : '')) + '</div></li>'; }).join('') + '</ul>';
  }
  function recargarTomas() { return api('listarTomas').then(function (r) { if (r.ok) { S.tomas = r.tomas; renderFondo(); } }); }
  function adminUsuarios() {
    if (!S.usuarios) return cargando();
    return '<div style="padding:12px 14px"><button class="btn rel ancho" data-a="nuevoUsuario">Nuevo usuario</button></div>' + '<ul class="lista">' + S.usuarios.map(function (u) {
      var act = esActivo(u.activo), yo = u.usuario === S.ses.usuario, bloq = !!u.bloqueado;
      return '<li class="fila"><div class="info"><div class="nom">' + esc(u.usuario) + '<span class="pill ad">' + esc(u.rol) + '</span>' + (!act ? '<span class="pill rj">Inactivo</span>' : '') + (bloq ? '<span class="pill am">Bloqueado</span>' : '') + '</div>' +
        '<div class="det">Último acceso: ' + esc(fecha(u.ultimo_acceso)) + '</div></div><div class="acc">' +
        (bloq ? '<button class="btn peq" data-a="desbloquear" data-id="' + esc(u.usuario) + '">Desbloquear</button>' : '') +
        '<button class="btn peq gr" data-a="pedirReset" data-id="' + esc(u.usuario) + '">Nuevo PIN</button>' +
        (yo ? '' : '<button class="btn peq ' + (act ? 'pel' : '') + '" data-a="activar" data-id="' + esc(u.usuario) + '" data-v="' + (act ? 0 : 1) + '">' + (act ? 'Desactivar' : 'Activar') + '</button>') + '</div></li>';
    }).join('') + '</ul>';
  }
  function adminHistorial() {
    var h = '<form class="buscar" data-f="hist"><input type="search" name="q" placeholder="Filtrar por acción (ej. Tomó, Abrió)" value="' + esc(S.filtroHist) + '" aria-label="Filtrar historial"></form>';
    if (!S.historial) return h + cargando();
    if (!S.historial.length) return h + '<div class="vacio"><p>Sin eventos todavía.</p></div>';
    return h + '<ul class="lista hist">' + S.historial.map(function (e) {
      return '<li class="fila"><div class="info"><div class="nom">' + esc(e.accion) + '</div><div class="det">' + esc(e.usuario) + (e.detalle ? ' · ' + esc(e.detalle) : '') + '</div><div class="t">' + esc(fecha(e.ts)) + '</div></div></li>'; }).join('') + '</ul>';
  }
  // pantalla «En vivo» (maqueta 53): lo último que contó cada persona junto al stock del sistema, solo para el administrador.
  // Sirve para ver al momento quién contó distinto y dónde, e ir a decirle que valide. El contador nunca ve esta pantalla ni el stock.
  var VIVO_ESTADOS = { conforme: ['Conforme', 'ver'], sobrante: ['Sobrante', 'rojo'], faltante: ['Faltante', 'nar'] };
  // de dónde es una posición: «N3-B-MIN» = nave 3, pasillo B, minorista; «MOD-2» = torre 2 de Modula
  function vivoLugar(l) {
    var m = /^N(\d+)-([A-Z0-9]+)-([A-Z]+)/.exec(l || ''), t = /^MOD-(\d+)/.exec(l || '');
    if (m) return { nave: 'N' + m[1], naveTxt: 'Nave ' + m[1], pasTxt: 'Nave ' + m[1] + ' · Pasillo ' + m[2] + (m[3] === 'MIN' ? ' · Minorista' : m[3] === 'MAY' ? ' · Mayorista' : '') };
    if (t) return { nave: 'MOD', naveTxt: 'Modula', pasTxt: 'Modula · Torre ' + t[1] };
    return { nave: 'OTRO', naveTxt: 'Otro', pasTxt: l || 'Otro' };
  }
  function vivoDif(f) { return (f.contado || 0) - (f.stock || 0); }
  function vivoEstado(f) { var d = vivoDif(f); return d === 0 ? 'conforme' : d > 0 ? 'sobrante' : 'faltante'; }
  // diferencia grande (⚠): 20 unidades o más, o la mitad del stock o más con al menos 5 unidades de diferencia (así 1 contra 0 no es ruido)
  function difGrande(dif, stock) { var d = Math.abs(dif); return d >= 20 || (d >= 5 && d >= (stock || 0) * 0.5); }   // la usan En vivo y las INCIDENCIAS del archivo TOMA: una sola regla
  function vivoGrande(f) { return difGrande(vivoDif(f), f.stock); }
  function adminEnVivo() {
    var d = S.vivo; if (!d) return S.errCarga ? '<div class="vacio"><h2>No se pudo cargar</h2><p>' + esc(S.errCarga) + '</p><button class="btn rel" data-a="recargar">Reintentar</button></div>' : cargando();
    if (!d.toma_activa) return '<div class="vacio"><h2>No hay una toma abierta</h2><p>Cuando abras una, aquí verás lo que se va contando.</p></div>';
    var fi = S.vivoFiltro || 'todos', ct = S.vivoCont || '', gr = 0, nv = S.vivoNave || '', ps = S.vivoPas || '';
    var cont = {}, naves = {}, pasillos = {};
    d.filas.forEach(function (f) { cont[f.contador] = 1; if (vivoGrande(f)) gr++; var l = vivoLugar(f.lugar); naves[l.nave] = l.naveTxt; if (!nv || l.nave === nv) pasillos[f.lugar] = l.pasTxt; });
    var vis = d.filas.filter(function (f) {
      if (ct && f.contador !== ct) return false;
      if (nv && vivoLugar(f.lugar).nave !== nv) return false;
      if (ps && f.lugar !== ps) return false;
      if (fi === 'dif') return vivoDif(f) !== 0;
      if (fi === 'sobrante' || fi === 'faltante') return vivoEstado(f) === fi;
      if (fi === 'grande') return vivoGrande(f);
      return true;
    });
    var r = d.resumen;
    var chips = [['todos', 'Todos'], ['dif', 'Solo diferencias'], ['faltante', 'Faltante'], ['sobrante', 'Sobrante'], ['grande', '⚠ Diferencia grande (' + gr + ')']].map(function (x) {
      return '<button data-a="vivofiltro" data-id="' + x[0] + '" aria-pressed="' + (fi === x[0]) + '">' + x[1] + '</button>'; }).join('');
    var opts = function (obj, todos, actual, txt) { return '<option value="">' + todos + '</option>' + Object.keys(obj).sort(ordenNat).map(function (k) { return '<option value="' + esc(k) + '"' + (k === actual ? ' selected' : '') + '>' + esc(txt ? txt(k) : k) + '</option>'; }).join(''); };
    var sel = '<div class="vsel"><select class="vivosel" data-vivo="cont" aria-label="Filtrar por contador">' + opts(cont, 'Todos los contadores', ct) + '</select>' +
      '<select class="vivosel" data-vivo="nave" aria-label="Filtrar por nave">' + opts(naves, 'Todas las naves', nv, function (k) { return naves[k]; }) + '</select>' +
      '<select class="vivosel" data-vivo="pas" aria-label="Filtrar por pasillo">' + opts(pasillos, 'Todos los pasillos', ps, function (k) { return pasillos[k]; }) + '</select>' +
      '<button class="ibtn" data-a="recargar" aria-label="Actualizar">↻</button></div>';
    var filas = vis.map(function (f) {
      var e = VIVO_ESTADOS[vivoEstado(f)], dif = vivoDif(f), lote = f.lote_real || f.lote || '', vc = f.vcto_real || f.vcto || '';
      return '<tr' + (vivoGrande(f) ? ' class="gr"' : '') + '><td class="mono">' + esc(f.hora) + '</td><td>' + esc(f.contador) + (f.reconteo ? ' <span class="chip pen">reconteo</span>' : '') + '</td><td>' + esc(f.unidad) + '</td><td class="mono">' + esc(f.celda || '') + ' · ' + esc(String(f.udc || '')) + ' · ' + esc(String(f.pos || '')) + '</td>' +
        '<td class="mono">' + esc(f.codigo) + '</td><td>' + esc(f.descripcion) + '</td><td>' + esc(lote) + '</td><td class="mono">' + esc(vc) + '</td>' +
        '<td class="n">' + f.contado + '</td><td class="n">' + f.stock + '</td><td class="n">' + (dif > 0 ? '+' : '') + dif + (vivoGrande(f) ? ' ⚠' : '') + '</td>' +
        '<td><span class="vest ' + e[1] + '">' + e[0] + '</span></td><td class="n">' + f.veces + '</td></tr>';
    }).join('');
    return '<div class="tarjetas cuatro"><div class="tj"><small>Contadas</small><b>' + r.contadas + '</b></div><div class="tj ver"><small>Conformes</small><b>' + r.conformes + '</b></div>' +
      '<div class="tj rojo"><small>Sobrantes</small><b>' + r.sobrantes + '</b></div><div class="tj amb"><small>Faltantes</small><b>' + r.faltantes + '</b></div></div>' +
      cajaCruces(true) + '<div class="seg vseg" role="group">' + chips + '</div>' + sel +
      '<div class="pie" style="padding:0 14px 8px">Se actualiza sola cada 15 segundos · ' + vis.length + ' de ' + d.filas.length + ' filas' + (d.resumen.contadas > d.filas.length ? ' (las ' + d.filas.length + ' más recientes)' : '') + '</div>' +
      '<div class="ajw vivow' + (S.cruces && S.cruces.toma_activa && S.cruces.cruces.length ? ' concruce' : '') + '"><table class="ajt vivo"><thead><tr><th>Hora</th><th>Contador</th><th>Unidad</th><th>Celda · UDC · POS</th><th>Código</th><th>Descripción</th><th>Lote</th><th>Vcto</th><th class="n">Contado</th><th class="n">Stock</th><th class="n">Dif.</th><th>Estado</th><th class="n">Veces</th></tr></thead><tbody>' +
      (filas || '<tr><td colspan="13" class="pie">No hay filas con este filtro.</td></tr>') + '</tbody></table></div>';
  }
  function vistaAdmin() {
    var t = { avance: 'Avance', vivo: 'En vivo', carga: 'Carga de datos', ajuste: 'Ajustes', usuarios: 'Usuarios', historial: 'Historial' }[S.adminTab];
    var c = S.adminTab === 'avance' ? adminAvance() : S.adminTab === 'vivo' ? adminEnVivo() : S.adminTab === 'carga' ? adminCarga() : S.adminTab === 'ajuste' ? adminAjuste() : S.adminTab === 'usuarios' ? adminUsuarios() : adminHistorial();
    return '<main class="pantalla">' + cabecera(t, S.ses.usuario + ' · administrador') + '<div class="cuerpo">' + c + '</div>' + navAdmin() + '</main>';
  }

  // ======================================================================
  // CONTEO (F2a): guardar en el celular primero, enviar al Sheet en segundo plano
  // ======================================================================
  var CM = {};                                    // conteos locales: clave unidad|fila -> {k,fila,unidad,c,v,t,sync,usuario}  sync: 0 pendiente, 1 enviado, 2 rechazado
  var CT = { toma: '', datos: null, udc: null, filtro: 'todas', perdida: '', fuera: false };
  var SY = { timer: null, enCurso: false, fallos: 0, bloq: {} };
  var IDB = null, IDB_LISTO = null;

  function dbAbrir() {
    if (IDB_LISTO) return IDB_LISTO;
    IDB_LISTO = new Promise(function (ok) {
      try {
        var rq = indexedDB.open('inventario2', 1);
        rq.onupgradeneeded = function () { var d = rq.result; d.createObjectStore('conteos', { keyPath: 'k' }); d.createObjectStore('pos', { keyPath: 'unidad' }); };
        rq.onsuccess = function () { IDB = rq.result; ok(IDB); };
        rq.onerror = function () { ok(null); };
        rq.onblocked = function () { ok(null); };
      } catch (e) { ok(null); }
    });
    return IDB_LISTO;
  }
  function dbPut(store, obj) {
    return dbAbrir().then(function (d) { if (!d) return; return new Promise(function (ok) { try { var tx = d.transaction(store, 'readwrite'); tx.objectStore(store).put(obj); tx.oncomplete = tx.onerror = tx.onabort = function () { ok(); }; } catch (e) { ok(); } }); });
  }
  function dbTodo(store) {
    return dbAbrir().then(function (d) { if (!d) return []; return new Promise(function (ok) { try { var rq = d.transaction(store).objectStore(store).getAll(); rq.onsuccess = function () { ok(rq.result || []); }; rq.onerror = function () { ok([]); }; } catch (e) { ok([]); } }); });
  }
  function dbUno(store, key) {
    return dbAbrir().then(function (d) { if (!d) return null; return new Promise(function (ok) { try { var rq = d.transaction(store).objectStore(store).get(key); rq.onsuccess = function () { ok(rq.result || null); }; rq.onerror = function () { ok(null); }; } catch (e) { ok(null); } }); });
  }
  /** Al entrar: recupera lo que este usuario dejó sin enviar (por ejemplo, si se cerró la app sin señal). */
  function cargarLocal() {
    CM = {};
    return dbTodo('conteos').then(function (l) {
      l.forEach(function (e) { if (S.ses && e.usuario === S.ses.usuario) CM[e.k] = e; });
      pintarChip(); if (pendientes().length) { programarFlush(); flush(); }
    });
  }
  function pendientes() { var u = S.ses && S.ses.usuario; return Object.keys(CM).map(function (k) { return CM[k]; }).filter(function (e) { return e.sync === 0 && e.usuario === u; }); }

  function fmtVcto(v) { var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(v || ''); return m ? m[3] + '/' + m[2] + '/' + m[1] : (v || ''); }
  function prepararFilas(d) {
    var f = d.filas, i = 0;
    while (i < f.length) {                                         // posiciones repetidas seguidas (misma UDC y POS): "1 de 2"
      var j = i; while (j + 1 < f.length && f[j + 1].udc === f[i].udc && f[j + 1].pos === f[i].pos) j++;
      for (var k = i; k <= j; k++) f[k].rep = (j > i) ? (k - i + 1) + ' de ' + (j - i + 1) : '';
      i = j + 1;
    }
    d.filas.forEach(function (x) { x.blanco = !x.codigo; });
  }
  function entradaDe(fila) { return CM[S.unidadActual + '|' + fila]; }
  function alcance() {
    var f = CT.datos ? CT.datos.filas : [];
    if (CT.datos && CT.datos.unidad.tipo === 'torre' && CT.udc) f = f.filter(function (x) { return x.udc === CT.udc; });
    return f;
  }
  function contadas(lista) { return lista.filter(function (x) { return entradaDe(x.id); }).length; }

  // ---------- abrir / cargar ----------
  function abrirConteo(id) {
    S.unidadActual = id; S.vista = 'contar'; CT.udc = null; CT.filtro = 'todas'; CT.perdida = ''; CT.fuera = false; S.errCarga = '';
    delete SY.bloq[id];
    if (!CT.datos || CT.datos.unidad.id !== id) CT.datos = null;
    render(); window.scrollTo(0, 0);
    cargarCatalogo();
    return cargarConteo();
  }
  // Lo contado en una toma anterior (el administrador la reabrió) no debe mezclarse con la nueva.
  function dbBorrar(store, key) { return dbAbrir().then(function (d) { if (!d) return; return new Promise(function (ok) { try { var tx = d.transaction(store, 'readwrite'); tx.objectStore(store).delete(key); tx.oncomplete = tx.onerror = tx.onabort = function () { ok(); }; } catch (e) { ok(); } }); }); }
  function descartarUnidad(id) { Object.keys(CM).forEach(function (k) { if (CM[k].unidad === id) { delete CM[k]; dbBorrar('conteos', k); } }); }
  function purgarOtraToma(id, toma) {
    if (!toma) return;
    var hay = false; Object.keys(CM).forEach(function (k) { var e = CM[k]; if (e.unidad === id && e.toma !== toma) { delete CM[k]; dbBorrar('conteos', k); hay = true; } });
    if (hay) pintarChip();
  }
  function fusionar(id, srv, toma) {
    Object.keys(srv || {}).forEach(function (fila) {
      var s = srv[fila], k = id + '|' + fila, l = CM[k];
      if (!l || Number(s.t) > l.t) { CM[k] = { k: k, fila: fila, unidad: id, c: Number(s.c), v: s.v ? 1 : 0, t: Number(s.t), sync: 1, usuario: S.ses.usuario, toma: toma };
      if (s.o) CM[k].o = s.o; if (s.k) { CM[k].cod = s.k; CM[k].lot = s.l || ''; CM[k].vc = s.x || ''; }
      if (s.lr) CM[k].lr = s.lr; if (s.vr) CM[k].vr = s.vr; dbPut('conteos', CM[k]); }
    });
  }
  function cargarConteo() {
    var id = S.unidadActual;
    function usar(d, desdeCache) {
      prepararFilas(d); CT.datos = d; if (d.toma) CT.toma = d.toma; CT.fuera = !!desdeCache; S.errCarga = '';
      if (S.vista === 'contar' && S.unidadActual === id) { render(); }
    }
    function cache(motivo) {
      return dbUno('pos', id).then(function (c) {
        if (c && c.usuario === S.ses.usuario) { usar({ unidad: c.info, filas: c.filas, toma: c.toma }, true); return { ok: true, cache: true }; }
        S.errCarga = motivo; if (S.vista === 'contar') render(); return { ok: false };
      });
    }
    if (!navigator.onLine) return cache('Sin conexión y esta unidad aún no se guardó en el celular. Conéctate una vez para descargarla.');
    return api('posicionesUnidad', { id: id }).then(function (r) {
      if (r.ok) {
        purgarOtraToma(id, r.toma); fusionar(id, r.conteos, r.toma); usar({ unidad: r.unidad, filas: r.filas, toma: r.toma }, false);
        dbPut('pos', { unidad: id, info: r.unidad, filas: r.filas, usuario: S.ses.usuario, toma: r.toma });
        pintarChip(); programarFlush(); return r;
      }
      if (r.error === 'no_tuya' || r.error === 'cerrada' || r.error === 'sin_toma' || r.error === 'no_existe') { CT.perdida = r.mensaje; CT.datos = null; if (S.vista === 'contar') render(); return r; }
      if (r.error === 'red') return cache(r.mensaje);
      S.errCarga = r.mensaje || 'No se pudo cargar.'; if (S.vista === 'contar') render(); return r;
    });
  }

  // ---------- pantalla ----------
  function chipTxt() {
    var p = pendientes().length;
    if (!S.online || !navigator.onLine) return { t: 'Sin conexión' + (p ? ' · ' + p : ''), c: 'chip off' };   // una respuesta tardía no debe tapar el aviso del navegador
    if (p) return { t: p + ' sin enviar', c: 'chip pen' };
    return { t: S.vista === 'contar' ? 'Guardado' : 'En línea', c: 'chip' };
  }
  function pintarChip() { var e = document.getElementById('chip'); if (!e) return; var c = chipTxt(); e.textContent = c.t; e.className = c.c; }

  // ---------- vencimiento, catálogo y datos que se muestran en cada posición ----------
  var DIAS_ALERTA = 30;
  function diasHasta(iso) {
    var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso || ''); if (!m) return null;
    var hoy = new Date(), a = Date.UTC(hoy.getFullYear(), hoy.getMonth(), hoy.getDate()), b = Date.UTC(+m[1], +m[2] - 1, +m[3]);
    return Math.round((b - a) / 86400000);
  }
  function vencCorto(iso) { var d = diasHasta(iso); return d !== null && d < DIAS_ALERTA; }
  function vencTxt(iso) {
    var d = diasHasta(iso); if (d === null || d >= DIAS_ALERTA) return '';
    if (d < 0) return '<span class="venc rojo">Vencido hace ' + (-d) + (d === -1 ? ' día' : ' días') + '</span>';
    if (d === 0) return '<span class="venc rojo">Vence hoy</span>';
    return '<span class="venc">Vence en ' + d + (d === 1 ? ' día' : ' días') + '</span>';
  }
  var CAT = { barras: {}, desc: {}, n: {}, listo: false, cargando: false };
  function indexarCat() { CAT.n = {}; Object.keys(CAT.barras).forEach(function (b) { CAT.n[b.replace(/^0+/, '')] = CAT.barras[b]; }); }
  function cargarCatalogo() {
    if (CAT.listo || CAT.cargando) return Promise.resolve();
    CAT.cargando = true;
    return dbUno('pos', '__cat').then(function (c) {
      if (c && c.usuario === S.ses.usuario && !CAT.listo) { CAT.barras = c.barras || {}; CAT.desc = c.desc || {}; indexarCat(); CAT.listo = true; refrescarDescs(); }
      if (!navigator.onLine) { CAT.cargando = false; return; }
      return api('articulos').then(function (r) {
        CAT.cargando = false;
        if (r.ok) { CAT.barras = r.barras || {}; CAT.desc = r.desc || {}; indexarCat(); CAT.listo = true; dbPut('pos', { unidad: '__cat', usuario: S.ses.usuario, barras: CAT.barras, desc: CAT.desc }); refrescarDescs(); }
      });
    });
  }
  function descDe(cod) {
    if (CAT.desc[cod]) return CAT.desc[cod];
    var f = (CT.datos ? CT.datos.filas : []).filter(function (x) { return x.codigo === cod && x.descripcion; })[0];
    return f ? f.descripcion : '';
  }
  /** Código leído (barras de unidad o de caja, o el propio código del artículo) -> {a: artículo, caja: bool} */
  function resolverCodigo(v) {
    v = String(v || '').trim(); if (!v) return null;
    var r = CAT.barras[v] || CAT.n[v.replace(/^0+/, '')];
    if (r) return { a: r[0], caja: !!r[1] };
    if (CAT.desc[v] || descDe(v)) return { a: v, caja: false };
    return null;
  }
  /** Lo que se muestra en la posición: lo del sistema, o lo que registró el operario en una posición sin artículo. */
  function datosFila(f) {
    var e = entradaDe(f.id);
    if (f.blanco && e && e.cod) return { codigo: e.cod, desc: descDe(e.cod), lote: e.lot, vcto: e.vc, reg: true };
    return { codigo: f.codigo, desc: f.descripcion, lote: f.lote, vcto: f.vcto, reg: false };
  }
  function datHtml(f) {
    var d = datosFila(f), e = entradaDe(f.id), h;
    if (f.blanco && !d.reg) {
      h = '<div class="sinart">Sin artículo registrado</div><div class="lv">Lote <b>—</b> · Vcto <b>—</b></div><button class="regbtn" data-a="registrar" data-id="' + esc(f.id) + '">Registrar producto</button>';
    } else {
      h = '<div class="cod"><b>' + esc(d.codigo) + '</b>' + (d.reg ? '<span class="pill am">Registrado por ti</span>' : '') + '</div><div class="desc">' + esc(d.desc || (d.reg ? 'Artículo sin descripción' : '')) + '</div>' +
        '<div class="lv">Lote <b>' + esc(d.lote || '—') + '</b> · Vcto <b>' + esc(d.vcto ? fmtVcto(d.vcto) : '—') + '</b> ' + vencTxt(d.vcto) + '</div>';
      if (d.reg) h += '<button class="regbtn" data-a="registrar" data-id="' + esc(f.id) + '">Editar registro</button>';
      else if (e && (e.lr || e.vr)) h += '<div class="real">Real: Lote <b>' + esc(e.lr || '—') + '</b> · Vcto <b>' + esc(e.vr ? fmtVcto(e.vr) : '—') + '</b> <button class="regbtn" data-a="real" data-id="' + esc(f.id) + '">Editar</button></div>';
      else h += '<button class="regbtn" data-a="real" data-id="' + esc(f.id) + '">+ Lote o vencimiento distinto</button>';
    }
    if (e && e.o) h += '<div class="obs">Obs: ' + esc(e.o) + '</div>';
    return h;
  }
  function refrescarDescs() {
    if (!CT.datos || S.vista !== 'contar') return;
    CT.datos.filas.forEach(function (f) { if (f.blanco && entradaDe(f.id) && entradaDe(f.id).cod) { var li = document.querySelector('li.fc[data-fila="' + f.id + '"] .dat'); if (li) li.innerHTML = datHtml(f); } });
  }

  function filaHtml(f) {
    var e = entradaDe(f.id), val = e ? String(e.c) : '', cls = 'fc' + (e ? ' hecha' : '') + (f.blanco && !(e && e.cod) ? ' blanco' : '') + (e && e.v ? ' vacia' : '');
    return '<li class="' + cls + '" data-fila="' + esc(f.id) + '">' +
      '<div class="pos" aria-label="Posición ' + esc(f.pos) + '">' + esc(f.pos) + (f.rep ? '<small>' + esc(f.rep) + '</small>' : '') + '</div>' +
      '<div class="dat">' + datHtml(f) + '</div>' +
      '<div class="ent"><input class="q" type="text" inputmode="numeric" pattern="[0-9]*" autocomplete="off" enterkeyhint="next" data-q="' + esc(f.id) + '" value="' + esc(val) + '" placeholder="0" aria-label="Cantidad posición ' + esc(f.pos) + '">' +
      '<button class="vac" data-a="vacia" data-id="' + esc(f.id) + '">Vacía</button></div></li>';
  }
  function progresoHtml(lista, tit) {
    var n = contadas(lista), t = lista.length, pct = t ? Math.round(n * 100 / t) : 0;
    return '<section class="resumen" id="prog"><h2>' + n + ' de ' + t + ' contadas</h2><div class="sub">' + esc(tit) + '</div><div class="prbar"><i style="width:' + pct + '%"></i></div></section>';
  }
  function vistaContar() {
    var d = CT.datos, u = d && d.unidad, torre = u && u.tipo === 'torre';
    var titulo = u ? (u.reconteo ? 'Reconteo · ' : '') + etq(u).titulo : (nombreUnidad(unidadPorId(S.unidadActual)) || 'Conteo');
    var sub = u ? etq(u).sub : '';
    if (torre && CT.udc) sub = 'UDC ' + CT.udc;
    var cuerpo;
    if (CT.perdida) cuerpo = '<div class="vacio"><h2>' + (/cerrada/.test(CT.perdida) ? 'Esta unidad está cerrada' : 'Esta unidad ya no es tuya') + '</h2><p>' + esc(CT.perdida) + '</p>' + (pendientes().filter(function (e) { return e.unidad === S.unidadActual; }).length ? '<p>Lo que contaste sin enviar queda guardado en este celular. Avisa al administrador.</p>' : '') + '<button class="btn rel" data-a="atras">Volver a la lista</button></div>';
    else if (S.errCarga && !d) cuerpo = cargando();
    else if (!d) cuerpo = cargando();
    else if (torre && !CT.udc) cuerpo = cuerpoUdcs(d);
    else cuerpo = cuerpoPosiciones(d, torre);
    return '<main class="pantalla">' + cabecera(titulo, sub + (sub ? ' · ' : '') + S.ses.usuario, torre, true) + '<div class="cuerpo">' + cuerpo + '</div></main>';
  }
  function cuerpoUdcs(d) {
    var orden = [], mapa = {};
    d.filas.forEach(function (f) { if (!mapa[f.udc]) { mapa[f.udc] = []; orden.push(f.udc); } mapa[f.udc].push(f); });
    return (CT.fuera ? '<div class="aviso" style="margin:12px 14px 0">Sin conexión: se muestran los datos guardados en tu celular.</div>' : '') + progresoHtml(d.filas, 'Elige una UDC (bandeja)') +
      '<ul class="lista">' + orden.map(function (udc) {
        var l = mapa[udc], n = contadas(l), ok = n === l.length;
        return '<li class="u' + (ok ? ' cerrado' : '') + '"><div class="letra torre" aria-hidden="true">' + esc(String(udc).slice(-3)) + '</div><div class="info"><div class="nom">UDC ' + esc(udc) + '</div><div class="det">' + n + ' de ' + l.length + ' posiciones</div></div><button class="btn' + (ok ? ' gr' : ' rel') + '" data-a="udc" data-id="' + esc(udc) + '">' + (ok ? 'Revisar' : (n ? 'Seguir' : 'Contar')) + '</button></li>';
      }).join('') + '</ul>' + botonCerrar();
  }
  function cuerpoPosiciones(d, torre) {
    var f = alcance(), h = '', ult = null;
    f.forEach(function (x) {
      if (!torre) { var g = x.celda + '|' + x.udc; if (g !== ult) { ult = g; h += '<li class="grupo">' + (x.celda ? 'Celda <b>' + esc(x.celda) + '</b> · ' : '') + 'UDC <b>' + esc(x.udc) + '</b></li>'; } }
      h += filaHtml(x);
    });
    return (CT.fuera ? '<div class="aviso" style="margin:12px 14px 0">Sin conexión: se muestran los datos guardados en tu celular.</div>' : '') +
      progresoHtml(f, torre ? 'Escribe la cantidad o toca Vacía' : 'Escribe la cantidad o toca Vacía en cada posición') +
      (camaraDisponible() ? '<button class="fab" data-a="escanear" aria-label="Escanear artículo"><svg viewBox="0 0 24 24" width="26" height="26" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 8V5a1 1 0 011-1h3M16 4h3a1 1 0 011 1v3M20 16v3a1 1 0 01-1 1h-3M8 20H5a1 1 0 01-1-1v-3M7 12h10"/></svg><span>Escanear</span></button>' : '') +
      '<div class="seg" role="group"><button data-a="filtro" data-id="todas" aria-pressed="' + (CT.filtro === 'todas') + '">Todas</button><button data-a="filtro" data-id="pend" aria-pressed="' + (CT.filtro === 'pend') + '">Pendientes</button></div>' +
      '<ul class="lista pos-lista' + (CT.filtro === 'pend' ? ' solopend' : '') + '" id="posl">' + h + '</ul>' +
      '<p class="pie">Se guarda en tu celular al instante y se envía sola. Si una posición está vacía, toca <b>Vacía</b>.</p>' + (torre ? '' : botonCerrar());
  }
  function botonCerrar() {
    var u = CT.datos && CT.datos.unidad; if (!u) return '';
    return '<div class="cierre"><button class="btn rel ancho" data-a="pedirCerrar">Terminar y cerrar ' + etq(u).cierre + '</button></div>';
  }

  // ---------- registrar un conteo ----------
  function pintarFila(fila) {
    var li = document.querySelector('li.fc[data-fila="' + fila + '"]'); if (!li) return;
    var e = entradaDe(fila), f0 = filaDatos(fila); li.classList.toggle('hecha', !!e); li.classList.toggle('vacia', !!(e && e.v)); if (f0) { li.classList.toggle('blanco', !!(f0.blanco && !(e && e.cod))); var dd = li.querySelector('.dat'); if (dd) dd.innerHTML = datHtml(f0); }
    var inp = li.querySelector('input'); if (inp && e && document.activeElement !== inp) inp.value = String(e.c);
    if (inp && e && document.activeElement === inp && inp.value !== String(e.c)) inp.value = String(e.c);
    var p = document.getElementById('prog'); if (p && CT.datos) { var a = alcance(), n = contadas(a), pct = a.length ? Math.round(n * 100 / a.length) : 0; p.querySelector('h2').textContent = n + ' de ' + a.length + ' contadas'; p.querySelector('.prbar i').style.width = pct + '%'; }
  }
  function ponerConteo(fila, c, v, extra) {
    var k = S.unidadActual + '|' + fila, prev = CM[k]; extra = extra || {};
    var o = extra.o !== undefined ? extra.o : (prev && prev.o ? prev.o : '');
    var cod = '', lot = '', vc = '';
    if (extra.cod) { cod = extra.cod; lot = extra.lot || ''; vc = extra.vc || ''; }
    else if (prev && prev.cod && c > 0 && !v && extra.mantener) { cod = prev.cod; lot = prev.lot; vc = prev.vc; }
    // lote y vcto reales (los que vio distintos al sistema): se conservan mientras la cantidad siga siendo mayor a 0
    var lr = '', vr = '';
    if (c > 0 && !v && !cod) { lr = extra.lr !== undefined ? extra.lr : (prev && prev.lr) || ''; vr = extra.vr !== undefined ? extra.vr : (prev && prev.vr) || ''; }
    if (prev && prev.c === c && prev.v === v && (prev.o || '') === o && (prev.cod || '') === cod && (prev.lot || '') === lot && (prev.vc || '') === vc && (prev.lr || '') === lr && (prev.vr || '') === vr) return;
    var t = Math.max(Date.now(), prev ? prev.t + 1 : 0);
    var e = { k: k, fila: fila, unidad: S.unidadActual, c: c, v: v, t: t, sync: 0, usuario: S.ses.usuario, toma: CT.toma };
    if (o) e.o = o; if (cod) { e.cod = cod; e.lot = lot; e.vc = vc; } if (lr) e.lr = lr; if (vr) e.vr = vr;
    CM[k] = e; dbPut('conteos', e); pintarFila(fila); pintarChip(); programarFlush();
  }
  function filaDatos(id) { return (CT.datos ? CT.datos.filas : []).filter(function (x) { return x.id === id; })[0]; }
  function leerCantidad(inp) {
    var fila = inp.dataset.q, txt = inp.value.trim(), e = entradaDe(fila), f = filaDatos(fila);
    function revertir() { inp.value = e ? String(e.c) : ''; }
    if (txt === '') { revertir(); return; }
    if (!/^\d{1,6}$/.test(txt)) { toast('Escribe solo números enteros.'); revertir(); return; }
    var n = parseInt(txt, 10);
    if (n > 0 && f && f.blanco && !(e && e.cod)) { revertir(); abrirRegistro(fila, { c: n }); return; }          // posición sin artículo: registrar producto
    if (n > 0) {
      var d = f ? datosFila(f) : null, previo = e && e.o ? e.o : '';
      if (d && vencCorto(d.vcto) && !previo) { revertir(); abrirObs(fila, n); return; }
    }
    ponerConteo(fila, n, 0, { mantener: true });
  }

  // ---------- observación obligatoria (vencimiento menor a 30 días) ----------
  function abrirObs(fila, n) {
    var f = filaDatos(fila), d = datosFila(f), dias = diasHasta(d.vcto);
    modal('<h3>' + (dias < 0 ? 'Producto vencido' : 'Revisar fecha de vencimiento') + '</h3><p>' + esc(d.codigo) + ' · Vcto ' + esc(fmtVcto(d.vcto)) + ' (' + (dias < 0 ? 'hace ' + (-dias) + ' d' : dias === 0 ? 'hoy' : 'en ' + dias + ' d') + '). Escribe una observación para guardar ' + n + ' unidades.</p>' +
      '<div class="campo"><label for="obs">Observación</label><input id="obs" maxlength="200" autocomplete="off" placeholder="Ej.: caja golpeada, se separó para devolución"></div><div id="msg"></div>' +
      '<div class="botones"><button class="btn gr" data-a="cerrarModal">Cancelar</button><button class="btn rel" data-a="guardarObs" data-id="' + esc(fila) + '" data-n="' + n + '">Guardar</button></div>', true);
  }

  // ---------- lote o vencimiento distinto al del sistema (opcional; el ajustador lo ve en su pantalla) ----------
  function abrirReal(fila) {
    var e = entradaDe(fila), f = filaDatos(fila);
    if (!e || e.v || e.c < 1) return toast('Primero escribe la cantidad de esta posición (mayor a 0).');
    modal('<h3>Lote o vencimiento distinto</h3><p>Posición <b>' + esc(f ? f.pos : '') + '</b>. Escribe lo que ves en la caja si no coincide con lo que muestra la lista. Puedes llenar solo uno.</p>' +
      '<div class="campo"><label for="rlr">Lote real</label><input id="rlr" autocomplete="off" autocapitalize="characters" spellcheck="false" maxlength="30" value="' + esc(e.lr || '') + '"></div>' +
      '<div class="campo"><label for="rvr">Vencimiento real</label><input id="rvr" type="date" min="2000-01-01" max="2100-12-31" value="' + esc(e.vr || '') + '"></div>' +
      '<div class="campo" id="rob" hidden><label for="rob2">Observación (vence en menos de ' + DIAS_ALERTA + ' días o ya venció)</label><input id="rob2" maxlength="200" autocomplete="off" value="' + esc(e.o || '') + '"></div>' +
      '<div id="msg"></div><div class="botones"><button class="btn gr" data-a="cerrarModal">Cancelar</button><button class="btn rel" data-a="guardarReal" data-id="' + esc(fila) + '">Guardar</button></div>', true);
  }

  // ---------- registrar producto en una posición sin artículo ----------
  var REG = { fila: '', cod: '', lot: '', vc: '', c: '', o: '' };
  function abrirRegistro(fila, ini) {
    var e = entradaDe(fila);
    if (ini) { REG = { fila: fila, cod: '', lot: '', vc: '', c: '', o: '' }; if (e && e.cod) { REG.cod = e.cod; REG.lot = e.lot; REG.vc = e.vc; REG.c = String(e.c); REG.o = e.o || ''; } if (ini.c) REG.c = String(ini.c); }
    var f = filaDatos(fila); cargarCatalogo();
    var desc = REG.cod ? descDe(REG.cod) : '';
    modal('<h3>Registrar producto</h3><p>Posición <b>' + esc(f ? f.pos : '') + '</b>. Escribe o escanea el artículo que encontraste.</p>' +
      '<div class="campo"><label for="rk">Código del artículo</label><div class="fila-in"><input id="rk" autocapitalize="characters" autocomplete="off" spellcheck="false" maxlength="6" value="' + esc(REG.cod) + '">' +
      (camaraDisponible() ? '<button class="btn gr" data-a="escanearReg" type="button">Escanear</button>' : '') + '</div><div class="ayuda" id="rdesc">' + descReg(REG.cod) + '</div></div>' +
      '<div class="campo"><label for="rl">Lote <span class="op">· opcional</span></label><input id="rl" autocomplete="off" maxlength="30" value="' + esc(REG.lot) + '"></div>' +
      '<div class="campo"><label for="rv">Vencimiento <span class="op">· opcional</span></label><input id="rv" type="date" min="2000-01-01" max="2100-12-31" value="' + esc(REG.vc) + '"></div>' +
      '<div class="campo"><label for="rc">Cantidad (unidades)</label><input id="rc" inputmode="numeric" pattern="[0-9]*" autocomplete="off" maxlength="6" value="' + esc(REG.c) + '"></div>' +
      '<div class="campo" id="robsw"' + (vencCorto(REG.vc) ? '' : ' hidden') + '><label for="ro">Observación (revisar fecha de vencimiento)</label><input id="ro" maxlength="200" autocomplete="off" value="' + esc(REG.o) + '"></div>' +
      '<div id="msg"></div><div class="botones"><button class="btn gr" data-a="cerrarModal">Cancelar</button><button class="btn rel" data-a="guardarReg" data-id="' + esc(fila) + '">Guardar</button></div>', true);
  }
  function descReg(cod) {
    if (!cod) {
      if (!REG.noReg) return '';
      return CAT.listo
        ? '<span class="aviso-in">Este código de barras (' + esc(REG.noReg) + ') <b>no está registrado</b>. Registra el artículo a mano: escribe su código de 6 caracteres.</span>'
        : '<span class="aviso-in">No se pudo consultar el catálogo (código leído: ' + esc(REG.noReg) + '). Escribe el código del artículo a mano.</span>';
    }
    var d = descDe(cod); if (d) return esc(d);
    return CAT.listo ? '<span class="aviso-in">Ese código no está en el sistema. Puedes registrarlo igual.</span>' : '';
  }
  function leerRegistro() {
    var g = function (id) { var x = $capa.querySelector('#' + id); return x ? x.value.trim() : ''; };
    REG.cod = g('rk').toUpperCase(); REG.lot = g('rl'); REG.vc = g('rv'); REG.c = g('rc'); REG.o = g('ro');
    if (REG.cod) REG.noReg = '';   // ya escribió el código a mano: el aviso del código de barras desconocido deja de aplicar
  }

  // ---------- cámara: escáner de códigos de barra ----------
  var CAM = { stream: null, timer: 0, activo: false, volver: null };
  function camaraDisponible() { return !!(navigator.mediaDevices && navigator.mediaDevices.getUserMedia && 'BarcodeDetector' in window); }
  function detenerCamara() {
    CAM.activo = false; clearTimeout(CAM.timer);
    if (CAM.stream) { try { CAM.stream.getTracks().forEach(function (t) { t.stop(); }); } catch (e) {} CAM.stream = null; }
  }
  function abrirCamara(titulo, alLeer, alCancelar) {
    if (!camaraDisponible()) { toast('Este celular no permite escanear con la cámara. Escribe el código.'); if (alCancelar) alCancelar(); return; }
    modal('<h3>' + esc(titulo) + '</h3><div class="visor"><video id="cam" playsinline muted autoplay></video><div class="mira" aria-hidden="true"></div></div><p id="camsub">Apunta la cámara al código de barras.</p><div id="msg"></div><div class="botones"><button class="btn gr" data-a="cerrarCamara">Cancelar</button></div>', true);
    CAM.volver = alCancelar || null; CAM.activo = true;
    var det; try { det = new BarcodeDetector({ formats: ['ean_13', 'ean_8', 'upc_a', 'upc_e', 'code_128', 'code_39', 'itf'] }); } catch (e) { try { det = new BarcodeDetector(); } catch (e2) { det = null; } }
    if (!det) { mostrarError(null, 'No se pudo iniciar el lector de códigos.'); return; }
    navigator.mediaDevices.getUserMedia({ video: { facingMode: { ideal: 'environment' }, width: { ideal: 1280 } }, audio: false }).then(function (stream) {
      if (!CAM.activo) { stream.getTracks().forEach(function (t) { t.stop(); }); return; }
      CAM.stream = stream; var v = document.getElementById('cam'); if (!v) return; v.srcObject = stream; var p = v.play(); if (p && p.catch) p.catch(function () {});
      (function ciclo() {
        if (!CAM.activo) return;
        det.detect(v).then(function (cs) {
          if (!CAM.activo) return;
          if (cs && cs.length && cs[0].rawValue) { var val = cs[0].rawValue; try { navigator.vibrate && navigator.vibrate(60); } catch (e) {} detenerCamara(); cerrarModal(); alLeer(val); return; }
          CAM.timer = setTimeout(ciclo, 220);
        }, function () { CAM.timer = setTimeout(ciclo, 400); });
      })();
    }).catch(function () { mostrarError(null, 'No se pudo abrir la cámara. Revisa que la app tenga permiso de cámara.'); });
  }
  /** Escaneo suelto en la lista: ubica el artículo leído y lo marca. */
  function ubicarArticulo(valor) {
    cargarCatalogo().then(function () {
      var r = resolverCodigo(valor);
      if (!r) { toast('Código ' + valor + ' no encontrado en el catálogo.'); return; }
      var todas = CT.datos ? CT.datos.filas : [], enAlc = alcance();
      function coincide(f) { var d = datosFila(f); return d.codigo === r.a; }
      var cand = enAlc.filter(coincide); cand = cand.filter(function (f) { return !entradaDe(f.id); }).concat(cand);
      if (!cand.length) {
        var otra = todas.filter(coincide)[0];
        toast(otra && CT.datos.unidad.tipo === 'torre' ? 'El artículo ' + r.a + ' no está en esta UDC.' : 'El artículo ' + r.a + ' no está en esta unidad. Si lo encontraste en una posición vacía, usa Registrar producto.');
        return;
      }
      var li = document.querySelector('li.fc[data-fila="' + cand[0].id + '"]'); if (!li) return;
      if (CT.filtro === 'pend' && li.classList.contains('hecha')) { CT.filtro = 'todas'; var l = document.getElementById('posl'); if (l) l.classList.remove('solopend'); }
      li.scrollIntoView({ block: 'center' }); li.classList.add('resal'); setTimeout(function () { li.classList.remove('resal'); }, 2600);
      var i = li.querySelector('input'); if (i) { i.focus(); i.select(); }
      toast((r.caja ? 'Código de caja · ' : '') + 'Artículo ' + r.a + (cand.length > 1 ? ' (hay ' + cand.length + ' posiciones)' : ''));
    });
  }

  // ---------- envío en segundo plano ----------
  function programarFlush() {
    var p = pendientes().length; if (!p) return;
    if (p >= 5) { clearTimeout(SY.timer); SY.timer = setTimeout(function () { SY.timer = null; flush(); }, 1200); }
    else if (!SY.timer) SY.timer = setTimeout(function () { SY.timer = null; flush(); }, 30000);
  }
  function flush(forzar) {
    if (SY.enCurso || !S.ses) return Promise.resolve();
    if (!navigator.onLine) { pintarChip(); return Promise.resolve(); }
    var por = {}; pendientes().forEach(function (e) { if (!SY.bloq[e.unidad]) (por[e.unidad] = por[e.unidad] || []).push(e); });
    var unidades = Object.keys(por); if (!unidades.length) { pintarChip(); return Promise.resolve(); }
    SY.enCurso = true; clearTimeout(SY.timer); SY.timer = null;
    function siguiente(ui) {
      if (ui >= unidades.length) return Promise.resolve(true);
      var uid = unidades[ui], lista = por[uid].sort(function (a, b) { return a.t - b.t; });
      function lote(i) {
        if (i >= lista.length) return Promise.resolve(true);
        var parte = lista.slice(i, i + 100);
        function item(e) { var o = { fila: e.fila, cantidad: e.c, vacia: !!e.v, ts: e.t }; if (e.o) o.obs = e.o; if (e.cod) { o.codigo = e.cod; o.lote = e.lot; o.vcto = e.vc; } if (e.lr) o.lote_real = e.lr; if (e.vr) o.vcto_real = e.vr; return o; }
        function enviar(p) {
          return api('guardarConteos', { id: uid, toma: p[0].toma || '', items: p.map(item) }).then(function (r) {
            if (r.ok) {
              SY.fallos = 0;
              p.forEach(function (e) { var cur = CM[e.k]; if (cur && cur.t === e.t) { cur.sync = 1; dbPut('conteos', cur); } });
              pintarChip(); return 'ok';
            }
            if (r.error === 'toma_distinta') { descartarUnidad(uid); toast('El administrador abrió una toma nueva. Se descartó lo contado antes.'); if (S.vista === 'contar' && S.unidadActual === uid) abrirConteo(uid); return 'otra'; }
            if (r.error === 'no_tuya' || r.error === 'cerrada' || r.error === 'sin_toma' || r.error === 'no_existe') {
              SY.bloq[uid] = true; if (S.vista === 'contar' && S.unidadActual === uid) { CT.perdida = r.mensaje; render(); } else toast(r.mensaje);
              return 'otra';
            }
            if (/^(fila_invalida|cantidad_invalida|lote_grande|falta_registro|registro_no_permitido|registro_sin_cantidad|codigo_invalido|lote_invalido|vcto_invalido|obs_requerida|real_no_permitido|real_sin_cantidad|lote_real_invalido|vcto_real_invalido)$/.test(r.error)) {
              if (p.length > 1) {                                 // un conteo malo no debe frenar a los buenos: se envían de uno en uno
                var seq = Promise.resolve('ok');
                p.forEach(function (e) { seq = seq.then(function (est) { return est === 'ok' || est === 'mal' ? enviar([e]).then(function (x) { return x === 'mal' ? 'ok' : x; }) : est; }); });
                return seq;
              }
              var cur = CM[p[0].k]; if (cur && cur.t === p[0].t) { cur.sync = 2; dbPut('conteos', cur); }
              toast(r.mensaje || 'Un conteo fue rechazado.'); pintarChip(); return 'mal';
            }
            return 'red';                                          // sin red u ocupado: se reintenta luego
          });
        }
        return enviar(parte).then(function (est) { if (est === 'red') return false; if (est === 'otra') return siguiente2(ui); return lote(i + 100); });
      }
      function siguiente2(n) { return siguiente(n + 1); }
      return lote(0).then(function (ok) { return ok === false ? false : siguiente(ui + 1); });
    }
    return siguiente(0).then(function (ok) {
      SY.enCurso = false;
      if (ok === false) {
        SY.fallos++; var demora = Math.min(60000, 3000 * Math.pow(2, Math.min(SY.fallos, 5))) + Math.random() * 2000;
        clearTimeout(SY.timer); SY.timer = setTimeout(function () { SY.timer = null; flush(); }, demora);
      } else programarFlush();
      pintarChip();
    }, function () { SY.enCurso = false; pintarChip(); });
  }

  // ---------- render ----------
  function render() {
    var h;
    if (!S.ses) h = vistaLogin();
    else if (S.vista === 'pin') h = vistaPin();
    else if (S.vista === 'contar') h = vistaContar();
    else if (S.vista === 'ajuste') h = vistaAjuste();
    else if (S.ses.rol === 'administrador') h = vistaAdmin();
    else if (S.ses.rol === 'contador') h = vistaContador();
    else if (S.ses.rol === 'ajustador') h = vistaAjustador();
    else h = '<main class="pantalla"><div class="vacio"><h2>Rol no reconocido</h2><p>Avisa al administrador.</p><button class="btn" data-a="salir">Cerrar sesión</button></div></main>';
    $app.innerHTML = h;
    // la tabla del ajustador y la de «En vivo» del administrador usan todo el ancho de la pantalla
    $app.classList.toggle('ancho', S.vista === 'ajuste' || (!!S.ses && S.ses.rol === 'administrador' && S.vista === 'home' && S.adminTab === 'vivo'));
  }
  function renderConScroll() {
    if (S.vista === 'contar') { pintarChip(); return; }
    var y = window.scrollY, a = document.activeElement, enFiltro = a && a.name === 'q';
    if (enFiltro) return;                         // no se redibuja mientras escribe
    if (a && a.tagName === 'SELECT' && $app.contains(a)) return;   // ni con una lista desplegable abierta
    var w = $app.querySelector('.ajw'), wt = w ? w.scrollTop : 0, wl = w ? w.scrollLeft : 0;   // lugar donde estaba mirando la tabla
    render(); window.scrollTo(0, y);
    var n = $app.querySelector('.ajw'); if (n) { n.scrollTop = wt; n.scrollLeft = wl; }
  }
  // Una respuesta o un aviso que llega solo (la lista de tomas o de unidades, un cambio de señal) no debe redibujar la pantalla bajo el campo donde la persona ya hizo clic para escribir o pegar:
  // el campo se cambia por uno vacío, el cursor se pierde (y con él lo escrito o el Ctrl+V). Los datos ya quedaron guardados en S y salen en el siguiente dibujo.
  // En la pantalla de conteo no se redibuja nunca (renderConScroll solo repinta el aviso de conexión), así que ahí no se frena: el aviso tiene que cambiar aunque el cursor esté en una cantidad.
  function renderFondo() { var a = document.activeElement; if (S.vista !== 'contar' && a && $app.contains(a) && a.matches('textarea,input:not([type=checkbox]):not([type=radio])')) return; renderConScroll(); }

  // ---------- acciones ----------
  function mostrarError(el, msg) { var m = $app.querySelector('#msg') || $capa.querySelector('#msg'); if (m) m.innerHTML = '<div class="err" role="alert">' + esc(msg) + '</div>'; else toast(msg); }

  function confirmar(titulo, texto, etiqueta, accion, id, extra) {
    modal('<h3>' + esc(titulo) + '</h3><p>' + esc(texto) + '</p>' + (extra || '') + '<div id="msg"></div><div class="botones"><button class="btn gr" data-a="cerrarModal">Cancelar</button><button class="btn rel" data-a="' + accion + '" data-id="' + esc(id || '') + '">' + esc(etiqueta) + '</button></div>');
  }
  function unidadPorId(id) { return (S.datos ? S.datos.unidades : []).filter(function (u) { return u.id === id; })[0]; }
  function nombreUnidad(u) { return u ? (u.reconteo ? 'Reconteo RC-' + u.pedido_n + ' · ' : '') + (u.tipo === 'pasillo' ? 'Pasillo ' + u.pasillo + ' · Nave ' + u.nave + (u.zona ? ' ' + u.zona.charAt(0) + u.zona.slice(1).toLowerCase() : '') : etq(u).titulo) : ''; }

  function enviarCorreccion(b, anular) {
    var v = function (id) { return ($capa.querySelector('#' + id) || {}).value || ''; };
    ocupar(b, anular ? 'Anulando…' : 'Guardando…');
    api('corregirRegistro', { fila: b.dataset.id, anular: anular, codigo: v('ck').trim().toUpperCase(), lote: v('cl').trim(), vcto: v('cv'), cantidad: v('cc').trim(), motivo: v('cm').trim() }).then(function (r) {
      if (!r.ok) { liberarBoton(b); mostrarError(null, r.mensaje || 'No se pudo guardar.'); return cargarAjuste(true); }
      cerrarModal(); toast(r.accion === 'anulado' ? 'Registro anulado.' : 'Registro corregido.'); cargarAjuste();
    });
  }

  var ACC = {
    tab: function (b) { S.tab = b.dataset.id; S.zona = null; render(); },
    zona: function (b) { S.zona = b.dataset.id; render(); },
    recargar: function () { if (S.vista === 'contar') { S.errCarga = ''; CT.datos = null; render(); cargarConteo(); return; } toast('Actualizando…'); S.errCarga = ''; renderConScroll(); Promise.resolve(cargarSegunVista()).then(function () { if (S.online) toast('Lista al día.'); }); },
    modoCarga: function (b) { if (S.modoCarga === b.dataset.id) return; S.modoCarga = b.dataset.id; S.informe = null; renderConScroll(); },
    vivofiltro: function (b) { S.vivoFiltro = b.dataset.id; renderConScroll(); },
    admtab: function (b) { S.adminTab = b.dataset.id; S.filtroHist = ''; S.errCarga = ''; render(); window.scrollTo(0, 0); cargarSegunVista(); },
    atras: function () {
      if (S.vista === 'contar' && CT.datos && CT.datos.unidad.tipo === 'torre' && CT.udc) { CT.udc = null; render(); window.scrollTo(0, 0); return; }
      var venia = S.vista === 'contar'; S.vista = S.ses && S.ses.debe ? 'pin' : 'home'; render(); cargarSegunVista(); if (venia) flush(true);
    },
    udc: function (b) { CT.udc = b.dataset.id; render(); window.scrollTo(0, 0); },
    filtro: function (b) { CT.filtro = b.dataset.id; var l = document.getElementById('posl'); if (l) l.classList.toggle('solopend', CT.filtro === 'pend'); document.querySelectorAll('.seg [data-a=filtro]').forEach(function (x) { x.setAttribute('aria-pressed', String(x.dataset.id === CT.filtro)); }); },
    vacia: function (b) { var fila = b.dataset.id; ponerConteo(fila, 0, 1); var i = document.querySelector('input[data-q="' + fila + '"]'); if (i) i.value = '0'; },
    enviarYSalir: function (b) {
      ocupar(b, 'Enviando…');
      flush(true).then(function () { if (pendientes().length) { liberarBoton(b); mostrarError(null, 'No se pudo enviar. Revisa tu señal e inténtalo de nuevo.'); } else ACC.salir(); });
    },
    salirYa: function () { cerrarModal(); CM = {}; ACC.salir(true); },
    cerrarModal: cerrarModal,
    quedarme: cerrarModal,
    registrar: function (b) { abrirRegistro(b.dataset.id, {}); },
    escanear: function () { abrirCamara('Escanear artículo', ubicarArticulo); },
    escanearReg: function () {
      leerRegistro(); var fila = REG.fila;
      abrirCamara('Escanear código', function (v) {
        cargarCatalogo().then(function () {
          var r = resolverCodigo(v), s = String(v).trim();
          if (r) { REG.cod = r.a; REG.noReg = ''; }
          else if (/^[A-Za-z0-9]{1,6}$/.test(s)) { REG.cod = s.toUpperCase(); REG.noReg = ''; }   // parece el código del artículo impreso en la etiqueta
          else { REG.cod = ''; REG.noReg = s; }                                                  // código de barras desconocido: NO se escribe en la casilla del artículo
          abrirRegistro(fila);
          if (r && r.caja) toast('Código de caja. Cuenta unidades sueltas.');
        });
      }, function () { abrirRegistro(fila); });
    },
    cerrarCamara: function () { var v = CAM.volver; cerrarModal(); if (v) v(); },
    guardarObs: function (b) {
      var o = (($capa.querySelector('#obs') || {}).value || '').trim();
      if (o.length < 3) return mostrarError(null, 'Escribe una observación (mínimo 3 letras).');
      var fila = b.dataset.id, n = parseInt(b.dataset.n, 10); cerrarModal(); ponerConteo(fila, n, 0, { o: o, mantener: true });
      var i = document.querySelector('input[data-q="' + fila + '"]'); if (i) i.value = String(n);
    },
    abrirAjuste: function (b) { AJ = { id: b.dataset.id, datos: null, sel: {}, filtro: 'todas', cur: null, err: '', verCompletos: false }; S.vista = 'ajuste'; render(); window.scrollTo(0, 0); cargarAjuste(); },
    tomarAjuste: function (b) {
      var id = b.dataset.id; ocupar(b, 'Tomando…');
      api('tomarAjuste', { id: id }).then(function (r) {
        liberarBoton(b);
        if (!r.ok) { toast(r.mensaje || 'No se pudo tomar el pasillo.'); return cargarUnidades(true); }
        ACC.abrirAjuste({ dataset: { id: id } });
      });
    },
    tomarAjusteAqui: function (b) {
      ocupar(b, 'Tomando…');
      api('tomarAjuste', { id: AJ.id }).then(function (r) {
        liberarBoton(b);
        if (!r.ok) { toast(r.mensaje || 'No se pudo tomar el pasillo.'); return cargarAjuste(); }
        toast('Pasillo tomado: ahora es tuyo.'); cargarAjuste();
      });
    },
    pedirTerminarAjuste: function () {
      var d = AJ.datos; if (!d) return; var faltan = aFaltan(d);
      if (faltan > 0) return modal('<h3>Faltan ' + faltan + ' por marcar</h3><p>Cada posición con diferencia debe quedar como Ajustado o No ajustado antes de terminar. Usa el filtro «Sin marcar» para verlas.</p><div id="msg"></div><div class="botones"><button class="btn rel" data-a="cerrarModal">Entendido</button></div>');
      var conf = d.filas.filter(function (f) { return aMuestra(f) && aConforme(f) && f.contado !== null; }).length;
      confirmar('Terminar de ajustar', 'Las ' + conf + ' posiciones que cuadran con el sistema quedan como Conforme. Después ya no podrás anotar ni pedir reconteos; solo el administrador puede liberar el ajuste. Las posiciones sin contar no impiden terminar.', 'Terminar', 'terminarAjuste', AJ.id);
    },
    terminarAjuste: function (b) {
      ocupar(b, 'Terminando…');
      api('terminarAjuste', { id: b.dataset.id }).then(function (r) {
        if (!r.ok) { liberarBoton(b); mostrarError(null, r.mensaje || 'No se pudo terminar.'); return cargarAjuste(true); }
        cerrarModal(); toast('Ajuste terminado: ' + r.conformes + ' conformes · ' + r.ajustadas + ' ajustadas · ' + r.no_ajustadas + ' no ajustadas.'); cargarAjuste();
      });
    },
    pedirLiberarAjuste: function (b) {
      var u = unidadPorId(b.dataset.id);
      confirmar('Liberar el ajuste de ' + nombreUnidad(u), 'Lo ajustaba ' + (u && u.ajustador) + '. Sus anotaciones se conservan; otro ajustador podrá tomarlo. Escribe el motivo; queda en el historial.', 'Liberar ajuste', 'liberarAjuste', b.dataset.id,
        '<div class="campo"><label for="mot">Motivo</label><input id="mot" autocomplete="off"></div>');
    },
    liberarAjuste: function (b) {
      var mot = ($capa.querySelector('#mot') || {}).value || ''; ocupar(b, 'Liberando…');
      api('liberarAjuste', { id: b.dataset.id, motivo: mot }).then(function (r) {
        if (!r.ok) { liberarBoton(b); return mostrarError(null, r.mensaje); }
        cerrarModal(); toast('Ajuste liberado.'); cargarSegunVista();
      });
    },
    // Decisión 61: anular o corregir un producto registrado por error (el servidor valida todo; aquí solo se muestra su respuesta)
    corregirReg: function (b) {
      var f = AJ.datos && AJ.datos.filas.filter(function (x) { return x.id === b.dataset.id; })[0]; if (!f) return;
      modal('<h3>Anular o corregir registro</h3><p>Posición <b>' + esc(f.pos) + '</b>. <b>' + esc(f.contado_por || 'El contador') + '</b> registró <b>' + esc(f.codigo_reg) + '</b> (cantidad ' + aCant(f.contado) + '). Todo queda en el historial con tu nombre y el motivo.</p>' +
        '<div class="campo"><label for="ck">Código del artículo</label><input id="ck" autocapitalize="characters" autocomplete="off" spellcheck="false" maxlength="6" value="' + esc(f.codigo_reg) + '"></div>' +
        '<div class="campo"><label for="cl">Lote <span class="op">· opcional</span></label><input id="cl" autocomplete="off" maxlength="30" value="' + esc(f.lote_reg || '') + '"></div>' +
        '<div class="campo"><label for="cv">Vencimiento <span class="op">· opcional</span></label><input id="cv" type="date" min="2000-01-01" max="2100-12-31" value="' + esc(f.vcto_reg || '') + '"></div>' +
        '<div class="campo"><label for="cc">Cantidad (unidades)</label><input id="cc" inputmode="numeric" pattern="[0-9]*" autocomplete="off" maxlength="6" value="' + esc(aCant(f.contado)) + '"></div>' +
        '<div class="campo"><label for="cm">Motivo</label><input id="cm" maxlength="200" autocomplete="off"></div>' +
        '<div id="msg"></div><div class="botones"><button class="btn gr" data-a="cerrarModal">Cancelar</button><button class="btn gr" data-a="anularRegistro" data-id="' + esc(f.id) + '">Anular registro</button><button class="btn rel" data-a="guardarCorreccion" data-id="' + esc(f.id) + '">Guardar corrección</button></div>', true);
    },
    guardarCorreccion: function (b) { enviarCorreccion(b, false); },
    anularRegistro: function (b) { enviarCorreccion(b, true); },
    ajrecargar: function () { AJ.err = ''; if (!AJ.datos) render(); cargarAjuste(); },
    ajfiltro: function (b) { AJ.filtro = b.dataset.id; renderConScroll(); },
    enviarReconteo: function (b) {
      var filas = Object.keys(AJ.sel).filter(function (k) { return AJ.sel[k]; });
      if (!filas.length) return toast('Marca al menos una posición.');
      ocupar(b, 'Enviando…');
      api('pedirReconteo', { id: AJ.id, filas: filas }).then(function (r) {
        liberarBoton(b);
        if (!r.ok) return toast(r.mensaje || 'No se pudo enviar el reconteo.');
        AJ.sel = {}; toast('Reconteo RC-' + r.pedido + ' enviado (' + r.posiciones + ' posiciones).'); cargarAjuste();
      });
    },
    excel: function (b) {
      var d = AJ.datos; if (!d) return; ocupar(b, 'Preparando…');
      var u = d.unidad, hoy = ahoraLima().toISOString().slice(0, 10), idd = idDescarga();
      var archivo = 'Ajustes_' + (u.tipo === 'torre' ? 'Torre' + u.torre : u.tipo === 'puntual' ? 'Puntual' + etq(u).rotulo : 'Pasillo' + u.pasillo + '_Nave' + u.nave) + '_' + hoy + '.xlsx';
      cargarExcelJS().then(function () { return armarExcel(d, archivo, idd); }).then(function (buf) {
        descargarArchivo(buf, archivo); liberarBoton(b);
      }).catch(function (e) { liberarBoton(b); toast((e && e.message) || 'No se pudo crear el Excel.'); });
    },
    paquete: function (b) {
      var id = b.dataset.id, hechas = 0, TOTAL = 5; ocupar(b, 'Preparando…');
      function hecha() { hechas++; b.textContent = 'Preparando… ' + hechas + ' de ' + TOTAL; }
      Promise.all([cargarExcelJS(), traerPaginas(id, 'excelToma', {}, hecha), traerPaginas(id, 'paqueteToma', { hoja: 'versiones' }, hecha), traerPaginas(id, 'paqueteToma', { hoja: 'unidades' }, hecha),
        traerPaginas(id, 'paqueteToma', { hoja: 'eventos' }, hecha), traerPaginas(id, 'paqueteToma', { hoja: 'anotaciones' }, hecha)]).then(function (v) {
        var pos = v[1], toma = pos.primero.toma, cont = { posiciones: pos.filas.length, versiones: v[2].filas.length, unidades: v[3].filas.length, eventos: v[4].filas.length, anotaciones: v[5].filas.length };
        var archivo = archivoToma('Paquete_', toma), idd = idDescarga();
        return armarPaquete(toma, pos.primero.resumen, pos.filas, { versiones: v[2].filas, unidades: v[3].filas, eventos: v[4].filas, anotaciones: v[5].filas }, archivo, idd).then(function (buf) {
          descargarArchivo(buf, archivo); liberarBoton(b);
          if (toma.estado !== 'cerrada') return avisoPaquete('Respaldo descargado', archivo, 'Tiene ' + cont.posiciones + ' posiciones. La toma sigue abierta: es una foto de este momento, no un cierre. Cuando cierres la toma, descárgalo otra vez.');
          // toma cerrada: el servidor coteja lo recibido; si coincide, queda anotado y se podrá archivar
          return api('registrarPaquete', { id: id, conteos: cont }).then(function (r) {
            if (r.ok) avisoPaquete('Respaldo descargado y registrado', archivo, 'Tiene ' + cont.posiciones + ' posiciones. Ábrelo y comprueba que está completo antes de archivar la toma.');
            else avisoPaquete('El respaldo se bajó, pero no quedó registrado', archivo, (r.mensaje || 'No se pudo registrar.') + ' Sin registro no se puede archivar la toma: descárgalo de nuevo.', true);
            return recargarTomas();
          });
        });
      }).catch(function (e) { liberarBoton(b); avisoPaquete('No se pudo crear el respaldo', '', (e && e.message) || 'Revisa tu conexión e inténtalo de nuevo.', true); });
    },
    toma: function (b) {                          // todo lo de una toma en un archivo de 7 hojas para el MAESTRO. NO es el respaldo: no se registra en el servidor y no habilita Archivar
      var id = b.dataset.id; ocupar(b, 'Preparando…');
      leerTomaCompleta(id).then(function (t) {
        var archivo = archivoToma('TOMA_', t.toma), idd = idDescarga();
        return armarToma(t.toma, t.posiciones, t.unidades, t.tiempos, archivo, idd, t.estados).then(function (buf) {
          descargarArchivo(buf, archivo); liberarBoton(b);
          avisoPaquete('TOMA descargada', archivo, 'Tiene ' + t.posiciones.length + ' posiciones y ' + t.unidades.length + ' unidades, en 6 hojas de datos listas para el MAESTRO. ' + (t.toma.estado !== 'cerrada'
            ? 'La toma sigue abierta: es una foto de este momento, no un cierre. Cuando cierres la toma, descárgala otra vez.'
            : 'La TOMA no reemplaza al respaldo: para poder archivar la toma, baja también el respaldo.'));
        });
      }).catch(function (e) { liberarBoton(b); avisoPaquete('No se pudo crear la TOMA', '', (e && e.message) || 'Revisa tu conexión e inténtalo de nuevo.', true); });
    },
    maestro: function (b) {                       // la plantilla MAESTRO ya armada con los datos de esta toma. NO es el respaldo: no se registra en el servidor y no habilita Archivar
      var id = b.dataset.id; ocupar(b, 'Preparando…');
      leerTomaCompleta(id).then(function (t) {
        var archivo = archivoToma('MAESTRO_', t.toma), idd = idDescarga();
        return armarMaestro(t.toma, t.posiciones, t.unidades, t.tiempos, archivo, idd, t.estados).then(function (buf) {
          descargarArchivo(buf, archivo); liberarBoton(b);
          avisoPaquete('MAESTRO descargado', archivo, 'Trae esta toma (' + t.posiciones.length + ' posiciones y ' + t.unidades.length + ' unidades) con las cuentas ya armadas. Ábrelo en Excel de escritorio y pulsa «Habilitar edición» para que calcule: hasta entonces el Dashboard se ve vacío. ' + (t.toma.estado !== 'cerrada'
            ? 'La toma sigue abierta: es una foto de este momento, no un cierre. Cuando cierres la toma, descárgalo otra vez.'
            : 'El MAESTRO no reemplaza al respaldo: para poder archivar la toma, baja también el respaldo.'));
        });
      }).catch(function (e) { liberarBoton(b); avisoPaquete('No se pudo crear el MAESTRO', '', (e && e.message) || 'Revisa tu conexión e inténtalo de nuevo.', true); });
    },
    pedirArchivar: function (b) {
      var t = (S.tomas || []).filter(function (x) { return x.id === b.dataset.id; })[0]; if (!t) return;
      // Decisión 74: recordatorio y archivar a mano. La app no puede saber si el archivo quedó bien guardado en la computadora, así que lo pregunta; después de archivar la TOMA y el MAESTRO ya no se pueden bajar.
      confirmar('Archivar «' + t.nombre + '»', 'Se borran de la nube las posiciones, los conteos, las unidades y las anotaciones de esta toma. Quedan su nombre, sus fechas, sus totales y su historial de eventos. No se puede deshacer, y después ya no se pueden bajar el respaldo, la TOMA ni el MAESTRO de esta toma.',
        'Archivar', 'archivar', t.id, '<div class="rec"><label><input type="checkbox" id="rec1"><span>Abrí el respaldo que bajé y comprobé que está completo.</span></label>' +
        '<label><input type="checkbox" id="rec2"><span>Guardé la TOMA o el MAESTRO de esta toma, porque después ya no se pueden bajar.</span></label></div>' +
        '<div class="campo"><label for="nomArch">Escribe el nombre de la toma para confirmar</label><input id="nomArch" autocomplete="off" autocapitalize="none" spellcheck="false"></div>');
    },
    archivar: function (b) {
      var r1 = $capa.querySelector('#rec1'), r2 = $capa.querySelector('#rec2');
      if (!r1 || !r2 || !r1.checked || !r2.checked) return mostrarError(null, 'Marca las dos casillas: son lo que evita perder datos.');
      var inp = $capa.querySelector('#nomArch'), nombre = inp ? inp.value : '';
      if (!nombre.trim()) return mostrarError(null, 'Escribe el nombre de la toma.');
      ocupar(b, 'Archivando…');
      api('archivarToma', { id: b.dataset.id, nombre: nombre }).then(function (r) {
        if (!r.ok) { liberarBoton(b); return mostrarError(null, r.mensaje || 'No se pudo archivar.'); }
        cerrarModal(); toast('Toma archivada.'); return recargarTomas();
      });
    },
    real: function (b) { abrirReal(b.dataset.id); },
    guardarReal: function (b) {
      var g = function (id) { var x = $capa.querySelector('#' + id); return x ? x.value.trim() : ''; };
      var fila = b.dataset.id, e = entradaDe(fila), lr = g('rlr').toUpperCase(), vr = g('rvr'), o = g('rob2');
      if (!e || e.v || e.c < 1) return mostrarError(null, 'Primero escribe la cantidad de esta posición.');
      if (vr && (!/^\d{4}-\d{2}-\d{2}$/.test(vr) || diasHasta(vr) === null)) return mostrarError(null, 'Escribe el vencimiento con día, mes y año.');
      if (vr && vencCorto(vr) && (o || e.o || '').length < 3) { var w = $capa.querySelector('#rob'); if (w) w.hidden = false; return mostrarError(null, 'Ese vencimiento es menor a ' + DIAS_ALERTA + ' días o ya venció: escribe una observación.'); }
      cerrarModal(); ponerConteo(fila, e.c, 0, { lr: lr, vr: vr, o: o || undefined, mantener: true });
    },
    guardarReg: function (b) {
      leerRegistro(); var fila = b.dataset.id, n = /^\d{1,6}$/.test(REG.c) ? parseInt(REG.c, 10) : 0;
      if (!/^[A-Za-z0-9]{6}$/.test(REG.cod)) return mostrarError(null, 'El código del artículo debe tener 6 caracteres, letras o números.');
      if (REG.lot.length > 30) return mostrarError(null, 'El lote puede tener hasta 30 caracteres.');
      if (REG.vc && (!/^\d{4}-\d{2}-\d{2}$/.test(REG.vc) || diasHasta(REG.vc) === null)) return mostrarError(null, 'Escribe el vencimiento con día, mes y año.');   // lote y vencimiento son opcionales
      if (n < 1) return mostrarError(null, 'La cantidad debe ser mayor a 0.');
      var corto = vencCorto(REG.vc); if (corto && REG.o.length < 3) { var w = $capa.querySelector('#robsw'); if (w) w.hidden = false; return mostrarError(null, 'Vence en menos de ' + DIAS_ALERTA + ' días o ya venció: escribe una observación.'); }
      cerrarModal(); ponerConteo(fila, n, 0, { cod: REG.cod, lot: REG.lot, vc: REG.vc, o: corto ? REG.o : '' });
      var i = document.querySelector('input[data-q="' + fila + '"]'); if (i) i.value = String(n);
    },
    salirApp: function () { SALIENDO = true; cerrarModal(); flush(true); history.go(-2); setTimeout(function () { try { window.close(); } catch (e) {} SALIENDO = false; }, 700); },
    salir: function (ya) {
      var p = pendientes().length;
      if (p && ya !== true) { modal('<h3>Tienes conteos sin enviar</h3><p>' + p + (p === 1 ? ' conteo todavía no llegó' : ' conteos todavía no llegaron') + ' al servidor. Si sales ahora quedan guardados en este celular y se enviarán cuando ingreses de nuevo con tu usuario.</p><div id="msg"></div><div class="botones"><button class="btn gr" data-a="cerrarModal">Cancelar</button><button class="btn rel" data-a="enviarYSalir">Enviar ahora</button></div><div style="margin-top:10px"><button class="btn pel ancho" data-a="salirYa">Salir sin enviar</button></div>'); return; }
      cerrarModal(); var t = S.ses && S.ses.token; api('logout', { token: t }).then(function () {}); S.aviso = ''; salirLocal(); CM = {}; },
    menu: function () {
      modal('<h3>' + esc(S.ses.usuario) + '</h3><p>' + esc(S.ses.rol) + ' · versión ' + VERSION + '</p><div style="display:flex;flex-direction:column;gap:10px"><button class="btn gr ancho" data-a="irPin">Cambiar mi PIN</button><button class="btn gr ancho" data-a="avisoDatos">Qué guarda esta app sobre ti</button><button class="btn pel ancho" data-a="salir">Cerrar sesión</button><button class="btn gr ancho" data-a="cerrarModal">Cerrar</button></div>');
    },
    // Aviso a quien cuenta (Ley 29733): qué guarda la app sobre él. La redacción la aprueban Daniel y la empresa; no afirma nada legal ni reemplaza el aviso formal de la empresa.
    // Hechos comprobados en el código: la cámara solo lee el código de barras (no guarda ni envía imágenes), no hay GPS ni datos del dispositivo, el ajustador y el administrador ven quién contó cada posición,
    // y a los otros contadores la lista les muestra quién tiene tomado un pasillo. Se abre también sin haber ingresado (pantalla de ingreso).
    avisoDatos: function () {
      modal('<h3>Qué guarda esta app sobre ti</h3><p>BenitoStock lleva el registro del inventario. Para eso guarda esto cuando cuentas:</p>' +
        '<ul class="qg"><li>Tu usuario y la hora de tu último ingreso.</li>' +
        '<li>Por cada posición que cuentas: la cantidad, el lote y el vencimiento si los anotas, y la hora de tu celular y la del servidor. Si cambias un conteo, también quedan las versiones anteriores.</li>' +
        '<li>Cuándo tomas y cierras cada pasillo, torre o lista.</li></ul>' +
        '<p>Con esas horas se calcula cuánto tarda cada pasillo y el tiempo entre un guardado y el siguiente.</p>' +
        '<p><b>No guarda</b> tu ubicación ni fotos ni video: la cámara solo lee el código de barras en tu celular.</p>' +
        '<p>Lo ven el administrador y el ajustador del pasillo, que saben quién contó cada posición. Los otros contadores solo ven quién tiene tomado cada pasillo.</p>' +
        '<div class="botones"><button class="btn rel" data-a="cerrarModal">Entendido</button></div>');
    },
    irPin: function () { cerrarModal(); S.vista = 'pin'; render(); },

    pedirTomar: function (b) { var u = unidadPorId(b.dataset.id); confirmar('¿Tomar ' + nombreUnidad(u) + '?', 'Quedará bloqueado para los demás operarios. Solo el administrador puede liberarlo.', 'Tomar', 'tomar', b.dataset.id); },
    tomar: function (b) {
      var id = b.dataset.id; ocupar(b, 'Tomando…');
      api('tomarUnidad', { id: id }).then(function (r) {
        if (!r.ok) { liberarBoton(b); if ($capa.className === 'on') mostrarError(null, r.mensaje); else toast(r.mensaje); if (r.error !== 'red') cargarUnidades(true); return; }
        cerrarModal(); abrirConteo(id);
      });
    },
    pedirLiberar: function (b) {
      var u = unidadPorId(b.dataset.id);
      confirmar('Liberar ' + nombreUnidad(u), 'Estaba en conteo con ' + (u && u.operador) + '. Escribe el motivo; queda en el historial.', 'Liberar', 'liberar', b.dataset.id,
        '<div class="campo"><label for="mot">Motivo</label><input id="mot" autocomplete="off"></div>');
    },
    liberar: function (b) {
      var mot = ($capa.querySelector('#mot') || {}).value || ''; ocupar(b, 'Liberando…');
      api('liberarUnidad', { id: b.dataset.id, motivo: mot }).then(function (r) {
        if (!r.ok) { liberarBoton(b); return mostrarError(null, r.mensaje); }
        cerrarModal(); toast('Unidad liberada.'); cargarUnidades();
      });
    },
    pedirCerrar: function () {
      var d = CT.datos, u = d && d.unidad; if (!u) return;
      var faltan = d.filas.length - contadas(d.filas), nom = etq(u).corto;
      if (faltan > 0) modal('<h3>Faltan ' + faltan + ' posiciones</h3><p>Si cierras ' + nom + ' ahora, esas posiciones quedan sin contar y ya no podrás cambiar nada. Solo el administrador puede reabrirlo.</p><div id="msg"></div><div class="botones"><button class="btn gr" data-a="cerrarModal">Seguir contando</button><button class="btn pel" data-a="cerrarUnidad" data-f="1">Cerrar igual</button></div>');
      else modal('<h3>¿Cerrar ' + nom + '?</h3><p>Contaste todas las posiciones. Después de cerrar ya no podrás cambiarlas; solo el administrador puede reabrirlo.</p><div id="msg"></div><div class="botones"><button class="btn gr" data-a="cerrarModal">Cancelar</button><button class="btn rel" data-a="cerrarUnidad" data-f="0">Cerrar</button></div>');
    },
    cerrarUnidad: function (b) {
      var id = S.unidadActual, forzar = b.dataset.f === '1'; ocupar(b, 'Enviando…');
      flush(true).then(function () {
        if (pendientes().filter(function (e) { return e.unidad === id; }).length) { liberarBoton(b); return mostrarError(null, 'No se pudo enviar todo lo contado. Revisa tu señal e inténtalo de nuevo.'); }
        return api('cerrarUnidad', { id: id, forzar: forzar }).then(function (r) {
          if (r.error === 'faltan_posiciones') { liberarBoton(b); return modal('<h3>Faltan ' + r.faltan + ' posiciones</h3><p>El servidor cuenta ' + r.faltan + ' de ' + r.total + ' sin contar. Si cierras ahora quedan sin contar.</p><div id="msg"></div><div class="botones"><button class="btn gr" data-a="cerrarModal">Seguir contando</button><button class="btn pel" data-a="cerrarUnidad" data-f="1">Cerrar igual</button></div>'); }
          if (!r.ok) { liberarBoton(b); return mostrarError(null, r.mensaje); }
          cerrarModal(); toast('Unidad cerrada.'); CT.udc = null; CT.datos = null; S.vista = 'home'; render(); cargarSegunVista();
        });
      });
    },
    pedirCerrarAdm: function (b) {
      var u = unidadPorId(b.dataset.id);
      confirmar('Cerrar ' + nombreUnidad(u), 'Lo cierras en nombre de ' + (u && u.operador) + '. Ya no podrá cambiar sus conteos, salvo que la reabras.', 'Cerrar', 'cerrarAdm', b.dataset.id);
    },
    cerrarAdm: function (b) {
      ocupar(b, 'Cerrando…');
      api('cerrarUnidad', { id: b.dataset.id, forzar: b.dataset.f === '1' }).then(function (r) {
        if (r.error === 'faltan_posiciones') { liberarBoton(b); return modal('<h3>Faltan ' + r.faltan + ' de ' + r.total + ' posiciones</h3><p>Si la cierras así, esas posiciones quedan sin contar.</p><div id="msg"></div><div class="botones"><button class="btn gr" data-a="cerrarModal">Cancelar</button><button class="btn pel" data-a="cerrarAdm" data-f="1" data-id="' + esc(b.dataset.id) + '">Cerrar igual</button></div>'); }
        if (!r.ok) { liberarBoton(b); return mostrarError(null, r.mensaje); }
        cerrarModal(); toast('Unidad cerrada.'); cargarSegunVista();
      });
    },
    // Decisión 83: un pasillo liberado a medias se cierra con lo contado para poder ajustarlo; lo demás queda «Sin contar».
    tomarCruce: function (b) { api('tomarCruce', { codigo: b.dataset.id }).then(function (r) { toast(r.ok ? 'Cruce tomado: es tuyo.' : r.mensaje); cargarCruces(); }); },
    marcarCruce: function (b) {
      var e = b.dataset.e;
      api('marcarCruce', { codigo: b.dataset.id, estado: e }).then(function (r) { toast(r.ok ? (e === 'Movido' ? 'Cruce marcado como movido.' : e === 'Pendiente' ? 'Cruce de nuevo pendiente.' : 'Marcado: no es cruce.') : r.mensaje); cargarCruces(); });
    },
    pedirCerrarContado: function (b) {
      var u = unidadPorId(b.dataset.id), h = S.av && S.av.contadas ? (S.av.contadas[b.dataset.id] || 0) : 0;
      confirmar('Cerrar ' + nombreUnidad(u) + ' con lo contado', 'Tiene ' + h + ' de ' + (u && u.filas) + ' posiciones contadas. Las demás quedan sin contar. Después lo tomas en Ajuste. Si luego falta contar el resto, libera el ajuste y reabre el pasillo.', 'Cerrar con lo contado', 'cerrarContado', b.dataset.id);
    },
    cerrarContado: function (b) {
      ocupar(b, 'Cerrando…');
      api('cerrarUnidad', { id: b.dataset.id, forzar: true }).then(function (r) {
        if (!r.ok) { liberarBoton(b); return mostrarError(null, r.mensaje); }
        cerrarModal(); toast('Pasillo cerrado con lo contado. Ya puedes tomarlo en Ajuste.'); cargarSegunVista();
      });
    },
    pedirReabrir: function (b) {
      var u = unidadPorId(b.dataset.id);
      confirmar('Reabrir ' + nombreUnidad(u), 'Vuelve a ' + (u && u.operador) + ' con los conteos como estaban. Escribe el motivo; queda en el historial.', 'Reabrir', 'reabrir', b.dataset.id,
        '<div class="campo"><label for="mot">Motivo</label><input id="mot" autocomplete="off"></div>');
    },
    reabrir: function (b) {
      var mot = ($capa.querySelector('#mot') || {}).value || ''; ocupar(b, 'Reabriendo…');
      api('reabrirUnidad', { id: b.dataset.id, motivo: mot }).then(function (r) {
        if (!r.ok) { liberarBoton(b); return mostrarError(null, r.mensaje); }
        cerrarModal(); toast('Unidad reabierta.'); cargarSegunVista();
      });
    },
    verCambios: function (b) {
      api('cambiosUnidad', { id: b.dataset.id }).then(function (r) {
        if (!r.ok) return toast(r.mensaje);
        var h = !r.cambios.length ? '<p>Nadie ha corregido posiciones en esta unidad.</p>' : '<div style="max-height:50vh;overflow:auto;margin-bottom:6px">' + r.cambios.map(function (c) {
          return '<div class="fila" style="padding:8px 0;align-items:flex-start"><div class="info"><div class="nom">UDC ' + esc(c.udc) + ' · ' + esc(c.pos) + '</div>' + c.versiones.map(function (v) {
            return '<div class="det">' + esc(fecha(v.ts)) + ' · ' + esc(v.usuario) + ': <b>' + (v.vacia ? 'Vacía' : v.cantidad) + '</b>' + (v.obs ? ' · ' + esc(v.obs) : '') + '</div>'; }).join('') + '</div></div>'; }).join('') + '</div>';
        modal('<h3>Cambios · ' + esc(r.unidad) + '</h3><p>' + (r.total ? r.total + ' posición(es) corregida(s). Se muestran todas las versiones, de la primera a la última.' : 'Sin correcciones.') + '</p>' + h + '<div class="botones"><button class="btn rel" data-a="cerrarModal">Listo</button></div>');
      });
    },
    pedirCerrarToma: function () {
      confirmar('¿Cerrar la toma?', 'Nadie podrá seguir contando. Si quieres sumar más pasillos sin parar a nadie, usa Agregar a la toma. Lo contado se conserva en el servidor.', 'Cerrar toma', 'cerrarToma');
    },
    cerrarToma: function (b) {
      ocupar(b, 'Cerrando…');
      api('cerrarToma', { forzar: b.dataset.f === '1' }).then(function (r) {
        if (r.error === 'hay_en_conteo') { liberarBoton(b); return modal('<h3>Hay ' + r.cantidad + ' unidad(es) en conteo</h3><p>' + r.en_conteo.map(function (x) { return esc(x.nombre) + ' (' + esc(x.operador) + ')'; }).join(', ') + '. Si cierras la toma, esos contadores no podrán enviar más conteos.</p><div id="msg"></div><div class="botones"><button class="btn gr" data-a="cerrarModal">Cancelar</button><button class="btn pel" data-a="cerrarToma" data-f="1">Cerrar igual</button></div>'); }
        if (!r.ok) { liberarBoton(b); return mostrarError(null, r.mensaje); }
        cerrarModal(); toast('Toma cerrada.'); S.datos = null; S.av = null; S.informe = null; S.adminTab = 'carga'; render(); cargarUnidades();
      });
    },
    borrarPegado: function (b) { if (b.dataset.id === 'pegadoBarras') S.pegadoBarras = ''; else { S.pegado = ''; S.informe = null; } renderConScroll(); },
    agregarCatalogo: function (b) {
      ocupar(b, 'Agregando…');
      api('agregarBarras', { texto: S.pegadoBarras }).then(function (r) {
        liberarBoton(b); if (!r.ok) return toast(r.mensaje || 'No se pudo agregar al catálogo.');
        S.pegadoBarras = ''; renderConScroll();
        toast('Catálogo actualizado: ' + r.nuevos + ' nuevos, ' + r.actualizados + ' completados. Ahora hay ' + r.articulos + ' artículos.');
        var cx = htmlCompletados(r.avisos);
        if (r.barras_repetidas || cx) modal((r.barras_repetidas ? '<h3>' + r.barras_repetidas + ' código(s) de barra repetido(s)</h3><p>Hay códigos de barra que quedaron en dos artículos distintos. Al escanearlos, la app podría mostrar el artículo equivocado. Revisa el catálogo en tu Excel y vuelve a agregar los corregidos.</p>' : '') +
          (cx ? '<h3>Códigos corregidos</h3><div class="aviso">' + cx + '</div>' : '') + '<div class="botones"><button class="btn amb" data-a="cerrarModal">Entendido</button></div>', true);
      });
    },
    pedirReemplazarCatalogo: function () {
      modal('<h3>¿Reemplazar todo el catálogo?</h3><p>Se borra el catálogo que está guardado y queda solo lo que pegaste (' + (S.pegadoBarras.split('\n').length - 1) + ' líneas aprox.). Si solo tienes códigos nuevos, usa <b>Agregar al catálogo</b>.</p><div class="botones"><button class="btn gr" data-a="cerrarModal">Cancelar</button><button class="btn pel" data-a="reemplazarCatalogo">Reemplazar todo</button></div>');
    },
    reemplazarCatalogo: function (b) {
      ocupar(b, 'Reemplazando…');
      api('cargarBarras', { texto: S.pegadoBarras }).then(function (r) {
        if (!r.ok) { liberarBoton(b); return mostrarError(null, r.mensaje || 'No se pudo reemplazar el catálogo.'); }
        cerrarModal(); S.pegadoBarras = ''; renderConScroll(); toast('Catálogo reemplazado: ' + r.articulos + ' artículos.');
      });
    },
    validar: function () {
      if (!S.pegado) return toast('Primero pega los datos.');
      S.ocupado = true; S.informe = null; render();
      api('validarDatos', { texto: S.pegado, barras: S.pegadoBarras, modo: S.modoCarga }).then(function (r) {
        S.ocupado = false;
        if (r.ok === false && !r.informe) { toast(r.mensaje || 'No se pudo validar.'); } else S.informe = r;
        render();
      });
    },
    pedirAbrir: function () {
      var i = S.informe.informe; confirmar('¿Abrir la toma?', i.unidades_conteo + ' unidades y ' + i.filas_leidas + ' filas quedarán disponibles para los contadores.', 'Abrir toma', 'abrir');
    },
    abrir: function (b) {
      ocupar(b, 'Abriendo…');
      api('abrirToma', { texto: S.pegado, barras: S.pegadoBarras, nombre: S.nombreToma, modo: S.modoCarga }).then(function (r) {
        if (!r.ok) { liberarBoton(b); return mostrarError(null, r.mensaje); }
        cerrarModal(); S.informe = null; S.pegado = ''; S.pegadoBarras = ''; S.nombreToma = ''; toast('Toma abierta: ' + r.unidades + ' unidades.'); S.adminTab = 'avance'; S.datos = null; render(); cargarUnidades(); avisoCompletados(r);
      });
    },
    pedirAgregar: function () {
      var pv = S.informe && S.informe.previa; if (!pv) return;
      confirmar('¿Agregar a la toma?', pv.nuevas + ' unidades nuevas (' + pv.filas_nuevas + ' posiciones)' + (pv.actualizar ? ' y ' + pv.actualizar + ' pendientes actualizadas' : '') + '. Los contadores que ya están contando no pierden nada.', 'Agregar', 'agregar');
    },
    agregar: function (b) {
      ocupar(b, 'Agregando…');
      api('agregarAToma', { texto: S.pegado, barras: S.pegadoBarras, modo: S.modoCarga }).then(function (r) {
        if (!r.ok) { liberarBoton(b); return mostrarError(null, r.mensaje); }
        cerrarModal(); S.informe = null; S.pegado = ''; S.pegadoBarras = ''; toast(r.sin_cambios ? 'No había nada nuevo.' : 'Agregadas ' + r.nuevas + ' unidades' + (r.actualizadas ? ' y actualizadas ' + r.actualizadas : '') + '.'); S.adminTab = 'avance'; S.datos = null; render(); cargarUnidades(); cargarSegunVista(); avisoCompletados(r);
      });
    },
    nuevoUsuario: function () {
      modal('<h3>Nuevo usuario</h3><p>Se crea con un PIN temporal que cambiará en su primer ingreso.</p><form data-f="nuevo"><div class="campo"><label for="nu">Usuario</label><input id="nu" name="usuario" autocapitalize="none" autocomplete="off" required></div>' +
        '<div class="campo" style="margin-top:12px"><label for="nr">Rol</label><select id="nr" name="rol"><option value="contador">Contador</option><option value="ajustador">Ajustador</option><option value="administrador">Administrador</option></select></div>' +
        '<div id="msg"></div><div class="botones"><button class="btn gr" type="button" data-a="cerrarModal">Cancelar</button><button class="btn rel" type="submit">Crear</button></div></form>');
    },
    pedirReset: function (b) { confirmar('¿Generar un PIN nuevo para ' + b.dataset.id + '?', 'Se anula su PIN actual y se genera uno temporal que deberá cambiar al entrar.', 'Generar PIN', 'reset', b.dataset.id); },
    reset: function (b) {
      ocupar(b, 'Generando…');
      api('resetearPin', { usuario: b.dataset.id }).then(function (r) { if (!r.ok) { liberarBoton(b); return mostrarError(null, r.mensaje); } mostrarPin(r.usuario, r.pin_temporal); cargarSegunVista(); });
    },
    desbloquear: function (b) { api('desbloquearUsuario', { usuario: b.dataset.id }).then(function (r) { toast(r.ok ? 'Usuario desbloqueado.' : r.mensaje); cargarSegunVista(); }); },
    activar: function (b) { api('activarUsuario', { usuario: b.dataset.id, activo: b.dataset.v === '1' }).then(function (r) { toast(r.ok ? (b.dataset.v === '1' ? 'Usuario activado.' : 'Usuario desactivado.') : r.mensaje); cargarSegunVista(); }); }
  };
  function mostrarPin(usuario, pin) {
    modal('<h3>PIN temporal de ' + esc(usuario) + '</h3><p>Entrégaselo en persona. No se vuelve a mostrar y debe cambiarlo al entrar.</p><div class="pinbox" aria-label="PIN temporal">' + esc(pin) + '</div><div class="botones"><button class="btn rel" data-a="cerrarModal">Listo</button></div>', true);
  }

  document.addEventListener('click', function (e) {
    var b = e.target.closest('[data-a]'); if (!b || b.disabled) return;
    var f = ACC[b.dataset.a]; if (f) { e.preventDefault(); f(b); }
  });
  document.addEventListener('submit', function (e) {
    var f = e.target.closest('form[data-f]'); if (!f) return; e.preventDefault();
    var tipo = f.dataset.f, v = {}; new FormData(f).forEach(function (val, k) { v[k] = String(val).trim(); });
    var btn = f.querySelector('button[type=submit]');
    function ocupar(x) { if (btn) { btn.disabled = x; } }
    if (tipo === 'login') {
      if (!v.usuario || !v.pin) return mostrarError(null, 'Escribe tu usuario y tu PIN.');
      ocupar(true);
      api('login', { usuario: v.usuario, pin: v.pin }).then(function (r) {
        ocupar(false);
        if (!r.ok) return mostrarError(null, r.mensaje || 'No se pudo ingresar.');
        S.aviso = ''; S.ses = { token: r.token, usuario: r.usuario, rol: r.rol, vence: r.vence, debe: !!r.debe_cambiar_pin }; guardarSesion(); entrar();
      });
    } else if (tipo === 'pin') {
      if (!/^\d{6,10}$/.test(v.nuevo || '')) return mostrarError(null, 'El PIN nuevo debe tener de 6 a 10 dígitos.');
      if (v.nuevo !== v.rep) return mostrarError(null, 'Los dos PIN nuevos no coinciden.');
      ocupar(true);
      api('cambiarPin', { pinActual: v.actual, pinNuevo: v.nuevo }).then(function (r) {
        ocupar(false); if (!r.ok) return mostrarError(null, r.mensaje);
        S.ses.debe = false; guardarSesion(); toast('PIN cambiado.'); S.vista = 'home'; render(); cargarSegunVista();
      });
    } else if (tipo === 'nuevo') {
      if (!v.usuario) return mostrarError(null, 'Escribe el nombre de usuario.');
      ocupar(true);
      api('crearUsuario', { usuario: v.usuario, rol: v.rol }).then(function (r) {
        ocupar(false); if (!r.ok) return mostrarError(null, r.mensaje); mostrarPin(r.usuario, r.pin_temporal); cargarSegunVista();
      });
    } else if (tipo === 'hist') { S.filtroHist = v.q || ''; buscarHistorial(); }
  });
  window.addEventListener('online', function () { S.online = true; renderFondo(); flush(true).then(function () { if (S.ses && S.vista === 'contar' && CT.fuera && $capa.className !== 'on') cargarConteo(); }); if (S.ses && S.vista === 'home') cargarSegunVista(true); });
  var tq = {}, tp;
  document.addEventListener('input', function (e) {
    var t = e.target; if (!t.matches) return;
    if (t.matches('#nombreToma')) { S.nombreToma = t.value; return; }
    if (!t.matches('textarea#pegado, textarea#pegadoBarras')) return;
    clearTimeout(tp); tp = setTimeout(function () { if (t.value.trim()) { S[t.id] = t.value; S.informe = null; renderConScroll(); } }, 500);
  });
  document.addEventListener('input', function (e) { var i = e.target; if (!i.matches || !i.matches('input[data-q]')) return; clearTimeout(tq[i.dataset.q]); tq[i.dataset.q] = setTimeout(function () { if (document.body.contains(i)) leerCantidad(i); }, 800); });
  document.addEventListener('change', function (e) { var i = e.target; if (!i.matches || !i.matches('input[data-q]')) return; clearTimeout(tq[i.dataset.q]); leerCantidad(i); });
  document.addEventListener('keydown', function (e) {
    var i = e.target; if (e.key !== 'Enter' || !i.matches || !i.matches('input[data-q]')) return; e.preventDefault();
    clearTimeout(tq[i.dataset.q]); leerCantidad(i);
    var todos = [].slice.call(document.querySelectorAll('input[data-q]')).filter(function (x) { return x.offsetParent !== null; }), p = todos.indexOf(i);
    if (todos[p + 1]) { todos[p + 1].focus(); todos[p + 1].select(); } else i.blur();
  });
  document.addEventListener('input', function (e) {
    var i = e.target; if (!i || !i.id) return;
    if (i.id === 'rk') { var d = document.getElementById('rdesc'); if (d) d.innerHTML = descReg(i.value.trim().toUpperCase()); }
    if (i.id === 'rv') { var w = document.getElementById('robsw'); if (w) w.hidden = !vencCorto(i.value); }
  });
  document.addEventListener('change', function (e) {
    var i = e.target; if (!i || !i.matches || !i.matches('select[data-vivo]')) return;
    if (i.dataset.vivo === 'cont') S.vivoCont = i.value;
    else if (i.dataset.vivo === 'nave') { S.vivoNave = i.value; S.vivoPas = ''; }   // al cambiar de nave el pasillo elegido ya no vale
    else S.vivoPas = i.value;
    renderConScroll();
  });
  // refresco de «En vivo» cada 15 s (solo con la pantalla visible y sin ventanas abiertas)
  setInterval(function () { if (!document.hidden && S.ses && S.ses.rol === 'administrador' && S.vista === 'home' && S.adminTab === 'vivo' && $capa.className !== 'on' && !S.ocupado) cargarSegunVista(true); }, 15000);
  // pantalla del ajustador: casillas de reconteo, estado y observación, y fila elegida
  document.addEventListener('change', function (e) {
    var i = e.target; if (S.vista !== 'ajuste' || !AJ.datos || !i.matches) return;
    if (i.matches('input[data-vc]')) { AJ.verCompletos = i.checked; var rv = document.getElementById('ajrec'); if (rv) rv.innerHTML = ajRecuento(AJ.datos); return; }
    if (i.matches('input[data-k]')) { AJ.sel[i.dataset.k] = i.checked; var rc = document.getElementById('ajrec'); if (rc) rc.innerHTML = ajRecuento(AJ.datos); return; }
    var id = i.dataset.e || i.dataset.o; if (!id) return;
    var f = AJ.datos.filas.filter(function (x) { return x.id === id; })[0]; if (!f) return;
    if (i.dataset.e) f.estado = i.value || null; else f.obs = i.value.trim();
    api('anotarAjustes', { items: [{ fila: id, estado: f.estado || '', obs: f.obs || '' }] }).then(function (r) { if (!r.ok) { toast(r.mensaje || 'No se pudo guardar la anotación.'); cargarAjuste(); } });
  });
  document.addEventListener('click', function (e) {
    if (S.vista !== 'ajuste' || !AJ.datos) return;
    var tr = e.target.closest ? e.target.closest('tr[data-fila]') : null; if (!tr || e.target.closest('input,select,button')) return;
    AJ.cur = tr.dataset.fila; document.querySelectorAll('tr.sel').forEach(function (x) { x.classList.remove('sel'); }); tr.classList.add('sel');
    var p = document.getElementById('ajdet'); if (p) p.innerHTML = ajDetalle(AJ.datos);
  });
  setInterval(function () { if (!document.hidden && S.ses && S.vista === 'ajuste' && $capa.className !== 'on') cargarAjuste(true); }, (CFG.REFRESCO_SEG || 20) * 1000);
  document.addEventListener('visibilitychange', function () { if (document.hidden) flush(true); });
  window.addEventListener('pagehide', function () { flush(true); });
  window.addEventListener('offline', function () { S.online = false; renderFondo(); });

  // actualización automática de la lista (solo con la pantalla visible y sin ventanas abiertas)
  setInterval(function () {
    if (document.hidden || !S.ses || S.vista !== 'home' || $capa.className === 'on' || S.ocupado) return;
    if (S.ses.rol === 'administrador' && (S.adminTab === 'usuarios' || S.adminTab === 'historial' || S.adminTab === 'carga')) return;
    cargarUnidades(true);
  }, (CFG.REFRESCO_SEG || 20) * 1000);
  document.addEventListener('visibilitychange', function () { if (!document.hidden && S.ses && S.vista === 'home') cargarSegunVista(true); });

  // ---------- botón "atrás" del celular ----------
  // Atrás sube un nivel dentro de la app. Solo en la pantalla principal pregunta si de verdad quieres salir.
  var SALIENDO = false;
  function textoSalida() {
    var mias = (S.datos && S.datos.unidades ? S.datos.unidades : []).filter(function (u) { return u.mia; }), p = pendientes().length, t = [];
    if (mias.length) t.push('Tienes <b>' + mias.map(function (u) { return esc(nombreUnidad(u)); }).join('</b> y <b>') + '</b> en conteo, sin cerrar.');
    if (p) t.push('Hay <b>' + p + '</b> conteo' + (p === 1 ? '' : 's') + ' sin enviar; se enviarán cuando vuelvas a abrir la app con tu usuario.');
    return t.length ? t.join(' ') + ' ¿Seguro que quieres salir?' : '¿Seguro que quieres salir de la aplicación?';
  }
  function preguntarSalida() {
    modal('<h3>¿Salir de la aplicación?</h3><p>' + (S.ses ? textoSalida() : '¿Seguro que quieres salir?') + '</p><div class="botones"><button class="btn rel" data-a="quedarme">Quedarme</button><button class="btn gr" data-a="salirApp">Salir</button></div>', true);
  }
  function alAtras() {
    if ($capa.className === 'on') { cerrarModal(); return; }
    if (!S.ses) return preguntarSalida();
    if (S.vista === 'contar' || S.vista === 'ajuste') return ACC.atras();
    if (S.vista === 'pin') { if (S.ses.debe) { toast('Primero cambia tu PIN.'); return; } S.vista = 'home'; render(); cargarSegunVista(); return; }
    if (S.ses.rol === 'administrador' && S.adminTab !== 'avance') { S.adminTab = 'avance'; S.errCarga = ''; render(); cargarSegunVista(); return; }
    preguntarSalida();
  }
  try {
    if (!(history.state && history.state.n === 'app')) { history.replaceState({ n: 'base' }, ''); history.pushState({ n: 'app' }, ''); }
    window.addEventListener('popstate', function () {
      if (SALIENDO) return;
      if (!(history.state && history.state.n === 'app')) { try { history.pushState({ n: 'app' }, ''); } catch (e) {} alAtras(); }
    });
  } catch (e) {}

  // ---------- arranque ----------
  try { var g = ls('ses2'); if (g) { var o = JSON.parse(g); if (o && o.token && new Date(o.vence).getTime() > Date.now()) S.ses = o; } } catch (e) {}
  if (S.ses) entrar(); else render();
  if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost')) navigator.serviceWorker.register('sw.js').catch(function () {});
})();
