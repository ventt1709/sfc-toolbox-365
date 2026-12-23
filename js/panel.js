/* SFC Toolbox 365 - partes del panel lateral que comparten PowerPoint y Excel: avisos, pestañas, inicio de sesión, cuenta y paleta. */
(function () {
  "use strict";
  const SFC = window.SFC;
  const $ = (id) => document.getElementById(id);
  const el = (tag, attrs, texto) => {
    const e = document.createElement(tag);
    if (attrs) for (const k in attrs) e.setAttribute(k, attrs[k]);
    if (texto != null) e.textContent = texto;
    return e;
  };
  /** Como el, pero con HTML propio (SVG que dibuja el toolbox, nunca texto que venga de otra persona). */
  const elHtml = (tag, attrs, html) => { const e = el(tag, attrs); e.innerHTML = html; return e; };
  const P = (SFC.Panel = { $, el, elHtml, tabActual: null });
  let op = {};

  // ---------------------------------------------------------------- avisos
  let tAviso = null;
  SFC.onMensaje = function (texto, tipo) {
    const a = $("aviso");
    a.textContent = texto;
    a.className = "aviso " + (tipo || "info");
    clearTimeout(tAviso);
    tAviso = setTimeout(() => a.classList.add("oculto"), tipo === "error" ? 7000 : 3500);
  };

  // ---------------------------------------------------------------- pestañas
  P.mostrarTab = function (nombre) {
    if (!SFC.licenciaActiva() && !(nombre === "cuenta" && SFC.sesion())) return P.mostrarLogin();
    if (!$("tab-" + nombre)) nombre = op.inicial;
    P.tabActual = nombre;
    $("login").classList.add("oculto");
    document.querySelectorAll(".pag").forEach((p) => p.classList.toggle("oculto", p.id !== "tab-" + nombre));
    document.querySelectorAll("#tabs button").forEach((b) => b.classList.toggle("on", b.dataset.tab === nombre));
    if (nombre === "cuenta") pintarCuenta();
    if (op.alMostrar) op.alMostrar(nombre);
  };
  P.mostrarLogin = function () {
    P.tabActual = null;
    document.querySelectorAll(".pag").forEach((p) => p.classList.add("oculto"));
    $("login").classList.remove("oculto");
  };

  // ---------------------------------------------------------------- inicio de sesión y cuenta
  const HTML_LOGIN = `
    <div class="card">
      <h3>Inicia sesión</h3>
      <p class="nota">Usa tu cuenta de SFC Toolbox.</p>
      <label>Correo<input id="logEmail" type="email" autocomplete="username" autocapitalize="off" /></label>
      <label>Contraseña<input id="logClave" type="password" autocomplete="current-password" /></label>
      <button class="prim" id="logEntrar">Entrar</button>
      <div class="nota" id="logMsg" role="status"></div>
      <p class="nota">¿No tienes cuenta u olvidaste la contraseña? <a href="https://sfc-toolbox.pages.dev/cuenta/" target="_blank" rel="noopener">Ir a la web</a></p>
    </div>`;
  const HTML_CUENTA = `
    <div class="card">
      <h3>Cuenta</h3>
      <div id="ctaInfo" class="nota"></div>
      <div class="fila"><button id="ctaRevisar">Revisar suscripción</button><button id="ctaSalir">Cerrar sesión</button></div>
    </div>
    <div class="card">
      <h3>Colores propios</h3>
      <p class="nota">Opcional. Pega aquí un Colores.txt para usar tu propia paleta en vez de la de tu empresa. Déjalo vacío para usar la de la empresa.</p>
      <textarea id="ctaColores" rows="8" spellcheck="false" aria-label="Colores propios"></textarea>
      <label>Color principal <input id="ctaPrincipal" maxlength="7" placeholder="06313D" /></label>
      <button id="ctaGuardarColores">Guardar</button>
    </div>`;

  function pintarCabecera() {
    const s = SFC.sesion(), l = SFC.licencia();
    $("cabSub").textContent = s ? s.email + (l.empresaNombre || l.empresa ? " · " + (l.empresaNombre || l.empresa) : "") : "Sin sesión";
    $("cabAvatar").textContent = s ? s.email[0].toUpperCase() : "?";
  }

  function pintarCuenta() {
    const s = SFC.sesion(), l = SFC.licencia(), info = $("ctaInfo");
    info.textContent = "";
    const lineas = s ? ["Sesión: " + s.email, "Empresa: " + (l.empresaNombre || l.empresa || "-"), SFC.estadoTexto()].concat(l.admin ? ["Administrador de la biblioteca"] : []) : ["Sin sesión."];
    lineas.forEach((t) => info.appendChild(el("div", null, t)));
    $("ctaColores").value = SFC.leer("coloresPropios", "");
    $("ctaPrincipal").value = SFC.colorPrincipal();
    const v = $("ctaVersion"), d = (Office.context.diagnostics) || {};
    v.textContent = "";
    [`SFC Toolbox 365 v${SFC.VERSION}`, `${SFC.APP} ${d.version || ""} (${d.platform || "?"})`,
      "Funciones: " + op.versiones.map((x) => x + (SFC.has(x) ? " ✓" : " ✗")).join(" · ")].forEach((t) => v.appendChild(el("div", null, t)));
  }

  /** Algo de la cuenta o de los colores cambió: se repinta todo lo que depende de eso. */
  function refrescar() { pintarCabecera(); if (op.alCambiar) op.alCambiar(); }

  async function entrar() {
    const b = $("logEntrar");
    if (b.disabled) return;
    b.disabled = true;
    $("logMsg").textContent = "Conectando...";
    const err = await SFC.login($("logEmail").value.trim(), $("logClave").value);
    b.disabled = false;
    $("logMsg").textContent = err || "";
    if (!err) {
      $("logClave").value = "";
      if (op.alCambiarCuenta) op.alCambiarCuenta();
      SFC.latido();
      P.mostrarTab(op.inicial);
    }
    refrescar();
  }

  // ---------------------------------------------------------------- paleta
  /** Dibuja la paleta. alElegir(hex o "NONE"); elegido marca un color; sinNinguno deja vacío el lugar de "sin color". */
  P.pintarPaleta = function (cont, alElegir, elegido, sinNinguno) {
    const p = SFC.paleta();
    cont.textContent = "";
    cont.style.gridTemplateColumns = `repeat(${p.columnas}, 1fr)`;
    p.colores.forEach((c) => {
      const ninguno = SFC.esNinguno(c);
      if (ninguno && sinNinguno) return cont.appendChild(el("span"));
      const nombre = ninguno ? "Sin color" : "#" + c, b = el("button", { title: nombre, "aria-label": nombre });
      if (ninguno) b.className = "ninguno"; else b.style.background = "#" + c;
      if (c === elegido) b.classList.add("sel");
      b.onclick = () => alElegir(c);
      cont.appendChild(b);
    });
  };

  /** Grupo de botones donde uno queda marcado. alElegir recibe su dataset. */
  P.segmento = function (id, alElegir) {
    const bs = document.querySelectorAll("#" + id + " button");
    bs.forEach((b) => (b.onclick = () => { bs.forEach((x) => x.classList.toggle("on", x === b)); alElegir(b.dataset); }));
  };

  /** Pide un segundo clic antes de una acción que cuesta deshacer. Devuelve true en el segundo. */
  P.confirmar = function (boton, texto) {
    if (boton.dataset.normal) {
      boton.textContent = boton.dataset.normal; delete boton.dataset.normal; boton.classList.remove("prim");
      return true;
    }
    boton.dataset.normal = boton.textContent; boton.textContent = texto; boton.classList.add("prim");
    setTimeout(() => { if (boton.dataset.normal) P.confirmar(boton); }, 6000);
    return false;
  };

  /** Bloquea el botón mientras corre la tarea y muestra sus errores. */
  P.ocupado = async function (boton, fn) {
    if (!SFC.licenciaActiva()) return P.mostrarLogin();
    if (boton.disabled) return;
    boton.disabled = true;
    try { await fn(); } finally { boton.disabled = false; }
  };

  // ---------------------------------------------------------------- inicio
  /** opciones: inicial, versiones[], alMostrar(tab), alCambiar(), alCambiarCuenta(), alAccion(id) -> id */
  P.iniciar = async function (opciones) {
    op = opciones;
    $("login").innerHTML = HTML_LOGIN;
    $("tab-cuenta").insertAdjacentHTML("afterbegin", HTML_CUENTA);
    $("tab-cuenta").appendChild(el("div", { class: "card nota", id: "ctaVersion" }));

    document.addEventListener("click", (e) => {
      const b = e.target.closest("[data-acc]");
      if (!b) return;
      P.ocupado(b, () => SFC.accion(op.alAccion ? op.alAccion(b.dataset.acc) : b.dataset.acc));
    });
    $("tabs").onclick = (e) => { const b = e.target.closest("button"); if (b) P.mostrarTab(b.dataset.tab); };
    $("cabAvatar").onclick = () => P.mostrarTab("cuenta");
    $("logEntrar").onclick = entrar;
    $("logClave").onkeydown = (e) => { if (e.key === "Enter") entrar(); };
    $("ctaSalir").onclick = () => { SFC.logout(); if (op.alCambiarCuenta) op.alCambiarCuenta(); refrescar(); P.mostrarLogin(); };
    $("ctaRevisar").onclick = async () => { await SFC.revisarLicencia(); pintarCuenta(); refrescar(); };
    $("ctaGuardarColores").onclick = () => {
      SFC.guardar("coloresPropios", $("ctaColores").value.trim());
      const p = $("ctaPrincipal").value.replace("#", "").trim().toUpperCase();
      SFC.guardar("colorPrincipal", /^[0-9A-F]{6}$/.test(p) && p !== SFC.principalDeFabrica() ? p : null);
      SFC.guardar("colorInsertar", null);
      refrescar();
      SFC.mensaje("Colores guardados.", "ok");
    };

    refrescar();
    const tab = new URLSearchParams(location.search).get("tab") || op.inicial;
    if (!SFC.sesion()) return P.mostrarLogin();
    P.mostrarTab(SFC.licenciaActiva() ? tab : "cuenta");
    const antes = SFC.licenciaActiva();
    await SFC.revisarLicencia();      // en segundo plano: renueva token, licencia y paleta
    refrescar();
    if (!SFC.licenciaActiva()) P.mostrarLogin(); else if (!antes) P.mostrarTab(tab);
    SFC.latido();
    setInterval(SFC.latido, 5 * 60 * 1000);
  };
})();
