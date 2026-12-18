/* SFC Toolbox 365 - panel lateral */
(function () {
  "use strict";
  const SFC = window.SFC;
  const $ = (id) => document.getElementById(id);
  const el = (tag, attrs, html) => {
    const e = document.createElement(tag);
    if (attrs) for (const k in attrs) e.setAttribute(k, attrs[k]);
    if (html != null) e.innerHTML = html;
    return e;
  };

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
  let tabActual = "diseno";
  function mostrarTab(nombre) {
    if (!SFC.licenciaActiva() && nombre !== "cuenta") { mostrarLogin(); return; }
    tabActual = nombre;
    $("login").classList.add("oculto");
    document.querySelectorAll(".pag").forEach((p) => p.classList.toggle("oculto", p.id !== "tab-" + nombre));
    document.querySelectorAll("#tabs button").forEach((b) => b.classList.toggle("on", b.dataset.tab === nombre));
    if (nombre === "iconos") cargarIconos();
    if (nombre === "slides") cargarSlides();
    if (nombre === "cuenta") pintarCuenta();
    if (nombre === "simbolos") pintarSimbolos();
  }
  function mostrarLogin() {
    document.querySelectorAll(".pag").forEach((p) => p.classList.add("oculto"));
    $("login").classList.remove("oculto");
  }

  function pintarCabecera() {
    const s = SFC.sesion(), l = SFC.licencia();
    $("cabSub").textContent = s ? s.email + (l.empresaNombre || l.empresa ? " · " + (l.empresaNombre || l.empresa) : "") : "Sin sesión";
    $("cabAvatar").textContent = s ? s.email[0].toUpperCase() : "?";
  }

  // ---------------------------------------------------------------- cuenta
  function pintarCuenta() {
    const s = SFC.sesion(), l = SFC.licencia();
    $("ctaInfo").innerHTML = s
      ? `Sesión: ${s.email}<br>Empresa: ${l.empresaNombre || l.empresa || "-"}<br>${SFC.estadoTexto()}${l.admin ? "<br>Administrador de la biblioteca" : ""}`
      : "Sin sesión.";
    $("ctaColores").value = SFC.leer("coloresPropios", "");
    $("ctaPrincipal").value = SFC.colorPrincipal();
    const sets = ["1.4", "1.5", "1.8", "1.9", "1.10"].map((v) => v + (SFC.has(v) ? " ✓" : " ✗")).join(" · ");
    $("ctaAdmin").classList.toggle("oculto", !l.admin);
    $("ctaVersion").innerHTML = `SFC Toolbox 365 v${SFC.VERSION}<br>API de PowerPoint: ${sets}`;
  }

  // ---------------------------------------------------------------- diseño
  const ICO = {
    alin_izq: '<path d="M3 2v20" stroke="currentColor" stroke-width="2"/><rect x="5" y="5" width="14" height="5" rx="1"/><rect x="5" y="14" width="9" height="5" rx="1"/>',
    alin_centro: '<path d="M12 2v20" stroke="currentColor" stroke-width="2"/><rect x="4" y="5" width="16" height="5" rx="1"/><rect x="7" y="14" width="10" height="5" rx="1"/>',
    alin_der: '<path d="M21 2v20" stroke="currentColor" stroke-width="2"/><rect x="5" y="5" width="14" height="5" rx="1"/><rect x="10" y="14" width="9" height="5" rx="1"/>',
    alin_arriba: '<path d="M2 3h20" stroke="currentColor" stroke-width="2"/><rect x="5" y="5" width="5" height="14" rx="1"/><rect x="14" y="5" width="5" height="9" rx="1"/>',
    alin_medio: '<path d="M2 12h20" stroke="currentColor" stroke-width="2"/><rect x="5" y="4" width="5" height="16" rx="1"/><rect x="14" y="7" width="5" height="10" rx="1"/>',
    alin_abajo: '<path d="M2 21h20" stroke="currentColor" stroke-width="2"/><rect x="5" y="5" width="5" height="14" rx="1"/><rect x="14" y="10" width="5" height="9" rx="1"/>',
    dist_h: '<path d="M2 3v18M22 3v18" stroke="currentColor" stroke-width="2"/><rect x="9" y="6" width="6" height="12" rx="1"/>',
    dist_v: '<path d="M3 2h18M3 22h18" stroke="currentColor" stroke-width="2"/><rect x="6" y="9" width="12" height="6" rx="1"/>',
    juntar_h: '<rect x="3" y="7" width="9" height="10" rx="1"/><rect x="12" y="7" width="9" height="10" rx="1" opacity=".55"/>',
    juntar_v: '<rect x="7" y="3" width="10" height="9" rx="1"/><rect x="7" y="12" width="10" height="9" rx="1" opacity=".55"/>',
    igual_ancho: '<rect x="3" y="4" width="18" height="6" rx="1"/><rect x="3" y="14" width="18" height="6" rx="1" opacity=".55"/>',
    igual_alto: '<rect x="4" y="3" width="6" height="18" rx="1"/><rect x="14" y="3" width="6" height="18" rx="1" opacity=".55"/>',
    igual_tamano: '<rect x="3" y="3" width="8" height="8" rx="1"/><rect x="13" y="13" width="8" height="8" rx="1" opacity=".55"/>',
    intercambiar: '<path d="M4 8h14l-4-4M20 16H6l4 4" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>',
    orden_frente: '<rect x="3" y="3" width="11" height="11" rx="1" opacity=".45"/><rect x="9" y="9" width="12" height="12" rx="1"/>',
    orden_adelante: '<rect x="3" y="3" width="11" height="11" rx="1" opacity=".45"/><rect x="9" y="9" width="12" height="12" rx="1" fill="none" stroke="currentColor" stroke-width="2"/>',
    orden_atras: '<rect x="9" y="9" width="12" height="12" rx="1" opacity=".45"/><rect x="3" y="3" width="11" height="11" rx="1" fill="none" stroke="currentColor" stroke-width="2"/>',
    orden_fondo: '<rect x="9" y="9" width="12" height="12" rx="1" opacity=".45"/><rect x="3" y="3" width="11" height="11" rx="1"/>',
    agrupar: '<rect x="2" y="2" width="20" height="20" rx="2" fill="none" stroke="currentColor" stroke-dasharray="3 2"/><rect x="5" y="5" width="7" height="7" rx="1"/><rect x="12" y="12" width="7" height="7" rx="1" opacity=".55"/>',
    desagrupar: '<rect x="3" y="3" width="8" height="8" rx="1"/><rect x="13" y="13" width="8" height="8" rx="1" opacity=".55"/>',
    rotar: '<path d="M19 12a7 7 0 1 1-2.05-4.95M19 4v4h-4" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"/>',
  };
  const TIPS = {
    alin_izq: "Alinear a la izquierda", alin_centro: "Alinear al centro", alin_der: "Alinear a la derecha",
    alin_arriba: "Alinear arriba", alin_medio: "Alinear al medio", alin_abajo: "Alinear abajo",
    dist_h: "Distribuir horizontal", dist_v: "Distribuir vertical", juntar_h: "Juntar horizontal (sin espacio)",
    juntar_v: "Juntar vertical (sin espacio)", igual_ancho: "Igualar ancho a la primera", igual_alto: "Igualar alto a la primera",
    igual_tamano: "Igualar tamaño a la primera", intercambiar: "Intercambiar posición de 2 formas",
    orden_frente: "Traer al frente", orden_adelante: "Traer adelante", orden_atras: "Enviar atrás", orden_fondo: "Enviar al fondo",
    agrupar: "Agrupar", desagrupar: "Desagrupar", rotar: "Rotar 90°",
  };

  function pintarDiseno() {
    const g = $("gridAlinear");
    g.innerHTML = "";
    for (const id of Object.keys(ICO)) {
      const b = el("button", { title: TIPS[id], "data-acc": id }, `<svg viewBox="0 0 24 24" fill="currentColor" style="color:#00285f">${ICO[id]}</svg>`);
      g.appendChild(b);
    }
    $("chkPrimera").checked = !!SFC.leer("alinearPrimera", false);
    $("chkPrimera").onchange = (e) => SFC.guardar("alinearPrimera", e.target.checked);
    pintarPaleta();
  }

  let destino = "relleno";
  function pintarPaleta() {
    const p = SFC.paleta();
    const cont = $("paleta");
    cont.innerHTML = "";
    cont.style.gridTemplateColumns = `repeat(${p.columnas}, 1fr)`;
    p.colores.forEach((c) => {
      const b = el("button", { title: SFC.esNinguno(c) ? "Sin color" : "#" + c });
      if (SFC.esNinguno(c)) b.className = "ninguno"; else b.style.background = "#" + c;
      b.onclick = () => SFC.aplicarColor(destino, c);
      cont.appendChild(b);
    });
  }

  // ---------------------------------------------------------------- íconos
  let indiceIconos = null, estiloIcono = "solido";
  const cacheCat = {};
  const leerJson = (buf) => JSON.parse(new TextDecoder().decode(buf));
  async function cargarIconos() {
    const msg = $("icoMsg");
    if (!indiceIconos) {
      msg.textContent = "Cargando íconos de tu empresa...";
      try {
        const emp = SFC.licencia().empresa;
        indiceIconos = leerJson(await SFC.bibDescargar(emp + "/iconos/indice.json"));
      } catch (e) {
        msg.textContent = "Tu empresa todavía no tiene íconos en la biblioteca" + (SFC.licencia().admin ? ". Súbelos desde la pestaña Cuenta (botón de tu inicial arriba a la derecha)." : ".");
        $("icoGrid").innerHTML = "";
        return;
      }
      const sel = $("icoCat");
      indiceIconos.forEach((c, i) => sel.appendChild(el("option", { value: i }, `${c.nombre} (${c.cantidad})`)));
      sel.value = SFC.leer("icoCat", 0);
      if (sel.selectedIndex < 0) sel.selectedIndex = 0;
      sel.onchange = () => { SFC.guardar("icoCat", +sel.value); pintarIconos(); };
    }
    msg.textContent = "";
    pintarIconos();
  }
  async function pintarIconos() {
    if (!indiceIconos) return;
    const c = indiceIconos[+$("icoCat").value || 0];
    if (!cacheCat[c.archivo]) cacheCat[c.archivo] = leerJson(await SFC.bibDescargar(SFC.licencia().empresa + "/iconos/" + c.archivo));
    paletaEleccion("paletaIco", pintarIconos);
    const g = $("icoGrid");
    g.innerHTML = "";
    const col = colorIns();
    cacheCat[c.archivo].forEach((ic) => {
      const b = el("button", { title: ic.n }, SFC.svgIcono(ic, estiloIcono, col));
      b.onclick = () => insertarIcono(ic);
      g.appendChild(b);
    });
  }
  async function subirIconos(files) {
    const msg = $("ctaIconosMsg");
    let n = 0;
    try {
      for (const f of files) {
        msg.textContent = "Subiendo " + f.name + "...";
        await SFC.bibSubir("iconos/" + f.name, await f.arrayBuffer(), "application/json");
        n++;
      }
      msg.textContent = n + " archivos subidos.";
      indiceIconos = null;
      Object.keys(cacheCat).forEach((k) => delete cacheCat[k]);
      $("icoCat").innerHTML = "";
    } catch (e) { msg.textContent = "Error al subir: " + e.message; }
  }
  async function insertarIcono(ic) {
    if (!SFC.licenciaActiva()) return mostrarLogin();
    try {
      const tam = 40;
      await SFC.insertarSvg(SFC.svgIcono(ic, estiloIcono, colorIns()), await SFC.lugarSvg(tam, tam * ic.h / ic.w));
      await SFC.nombrarSeleccion("SgIcono");
    } catch (e) { SFC.mensaje("No se pudo insertar el ícono: " + (e.message || e), "error"); }
  }

  // ---------------------------------------------------------------- símbolos
  let colorSimbolo = null;
  const colorIns = () => (colorSimbolo = colorSimbolo || SFC.leer("colorInsertar", null) || SFC.colorPrincipal());
  function paletaEleccion(idCont, alCambiar) {
    const p = SFC.paleta(), cont = $(idCont);
    colorIns();
    cont.innerHTML = "";
    cont.style.gridTemplateColumns = `repeat(${p.columnas}, 1fr)`;
    p.colores.forEach((c) => {
      if (SFC.esNinguno(c)) { cont.appendChild(el("span")); return; }
      const b = el("button", { title: "#" + c });
      b.style.background = "#" + c;
      if (c === colorSimbolo) b.classList.add("sel");
      b.onclick = () => { colorSimbolo = c; SFC.guardar("colorInsertar", c); alCambiar(); };
      cont.appendChild(b);
    });
  }
  function pintarSimbolos() {
    paletaEleccion("paletaSim", pintarSimbolos);
    const llenar = (id, lista) => {
      const g = $(id);
      g.innerHTML = "";
      lista.forEach(([svg, titulo, nombre]) => {
        const b = el("button", { title: titulo }, svg);
        b.onclick = async () => {
          if (!SFC.licenciaActiva()) return mostrarLogin();
          try { await SFC.insertarSvg(svg, await SFC.lugarSvg(18, 18)); await SFC.nombrarSeleccion(nombre); }
          catch (e) { SFC.mensaje("No se pudo insertar: " + (e.message || e), "error"); }
        };
        g.appendChild(b);
      });
    };
    llenar("simHarvey", [0, 25, 50, 75, 100].map((p) => [SFC.svgHarvey(p, colorSimbolo), p + "%", "SgHarvey"]));
    const nombres = Object.keys(SFC.SIMBOLOS);
    llenar("simCirculo", nombres.map((n) => [SFC.svgSimbolo(n, "circulo", colorSimbolo), n, "SgSimbolo"]));
    llenar("simSolo", nombres.map((n) => [SFC.svgSimbolo(n, "solo", colorSimbolo), n, "SgSimbolo"]));
  }

  // ---------------------------------------------------------------- slides
  async function cargarSlides() {
    const fuente = $("sldFuente").value;
    const cat = $("sldCat");
    const l = SFC.licencia();
    $("sldAdmin").classList.toggle("oculto", !(fuente === "empresa" && l.admin && SFC.has("1.8")));
    $("sldMsg").textContent = "Cargando...";
    cat.innerHTML = "";
    try {
      if (fuente === "empresa") {
        const items = await SFC.bibListar("slides");
        const cats = items.filter((x) => x.carpeta);
        if (items.some((x) => !x.carpeta && /\.pptx$/i.test(x.nombre))) cats.unshift({ nombre: "(General)", ruta: items[0].ruta.replace(/[^/]+$/, "") });
        if (!cats.length) {
          $("sldMsg").textContent = "Tu empresa todavía no tiene slides en la biblioteca" + (l.admin ? ". Agrega la primera con el botón de abajo." : ".");
          $("sldGrid").innerHTML = "";
          return;
        }
        cats.forEach((c) => cat.appendChild(el("option", { value: c.carpeta ? c.ruta.split("/").slice(2).join("/") : "" }, c.nombre)));
      }
      cat.value = SFC.leer("sldCat_" + fuente, cat.options[0].value);
      if (cat.selectedIndex < 0) cat.selectedIndex = 0;
      await pintarSlides();
    } catch (e) {
      $("sldMsg").textContent = "No se pudo cargar la biblioteca: " + e.message;
    }
  }

  const urlsBlob = [];
  async function pintarSlides() {
    const fuente = $("sldFuente").value, catVal = $("sldCat").value;
    SFC.guardar("sldCat_" + fuente, catVal);
    const g = $("sldGrid");
    g.innerHTML = "";
    urlsBlob.splice(0).forEach((u) => URL.revokeObjectURL(u));
    let lista = [];
    if (fuente === "empresa") {
      const items = await SFC.bibListar("slides" + (catVal ? "/" + catVal : ""));
      const imgs = {};
      items.filter((x) => /\.(png|jpe?g)$/i.test(x.nombre)).forEach((x) => (imgs[x.nombre.replace(/\.[^.]+$/, "")] = x.ruta));
      lista = items.filter((x) => /\.pptx$/i.test(x.nombre)).map((x) => {
        const base = x.nombre.replace(/\.pptx$/i, "");
        return { nombre: base, pptx: () => SFC.bibDescargar(x.ruta), mini: imgs[base] ? () => SFC.bibDescargar(imgs[base]) : null };
      });
    }
    $("sldMsg").textContent = lista.length ? "Clic en una slide para insertarla después de la slide actual." : "No hay slides en esta categoría.";
    for (const s of lista) {
      const b = el("button", { class: "sld", title: s.nombre });
      const img = el("img", { alt: "" });
      if (s.miniUrl) img.src = s.miniUrl;
      else if (s.mini) s.mini().then((buf) => { const u = URL.createObjectURL(new Blob([buf])); urlsBlob.push(u); img.src = u; }).catch(() => {});
      b.appendChild(img);
      b.appendChild(el("span", null, s.nombre));
      b.onclick = () => insertarSlide(s);
      g.appendChild(b);
    }
  }

  async function insertarSlide(s) {
    if (!SFC.licenciaActiva()) return mostrarLogin();
    $("sldMsg").textContent = "Insertando " + s.nombre + "...";
    try {
      const b64 = SFC.bytesABase64(await s.pptx());
      await SFC.run(async (ctx) => {
        const opc = { formatting: $("chkDisenoOrigen").checked ? "KeepSourceFormatting" : "UseDestinationTheme" };
        try { const sl = await SFC.slideActual(ctx); opc.targetSlideId = sl.id; } catch (e) {}
        ctx.presentation.insertSlidesFromBase64(b64, opc);
        await ctx.sync();
      });
      $("sldMsg").textContent = "Listo: " + s.nombre;
    } catch (e) { $("sldMsg").textContent = "No se pudo insertar: " + e.message; }
  }

  async function subirSlide() {
    const cat = $("sldNuevaCat").value.trim(), nombre = $("sldNuevoNombre").value.trim();
    if (!nombre) return SFC.mensaje("Escribe un nombre para la slide.", "info");
    const limpio = (t) => t.replace(/[\\/:*?"<>|#%]/g, "").trim();
    const ruta = "slides/" + (cat ? limpio(cat) + "/" : "") + limpio(nombre);
    $("sldMsg").textContent = "Subiendo...";
    try {
      let pptx = null, png = null;
      await SFC.run(async (ctx) => {
        const sl = await SFC.slideActual(ctx);
        const r1 = sl.exportAsBase64();
        const r2 = sl.getImageAsBase64({ width: 480 });
        await ctx.sync();
        pptx = r1.value; png = r2.value;
      });
      if (!pptx) return;
      await SFC.bibSubir(ruta + ".pptx", SFC.base64ABytes(pptx), "application/vnd.openxmlformats-officedocument.presentationml.presentation");
      if (png) await SFC.bibSubir(ruta + ".png", SFC.base64ABytes(png), "image/png");
      SFC.mensaje("Slide agregada a la biblioteca de la empresa.", "ok");
      await cargarSlides();
    } catch (e) { $("sldMsg").textContent = "No se pudo subir: " + e.message; }
  }

  // ---------------------------------------------------------------- revisión
  async function escanear() {
    if (!SFC.licenciaActiva()) return mostrarLogin();
    $("revResumen").textContent = "Revisando...";
    $("revLista").innerHTML = "";
    try {
      const h = await SFC.escanear();
      $("revResumen").textContent = h.length ? h.length + " observaciones. Clic en una para ir a ella." : "Sin observaciones. ¡Todo en orden!";
      h.forEach((x) => {
        const li = el("li", null, `<b>Slide ${x.slide}</b>`);
        li.appendChild(document.createTextNode(x.texto));
        li.onclick = () => SFC.irA(x);
        $("revLista").appendChild(li);
      });
    } catch (e) { $("revResumen").textContent = "No se pudo revisar: " + e.message; }
  }

  let confirmarLimpiar = false;
  async function limpiar(quitar) {
    if (!SFC.licenciaActiva()) return mostrarLogin();
    const msg = $("revLimpiarMsg");
    try {
      if (quitar && !confirmarLimpiar) {
        const c = await SFC.marcasInternas(false);
        const total = c.draft + c.comentarios + c.guias;
        if (!total) { msg.textContent = "No hay marcas que quitar."; return; }
        confirmarLimpiar = true;
        $("revLimpiar").textContent = `Confirmar: quitar ${total} marcas`;
        $("revLimpiar").classList.add("prim");
        return;
      }
      const c = await SFC.marcasInternas(quitar);
      msg.textContent = (quitar ? "Quitadas: " : "Encontradas: ") + `${c.draft} DRAFT, ${c.comentarios} comment boxes, ${c.guias} guías.`;
    } catch (e) { msg.textContent = "Error: " + e.message; }
    confirmarLimpiar = false;
    $("revLimpiar").textContent = "Quitar marcas";
    $("revLimpiar").classList.remove("prim");
  }

  // ---------------------------------------------------------------- eventos
  function conectar() {
    document.addEventListener("click", (e) => {
      const b = e.target.closest("[data-acc]");
      if (!b) return;
      let id = b.dataset.acc;
      if (id.startsWith("alin_") && $("chkPrimera").checked) id = id.replace("alin_", "prim_");
      if (!SFC.licenciaActiva()) return mostrarLogin();
      SFC.accion(id);
    });
    $("tabs").onclick = (e) => { const b = e.target.closest("button"); if (b) mostrarTab(b.dataset.tab); };
    $("cabAvatar").onclick = () => mostrarTab("cuenta");
    document.querySelectorAll("#segDestino button").forEach((b) => (b.onclick = () => {
      destino = b.dataset.dest;
      document.querySelectorAll("#segDestino button").forEach((x) => x.classList.toggle("on", x === b));
    }));
    document.querySelectorAll("#segEstilo button").forEach((b) => (b.onclick = () => {
      estiloIcono = b.dataset.est;
      document.querySelectorAll("#segEstilo button").forEach((x) => x.classList.toggle("on", x === b));
      pintarIconos();
    }));
    document.querySelectorAll("#filaTransp button").forEach((b) => (b.onclick = () => SFC.licenciaActiva() ? SFC.transparencia(+b.dataset.tr) : mostrarLogin()));
    $("btnHex").onclick = () => {
      const h = $("txtHex").value.replace("#", "").trim();
      if (!/^[0-9a-f]{6}$/i.test(h)) return SFC.mensaje("Escribe un color de 6 dígitos, por ejemplo 00285F.", "info");
      SFC.aplicarColor(destino, h.toUpperCase());
    };
    $("logEntrar").onclick = entrar;
    $("logClave").onkeydown = (e) => { if (e.key === "Enter") entrar(); };
    $("ctaSalir").onclick = () => { SFC.logout(); pintarCabecera(); pintarPaleta(); mostrarLogin(); };
    $("ctaRevisar").onclick = async () => { await SFC.revisarLicencia(); pintarCabecera(); pintarCuenta(); pintarPaleta(); };
    $("ctaGuardarColores").onclick = () => {
      SFC.guardar("coloresPropios", $("ctaColores").value.trim());
      const p = $("ctaPrincipal").value.replace("#", "").trim().toUpperCase();
      if (/^[0-9A-F]{6}$/.test(p)) SFC.guardar("colorPrincipal", p);
      pintarPaleta(); colorSimbolo = null; SFC.guardar("colorInsertar", null);
      SFC.mensaje("Colores guardados.", "ok");
    };
    $("sldFuente").onchange = cargarSlides;
    $("sldCat").onchange = () => pintarSlides().catch((e) => ($("sldMsg").textContent = e.message));
    $("sldSubir").onclick = subirSlide;
    $("ctaIconos").onchange = (e) => subirIconos([...e.target.files]);
    $("revEscanear").onclick = escanear;
    $("revContar").onclick = () => limpiar(false);
    $("revLimpiar").onclick = () => limpiar(true);
  }

  async function entrar() {
    $("logMsg").textContent = "Conectando...";
    const err = await SFC.login($("logEmail").value.trim(), $("logClave").value);
    $("logMsg").textContent = err || "";
    pintarCabecera();
    if (!err) { $("logClave").value = ""; pintarPaleta(); SFC.latido(); mostrarTab("diseno"); }
  }

  // ---------------------------------------------------------------- inicio
  Office.onReady(async () => {
    pintarDiseno();
    conectar();
    pintarCabecera();
    const tab = new URLSearchParams(location.search).get("tab") || "diseno";
    if (SFC.sesion()) {
      mostrarTab(SFC.licenciaActiva() ? tab : "cuenta");
      await SFC.revisarLicencia();      // en segundo plano: renueva token, licencia y paleta
      pintarCabecera(); pintarPaleta();
      if (!SFC.licenciaActiva()) mostrarLogin(); else if (tabActual !== tab) mostrarTab(tab);
      SFC.latido();
      setInterval(SFC.latido, 5 * 60 * 1000);
    } else mostrarLogin();
    // Si la cinta pide abrir una pestaña (botones Íconos, Slides, Revisión)
    window.addEventListener("storage", (e) => { if (e.key === "sfc.irTab" && e.newValue) mostrarTab(JSON.parse(e.newValue)); });
  });
})();
