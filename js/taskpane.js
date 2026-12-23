/* SFC Toolbox 365 - panel lateral de PowerPoint. Lo común con Excel está en panel.js. */
(function () {
  "use strict";
  const SFC = window.SFC, P = SFC.Panel, { $, el, elHtml } = P;

  // ---------------------------------------------------------------- diseño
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
    for (const id of Object.keys(TIPS)) {
      const b = elHtml("button", { title: TIPS[id], "data-acc": id }, `<img src="assets/${id}-80.png" alt="">`);
      g.appendChild(b);
    }
    $("chkPrimera").checked = !!SFC.leer("alinearPrimera", false);
    $("chkPrimera").onchange = (e) => SFC.guardar("alinearPrimera", e.target.checked);
    pintarPaleta(); pintarSemaforos();
  }

  function pintarSemaforos() {
    document.querySelectorAll("[data-fijo]").forEach((p) => (p.style.background = "#" + SFC.fijo(p.dataset.fijo)));
  }

  let destino = "relleno";
  const pintarPaleta = () => P.pintarPaleta($("paleta"), (c) => SFC.aplicarColor(destino, c));

  // ---------------------------------------------------------------- íconos
  let estiloIcono = "solido", indiceIconos = null, catsIconos = [], fuenteIconos = null;
  const cacheCat = {}, cacheIndice = {};
  const leerJson = (buf) => JSON.parse(new TextDecoder().decode(buf));
  const carpetaIconos = (fuente) => (fuente === "empresa" ? SFC.licencia().empresa : SFC.COMUN) + "/iconos/";

  /** Al cambiar de cuenta: nada de la biblioteca anterior queda en pantalla ni en memoria. */
  function olvidarBibliotecas() {
    [cacheCat, cacheIndice].forEach((c) => Object.keys(c).forEach((k) => delete c[k]));
    indiceIconos = fuenteIconos = indiceSlides = null;
    catsIconos = [];
    ["icoGrid", "icoCat", "icoRubro", "sldGrid", "sldCat"].forEach((id) => ($(id).innerHTML = ""));
    colorSimbolo = null;
  }

  /** Con rubro: sus categorías primero y después las generales. Sin rubro: todas, con las generales primero. */
  function ordenarPorRubro(cats, rubro) {
    const general = (c) => !c.rubro || c.rubro === "general";
    const propias = cats.filter((c) => !general(c) && c.rubro === rubro), generales = cats.filter(general);
    return propias.length ? propias.concat(generales) : generales.concat(cats.filter((c) => !general(c)));
  }

  async function leerIndice(fuente) {
    const ruta = carpetaIconos(fuente) + "indice.json";
    return (cacheIndice[ruta] = cacheIndice[ruta] || leerJson(await SFC.bibDescargar(ruta)));
  }

  /** Abre la biblioteca que eligió el usuario; si no ha elegido, la de su empresa, y si no hay, la común. */
  async function cargarIconos() {
    const msg = $("icoMsg"), emp = SFC.licencia().empresa, sel = $("icoFuente");
    sel.classList.toggle("oculto", !emp);
    if (!indiceIconos) {
      msg.textContent = "Cargando íconos...";
      const elegida = emp ? SFC.leer("icoFuente", null) : "comun";
      let err = null;
      for (const f of elegida ? [elegida] : ["empresa", "comun"]) {
        try { indiceIconos = await leerIndice(f); fuenteIconos = f; break; } catch (e) { err = e; fuenteIconos = f; console.warn("iconos", f, e); }
      }
      sel.value = fuenteIconos;
      if (!indiceIconos) {
        $("icoGrid").innerHTML = $("icoCat").innerHTML = "";
        $("icoRubro").classList.add("oculto");
        msg.textContent = fuenteIconos === "empresa"
          ? "Tu empresa todavía no tiene íconos en la biblioteca" + (SFC.licencia().admin ? ". Súbelos desde la pestaña Cuenta (botón de tu inicial arriba a la derecha)." : ".")
          : "No se pudieron cargar los íconos: " + err.message;
        return;
      }
      llenarRubros();
      llenarCategorias(SFC.leer("icoCat_" + fuenteIconos, null));
    }
    msg.textContent = "";
    await pintarIconos();
  }

  function llenarRubros() {
    const sel = $("icoRubro"), rubros = indiceIconos.filter((c) => c.rubro && c.rubro !== "general");
    sel.innerHTML = "";
    sel.classList.toggle("oculto", !rubros.length);
    sel.appendChild(el("option", { value: "todos" }, "Todos los rubros"));
    rubros.forEach((c) => sel.appendChild(el("option", { value: c.rubro }, "Rubro: " + c.nombre)));
    sel.value = SFC.rubro();
    if (sel.selectedIndex < 0) sel.selectedIndex = 0;
  }

  function llenarCategorias(archivo) {
    const sel = $("icoCat");
    catsIconos = ordenarPorRubro(indiceIconos, SFC.rubro());
    sel.innerHTML = "";
    catsIconos.forEach((c) => sel.appendChild(el("option", { value: c.archivo }, `${c.nombre} (${c.cantidad})`)));
    sel.value = archivo;
    if (sel.selectedIndex < 0) sel.selectedIndex = 0;
  }

  async function pintarIconos() {
    if (!indiceIconos) return;
    const archivo = $("icoCat").value;
    if (!archivo) return;
    const ruta = carpetaIconos(fuenteIconos) + archivo;
    try {
      if (!cacheCat[ruta]) cacheCat[ruta] = leerJson(await SFC.bibDescargar(ruta));
    } catch (e) { $("icoMsg").textContent = "No se pudo cargar la categoría: " + e.message; return; }
    if (!indiceIconos || archivo !== $("icoCat").value || ruta !== carpetaIconos(fuenteIconos) + archivo) return;   // ya eligió otra
    paletaEleccion("paletaIco", pintarIconos);
    const g = $("icoGrid");
    g.innerHTML = "";
    const col = colorIns();
    cacheCat[ruta].forEach((ic) => {
      const b = elHtml("button", { title: ic.es || ic.n }, SFC.svgIcono(ic, estiloIcono, col));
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
      olvidarBibliotecas();
    } catch (e) { msg.textContent = "Error al subir: " + e.message; }
  }
  async function insertarIcono(ic) {
    if (!SFC.licenciaActiva()) return P.mostrarLogin();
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
    P.pintarPaleta($(idCont), (c) => { colorSimbolo = c; SFC.guardar("colorInsertar", c); alCambiar(); }, colorIns(), true);
  }
  function pintarSimbolos() {
    paletaEleccion("paletaSim", pintarSimbolos);
    const llenar = (id, lista) => {
      const g = $(id);
      g.innerHTML = "";
      lista.forEach(([svg, titulo, nombre]) => {
        const b = elHtml("button", { title: titulo }, svg);
        b.onclick = async () => {
          if (!SFC.licenciaActiva()) return P.mostrarLogin();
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
  /** Parte en la biblioteca que se usó la última vez; si no hay, en la de la empresa o en la común. */
  function fuenteSlides() { $("sldFuente").value = SFC.leer("sldFuente", SFC.licencia().empresa ? "empresa" : "es"); }

  async function cargarSlides() {
    const cat = $("sldCat");
    const l = SFC.licencia();
    const opEmpresa = $("sldFuente").querySelector("[value=empresa]");
    opEmpresa.hidden = opEmpresa.disabled = !l.empresa;
    if (!l.empresa && $("sldFuente").value === "empresa") $("sldFuente").value = "es";
    const fuente = $("sldFuente").value;
    $("sldAdmin").classList.toggle("oculto", !(fuente === "empresa" && l.admin && SFC.has("1.8")));
    $("sldMsg").textContent = "Cargando...";
    cat.innerHTML = "";
    try {
      if (fuente === "empresa") {
        const items = await SFC.bibListar("slides");
        const cats = items.filter((x) => x.carpeta);
        if (items.some((x) => !x.carpeta && /\.pptx$/i.test(x.nombre))) cats.unshift({ nombre: "(General)", ruta: items[0].ruta.replace(/[^/]+$/, "") });
        if (!cats.length && !l.admin && !SFC.leer("sldFuente", null)) { $("sldFuente").value = "es"; return cargarSlides(); }
        if (!cats.length) {
          $("sldMsg").textContent = "Tu empresa todavía no tiene slides en la biblioteca" + (l.admin ? ". Agrega la primera con el botón de abajo" : "") + ". Arriba puedes elegir las de SFC Toolbox.";
          $("sldGrid").innerHTML = "";
          return;
        }
        cats.forEach((c) => cat.appendChild(el("option", { value: c.carpeta ? c.ruta.split("/").slice(2).join("/") : "" }, c.nombre)));
      } else {
        if (!indiceSlides) indiceSlides = leerJson(await SFC.bibDescargar(SFC.COMUN + "/slides/indice.json")).slides;
        if (fuente !== $("sldFuente").value) return;
        [...new Set(indiceSlides.filter((x) => x.idioma === fuente).map((x) => x.categoria))].forEach((c) => cat.appendChild(el("option", { value: c }, c)));
      }
      cat.value = SFC.leer("sldCat_" + fuente, cat.options[0].value);
      if (cat.selectedIndex < 0) cat.selectedIndex = 0;
      await pintarSlides();
    } catch (e) {
      $("sldMsg").textContent = "No se pudo cargar la biblioteca: " + e.message;
    }
  }

  const urlsBlob = [];
  let indiceSlides = null;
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
    } else {
      const bajar = (r) => () => SFC.bibDescargar(SFC.COMUN + "/slides/" + r);
      lista = (indiceSlides || []).filter((x) => x.idioma === fuente && x.categoria === catVal).map((x) => ({ nombre: x.nombre, pptx: bajar(x.pptx), mini: bajar(x.img) }));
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
    if (!SFC.licenciaActiva()) return P.mostrarLogin();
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
    if (!SFC.licenciaActiva()) return P.mostrarLogin();
    $("revResumen").textContent = "Revisando...";
    $("revLista").innerHTML = "";
    try {
      const h = await SFC.escanear();
      $("revResumen").textContent = h.length ? h.length + " observaciones. Clic en una para ir a ella." : "Sin observaciones. ¡Todo en orden!";
      h.forEach((x) => {
        const li = el("li");
        li.appendChild(el("b", null, "Slide " + x.slide));
        li.appendChild(document.createTextNode(x.texto));
        li.onclick = () => SFC.irA(x);
        $("revLista").appendChild(li);
      });
    } catch (e) { $("revResumen").textContent = "No se pudo revisar: " + e.message; }
  }

  async function limpiar(quitar) {
    if (!SFC.licenciaActiva()) return P.mostrarLogin();
    const msg = $("revLimpiarMsg"), b = $("revLimpiar");
    try {
      if (quitar && !b.dataset.normal) {
        const c = await SFC.marcasInternas(false), total = c.draft + c.comentarios + c.guias;
        if (!total) msg.textContent = "No hay marcas que quitar."; else P.confirmar(b, `Confirmar: quitar ${total} marcas`);
        return;
      }
      if (quitar) P.confirmar(b);
      const c = await SFC.marcasInternas(quitar);
      msg.textContent = (quitar ? "Quitadas: " : "Encontradas: ") + `${c.draft} DRAFT, ${c.comentarios} comment boxes, ${c.guias} guías.`;
    } catch (e) { msg.textContent = "Error: " + e.message; }
  }

  // ---------------------------------------------------------------- archivos del equipo
  let deArchivos = [];      // [{archivo, n, id, titulo, texto}]
  async function abrirArchivos(files) {
    const msg = $("arcMsg"), malos = [];
    deArchivos = [];
    for (const f of files) {
      msg.textContent = "Leyendo " + f.name + "...";
      try { deArchivos.push(...(await SFC.leerSlidesDeArchivo(f)).map((x) => Object.assign(x, { archivo: f }))); }
      catch (e) { malos.push(f.name + (e instanceof SFC.Aviso ? "" : " (" + e.message + ")")); }
    }
    msg.textContent = `${deArchivos.length} slides en ${files.length - malos.length} archivo(s).` + (malos.length ? " No se pudo leer: " + malos.join(", ") + "." : "");
    pintarArchivos();
  }
  const plano = (t) => t.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
  function pintarArchivos() {
    const palabras = plano($("arcTexto").value).split(/\s+/).filter(Boolean), cont = $("arcLista"), MAX = 100;
    const hay = deArchivos.filter((x) => { const t = plano(x.titulo + " " + x.texto + " " + x.archivo.name); return palabras.every((p) => t.includes(p)); });
    cont.textContent = "";
    $("arcTexto").classList.toggle("oculto", !deArchivos.length);
    hay.slice(0, MAX).forEach((x) => {
      const li = el("li", { tabindex: "0", title: x.texto.slice(0, 400) });
      li.appendChild(el("b", null, x.titulo.slice(0, 120)));
      li.appendChild(el("div", { class: "nota" }, x.archivo.name + ", slide " + x.n));
      li.onclick = async () => {
        $("arcMsg").textContent = "Insertando...";
        const ok = await SFC.insertarDeArchivo(x.archivo, [x.id], $("chkArcDiseno").checked);
        $("arcMsg").textContent = ok ? "Insertada: " + x.titulo : "";
      };
      li.onkeydown = (e) => { if (e.key === "Enter") li.onclick(); };
      cont.appendChild(li);
    });
    if (hay.length > MAX) cont.appendChild(el("li", { class: "nota" }, `Hay ${hay.length - MAX} más: escribe otra palabra para acotar.`));
  }
  async function insertarImagenes(files) {
    if (!SFC.licenciaActiva()) return P.mostrarLogin();
    for (const f of files) {
      try { await SFC.insertarImagen(f); } catch (e) { SFC.mensaje("No se pudo insertar " + f.name + ": " + (e.message || e), "error"); }
    }
  }

  // ---------------------------------------------------------------- eventos
  function conectar() {
    P.segmento("segDestino", (d) => (destino = d.dest));
    P.segmento("segEstilo", (d) => { estiloIcono = d.est; pintarIconos(); });
    document.querySelectorAll("#filaTransp button").forEach((b) => (b.onclick = () => SFC.licenciaActiva() ? SFC.transparencia(+b.dataset.tr) : P.mostrarLogin()));
    $("btnHex").onclick = () => {
      const h = $("txtHex").value.replace("#", "").trim();
      if (!/^[0-9a-f]{6}$/i.test(h)) return SFC.mensaje("Escribe un color de 6 dígitos, por ejemplo 06313D.", "info");
      SFC.aplicarColor(destino, h.toUpperCase());
    };
    $("sldFuente").onchange = () => { SFC.guardar("sldFuente", $("sldFuente").value); cargarSlides(); };
    $("icoFuente").onchange = () => { SFC.guardar("icoFuente", $("icoFuente").value); indiceIconos = null; cargarIconos(); };
    $("icoCat").onchange = () => { SFC.guardar("icoCat_" + fuenteIconos, $("icoCat").value); pintarIconos(); };
    $("icoRubro").onchange = () => {
      SFC.elegirRubro($("icoRubro").value).catch((e) => SFC.mensaje("El rubro cambió solo en este equipo: " + e.message, "info"));
      llenarCategorias(null); $("icoCat").onchange();
    };
    $("sldCat").onchange = () => pintarSlides().catch((e) => ($("sldMsg").textContent = e.message));
    $("sldSubir").onclick = subirSlide;
    $("ctaIconos").onchange = (e) => subirIconos([...e.target.files]);
    $("revEscanear").onclick = escanear;
    $("revContar").onclick = () => limpiar(false);
    $("revLimpiar").onclick = () => limpiar(true);
    // El valor se vacía para poder elegir el mismo archivo otra vez
    $("arcAbrir").onchange = async (e) => { const f = [...e.target.files]; e.target.value = ""; if (f.length) await abrirArchivos(f); };
    $("arcTexto").oninput = pintarArchivos;
    $("imgAbrir").onchange = async (e) => { const f = [...e.target.files]; e.target.value = ""; await insertarImagenes(f); };
  }

  // ---------------------------------------------------------------- inicio
  Office.onReady(() => {
    pintarDiseno();
    conectar();
    fuenteSlides();
    P.iniciar({
      inicial: "diseno",
      versiones: ["1.4", "1.5", "1.8", "1.9", "1.10"],
      alMostrar: (t) => {
        if (t === "iconos") cargarIconos();
        if (t === "slides") cargarSlides();
        if (t === "simbolos") pintarSimbolos();
        if (t === "cuenta") $("ctaAdmin").classList.toggle("oculto", !SFC.licencia().admin);
      },
      alCambiar: () => { colorSimbolo = null; pintarPaleta(); pintarSemaforos(); },
      alCambiarCuenta: () => { olvidarBibliotecas(); fuenteSlides(); },
      alAccion: (id) => (id.startsWith("alin_") && $("chkPrimera").checked ? id.replace("alin_", "prim_") : id),
    });
  });
})();
