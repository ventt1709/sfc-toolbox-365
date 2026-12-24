/* SFC Toolbox 365 - panel lateral de Excel. Lo común con PowerPoint está en panel.js. */
(function () {
  "use strict";
  const SFC = window.SFC, X = SFC.X, P = SFC.Panel, { $, el } = P;
  let destino = "relleno", hojas = [], hojaSel = null, camino = [];

  /** Corre fn con el botón bloqueado y, si tiene, muestra su resultado en una lista. */
  const boton = (id, fn) => ($(id).onclick = () => P.ocupado($(id), fn));

  // ---------------------------------------------------------------- formato
  function pintarFormato() {
    X.FORMATOS.forEach(([texto, fmt]) => {
      const b = el("button", { title: fmt }, texto);
      b.onclick = () => P.ocupado(b, () => X.formatoNumero(fmt));
      $("formatos").appendChild(b);
    });
    X.ESTILOS.forEach((n) => $("selEstilo").appendChild(el("option", { value: n }, n)));
    boton("btnEstilo", () => X.estilo($("selEstilo").value));
    $("chkSufijo").checked = SFC.leer("escalaSufijo", false);
    $("chkSufijo").onchange = () => SFC.guardar("escalaSufijo", $("chkSufijo").checked);

    const verValor = () => $("txtControl").classList.toggle("oculto", $("selControl").value !== "CUSTOM");
    $("selControl").value = SFC.leer("controlRegla", "TRUE");
    $("txtControl").value = SFC.leer("controlValor", "");
    $("selControl").onchange = verValor;
    verValor();
    boton("btnControl", async () => {
      const r = $("selControl").value, v = $("txtControl").value.trim();
      if (r === "CUSTOM" && !v) return SFC.mensaje("Escribe el valor aceptado.", "info");
      SFC.guardar("controlRegla", r); SFC.guardar("controlValor", v);
      await X.celdaControl(r, v);
    });
  }
  const pintarPaletas = () => {
    P.pintarPaleta($("paleta"), (c) => {
      if (!SFC.licenciaActiva()) return P.mostrarLogin();
      return destino === "relleno" ? X.relleno(c) : destino === "letra" ? X.letra(c) : X.bordes(SFC.esNinguno(c) ? "ninguno" : "todos", c);
    });
    P.pintarPaleta($("hojPaleta"), (c) => cambiarHoja("color", c));
  };

  // ---------------------------------------------------------------- hojas
  const plano = (t) => t.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
  async function cargarHojas() { hojas = await X.listarHojas(); pintarHojas(); }
  function pintarHojas() {
    const q = plano($("hojTexto").value), ul = $("hojLista");
    ul.textContent = "";
    hojas.filter((h) => plano(h.nombre).includes(q)).forEach((h) => {
      const li = el("li", { tabindex: "0" });
      if (h.id === hojaSel) li.classList.add("sel");
      const punto = el("span", { class: "punto" });
      if (h.color) punto.style.background = h.color;
      li.append(punto, el("span", { class: "nom" }, h.nombre));
      if (h.oculta) li.append(el("span", { class: "nota" }, h.muyOculta ? "muy oculta" : "oculta"));
      li.onclick = async () => {
        hojaSel = h.id;
        if (!h.oculta) await X.hoja(h.id, "ir");
        pintarHojas();
      };
      li.onkeydown = (e) => { if (e.key === "Enter") li.onclick(); };
      ul.appendChild(li);
    });
    const s = hojas.find((h) => h.id === hojaSel);
    $("hojEditar").classList.toggle("oculto", !s);
    if (s) { $("hojNombre").value = s.nombre; $("hojOcultar").textContent = s.oculta ? "Mostrar" : "Ocultar"; }
  }
  async function cambiarHoja(que, valor) {
    const s = hojas.find((h) => h.id === hojaSel);
    if (!s) return;
    if (que === "ocultar" && s.oculta) que = "mostrar";
    await X.hoja(s.id, que, valor);
    await cargarHojas();
  }

  // ---------------------------------------------------------------- listas de celdas
  function pintarCeldas(ul, lista, alIr) {
    const MAX = 200;
    ul.textContent = "";
    lista.slice(0, MAX).forEach((x) => {
      const li = el("li");
      li.append(el("b", null, x.celda ? (x.hoja ? x.hoja + "!" : "") + x.celda : x.hoja || "Libro"));
      if (x.detalle) li.append(el("div", { class: "nota" }, x.detalle.slice(0, 200)));
      if (x.celda) {
        li.tabIndex = 0;
        li.onclick = () => (alIr || ((y) => X.irA(y.hoja, y.celda)))(x);
        li.onkeydown = (e) => { if (e.key === "Enter") li.onclick(); };
      }
      ul.appendChild(li);
    });
    if (lista.length > MAX) ul.appendChild(el("li", { class: "nota" }, `Hay ${X.n0(lista.length - MAX)} más. El informe del libro lista hasta 300 por tema.`));
  }
  async function rastrear(dependientes) {
    const lista = await X.rastrear(dependientes);
    pintarCeldas($("rasLista"), lista, async (x) => {
      const de = await X.celdaActiva();
      if (await X.irA(x.hoja, x.celda)) { if (de) camino.push(de); $("btnVolver").disabled = !camino.length; }
    });
  }

  // ---------------------------------------------------------------- imagen
  async function crearImagen() {
    const b64 = await X.imagen();
    if (!b64) return;
    $("imgVista").src = "data:image/png;base64," + b64;
    $("imgSalida").classList.remove("oculto");
    let copiada = false;
    try {
      await navigator.clipboard.write([new ClipboardItem({ "image/png": new Blob([SFC.base64ABytes(b64)], { type: "image/png" }) })]);
      copiada = true;
    } catch (e) { /* Office no siempre deja escribir en el portapapeles */ }
    $("imgMsg").textContent = copiada ? "Copiada: pégala donde quieras." : "Haz clic derecho sobre la imagen (o Control y clic) y elige Copiar imagen.";
  }

  // ---------------------------------------------------------------- inicio
  Office.onReady(() => {
    pintarFormato();
    P.segmento("segDestino", (d) => (destino = d.dest));
    $("txtIferror").value = SFC.leer("iferrorValor", "0");
    $("txtRound").value = SFC.leer("roundDec", 0);
    boton("btnIferror", () => { SFC.guardar("iferrorValor", $("txtIferror").value.trim()); return SFC.accion("x_iferror"); });
    boton("btnRound", () => { SFC.guardar("roundDec", parseInt($("txtRound").value, 10) || 0); return SFC.accion("x_round"); });

    $("hojTexto").oninput = pintarHojas;
    boton("hojRenombrar", () => cambiarHoja("renombrar", $("hojNombre").value));
    document.querySelectorAll("[data-hoja]").forEach((b) => (b.onclick = () => P.ocupado(b, () => cambiarHoja(b.dataset.hoja))));
    boton("hojMostrar", async () => { await X.mostrarHojas(); await cargarHojas(); });
    boton("hojOrdenar", async () => {
      if (!P.confirmar($("hojOrdenar"), "Confirmar: cambia el orden")) return;
      await X.ordenarHojas(); await cargarHojas();
    });

    document.querySelectorAll("[data-busca]").forEach((b) => (b.onclick = () => P.ocupado(b, async () => {
      X.hallazgos = [];
      await X.buscar(b.dataset.busca);
      pintarCeldas($("busLista"), X.hallazgos);
    })));
    boton("btnPrec", () => rastrear(false));
    boton("btnDep", () => rastrear(true));
    $("btnVolver").onclick = async () => { const x = camino.pop(); if (x) await X.irA(x.hoja, x.celda); $("btnVolver").disabled = !camino.length; };
    boton("btnImagen", crearImagen);

    P.iniciar({
      inicial: "formato",
      versiones: ["1.9", "1.12", "1.13", "1.20"],
      alMostrar: (t) => { if (t === "hojas") cargarHojas(); },
      alCambiar: pintarPaletas,
    });
  });
})();
