/* SFC Toolbox 365 - herramientas de PowerPoint, compartidas por el panel y los botones de la cinta (Office.js). */
(function () {
  "use strict";
  const SFC = window.SFC, Aviso = SFC.Aviso;
  SFC.APP = "PowerPoint";
  SFC.motor = (fn) => PowerPoint.run(fn);

  // ---------------------------------------------------------------- selección y slide
  /** Formas seleccionadas, con posición y tamaño cargados. */
  SFC.seleccion = async function (ctx, minimo, aviso) {
    const sr = ctx.presentation.getSelectedShapes();
    sr.load("items/id,items/name,items/left,items/top,items/width,items/height,items/type");
    await ctx.sync();
    if (sr.items.length < (minimo || 1)) throw new Aviso(aviso || "Selecciona una o más formas.");
    return sr.items;
  };

  SFC.slideActual = async function (ctx) {
    const ss = ctx.presentation.getSelectedSlides();
    ss.load("items/id");
    await ctx.sync();
    if (!ss.items.length) throw new Aviso("Selecciona una slide.");
    return ss.items[0];
  };

  SFC.caja = function (formas) {
    let L = Infinity, T = Infinity, R = -Infinity, B = -Infinity;
    for (const s of formas) {
      L = Math.min(L, s.left); T = Math.min(T, s.top);
      R = Math.max(R, s.left + s.width); B = Math.max(B, s.top + s.height);
    }
    return { left: L, top: T, width: R - L, height: B - T };
  };

  /** Ancho y alto de la slide en puntos. */
  SFC.tamanoSlide = async function (ctx) {
    const clave = (Office.context.document && Office.context.document.url) || "doc";
    SFC._tam = SFC._tam || {};
    if (SFC._tam[clave]) return SFC._tam[clave];
    let t = null;
    try {
      if (SFC.has("1.10")) {
        const ps = ctx.presentation.pageSetup;
        ps.load("slideWidth,slideHeight");
        await ctx.sync();
        t = { w: ps.slideWidth, h: ps.slideHeight };
      } else if (SFC.has("1.8")) {
        // Exporta la slide actual y lee el tamaño desde ppt/presentation.xml
        const sl = await SFC.slideActual(ctx);
        const b64 = sl.exportAsBase64();
        await ctx.sync();
        const xml = await (await SFC.abrirZip(new Blob([SFC.base64ABytes(b64.value)]))).leer("ppt/presentation.xml");
        const m = /<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"/.exec(xml || "");
        if (m) t = { w: +m[1] / 12700, h: +m[2] / 12700 };
      }
    } catch (e) { console.warn("tamanoSlide", e); }
    t = t || { w: 960, h: 540 };
    SFC._tam[clave] = t;
    return t;
  };

  // ================================================================= ALINEAR Y ORDENAR
  SFC.alinear = (modo, aPrimera) => SFC.run(async (ctx) => {
    const s = await SFC.seleccion(ctx, 1);
    let ref, mover = s;
    if (s.length === 1) {
      const t = await SFC.tamanoSlide(ctx);
      ref = { left: 0, top: 0, width: t.w, height: t.h };          // una forma: respecto de la slide
    } else if (aPrimera) { ref = s[0]; mover = s.slice(1); }         // respecto de la primera seleccionada
    else ref = SFC.caja(s);                                          // respecto del conjunto
    for (const f of mover) {
      switch (modo) {
        case "izq": f.left = ref.left; break;
        case "centro": f.left = ref.left + (ref.width - f.width) / 2; break;
        case "der": f.left = ref.left + ref.width - f.width; break;
        case "arriba": f.top = ref.top; break;
        case "medio": f.top = ref.top + (ref.height - f.height) / 2; break;
        case "abajo": f.top = ref.top + ref.height - f.height; break;
      }
    }
    await ctx.sync();
  });

  SFC.distribuir = (horizontal) => SFC.run(async (ctx) => {
    const s = await SFC.seleccion(ctx, 3, "Selecciona al menos 3 formas para distribuir.");
    const pos = horizontal ? "left" : "top", tam = horizontal ? "width" : "height";
    const o = s.slice().sort((a, b) => a[pos] - b[pos]);
    const primero = o[0], ultimo = o[o.length - 1];
    const total = ultimo[pos] + ultimo[tam] - primero[pos];
    const suma = o.reduce((acc, f) => acc + f[tam], 0);
    const hueco = (total - suma) / (o.length - 1);
    let x = primero[pos];
    for (const f of o) { f[pos] = x; x += f[tam] + hueco; }
    await ctx.sync();
  });

  /** Pega las formas una al lado de la otra (o una debajo de la otra), sin espacio. */
  SFC.juntar = (horizontal) => SFC.run(async (ctx) => {
    const s = await SFC.seleccion(ctx, 2, "Selecciona al menos 2 formas.");
    const pos = horizontal ? "left" : "top", tam = horizontal ? "width" : "height";
    const o = s.slice().sort((a, b) => a[pos] - b[pos]);
    for (let i = 1; i < o.length; i++) o[i][pos] = o[i - 1][pos] + o[i - 1][tam];
    await ctx.sync();
  });

  /** Iguala ancho, alto o ambos a la PRIMERA forma seleccionada. */
  SFC.igualar = (modo) => SFC.run(async (ctx) => {
    const s = await SFC.seleccion(ctx, 2, "Selecciona al menos 2 formas. Se igualan a la primera que selecciones.");
    const r = s[0];
    for (const f of s.slice(1)) {
      if (modo !== "alto") f.width = r.width;
      if (modo !== "ancho") f.height = r.height;
    }
    await ctx.sync();
  });

  SFC.intercambiar = () => SFC.run(async (ctx) => {
    const s = await SFC.seleccion(ctx, 2, "Selecciona exactamente 2 formas para intercambiarlas.");
    if (s.length !== 2) throw new Aviso("Selecciona exactamente 2 formas para intercambiarlas.");
    const [a, b] = s, x = a.left, y = a.top;
    a.left = b.left; a.top = b.top; b.left = x; b.top = y;
    await ctx.sync();
  });

  SFC.ordenar = (pos) => SFC.run(async (ctx) => {
    SFC.exigir("1.8", "Ordenar");
    const s = await SFC.seleccion(ctx, 1);
    const orden = pos === "frente" || pos === "atras" ? s : s.slice().reverse();
    const v = { frente: "BringToFront", adelante: "BringForward", atras: "SendBackward", fondo: "SendToBack" }[pos];
    for (const f of orden) f.setZOrder(v);
    await ctx.sync();
  });

  SFC.agrupar = () => SFC.run(async (ctx) => {
    SFC.exigir("1.8", "Agrupar");
    const s = await SFC.seleccion(ctx, 2, "Selecciona al menos 2 formas para agrupar.");
    const sl = await SFC.slideActual(ctx);
    const g = sl.shapes.addGroup(s.map((f) => f.id));
    g.load("id");
    await ctx.sync();
    await seleccionar(ctx, [g.id]);
  });

  SFC.desagrupar = () => SFC.run(async (ctx) => {
    SFC.exigir("1.8", "Desagrupar");
    const s = await SFC.seleccion(ctx, 1);
    const grupos = s.filter((f) => f.type === "Group");
    if (!grupos.length) throw new Aviso("Selecciona un grupo.");
    for (const g of grupos) g.group.ungroup();
    await ctx.sync();
  });

  SFC.rotar = (grados) => SFC.run(async (ctx) => {
    SFC.exigir("1.10", "Rotar");
    const s = await SFC.seleccion(ctx, 1);
    s.forEach((f) => f.load("rotation"));
    await ctx.sync();
    for (const f of s) f.rotation = (((f.rotation || 0) + grados) % 360 + 360) % 360;
    await ctx.sync();
  });

  // ================================================================= POSICIÓN
  SFC.copiarPosicion = () => SFC.run(async (ctx) => {
    const s = await SFC.seleccion(ctx, 1);
    SFC.guardar("posicion", SFC.caja(s));
    SFC.mensaje("Posición copiada.", "ok");
  });

  /** modo: "ambos", "posicion" o "tamano". Varias formas se mueven y escalan como un bloque. */
  SFC.pegarPosicion = (modo) => SFC.run(async (ctx) => {
    const p = SFC.leer("posicion", null);
    if (!p) throw new Aviso("Primero copia una posición.");
    const s = await SFC.seleccion(ctx, 1);
    const c = SFC.caja(s);
    let sx = 1, sy = 1, nL = p.left, nT = p.top;
    if (modo !== "posicion") {
      if (c.width > 0.01 && p.width > 0.01) sx = p.width / c.width;
      if (c.height > 0.01 && p.height > 0.01) sy = p.height / c.height;
    }
    if (modo === "tamano") { nL = c.left; nT = c.top; }
    for (const f of s) {
      const x = nL + (f.left - c.left) * sx, y = nT + (f.top - c.top) * sy;
      f.width = f.width * sx; f.height = f.height * sy;
      f.left = x; f.top = y;
    }
    await ctx.sync();
  });

  // ================================================================= COLORES
  async function cadaForma(ctx, formas, fn) {
    // Una sincronización por forma: si una no admite el cambio (por ejemplo, una imagen sin texto), las demás siguen.
    let fallidas = 0;
    for (const f of formas) {
      try { await fn(f); await ctx.sync(); } catch (e) { fallidas++; console.warn(e); }
    }
    return fallidas;
  }

  async function expandirGrupos(ctx, formas) {
    const res = [];
    for (const f of formas) {
      if (f.type === "Group" && SFC.has("1.8")) {
        const hijos = f.group.shapes;
        hijos.load("items/id,items/name,items/type");
        await ctx.sync();
        res.push(...(await expandirGrupos(ctx, hijos.items)));
      } else res.push(f);
    }
    return res;
  }

  /** destino: "relleno", "linea" o "texto". hex: "D92D3A" o "NONE". */
  SFC.aplicarColor = (destino, hex) => SFC.run(async (ctx) => {
    const ninguno = SFC.esNinguno(hex), col = ninguno ? null : SFC.hex(hex);
    if (destino === "texto") {
      if (ninguno) throw new Aviso("Elige un color para el texto.");
      // Texto marcado dentro de una forma: solo ese texto
      const tr = ctx.presentation.getSelectedTextRangeOrNullObject();
      tr.load("length");
      await ctx.sync();
      if (!tr.isNullObject && tr.length > 0) { tr.font.color = col; await ctx.sync(); return; }
    }
    const formas = await expandirGrupos(ctx, await SFC.seleccion(ctx, 1, "Selecciona una o más formas, una tabla o texto."));
    // La única forma de ocultar un borde es su transparencia, y PowerPoint de Windows la aplica al revés
    if (destino === "linea" && ninguno && formas.every((f) => f.type === "Table")) throw new Aviso("Para quitar los bordes de una tabla usa Diseño de tabla > Bordes > Sin borde.");
    const fallidas = await cadaForma(ctx, formas, (f) => {
      if (f.type === "Table") return colorTabla(f, destino, col);
      if (destino === "relleno") {
        if (ninguno) f.fill.clear();
        else { f.fill.setSolidColor(col); f.fill.transparency = 0; }
      } else if (destino === "linea") {
        if (ninguno) f.lineFormat.visible = false;
        else { f.lineFormat.visible = true; f.lineFormat.color = col; }
      } else f.textFrame.textRange.font.color = col;
    });
    if (fallidas === formas.length) SFC.mensaje("Esa forma no admite este color.", "info");
  });

  // En tablas Office.js no informa qué celdas están marcadas: el color se aplica a toda la tabla.
  function colorTabla(f, destino, col) {
    SFC.exigir("1.9", "Colorear tablas");
    const t = f.getTable();
    t.load("rowCount,columnCount");
    return t.context.sync().then(() => {
      for (let r = 0; r < t.rowCount; r++)
        for (let c = 0; c < t.columnCount; c++) {
          const cel = t.getCellOrNullObject(r, c);
          if (destino === "relleno") { if (col) cel.fill.setSolidColor(col); else cel.fill.clear(); }
          else if (destino === "texto") cel.font.color = col;
          else for (const lado of ["top", "bottom", "left", "right"]) {
            const b = cel.borders[lado];
            if (col) { b.color = col; b.weight = 0.75; }
          }
        }
    });
  }

  SFC.transparencia = (valor) => SFC.run(async (ctx) => {
    const formas = await expandirGrupos(ctx, await SFC.seleccion(ctx, 1));
    await cadaForma(ctx, formas, (f) => { f.fill.transparency = valor; });
  });

  /** "Cuentagotas" dentro de PowerPoint: copia relleno, línea y letra de la primera forma seleccionada. */
  SFC.copiarFormato = () => SFC.run(async (ctx) => {
    const [f] = await SFC.seleccion(ctx, 1);
    const fmt = {};
    try { f.fill.load("type,foregroundColor,transparency"); await ctx.sync(); fmt.fill = { type: f.fill.type, color: f.fill.foregroundColor, tr: f.fill.transparency }; } catch (e) {}
    try { f.lineFormat.load("visible,color,weight,dashStyle"); await ctx.sync(); fmt.line = { v: f.lineFormat.visible, color: f.lineFormat.color, w: f.lineFormat.weight, dash: f.lineFormat.dashStyle }; } catch (e) {}
    try { const ft = f.textFrame.textRange.font; ft.load("name,size,color,bold,italic"); await ctx.sync(); fmt.font = { name: ft.name, size: ft.size, color: ft.color, bold: ft.bold, italic: ft.italic }; } catch (e) {}
    SFC.guardar("formato", fmt);
    SFC.mensaje("Formato copiado. Selecciona otras formas y usa Pegar formato.", "ok");
  });

  SFC.pegarFormato = () => SFC.run(async (ctx) => {
    const fmt = SFC.leer("formato", null);
    if (!fmt) throw new Aviso("Primero copia el formato de una forma.");
    const formas = await SFC.seleccion(ctx, 1);
    await cadaForma(ctx, formas, (f) => {
      if (fmt.fill) {
        if (fmt.fill.type === "NoFill") f.fill.clear();
        else if (fmt.fill.color) { f.fill.setSolidColor(fmt.fill.color); f.fill.transparency = fmt.fill.tr || 0; }
      }
      if (fmt.line) {
        f.lineFormat.visible = !!fmt.line.v;
        if (fmt.line.v) { if (fmt.line.color) f.lineFormat.color = fmt.line.color; if (fmt.line.w) f.lineFormat.weight = fmt.line.w; if (fmt.line.dash) f.lineFormat.dashStyle = fmt.line.dash; }
      }
    });
    if (fmt.font) await cadaForma(ctx, formas, (f) => {
      const ft = f.textFrame.textRange.font;
      if (fmt.font.name) ft.name = fmt.font.name;
      if (fmt.font.size) ft.size = fmt.font.size;
      if (fmt.font.color) ft.color = fmt.font.color;
      if (fmt.font.bold != null) ft.bold = fmt.font.bold;
      if (fmt.font.italic != null) ft.italic = fmt.font.italic;
    });
  });

  // ================================================================= ELEMENTOS
  async function nuevaForma(ctx, tipo, x, y, w, h, nombre) {
    const sl = await SFC.slideActual(ctx);
    const s = sl.shapes.addGeometricShape(tipo, { left: x, top: y, width: w, height: h });
    s.name = nombre + "_" + Date.now().toString(36);
    return { s, sl };
  }

  async function seleccionar(ctx, ids) {
    try { (await SFC.slideActual(ctx)).setSelectedShapes(ids); await ctx.sync(); } catch (e) { /* no se pudo seleccionar: el cambio ya está hecho */ }
  }

  function textoForma(s, texto, opt) {
    const tf = s.textFrame;
    tf.wordWrap = true;
    tf.autoSizeSetting = "AutoSizeNone";
    tf.verticalAlignment = "Middle";
    if (opt.margen != null) { tf.leftMargin = tf.rightMargin = tf.topMargin = tf.bottomMargin = opt.margen; }
    tf.textRange.text = texto;
    const ft = tf.textRange.font;
    if (opt.fuente) ft.name = opt.fuente;
    ft.size = opt.tam || 12;
    ft.bold = !!opt.negrita;
    ft.color = opt.color || "#000000";
    tf.textRange.paragraphFormat.horizontalAlignment = opt.alinear || "Left";
  }

  /** Sello de estado (DRAFT, PRELIMINAR...). Si la slide ya tiene uno, se quita. */
  SFC.sello = (texto) => SFC.run(async (ctx) => {
    const sl = await SFC.slideActual(ctx);
    sl.shapes.load("items/name");
    await ctx.sync();
    const previos = sl.shapes.items.filter((x) => x.name.startsWith("SgDraft"));
    if (previos.length) {
      previos.forEach((x) => x.delete());
      await ctx.sync();
      if (!texto || texto === "quitar") return;
    }
    if (!texto || texto === "quitar") throw new Aviso("La slide no tiene sello.");
    const t = await SFC.tamanoSlide(ctx);
    const w = 100, h = 20;
    const { s } = await nuevaForma(ctx, "Rectangle", t.w - 36 - w, 14, w, h, "SgDraft");
    s.fill.setSolidColor("#FFFFFF");
    s.lineFormat.color = SFC.hex(SFC.fijo("rojo")); s.lineFormat.weight = 1;
    textoForma(s, texto, { tam: 10, negrita: true, color: SFC.hex(SFC.fijo("rojo")), alinear: "Center", margen: 1 });
    await ctx.sync();
  });

  SFC.commentBox = () => SFC.run(async (ctx) => {
    const { s } = await nuevaForma(ctx, "WedgeRRectCallout", 442.4, 134, 114.3, 26.25, "SgComment");
    s.fill.setSolidColor(SFC.hex(SFC.fijo("nota")));
    s.lineFormat.color = "#000000"; s.lineFormat.weight = 0.75;
    textoForma(s, "SF: ", { fuente: "Arial", tam: 10.5, negrita: true, margen: 2.83 });
    s.load("id");
    await ctx.sync();
    await seleccionar(ctx, [s.id]);
  });

  SFC.callout = () => SFC.run(async (ctx) => {
    const t = await SFC.tamanoSlide(ctx);
    const w = 86.9, h = 45.5;
    const { s } = await nuevaForma(ctx, "WedgeRectCallout", (t.w - w) / 2, (t.h - h) / 2, w, h, "SgCallout");
    s.fill.setSolidColor("#FFFFFF");
    s.lineFormat.color = SFC.hex(SFC.fijo("rojo")); s.lineFormat.weight = 1.5;
    textoForma(s, "Callout note goes here.", { tam: 12, color: SFC.hex(SFC.fijo("rojo")), margen: 5.68 });
    s.load("id");
    await ctx.sync();
    await seleccionar(ctx, [s.id]);
  });

  /** Posición para insertar: a la derecha de lo seleccionado o al centro de la slide. */
  async function lugar(ctx, w, h) {
    const sr = ctx.presentation.getSelectedShapes();
    sr.load("items/left,items/top,items/width,items/height");
    await ctx.sync();
    if (sr.items.length) {
      const c = SFC.caja(sr.items);
      return { x: c.left + c.width + 8, y: c.top + (c.height - h) / 2 };
    }
    const t = await SFC.tamanoSlide(ctx);
    return { x: (t.w - w) / 2, y: (t.h - h) / 2 };
  }


  SFC.semaforo = (color) => SFC.run(async (ctx) => {
    const lado = 16, p = await lugar(ctx, lado, lado);
    const { s } = await nuevaForma(ctx, "Ellipse", p.x, p.y, lado, lado, "SgSemaforo");
    s.fill.setSolidColor(SFC.hex(SFC.fijo(color) || color));
    s.lineFormat.visible = false;
    s.load("id");
    await ctx.sync();
    await seleccionar(ctx, [s.id]);
  });

  /** Círculo numerado. Si hay un círculo numerado seleccionado, el nuevo sigue la numeración. */
  SFC.numero = () => SFC.run(async (ctx) => {
    let n = SFC.leer("ultimoNumero", 0) + 1;
    const sr = ctx.presentation.getSelectedShapes();
    sr.load("items/name");
    await ctx.sync();
    if (!sr.items.length || !sr.items[0].name.startsWith("SgNumero")) n = 1;
    const lado = 22, p = await lugar(ctx, lado, lado);
    const col = SFC.hex(SFC.colorPrincipal());
    const { s } = await nuevaForma(ctx, "Ellipse", p.x, p.y, lado, lado, "SgNumero");
    s.fill.setSolidColor(col);
    s.lineFormat.visible = false;
    textoForma(s, String(n), { tam: 11, negrita: true, color: "#FFFFFF", alinear: "Center", margen: 0 });
    s.load("id");
    await ctx.sync();
    SFC.guardar("ultimoNumero", n);
    await seleccionar(ctx, [s.id]);
  });

  // ---------------------------------------------------------------- cuadros, headers, chevrones, listas y notas
  const MARGEN = 36, ARRIBA = 120, CUERPO = 155;

  /** Agrupa si esta versión lo permite y deja seleccionado lo insertado. */
  async function juntarYSeleccionar(ctx, sl, formas, nombre) {
    formas.forEach((f) => f.load("id"));
    await ctx.sync();
    let ids = formas.map((f) => f.id);
    if (ids.length > 1 && SFC.has("1.8")) {
      const g = sl.shapes.addGroup(ids);
      g.name = nombre + "_" + Date.now().toString(36);
      g.load("id");
      await ctx.sync();
      ids = [g.id];
    }
    await seleccionar(ctx, ids);
  }

  /** Cuadro con el color principal y texto centrado que contrasta con el fondo. */
  SFC.cuadro = (redondeado) => SFC.run(async (ctx) => {
    const col = SFC.colorPrincipal();
    const { s, sl } = await nuevaForma(ctx, redondeado ? "RoundRectangle" : "Rectangle", MARGEN, CUERPO, 200, 60, "SgCuadro");
    s.fill.setSolidColor(SFC.hex(col));
    s.lineFormat.visible = false;
    if (redondeado && SFC.has("1.10")) s.adjustments.set(0, 0.1);
    textoForma(s, "Texto", { tam: 14, color: SFC.esOscuro(col) ? "#FFFFFF" : "#000000", alinear: "Center", margen: 5 });
    await juntarYSeleccionar(ctx, sl, [s], "SgCuadro");
  });

  /** Headers de n columnas: título en negrita con una línea debajo, repartidos entre los márgenes. */
  SFC.headers = (n) => SFC.run(async (ctx) => {
    const t = await SFC.tamanoSlide(ctx), sl = await SFC.slideActual(ctx), sep = 24, alto = 24, w = (t.w - 2 * MARGEN - (n - 1) * sep) / n;
    const formas = [];
    for (let i = 0; i < n; i++) {
      const x = MARGEN + i * (w + sep);
      const tx = sl.shapes.addTextBox("Header", { left: x, top: ARRIBA, width: w, height: alto });
      tx.name = "SgHeaderTexto_" + i;
      textoForma(tx, "Header", { tam: 16, negrita: true, margen: 2.8 });
      // Un rectángulo fino: addLine no respeta un alto de 0 y la línea sale inclinada
      const ln = sl.shapes.addGeometricShape("Rectangle", { left: x, top: ARRIBA + alto + 2, width: w, height: 1.5 });
      ln.name = "SgHeaderLinea_" + i;
      ln.fill.setSolidColor(SFC.hex(SFC.colorPrincipal())); ln.lineFormat.visible = false;
      formas.push(tx, ln);
    }
    await juntarYSeleccionar(ctx, sl, formas, "SgHeader");
  });

  /** Proceso de n etapas con flechas encajadas. */
  SFC.chevrones = (n) => SFC.run(async (ctx) => {
    const t = await SFC.tamanoSlide(ctx), sl = await SFC.slideActual(ctx), alto = 46, sep = 3, W = t.w - 2 * MARGEN;
    // Sin acceso a la punta (versiones anteriores a 1.10) queda la de fábrica, que mide media altura
    const punta = SFC.has("1.10") ? 0.25 : 0.5, d = punta * alto, w = (W + (n - 1) * (d - sep)) / n, col = SFC.colorPrincipal();
    const formas = [];
    for (let i = 0; i < n; i++) {
      const s = sl.shapes.addGeometricShape(i ? "Chevron" : "HomePlate", { left: MARGEN + i * (w - d + sep), top: ARRIBA, width: w, height: alto });
      s.name = "SgChevron_" + i;
      if (SFC.has("1.10")) s.adjustments.set(0, punta);
      s.fill.setSolidColor(SFC.hex(col));
      s.lineFormat.visible = false;
      textoForma(s, "Etapa " + (i + 1), { tam: 14, color: SFC.esOscuro(col) ? "#FFFFFF" : "#000000", alinear: "Center", margen: 2.8 });
      formas.push(s);
    }
    await juntarYSeleccionar(ctx, sl, formas, "SgChevrones");
  });

  async function cuadroDeTexto(ctx, texto, caja, nombre, opt) {
    const sl = await SFC.slideActual(ctx);
    const s = sl.shapes.addTextBox(texto, { left: caja[0], top: caja[1], width: caja[2], height: caja[3] });
    s.name = nombre + "_" + Date.now().toString(36);
    textoForma(s, texto, opt);
    s.textFrame.verticalAlignment = opt.vertical || "Top";
    return { s, sl };
  }

  SFC.lista = () => SFC.run(async (ctx) => {
    const { s, sl } = await cuadroDeTexto(ctx, "Texto\nTexto\nTexto", [MARGEN, CUERPO, 300, 70], "SgLista", { tam: 14, margen: 2.8 });
    s.textFrame.textRange.paragraphFormat.bulletFormat.visible = true;
    await juntarYSeleccionar(ctx, sl, [s], "SgLista");
  });

  SFC.notaAlPie = () => SFC.run(async (ctx) => {
    const t = await SFC.tamanoSlide(ctx);
    const { s, sl } = await cuadroDeTexto(ctx, "Nota: \nFuente: ", [MARGEN, t.h - 44 - 24, t.w - 2 * MARGEN, 24], "SgNota", { tam: 8, color: "#5B6775", margen: 0, vertical: "Bottom" });
    await juntarYSeleccionar(ctx, sl, [s], "SgNota");
  });

  // ---------------------------------------------------------------- archivos del equipo (los elige la persona; no salen de PowerPoint)
  /** Inserta una imagen del equipo, sin deformarla, en a lo más 40% del ancho y 50% del alto de la slide. */
  SFC.insertarImagen = async function (archivo) {
    const url = await new Promise((ok, mal) => { const r = new FileReader(); r.onload = () => ok(String(r.result)); r.onerror = () => mal(r.error); r.readAsDataURL(archivo); });
    const img = await new Promise((ok, mal) => { const i = new Image(); i.onload = () => ok(i); i.onerror = () => mal(new Error("formato de imagen no compatible")); i.src = url; });
    let t = { w: 960, h: 540 };
    try { await PowerPoint.run(async (ctx) => { t = await SFC.tamanoSlide(ctx); }); } catch (e) {}
    const f = Math.min((t.w * 0.4) / img.width, (t.h * 0.5) / img.height), w = img.width * f, h = img.height * f;
    await SFC.insertarBinario(url.slice(url.indexOf(",") + 1), Office.CoercionType.Image,
      { imageLeft: (t.w - w) / 2, imageTop: (t.h - h) / 2, imageWidth: w, imageHeight: h });
  };

  const sinMarcas = (x) => x.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");

  /** Texto de cada slide de un .pptx, en el orden de la presentación. Devuelve [{n, id, titulo, texto}]. */
  SFC.leerSlidesDeArchivo = async function (archivo) {
    const zip = await SFC.abrirZip(archivo);
    const pres = await zip.leer("ppt/presentation.xml"), rels = await zip.leer("ppt/_rels/presentation.xml.rels");
    if (!pres || !rels) throw new Aviso(archivo.name + " no es una presentación .pptx.");
    const destino = {};
    for (const m of rels.match(/<Relationship\b[^>]*>/g) || []) {
      const id = /\bId="([^"]+)"/.exec(m), a = /\bTarget="([^"]+)"/.exec(m);
      if (id && a) destino[id[1]] = a[1].startsWith("/") ? a[1].slice(1) : "ppt/" + a[1];
    }
    const res = [];
    for (const m of pres.match(/<p:sldId\b[^>]*>/g) || []) {
      const id = /\sid="(\d+)"/.exec(m), rid = /\br:id="([^"]+)"/.exec(m);
      const xml = id && rid ? await zip.leer(destino[rid[1]]) : null;
      if (!xml) continue;
      const textos = (s) => (s.match(/<a:p>[\s\S]*?<\/a:p>|<a:p [\s\S]*?<\/a:p>/g) || [])
        .map((p) => sinMarcas((p.match(/<a:t>[^<]*<\/a:t>/g) || []).map((x) => x.slice(5, -6)).join(""))).filter((x) => x.trim());
      const conTitulo = (xml.match(/<p:sp>[\s\S]*?<\/p:sp>|<p:sp [\s\S]*?<\/p:sp>/g) || []).find((s) => /<p:ph\b[^>]*type="(title|ctrTitle)"/.test(s));
      const todos = textos(xml), titulo = conTitulo ? textos(conTitulo).join(" ") : "";
      res.push({ n: res.length + 1, id: id[1], titulo: titulo || todos[0] || "(sin texto)", texto: todos.join(" · ") });
    }
    return res;
  };

  /** Inserta slides de un .pptx del equipo después de la slide actual. ids: identificadores que entrega leerSlidesDeArchivo. */
  SFC.insertarDeArchivo = (archivo, ids, conservarDiseno) => SFC.run(async (ctx) => {
    const b64 = SFC.bytesABase64(await archivo.arrayBuffer());
    const op = { formatting: conservarDiseno ? "KeepSourceFormatting" : "UseDestinationTheme", sourceSlideIds: ids.map((x) => x + "#") };
    try { op.targetSlideId = (await SFC.slideActual(ctx)).id; } catch (e) { if (!(e instanceof Aviso)) throw e; }
    ctx.presentation.insertSlidesFromBase64(b64, op);
    await ctx.sync();
  });

  // ---------------------------------------------------------------- SVG (íconos y símbolos)
  /** Inserta un SVG en la slide actual (queda como gráfico; PowerPoint permite convertirlo a forma). */
  SFC.insertarSvg = (svg, opciones) => SFC.insertarBinario(svg, Office.CoercionType.XmlSvg, opciones);

  SFC.insertarBinario = function (datos, tipo, opciones) {
    return new Promise((resolve, reject) => {
      Office.context.document.setSelectedDataAsync(datos, Object.assign({ coercionType: tipo }, opciones), (r) =>
        r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error));
    });
  };

  /** Nombra lo recién insertado (queda seleccionado) para reconocerlo después. */
  SFC.nombrarSeleccion = async function (prefijo) {
    try {
      await PowerPoint.run(async (ctx) => {
        const sr = ctx.presentation.getSelectedShapes();
        sr.load("items/name");
        await ctx.sync();
        if (sr.items.length === 1) { sr.items[0].name = prefijo + "_" + Date.now().toString(36); await ctx.sync(); }
      });
    } catch (e) { /* no es importante */ }
  };

  /** Lugar para insertar un SVG (opciones de setSelectedDataAsync). */
  SFC.lugarSvg = async function (w, h) {
    let p = null;
    try { await PowerPoint.run(async (ctx) => { p = await lugar(ctx, w, h); }); } catch (e) {}
    return p ? { imageLeft: p.x, imageTop: p.y, imageWidth: w, imageHeight: h } : { imageWidth: w, imageHeight: h };
  };

  /** Bola de Harvey (0, 25, 50, 75, 100). */
  SFC.svgHarvey = function (pct, color) {
    const c = SFC.hex(color || SFC.colorPrincipal());
    let porcion = "";
    if (pct >= 100) porcion = `<circle cx="50" cy="50" r="46" fill="${c}"/>`;
    else if (pct > 0) {
      const a = (pct / 100) * 2 * Math.PI, x = 50 + 46 * Math.sin(a), y = 50 - 46 * Math.cos(a);
      porcion = `<path d="M50 50 L50 4 A46 46 0 ${pct > 50 ? 1 : 0} 1 ${x.toFixed(2)} ${y.toFixed(2)} Z" fill="${c}"/>`;
    }
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" width="100" height="100"><circle cx="50" cy="50" r="46" fill="#FFFFFF" stroke="${c}" stroke-width="6"/>${porcion}</svg>`;
  };

  /** Símbolos: check, cruz, flechas, más, menos, pregunta. estilo: "solo" o "circulo". */
  SFC.SIMBOLOS = {
    check: "M24 52 L42 70 L76 32",
    cruz: "M30 30 L70 70 M70 30 L30 70",
    mas: "M50 26 L50 74 M26 50 L74 50",
    menos: "M26 50 L74 50",
    arriba: "M50 76 L50 26 M30 44 L50 24 L70 44",
    abajo: "M50 24 L50 74 M30 56 L50 76 L70 56",
    derecha: "M24 50 L74 50 M56 30 L76 50 L56 70",
    subiendo: "M30 70 L68 32 M42 30 L70 30 L70 58",
    bajando: "M30 30 L68 68 M42 70 L70 70 L70 42",
    pregunta: "M36 38 C36 22 64 22 64 38 C64 50 50 50 50 62 M50 74 L50 76",
  };
  SFC.svgSimbolo = function (nombre, estilo, color) {
    const c = SFC.hex(color || SFC.colorPrincipal());
    const d = SFC.SIMBOLOS[nombre];
    if (estilo === "circulo")
      return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" width="100" height="100"><circle cx="50" cy="50" r="48" fill="${c}"/><path d="${d}" fill="none" stroke="#FFFFFF" stroke-width="10" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" width="100" height="100"><path d="${d}" fill="none" stroke="${c}" stroke-width="12" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
  };

  /** Ícono de la biblioteca. estilo: "solido", "contorno" o "solo". */
  SFC.svgIcono = function (ic, estilo, color) {
    const c = SFC.hex(color || SFC.colorPrincipal());
    const [cx, cy, rx, ry] = ic.f || [50, 50, 50, 50];
    const w = ic.w || 100, h = ic.h || 100;
    let s = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}">`;
    if (estilo === "solido") s += `<ellipse cx="${cx}" cy="${cy}" rx="${rx}" ry="${ry}" fill="${c}"/>`;
    if (estilo === "contorno" && ic.a) s += `<path d="${ic.a}" fill="${c}" fill-rule="evenodd"/>`;
    if (ic.g) s += `<path d="${ic.g}" fill="${estilo === "solido" ? "#FFFFFF" : c}" fill-rule="evenodd"/>`;
    return s + "</svg>";
  };

  // ================================================================= TABLAS
  function soloTabla19() {
    SFC.exigir("1.9", "Herramientas de tablas");
  }
  async function tablaSeleccionada(ctx) {
    soloTabla19();
    const s = await SFC.seleccion(ctx, 1, "Selecciona una tabla.");
    const f = s.find((x) => x.type === "Table");
    if (!f) throw new Aviso("Selecciona una tabla.");
    const t = f.getTable();
    t.load("rowCount,columnCount");
    await ctx.sync();
    return t;
  }

  SFC.tablaNueva = (filas, columnas) => SFC.run(async (ctx) => {
    soloTabla19();
    const t = await SFC.tamanoSlide(ctx);
    const sl = await SFC.slideActual(ctx);
    const ancho = Math.min(t.w - 80, columnas * 120);
    const shp = sl.shapes.addTable(filas, columnas, { left: (t.w - ancho) / 2, top: t.h * 0.25, width: ancho });
    shp.load("id");
    await ctx.sync();
    await formatearTabla(ctx, shp.getTable());
    await seleccionar(ctx, [shp.id]);
  });

  SFC.formatearTabla = () => SFC.run(async (ctx) => { await formatearTabla(ctx, await tablaSeleccionada(ctx)); });

  /** Formato de empresa: encabezado con el color principal y letra blanca, cuerpo sin relleno y líneas finas grises. */
  async function formatearTabla(ctx, t) {
    t.load("rowCount,columnCount");
    await ctx.sync();
    const col = SFC.hex(SFC.colorPrincipal());
    t.styleSettings.style = "NoStyleNoGrid";        // sin esto, las celdas sin relleno muestran las bandas del estilo de PowerPoint
    for (let r = 0; r < t.rowCount; r++)
      for (let c = 0; c < t.columnCount; c++) {
        const cel = t.getCellOrNullObject(r, c);
        if (r === 0) { cel.fill.setSolidColor(col); cel.font.color = "#FFFFFF"; cel.font.bold = true; }
        else { cel.fill.clear(); cel.font.color = "#000000"; cel.font.bold = false; }
        cel.font.size = 12;
        // Sin tocar transparency: el estilo ya no trae bordes, y PowerPoint de Windows la aplica al revés (0 = invisible).
        // Las líneas interiores solo se ven si también se pone el borde de arriba de la fila siguiente.
        for (const b of r ? ["top", "bottom"] : ["bottom"]) { cel.borders[b].color = SFC.hex(SFC.fijo("borde")); cel.borders[b].weight = 0.75; }
      }
    await ctx.sync();
  }

  SFC.tablaAgregar = (que) => SFC.run(async (ctx) => {
    const t = await tablaSeleccionada(ctx);
    if (que === "fila") t.rows.add(null, 1); else t.columns.add(null, 1);
    await ctx.sync();
  });

  SFC.tablaQuitarUltima = (que) => SFC.run(async (ctx) => {
    const t = await tablaSeleccionada(ctx);
    if (que === "fila") { if (t.rowCount > 1) t.rows.getItemAt(t.rowCount - 1).delete(); }
    else if (t.columnCount > 1) t.columns.getItemAt(t.columnCount - 1).delete();
    await ctx.sync();
  });

  /** Suma cada columna numérica en una fila nueva al final. */
  SFC.tablaTotales = () => SFC.run(async (ctx) => {
    const t = await tablaSeleccionada(ctx);
    t.load("values");
    await ctx.sync();
    const vals = t.values;
    const num = (s) => {
      const limpio = String(s || "").replace(/[^\d,.\-]/g, "");
      if (!limpio) return NaN;
      // 1.234,5 (coma decimal) o 1,234.5 (punto decimal)
      const n = /,\d{1,2}$/.test(limpio) ? limpio.replace(/\./g, "").replace(",", ".") : limpio.replace(/,/g, "");
      return parseFloat(n);
    };
    const sumas = [];
    for (let c = 0; c < t.columnCount; c++) {
      let s = 0, hay = false;
      for (let r = 1; r < vals.length; r++) { const v = num(vals[r][c]); if (!isNaN(v)) { s += v; hay = true; } }
      sumas.push(hay ? s : null);
    }
    t.rows.add(null, 1);
    await ctx.sync();
    const fila = t.rowCount;  // índice de la fila nueva (0-based = cantidad anterior)
    for (let c = 0; c < t.columnCount; c++) {
      const cel = t.getCellOrNullObject(fila, c);
      cel.text = c === 0 && sumas[0] == null ? "Total" : sumas[c] == null ? "" : sumas[c].toLocaleString("es-CL", { maximumFractionDigits: 2 });
      cel.font.bold = true;
    }
    await ctx.sync();
  });

  // ================================================================= REVISIÓN (Slide Scanner)
  function interno(nombre) {
    if (nombre.startsWith("SgColumnas") || nombre.startsWith("btfpColumnIndicator")) return 1;
    if (nombre.startsWith("SgDraft") || nombre.startsWith("btfpStatusSticker")) return 2;
    if (nombre.startsWith("SgComment") || nombre === "CommentBox") return 3;
    return 0;
  }

  /** Revisa toda la presentación. Devuelve [{slide, slideId, shapeId, texto}]. */
  SFC.escanear = async function () {
    const res = [];
    await PowerPoint.run(async (ctx) => {
      const t = await SFC.tamanoSlide(ctx);
      const slides = ctx.presentation.slides;
      slides.load("items/id");
      await ctx.sync();
      const titulos = [];
      for (let i = 0; i < slides.items.length; i++) {
        const sl = slides.items[i];
        const shapes = sl.shapes;
        shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
        await ctx.sync();
        const add = (sh, texto) => res.push({ slide: i + 1, slideId: sl.id, shapeId: sh ? sh.id : null, texto });
        let tieneTitulo = false, hayPlaceholderTitulo = false;
        for (const sh of shapes.items) {
          const tipoInterno = interno(sh.name);
          if (tipoInterno === 1) continue;
          if (tipoInterno === 2) { add(sh, "Tiene marca DRAFT"); continue; }
          if (tipoInterno === 3) { add(sh, "Tiene un comment box"); continue; }
          if (sh.name.toLowerCase().startsWith("think-cell")) continue;
          if (sh.left + sh.width < 0 || sh.top + sh.height < 0 || sh.left > t.w || sh.top > t.h)
            add(sh, "Figura completamente fuera de la slide (" + sh.name + ")");
          else if (sh.left < -1 || sh.top < -1 || sh.left + sh.width > t.w + 1 || sh.top + sh.height > t.h + 1)
            add(sh, "Figura que se sale del borde (" + sh.name + ")");

          if (["GeometricShape", "TextBox", "Placeholder", "Callout"].includes(sh.type)) {
            try {
              const tr = sh.textFrame.textRange;
              tr.load("text");
              tr.font.load("size");
              let ph = null;
              if (sh.type === "Placeholder" && SFC.has("1.8")) { ph = sh.placeholderFormat; ph.load("type"); }
              await ctx.sync();
              const texto = (tr.text || "").trim();
              const esTitulo = ph && (ph.type === "Title" || ph.type === "CenterTitle");
              if (esTitulo) {
                hayPlaceholderTitulo = true;
                if (texto) { tieneTitulo = true; if (tr.font.size) titulos.push({ slide: i + 1, slideId: sl.id, shapeId: sh.id, tam: tr.font.size }); }
              } else if (sh.type === "Placeholder" && !texto && ph && ["Body", "Subtitle", "Content", "Object"].includes(ph.type))
                add(sh, "Marcador de posición vacío (" + sh.name + ")");
              if (texto && tr.font.size && tr.font.size < 8) add(sh, "Letra muy chica: " + tr.font.size + " pt (" + sh.name + ")");
            } catch (e) { /* forma sin texto */ }
          }
        }
        if (hayPlaceholderTitulo && !tieneTitulo) add(null, "Slide sin título");
      }
      // Títulos con tamaño distinto al más común
      const cuenta = {};
      titulos.forEach((x) => (cuenta[x.tam] = (cuenta[x.tam] || 0) + 1));
      const moda = Object.keys(cuenta).sort((a, b) => cuenta[b] - cuenta[a])[0];
      titulos.filter((x) => String(x.tam) !== moda).forEach((x) =>
        res.push({ slide: x.slide, slideId: x.slideId, shapeId: x.shapeId, texto: "Título de " + x.tam + " pt (la mayoría usa " + moda + " pt)" }));
    });
    return res.sort((a, b) => a.slide - b.slide);
  };

  SFC.irA = async function (h) {
    try {
      await PowerPoint.run(async (ctx) => {
        ctx.presentation.setSelectedSlides([h.slideId]);
        await ctx.sync();
        if (h.shapeId) { (await SFC.slideActual(ctx)).setSelectedShapes([h.shapeId]); await ctx.sync(); }
      });
    } catch (e) { console.warn(e); }
  };

  /** Cuenta o quita DRAFT, comment boxes y guías de columnas de toda la presentación. */
  SFC.marcasInternas = async function (quitar) {
    const c = [0, 0, 0];
    await PowerPoint.run(async (ctx) => {
      const slides = ctx.presentation.slides;
      slides.load("items");
      await ctx.sync();
      for (const sl of slides.items) {
        sl.shapes.load("items/name");
        await ctx.sync();
        for (const sh of sl.shapes.items) {
          const t = interno(sh.name);
          if (t) { c[t - 1]++; if (quitar) sh.delete(); }
        }
        if (quitar) await ctx.sync();
      }
    });
    return { guias: c[0], draft: c[1], comentarios: c[2] };
  };
})();
