/* SFC Toolbox 365 - revisión de modelos, precedentes, gráficos e imágenes de Excel. */
(function () {
  "use strict";
  const SFC = window.SFC, F = SFC.F, X = SFC.X, Aviso = SFC.Aviso, n0 = X.n0, C = X.C;
  const P = () => SFC.hex(SFC.colorPrincipal());
  const letraSobre = (hex) => (SFC.esOscuro(hex) ? "#FFFFFF" : "#000000");
  const esFormula = (f, v) => typeof f === "string" && f.length > 1 && f[0] === "=" && f !== v;

  // ---------------------------------------------------------------- lectura de una hoja
  const MAX_HOJA = 1000000, MARCA = "SFC model check";
  /** Categorías de la revisión: [nombre, por qué importa, es importante]. */
  const CATEGORIAS = {
    err: ["Errores en celdas", "#N/A, #DIV/0!, #REF!, #VALUE!... Corrígelos o contrólalos con IFERROR.", true],
    ext: ["Vínculos a otros archivos", "Fórmulas que leen otro libro: se rompen al mover o enviar el archivo.", true],
    names: ["Nombres rotos", "Nombres definidos que apuntan a #REF!.", true],
    inc: ["Fórmulas distintas a sus vecinas", "Rompen el patrón de su fila o columna: posible error al copiar.", true],
    hard: ["Números escritos en fórmulas", "Supuestos escondidos dentro de una fórmula: llévalos a una celda de input.", false],
    txtnum: ["Números guardados como texto", "No suman ni se comparan como números.", false],
    vol: ["Funciones volátiles", "OFFSET, INDIRECT, NOW, TODAY, RAND...: recalculan siempre y hacen lento el modelo.", false],
    hid: ["Hojas ocultas", "Revisa que no escondan algo que el lector debería ver, o que no debería.", false],
    merge: ["Hojas con celdas combinadas", "Dificultan copiar, ordenar y filtrar. Prefiere «Centrar en selección».", false],
  };
  X.CATEGORIAS = CATEGORIAS;

  /** Recorre un rango usado (con sus índices cargados) y llama agregar(categoria, celda, detalle, [fila, columna]). */
  async function revisarRango(ctx, u, agregar) {
    const rc = [], a1 = [], F0 = u.rowIndex + 1, C0 = u.columnIndex + 1, dir = (f, c) => F.letra(c) + f;
    await X.porBloques(ctx, [u], "formulas,formulasR1C1,values,valueTypes", ({ r, f0, c0 }) => {
      r.formulas.forEach((fila, i) => {
        rc.push(r.formulasR1C1[i]); a1.push(fila);
        fila.forEach((f, j) => {
          const v = r.values[i][j], esF = esFormula(f, v), ver = (cat, det) => agregar(cat, dir(f0 + i, c0 + j), det, [f0 + i, c0 + j]);
          if (r.valueTypes[i][j] === "Error") ver("err", v + (esF ? "   " + f : ""));
          if (esF) {
            const h = F.hardcodes(f), vol = F.volatil(f);
            if (h.length) ver("hard", h.join(" ") + "   " + f);
            if (vol) ver("vol", vol + "   " + f);
            if (F.tipo(f) === "archivo") ver("ext", f);
            if (f.includes("#REF!")) ver("ref", f);
          } else if (typeof v === "string" && v.length < 25 && /^\s*[\d(-]/.test(v) && !/[%$]/.test(v) && F.leerNumero(v) != null) ver("txtnum", v);
          else if (typeof v === "number" && r.valueTypes[i][j] !== "Error") ver("num", String(v));
        });
      });
    });
    rc.forEach((fila, i) => fila.forEach((_, j) => { if (F.rompePatron(rc, i, j)) agregar("inc", dir(F0 + i, C0 + j), a1[i][j], [F0 + i, C0 + j]); }));
  }

  const NADA = { hard: "No hay números escritos a mano en las fórmulas.", inc: "No hay fórmulas distintas a sus vecinas.", ref: "No hay #REF! ni nombres rotos.", num: "No hay números escritos a mano.", err: "No hay errores." };
  /** Busca en la selección (o en toda la hoja si hay una sola celda), selecciona lo encontrado y lo deja en SFC.X.hallazgos para el panel. */
  X.buscar = (cat) => SFC.run(async (ctx) => {
    const { ws, areas } = await X.areasUsadas(ctx, true), celdas = [], lista = [];
    for (const u of areas) await revisarRango(ctx, u, (c, celda, detalle, pos) => { if (c === cat) { celdas.push(pos); lista.push({ hoja: ws.name, celda, detalle }); } });
    if (cat === "ref") (await nombresRotos(ctx)).forEach((x) => lista.push({ hoja: "", celda: "", detalle: "Nombre " + x }));
    X.hallazgos = lista;
    if (!lista.length) { SFC.mensaje(NADA[cat], "ok"); return; }
    const d = F.direcciones(celdas, 8000);
    if (d.length) { ws.getRanges(d[0]).select(); await ctx.sync(); }
    SFC.mensaje(`${n0(lista.length)} encontrados` + (d.length ? (d.length > 1 ? "; quedaron seleccionados los primeros." : " y seleccionados.") : "."), "info");
  });
  X.hallazgos = [];

  async function nombresRotos(ctx) {
    const ns = ctx.workbook.names, hs = ctx.workbook.worksheets;
    ns.load("items/name,items/formula"); hs.load("items/name");
    await ctx.sync();
    const deHojas = hs.items.map((h) => { h.names.load("items/name,items/formula"); return h; });
    await ctx.sync();
    const malo = (n) => String(n.formula).includes("#REF!");
    return ns.items.filter(malo).map((n) => n.name + "   " + n.formula)
      .concat(...deHojas.map((h) => h.names.items.filter(malo).map((n) => h.name + "!" + n.name + "   " + n.formula)));
  }

  X.irA = (hoja, celda) => SFC.run(async (ctx) => {
    const ws = ctx.workbook.worksheets.getItem(hoja);
    ws.load("visibility");
    await ctx.sync();
    if (ws.visibility !== "Visible") throw new Aviso("La hoja " + hoja + " está oculta.");
    ws.activate();
    if (celda) ws.getRange(celda).select();
    await ctx.sync();
  });

  X.celdaActiva = async function () {
    let res = null;
    await SFC.run(async (ctx) => {
      const c = ctx.workbook.getActiveCell().load("address");
      await ctx.sync();
      res = partir(c.address)[0];
    });
    return res;
  };

  // ---------------------------------------------------------------- informe del modelo
  async function hojaNueva(ctx, nombre) {
    const hs = ctx.workbook.worksheets; hs.load("items/name");
    await ctx.sync();
    const usados = hs.items.map((h) => h.name.toLowerCase());
    let n = nombre.slice(0, 31), k = 2;
    while (usados.includes(n.toLowerCase())) { const s = " " + k++; n = nombre.slice(0, 31 - s.length) + s; }
    const ws = await X.agregarHoja(ctx, n);
    ws.showGridlines = false;
    return ws;
  }

  X.informe = () => SFC.run(async (ctx) => {
    const MAX = 300, wb = ctx.workbook, hs = wb.worksheets, total = {}, lista = [], omitidas = [];
    Object.keys(CATEGORIAS).forEach((k) => (total[k] = 0));
    const agregar = (cat, hoja, celda, det) => { if (!(cat in total)) return; if (++total[cat] <= MAX) lista.push([cat, hoja, celda, det]); };
    wb.load("name"); hs.load("items/name,items/visibility,items/id");
    await ctx.sync();
    const datos = hs.items.map((h) => ({
      h, u: h.getUsedRangeOrNullObject(false).load("rowIndex,columnIndex,rowCount,columnCount"), a1: h.getRange("A1").load("values"),
    }));
    await ctx.sync();
    const previas = datos.filter((d) => d.a1.values[0][0] === MARCA);
    for (const { h, u, a1 } of datos) {
      if (a1.values[0][0] === MARCA) continue;
      SFC.mensaje("Revisando " + h.name + "...", "ok");
      if (h.visibility !== "Visible") agregar("hid", h.name, "", h.visibility === "VeryHidden" ? "Muy oculta (solo se ve desde VBA)" : "Oculta");
      if (u.isNullObject) continue;
      if (u.rowCount * u.columnCount > MAX_HOJA) { omitidas.push(h.name); continue; }
      if (SFC.has("1.13")) {
        const m = u.getMergedAreasOrNullObject().load("areaCount");
        await ctx.sync();
        if (!m.isNullObject) agregar("merge", h.name, "", `${n0(m.areaCount)} grupo(s) de celdas combinadas`);
      }
      await revisarRango(ctx, u, (cat, celda, det) => agregar(cat, h.name, celda, det));
    }
    (await nombresRotos(ctx)).forEach((x) => agregar("names", "", "", x));

    // La hoja nueva se arma antes de borrar la anterior
    const ws = await hojaNueva(ctx, "Revisión del modelo"), R = (d) => ws.getRange(d), color = P();
    ws.tabColor = color;
    ws.getRange().format.font.size = 10;
    [["A:A", 2], ["B:B", 34], ["C:C", 22], ["D:D", 12], ["E:E", 110]].forEach(([d, w]) => (R(d).format.columnWidth = X.ancho(w)));
    const a1 = R("A1"); a1.values = [[MARCA]]; a1.format.font.color = "#FFFFFF"; a1.format.font.size = 1;
    R("B2").values = [[F.comoTexto("Revisión del modelo: " + wb.name)]];
    Object.assign(R("B2").format.font, { size: 16, bold: true, color });
    R("B3").values = [["Generada el " + new Date().toLocaleString("es-CL", { dateStyle: "medium", timeStyle: "short", hour12: false }) + ". Vuelve a correrla después de corregir: reemplaza este informe."]];
    R("B3").format.font.color = C.gris;
    const cab = (d, v) => { const r = R(d); r.values = [v]; r.format.fill.color = color; r.format.font.color = letraSobre(color); r.format.font.bold = true; };
    cab("B5:E5", ["Qué se revisó", "Cantidad", "Estado", "Por qué importa"]);
    const claves = Object.keys(CATEGORIAS), f1 = 6 + claves.length - 1;
    const estado = claves.map((k) => (!total[k] ? "OK" : CATEGORIAS[k][2] ? "Revisar" : "Mirar"));
    R(`B6:E${f1}`).values = claves.map((k, i) => [CATEGORIAS[k][0], total[k], estado[i], CATEGORIAS[k][1] + (total[k] > MAX ? `  (se listan los primeros ${MAX})` : "")]);
    R(`C6:C${f1}`).numberFormat = "#,##0"; R(`C6:D${f1}`).format.horizontalAlignment = "Center"; R(`E6:E${f1}`).format.font.color = C.gris;
    X.ponerBorde(R(`B6:E${f1}`).format, ["InsideHorizontal", "EdgeBottom"], "Thin", C.suave);
    estado.forEach((e, i) => {
      const c = R("D" + (6 + i)).format; c.font.bold = true;
      if (e === "OK") c.font.color = "#1B705A";
      else { c.font.color = e === "Revisar" ? "#A31D28" : "#8C5E06"; c.fill.color = e === "Revisar" ? "#FBE1E3" : "#FFF0CC"; }
    });
    let f = f1 + 2;
    if (omitidas.length) { R("B" + f).values = [["Hojas no revisadas por tamaño: " + omitidas.join(", ")]]; R("B" + f).format.font.color = "#A31D28"; f += 2; }
    if (lista.length) {
      R("B" + f).values = [["Detalle (haz clic en la celda para ir a ella)"]]; R("B" + f).format.font.bold = true;
      cab(`B${f + 1}:E${f + 1}`, ["Tema", "Hoja", "Celda", "Detalle"]);
      const orden = [].concat(...claves.map((k) => lista.filter((x) => x[0] === k))), f2 = f + 2;
      // "'" delante: todo es texto, también las fórmulas del detalle
      R(`B${f2}:E${f2 + orden.length - 1}`).values = orden.map(([k, h, c, d]) => [CATEGORIAS[k][0], "'" + h, "'" + c, "'" + String(d).slice(0, 500)]);
      await ctx.sync();
      for (let i = 0; i < orden.length; i++) {
        const [, h, c] = orden[i];
        if (h) R((c ? "D" : "C") + (f2 + i)).hyperlink = { documentReference: F.hojaCitada(h) + (c || "A1"), textToDisplay: c || h };
        if (i % 300 === 299) await ctx.sync();
      }
      ws.freezePanes.freezeRows(5);
    }
    ws.activate(); R("B2").select();
    await ctx.sync();
    if (previas.length) { previas.forEach((d) => d.h.delete()); await ctx.sync(); ws.name = previas[0].h.name; await ctx.sync(); }
    const suma = claves.reduce((n, k) => n + total[k], 0), graves = claves.reduce((n, k) => n + (CATEGORIAS[k][2] ? total[k] : 0), 0);
    SFC.mensaje(suma ? `Revisión lista: ${n0(suma)} hallazgo(s), ${n0(graves)} importantes.` : "Revisión lista: no encontré nada que revisar.", "ok");
  });

  // ---------------------------------------------------------------- mapa de fórmulas
  /** Hoja nueva con el mismo tamaño donde cada fórmula distinta tiene su número y color: se ve de un vistazo dónde cambia. */
  X.mapa = () => SFC.run(async (ctx) => {
    const src = ctx.workbook.worksheets.getActiveWorksheet(); src.load("name,position");
    const u = src.getUsedRangeOrNullObject(false).load("rowIndex,columnIndex,rowCount,columnCount");
    await ctx.sync();
    if (u.isNullObject) throw new Aviso("La hoja está vacía.");
    if (u.rowCount * u.columnCount > 400000) throw new Aviso("La hoja es muy grande para el mapa (más de 400.000 celdas usadas).");
    const grupos = {}, celdas = [], ejemplos = [], bloques = [];
    await X.porBloques(ctx, [u], "formulas,formulasR1C1,values", ({ r, f0, c0 }) => {
      bloques.push([f0, r.formulas.map((fila, i) => fila.map((f, j) => {
        const v = r.values[i][j];
        if (!esFormula(f, v)) return v === "" ? "" : typeof v === "number" ? "n" : "t";
        const k = "f" + r.formulasR1C1[i][j];
        if (!(k in grupos)) { grupos[k] = ejemplos.length; ejemplos.push(F.letra(c0 + j) + (f0 + i) + ":  " + f); celdas.push([]); }
        celdas[grupos[k]].push([f0 + i, c0 + j]);
        return grupos[k] + 1;
      }))]);
    });
    if (!ejemplos.length) throw new Aviso("La hoja no tiene fórmulas.");
    const ws = await hojaNueva(ctx, "Map " + src.name), c0 = u.columnIndex + 1;
    ws.position = src.position + 1;
    for (const [f0, m] of bloques) {
      const d = ws.getRange(`${F.letra(c0)}${f0}:${F.letra(c0 + u.columnCount - 1)}${f0 + m.length - 1}`);
      d.values = m; d.numberFormat = '"F"0'; d.format.horizontalAlignment = "Center"; d.format.font.size = 8; d.format.font.color = "#8C98A6";
      await ctx.sync();
    }
    const tonos = ["D3F0E6", "DCE7F2", "FFF0CC", "E6E1F7", "FBE1ED", "D2EEEE", "95DAC2", "A9C3DE", "FFD980", "BFB3EA", "F2A8CB", "BFC8D2"], porColor = tonos.map(() => []);
    celdas.forEach((c, i) => porColor[i % tonos.length].push(...c));
    for (let i = 0; i < tonos.length; i++) await X.enCeldas(ctx, ws, porColor[i], (ra) => { ra.format.fill.color = "#" + tonos[i]; ra.format.font.color = "#000000"; });
    // Lista de fórmulas distintas, a la derecha del mapa
    const cL = F.letra(c0 + u.columnCount + 1), f0 = u.rowIndex + 1, ej = ejemplos.slice(0, 500);
    const t = ws.getRange(`${cL}${f0}:${cL}${f0 + ej.length}`);
    t.values = [["Fórmulas distintas: " + ejemplos.length]].concat(ej.map((e, i) => [`F${i + 1} (${celdas[i].length} celdas)   ${e}`.slice(0, 1000)]));
    ws.getRange(cL + f0).format.font.bold = true;
    ws.activate(); ws.getRange(F.letra(c0) + f0).select();
    await ctx.sync();
    SFC.mensaje(`Mapa listo: ${n0(ejemplos.length)} fórmulas distintas. n = número, t = texto.`, "ok");
  });

  // ---------------------------------------------------------------- precedentes y dependientes
  /** Devuelve las direcciones de las celdas de las que depende la celda activa, o las que dependen de ella. */
  X.rastrear = async function (dependientes) {
    let res = [];
    await SFC.run(async (ctx) => {
      SFC.exigir(dependientes ? "1.13" : "1.12", dependientes ? "Ver dependientes" : "Ver precedentes");
      const c = ctx.workbook.getActiveCell(), p = dependientes ? c.getDirectDependents() : c.getDirectPrecedents();
      p.load("addresses");
      try { await ctx.sync(); } catch (e) {
        if (e.code === "ItemNotFound") throw new Aviso(dependientes ? "Ninguna fórmula usa esta celda." : "Esta celda no depende de otras.");
        throw e;
      }
      res = [].concat(...p.addresses.map((a) => partir(a)));
    });
    return res;
  };
  /** "'Hoja, 1'!A1:B2,Hoja2!C3" -> [{hoja, celda}] */
  function partir(t) {
    const res = [], re = /(?:'((?:[^']|'')+)'|([^'!,]+))!([^,]+)/g;
    let m;
    while ((m = re.exec(t))) res.push({ hoja: (m[1] || m[2]).replace(/''/g, "'").replace(/^\[.*\]/, ""), celda: m[3] });
    return res;
  }
  X.partir = partir;

  // ---------------------------------------------------------------- gráficos
  /** El gráfico seleccionado o, si no hay, todos los de la hoja. */
  async function graficos(ctx) {
    const a = ctx.workbook.getActiveChartOrNullObject(), cs = ctx.workbook.worksheets.getActiveWorksheet().charts;
    a.load("name,chartType"); cs.load("items/name,items/chartType");
    await ctx.sync();
    const res = a.isNullObject ? cs.items : [a];
    if (!res.length) throw new Aviso("No hay gráficos en esta hoja.");
    return res;
  }
  async function pintarSeries(ctx, ch) {
    const cols = SFC.coloresSeries().map(SFC.hex);
    ch.series.load("items/chartType");
    await ctx.sync();
    for (let i = 0; i < ch.series.items.length; i++) {
      const s = ch.series.items[i], t = s.chartType || ch.chartType, col = cols[i % cols.length];
      if (/pie|doughnut/i.test(t)) {
        s.points.load("count");
        await ctx.sync();
        for (let k = 0; k < s.points.count; k++) s.points.getItemAt(k).format.fill.setSolidColor(cols[k % cols.length]);
      } else {
        if (/^line|radar|scatter/i.test(t)) { if (t !== "XYScatter") s.format.line.color = col; s.markerBackgroundColor = col; s.markerForegroundColor = col; }
        else s.format.fill.setSolidColor(col);
      }
    }
    await ctx.sync();
  }
  /** Un tipo de gráfico puede no admitir alguna propiedad: esa se salta y el resto sigue. */
  async function intentar(ctx, fn) { try { fn(); await ctx.sync(); } catch (e) { console.log("[SFC] no aplica:", e.message); } }

  X.coloresGraficos = () => SFC.run(async (ctx) => {
    const gs = await graficos(ctx);
    for (const g of gs) await pintarSeries(ctx, g);
    SFC.mensaje(gs.length === 1 ? "Colores aplicados al gráfico." : `Colores aplicados a ${gs.length} gráficos.`, "ok");
  });
  async function formatear(ctx, g) {
    await intentar(ctx, () => { g.format.fill.clear(); g.format.border.lineStyle = "None"; });
    await intentar(ctx, () => { g.format.font.size = 9; g.format.font.color = C.texto; });
    g.title.load("visible"); g.legend.load("visible");
    await ctx.sync();
    if (g.title.visible) await intentar(ctx, () => { Object.assign(g.title.format.font, { bold: true, size: 11, color: P() }); });
    if (g.legend.visible) await intentar(ctx, () => { g.legend.position = "Bottom"; });
    if (/pie|doughnut|treemap|sunburst|funnel|regionmap/i.test(g.chartType)) return;
    await intentar(ctx, () => { g.axes.categoryAxis.format.line.color = C.linea; });
    // Etiquetas abajo del todo: junto al eje quedan tapadas por las barras negativas
    if (!/scatter|bubble|radar/i.test(g.chartType)) await intentar(ctx, () => { g.axes.categoryAxis.tickLabelPosition = "Low"; });
    await intentar(ctx, () => { g.axes.valueAxis.format.line.color = C.linea; g.axes.valueAxis.majorGridlines.format.line.color = C.suave; g.axes.valueAxis.minorGridlines.visible = false; });
  }
  X.formatoGraficos = () => SFC.run(async (ctx) => {
    const gs = await graficos(ctx);
    for (const g of gs) { await formatear(ctx, g); await pintarSeries(ctx, g); }
    SFC.mensaje(gs.length === 1 ? "Formato aplicado al gráfico." : `Formato aplicado a ${gs.length} gráficos.`, "ok");
  });

  const ES_MARCA = /^(t|total|x|s[ií]|yes|1|true|verdadero)$/i, ES_TOTAL = /^(sub-?total|total)|^(fin|final|cierre)$/i;
  /**
   * Waterfall con columnas apiladas (Office.js no puede marcar los totales del waterfall propio de Excel). Los cálculos quedan en una
   * hoja nueva con fórmulas que leen los datos originales: si cambian, el gráfico se actualiza. Funciona también bajo cero.
   */
  X.waterfall = () => SFC.run(async (ctx) => {
    const r = ctx.workbook.getSelectedRange().load("rowCount,columnCount,rowIndex,columnIndex");
    const ws0 = ctx.workbook.worksheets.getActiveWorksheet().load("name");
    await ctx.sync();
    if (r.columnCount < 2 || r.columnCount > 3 || r.rowCount < 2 || r.rowCount > 200) throw new Aviso("Selecciona dos columnas, etiquetas y valores, y si quieres una tercera con T en los totales (hasta 200 filas).");
    r.load("values,text,numberFormat");
    await ctx.sync();
    const ini = typeof r.values[0][1] === "number" ? 0 : 1, n = r.rowCount - ini;
    if (n < 2) throw new Aviso("Hacen falta al menos dos filas con valores.");
    const titulo = ini ? r.text[0][1] : "", tot = [];
    for (let i = 0; i < n; i++) tot.push(r.columnCount > 2 ? ES_MARCA.test(r.text[ini + i][2].trim()) : i === 0 || ES_TOTAL.test(r.text[ini + i][0].trim()));

    const ws = await hojaNueva(ctx, "Waterfall"), a = 2, z = a + n - 1, h = F.hojaCitada(ws0.name);
    ws.load("name");
    const org = (i, c) => h + "$" + F.letra(r.columnIndex + 1 + c) + "$" + (r.rowIndex + 1 + ini + i);
    ws.getRange("A1:N1").values = [["Etiqueta", "Valor", "Total", "Inicio", "Fin", "Base", "Total +", "Total -", "Sube +", "Sube -", "Baja +", "Baja -", "Altura", "Texto"]];
    ws.getRange("A1:N1").format.font.bold = true;
    const fmt = r.numberFormat[ini][1], fm = [];
    for (let i = 0; i < n; i++) {
      const f = a + i, ant = i ? "E" + (f - 1) : "0", hi = `MAX(D${f},E${f})`, lo = `MIN(D${f},E${f})`;
      const pos = `MAX(0,${hi})-MAX(0,${lo})`, neg = `MIN(0,${lo})-MIN(0,${hi})`, T = `$C${f}="T"`;
      fm.push([
        `=${org(i, 0)}&""`, `=IF(${org(i, 1)}="","",${org(i, 1)})`, tot[i] ? "T" : "", `=IF(${T},0,${ant})`, `=IF(${T},IF(B${f}="",${ant},B${f}),${ant}+N(B${f}))`,
        `=MAX(0,${lo})+MIN(0,${hi})`, `=IF(${T},${pos},0)`, `=IF(${T},${neg},0)`, `=IF(OR(${T},N(B${f})<0),0,${pos})`, `=IF(OR(${T},N(B${f})<0),0,${neg})`,
        `=IF(OR(${T},N(B${f})>=0),0,${pos})`, `=IF(OR(${T},N(B${f})>=0),0,${neg})`, `=MAX(0,${hi})`, `=IF(${T},E${f},N(B${f}))`,
      ]);
    }
    ws.getRange(`A${a}:N${z}`).formulas = fm;
    ws.getRange(`B${a}:B${z}`).numberFormat = fmt; ws.getRange(`D${a}:N${z}`).numberFormat = fmt;
    await ctx.sync();

    const ch = ws.charts.add("ColumnStacked", ws.getRange(`F1:M${z}`), "Columns");
    ch.setPosition("P2", F.letra(Math.min(16 + Math.max(7, Math.ceil(n * 0.9)), 60)) + "20");
    ch.legend.visible = false;
    if (titulo) ch.title.text = titulo; else ch.title.visible = false;
    ch.series.load("items/name");
    await ctx.sync();
    const cols = [null, P(), P(), SFC.hex(SFC.fijo("verde")), SFC.hex(SFC.fijo("verde")), SFC.hex(SFC.fijo("rojo")), SFC.hex(SFC.fijo("rojo"))], cat = ws.getRange(`A${a}:A${z}`);
    ch.series.items.forEach((s, i) => {
      s.setXAxisValues(cat);
      if (i > 6) return;
      s.gapWidth = 40;
      if (cols[i]) s.format.fill.setSolidColor(cols[i]); else s.format.fill.clear();
    });
    await ctx.sync();
    // La última serie pasa a línea invisible a la altura de cada barra, solo para poner los valores encima.
    // Al cambiar de tipo Excel la vuelve a crear: hay que pedirla de nuevo.
    ch.series.getItemAt(7).chartType = "Line";
    await ctx.sync();
    ch.series.load("items/name,items/chartType");
    await ctx.sync();
    const et = ch.series.items.find((s) => s.chartType === "Line") || ch.series.items[7];
    et.format.line.lineStyle = "None"; et.markerStyle = "None"; et.hasDataLabels = true;
    await ctx.sync();
    // Excel de Windows rechaza la posición para todas las etiquetas a la vez: se pone punto por punto
    await intentar(ctx, () => { for (let i = 0; i < n; i++) et.points.getItemAt(i).dataLabel.position = "Top"; });
    const textos = ws.getRange(`N${a}:N${z}`).load("text");
    await ctx.sync();
    let vivas = true;
    try {
      for (let i = 0; i < n; i++) et.points.getItemAt(i).dataLabel.formula = "=" + F.hojaCitada(ws.name) + "$N$" + (a + i);
      await ctx.sync();
    } catch (e) {
      vivas = false;
      await intentar(ctx, () => { for (let i = 0; i < n; i++) et.points.getItemAt(i).dataLabel.text = textos.text[i][0]; });
    }
    await intentar(ctx, () => { ch.axes.valueAxis.majorGridlines.visible = false; ch.axes.valueAxis.visible = false; });
    await intentar(ctx, () => { ch.axes.categoryAxis.tickLabelPosition = "Low"; ch.axes.categoryAxis.format.line.color = C.linea; });
    await intentar(ctx, () => { ch.format.font.size = 10; ch.format.font.color = C.texto; ch.format.border.lineStyle = "None"; });
    ws.activate();
    await ctx.sync();
    SFC.mensaje("Waterfall listo en una hoja nueva. " + (vivas ? "Se actualiza con tus datos." : "Las barras se actualizan con tus datos; las etiquetas, no."), "ok");
  });

  // ---------------------------------------------------------------- imágenes
  /** PNG (base64) del gráfico seleccionado o del rango seleccionado. */
  X.imagen = async function () {
    let res = null;
    await SFC.run(async (ctx) => {
      const g = ctx.workbook.getActiveChartOrNullObject(); g.load("width,height,name");
      await ctx.sync();
      let img;
      if (!g.isNullObject) img = g.getImage(Math.round(g.width * 2.5), Math.round(g.height * 2.5), "Fit");
      else {
        const r = ctx.workbook.getSelectedRange().load("rowCount,columnCount");
        await ctx.sync();
        if (r.rowCount * r.columnCount > 20000) throw new Aviso("La selección es muy grande para una imagen.");
        img = r.getImage();
      }
      await ctx.sync();
      res = img.value;
    });
    return res;
  };
})();
