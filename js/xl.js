/* SFC Toolbox 365 - herramientas de Excel: formato, números, fórmulas, textos y hojas. La revisión y los gráficos están en xl-revision.js. */
(function () {
  "use strict";
  const SFC = window.SFC, F = SFC.F, Aviso = SFC.Aviso;
  SFC.APP = "Excel";
  /** unir: todo lo que haga la acción se deshace con un solo Ctrl+Z. Solo para acciones que cambian celdas (Excel no lo permite con hojas). */
  SFC.motor = (fn, op) => (op.unir && SFC.has("1.20") ? Excel.run({ mergeUndoGroup: true }, fn) : Excel.run(fn));

  const X = (SFC.X = {});
  const UNIR = { unir: true };
  const n0 = (n) => Number(n).toLocaleString("es-CL");
  X.n0 = n0;
  const P = () => SFC.hex(SFC.colorPrincipal());
  const letraSobre = (hex) => (SFC.esOscuro(hex) ? "#FFFFFF" : "#000000");
  X.C = { texto: "#2E3744", gris: "#5B6775", linea: "#BFC8D2", suave: "#E4E9EE" };

  // ---------------------------------------------------------------- rangos
  const MAX_CELDAS = 400000, BLOQUE = 40000;

  /** Áreas de la selección, recortadas a lo que la hoja usa (así una columna entera no son un millón de celdas). */
  async function areasUsadas(ctx, hojaSiUna) {
    const sel = ctx.workbook.getSelectedRanges();
    sel.load("cellCount"); sel.areas.load("items");
    const ws = sel.worksheet; ws.load("name");
    await ctx.sync();
    const origen = hojaSiUna && sel.cellCount === 1 ? [ws.getRange()] : sel.areas.items;
    const us = origen.map((r) => r.getUsedRangeOrNullObject(false).load("rowIndex,columnIndex,rowCount,columnCount"));
    await ctx.sync();
    const areas = us.filter((r) => !r.isNullObject);
    const total = areas.reduce((n, r) => n + r.rowCount * r.columnCount, 0);
    if (total > MAX_CELDAS) throw new Aviso(`Son ${n0(total)} celdas: selecciona menos de ${n0(MAX_CELDAS)}.`);
    return { ws, areas, total };
  }
  X.areasUsadas = areasUsadas;

  /** Lee las áreas por bloques, para no pasar el límite de datos de Excel, y llama fn(bloque) con {r, f0, c0, ...props}. */
  async function porBloques(ctx, areas, props, fn) {
    for (const a of areas) {
      const alto = Math.max(1, Math.floor(BLOQUE / a.columnCount));
      for (let f = 0; f < a.rowCount; f += alto) {
        const filas = Math.min(alto, a.rowCount - f);
        const r = a.getCell(f, 0).getResizedRange(filas - 1, a.columnCount - 1);
        r.load(props);
        await ctx.sync();
        await fn({ r, f0: a.rowIndex + f + 1, c0: a.columnIndex + 1, filas, cols: a.columnCount });
      }
    }
  }
  X.porBloques = porBloques;

  /** Escribe valores sueltos juntando las celdas seguidas de cada columna. celdas: [{f, c, v}] base 1. */
  async function escribir(ctx, ws, celdas, prop) {
    celdas.sort((a, b) => a.c - b.c || a.f - b.f);
    let n = 0;
    for (let i = 0; i < celdas.length; ) {
      let j = i + 1;
      while (j < celdas.length && celdas[j].c === celdas[i].c && celdas[j].f === celdas[j - 1].f + 1 && j - i < 5000) j++;
      ws.getRangeByIndexes(celdas[i].f - 1, celdas[i].c - 1, j - i, 1)[prop] = celdas.slice(i, j).map((x) => [x.v]);
      if (++n % 500 === 0) await ctx.sync();
      i = j;
    }
    await ctx.sync();
  }

  /** Aplica fn a las celdas [fila, columna] de una hoja, por grupos de direcciones. */
  X.enCeldas = async function (ctx, ws, celdas, fn) {
    for (const d of F.direcciones(celdas)) { fn(ws.getRanges(d)); await ctx.sync(); }
  };

  const esFormula = (f, v) => typeof f === "string" && f.length > 1 && f[0] === "=" && f !== v;

  /** Las fórmulas matriciales y las que se derraman no se pueden cambiar celda por celda: se quitan de la lista. */
  async function sinMatrices(ctx, ws, celdas) {
    if (!celdas.length || !SFC.has("1.12")) return celdas;
    const buenas = [];
    for (let i = 0; i < celdas.length; i += 2000) {
      const lote = celdas.slice(i, i + 2000);
      const rs = lote.map((x) => ws.getRangeByIndexes(x.f - 1, x.c - 1, 1, 1).load("hasSpill,savedAsArray"));
      await ctx.sync();
      lote.forEach((x, k) => { if (!rs[k].hasSpill && !rs[k].savedAsArray) buenas.push(x); });
    }
    return buenas;
  }

  /** Cambia cada fórmula de la selección con cambio(formula) -> texto nuevo. */
  function cambiarFormulas(cambio, listo) {
    return SFC.run(async (ctx) => {
      const { ws, areas } = await areasUsadas(ctx), celdas = [];
      let hay = 0;
      await porBloques(ctx, areas, "formulas,values", ({ r, f0, c0 }) => {
        r.formulas.forEach((fila, i) => fila.forEach((f, j) => {
          if (!esFormula(f, r.values[i][j])) return;
          hay++;
          const v = cambio(f);
          if (v !== f) celdas.push({ f: f0 + i, c: c0 + j, v });
        }));
      });
      if (!hay) throw new Aviso("No hay fórmulas en la selección.");
      const buenas = await sinMatrices(ctx, ws, celdas), fuera = celdas.length - buenas.length;
      await escribir(ctx, ws, buenas, "formulas");
      SFC.mensaje(listo(buenas.length) + (fuera ? ` ${n0(fuera)} fórmula(s) matriciales quedaron igual.` : ""), "ok");
    }, UNIR);
  }

  // ---------------------------------------------------------------- formato de celdas
  const seleccion = (ctx) => ctx.workbook.getSelectedRanges();

  X.relleno = (hex) => SFC.run(async (ctx) => {
    const f = seleccion(ctx).format.fill;
    if (SFC.esNinguno(hex)) f.clear(); else f.color = SFC.hex(hex);
    await ctx.sync();
  }, UNIR);
  X.letra = (hex) => SFC.run(async (ctx) => { seleccion(ctx).format.font.color = SFC.esNinguno(hex) ? "#000000" : SFC.hex(hex); await ctx.sync(); }, UNIR);

  const LADOS = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"];
  function ponerBorde(formato, lados, peso, color) {
    for (const l of lados) {
      const b = formato.borders.getItem(l);
      b.style = "Continuous"; b.weight = peso || "Thin";
      if (color) b.color = color;
    }
  }
  X.ponerBorde = ponerBorde;
  /** tipo: inferior, superior, todos, contorno, grueso o ninguno. color opcional. */
  X.bordes = (tipo, color) => SFC.run(async (ctx) => {
    const fmt = seleccion(ctx).format, c = color && !SFC.esNinguno(color) ? SFC.hex(color) : null;
    if (tipo === "ninguno") LADOS.concat("DiagonalDown", "DiagonalUp").forEach((l) => (fmt.borders.getItem(l).style = "None"));
    else ponerBorde(fmt, { inferior: ["EdgeBottom"], grueso: ["EdgeBottom"], superior: ["EdgeTop"], todos: LADOS, contorno: LADOS.slice(0, 4) }[tipo], tipo === "grueso" ? "Medium" : "Thin", c);
    await ctx.sync();
  }, UNIR);

  X.centrarEnSeleccion = () => SFC.run(async (ctx) => {
    const fmt = seleccion(ctx).format, c = ctx.workbook.getActiveCell();
    c.load("format/horizontalAlignment");
    await ctx.sync();
    fmt.horizontalAlignment = c.format.horizontalAlignment === "CenterAcrossSelection" ? "General" : "CenterAcrossSelection";
    await ctx.sync();
  }, UNIR);

  /** Fila completa en el color principal con letra en negrita. Si ya es título, lo quita. */
  X.tituloSeccion = () => SFC.run(async (ctx) => {
    const fmt = seleccion(ctx).getEntireRow().format, c = ctx.workbook.getActiveCell(), color = P();
    c.load("format/fill/color,format/font/bold");
    await ctx.sync();
    const ya = String(c.format.fill.color).toUpperCase() === color && c.format.font.bold;
    if (ya) fmt.fill.clear(); else fmt.fill.color = color;
    fmt.font.color = ya ? "#000000" : letraSobre(color);
    fmt.font.bold = !ya;
    await ctx.sync();
  }, UNIR);

  X.quitarFormato = () => SFC.run(async (ctx) => { seleccion(ctx).clear("Formats"); await ctx.sync(); }, UNIR);

  // ---------------------------------------------------------------- formato de número
  X.FORMATOS = [["General", "General"], ["1,234.5", "#,##0.0"], ["1,234.56", "#,##0.00"], ["$1,234", "$#,##0;($#,##0)"], ["12.3%", "0.0%"],
    ["31-12-2026", "dd-mm-yyyy"], ["31-dic-26", "dd-mmm-yy"], ["dic-26", "mmm-yy"], ["31-dic", "dd-mmm"]];

  X.formatoNumero = (fmt) => SFC.run(async (ctx) => {
    const s = seleccion(ctx); s.areas.load("items");
    const c = ctx.workbook.getActiveCell(); c.load("numberFormat");
    await ctx.sync();
    if (fmt == null) {        // ciclo: el que sigue al de la celda activa
      const i = X.FORMATOS.findIndex((x) => x[1] === c.numberFormat[0][0]);
      fmt = X.FORMATOS[(i + 1) % X.FORMATOS.length][1];
    }
    s.areas.items.forEach((r) => (r.numberFormat = fmt));
    await ctx.sync();
  }, UNIR);

  /** Cambia el formato de número de cada celda con cambio(formato). */
  async function cambiarFormatos(ctx, cambio) {
    const { areas } = await areasUsadas(ctx), cache = {};
    if (!areas.length) throw new Aviso("La selección está vacía.");
    await porBloques(ctx, areas, "numberFormat", async ({ r }) => {
      let cambia = false;
      const m = r.numberFormat.map((fila) => fila.map((f) => {
        const k = "f" + f;
        if (!(k in cache)) cache[k] = cambio(String(f));
        if (cache[k] !== f) cambia = true;
        return cache[k];
      }));
      if (cambia) { r.numberFormat = m; await ctx.sync(); }
    });
  }
  X.decimales = (paso) => SFC.run((ctx) => cambiarFormatos(ctx, (f) => F.decimales(f, paso)), UNIR);

  /** Muestra las cifras en miles (1), millones (2) o miles de millones (3) sin cambiar los valores. Sin nivel, pasa al siguiente. */
  X.escala = (nivel) => SFC.run(async (ctx) => {
    if (nivel == null) {
      const c = ctx.workbook.getActiveCell(); c.load("numberFormat");
      await ctx.sync();
      const actual = F.nivelEscala(c.numberFormat[0][0]);
      nivel = actual >= 2 ? 0 : actual + 1;
    }
    const sufijo = SFC.leer("escalaSufijo", false);
    await cambiarFormatos(ctx, (f) => F.escalar(f, nivel, sufijo));
    SFC.mensaje("Números en " + ["unidades", "miles", "millones", "miles de millones"][nivel] + ".", "ok");
  }, UNIR);

  // ---------------------------------------------------------------- estilos
  /** Estilos SFC. Los que existen en Excel (Title, Heading 1...) se ajustan; los demás se crean. */
  function definiciones() {
    const p = P(), b = letraSobre(p), c = SFC.hex;
    return {
      "Title": { letra: p, tam: 14, negrita: true, borde: ["EdgeBottom", "Medium", p] },
      "Heading 1": { letra: b, fondo: p, tam: 12, negrita: true },
      "Heading 2": { letra: c("FFFFFF"), fondo: c("5B6775"), negrita: true },
      "Heading 3": { letra: c("2E3744"), fondo: c("E4E9EE"), negrita: true },
      "Input: Fact": { letra: c("2F9A7A"), fondo: c("D3F0E6") },
      "Input: Assumption": { letra: c("0B8A8A"), fondo: c("DCE7F2") },
      "Link: other sheet": { letra: c("5B6775") },
      "Link: other file": { letra: c("3B2C78") },
      "Comment": { letra: c("8C98A6"), cursiva: true },
      "Warning": { letra: c("FFFFFF"), fondo: c("D92D3A"), negrita: true },
    };
  }
  X.ESTILOS = ["Normal"].concat(Object.keys(definiciones()));
  const MARCA_ESTILOS = "Input: Fact";
  /** Excel entrega los estilos propios sin espacios en el nombre ("Heading1"). */
  const mismoEstilo = (a, b) => String(a).replace(/\s/g, "").toLowerCase() === String(b).replace(/\s/g, "").toLowerCase();
  const buscarEstilo = (col, n) => col.items.find((s) => mismoEstilo(s.name, n));

  X.aplicarEstilos = () => SFC.run(async (ctx) => {
    const col = ctx.workbook.styles, defs = definiciones();
    col.load("items/name");
    await ctx.sync();
    Object.keys(defs).forEach((n) => { if (!buscarEstilo(col, n)) col.add(n); });
    col.load("items/name");
    await ctx.sync();
    for (const n in defs) {
      const s = buscarEstilo(col, n), d = defs[n];
      if (!s) continue;
      s.includeNumber = s.includeAlignment = s.includeProtection = false;
      s.includeFont = s.includePatterns = s.includeBorder = true;
      s.font.color = d.letra; s.font.bold = !!d.negrita; s.font.italic = !!d.cursiva;
      if (d.tam) s.font.size = d.tam;
      if (d.fondo) s.fill.color = d.fondo; else s.fill.clear();
      for (const l of LADOS.slice(0, 4)) {
        const b = s.borders.getItem(l);
        if (d.borde && d.borde[0] === l) { b.style = "Continuous"; b.weight = d.borde[1]; b.color = d.borde[2]; } else b.style = "None";
      }
    }
    await ctx.sync();
    SFC.mensaje("Estilos SFC listos en este libro.", "ok");
  });

  /** Aplica un estilo sin cambiar el formato de número de las celdas. */
  async function ponerEstilo(ctx, nombre) {
    const col = ctx.workbook.styles;
    col.load("items/name");
    await ctx.sync();
    if (nombre !== "Normal" && nombre !== "Calculation" && !buscarEstilo(col, MARCA_ESTILOS))
      throw new Aviso("Este libro todavía no tiene los estilos SFC. Usa «Cargar estilos» y vuelve a intentarlo.");
    const s = buscarEstilo(col, nombre);
    if (!s) throw new Aviso("Este libro no tiene el estilo " + nombre + ".");
    const { areas } = await areasUsadas(ctx), formatos = [];
    await porBloques(ctx, areas, "numberFormat", ({ r }) => { formatos.push([r, r.numberFormat]); });
    seleccion(ctx).style = s.name;
    formatos.forEach(([r, f]) => (r.numberFormat = f));
    await ctx.sync();
  }
  X.estilo = (nombre) => SFC.run((ctx) => ponerEstilo(ctx, nombre), UNIR);
  const ciclo = (lista) => () => SFC.run(async (ctx) => {
    const c = ctx.workbook.getActiveCell(); c.load("style");
    await ctx.sync();
    const i = lista.findIndex((x) => mismoEstilo(x, c.style));
    await ponerEstilo(ctx, lista[(i + 1) % lista.length]);
  }, UNIR);
  X.ciclarTitulos = ciclo(["Heading 1", "Heading 2", "Heading 3", "Normal"]);
  X.ciclarEstilos = ciclo(["Input: Fact", "Input: Assumption", "Link: other file", "Comment", "Normal"]);

  // ---------------------------------------------------------------- celda de control
  /** Marca en rojo la celda que no cumple. regla: TRUE, FALSE, ZERO, POS, NEG o CUSTOM con valor. */
  X.celdaControl = (regla, valor) => SFC.run(async (ctx) => {
    const s = seleccion(ctx); s.areas.load("items/address");
    await ctx.sync();
    for (const r of s.areas.items) {
      const a = r.address.split("!").pop().split(":")[0].replace(/\$/g, "");
      if (!/^[A-Z]+\d+$/.test(a)) throw new Aviso("Selecciona celdas, no filas ni columnas enteras.");
      const num = F.leerNumero(valor);
      const ok = {
        TRUE: `${a}=TRUE`, FALSE: `${a}=FALSE`, ZERO: `AND(ISNUMBER(${a}),ABS(${a})<0.000001)`, POS: `AND(ISNUMBER(${a}),${a}>0)`, NEG: `AND(ISNUMBER(${a}),${a}<0)`,
        CUSTOM: num != null ? `AND(ISNUMBER(${a}),ABS(${a}-(${num}))<0.000001)` : `${a}="${String(valor || "").replace(/"/g, '""')}"`,
      }[regla];
      r.conditionalFormats.clearAll();
      const poner = (formula, bien) => {
        const f = r.conditionalFormats.add("Custom").custom, t = bien ? '"TRUE"' : '"FALSE"';
        f.rule.formula = formula;
        f.format.numberFormat = [t, t, t, t].join(";");
        f.format.font.color = bien ? "#808080" : "#FFFFFF";
        if (!bien) { f.format.font.bold = true; f.format.fill.color = "#C00000"; }
      };
      poner(`=ISERROR(${a})`, false);
      poner(`=NOT(IFERROR(${ok},TRUE))`, false);
      poner(`=IFERROR(${ok},FALSE)`, true);
      r.format.horizontalAlignment = "Center";
      r.format.font.italic = true;
    }
    await ctx.sync();
  }, UNIR);

  // ---------------------------------------------------------------- color por tipo
  /** Azul = dato, negro = fórmula, verde = lee otra hoja, rojo = lee otro archivo. Con una sola celda seleccionada, toda la hoja. */
  X.colorPorTipo = () => SFC.run(async (ctx) => {
    const { ws, areas } = await areasUsadas(ctx, true);
    const g = { dato: [], formula: [], hoja: [], archivo: [] };
    await porBloques(ctx, areas, "formulas,values,valueTypes", ({ r, f0, c0 }) => {
      r.formulas.forEach((fila, i) => fila.forEach((f, j) => {
        const t = esFormula(f, r.values[i][j]) ? F.tipo(f) : r.valueTypes[i][j] === "Double" || r.valueTypes[i][j] === "Integer" ? "dato" : "";
        if (t) g[t].push([f0 + i, c0 + j]);
      }));
    });
    const colores = { dato: "#0000FF", formula: "#000000", hoja: "#008000", archivo: "#C00000" };
    for (const t in g) await X.enCeldas(ctx, ws, g[t], (ra) => (ra.format.font.color = colores[t]));
    SFC.mensaje(`${n0(g.dato.length)} datos (azul), ${n0(g.formula.length)} fórmulas (negro), ${n0(g.hoja.length)} a otras hojas (verde) y ${n0(g.archivo.length)} a otros archivos (rojo).`, "ok");
  }, UNIR);

  // ---------------------------------------------------------------- fórmulas
  X.iferror = (valor) => {
    const v = valor == null || valor === "" ? "0" : F.leerNumero(valor, ".") != null ? String(F.leerNumero(valor, ".")) : '"' + valor.replace(/^"|"$/g, "").replace(/"/g, '""') + '"';
    return cambiarFormulas((f) => F.envolver(f, "IFERROR", "," + v), (n) => `${n0(n)} fórmula(s) con IFERROR.`);
  };
  X.round = (dec) => cambiarFormulas((f) => F.envolver(f, "ROUND", "," + (parseInt(dec, 10) || 0)), (n) => `${n0(n)} fórmula(s) redondeadas.`);
  /** Como F4, pero en toda la selección. */
  X.ciclarRefs = () => {
    let modo = null;
    return cambiarFormulas((f) => { const r = F.ciclarRefs(f, modo); if (r.modo) modo = r.modo; return r.f; }, () => (modo ? "Referencias en modo " + modo + "." : "Las fórmulas no tienen referencias."));
  };
  X.aValores = () => SFC.run(async (ctx) => {
    const { areas } = await areasUsadas(ctx);
    for (const a of areas) { a.copyFrom(a, "Values"); await ctx.sync(); }
    SFC.mensaje("Las fórmulas de la selección quedaron como valores.", "ok");
  }, UNIR);

  // ---------------------------------------------------------------- textos
  /** Llama cambio(texto, formato) en cada texto escrito a mano. Devuelve null para no tocarlo o {v, fmt}. */
  function cambiarTextos(cambio, listo) {
    return SFC.run(async (ctx) => {
      const { ws, areas } = await areasUsadas(ctx), celdas = [], formatos = [];
      let hay = 0, dec = null;
      if (SFC.has("1.11")) { const nf = ctx.application.cultureInfo.numberFormat; nf.load("numberDecimalSeparator"); await ctx.sync(); dec = nf.numberDecimalSeparator; }
      await porBloques(ctx, areas, "formulas,values,valueTypes,numberFormat", ({ r, f0, c0 }) => {
        r.values.forEach((fila, i) => fila.forEach((v, j) => {
          if (typeof v !== "string" || !v || r.valueTypes[i][j] !== "String" || esFormula(r.formulas[i][j], v)) return;
          hay++;
          const x = cambio(v, r.numberFormat[i][j], dec);
          if (!x) return;
          const p = { f: f0 + i, c: c0 + j };
          if (x.fmt) formatos.push(Object.assign({ v: x.fmt }, p));
          celdas.push(Object.assign({ v: x.v }, p));
        }));
      });
      if (!hay) throw new Aviso("No hay celdas con texto en la selección.");
      await escribir(ctx, ws, formatos, "numberFormat");
      await escribir(ctx, ws, celdas, "values");
      SFC.mensaje(listo(celdas.length), "ok");
    }, UNIR);
  }
  const soloTexto = (cambio) => cambiarTextos((v) => { const t = cambio(v); return t === v ? null : { v: F.comoTexto(t) }; }, (n) => n0(n) + " celda(s) cambiadas.");
  X.espacios = () => soloTexto((v) => v.replace(/\u00a0/g, " ").replace(/ {2,}/g, " ").replace(/^ +| +$/g, ""));
  X.mayusculas = (modo) => soloTexto((v) => {
    if (modo === "may") return v.toLocaleUpperCase("es");
    const min = v.toLocaleLowerCase("es");
    return modo === "min" ? min : min.replace(/(^|[\s\-/(.])(\p{L})/gu, (_, a, b) => a + b.toLocaleUpperCase("es"));
  });
  X.textoANumero = () => cambiarTextos((v, fmt, dec) => {
    const x = v.replace(/\D/g, "").length > 15 ? null : F.leerNumero(v, dec);     // más de 15 cifras: Excel perdería las últimas
    if (x == null) return null;
    const pct = v.includes("%");
    return { v: pct ? x / 100 : x, fmt: fmt === "@" || (pct && fmt === "General") ? (!pct ? "General" : x % 1 ? "0.0%" : "0%") : null };
  }, (n) => n0(n) + " celda(s) convertidas a número.");

  // ---------------------------------------------------------------- hojas
  /** Todas las hojas visibles sin cuadrícula y en A1, terminando en la primera. */
  X.dejarListo = () => SFC.run(async (ctx) => {
    const hs = ctx.workbook.worksheets; hs.load("items/name,items/visibility");
    await ctx.sync();
    const ver = hs.items.filter((h) => h.visibility === "Visible");
    for (const h of ver.reverse()) { h.showGridlines = false; h.activate(); h.getRange("A1").select(); await ctx.sync(); }
    SFC.mensaje("Libro listo para enviar: hojas sin cuadrícula y en A1.", "ok");
  });
  X.cuadricula = () => SFC.run(async (ctx) => {
    const h = ctx.workbook.worksheets.getActiveWorksheet(); h.load("showGridlines");
    await ctx.sync();
    h.showGridlines = !h.showGridlines;
    await ctx.sync();
  });

  X.listarHojas = async function () {
    let res = [];
    await SFC.run(async (ctx) => {
      const hs = ctx.workbook.worksheets, a = hs.getActiveWorksheet();
      hs.load("items/id,items/name,items/visibility,items/tabColor"); a.load("id");
      await ctx.sync();
      res = hs.items.map((h, i) => ({ id: h.id, nombre: h.name, oculta: h.visibility !== "Visible", muyOculta: h.visibility === "VeryHidden", color: h.tabColor, pos: i, activa: h.id === a.id }));
    });
    return res;
  };
  /** que: ir, renombrar, subir, bajar, ocultar, mostrar, color. */
  X.hoja = (id, que, valor) => SFC.run(async (ctx) => {
    const hs = ctx.workbook.worksheets, h = hs.getItem(id);
    h.load("position"); hs.load("items/id,items/name,items/visibility");
    await ctx.sync();
    if (que === "ir") h.activate();
    else if (que === "renombrar") {
      const n = String(valor || "").trim();
      if (!n || n.length > 31 || /[\\/?*[\]:]|^'|'$/.test(n)) throw new Aviso("Un nombre de hoja lleva de 1 a 31 caracteres, sin \\ / ? * [ ] : ni comillas simples en los extremos.");
      if (hs.items.some((x) => x.id !== id && x.name.toLowerCase() === n.toLowerCase())) throw new Aviso("Ya hay una hoja llamada " + n + ".");
      h.name = n;
    } else if (que === "subir" || que === "bajar") {
      const p = h.position + (que === "subir" ? -1 : 1);
      if (p >= 0 && p < hs.items.length) h.position = p;
    } else if (que === "ocultar") {
      if (hs.items.filter((x) => x.visibility === "Visible").length < 2) throw new Aviso("Tiene que quedar al menos una hoja visible.");
      h.visibility = "Hidden";
    } else if (que === "mostrar") h.visibility = "Visible";
    else if (que === "color") h.tabColor = SFC.esNinguno(valor) ? "" : SFC.hex(valor);
    await ctx.sync();
  });
  X.mostrarHojas = () => SFC.run(async (ctx) => {
    const hs = ctx.workbook.worksheets; hs.load("items/visibility");
    await ctx.sync();
    const oc = hs.items.filter((h) => h.visibility === "Hidden");
    oc.forEach((h) => (h.visibility = "Visible"));
    await ctx.sync();
    SFC.mensaje(oc.length ? `${oc.length} hoja(s) vuelven a estar visibles.` : "No hay hojas ocultas.", "ok");
  });
  X.ordenarHojas = () => SFC.run(async (ctx) => {
    const hs = ctx.workbook.worksheets; hs.load("items/name");
    await ctx.sync();
    const orden = [...hs.items].sort((a, b) => a.name.localeCompare(b.name, "es", { numeric: true, sensitivity: "base" }));
    for (let i = 0; i < orden.length; i++) { orden[i].position = i; await ctx.sync(); }
  });

  /** Ancho de columna escrito como en Excel (en caracteres), en puntos. */
  const ancho = (car) => (car * 7 + 5) * 0.75;
  X.ancho = ancho;
  const hoy = () => { const d = new Date(); return "Last changed on: " + String(d.getDate()).padStart(2, "0") + "-" + "JanFebMarAprMayJunJulAugSepOctNovDec".substr(d.getMonth() * 3, 3) + "-" + d.getFullYear(); };
  const INDICE = "Index", TITULO = "Type the title of this Excel model into this cell", DESC = "Type a sheet description here.";
  const RESUMEN = "Type a short summary of what your model does here. This sheet updates (SFC 365 > Index) to reflect the sheet structure. It is a good idea to write a description of each sheet and classify it by type.";
  const contar = (ctx, r) => ctx.workbook.functions.countA(r).load("value");

  /** Encabezado de la hoja: título, nombre de la hoja y fecha. Usa los mismos nombres que las otras versiones del toolbox. */
  X.encabezado = () => SFC.run(async (ctx) => {
    const ws = ctx.workbook.worksheets.getActiveWorksheet(), color = P();
    ws.load("name");
    const marca = ws.names.getItemOrNullObject("TbxLastChanged"), idx = ctx.workbook.worksheets.getItemOrNullObject(INDICE);
    const nA = contar(ctx, ws.getRange("A:A")), nF = contar(ctx, ws.getRange("1:6"));
    await ctx.sync();
    if (ws.name === INDICE) throw new Aviso("Para la hoja Index usa el botón Índice.");
    const ya = !marca.isNullObject, corrido = [];
    let titulo = null, sello = "/ DRAFT";
    if (ya) {
      const b2 = ws.getRange("B2").load("formulas,values"), f4 = ws.getRange("F4").load("values");
      await ctx.sync();
      if (!esFormula(b2.formulas[0][0], b2.values[0][0]) && b2.values[0][0] !== TITULO) titulo = b2.values[0][0];
      sello = f4.values[0][0];
    } else {
      if (nA.value > 0) { ws.getRange("A:A").insert("Right"); corrido.push("una columna a la derecha"); }
      if (nF.value > 0) { ws.getRange("1:6").insert("Down"); corrido.push("6 filas hacia abajo"); }
      await ctx.sync();
    }
    ws.getRange("A1:F5").clear("All");
    ws.getRange("A:A").format.columnWidth = ancho(2.78);
    const filas = ws.getRange("1:5");
    filas.format.fill.color = "#FFFFFF"; filas.format.font.bold = true;
    ws.getRange("1:1").format.rowHeight = 4.2; ws.getRange("5:5").format.rowHeight = 4.8;
    ponerBorde(ws.getRange("5:5").format, ["EdgeBottom"], "Medium", color);
    const b2 = ws.getRange("B2");
    if (titulo) b2.values = [[F.comoTexto(titulo)]];
    else if (!idx.isNullObject) { b2.hyperlink = { documentReference: "'Index'!A1", screenTip: "Ir al índice" }; b2.formulas = [["='Index'!$C$7"]]; }
    else b2.values = [[TITULO]];
    b2.format.font.underline = "Single"; b2.format.font.color = color; b2.format.font.bold = true;
    const b3 = ws.getRange("B3");
    b3.formulas = [['=IFERROR("Sheet """&MID(CELL("filename",$A$1),FIND("]",CELL("filename",$A$1))+1,255)&"""","")']];
    b3.format.font.color = X.C.texto;
    const b4 = ws.getRange("B4");
    b4.values = [[hoy()]]; b4.format.font.bold = false; b4.format.font.color = X.C.gris;
    if (!ya) ws.names.add("TbxLastChanged", b4);
    const f4 = ws.getRange("F4");
    f4.values = [[F.comoTexto(sello)]]; f4.format.font.color = X.C.gris; f4.format.horizontalAlignment = "Center";
    ws.pageLayout.setPrintTitleRows("$1:$5");
    ws.pageLayout.orientation = "Landscape";
    ws.pageLayout.headersFooters.defaultForAllPages.centerFooter = "Page &P of &N";
    ws.getRange("B7").select();
    await ctx.sync();
    SFC.mensaje("Encabezado listo." + (corrido.length ? " El contenido se movió " + corrido.join(" y ") + "." : ""), "ok");
  });

  /**
   * Agrega una hoja en blanco. En Windows, el SFC Toolbox instalado le pone su encabezado a cada hoja nueva, un momento después de crearla:
   * se espera y se borra, porque esta hoja la arma el complemento.
   */
  X.agregarHoja = async function (ctx, nombre) {
    const ws = ctx.workbook.worksheets.add(nombre);
    await ctx.sync();
    if (Office.context.platform !== Office.PlatformType.PC) return ws;
    await new Promise((r) => setTimeout(r, 250));
    const n = ws.names.getItemOrNullObject("TbxLastChanged");
    await ctx.sync();
    if (n.isNullObject) return ws;
    n.delete();
    const todo = ws.getRange();
    todo.clear("All"); todo.format.useStandardHeight = true; todo.format.useStandardWidth = true;
    await ctx.sync();
    return ws;
  };

  /** Hoja Index con vínculos a cada hoja visible. Al actualizarla conserva el título, las descripciones y los tipos. */
  X.indice = () => SFC.run(async (ctx) => {
    const wb = ctx.workbook, hs = wb.worksheets, color = P(), F0 = 13;
    let idx = hs.getItemOrNullObject(INDICE), titulo = TITULO, resumen = RESUMEN;
    const info = {};
    hs.load("items/name,items/visibility");
    await ctx.sync();
    if (!idx.isNullObject) {
      const m = idx.names.getItemOrNullObject("TbxLastChanged"), u = idx.getUsedRangeOrNullObject(true);
      m.load("formula"); u.load("address");
      const t = idx.getRange("C7").load("values"), r = idx.getRange("C10").load("values"), tab = idx.getRange("C13:E2012").load("values");
      await ctx.sync();
      const nuestra = !m.isNullObject && /\$C\$8$/.test(m.formula);
      if (!nuestra && !u.isNullObject) throw new Aviso("Este libro ya tiene una hoja llamada Index que no creó el toolbox. Cámbiale el nombre y vuelve a intentarlo.");
      titulo = t.values[0][0] || titulo; resumen = r.values[0][0] || resumen;
      for (const f of tab.values) { if (f[0] === "") break; info["h" + f[0]] = [f[1], f[2]]; }
      const todo = idx.getRange();
      // Excel no deja mostrar u ocultar las filas de la hoja entera de una vez
      idx.getRange("2:1048576").rowHidden = false; idx.getRange("B:XFD").columnHidden = false;
      todo.dataValidation.clear(); todo.conditionalFormats.clearAll();
      todo.unmerge(); todo.clear("All");
      todo.format.useStandardHeight = true; todo.format.useStandardWidth = true;
    } else idx = await X.agregarHoja(ctx, INDICE);
    idx.position = 0;
    await ctx.sync();

    const R = (d) => idx.getRange(d);
    [["A:B", 1.44], ["C:C", 28], ["D:D", 60], ["E:E", 20], ["F:G", 1.44]].forEach(([d, w]) => (R(d).format.columnWidth = ancho(w)));
    [[1, 6], [5, 4.8], [6, 6], [10, 66]].forEach(([f, h]) => (R(f + ":" + f).format.rowHeight = h));
    const texto = (d, v, o) => { const r = R(d); r.getCell(0, 0).values = [[v]]; Object.assign(r.format.font, o); return r; };
    texto("C3", "Index", { bold: true, size: 14, color });
    texto("E3", "/ DRAFT", { bold: true, size: 14, color: X.C.gris }).format.horizontalAlignment = "Center";
    ponerBorde(R("B5:F5").format, ["EdgeBottom"], "Medium", color);
    ["C7:E7", "C8:E8", "C10:E10"].forEach((d) => R(d).merge(false));
    texto("C7:E7", F.comoTexto(titulo), { bold: true, size: 12, color });
    texto("C8:E8", hoy(), { color: X.C.gris });
    const res = texto("C10:E10", F.comoTexto(resumen), { color: X.C.gris });
    res.format.wrapText = true; res.format.horizontalAlignment = "Center"; res.format.verticalAlignment = "Center";
    const cab = R("C12:E12");
    cab.values = [["Sheet Name", "Description", "Type"]];
    cab.format.fill.color = color; cab.format.font.color = letraSobre(color); cab.format.font.bold = true; cab.format.horizontalAlignment = "Center";
    R("I3:I6").values = [["Input: Facts"], ["Input: Assumptions"], ["Calculation"], ["Output"]];

    const ver = hs.items.filter((h) => h.name !== INDICE && h.visibility === "Visible"), ult = Math.max(F0, F0 + ver.length - 1);
    ver.forEach((h, i) => {
      const f = F0 + i, v = info["h" + h.name] || [DESC, ""];
      R("C" + f).hyperlink = { documentReference: F.hojaCitada(h.name) + "A1", textToDisplay: h.name, screenTip: "Ir a la hoja" };
      R(`D${f}:E${f}`).values = [v.map(F.comoTexto)];
    });
    const tab = R(`C${F0}:E${ult}`), tipos = R(`E${F0}:E${ult}`);
    tab.format.rowHeight = 15; tab.format.verticalAlignment = "Center";
    if (ult > F0) ponerBorde(tab.format, ["InsideHorizontal"], "Thin", X.C.suave);
    ponerBorde(tab.format, ["EdgeBottom"], "Thin", X.C.gris);
    R(`C${F0}:C${ult}`).format.font.color = color;
    tipos.format.horizontalAlignment = "Center";
    tipos.dataValidation.rule = { list: { inCellDropDown: true, source: "=$I$3:$I$6" } };
    tipos.dataValidation.prompt = { showPrompt: true, title: "Sheet Type", message: "Fact inputs, assumption inputs, calculations and outputs on different sheets." };
    [["Input: Facts", "#D3F0E6", "#1B705A"], ["Input: Assumptions", "#DCE7F2", "#24486F"], ["Calculation", "#E4E9EE", "#000000"], ["Output", color, letraSobre(color)]].forEach(([t, fondo, letra]) => {
      const c = tipos.conditionalFormats.add("CellValue").cellValue;
      c.rule = { formula1: `="${t}"`, operator: "EqualTo" };
      c.format.fill.color = fondo; c.format.font.color = letra;
    });
    ponerBorde(R(`B2:F${ult + 1}`).format, LADOS.slice(0, 4), "Thin", X.C.gris);
    [ult + 1, ult + 2].forEach((f) => (R(f + ":" + f).format.rowHeight = 6));

    // Nombres que también usan las otras versiones del toolbox
    const nom = [[idx.names, "TbxLastChanged", "C8"], [wb.names, "TbxTitle", "C7"], [wb.names, "TbxIndexTable", `C${F0}:E${ult}`]];
    const viejos = nom.map(([c, n]) => c.getItemOrNullObject(n));
    await ctx.sync();
    viejos.forEach((n) => { if (!n.isNullObject) n.delete(); });
    await ctx.sync();
    nom.forEach(([c, n, d]) => c.add(n, R(d)));

    R("H:XFD").columnHidden = true;
    R(`${ult + 3}:1048576`).rowHidden = true;
    idx.tabColor = color; idx.showGridlines = false; idx.showHeadings = false;
    idx.pageLayout.orientation = "Portrait"; idx.pageLayout.setPrintArea(`A1:G${ult + 2}`); idx.pageLayout.zoom = { horizontalFitToPages: 1 }; idx.pageLayout.centerHorizontally = true;
    idx.activate(); R("C7").select();
    await ctx.sync();
    SFC.mensaje("Índice actualizado.", "ok");
  });
})();
