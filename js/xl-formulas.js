/* SFC Toolbox 365 - lectura de fórmulas, formatos y números de Excel como texto. Sin Office: se prueba con node (herramientas/pruebas.js). */
(function (raiz) {
  "use strict";
  const F = {};

  // ---------------------------------------------------------------- direcciones
  /** 1 = A, 27 = AA. */
  F.letra = function (n) {
    let s = "";
    while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = (n - 1 - r) / 26; }
    return s;
  };
  const numCol = (letras) => [...letras.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  F.hojaCitada = (nombre) => "'" + nombre.replace(/'/g, "''") + "'!";

  /** Junta celdas [fila, columna] (base 1) en direcciones de a lo más `max` caracteres, uniendo las seguidas de una fila o de una columna. */
  F.direcciones = function (celdas, max) {
    const unir = (a, b) => {           // a: posición que avanza; b: la que queda fija
      const cs = [...celdas].sort((x, y) => x[b] - y[b] || x[a] - y[a]), res = [];
      for (const c of cs) {
        const u = res[res.length - 1];
        if (u && u.fin[b] === c[b] && u.fin[a] + 1 === c[a]) u.fin = c; else res.push({ ini: c, fin: c });
      }
      return res;
    };
    const filas = unir(1, 0), cols = unir(0, 1), tramos = cols.length < filas.length ? cols : filas;
    const d = (c) => F.letra(c[1]) + c[0], res = [];
    let act = "";
    for (const t of tramos) {
      const x = t.ini === t.fin ? d(t.ini) : d(t.ini) + ":" + d(t.fin);
      if (act && act.length + x.length + 1 > (max || 2000)) { res.push(act); act = ""; }
      act += (act ? "," : "") + x;
    }
    if (act) res.push(act);
    return res;
  };

  // ---------------------------------------------------------------- números escritos a mano
  /** Argumentos que son parámetros (cuántos decimales, qué columna...) y no supuestos del modelo. */
  const PARAMETROS = {};
  ("ROUND:2+|ROUNDUP:2+|ROUNDDOWN:2+|MROUND:2+|TRUNC:2+|FIXED:2+|CEILING:2+|FLOOR:2+|CEILING.MATH:2+|FLOOR.MATH:2+|INDEX:2+|VLOOKUP:3+|HLOOKUP:3+" +
    "|XLOOKUP:4+|MATCH:3+|XMATCH:3+|OFFSET:2+|LEFT:2+|RIGHT:2+|MID:2+|CHOOSE:1|LARGE:2+|SMALL:2+|RANK:3+|RANK.EQ:3+|EOMONTH:2+|EDATE:2+|DATE:*|TIME:*" +
    "|TEXT:2+|SUBTOTAL:1|AGGREGATE:1,2|WEEKDAY:2+|WORKDAY:2+|MOD:2+|POWER:2+|SEQUENCE:*|TAKE:2+|DROP:2+|CHOOSECOLS:2+|CHOOSEROWS:2+|SORT:2+|SORTBY:3+" +
    "|FILTER:3+|INDIRECT:*|ADDRESS:*|PERCENTILE:2+|PERCENTILE.INC:2+|QUARTILE:2+|QUARTILE.INC:2+|LOG:2+|FIND:3+|SEARCH:3+|SUBSTITUTE:4+|REPLACE:2,3" +
    "|REPT:2+|DATEDIF:*|YEARFRAC:3+|NETWORKDAYS:*|COLUMN:*|ROW:*|BASE:*|DEC2BIN:*|BITAND:*").split("|").forEach((x) => { const p = x.split(":"); PARAMETROS[p[0]] = p[1]; });
  function esParametro(fn, idx) {
    const spec = Object.prototype.hasOwnProperty.call(PARAMETROS, fn) ? PARAMETROS[fn] : null;
    if (!spec) return false;
    return spec === "*" || spec.split(",").some((p) => (p.endsWith("+") ? idx >= parseInt(p, 10) : idx === +p));
  }
  const esCaracter = (ch) => /[A-Za-z0-9_.$!:#@]/.test(ch) || ch > "\x7f";
  /** Salta un texto entre comillas que empieza en i y devuelve la posición que sigue. */
  function saltar(f, i, q) {
    i++;
    while (i < f.length) { if (f[i] === q) { if (f[i + 1] === q) i += 2; else break; } else i++; }
    return i + 1;
  }

  /** Números escritos a mano en una fórmula (en inglés). El 0 y el 1 no cuentan. */
  F.hardcodes = function (f) {
    const res = [], pila = [], n = f.length;
    let i = 1;
    while (i < n) {
      const ch = f[i];
      if (ch === '"') i = saltar(f, i, '"');
      else if (ch === "'") { i = saltar(f, i, "'"); while (i < n && esCaracter(f[i])) i++; }
      else if (ch === "[") { let k = 1; i++; while (i < n && k > 0) { if (f[i] === "[") k++; if (f[i] === "]") k--; i++; } }
      else if (ch === "(") { pila.push({ fn: "", arg: 1 }); i++; }
      else if (ch === ")") { pila.pop(); i++; }
      else if (ch === "," || ch === ";") { if (pila.length) pila[pila.length - 1].arg++; i++; }
      else if (esCaracter(ch)) {
        let j = i;
        while (j < n && esCaracter(f[j])) j++;
        const tok = f.slice(i, j), p = pila[pila.length - 1];
        if (f[j] === "(") { pila.push({ fn: tok.replace("_xlfn.", "").toUpperCase(), arg: 1 }); j++; }
        else if (/^[\d.]*\d[\d.]*$/.test(tok) && tok !== "0" && tok !== "1" && !(p && esParametro(p.fn, p.arg))) res.push(tok);
        i = j;
      } else i++;
    }
    return res;
  };

  /** True si toda la fórmula ya está dentro de fn: =IFERROR(A1/B1,0) sí, =IFERROR(A1,0)+IFERROR(B1,0) no. */
  F.envuelta = function (f, fn) {
    const ini = "=" + fn + "(";
    if (!f.toUpperCase().startsWith(ini)) return false;
    let nivel = 0;
    for (let i = ini.length - 1; i < f.length; i++) {
      if (f[i] === '"' || f[i] === "'") { i = saltar(f, i, f[i]) - 1; continue; }
      if (f[i] === "(") nivel++;
      else if (f[i] === ")" && --nivel === 0) return !f.slice(i + 1).trim();
    }
    return false;
  };
  F.envolver = (f, fn, cola) => (F.envuelta(f, fn) ? f : "=" + fn + "(" + f.slice(1) + cola + ")");

  // ---------------------------------------------------------------- tipo de fórmula
  const EXTERNO = /\[[^\]]*\.(xl\w+|csv)\]|\[\d+\][^!]*!|\.xl(s|sx|sm|sb)\b/i;
  /** "dato" (sin referencias, como =5*3), "formula", "hoja" (lee otra hoja), "archivo" (lee otro libro) o "" si no es fórmula. */
  F.tipo = function (formula) {
    if (typeof formula !== "string" || formula[0] !== "=") return "";
    const f = formula.replace(/"[^"]*"/g, '""');
    if (EXTERNO.test(f)) return "archivo";
    if (f.replace(/'[^']*'!/g, "H!").includes("!")) return "hoja";
    const resto = f.slice(1).replace(/[A-Za-z_][A-Za-z0-9_.]*\(/g, "(").replace(/\b(TRUE|FALSE)\b/gi, "");
    return /[A-Za-z_[\]$]/.test(resto) ? "formula" : "dato";
  };
  const VOLATIL = /(?:^|[^A-Z0-9_.])(OFFSET|INDIRECT|NOW|TODAY|RAND|RANDBETWEEN|CELL|INFO)\(/i;
  /** Función que recalcula siempre. CELL("filename") no cuenta: es el modo habitual de leer el nombre de la hoja. */
  F.volatil = function (f) {
    const m = VOLATIL.exec(f.replace(/"[^"]*"/g, (x) => (x.toLowerCase() === '"filename"' ? x : '""')).replace(/CELL\("filename"/gi, "("));
    return m ? m[1].toUpperCase() : "";
  };

  /** La fórmula (i, j) es distinta de sus dos vecinas de la fila o de la columna, que son iguales entre sí. Recibe la matriz en R1C1. */
  F.rompePatron = function (rc, i, j) {
    const at = (x, y) => { const s = rc[x] && rc[x][y]; return typeof s === "string" && s[0] === "=" ? s : null; };
    const yo = at(i, j);
    if (!yo) return false;
    const izq = at(i, j - 1), arr = at(i - 1, j);
    return (izq && izq !== yo && izq === at(i, j + 1)) || (arr && arr !== yo && arr === at(i + 1, j)) || false;
  };

  // ---------------------------------------------------------------- $ de las referencias
  /** Tipo de referencia de un trozo de fórmula: 1 = celda, 2 = columna (A en A:A), 3 = fila (1 en 1:1). */
  function leerRef(tok, prev, next) {
    if (next === "(" || next === "!" || next === "[") return null;
    const m = /^(\$?)([A-Za-z]{0,3})(\$?)(\d{0,7})$/.exec(tok);
    if (!m) return null;
    const [, a, col, b, fila] = m, rango = prev === ":" || next === ":";
    if (col && numCol(col) > 16384) return null;
    if (col && fila) return +fila >= 1 && +fila <= 1048576 ? { t: 1, c: !!a, r: !!b, col, fila } : null;
    if (col && !b) return rango ? { t: 2, c: !!a, r: false, col, fila } : null;
    if (!col && fila && !b) return rango ? { t: 3, c: false, r: !!a, col, fila } : null;
    return null;
  }
  /** Cambia los $ al siguiente modo, como F4: A1, $A$1, A$1, $A1. modoFijo deja todo en ese modo. Devuelve {f, modo}; modo "" si no hay referencias. */
  F.ciclarRefs = function (f, modoFijo) {
    const refs = [];
    let i = 0;
    while (i < f.length) {
      const ch = f[i];
      if (ch === '"' || ch === "'") i = saltar(f, i, ch);
      else if (ch === "[") { let k = 1; i++; while (i < f.length && k > 0) { if (f[i] === "[") k++; if (f[i] === "]") k--; i++; } }
      else if (/[A-Za-z0-9_.$]/.test(ch) || ch > "\x7f") {
        const st = i;
        while (i < f.length && (/[A-Za-z0-9_.$]/.test(f[i]) || f[i] > "\x7f")) i++;
        const r = leerRef(f.slice(st, i), f[st - 1], f[i]);
        if (r) refs.push(Object.assign(r, { ini: st, fin: i }));
      } else i++;
    }
    if (!refs.length) return { f, modo: "" };
    let c, r;
    if (modoFijo) { c = modoFijo[0] === "$"; r = modoFijo.endsWith("$1"); }
    else {
      const g = refs.find((x) => x.t === 1);
      if (!g) c = r = !(refs[0].c || refs[0].r);
      else if (g.c === g.r) { c = !g.c; r = true; }
      else { c = !g.c; r = false; }
    }
    let o = f;
    for (const x of refs.reverse()) {
      const col = (c ? "$" : "") + x.col, fila = (r ? "$" : "") + x.fila;
      o = o.slice(0, x.ini) + (x.t === 1 ? col + fila : x.t === 2 ? col : fila) + o.slice(x.fin);
    }
    return { f: o, modo: (c ? "$" : "") + "A" + (r ? "$" : "") + "1" };
  };

  // ---------------------------------------------------------------- formatos de número
  /** Recorre un formato llamando a fn(ch, i) solo en lo que no está entre comillas, corchetes ni escapado. fn devuelve true para parar. */
  function recorrer(s, fn) {
    let q = false, cor = false;
    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      if (q) { if (ch === '"') q = false; continue; }
      if (cor) { if (ch === "]") cor = false; continue; }
      if (ch === '"') { q = true; continue; }
      if (ch === "[") { cor = true; continue; }
      if (ch === "\\" || ch === "_" || ch === "*") { i++; continue; }
      if (fn(ch, i)) return true;
    }
    return false;
  }
  function secciones(fmt) {
    const cortes = [-1];
    recorrer(fmt, (ch, i) => { if (ch === ";") cortes.push(i); });
    return cortes.map((c, k) => fmt.slice(c + 1, cortes[k + 1]));
  }
  function ultimoDigito(s) {
    let u = -1;
    recorrer(s, (ch, i) => {
      if (ch === "E" && (s[i + 1] === "+" || s[i + 1] === "-")) return true;      // 0.0E+00: el exponente no cuenta
      if (ch === "0" || ch === "#" || ch === "?") u = i;
      return false;
    });
    return u;
  }
  const esFecha = (fmt) => fmt === "@" || recorrer(fmt, (ch) => /[dmyhs]/i.test(ch));
  const SUFIJOS = ["", " K", " M", " B"];

  /** 0 = unidades, 1 = miles, 2 = millones, 3 = miles de millones. */
  F.nivelEscala = function (fmt) {
    if (!fmt || fmt === "General") return 0;
    const s = secciones(fmt)[0], p = ultimoDigito(s);
    return p < 0 ? 0 : /^,*/.exec(s.slice(p + 1))[0].length;
  };
  F.escalar = function (fmt, nivel, sufijo) {
    if (!fmt || /^general$/i.test(fmt)) { if (!nivel) return "General"; fmt = "#,##0"; }
    if (esFecha(fmt)) return fmt;
    return secciones(fmt).map((s, k) => {
      if (k > 2 || recorrer(s, (ch) => ch === "%")) return s;
      const p = ultimoDigito(s);
      if (p < 0) return s;
      const resto = s.slice(p + 1).replace(/^,+/, "").replace(/^\s*"\s*(K|MM|M|BN|B|MIL)"/i, "").replace(/^\\\s?\\?(K|M|B)/, "");
      return s.slice(0, p + 1) + ",".repeat(nivel) + (sufijo && nivel ? '"' + SUFIJOS[nivel] + '"' : "") + resto;
    }).join(";");
  };
  /** Agrega (1) o quita (-1) un decimal en cada sección. */
  F.decimales = function (fmt, paso) {
    if (!fmt || /^general$/i.test(fmt)) fmt = "0";
    if (esFecha(fmt)) return fmt;
    return secciones(fmt).map((s) => {
      const u = ultimoDigito(s);
      if (u < 0) return s;
      let ini = u;
      while (ini > 0 && "0#?,.".includes(s[ini - 1])) ini--;
      const punto = s.slice(ini, u + 1).indexOf(".");
      if (paso > 0) return s.slice(0, u + 1) + (punto >= 0 ? "0" : ".0") + s.slice(u + 1);
      if (punto < 0) return s;
      return s.slice(0, u - ini - punto === 1 ? u - 1 : u) + s.slice(u + 1);
    }).join(";");
  };

  // ---------------------------------------------------------------- números y textos
  /** Lee 1.234,5 / 1,234.5 / 25% / $1.200 / (300). El % se ignora. null si no es un número. dec = signo decimal del equipo, para lo ambiguo. */
  F.leerNumero = function (t, dec) {
    let s = String(t == null ? "" : t).replace(/\s/g, ""), neg = false;
    const par = /^\((.*)\)$/.exec(s);
    if (par) { neg = true; s = par[1]; }
    s = s.replace(/[$%€]/g, "");
    if (/^[-–−]/.test(s)) { neg = !neg; s = s.slice(1); } else if (s[0] === "+") s = s.slice(1);
    if (!/^[\d.,]*\d[\d.,]*$/.test(s)) return null;
    const nP = s.split(".").length - 1, nC = s.split(",").length - 1;
    let d = "";
    if (nP && nC) d = s.lastIndexOf(".") > s.lastIndexOf(",") ? "." : ",";
    else if (nP + nC === 1) {
      const sep = nP ? "." : ",", pos = s.indexOf(sep);
      const miles = s.length - pos - 1 === 3 && pos > 0 && pos <= 3 && s[0] !== "0" && sep !== dec;
      d = miles ? "" : sep;
    }
    let entero = s, resto = "";
    if (d) { const p = s.lastIndexOf(d); entero = s.slice(0, p); resto = s.slice(p + 1); if (entero.includes(d)) return null; }
    const g = entero.split(/[.,]/);
    if (g.length > 1 && (!g[0].length || g[0].length > 3 || g.slice(1).some((x) => x.length !== 3))) return null;
    const v = parseFloat(g.join("") + "." + resto + "0");
    return neg ? -v : v;
  };

  const MES = /^(ene|feb|mar|abr|may|jun|jul|ago|sep|set|oct|nov|dic|jan|apr|aug|dec)[a-z]*\.?[\s\-/]*\d/i;
  /** El texto con apóstrofo delante si Excel podría entenderlo como otra cosa ("001", "mar 1", "=A1"). */
  F.comoTexto = function (s) {
    if (typeof s !== "string" || !s) return s;
    return /^[\d=+\-@'#($€.,/ ]/.test(s) || /^\s*(TRUE|FALSE|VERDADERO|FALSO)\s*$/i.test(s) || MES.test(s) ? "'" + s : s;
  };

  if (typeof module !== "undefined" && module.exports) module.exports = F;
  else (raiz.SFC = raiz.SFC || {}).F = F;
})(typeof window === "undefined" ? globalThis : window);
