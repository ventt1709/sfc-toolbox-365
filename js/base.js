/* SFC Toolbox 365 - base común de PowerPoint y Excel: avisos, licencia, paleta y archivos. No toca el documento. */
(function () {
  "use strict";
  const SFC = (window.SFC = window.SFC || {});
  SFC.VERSION = "0.3.0";

  // ---------------------------------------------------------------- utilidades
  class Aviso extends Error {}
  SFC.Aviso = Aviso;

  // Versión de Office en que apareció cada conjunto de funciones (documentación de Microsoft, 2026-12-23)
  const VERSIONES = {
    PowerPoint: { "1.8": ["2504", "16.96"], "1.9": ["2508", "16.100"], "1.10": ["2601", "16.105"] },
    Excel: { "1.9": ["1903", "16.24"], "1.11": ["2002", "16.33"], "1.12": ["2008", "16.40"], "1.13": ["2102", "16.50"], "1.14": ["2108", "16.52"], "1.20": ["2509", "16.100"] },
  };

  SFC.esMac = () => { try { return Office.context.platform === Office.PlatformType.Mac; } catch (e) { return false; } };

  SFC.has = function (v) {
    try { return Office.context.requirements.isSetSupported(SFC.APP + "Api", v); } catch (e) { return false; }
  };

  /** Corta la acción con un aviso claro si esta versión de Office no tiene la función. */
  SFC.exigir = function (v, que) {
    if (SFC.has(v)) return;
    const n = (VERSIONES[SFC.APP] || {})[v];
    const cual = !n ? "una versión más nueva" : SFC.esMac() ? "la versión " + n[1] + " o posterior" : "la versión " + n[0] + " o posterior";
    throw new Aviso(que + ": hace falta " + SFC.APP + " de Microsoft 365, " + cual + ".");
  };

  SFC.guardar = (k, v) => { try { localStorage.setItem("sfc." + k, JSON.stringify(v)); } catch (e) {} };
  SFC.leer = (k, def) => {
    try { const s = localStorage.getItem("sfc." + k); return s == null ? def : JSON.parse(s); } catch (e) { return def; }
  };

  SFC.onMensaje = null;          // el panel la reemplaza para mostrar avisos; la cinta abre un diálogo
  SFC.mensaje = function (texto, tipo) {
    if (SFC.onMensaje) SFC.onMensaje(texto, tipo || "info");
    else console.log("[SFC]", texto);
  };

  /** Ejecuta una acción sobre el documento con manejo de errores y licencia. SFC.motor lo define cada app. */
  SFC.run = async function (fn, opciones) {
    if (!SFC.licenciaActiva()) {
      SFC.mensaje("Inicia sesión en el panel SFC Toolbox para usar esta función.", "error");
      return false;
    }
    try {
      await SFC.motor(fn, opciones || {});
      return true;
    } catch (e) {
      if (e instanceof Aviso) SFC.mensaje(e.message, "info");
      else {
        console.error(e);
        let m = e && e.message ? e.message : String(e);
        if (e && e.code === "ApiNotFound") m = "tu versión de " + SFC.APP + " no tiene esta función todavía.";
        if (e && e.code === "InvalidOperationInCellEditMode") m = "termina de escribir en la celda (Enter) y vuelve a intentarlo.";
        if (e && e.code === "InvalidSelection") m = "selecciona celdas primero.";
        if (e && e.code === "AccessDenied") m = "la hoja o el archivo está protegido.";
        SFC.mensaje("No se pudo completar la acción: " + m, "error");
      }
      return false;
    }
  };

  // ---------------------------------------------------------------- licencia (estado guardado por auth.js)
  SFC.licenciaActiva = function () {
    const lic = SFC.leer("licencia", null);
    if (!lic || !lic.activaHasta || !lic.ultimaRevision) return false;
    const ahora = Date.now();
    return new Date(lic.activaHasta).getTime() > ahora &&
      ahora - new Date(lic.ultimaRevision).getTime() <= 7 * 86400000;   // 7 días sin conexión
  };

  /** Ejecuta un botón de la cinta o del panel. SFC.ACCIONES lo llena acciones.js (PowerPoint) o xl-acciones.js (Excel). */
  SFC.accion = function (id) {
    const f = SFC.ACCIONES[id];
    return f ? f() : Promise.resolve(false);
  };

  SFC.esc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, (c) => "&#" + c.charCodeAt(0) + ";");

  // ---------------------------------------------------------------- paleta
  /** Paleta de fábrica, propia de SFC Toolbox. Si la empresa de la licencia tiene la suya, esa llega con la licencia. */
  SFC.PALETA_BASE = [
    "# Colores del SFC Toolbox",
    "[Paleta]",
    "Col1 = D92D3A, A31D28, 000000, FFFFFF, none",
    "Col2 = E4E9EE, BFC8D2, 8C98A6, 5B6775, 2E3744",
    "Col3 = DCE7F2, A9C3DE, 6E98C2, 3F6FA3, 24486F",
    "Col4 = FBE1ED, F2A8CB, E0609F, C73B82, 7A1F50",
    "Col5 = FFF0CC, FFD980, F7B731, D08F10, 8C5E06",
    "Col6 = D3F0E6, 95DAC2, 2F9A7A, 1B705A, 0F4C3D",
    "Col7 = EEF7F5, 4FE0D2, 0B8A8A, 0C5C66, 06313D",
    "Col8 = E6E1F7, BFB3EA, 8B78D2, 5F4BB0, 3B2C78",
    "[Defecto]",
    "Principal = 06313D",
  ].join("\n");

  const rgb = (hex) => [0, 2, 4].map((i) => parseInt(String(hex).replace("#", "").substr(i, 2), 16));
  /** Tono (0-360), saturación y luz (0-1) de un color. */
  SFC.hsl = function (hex) {
    const [r, g, b] = rgb(hex).map((x) => x / 255), mx = Math.max(r, g, b), mn = Math.min(r, g, b), d = mx - mn, l = (mx + mn) / 2;
    if (!d) return { h: 0, s: 0, l };
    const h = mx === r ? ((g - b) / d + 6) % 6 : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
    return { h: h * 60, s: d / (1 - Math.abs(2 * l - 1)), l };
  };

  /** Colores fijos de las herramientas (semáforos, sellos, notas). Con paleta propia se toma el tono más parecido de esa paleta. */
  const FIJOS = { rojo: "D92D3A", amarillo: "F7B731", verde: "2F9A7A", gris: "BFC8D2", nota: "FFF0CC", borde: "BFC8D2" };
  const TONOS = { rojo: [0, 0.4], amarillo: [48, 0.6], verde: [145, 0.4], nota: [48, 0.88] };
  SFC.fijo = function (nombre) {
    const t = TONOS[nombre];
    if (!t || textoPaleta() === SFC.PALETA_BASE) return FIJOS[nombre];
    let mejor = null, puntaje = 45;
    for (const hex of SFC.paleta().colores) {
      if (!/^[0-9A-F]{6}$/.test(hex)) continue;
      const c = SFC.hsl(hex), d = Math.abs(((c.h - t[0] + 540) % 360) - 180);
      if (c.s < 0.15 || d > 35 || Math.abs(c.l - t[1]) > 0.25) continue;
      const p = d + Math.abs(c.l - t[1]) * 40;
      if (p < puntaje) { puntaje = p; mejor = hex; }
    }
    return mejor || FIJOS[nombre];
  };

  /** Lee un texto tipo Colores.txt. Devuelve {columnas, filas, colores[] (fila por fila)}. */
  SFC.leerPaleta = function (texto) {
    const cols = [];
    let enPaleta = false;
    for (const raw of String(texto || "").split("\n")) {
      const l = raw.trim();
      if (!l || l.startsWith("#")) continue;
      if (l.startsWith("[")) { enPaleta = l.toLowerCase() === "[paleta]"; continue; }
      if (!enPaleta) continue;
      const eq = l.indexOf("=");
      if (eq < 0) continue;
      cols.push(l.slice(eq + 1).split(",").map((s) => s.trim().toUpperCase()));
    }
    if (!cols.length) return SFC.leerPaleta(SFC.PALETA_BASE);
    const filas = Math.max(...cols.map((c) => c.length));
    const colores = [];
    for (let r = 0; r < filas; r++) for (const c of cols) colores.push(r < c.length ? c[r] : "NONE");
    return { columnas: cols.length, filas, colores };
  };

  /** Orden: colores propios > paleta de la empresa > paleta base. */
  SFC.paleta = function () {
    return SFC.leerPaleta(textoPaleta());
  };

  const textoPaleta = () => SFC.leer("coloresPropios", "") || SFC.leer("coloresEmpresa", "") || SFC.PALETA_BASE;

  /** Color principal según la empresa: [Defecto] Principal o CuadroRelleno, o el tono base (4º) de la primera columna con color. */
  SFC.principalDeFabrica = function () {
    const t = textoPaleta();
    for (const clave of ["Principal", "CuadroRelleno"]) {
      const m = new RegExp("^[ \\t]*" + clave + "[ \\t]*=[ \\t]*#?([0-9a-f]{6})\\b", "im").exec(t);
      if (m) return m[1].toUpperCase();
    }
    const p = SFC.leerPaleta(t);
    for (let c = 1; c < p.columnas; c++) {
      const h = p.colores[Math.min(3, p.filas - 1) * p.columnas + c];
      if (!/^[0-9A-F]{6}$/.test(h)) continue;
      const v = rgb(h), mx = Math.max(...v);
      if (mx && (mx - Math.min(...v)) / mx >= 0.35) return h;      // sin contar los grises
    }
    return FIJOS_PRINCIPAL;
  };
  const FIJOS_PRINCIPAL = "06313D";

  /** Color principal para íconos, números y tablas: el que eligió el usuario o el de su empresa. */
  SFC.colorPrincipal = () => SFC.leer("colorPrincipal", null) || SFC.principalDeFabrica();

  SFC.esNinguno = (hex) => !hex || String(hex).toUpperCase() === "NONE";
  SFC.hex = (h) => "#" + String(h).replace("#", "").toUpperCase();
  SFC.esOscuro = function (hex) {
    const n = parseInt(String(hex).replace("#", ""), 16);
    const r = (n >> 16) & 255, g = (n >> 8) & 255, b = n & 255;
    return 0.299 * r + 0.587 * g + 0.114 * b < 140;
  };

  /** Un color para cada serie de un gráfico: el principal y después el tono base de cada columna de la paleta. */
  SFC.coloresSeries = function () {
    const p = SFC.paleta(), res = [SFC.colorPrincipal()];
    for (let c = 0; c < p.columnas; c++) {
      const col = []; for (let r = 0; r < p.filas; r++) col.push(p.colores[r * p.columnas + c]);
      const tonos = !SFC.esNinguno(col[0]) && !SFC.esNinguno(col[3]) && SFC.hsl(col[0]).l > SFC.hsl(col[3]).l + 0.15;
      const hex = tonos ? col[3] : col[0];
      if (!SFC.esNinguno(hex) && hex !== "000000" && hex !== "FFFFFF" && !res.includes(hex)) res.push(hex);
    }
    return res;
  };

  // ---------------------------------------------------------------- base64 y zip
  SFC.base64ABytes = function (b64) {
    const bin = atob(b64);
    const u = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
    return u;
  };
  SFC.bytesABase64 = function (bytes) {
    const u = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    let s = "";
    for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000));
    return btoa(s);
  };

  /** Abre un zip (pptx) sin leerlo entero: sirve con archivos grandes. Devuelve {nombres, leer(nombre) -> texto o null}. */
  SFC.abrirZip = async function (blob) {
    if (typeof DecompressionStream === "undefined") throw new Aviso("Buscar en tus archivos: hace falta macOS 13.3 o posterior, o un Office más nuevo.");
    const parte = async (a, b) => new Uint8Array(await blob.slice(a, b).arrayBuffer());
    const vista = (u) => new DataView(u.buffer, u.byteOffset, u.byteLength);
    const dec = new TextDecoder(), dir = {};
    const cola = await parte(Math.max(0, blob.size - 65557), blob.size), dc = vista(cola);
    let e = cola.length - 22;
    while (e >= 0 && dc.getUint32(e, true) !== 0x06054b50) e--;
    if (e < 0) throw new Aviso("El archivo no es un .pptx válido (¿tiene contraseña?).");
    const n = dc.getUint16(e + 10, true), ini = dc.getUint32(e + 16, true);
    const cen = await parte(ini, ini + dc.getUint32(e + 12, true)), d = vista(cen);
    for (let k = 0, p = 0; k < n; k++) {
      const ln = d.getUint16(p + 28, true);
      dir[dec.decode(cen.subarray(p + 46, p + 46 + ln))] = { metodo: d.getUint16(p + 10, true), tam: d.getUint32(p + 20, true), off: d.getUint32(p + 42, true) };
      p += 46 + ln + d.getUint16(p + 30, true) + d.getUint16(p + 32, true);
    }
    const leer = async (nombre) => {
      const f = dir[nombre];
      if (!f) return null;
      const cab = vista(await parte(f.off, f.off + 30)), a = f.off + 30 + cab.getUint16(26, true) + cab.getUint16(28, true);
      const datos = await parte(a, a + f.tam);
      if (f.metodo === 0) return dec.decode(datos);
      return await new Response(new Blob([datos]).stream().pipeThrough(new DecompressionStream("deflate-raw"))).text();
    };
    return { nombres: Object.keys(dir), leer };
  };
})();
