/* SFC Toolbox 365 - inicio de sesión, licencia, paleta de empresa y biblioteca (Supabase).
   Misma base de datos que el complemento Unlocked: tablas licencias, empresas y sesiones, bucket "biblioteca". */
(function () {
  "use strict";
  const SFC = (window.SFC = window.SFC || {});
  const URL_SB = "https://rlzwrvdxcdxclveiqaaj.supabase.co";
  const KEY = "sb_publishable_HzCnaLnA5CAL34u93UFbsw_vp71yGVG";   // clave pública (publishable), protegida por RLS
  const BUCKET = "biblioteca";

  class ErrorAcceso extends Error {}

  async function pedir(ruta, opciones) {
    opciones = opciones || {};
    const h = Object.assign({ apikey: KEY }, opciones.headers || {});
    if (opciones.token) h.Authorization = "Bearer " + opciones.token;
    if (opciones.json !== undefined) { h["Content-Type"] = "application/json"; opciones.body = JSON.stringify(opciones.json); }
    const r = await fetch(URL_SB + ruta, { method: opciones.method || (opciones.body ? "POST" : "GET"), headers: h, body: opciones.body });
    if (r.status === 400 || r.status === 401 || r.status === 403) {
      let m = "Acceso denegado.";
      try { const e = await r.json(); m = e.error_description || e.msg || e.message || m; } catch (e) {}
      if (/invalid login/i.test(m)) m = "Correo o contraseña incorrectos.";
      if (/email not confirmed/i.test(m)) m = "Confirma tu correo antes de iniciar sesión.";
      throw new ErrorAcceso(m);
    }
    if (!r.ok) throw new Error("El servidor respondió " + r.status);
    if (opciones.binario) return await r.arrayBuffer();
    const t = await r.text();
    return t ? JSON.parse(t) : null;
  }

  function guardarSesion(tok, email) {
    SFC.guardar("sesion", {
      email: email || (tok.user && tok.user.email),
      userId: tok.user && tok.user.id,
      access: tok.access_token,
      refresh: tok.refresh_token,
      expira: Date.now() + (tok.expires_in || 3600) * 1000 - 60000,
    });
  }

  SFC.sesion = () => SFC.leer("sesion", null);

  SFC.login = async function (email, clave) {
    try {
      const tok = await pedir("/auth/v1/token?grant_type=password", { json: { email, password: clave } });
      if (!tok || !tok.access_token) return "Correo o contraseña incorrectos.";
      guardarSesion(tok, email);
      return (await revisarLicencia()) ? null : "Tu cuenta no tiene una suscripción activa.";
    } catch (e) {
      if (e instanceof ErrorAcceso) return e.message;
      return "No se pudo conectar: " + e.message;
    }
  };

  SFC.logout = function () {
    ["sesion", "licencia", "coloresEmpresa", "rubro"].forEach((k) => localStorage.removeItem("sfc." + k));
  };

  /** Token vigente (lo renueva si venció). null si no hay sesión. */
  SFC.token = async function () {
    const s = SFC.sesion();
    if (!s) return null;
    if (Date.now() < s.expira) return s.access;
    try {
      const tok = await pedir("/auth/v1/token?grant_type=refresh_token", { json: { refresh_token: s.refresh } });
      guardarSesion(tok, s.email);
      return tok.access_token;
    } catch (e) {
      if (e instanceof ErrorAcceso) SFC.logout();    // sesión revocada o vencida
      return null;                                    // sin internet: sigue el periodo de gracia
    }
  };

  /** Lee la licencia y la paleta de la empresa. Devuelve true si está activa. */
  async function revisarLicencia() {
    const tk = await SFC.token();
    const s = SFC.sesion();
    if (!tk || !s) return false;
    const filtro = "&user_id=eq." + encodeURIComponent(s.userId);
    let filas;
    try {
      filas = await pedir("/rest/v1/licencias?select=plan,activa_hasta,empresa,admin,empresas(codigo,nombre,colores)" + filtro, { token: tk });
    } catch (e) {
      filas = await pedir("/rest/v1/licencias?select=plan,activa_hasta,empresa" + filtro, { token: tk });
    }
    let mejor = null;
    for (const f of filas || []) if (!mejor || new Date(f.activa_hasta) > new Date(mejor.activa_hasta)) mejor = f;
    const emp = mejor && mejor.empresas;
    SFC.guardar("licencia", {
      plan: mejor && mejor.plan,
      activaHasta: mejor && mejor.activa_hasta,
      ultimaRevision: new Date().toISOString(),
      empresa: (emp && emp.codigo) || (mejor && mejor.empresa) || null,
      empresaNombre: emp && emp.nombre,
      admin: !!(mejor && mejor.admin),
    });
    SFC.guardar("coloresEmpresa", (emp && emp.colores) || "");
    try { SFC.guardar("rubro", (await pedir("/rest/v1/rpc/mi_rubro", { token: tk, json: {} })) || "todos"); } catch (e) { console.warn("rubro", e); }
    return SFC.licenciaActiva();
  }
  SFC.revisarLicencia = async function () {
    try { return await revisarLicencia(); } catch (e) { console.warn(e); return SFC.licenciaActiva(); }
  };

  /** Rubro de los íconos: el que eligió el usuario o el de su empresa. "todos" = sin rubro. */
  SFC.rubro = () => SFC.leer("rubro", null) || "todos";
  SFC.elegirRubro = async function (codigo) {
    SFC.guardar("rubro", codigo);
    const tk = await SFC.token();
    if (!tk) throw new Error("sin conexión");
    await pedir("/rest/v1/rpc/elegir_rubro", { token: tk, json: { p_rubro: codigo } });
  };

  SFC.licencia = () => SFC.leer("licencia", {});

  SFC.estadoTexto = function () {
    const s = SFC.sesion(), l = SFC.licencia();
    if (!s) return "Sin sesión.";
    if (SFC.licenciaActiva()) return "Suscripción activa hasta " + new Date(l.activaHasta).toLocaleDateString("es-CL");
    if (l.activaHasta && new Date(l.activaHasta) <= new Date()) return "La suscripción no está activa.";
    return "Hace falta conectarse a internet para revalidar la suscripción.";
  };

  // ---------------------------------------------------------------- sesiones activas (latido cada 5 minutos)
  function idEquipo() {
    let id = SFC.leer("equipo", null);
    if (!id) { id = "web-" + crypto.getRandomValues(new Uint32Array(2)).join(""); SFC.guardar("equipo", id); }
    return id;
  }
  SFC.latido = async function () {
    try {
      const tk = await SFC.token(), s = SFC.sesion();
      if (!tk || !s) return;
      await pedir("/rest/v1/sesiones?on_conflict=user_id,equipo", {
        token: tk,
        headers: { Prefer: "resolution=merge-duplicates,return=minimal" },
        json: { user_id: s.userId, equipo: idEquipo(), nombre_equipo: SFC.APP + (SFC.esMac() ? " en Mac" : " 365"), version: "365-" + SFC.VERSION, ultima: new Date().toISOString() },
      });
    } catch (e) { /* tabla sesiones no creada o sin internet: no es importante */ }
  };

  // ---------------------------------------------------------------- biblioteca de empresa y común (Storage)
  /** Carpeta con los íconos y slides propios de SFC Toolbox: la lee cualquier cuenta con suscripción activa. */
  SFC.COMUN = "_comun";
  /** Lista carpetas y archivos bajo EMPRESA/<ruta>. */
  SFC.bibListar = async function (ruta) {
    const tk = await SFC.token(), emp = SFC.licencia().empresa;
    if (!tk || !emp) return [];
    const prefijo = emp + "/" + ruta.replace(/^\/+|\/+$/g, "") + "/";
    const r = await pedir("/storage/v1/object/list/" + BUCKET, { token: tk, json: { prefix: prefijo, limit: 1000, sortBy: { column: "name", order: "asc" } } });
    return (r || []).filter((x) => x.name !== ".emptyFolderPlaceholder").map((x) => ({ nombre: x.name, carpeta: x.id == null, ruta: prefijo + x.name }));
  };

  SFC.bibDescargar = async function (rutaCompleta) {
    const tk = await SFC.token();
    return await pedir("/storage/v1/object/authenticated/" + BUCKET + "/" + rutaCompleta.split("/").map(encodeURIComponent).join("/"), { token: tk, binario: true });
  };

  SFC.bibSubir = async function (rutaRelativa, bytes, tipo) {
    const tk = await SFC.token(), emp = SFC.licencia().empresa;
    if (!tk || !emp) throw new Error("Sin sesión");
    const ruta = (emp + "/" + rutaRelativa).split("/").map(encodeURIComponent).join("/");
    return await pedir("/storage/v1/object/" + BUCKET + "/" + ruta, {
      token: tk, method: "POST", body: new Blob([bytes], { type: tipo }), headers: { "x-upsert": "true", "Content-Type": tipo },
    });
  };
})();
