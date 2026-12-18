/* SFC Toolbox 365 - botones de la cinta (ExecuteFunction). Cada id de función es "sfc_<accion>". */
(function () {
  "use strict";
  const SFC = window.SFC;

  // Avisos desde la cinta: un diálogo pequeño (no hay panel abierto necesariamente)
  SFC.onMensaje = function (texto, tipo) {
    if (tipo === "ok") return;     // confirmaciones: no hace falta interrumpir
    const url = new URL("mensaje.html", location.href);
    url.searchParams.set("t", texto);
    Office.context.ui.displayDialogAsync(url.href, { height: 22, width: 28, displayInIframe: true }, (r) => {
      if (r.status !== Office.AsyncResultStatus.Succeeded) return;
      const d = r.value;
      d.addEventHandler(Office.EventType.DialogMessageReceived, () => d.close());
    });
  };

  function registrar(id) {
    const fn = async (event) => {
      try { await SFC.accion(id); } finally { event.completed(); }
    };
    const nombre = "sfc_" + id;
    window[nombre] = fn;
    if (Office.actions && Office.actions.associate) Office.actions.associate(nombre, fn);
  }

  Office.onReady(() => {
    Object.keys(SFC.ACCIONES).forEach(registrar);
  });
})();
