/* Mapa de acciones de Excel: mismos ids que usan la cinta (commands.js) y el panel. */
(function () {
  "use strict";
  const SFC = window.SFC, X = SFC.X;
  SFC.ACCIONES = {
    // formato
    x_tipo: () => X.colorPorTipo(),
    x_cargar: () => X.aplicarEstilos(),
    x_titulos: () => X.ciclarTitulos(),
    x_estilos: () => X.ciclarEstilos(),
    x_seccion: () => X.tituloSeccion(),
    x_centrar: () => X.centrarEnSeleccion(),
    x_sinformato: () => X.quitarFormato(),
    x_control: () => X.celdaControl(SFC.leer("controlRegla", "TRUE"), SFC.leer("controlValor", "")),
    x_num: () => X.formatoNumero(null),
    x_decmas: () => X.decimales(1),
    x_decmenos: () => X.decimales(-1),
    x_escala: () => X.escala(null),
    x_escala0: () => X.escala(0),
    x_escala1: () => X.escala(1),
    x_escala2: () => X.escala(2),
    x_escala3: () => X.escala(3),
    // fórmulas y textos
    x_iferror: () => X.iferror(SFC.leer("iferrorValor", "0")),
    x_round: () => X.round(SFC.leer("roundDec", 0)),
    x_refs: () => X.ciclarRefs(),
    x_valores: () => X.aValores(),
    x_espacios: () => X.espacios(),
    x_may: () => X.mayusculas("may"),
    x_min: () => X.mayusculas("min"),
    x_nombre: () => X.mayusculas("nombre"),
    x_txtnum: () => X.textoANumero(),
    // hojas
    x_listo: () => X.dejarListo(),
    x_encabezado: () => X.encabezado(),
    x_indice: () => X.indice(),
    x_cuadricula: () => X.cuadricula(),
    x_mostrar: () => X.mostrarHojas(),
    // revisión
    x_informe: () => X.informe(),
    x_mapa: () => X.mapa(),
    x_b_hard: () => X.buscar("hard"),
    x_b_num: () => X.buscar("num"),
    x_b_inc: () => X.buscar("inc"),
    x_b_ref: () => X.buscar("ref"),
    x_b_err: () => X.buscar("err"),
    // gráficos
    x_graf: () => X.formatoGraficos(),
    x_grafcolor: () => X.coloresGraficos(),
    x_waterfall: () => X.waterfall(),
  };
  ["inferior", "superior", "todos", "contorno", "grueso", "ninguno"].forEach((t) => (SFC.ACCIONES["x_borde_" + t] = () => X.bordes(t)));
})();
