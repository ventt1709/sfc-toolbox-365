# Uso: python manifiesto.py <url_base_https> [carpeta_salida]
# Escribe manifest.xml (PowerPoint) y manifest-excel.xml. Son dos porque cada aplicación exige sus propias funciones de Office:
# en un manifiesto común, pedir PowerPointApi dejaría fuera a Excel.
import os, sys
from xml.sax.saxutils import escape
BASE = sys.argv[1].rstrip("/"); CARPETA = sys.argv[2] if len(sys.argv) > 2 else "."
VERSION = "0.3.0.0"
PAGINA = "taskpane.html"
imgs, urls, short, long_ = {}, {}, {}, {}
def img(k):
    for s in (16, 32, 80): imgs[f"I.{k}.{s}"] = f"{BASE}/assets/{k}-{s}.png"
    return "<Icon>" + "".join(f'<bt:Image size="{s}" resid="I.{k}.{s}"/>' for s in (16, 32, 80)) + "</Icon>"
def txt(id_, label, tip):
    short[f"L.{id_}"] = label; long_[f"T.{id_}"] = tip
    return f'<Label resid="L.{id_}"/><Supertip><Title resid="L.{id_}"/><Description resid="T.{id_}"/></Supertip>'
def accion_fn(acc): return f'<Action xsi:type="ExecuteFunction"><FunctionName>sfc_{acc}</FunctionName></Action>'
def accion_pane(tab):
    k = f"U.Pane.{tab or 'base'}"
    urls[k] = f"{BASE}/{PAGINA}" + (f"?tab={tab}" if tab else "")
    return f'<Action xsi:type="ShowTaskpane"><TaskpaneId>SFCPanel</TaskpaneId><SourceLocation resid="{k}"/></Action>'
def boton(id_, label, tip, icono, accion):
    return f'<Control xsi:type="Button" id="SFC.B.{id_}">{txt(id_, label, tip)}{img(icono)}{accion}</Control>'
def menu(id_, label, tip, icono, items):
    its = "".join(f'<Item id="SFC.M.{id_}.{a}">{txt(id_+"."+a, l, t)}{img(ic)}{accion_fn(a)}</Item>' for a, l, t, ic in items)
    return f'<Control xsi:type="Menu" id="SFC.B.{id_}">{txt(id_, label, tip)}{img(icono)}<Items>{its}</Items></Control>'
def grupo(id_, label, icono, controles):
    short[f"L.G{id_}"] = label
    return f'<Group id="SFC.G.{id_}"><Label resid="L.G{id_}"/>{img(icono)}{"".join(controles)}</Group>'

A = [("izq","Izquierda"),("centro","Centro"),("der","Derecha"),("arriba","Arriba"),("medio","Medio"),("abajo","Abajo")]
grupos = [
 grupo("Panel", "Panel", "panel", [
   boton("Panel", "Panel", "Abre el panel del SFC Toolbox (colores, alinear, elementos, tablas).", "panel", accion_pane(None)),
   boton("Iconos", "Íconos", "Íconos de SFC Toolbox por rubro y los de tu empresa.", "iconos", accion_pane("iconos")),
   boton("Slides", "Slides", "Slides de SFC Toolbox y de tu empresa.", "slides", accion_pane("slides")),
 ]),
 grupo("Alinear", "Alinear", "alin_izq",
   [boton("alin_"+a, l, f"Alinear: {l.lower()}. Con una sola forma, respecto de la slide.", "alin_"+a, accion_fn("alin_"+a)) for a, l in A] + [
   menu("Primera", "A la primera", "Alinear respecto de la primera forma seleccionada.", "primera",
        [("prim_"+a, l+" (a la primera)", f"Alinea a la {l.lower()} de la primera forma seleccionada.", "alin_"+a) for a, l in A]),
   menu("Distribuir", "Distribuir", "Distribuir, juntar, igualar e intercambiar.", "distribuir", [
        ("dist_h","Distribuir horizontal","Mismo espacio horizontal entre 3 o más formas.","dist_h"),
        ("dist_v","Distribuir vertical","Mismo espacio vertical entre 3 o más formas.","dist_v"),
        ("juntar_h","Juntar horizontal","Pega las formas una al lado de la otra, sin espacio.","juntar_h"),
        ("juntar_v","Juntar vertical","Pega las formas una debajo de la otra, sin espacio.","juntar_v"),
        ("igual_ancho","Igualar ancho","Mismo ancho que la primera forma seleccionada.","igual_ancho"),
        ("igual_alto","Igualar alto","Mismo alto que la primera forma seleccionada.","igual_alto"),
        ("igual_tamano","Igualar tamaño","Mismo ancho y alto que la primera forma seleccionada.","igual_tamano"),
        ("intercambiar","Intercambiar","Intercambia la posición de 2 formas.","intercambiar")]),
 ]),
 grupo("Posicion", "Posición", "pos_copiar", [
   boton("pos_copiar", "Copiar posición", "Guarda posición y tamaño de lo seleccionado.", "pos_copiar", accion_fn("pos_copiar")),
   menu("Pegar", "Pegar posición", "Aplica la posición copiada a lo seleccionado.", "pos_pegar", [
        ("pos_pegar","Posición y tamaño","Mueve y escala lo seleccionado a la posición copiada.","pos_pegar"),
        ("pos_pegarsolo","Solo posición","Mueve sin cambiar el tamaño.","pos_copiar"),
        ("pos_pegartam","Solo tamaño","Cambia el tamaño sin mover.","igual_tamano")]),
   menu("Orden", "Orden", "Orden, agrupar y rotar.", "orden", [
        ("orden_frente","Traer al frente","Trae lo seleccionado al frente.","orden_frente"),
        ("orden_adelante","Traer adelante","Sube un nivel.","orden_adelante"),
        ("orden_atras","Enviar atrás","Baja un nivel.","orden_atras"),
        ("orden_fondo","Enviar al fondo","Envía lo seleccionado al fondo.","orden_fondo"),
        ("agrupar","Agrupar","Agrupa las formas seleccionadas.","agrupar"),
        ("desagrupar","Desagrupar","Desagrupa el grupo seleccionado.","desagrupar"),
        ("rotar","Rotar 90°","Rota 90° a la derecha.","rotar")]),
 ]),
 grupo("Elementos", "Elementos", "sello", [
   menu("Insertar", "Insertar", "Cuadros, encabezados, procesos, listas y notas al pie.", "mas", [
        ("cuadro","Cuadro de texto","Cuadro con el color principal.","tabla"),
        ("cuadror","Cuadro redondeado","Cuadro con esquinas redondeadas.","tabla"),
        ("header1","Encabezado de 1 columna","Barra de título a todo el ancho.","mas"),
        ("header2","Encabezados de 2 columnas","Dos barras de título iguales.","mas"),
        ("header3","Encabezados de 3 columnas","Tres barras de título iguales.","mas"),
        ("chevron3","Proceso de 3 etapas","Flechas de proceso.","mas"),
        ("chevron4","Proceso de 4 etapas","Flechas de proceso.","mas"),
        ("chevron5","Proceso de 5 etapas","Flechas de proceso.","mas"),
        ("lista","Lista","Cuadro de texto con viñetas.","mas"),
        ("nota","Nota al pie","Texto pequeño abajo en la slide.","mas")]),
   menu("Sello", "Sello", "Sello de estado arriba a la derecha (se alterna).", "sello", [
        ("sello_DRAFT","DRAFT","Pone o quita el sello DRAFT.","sello"),
        ("sello_PRELIMINAR","PRELIMINAR","Pone el sello PRELIMINAR.","sello"),
        ("sello_CONFIDENCIAL","CONFIDENCIAL","Pone el sello CONFIDENCIAL.","sello"),
        ("sello_quitar","Quitar sello","Quita el sello de la slide.","menos")]),
   boton("comment", "Comment box", "Globo amarillo para comentarios internos.", "comment", accion_fn("comment")),
   boton("callout", "Callout", "Nota en rojo.", "callout", accion_fn("callout")),
   boton("numero", "Número", "Círculo numerado (sigue la numeración si hay uno seleccionado).", "numero", accion_fn("numero")),
   menu("Semaforo", "Semáforo", "Círculo de semáforo.", "semaforo", [
        ("sem_rojo","Rojo","Semáforo rojo.","sem_rojo"),
        ("sem_amarillo","Amarillo","Semáforo amarillo.","sem_amarillo"),
        ("sem_verde","Verde","Semáforo verde.","sem_verde")]),
 ]),
 grupo("Tablas", "Tablas", "tabla", [
   menu("Tablas", "Tablas", "Tablas con el formato de tu empresa.", "tabla", [
        ("tabla_nueva","Tabla nueva","Inserta una tabla de 4 x 3 con formato.","tabla"),
        ("tabla_formato","Dar formato","Aplica el formato de empresa a la tabla seleccionada.","tabla"),
        ("tabla_fila","Agregar fila","Agrega una fila al final.","mas"),
        ("tabla_col","Agregar columna","Agrega una columna al final.","mas"),
        ("tabla_qfila","Quitar última fila","Quita la última fila.","menos"),
        ("tabla_qcol","Quitar última columna","Quita la última columna.","menos"),
        ("tabla_total","Fila de totales","Suma cada columna numérica en una fila nueva.","suma")]),
 ]),
 grupo("Revision", "Revisión", "revision", [
   boton("Scanner", "Slide Scanner", "Revisa la presentación antes de enviarla.", "revision", accion_pane("revision")),
 ]),
]

def res(tag, d, attr="DefaultValue"):
    return "".join(f'<bt:{tag} id="{k}" {attr}="{escape(v, {chr(34): "&quot;"})}"/>' for k, v in d.items())

def escribir(salida, id_app, host, conjunto, minimo, pagina, comandos, descripcion, inicio, grupos):
    """Escribe un manifiesto con los grupos ya armados y deja vacíos los recursos para el siguiente."""
    urls["U.Commands"] = f"{BASE}/{comandos}"
    urls["U.Ayuda"] = f"{BASE}/ayuda.html"
    urls["U.Pane.base"] = f"{BASE}/{pagina}"
    short["L.Tab"] = "SFC 365"
    short["L.GSTitle"] = "SFC Toolbox 365 está listo"
    long_["T.GSDesc"] = inicio
    xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0" xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="TaskPaneApp">
  <Id>{id_app}</Id>
  <Version>{VERSION}</Version>
  <ProviderName>SFC</ProviderName>
  <DefaultLocale>es-ES</DefaultLocale>
  <DisplayName DefaultValue="SFC Toolbox 365"/>
  <Description DefaultValue="{descripcion}"/>
  <IconUrl DefaultValue="{BASE}/assets/logo-32.png"/>
  <HighResolutionIconUrl DefaultValue="{BASE}/assets/logo-64.png"/>
  <SupportUrl DefaultValue="{BASE}/ayuda.html"/>
  <AppDomains>
    <AppDomain>https://rlzwrvdxcdxclveiqaaj.supabase.co</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="{host}"/>
  </Hosts>
  <Requirements>
    <Sets DefaultMinVersion="1.1">
      <Set Name="{conjunto}" MinVersion="{minimo}"/>
    </Sets>
  </Requirements>
  <DefaultSettings>
    <SourceLocation DefaultValue="{BASE}/{pagina}"/>
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="{host}">
        <DesktopFormFactor>
          <GetStarted>
            <Title resid="L.GSTitle"/>
            <Description resid="T.GSDesc"/>
            <LearnMoreUrl resid="U.Ayuda"/>
          </GetStarted>
          <FunctionFile resid="U.Commands"/>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <CustomTab id="SFC.Tab">
              {"".join(grupos)}
              <Label resid="L.Tab"/>
            </CustomTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>
    <Resources>
      <bt:Images>{res("Image", imgs)}</bt:Images>
      <bt:Urls>{res("Url", urls)}</bt:Urls>
      <bt:ShortStrings>{res("String", short)}</bt:ShortStrings>
      <bt:LongStrings>{res("String", long_)}</bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
'''
    for d, largo in ((short, 125), (long_, 250)):
        for k, v in d.items():
            assert len(v) <= largo, k
    for u in imgs.values():
        assert os.path.exists(os.path.join(os.path.dirname(__file__), "..", u[len(BASE) + 1:])), u
    with open(os.path.join(CARPETA, salida), "w", encoding="utf-8", newline="\n") as f:
        f.write(xml)
    print(salida, len(imgs), "imágenes", len(short), "textos")
    for d in (imgs, urls, short, long_):
        d.clear()

DESC_XL = "Herramientas de formato, fórmulas, hojas, revisión de modelos y gráficos para Excel."
escribir("manifest.xml", "6f2b8c4e-5a1d-4e7b-9c3f-2d8e7a1b5c90", "Presentation", "PowerPointApi", "1.5", PAGINA, "commands.html",
         "Herramientas de formato, íconos, slides y revisión para PowerPoint.",
         "Abre la pestaña SFC 365 en la cinta y luego el Panel para iniciar sesión.", grupos)

# ---------------------------------------------------------------- Excel
PAGINA = "excel.html"
def b(id_, label, tip, icono, acc=None): return boton(id_, label, tip, icono, accion_fn(acc or "x_" + id_))
grupos = [
 grupo("Panel", "Panel", "panel", [
   boton("Panel", "Panel", "Abre el panel del SFC Toolbox (colores, números, estilos, fórmulas, hojas y revisión).", "panel", accion_pane(None)),
   boton("PHojas", "Hojas", "Ir a una hoja, renombrarla, moverla, ocultarla o cambiar su color.", "xl_hojas", accion_pane("hojas")),
 ]),
 grupo("Formato", "Formato", "xl_estilos", [
   b("tipo", "Color por tipo", "Azul: datos. Negro: fórmulas. Verde: leen otra hoja. Rojo: leen otro archivo. Con una sola celda seleccionada, toda la hoja.", "xl_tipo"),
   b("titulos", "Ciclar títulos", "Heading 1, 2, 3 y normal.", "xl_titulos"),
   b("estilos", "Ciclar inputs", "Dato, supuesto, vínculo, comentario y normal.", "xl_estilos"),
   menu("Mas", "Más formato", "Estilos, título de sección, bordes y celda de control.", "xl_seccion", [
        ("x_cargar", "Cargar estilos", "Agrega los estilos SFC a este libro.", "xl_cargar"),
        ("x_seccion", "Título de sección", "Fila completa en el color principal. Se alterna.", "xl_seccion"),
        ("x_centrar", "Centrar en selección", "Centra sin combinar celdas. Se alterna.", "xl_titulos"),
        ("x_control", "Celda de control", "Marca en rojo la celda que no cumple la condición elegida en el panel.", "xl_control"),
        ("x_borde_inferior", "Borde inferior", "Línea fina abajo de la selección.", "xl_cuadricula"),
        ("x_borde_todos", "Todos los bordes", "Línea fina en todos los bordes.", "xl_cuadricula"),
        ("x_borde_ninguno", "Quitar bordes", "Quita los bordes de la selección.", "menos"),
        ("x_sinformato", "Quitar formato", "Quita todo el formato de la selección.", "xl_sinformato")]),
 ]),
 grupo("Numeros", "Números", "xl_numero", [
   b("num", "Ciclar formato", "Pasa al siguiente formato de número: miles, decimales, moneda, porcentaje, fechas.", "xl_numero"),
   b("decmenos", "Menos decimales", "Quita un decimal sin cambiar el resto del formato.", "menos"),
   b("decmas", "Más decimales", "Agrega un decimal sin cambiar el resto del formato.", "mas"),
   menu("Escala", "Escala", "Muestra las cifras en miles o millones sin cambiar los valores.", "xl_escala", [
        ("x_escala0", "Unidades", "Muestra el número completo.", "xl_escala"),
        ("x_escala1", "Miles", "Muestra las cifras en miles.", "xl_escala"),
        ("x_escala2", "Millones", "Muestra las cifras en millones.", "xl_escala"),
        ("x_escala3", "Miles de millones", "Muestra las cifras en miles de millones.", "xl_escala")]),
 ]),
 grupo("Formulas", "Fórmulas y textos", "xl_iferror", [
   b("iferror", "IFERROR", "Envuelve las fórmulas de la selección con IFERROR. El valor se elige en el panel, en Datos.", "xl_iferror"),
   b("round", "ROUND", "Redondea las fórmulas de la selección. Los decimales se eligen en el panel, en Datos.", "xl_round"),
   b("refs", "Ciclar $", "Como F4, pero en todas las celdas seleccionadas.", "xl_refs"),
   b("valores", "A valores", "Reemplaza las fórmulas de la selección por sus resultados.", "xl_valores"),
   menu("Textos", "Textos", "Limpia y convierte los textos de la selección.", "xl_txtnum", [
        ("x_txtnum", "Texto a número", "Convierte números guardados como texto, con punto o coma.", "xl_txtnum"),
        ("x_espacios", "Quitar espacios", "Quita los espacios de más.", "xl_espacios"),
        ("x_may", "MAYÚSCULAS", "Pasa los textos a mayúsculas.", "xl_mayus"),
        ("x_min", "minúsculas", "Pasa los textos a minúsculas.", "xl_mayus"),
        ("x_nombre", "Nombre Propio", "Primera letra de cada palabra en mayúscula.", "xl_mayus")]),
 ]),
 grupo("Libro", "Libro", "xl_hojas", [
   b("listo", "Dejar listo", "Quita la cuadrícula y deja cada hoja en A1, para enviar el libro.", "xl_listo"),
   b("encabezado", "Encabezado", "Título, nombre de la hoja y fecha arriba de la hoja.", "xl_encabezado"),
   b("indice", "Índice", "Crea o actualiza la hoja Index con vínculos a cada hoja.", "xl_indice"),
 ]),
 grupo("Revision", "Revisión", "xl_modelo", [
   b("informe", "Revisar libro", "Informe con errores, vínculos externos, fórmulas distintas a sus vecinas y más.", "xl_modelo"),
   menu("Buscar", "Buscar", "Encuentra y selecciona celdas para revisar.", "xl_ref", [
        ("x_b_inc", "Fórmulas distintas", "Fórmulas que no siguen el patrón de sus vecinas.", "xl_inconsist"),
        ("x_b_hard", "Números en fórmulas", "Fórmulas con números escritos a mano.", "xl_hardfx"),
        ("x_b_num", "Números a mano", "Celdas con números escritos, sin fórmula.", "xl_hardval"),
        ("x_b_ref", "#REF!", "Fórmulas y nombres con referencias rotas.", "xl_ref"),
        ("x_b_err", "Errores", "Celdas con error.", "xl_control"),
        ("x_mapa", "Mapa de fórmulas", "Hoja nueva donde cada fórmula distinta tiene un color.", "xl_mapa")]),
   boton("Rastrear", "Rastrear", "De qué celdas depende la celda activa y quién la usa.", "xl_rastrear", accion_pane("revision")),
 ]),
 grupo("Graficos", "Gráficos", "xl_grafico", [
   b("graf", "Dar formato", "Formato de SFC al gráfico seleccionado o a todos los de la hoja.", "xl_grafico"),
   b("grafcolor", "Colores", "Solo cambia los colores de las series.", "xl_grafcolor"),
   b("waterfall", "Waterfall", "Crea un waterfall con dos columnas: etiquetas y valores.", "xl_waterfall"),
   boton("Imagen", "Como imagen", "Copia el gráfico o el rango seleccionado como imagen.", "xl_imagen", accion_pane("graficos")),
 ]),
]
escribir("manifest-excel.xml", "bd225bf5-ce63-47b1-8a09-7d18e7aaf58d", "Workbook", "ExcelApi", "1.9", PAGINA, "excel-comandos.html", DESC_XL,
         "Abre la pestaña SFC 365 en la cinta y luego el Panel para iniciar sesión.", grupos)
