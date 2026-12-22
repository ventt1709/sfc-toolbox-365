# Uso: python manifiesto.py <url_base_https> <salida.xml>
import sys
from xml.sax.saxutils import escape
BASE = sys.argv[1].rstrip("/"); OUT = sys.argv[2]
VERSION = "0.2.0.0"
ID = "6f2b8c4e-5a1d-4e7b-9c3f-2d8e7a1b5c90"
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
    urls[k] = f"{BASE}/taskpane.html" + (f"?tab={tab}" if tab else "")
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
urls["U.Commands"] = f"{BASE}/commands.html"
urls["U.Ayuda"] = f"{BASE}/ayuda.html"
urls["U.Pane.base"] = f"{BASE}/taskpane.html"
short["L.Tab"] = "SFC 365"
short["L.GSTitle"] = "SFC Toolbox 365 está listo"
long_["T.GSDesc"] = "Abre la pestaña SFC 365 en la cinta y luego el Panel para iniciar sesión."
imgs["I.logo.16"] = f"{BASE}/assets/logo-16.png"; imgs["I.logo.32"] = f"{BASE}/assets/logo-32.png"; imgs["I.logo.80"] = f"{BASE}/assets/logo-80.png"

def res(tag, d, attr="DefaultValue"):
    return "".join(f'<bt:{tag} id="{k}" {attr}="{escape(v, {chr(34): "&quot;"})}"/>' for k, v in d.items())

xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0" xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="TaskPaneApp">
  <Id>{ID}</Id>
  <Version>{VERSION}</Version>
  <ProviderName>SFC</ProviderName>
  <DefaultLocale>es-ES</DefaultLocale>
  <DisplayName DefaultValue="SFC Toolbox 365"/>
  <Description DefaultValue="Herramientas de formato, íconos, slides y revisión para PowerPoint."/>
  <IconUrl DefaultValue="{BASE}/assets/logo-32.png"/>
  <HighResolutionIconUrl DefaultValue="{BASE}/assets/logo-64.png"/>
  <SupportUrl DefaultValue="{BASE}/ayuda.html"/>
  <AppDomains>
    <AppDomain>https://rlzwrvdxcdxclveiqaaj.supabase.co</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Presentation"/>
  </Hosts>
  <Requirements>
    <Sets DefaultMinVersion="1.1">
      <Set Name="PowerPointApi" MinVersion="1.5"/>
    </Sets>
  </Requirements>
  <DefaultSettings>
    <SourceLocation DefaultValue="{BASE}/taskpane.html"/>
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Presentation">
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
open(OUT, "w", encoding="utf-8").write(xml)
for k, v in short.items():
    assert len(v) <= 125, k
for k, v in long_.items():
    assert len(v) <= 250, k
print("ok", len(imgs), "imgs", len(short), "labels")
