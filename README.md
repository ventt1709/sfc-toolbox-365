# SFC Toolbox 365

Complementos web de Office para PowerPoint y Excel, en Windows, Mac y la web, con las herramientas del SFC Toolbox.

- Sitio: https://ventt1709.github.io/sfc-toolbox-365/
- PowerPoint: [manifest.xml](manifest.xml). Excel: [manifest-excel.xml](manifest-excel.xml). Son dos porque cada aplicación exige sus propias funciones de Office.
- Instalar en un Mac: [mac.html](https://ventt1709.github.io/sfc-toolbox-365/mac.html).
- Requiere una cuenta del SFC Toolbox. La paleta, los íconos y las slides de cada empresa se descargan de su biblioteca privada después de iniciar sesión; este repositorio no contiene material de ninguna empresa.
- La clave de Supabase incluida es la pública (publishable); el acceso a los datos está protegido por reglas de seguridad (RLS).

## Código

| Archivo | Qué hace |
|---|---|
| `js/base.js` | Común: avisos, licencia, paleta, archivos. Cada app define `SFC.APP` y `SFC.motor`. |
| `js/auth.js`, `js/panel.js` | Cuenta, y lo común del panel lateral. |
| `js/core.js`, `js/acciones.js`, `js/taskpane.js` | PowerPoint. |
| `js/xl-formulas.js` | Lectura de fórmulas y formatos como texto, sin Office. |
| `js/xl.js`, `js/xl-revision.js`, `js/xl-acciones.js`, `js/xl-panel.js` | Excel. |
| `js/commands.js` | Botones de la cinta, para las dos. |

`python herramientas/manifiesto.py https://ventt1709.github.io/sfc-toolbox-365 .` rearma los manifiestos y `node --test herramientas/pruebas.js` corre las pruebas. Lo que está en `main` se publica en GitHub Pages.
