# vba-xml-zip

Proyecto en VBA que crea archivos XML y los comprime an ZIP.

**Versión:** 2.1.0
**Autor:** Jaciel Jorge Hervis Gil
**Licencia:** Propietaria, todos los derechos reservados

## Qué Hace 

- Genera archivos XML a partir de los datos de las hojas del libro de Excel
- Comprime los archivos generados a un ZIP listo para importar
- Crea un ejecutable que, mediante WinRAR, añade un comentario a los ZIP
- Crea copias de seguridad del libro y de los modelos (estos últimos en archivos TXT)
- Al abrir el libro, crea automáticamente las carpetas donde se guardan los XML, ZIP y TXT
- Incluye un formulario que se abre al iniciar el libro y permite seleccionar el archivo de origen
- Recorre las hojas del archivo de origen y copia su información al libro de destino, que genera los XML
- Carga los datos de la hoja de portada del libro en el formulario
- Ya no es necesario trabajar directamente en las hojas de cálculo

## Ejemplo de automatización

Antes, los datos se introducian manualmente en la aplicación de destino. Con este proyecto solo hay que importar el archivo ZIP generado, lo que **ahorra mucho tiempo** (de 45 a 50 min) y reduce los errores de digitación.

## Alcance y limitaciones

Este proyecto **no es una herramienta genérica**. Fue diseñado para un caso concreto:

- Solo funciona con el libro de Excel y los modelos (hojas) para los que fue creado. Si cambias la estructura de las hojas, el código dejara de funcionar.
- Genera un tipo específico de XML, el que requiere la aplicación de destino donde se importa el archivo ZIP.
- Se publica como **ejemplo de referencia**, no como solución lista para usar

## Requisitos

- Microsoft Excel 2016 o posterior
- Microsoft XML v6.0
- Microsoft Excel 16.0 Object Library
- Habilitar Macros
- WinRAR instalado (lo usa el ejecutable que comenta los ZIP)
- Libro de Excel con los modelos Originales(no incluido en este repositorio).

## Estructura del Proyecto

| Módulo  |  Descripción |
|-----|-------|
| `ThisWorkbook.cls` | Crea las carpetas de salida (XML, ZIP y TXT |
| `GenerarXml.bas` | Crea archivos XML  |
| `ComprimirArchivo.bas` | Comprime archivos a ZIP |
| `CrearEjecutable.bas` | Crea el archivo ejecutable que añade el comentario al archivo ZIP con WinRAR |
| `DatosConfigMesAnterior.bas` | Copias de seguridad de los modelos (TXT) y del libro |
| `uf_panel_control.frm` / `.frx`| Formulario de carga del archivo de origen |
| `mcCreaPieDeFolmulario.cls` | Módulo de clase para crear un pie de folmulario, para más estilo |

## Instalación

1. Descarga los archivos `.bas` de este repositorio.
2. Abre el editor de VBA (Alt+F11).
3. Importa los archivos `.bas` con **Archivo - Importar archivo** y selecciona cada módulo.
4. Copia y pega el contenido de `ThisWorkbook.cls` dentro de **ThisWorkbook**
4. Activa las referencias necesarias en **Herramientas - Referencias**

## Uso

1. Abre el libro de Excel, las carpetas de salida se crean automáticamente.
2. Competa los datos en las hojas del libro.
3. Preciona el botón  con nombre Generar XML y después el de Comprimir Archivo para que se genere el XML, se comprima y se le agregue el comentario.
4. Importa el ZIP en la aplicación destino.

## Historial de versiones

- **2.1.0**; nuevo módulo de clase para crear un pie de folmulario para dar más estilo
- **2.0.0**; nuevo formulario de carga; importa los datos desde el archivo de origen y ya no se editan las hojas directamente
- **1.0.0**; versión inicial

## Licencia

Copyright (c) 2026 Jaciel Jorge Hervis Gil. Todos los derechos reservados.

Este código es propietario. No se permite usar, copiar, modificar ni distribuir este software, total o parcialmente, sin autorización previa y por escrito del titular de los derechos.

 
