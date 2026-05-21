# Conversor Offline de Documentos

Pagina web estatica que convierte documentos directamente en el navegador, sin enviar
ningun archivo a servidores externos.

## Conversiones soportadas

| Origen | Destino | Notas |
|---|---|---|
| PDF | Word (.docx) | Se extrae el texto y se reconstruyen parrafos. Imagenes y formato complejo no se preservan. |
| Word (.docx) | PDF | Render fiel del documento (texto + estilos basicos). |
| PDF | Markdown | Detecta encabezados por tamano de fuente. |
| Word (.docx) | Markdown | Conserva encabezados, listas, negritas, cursivas, tablas, etc. |
| Excel (.xlsx, .xls, .ods) | CSV | Si hay varias hojas, podras elegir cual exportar. UTF-8 con BOM para Excel. |

## Como usarlo

### Opcion A: con conexion (mas rapido)

Solo abre `index.html` en tu navegador. Las librerias se cargan desde CDN la primera
vez y quedan cacheadas para uso posterior.

> Nota: algunos navegadores bloquean los Web Workers cuando abres archivos con
> `file://`. Si la conversion de PDF falla, sirve la carpeta con un servidor HTTP
> ligero:
>
> ```bash
> # Python 3
> python -m http.server 8000
> # luego abre http://localhost:8000
> ```

### Opcion B: 100% offline (sin internet)

Ejecuta una sola vez el script de descarga:

```bash
bash download-libs.sh
```

Esto baja todas las librerias a la carpeta `libs/`. A partir de ese momento la
pagina funciona sin ninguna conexion a internet (la propia pagina detecta que
existen los archivos locales y los usa con prioridad sobre el CDN).

## Estructura

```
.
|- index.html              Punto de entrada
|- css/styles.css          Estilos
|- js/app.js               Logica de las conversiones
|- libs/                   Librerias locales (modo 100% offline)
|- download-libs.sh        Descarga las librerias para uso offline
```

## Privacidad

Todas las conversiones se realizan en tu navegador usando JavaScript del lado del
cliente. Ningun archivo se sube a servidores: se procesa en memoria y se descarga
el resultado directamente.

## Librerias usadas

- [PDF.js](https://mozilla.github.io/pdf.js/) - lectura de PDFs.
- [mammoth.js](https://github.com/mwilliamson/mammoth.js) - .docx a HTML / Markdown.
- [docx](https://docx.js.org/) - generar archivos .docx.
- [jsPDF](https://github.com/parallax/jsPDF) + [html2canvas](https://html2canvas.hertzen.com/) - generar PDFs.
- [SheetJS (xlsx)](https://sheetjs.com/) - hojas de calculo.
- [FileSaver.js](https://github.com/eligrey/FileSaver.js) - descargar blobs.

## Limitaciones conocidas

- **PDF a Word**: solo se extrae texto. Imagenes, tablas complejas, columnas y
  formato avanzado no se conservan.
- **Word a PDF**: el PDF generado contiene una imagen por pagina (renderizada con
  html2canvas). El texto no es seleccionable como en un PDF nativo.
- **PDFs escaneados**: si el PDF no contiene texto (es una imagen), no es posible
  extraer texto sin OCR. Esta pagina no incluye OCR.
