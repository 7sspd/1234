#!/usr/bin/env bash
# Descarga las librerias JavaScript necesarias para el modo 100% offline.
# Tras ejecutar este script, la pagina funciona sin conexion a internet.

set -e

LIBS_DIR="$(dirname "$0")/libs"
mkdir -p "$LIBS_DIR"

download() {
    local url="$1"
    local out="$2"
    echo "==> $out"
    if command -v curl >/dev/null 2>&1; then
        curl -fsSL "$url" -o "$LIBS_DIR/$out"
    elif command -v wget >/dev/null 2>&1; then
        wget -q "$url" -O "$LIBS_DIR/$out"
    else
        echo "Error: instala curl o wget para descargar las librerias." >&2
        exit 1
    fi
}

# pdf.js (Mozilla) - leer PDFs
download "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.0.379/pdf.min.js"        "pdf.min.js"
download "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.0.379/pdf.worker.min.js" "pdf.worker.min.js"

# mammoth - .docx -> HTML / Markdown
download "https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.7.0/mammoth.browser.min.js" "mammoth.browser.min.js"

# docx - generar .docx
download "https://unpkg.com/docx@8.5.0/build/index.umd.min.js" "docx.umd.min.js"

# jsPDF + html2canvas - generar PDFs
download "https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"     "jspdf.umd.min.js"
download "https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js" "html2canvas.min.js"

# SheetJS - leer Excel
download "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js" "xlsx.full.min.js"

# FileSaver - descargar blobs
download "https://cdnjs.cloudflare.com/ajax/libs/FileSaver.js/2.0.5/FileSaver.min.js" "FileSaver.min.js"

echo ""
echo "Listo. Las librerias estan en: $LIBS_DIR"
echo "Ya puedes abrir index.html sin conexion a internet."
