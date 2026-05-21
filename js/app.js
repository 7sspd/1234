/* Conversor Offline - Logica principal
 * Todas las conversiones se realizan en el navegador.
 */
(function () {
    'use strict';

    /* ============== Helpers ============== */
    function $(id) { return document.getElementById(id); }
    function setStatus(el, msg, kind) {
        el.textContent = msg || '';
        el.classList.remove('ok', 'error', 'working');
        if (kind) el.classList.add(kind);
    }
    function fileBaseName(name) {
        return name.replace(/\.[^/.]+$/, '');
    }
    function readAsArrayBuffer(file) {
        return new Promise(function (resolve, reject) {
            var fr = new FileReader();
            fr.onload = function () { resolve(fr.result); };
            fr.onerror = function () { reject(fr.error); };
            fr.readAsArrayBuffer(file);
        });
    }
    function saveBlob(blob, filename) {
        if (window.saveAs) {
            window.saveAs(blob, filename);
        } else {
            var url = URL.createObjectURL(blob);
            var a = document.createElement('a');
            a.href = url; a.download = filename;
            document.body.appendChild(a);
            a.click();
            setTimeout(function () {
                URL.revokeObjectURL(url);
                a.remove();
            }, 100);
        }
    }

    /* ============== Tabs ============== */
    document.querySelectorAll('.tab').forEach(function (tab) {
        tab.addEventListener('click', function () {
            document.querySelectorAll('.tab').forEach(function (t) { t.classList.remove('active'); });
            document.querySelectorAll('.panel').forEach(function (p) { p.classList.remove('active'); });
            tab.classList.add('active');
            $(tab.dataset.tab).classList.add('active');
        });
    });

    /* ============== Dropzones ============== */
    document.querySelectorAll('.dropzone').forEach(function (dz) {
        var inputId = dz.dataset.input;
        var input = $(inputId);
        ['dragenter', 'dragover'].forEach(function (ev) {
            dz.addEventListener(ev, function (e) {
                e.preventDefault();
                dz.classList.add('drag-over');
            });
        });
        ['dragleave', 'drop'].forEach(function (ev) {
            dz.addEventListener(ev, function (e) {
                e.preventDefault();
                dz.classList.remove('drag-over');
            });
        });
        dz.addEventListener('drop', function (e) {
            if (e.dataTransfer.files.length) {
                input.files = e.dataTransfer.files;
                input.dispatchEvent(new Event('change'));
            }
        });
    });

    function bindFileInput(inputId, btnIds, onLoaded) {
        var input = $(inputId);
        input.addEventListener('change', function () {
            var file = input.files[0];
            var dz = input.closest('.dropzone');
            var dzText = dz.querySelector('.dz-text');
            if (file) {
                dz.classList.add('has-file');
                dzText.textContent = file.name + ' (' + Math.round(file.size / 1024) + ' KB)';
                btnIds.forEach(function (id) { $(id).disabled = false; });
                if (onLoaded) onLoaded(file);
            } else {
                dz.classList.remove('has-file');
                dzText.textContent = 'Arrastra un archivo aqui o haz clic para seleccionar';
                btnIds.forEach(function (id) { $(id).disabled = true; });
            }
        });
    }

    /* ============== PDF -> Word ============== */
    bindFileInput('pdfToWordInput', ['btnPdfToWord']);
    $('btnPdfToWord').addEventListener('click', async function () {
        var input = $('pdfToWordInput');
        var status = $('statusPdfToWord');
        var file = input.files[0];
        if (!file) return;
        try {
            setStatus(status, 'Leyendo PDF...', 'working');
            var buffer = await readAsArrayBuffer(file);
            var pdf = await window.pdfjsLib.getDocument({ data: buffer }).promise;

            var paragraphs = [];
            var D = window.docx;
            for (var i = 1; i <= pdf.numPages; i++) {
                setStatus(status, 'Procesando pagina ' + i + ' de ' + pdf.numPages + '...', 'working');
                var page = await pdf.getPage(i);
                var content = await page.getTextContent();
                // Reconstruir lineas a partir de las posiciones Y de los items
                var lines = {};
                content.items.forEach(function (it) {
                    var y = Math.round(it.transform[5]);
                    if (!lines[y]) lines[y] = [];
                    lines[y].push({ x: it.transform[4], str: it.str });
                });
                var sortedYs = Object.keys(lines).map(Number).sort(function (a, b) { return b - a; });
                sortedYs.forEach(function (y) {
                    var parts = lines[y].sort(function (a, b) { return a.x - b.x; });
                    var line = parts.map(function (p) { return p.str; }).join(' ').replace(/\s+/g, ' ').trim();
                    if (line) {
                        paragraphs.push(new D.Paragraph({
                            children: [new D.TextRun(line)]
                        }));
                    } else {
                        paragraphs.push(new D.Paragraph({}));
                    }
                });
                // Salto de pagina entre paginas
                if (i < pdf.numPages) {
                    paragraphs.push(new D.Paragraph({
                        children: [new D.PageBreak()]
                    }));
                }
            }

            setStatus(status, 'Generando documento Word...', 'working');
            var doc = new D.Document({
                sections: [{ properties: {}, children: paragraphs }]
            });
            var blob = await D.Packer.toBlob(doc);
            saveBlob(blob, fileBaseName(file.name) + '.docx');
            setStatus(status, 'Listo. Archivo descargado: ' + fileBaseName(file.name) + '.docx', 'ok');
        } catch (err) {
            console.error(err);
            setStatus(status, 'Error: ' + err.message, 'error');
        }
    });

    /* ============== Word -> PDF ============== */
    bindFileInput('wordToPdfInput', ['btnWordToPdf']);
    $('btnWordToPdf').addEventListener('click', async function () {
        var input = $('wordToPdfInput');
        var status = $('statusWordToPdf');
        var preview = $('previewWordToPdf');
        var file = input.files[0];
        if (!file) return;
        try {
            setStatus(status, 'Convirtiendo .docx a HTML...', 'working');
            var buffer = await readAsArrayBuffer(file);
            var result = await window.mammoth.convertToHtml({ arrayBuffer: buffer });
            var html = result.value;

            // Render temporal para html2canvas (off-screen pero renderizado)
            var holder = document.createElement('div');
            holder.style.cssText = [
                'position:fixed',
                'left:-10000px',
                'top:0',
                'width:794px',          // ~ A4 ancho a 96dpi
                'padding:40px',
                'background:white',
                'color:black',
                'font-family:Arial, sans-serif',
                'font-size:14px',
                'line-height:1.5',
                'box-sizing:border-box'
            ].join(';');
            holder.innerHTML = html;
            document.body.appendChild(holder);

            // Mostrar vista previa pequena
            preview.hidden = false;
            preview.innerHTML = html;

            setStatus(status, 'Renderizando PDF...', 'working');
            var canvas = await window.html2canvas(holder, {
                scale: 2,
                backgroundColor: '#ffffff',
                useCORS: true
            });
            document.body.removeChild(holder);

            var jsPDFCtor = (window.jspdf && window.jspdf.jsPDF) || window.jsPDF;
            var pdf = new jsPDFCtor({ unit: 'pt', format: 'a4' });
            var pageWidth = pdf.internal.pageSize.getWidth();
            var pageHeight = pdf.internal.pageSize.getHeight();
            var imgData = canvas.toDataURL('image/jpeg', 0.92);
            var imgWidth = pageWidth;
            var imgHeight = canvas.height * pageWidth / canvas.width;

            var heightLeft = imgHeight;
            var position = 0;
            pdf.addImage(imgData, 'JPEG', 0, position, imgWidth, imgHeight);
            heightLeft -= pageHeight;
            while (heightLeft > 0) {
                position = heightLeft - imgHeight;
                pdf.addPage();
                pdf.addImage(imgData, 'JPEG', 0, position, imgWidth, imgHeight);
                heightLeft -= pageHeight;
            }
            pdf.save(fileBaseName(file.name) + '.pdf');
            setStatus(status, 'Listo. Archivo descargado: ' + fileBaseName(file.name) + '.pdf', 'ok');
        } catch (err) {
            console.error(err);
            setStatus(status, 'Error: ' + err.message, 'error');
        }
    });

    /* ============== PDF -> Markdown ============== */
    bindFileInput('pdfToMdInput', ['btnPdfToMd']);
    $('btnPdfToMd').addEventListener('click', async function () {
        var input = $('pdfToMdInput');
        var status = $('statusPdfToMd');
        var output = $('outputPdfMd');
        var file = input.files[0];
        if (!file) return;
        try {
            setStatus(status, 'Leyendo PDF...', 'working');
            var buffer = await readAsArrayBuffer(file);
            var pdf = await window.pdfjsLib.getDocument({ data: buffer }).promise;
            var md = '';
            for (var i = 1; i <= pdf.numPages; i++) {
                setStatus(status, 'Procesando pagina ' + i + ' de ' + pdf.numPages + '...', 'working');
                var page = await pdf.getPage(i);
                var content = await page.getTextContent();
                var lines = {};
                var sizes = [];
                content.items.forEach(function (it) {
                    var y = Math.round(it.transform[5]);
                    if (!lines[y]) lines[y] = [];
                    var size = Math.round(it.transform[3]);
                    sizes.push(size);
                    lines[y].push({ x: it.transform[4], str: it.str, size: size });
                });
                // Tamano de fuente "normal" como mediana
                sizes.sort(function (a, b) { return a - b; });
                var medianSize = sizes[Math.floor(sizes.length / 2)] || 12;

                if (i > 1) md += '\n\n---\n\n';
                var sortedYs = Object.keys(lines).map(Number).sort(function (a, b) { return b - a; });
                sortedYs.forEach(function (y) {
                    var parts = lines[y].sort(function (a, b) { return a.x - b.x; });
                    var line = parts.map(function (p) { return p.str; }).join(' ').replace(/\s+/g, ' ').trim();
                    if (!line) { md += '\n'; return; }
                    var maxSize = Math.max.apply(null, parts.map(function (p) { return p.size; }));
                    if (maxSize > medianSize * 1.5) md += '\n# ' + line + '\n';
                    else if (maxSize > medianSize * 1.2) md += '\n## ' + line + '\n';
                    else if (maxSize > medianSize * 1.05) md += '\n### ' + line + '\n';
                    else md += line + '\n';
                });
            }
            output.value = md.trim();
            $('btnDownloadPdfMd').disabled = !output.value;
            setStatus(status, 'Listo. ' + pdf.numPages + ' pagina(s) procesadas.', 'ok');
        } catch (err) {
            console.error(err);
            setStatus(status, 'Error: ' + err.message, 'error');
        }
    });
    $('btnDownloadPdfMd').addEventListener('click', function () {
        var name = fileBaseName($('pdfToMdInput').files[0].name) + '.md';
        var blob = new Blob([$('outputPdfMd').value], { type: 'text/markdown;charset=utf-8' });
        saveBlob(blob, name);
    });

    /* ============== Word -> Markdown ============== */
    bindFileInput('wordToMdInput', ['btnWordToMd']);
    $('btnWordToMd').addEventListener('click', async function () {
        var input = $('wordToMdInput');
        var status = $('statusWordToMd');
        var output = $('outputWordMd');
        var file = input.files[0];
        if (!file) return;
        try {
            setStatus(status, 'Convirtiendo .docx a Markdown...', 'working');
            var buffer = await readAsArrayBuffer(file);
            var result = await window.mammoth.convertToMarkdown({ arrayBuffer: buffer });
            output.value = result.value;
            $('btnDownloadWordMd').disabled = !output.value;
            var msgs = (result.messages || []).filter(function (m) { return m.type === 'warning' || m.type === 'error'; });
            if (msgs.length) {
                setStatus(status, 'Listo, con ' + msgs.length + ' aviso(s). Revisa la consola.', 'ok');
                msgs.forEach(function (m) { console.warn(m); });
            } else {
                setStatus(status, 'Listo. Markdown generado.', 'ok');
            }
        } catch (err) {
            console.error(err);
            setStatus(status, 'Error: ' + err.message, 'error');
        }
    });
    $('btnDownloadWordMd').addEventListener('click', function () {
        var name = fileBaseName($('wordToMdInput').files[0].name) + '.md';
        var blob = new Blob([$('outputWordMd').value], { type: 'text/markdown;charset=utf-8' });
        saveBlob(blob, name);
    });

    /* ============== Excel -> CSV ============== */
    var excelWorkbook = null;
    bindFileInput('excelInput', ['btnExcelToCsv'], async function (file) {
        var status = $('statusExcelToCsv');
        try {
            setStatus(status, 'Leyendo hoja de calculo...', 'working');
            var buffer = await readAsArrayBuffer(file);
            excelWorkbook = window.XLSX.read(buffer, { type: 'array' });
            var sel = $('sheetSelector');
            sel.innerHTML = '';
            excelWorkbook.SheetNames.forEach(function (name) {
                var opt = document.createElement('option');
                opt.value = name; opt.textContent = name;
                sel.appendChild(opt);
            });
            $('sheetSelectorRow').hidden = excelWorkbook.SheetNames.length <= 1;
            setStatus(status, 'Hoja(s) detectada(s): ' + excelWorkbook.SheetNames.length + '. Pulsa "Convertir a CSV".', 'ok');
        } catch (err) {
            console.error(err);
            setStatus(status, 'Error: ' + err.message, 'error');
        }
    });

    $('btnExcelToCsv').addEventListener('click', function () {
        var status = $('statusExcelToCsv');
        var output = $('outputCsv');
        if (!excelWorkbook) return;
        try {
            var sheetName = $('sheetSelector').value || excelWorkbook.SheetNames[0];
            var ws = excelWorkbook.Sheets[sheetName];
            var csv = window.XLSX.utils.sheet_to_csv(ws, { FS: ',' });
            output.value = csv;
            $('btnDownloadCsv').disabled = !csv;
            setStatus(status, 'Listo. Hoja "' + sheetName + '" convertida.', 'ok');
        } catch (err) {
            console.error(err);
            setStatus(status, 'Error: ' + err.message, 'error');
        }
    });
    $('btnDownloadCsv').addEventListener('click', function () {
        var base = fileBaseName($('excelInput').files[0].name);
        var sheetName = $('sheetSelector').value || 'sheet';
        var name = base + '_' + sheetName.replace(/[^A-Za-z0-9_-]+/g, '_') + '.csv';
        // BOM para que Excel detecte UTF-8 correctamente
        var blob = new Blob(['\ufeff' + $('outputCsv').value], { type: 'text/csv;charset=utf-8' });
        saveBlob(blob, name);
    });
})();
