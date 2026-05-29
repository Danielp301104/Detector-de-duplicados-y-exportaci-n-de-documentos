function showLoading(text, subText = '') {
    loadingText.textContent = text;
    if (loadingSubText) {
        loadingSubText.textContent = subText;
        loadingSubText.style.display = subText ? 'block' : 'none';
    }
    loadingOverlay.style.display = 'flex';
    const uploadStatus = document.getElementById('uploadStatus');
    const uploadStatusText = document.getElementById('uploadStatusText');
    if (uploadStatus && uploadStatusText) {
        uploadStatus.style.display = 'block';
        uploadStatusText.textContent = text + (subText ? ' — ' + subText : '');
    }
}

function hideLoading() {
    loadingOverlay.style.display = 'none';
    if (loadingSubText) {
        loadingSubText.textContent = '';
        loadingSubText.style.display = 'none';
    }
    const uploadStatus = document.getElementById('uploadStatus');
    if (uploadStatus) uploadStatus.style.display = 'none';
}

function formatBytes(bytes) {
    if (!bytes) return '0 B';
    const sizes = ['B','KB','MB','GB','TB'];
    const i = Math.min(Math.floor(Math.log(bytes) / Math.log(1024)), sizes.length - 1);
    return (bytes / Math.pow(1024, i)).toFixed(i === 0 ? 0 : 2) + ' ' + sizes[i];
}

function updateUploadProgress({ percent = 0, fileName = '', fileSize = 0, statusText = '' } = {}) {
    const uploadStatus = document.getElementById('uploadStatus');
    const uploadBar = document.getElementById('uploadProgressBar');
    const uploadFileName = document.getElementById('uploadFileName');
    const uploadFileSize = document.getElementById('uploadFileSize');
    const uploadStatusText = document.getElementById('uploadStatusText');
    if (!uploadStatus || !uploadBar || !uploadStatusText) return;
    if (fileName) uploadFileName.textContent = fileName;
    if (fileSize) uploadFileSize.textContent = formatBytes(fileSize);
    uploadBar.style.width = Math.max(0, Math.min(100, Math.round(percent))) + '%';
    uploadStatusText.textContent = statusText || `${Math.round(percent)}%`;
    uploadStatus.style.display = 'block';
}

function clearUploadProgress() {
    const uploadStatus = document.getElementById('uploadStatus');
    const uploadBar = document.getElementById('uploadProgressBar');
    const uploadFileName = document.getElementById('uploadFileName');
    const uploadFileSize = document.getElementById('uploadFileSize');
    const uploadStatusText = document.getElementById('uploadStatusText');
    if (uploadBar) uploadBar.style.width = '0%';
    if (uploadFileName) uploadFileName.textContent = '';
    if (uploadFileSize) uploadFileSize.textContent = '';
    if (uploadStatusText) uploadStatusText.textContent = '';
    if (uploadStatus) uploadStatus.style.display = 'none';
}

function countWords(str) {
    return str.trim().split(/\s+/).filter(w => w.length > 0).length;
}

function escapeXml(unsafe) {
    return unsafe.replace(/[<>&'\"]/g, function (c) {
        switch (c) {
            case '<': return '&lt;';
            case '>': return '&gt;';
            case '&': return '&amp;';
            case '\'': return '&apos;';
            case '"': return '&quot;';
            default: return c;
        }
    });
}

function normalizeText(str) {
    return str.toLowerCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/[.,\/#!$%\^&\*;:{}=\-_`~()?"'¡¿]/g, '')
        .replace(/\s+/g, ' ')
        .trim();
}

function showFallbackContent(rawContent) {
    documentViewer.innerText = rawContent;
    if (typeof showAppWorkspace === 'function') showAppWorkspace();
    emptyState.style.display = 'none';
    workspaceGrid.style.display = 'flex';
    hideLoading();
}

function finalizeAnalysis(name, fileSize) {
    paragraphs.forEach(p => { p.originalText = p.text; });
    isTranslatedVersion = false;
    updateUploadProgress({ percent: 90, fileName: name, fileSize, statusText: 'Analizando...' });
    
    // Support multi-doc callback
    if (typeof window.__onAddDocComplete === 'function') {
        clearUploadProgress();
        window.__onAddDocComplete();
        return;
    }
    
    analyzeAndRender();
    clearUploadProgress();
    if (fileInput) fileInput.value = '';
}

function setReaderProgress(reader, name, fileSize, label) {
    reader.onprogress = function(e) {
        if (e.lengthComputable) updateUploadProgress({ percent: Math.min((e.loaded / e.total) * 75, 75), fileName: name, fileSize, statusText: label });
        else updateUploadProgress({ percent: 15, fileName: name, fileSize, statusText: 'Leyendo...' });
    };
}

function handleFile(file) {
    const name = file.name;
    const extension = name.substring(name.lastIndexOf('.')).toLowerCase();

    currentFileName = name;
    currentFileBytes = file.size;
    activeFileName.textContent = name;
    if (typeof setSidebarFileName === 'function') setSidebarFileName(name); else if (sidebarFileName) sidebarFileName.textContent = name;

    const reader = new FileReader();
    showLoading('Leyendo archivo...');
    try { updateUploadProgress({ percent: 0, fileName: name, fileSize: file.size, statusText: 'Archivo recibido — iniciando lectura' }); } catch (e) {}

    reader.onerror = function () {
        alert('Error al leer el archivo: ' + (reader.error ? reader.error.message : 'Error desconocido'));
        hideLoading();
        clearUploadProgress();
    };

    if (extension === '.docx' || extension === '.odt') {
        const isDocx = extension === '.docx';
        reader.onload = async function(e) {
            try {
                const arrayBuffer = e.target.result;
                originalFileBuffer = arrayBuffer.slice(0);
                originalFileType = isDocx ? 'docx' : 'odt';
                originalDocxXmlDoc = null;
                originalOdtXmlDoc = null;
                showLoading(isDocx ? 'Procesando documento Word...' : 'Descomprimiendo archivo ODT...');

                const zip = await JSZip.loadAsync(arrayBuffer);
                const xmlFile = isDocx ? zip.file('word/document.xml') : zip.file('content.xml');
                if (!xmlFile) throw new Error(isDocx ? 'No se encontró word/document.xml' : 'El archivo ODT no contiene content.xml válido.');

                const xmlText = await xmlFile.async('text');
                const parser = new DOMParser();
                const xmlDoc = parser.parseFromString(xmlText, 'application/xml');
                if (isDocx) originalDocxXmlDoc = xmlDoc;
                else originalOdtXmlDoc = xmlDoc;

                if (isDocx) {
                    const relsFile = zip.file('word/_rels/document.xml.rels');
                    const relsMap = {};
                    if (relsFile) {
                        const relsXml = await relsFile.async('text');
                        const relsDoc = parser.parseFromString(relsXml, 'application/xml');
                        Array.from(relsDoc.getElementsByTagName('Relationship')).forEach(rel => {
                            const rId = rel.getAttribute('Id') || rel.getAttribute('id');
                            const target = rel.getAttribute('Target');
                            if (rId && target) relsMap[rId] = target;
                        });
                    }
                    paragraphs = await extractParagraphsFromDocx(xmlDoc, zip, relsMap);
                } else {
                    paragraphs = await extractParagraphsFromOdt(xmlDoc, zip);
                }

                if (!paragraphs || paragraphs.length === 0) {
                    try {
                        showFallbackContent('No se extrajeron párrafos. Mostrando XML bruto:\n\n' + new XMLSerializer().serializeToString(xmlDoc));
                    } catch (e) { showFallbackContent('No se extrajeron párrafos.'); }
                    return;
                }
                finalizeAnalysis(name, file.size);
            } catch (err) {
                alert('Error al leer el archivo ' + (isDocx ? 'Word' : 'ODT') + ': ' + err.message);
                hideLoading();
            }
        };
        setReaderProgress(reader, name, file.size, isDocx ? 'Leyendo archivo' : 'Descomprimiendo ODT');
        reader.readAsArrayBuffer(file);
    } else if (extension === '.pdf') {
        reader.onload = async function(e) {
            try {
                const arrayBuffer = e.target.result;
                originalFileBuffer = arrayBuffer.slice(0);
                originalFileType = 'pdf';
                originalDocxXmlDoc = null;
                originalOdtXmlDoc = null;
                showLoading('Extrayendo texto del PDF...');

                const pdf = await pdfjsLib.getDocument({ data: arrayBuffer.slice(0) }).promise;
                const totalPages = pdf.numPages;
                let fullText = '';

                for (let i = 1; i <= totalPages; i++) {
                    const page = await pdf.getPage(i);
                    const content = await page.getTextContent();
                    const pageText = content.items.map(item => item.str).join(' ');
                    fullText += pageText + '\n\n';
                    updateUploadProgress({ percent: Math.round((i / totalPages) * 75), fileName: name, fileSize: file.size, statusText: `Página ${i} de ${totalPages}` });
                }

                paragraphs = fullText.split(/\r?\n\r?\n+/)
                    .map(p => ({ text: p.trim(), type: 'paragraph' }))
                    .filter(p => p.text.length > 0);

                if (!paragraphs || paragraphs.length === 0) {
                    showFallbackContent('No se extrajeron párrafos del PDF. Mostrando contenido bruto:\n\n' + fullText);
                    return;
                }
                finalizeAnalysis(name, file.size);
            } catch (err) {
                alert('Error al leer el archivo PDF: ' + err.message);
                hideLoading();
            }
        };
        setReaderProgress(reader, name, file.size, 'Leyendo PDF');
        reader.readAsArrayBuffer(file);
    } else if (extension === '.txt') {
        reader.onload = function(e) {
            try {
                const text = e.target.result;
                originalFileBuffer = null;
                originalFileType = 'txt';
                originalDocxXmlDoc = null;
                originalOdtXmlDoc = null;
                const separator = txtSeparatorSelect.value === 'double' ? /\r?\n\r?\n+/ : /\r?\n/;

                paragraphs = text.split(separator)
                    .map(p => ({ text: p.trim(), type: 'paragraph' }))
                    .filter(p => p.text.length > 0);

                if (!paragraphs || paragraphs.length === 0) {
                    showFallbackContent('No se extrajeron párrafos del TXT. Mostrando contenido bruto:\n\n' + text);
                    return;
                }
                finalizeAnalysis(name, file.size);
            } catch (err) {
                alert('Error al leer el archivo de texto: ' + err.message);
                hideLoading();
            }
        };
        setReaderProgress(reader, name, file.size, 'Leyendo texto');
        reader.readAsText(file, 'UTF-8');
    } else {
        alert('Formato de archivo no soportado. Por favor sube un archivo .docx, .odt o .txt.');
        hideLoading();
    }
}

function getMimeTypeFromPath(filename) {
    const ext = filename.toLowerCase().split('.').pop();
    switch (ext) {
        case 'png': return 'image/png';
        case 'jpg': case 'jpeg': return 'image/jpeg';
        case 'gif': return 'image/gif';
        case 'svg': return 'image/svg+xml';
        default: return 'application/octet-stream';
    }
}

async function extractParagraphsFromOdt(xmlDoc, zip) {
    const extracted = [];
    const skipNodes = new Set();
    const officeText = xmlDoc.getElementsByTagNameNS('urn:oasis:names:tc:opendocument:xmlns:office:1.0', 'text')[0]
        || xmlDoc.getElementsByTagName('office:text')[0];
    if (!officeText) return [];

    function isCaption(node) {
        const sn = (node.getAttribute('text:style-name') || node.getAttribute('style:name') || '').toLowerCase();
        const c = (node.textContent || '').trim().toLowerCase();
        return sn.includes('caption') || sn.includes('leyenda') || c.startsWith('leyenda') || c.startsWith('figura') || c.startsWith('cuadro');
    }
    function textOf(n) { return (n.textContent || '').trim(); }
    function findImage(f) { return Array.from(f.getElementsByTagName('*')).find(c => c.localName === 'image'); }

    function parseTable(tn) {
        return Array.from(tn.getElementsByTagNameNS('urn:oasis:names:tc:opendocument:xmlns:table:1.0', 'table-row')).map(rn =>
            Array.from(rn.getElementsByTagNameNS('urn:oasis:names:tc:opendocument:xmlns:table:1.0', 'table-cell')).map(cn =>
                Array.from(cn.getElementsByTagNameNS('urn:oasis:names:tc:opendocument:xmlns:text:1.0', 'p')).map(p => p.textContent.trim()).filter(Boolean).join(' ')
            )
        );
    }

    async function parseImage(fn) {
        const im = findImage(fn);
        if (!im) return null;
        const href = (im.getAttribute('xlink:href') || im.getAttribute('href') || '').replace(/^\.\/?/, '');
        const entry = zip && zip.file(href);
        let src = '';
        if (entry) src = `data:${getMimeTypeFromPath(href)};base64,${await entry.async('base64')}`;
        let cap = textOf(Array.from(fn.getElementsByTagName('*')).find(c => c.localName === 'caption') || {});
        if (!cap) {
            let ns = fn.nextSibling;
            while (ns && ns.nodeType !== 1) ns = ns.nextSibling;
            if (ns && isCaption(ns)) { cap = textOf(ns); skipNodes.add(ns); }
        }
        return { text: cap, type: 'image', src, caption: cap, node: fn };
    }

    async function traverse(node) {
        if (node.nodeType !== 1 || skipNodes.has(node)) return;
        const ln = node.localName, ns = node.namespaceURI || '';
        if ((ln === 'p' || ln === 'h') && (ns.includes('opendocument:xmlns:text') || node.tagName.startsWith('text:'))) {
            extracted.push({ text: textOf(node), type: ln === 'h' ? 'heading' : 'paragraph', node });
            return;
        }
        if (ln === 'frame' && ns.includes('draw')) {
            const r = await parseImage(node);
            if (r) extracted.push(r);
            return;
        }
        if ((ln === 'table' || node.tagName.endsWith(':table')) && ns.includes('table')) {
            const td = parseTable(node);
            extracted.push({ text: td.map(r => r.join(' | ')).join('\n'), type: 'table', tableData: td, node });
            return;
        }
        for (let i = 0; i < node.childNodes.length; i++) await traverse(node.childNodes[i]);
    }

    await traverse(officeText);
    return extracted;
}

async function extractParagraphsFromDocx(xmlDoc, zip, relsMap = {}) {
    const body = xmlDoc.getElementsByTagName('w:body')[0] || xmlDoc.getElementsByTagName('body')[0];
    if (!body) return [];
    const paras = [];

    function pText(n) { return Array.from(n.getElementsByTagName('w:t')).map(t => t.textContent || '').join(''); }
    function isHeading(n) { return (n.getElementsByTagName('w:pStyle')[0]?.getAttribute('w:val') || '').toLowerCase().includes('heading'); }

    async function getImages(pn) {
        const res = [];
        for (const dw of Array.from(pn.getElementsByTagName('w:drawing'))) {
            for (const blip of Array.from(dw.getElementsByTagName('*')).filter(n => n.localName === 'blip')) {
                const rId = blip.getAttribute('r:embed') || blip.getAttribute('embed');
                if (!rId) continue;
                const target = relsMap[rId];
                if (!target) continue;
                const path = target.replace(/^\.\/?/, 'word/').replace(/^word\/word\//, 'word/');
                const entry = zip.file(path);
                let src = '';
                if (entry) src = `data:${getMimeTypeFromPath(path)};base64,${await entry.async('base64')}`;
                const dpr = Array.from(dw.getElementsByTagName('*')).find(n => n.localName === 'docPr');
                res.push({ src, alt: dpr?.getAttribute('descr') || dpr?.getAttribute('title') || '' });
            }
        }
        return res;
    }

    function tblData(tn) {
        return Array.from(tn.getElementsByTagName('w:tr')).map(rown =>
            Array.from(rown.getElementsByTagName('w:tc')).map(cn =>
                Array.from(cn.getElementsByTagName('w:t')).map(t => t.textContent || '').join(' ').trim()
            )
        );
    }

    async function traverse(node) {
        if (node.nodeType !== 1) return;
        if (node.localName === 'tbl') {
            const td = tblData(node);
            paras.push({ text: td.map(r => r.join(' | ')).join('\n'), type: 'table', tableData: td, node });
            return;
        }
        if (node.localName === 'p') {
            const imgs = await getImages(node);
            const txt = pText(node).trim();
            paras.push({ text: txt || imgs.map(i => i.alt).filter(Boolean).join(' '), type: isHeading(node) ? 'heading' : 'paragraph', node, images: imgs });
            return;
        }
        for (let i = 0; i < node.childNodes.length; i++) await traverse(node.childNodes[i]);
    }

    await traverse(body);
    return paras;
}

function wordSetSimilarity(textA, textB) {
    const wordsA = normalizeText(textA).split(/\s+/).filter(w => w.length > 0);
    const wordsB = normalizeText(textB).split(/\s+/).filter(w => w.length > 0);
    if (wordsA.length === 0 && wordsB.length === 0) return 1;
    if (wordsA.length === 0 || wordsB.length === 0) return 0;
    const setA = new Set(wordsA);
    const setB = new Set(wordsB);
    let intersection = 0;
    for (const word of setA) { if (setB.has(word)) intersection++; }
    const union = new Set([...setA, ...setB]).size;
    return intersection / union;
}

function removeParagraphAtIndex(idx) {
    paragraphs.splice(idx, 1);
}
