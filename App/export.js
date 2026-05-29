// Export handlers for DupliCheck

exportMdBtn?.addEventListener('click', exportMarkdown);

function exportMarkdown() {
    if (paragraphs.length === 0) return;
    
    let md = '';
    let prevType = null;
    
    paragraphs.forEach((p, idx) => {
        // Add source doc label in multi-doc mode
        if (p.sourceFileName && (idx === 0 || p.sourceFileName !== paragraphs[idx - 1]?.sourceFileName)) {
            md += `\n<!-- Documento: ${p.sourceFileName} -->\n\n`;
        }
        
        if (p.type === 'heading') {
            // Use # headings for heading type
            md += `## ${p.text}\n\n`;
        } else if (p.type === 'table') {
            // Convert table data to markdown table
            if (p.tableData && p.tableData.length > 0) {
                const rows = p.tableData;
                rows.forEach((row, rIdx) => {
                    md += '| ' + row.join(' | ') + ' |\n';
                    if (rIdx === 0) {
                        md += '| ' + row.map(() => '---').join(' | ') + ' |\n';
                    }
                });
                md += '\n';
            } else {
                md += `${p.text}\n\n`;
            }
        } else if (p.type === 'image') {
            const cap = p.caption || p.text || 'Imagen';
            if (p.src) {
                md += `![${cap}](${p.src})\n\n`;
            } else {
                md += `*${cap}*\n\n`;
            }
        } else {
            // Regular paragraph
            md += `${p.text}\n\n`;
        }
        
        prevType = p.type;
    });
    
    const blob = new Blob([md.trim()], { type: 'text/markdown;charset=utf-8' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = `${currentFileName.replace(/\.[^/.]+$/, '')}_limpio.md`;
    link.click();
}

exportReportBtn?.addEventListener('click', () => {
    if (duplicateGroups.length === 0) return;

    let report = `REPORTE DE DUPLICIDAD - DupliCheck\n`;
    report += `Archivo: ${currentFileName}\n`;
    report += `Párrafos Totales: ${paragraphs.length}\n`;
    report += `Grupos Duplicados: ${duplicateGroups.length}\n`;
    report += `Fecha de Análisis: ${new Date().toLocaleString()}\n`;
    report += `==============================================\n\n`;

    duplicateGroups.forEach((group, idx) => {
        report += `GRUPO DUPLICADO #${idx + 1}\n`;
        report += `Repeticiones: ${group.count} veces\n`;
        report += `Tamaño: ${group.wordCount} palabras\n`;
        report += `Ocurrencias en párrafos: ${group.indices.map(i => i + 1).join(', ')}\n`;
        report += `Texto:\n"${group.text}"\n`;
        report += `----------------------------------------------\n\n`;
    });

    const blob = new Blob([report], { type: 'text/plain;charset=utf-8' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = `reporte_duplicados_${currentFileName.replace(/\.[^/.]+$/, '')}.txt`;
    link.click();
});

exportTxtBtn?.addEventListener('click', () => {
    if (paragraphs.length === 0) return;

    const cleanedText = paragraphs.map(p => p.text).join('\n\n');
    const blob = new Blob([cleanedText], { type: 'text/plain;charset=utf-8' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = `${currentFileName.replace(/\.[^/.]+$/, '')}_limpio.txt`;
    link.click();
});

function replaceDocxParagraphText(paragraph) {
    const pNode = paragraph.node;
    if (!pNode) return;

    const textNodes = Array.from(pNode.getElementsByTagName('w:t'));
    if (textNodes.length > 0) {
        textNodes[0].textContent = paragraph.text;
        for (let i = 1; i < textNodes.length; i++) {
            textNodes[i].textContent = '';
        }
        return;
    }

    const firstRun = pNode.getElementsByTagName('w:r')[0];
    if (firstRun) {
        const tNode = pNode.ownerDocument.createElementNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'w:t');
        tNode.textContent = paragraph.text;
        firstRun.appendChild(tNode);
    }
}

function updateDocxXmlFromParagraphs(xmlDoc, paragraphs) {
    const keptNodes = new Set(paragraphs.filter(p => p.node).map(p => p.node));
    const allParagraphs = Array.from(xmlDoc.getElementsByTagName('w:p'));
    allParagraphs.forEach(node => {
        if (!keptNodes.has(node) && node.parentNode) {
            node.parentNode.removeChild(node);
        }
    });
    paragraphs.forEach(replaceDocxParagraphText);
}

function replaceOdtParagraphText(paragraph) {
    const node = paragraph.node;
    if (!node) return;

    if (paragraph.type === 'table') {
        return;
    }

    if (paragraph.type === 'image') {
        const captionNode = Array.from(node.getElementsByTagName('*')).find(child => child.localName === 'caption');
        if (captionNode) {
            const textNodes = [];
            function collectCaptionTextNodes(child) {
                if (child.nodeType === 3) {
                    textNodes.push(child);
                    return;
                }
                for (let i = 0; i < child.childNodes.length; i++) {
                    collectCaptionTextNodes(child.childNodes[i]);
                }
            }
            collectCaptionTextNodes(captionNode);
            if (textNodes.length > 0) {
                textNodes[0].textContent = paragraph.text;
                for (let i = 1; i < textNodes.length; i++) {
                    textNodes[i].textContent = '';
                }
            }
        }
        return;
    }

    const textNodes = [];
    function collectTextNodes(child) {
        if (child.nodeType === 3) {
            textNodes.push(child);
            return;
        }
        for (let i = 0; i < child.childNodes.length; i++) {
            collectTextNodes(child.childNodes[i]);
        }
    }
    collectTextNodes(node);

    if (textNodes.length > 0) {
        textNodes[0].textContent = paragraph.text;
        for (let i = 1; i < textNodes.length; i++) {
            textNodes[i].textContent = '';
        }
        return;
    }

    node.textContent = paragraph.text;
}

function updateOdtXmlFromParagraphs(xmlDoc, paragraphs) {
    const officeText = xmlDoc.getElementsByTagNameNS('urn:oasis:names:tc:opendocument:xmlns:office:1.0', 'text')[0]
        || xmlDoc.getElementsByTagName('office:text')[0];
    if (!officeText) return;

    const keptNodes = new Set(paragraphs.filter(p => p.node).map(p => p.node));
    const allNodes = [];
    function collect(node) {
        if (node.nodeType !== 1) return;
        const localName = node.localName;
        if (localName === 'p' || localName === 'h') {
            allNodes.push(node);
            return;
        }
        for (let i = 0; i < node.childNodes.length; i++) {
            collect(node.childNodes[i]);
        }
    }
    collect(officeText);

    allNodes.forEach(node => {
        if (!keptNodes.has(node) && node.parentNode) {
            node.parentNode.removeChild(node);
        }
    });

    paragraphs.forEach(replaceOdtParagraphText);
}

exportDocxBtn?.addEventListener('click', async () => {
    if (paragraphs.length === 0) return;

    showLoading('Generando archivo DOCX preservando formato...');
    try {
        if (originalFileType === 'docx' && originalFileBuffer && originalDocxXmlDoc) {
            const zip = await JSZip.loadAsync(originalFileBuffer);
            updateDocxXmlFromParagraphs(originalDocxXmlDoc, paragraphs);

            const serializer = new XMLSerializer();
            const newDocXml = serializer.serializeToString(originalDocxXmlDoc);
            zip.file('word/document.xml', newDocXml);

            const blob = await zip.generateAsync({ type: 'blob' });
            const link = document.createElement('a');
            link.href = URL.createObjectURL(blob);
            link.download = `${currentFileName.replace(/\.[^/.]+$/, '')}_limpio.docx`;
            link.click();
        } else {
            const zip = new JSZip();
            zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`);
            zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`);
            zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>`);
            let docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>`;
            paragraphs.forEach(p => {
                docXml += `
    <w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>${escapeXml(p.text)}</w:t></w:r></w:p>`;
            });
            docXml += `
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>`;
            zip.file('word/document.xml', docXml);
            const blob = await zip.generateAsync({ type: 'blob' });
            const link = document.createElement('a');
            link.href = URL.createObjectURL(blob);
            link.download = `${currentFileName.replace(/\.[^/.]+$/, '')}_limpio.docx`;
            link.click();
        }
    } catch (err) {
        alert('Error al generar el archivo DOCX: ' + err.message);
    } finally {
        hideLoading();
    }
});

exportOdtBtn?.addEventListener('click', async () => {
    if (paragraphs.length === 0) return;

    showLoading('Generando archivo ODT preservando formato...');
    try {
        if (originalFileType === 'odt' && originalFileBuffer && originalOdtXmlDoc) {
            const zip = await JSZip.loadAsync(originalFileBuffer);
            updateOdtXmlFromParagraphs(originalOdtXmlDoc, paragraphs);

            const serializer = new XMLSerializer();
            const newContentXml = serializer.serializeToString(originalOdtXmlDoc);
            zip.file('content.xml', newContentXml);

            const blob = await zip.generateAsync({ type: 'blob' });
            const link = document.createElement('a');
            link.href = URL.createObjectURL(blob);
            link.download = `${currentFileName.replace(/\.[^/.]+$/, '')}_limpio.odt`;
            link.click();
        } else {
            const zip = new JSZip();
            zip.file('mimetype', 'application/vnd.oasis.opendocument.text', { compression: 'STORE' });
            zip.file('META-INF/manifest.xml', `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
  <manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="application/vnd.oasis.opendocument.text"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`);
            let contentXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" office:version="1.2">
  <office:automatic-styles>
    <style:style style:name="P1" style:family="paragraph"><style:paragraph-properties fo:text-align="justify"/></style:style>
  </office:automatic-styles>
  <office:body><office:text>`;
            paragraphs.forEach(p => {
                contentXml += `<text:p text:style-name="P1">${escapeXml(p.text)}</text:p>`;
            });
            contentXml += `</office:text></office:body></office:document-content>`;
            zip.file('content.xml', contentXml);
            const blob = await zip.generateAsync({ type: 'blob' });
            const link = document.createElement('a');
            link.href = URL.createObjectURL(blob);
            link.download = `${currentFileName.replace(/\.[^/.]+$/, '')}_limpio.odt`;
            link.click();
        }
    } catch (err) {
        alert('Error al generar el archivo ODT: ' + err.message);
    } finally {
        hideLoading();
    }
});

exportPdfBtn?.addEventListener('click', () => {
    if (paragraphs.length === 0) return;

    showLoading('Generando archivo PDF...');
    try {
        const { jsPDF } = window.jspdf;
        const doc = new jsPDF({
            orientation: 'portrait',
            unit: 'pt',
            format: 'letter'
        });

        let y = 54;
        const margin = 54;
        const pageWidth = doc.internal.pageSize.getWidth();
        const pageHeight = doc.internal.pageSize.getHeight();
        const printableWidth = pageWidth - 2 * margin;

        paragraphs.forEach((p, idx) => {
            const isHeading = p.type === 'heading';
            doc.setFont('helvetica', isHeading ? 'bold' : 'normal');
            const fontSize = isHeading ? 14 : 11;
            doc.setFontSize(fontSize);

            const lineHeight = isHeading ? 20 : 16;
            const lines = doc.splitTextToSize(p.text, printableWidth);
            const paragraphHeight = lines.length * lineHeight;

            const beforeSpacing = isHeading && idx > 0 ? 15 : 0;
            const afterSpacing = isHeading ? 10 : 12;

            if (y + beforeSpacing + paragraphHeight > pageHeight - margin) {
                doc.addPage();
                y = margin;
            } else {
                y += beforeSpacing;
            }

            lines.forEach(line => {
                doc.text(line, margin, y + fontSize);
                y += lineHeight;
            });

            y += afterSpacing;
        });

        doc.save(`${currentFileName.replace(/\.[^/.]+$/, '')}_limpio.pdf`);
    } catch (err) {
        alert('Error al generar el archivo PDF: ' + err.message);
    } finally {
        hideLoading();
    }
});
