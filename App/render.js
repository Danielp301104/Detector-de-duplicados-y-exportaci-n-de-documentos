// Rendering and selection helpers for DupliCheck

function renderStats() {
    statTotalParagraphs.textContent = paragraphs.length;

    const countedIndices = new Set();
    duplicateGroups.forEach(g => {
        g.indices.forEach(idx => countedIndices.add(idx));
    });
    const dupParasCount = countedIndices.size;

    statDupParagraphs.textContent = dupParasCount;
    statDupGroups.textContent = duplicateGroups.length;

    const rate = paragraphs.length > 0 ? ((dupParasCount / paragraphs.length) * 100).toFixed(1) : 0;
    statDupRate.textContent = `${rate}%`;

    // Word count stats
    const totalWords = paragraphs.reduce((sum, p) => sum + countWords(p.text), 0);
    if (statTotalWords) statTotalWords.textContent = totalWords.toLocaleString();

    // Words saved by removing duplicates (count extra occurrences' words)
    const dupIndicesSet = new Set();
    duplicateGroups.forEach(g => {
        g.indices.forEach(idx => dupIndicesSet.add(idx));
    });
    const wordsInDupParas = [...dupIndicesSet].reduce((sum, idx) => sum + countWords(paragraphs[idx]?.text || ''), 0);
    const uniqueParasInGroups = duplicateGroups.length; // one per group is kept
    // Estimate: average words across duplicates, saved = (total dup words / count) * (count - 1)
    let savedWords = 0;
    duplicateGroups.forEach(g => {
        const uniqueText = paragraphs[g.indices[0]]?.text || '';
        const wc = countWords(uniqueText);
        savedWords += wc * (g.indices.length - 1);
    });
    if (statSavedWords) statSavedWords.textContent = savedWords.toLocaleString();
}

function renderDuplicatesList() {
    if (!duplicatesList) return;
    try { duplicatesList.innerHTML = ''; } catch (e) { return; }

    if (!Array.isArray(duplicateGroups) || duplicateGroups.length === 0) {
        duplicatesList.innerHTML = `
            <div class="empty-state" style="padding: 30px 10px;">
                <div class="empty-icon-wrapper" style="width: 50px; height: 50px;">
                    <i data-lucide="check-circle" style="color: var(--color-success); width: 24px; height: 24px;"></i>
                </div>
                <h3>¡Todo limpio!</h3>
                <p>No se encontraron párrafos repetidos bajo la configuración actual.</p>
            </div>
        `;
        return;
    }

    duplicateGroups.forEach((group, gIdx) => {
        if (!group || !Array.isArray(group.indices)) return;
        try {
            const card = document.createElement('div');
            card.className = 'duplicate-group-card';
            card.id = `dup-group-${gIdx}`;

            const badgeClass = group.count > 2 ? 'danger' : 'warning';
            const similarityBadge = group.similarities
                ? `<span class="dup-similarity ${group.similarity >= 0.85 ? 'high' : group.similarity >= 0.65 ? 'medium' : 'low'}">
                    <i data-lucide="puzzle"></i> ${Math.round(group.similarity * 100)}% similitud
                   </span>`
                : '';

            const sourceDocs = new Set(group.indices.map(pIdx => (paragraphs && paragraphs[pIdx]) ? paragraphs[pIdx].sourceFileName : null).filter(Boolean));
            const isCrossDoc = sourceDocs.size > 1;
            
            var occurrencesHtml = '';
            for (var oi = 0; oi < group.indices.length; oi++) {
                var pIdx = group.indices[oi];
                var p = paragraphs && paragraphs[pIdx];
                var docLabel = '';
                if (p && p.sourceFileName && isMultiDocMode) {
                    var colorIdx = ((p.sourceDoc || 0) % 5) + 1;
                    var shortName = p.sourceFileName.replace(/\.[^/.]+$/, '');
                    docLabel = ' <span class="source-doc-badge doc-' + colorIdx + '">' + escapeXml(shortName) + '</span>';
                }
                occurrencesHtml += '<div class="occurrence-badge-wrapper">' +
                    '<button class="occurrence-badge" onclick="navigateToParagraph(' + pIdx + ', ' + gIdx + ')" title="Ir al párrafo">' +
                        '<i data-lucide="map-pin"></i> Párrafo ' + (pIdx + 1) + docLabel +
                    '</button>' +
                    '<button class="occurrence-delete-btn" onclick="event.stopPropagation(); deleteParagraph(' + pIdx + ', ' + gIdx + ')" title="Eliminar esta repetición">' +
                        '<i data-lucide="trash-2"></i>' +
                    '</button>' +
                '</div>';
            }
            
            card.innerHTML = [
                '<div class="duplicate-card-header" onclick="toggleCardExpand(' + gIdx + ')">',
                    '<span class="dup-badge ' + badgeClass + '">',
                        '<i data-lucide="copy"></i> Repetido ' + group.count + 'x',
                        isCrossDoc ? '<span style="margin-left:6px;font-size:0.7rem;opacity:0.8;">(entre documentos)</span>' : '',
                    '</span>',
                    '<span style="display:flex; align-items:center; gap:8px;">',
                        similarityBadge,
                        '<span class="dup-meta-info">' + (group.wordCount || 0) + ' palabras</span>',
                    '</span>',
                '</div>',
                '<div class="duplicate-card-body">',
                    '<div class="dup-text-preview" onclick="toggleCardExpand(' + gIdx + ')">',
                        escapeXml(group.text || ''),
                    '</div>',
                    '<div class="occurrences-title">Ubicación en el documento</div>',
                    '<div class="occurrences-grid">',
                        occurrencesHtml,
                    '</div>',
                    (group.indices.length >= 2 ? [
                        '<button class="btn btn-sm btn-secondary" style="margin-top:8px; font-size:0.75rem;" onclick="event.stopPropagation(); showDiffView(' + gIdx + ')">',
                            '<i data-lucide="columns"></i> Comparar Párrafo ' + (group.indices[0] + 1) + ' vs ' + (group.indices[1] + 1),
                        '</button>'
                    ].join('') : ''),
                    '<button class="btn btn-secondary btn-block" style="margin-top: 12px; font-size: 0.8rem; padding: 6px 12px;" onclick="event.stopPropagation(); deleteExtraOccurrences(' + gIdx + ')" title="Conserva sólo la primera ocurrencia y elimina las demás repeticiones">',
                        '<i data-lucide="sparkles"></i> Conservar uno (Eliminar repetidos)',
                    '</button>',
                    '<div class="context-box" id="context-box-' + gIdx + '"></div>',
                '</div>'
            ].join('');

            duplicatesList.appendChild(card);
        } catch (e) {
            console.warn('Error rendering duplicate group ' + gIdx + ':', e);
        }
    });

    try { lucide.createIcons(); } catch (e) {}
}

window.toggleCardExpand = function(gIdx) {
    try {
        const card = document.getElementById(`dup-group-${gIdx}`);
        if (!card) return;
        const isExpanded = card.classList.contains('expanded');

        document.querySelectorAll('.duplicate-group-card').forEach(c => c.classList.remove('expanded'));

        if (!isExpanded) {
            card.classList.add('expanded');
            const group = duplicateGroups && duplicateGroups[gIdx];
            if (group && Array.isArray(group.indices) && group.indices.length > 0) {
                showOccurrenceContext(group.indices[0], gIdx);
            }
        }
    } catch (ex) { console.warn('Error toggleCardExpand:', ex); }
};

function showOccurrenceContext(pIdx, gIdx) {
    try {
        const contextBox = document.getElementById(`context-box-${gIdx}`);
        if (!contextBox) return;

        if (!Array.isArray(paragraphs) || !paragraphs[pIdx]) return;

        const prevPara = pIdx > 0 && paragraphs[pIdx - 1] ? paragraphs[pIdx - 1].text : null;
        const currentPara = paragraphs[pIdx].text;
        const nextPara = pIdx < paragraphs.length - 1 && paragraphs[pIdx + 1] ? paragraphs[pIdx + 1].text : null;

        contextBox.innerHTML = [
            '<div class="occurrences-title" style="margin-top: 0; margin-bottom: 8px;">',
                'Contexto del Párrafo ' + (pIdx + 1),
            '</div>',
            prevPara ? '<div class="context-item prev"><span class="context-label">Anterior (Párrafo ' + pIdx + ')</span>' + escapeXml(prevPara) + '</div>' : '',
            '<div class="context-item target"><span class="context-label">Duplicado (Párrafo ' + (pIdx + 1) + ')</span>' + escapeXml(currentPara) + '</div>',
            nextPara ? '<div class="context-item next"><span class="context-label">Siguiente (Párrafo ' + (pIdx + 2) + ')</span>' + escapeXml(nextPara) + '</div>' : ''
        ].join('');
    } catch (ex) { console.warn('Error showOccurrenceContext:', ex); }
}

window.navigateToParagraph = function(pIdx, gIdx) {
    try {
        const card = document.getElementById(`dup-group-${gIdx}`);
        if (card && !card.classList.contains('expanded')) {
            document.querySelectorAll('.duplicate-group-card').forEach(c => c.classList.remove('expanded'));
            card.classList.add('expanded');
        }

        showOccurrenceContext(pIdx, gIdx);

        const targetElement = document.getElementById(`viewer-p-${pIdx}`);
        if (targetElement) {
            document.querySelectorAll('.viewer-p').forEach(el => el.classList.remove('highlight-active'));

            const group = duplicateGroups && duplicateGroups[gIdx];
            if (group && Array.isArray(group.indices)) {
                group.indices.forEach(idx => {
                    const el = document.getElementById(`viewer-p-${idx}`);
                    if (el) el.classList.add('highlight-active');
                });

                targetElement.scrollIntoView({ behavior: 'smooth', block: 'center' });

                setTimeout(() => {
                    try {
                        group.indices.forEach(idx => {
                            const el = document.getElementById(`viewer-p-${idx}`);
                            if (el) el.classList.remove('highlight-active');
                        });
                    } catch (ex) { console.warn('Error removing highlight:', ex); }
                }, 4000);
            }
        }
    } catch (ex) { console.warn('Error navigateToParagraph:', ex); }
};

function selectDuplicateGroupFromViewer(gIdx, pIdx) {
    try {
        const card = document.getElementById(`dup-group-${gIdx}`);
        if (!card) return;
        card.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        toggleCardExpand(gIdx);
        showOccurrenceContext(pIdx, gIdx);

        document.querySelectorAll('.viewer-p').forEach(el => el.classList.remove('highlight-active'));

        const group = duplicateGroups && duplicateGroups[gIdx];
        if (group && Array.isArray(group.indices)) {
            group.indices.forEach(idx => {
                const el = document.getElementById(`viewer-p-${idx}`);
                if (el) el.classList.add('highlight-active');
            });

            setTimeout(() => {
                try {
                    group.indices.forEach(idx => {
                        const el = document.getElementById(`viewer-p-${idx}`);
                        if (el) el.classList.remove('highlight-active');
                    });
                } catch (ex) { console.warn('Error removing highlight:', ex); }
            }, 4000);
        }
    } catch (ex) { console.warn('Error selectDuplicateGroupFromViewer:', ex); }
}

function updateSelectionBar() {
    try {
        if (typeof selectedIndices === 'undefined' || !selectedIndices || !selectionText || !selectionBar) return;
        const count = selectedIndices.size || 0;
        if (count > 0) {
            selectionText.innerHTML = `<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" style="display: inline-block; vertical-align: middle; margin-right: 6px;"><rect x="3" y="3" width="18" height="18" rx="2" ry="2"></rect><polyline points="9 11 12 14 22 4"></polyline></svg> ${count} ${count === 1 ? 'párrafo seleccionado' : 'párrafos seleccionados'}`;
            selectionBar.style.display = 'flex';
        } else {
            selectionBar.style.display = 'none';
        }
    } catch (ex) { console.warn('Error updateSelectionBar:', ex); }
}

function renderDocumentViewer() {
    if (!documentViewer || !Array.isArray(paragraphs)) {
        console.warn('renderDocumentViewer: documentViewer or paragraphs not ready');
        return;
    }
    try {
        documentViewer.innerHTML = '';
    } catch (e) {
        console.warn('renderDocumentViewer: error clearing viewer', e);
        return;
    }
    try { selectedIndices.clear(); } catch (e) {}
    try { updateSelectionBar(); } catch (e) {}

    const indexToGroupMap = {};
    try {
        if (Array.isArray(duplicateGroups)) {
            duplicateGroups.forEach((group, gIdx) => {
                if (group && Array.isArray(group.indices)) {
                    group.indices.forEach(idx => {
                        if (typeof idx === 'number') {
                            indexToGroupMap[idx] = { groupIdx: gIdx, count: group.count };
                        }
                    });
                }
            });
        }
    } catch (e) { console.warn('Error building indexToGroupMap:', e); }

    const isCardMode = viewerMode === 'cards';

    paragraphs.forEach((p, idx) => {
        if (!p || typeof p.text !== 'string') return;
        try {
            const pElement = document.createElement('div');
            pElement.className = 'viewer-p';
            if (isCardMode) pElement.classList.add('card-mode');
            if (p.type === 'heading') pElement.classList.add('heading');
            pElement.id = `viewer-p-${idx}`;
            
            if (p.sourceFileName && isMultiDocMode) {
                const sourceBadge = document.createElement('span');
                sourceBadge.className = `source-doc-badge doc-${((p.sourceDoc || 0) % 5) + 1}`;
                sourceBadge.textContent = p.sourceFileName.replace(/\.[^/.]+$/, '');
                sourceBadge.title = `Documento: ${p.sourceFileName}`;
                sourceBadge.style.cssFloat = 'right';
                pElement.appendChild(sourceBadge);
            }

            const checkbox = document.createElement('input');
            checkbox.type = 'checkbox';
            checkbox.className = 'p-checkbox';
            checkbox.value = idx;
            try { checkbox.checked = selectedIndices.has(idx); } catch (e) {}
            checkbox.title = 'Seleccionar párrafo';
            checkbox.addEventListener('change', handleCheckboxChange);
            pElement.appendChild(checkbox);

            const numSpan = document.createElement('span');
            numSpan.className = 'p-num';
            numSpan.textContent = idx + 1;
            pElement.appendChild(numSpan);

            if (indexToGroupMap[idx] !== undefined) {
                pElement.classList.add('duplicated-p-hl');
                pElement.title = `Párrafo duplicado (${indexToGroupMap[idx].count} repeticiones)`;

                const navBtn = document.createElement('button');
                navBtn.className = 'navigate-dup-btn';
                navBtn.title = 'Ver grupo duplicado';
                const sourceLabel = p.sourceFileName && isMultiDocMode ? ` [${p.sourceFileName.replace(/\.[^/.]+$/, '')}]` : '';
                navBtn.innerHTML = `<svg xmlns="http://www.w3.org/2000/svg" width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" style="margin-right: 4px; display: inline-block; vertical-align: middle;"><path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"></path><polyline points="15 3 21 3 21 9"></polyline><line x1="10" y1="14" x2="21" y2="3"></line></svg>Ver Grupo (${indexToGroupMap[idx].count})${sourceLabel}`;
                navBtn.addEventListener('click', (e) => {
                    e.stopPropagation();
                    selectDuplicateGroupFromViewer(indexToGroupMap[idx].groupIdx, idx);
                });
                pElement.appendChild(navBtn);
            }

            // Comment button
            const commentBtn = document.createElement('button');
            commentBtn.className = 'comment-btn';
            commentBtn.innerHTML = '<i data-lucide="message-square" style="width:10px;height:10px;"></i><span class="comment-badge"></span>';
            commentBtn.dataset.idx = idx;
            commentBtn.title = 'Añadir comentario';
            if (typeof paragraphComments !== 'undefined' && paragraphComments[idx]) {
                commentBtn.classList.add('has-comment');
                commentBtn.title = 'Editar comentario';
            }
            commentBtn.addEventListener('click', function(e) {
                e.stopPropagation();
                if (typeof toggleComment === 'function') toggleComment(idx);
            });
            pElement.appendChild(commentBtn);

            if (p.type === 'table') {
                const tableWrapper = document.createElement('div');
                tableWrapper.className = 'viewer-table-wrapper';
                const table = document.createElement('table');
                table.className = 'viewer-table';
                if (Array.isArray(p.tableData)) {
                    p.tableData.forEach(rowData => {
                        const tr = document.createElement('tr');
                        if (Array.isArray(rowData)) {
                            rowData.forEach(cellText => {
                                const td = document.createElement('td');
                                td.textContent = cellText;
                                tr.appendChild(td);
                            });
                        }
                        table.appendChild(tr);
                    });
                }
                tableWrapper.appendChild(table);
                pElement.appendChild(tableWrapper);
            } else if (p.type === 'image') {
                const captionText = p.caption || p.text || 'Imagen';
                if (viewerMode === 'full' || typeof viewerMode === 'undefined') {
                    const imgWrapper = document.createElement('div');
                    imgWrapper.className = 'viewer-image-wrapper';
                    if (p.src) {
                        const img = document.createElement('img');
                        img.className = 'viewer-image';
                        img.alt = captionText;
                        img.src = p.src;
                        imgWrapper.appendChild(img);
                    } else {
                        imgWrapper.textContent = 'Imagen no disponible';
                    }
                    if (captionText) {
                        const caption = document.createElement('div');
                        caption.className = 'viewer-image-caption';
                        caption.textContent = captionText;
                        imgWrapper.appendChild(caption);
                    }
                    pElement.appendChild(imgWrapper);
                } else {
                    const placeholder = document.createElement('div');
                    placeholder.className = 'viewer-image-placeholder';
                    placeholder.textContent = `Imagen oculta en vista simplificada`;
                    pElement.appendChild(placeholder);
                    if (captionText) {
                        const caption = document.createElement('div');
                        caption.className = 'viewer-image-caption';
                        caption.textContent = captionText;
                        pElement.appendChild(caption);
                    }
                }
            } else {
                const textSpan = document.createElement('span');
                textSpan.className = 'p-text-content';
                textSpan.textContent = p.text;
                pElement.appendChild(textSpan);

                if ((viewerMode === 'full' || typeof viewerMode === 'undefined') && Array.isArray(p.images) && p.images.length > 0) {
                    p.images.forEach((imgData, imgIdx) => {
                        if (!imgData || typeof imgData !== 'object') return;
                        try {
                            const imgWrapper = document.createElement('div');
                            imgWrapper.className = 'viewer-image-wrapper';
                            if (imgData.src) {
                                const img = document.createElement('img');
                                img.className = 'viewer-image';
                                img.alt = imgData.alt || `Imagen ${idx + 1}.${imgIdx + 1}`;
                                img.src = imgData.src;
                                imgWrapper.appendChild(img);
                            } else {
                                imgWrapper.textContent = 'Imagen no disponible';
                            }
                            if (imgData.alt) {
                                const caption = document.createElement('div');
                                caption.className = 'viewer-image-caption';
                                caption.textContent = imgData.alt;
                                imgWrapper.appendChild(caption);
                            }
                            pElement.appendChild(imgWrapper);
                        } catch (e) { console.warn('Error rendering image ' + imgIdx, e); }
                    });
                }
            }

            pElement.addEventListener('dblclick', (e) => {
                if (!e || !e.target) return;
                try {
                    if (e.target.classList.contains('p-checkbox')) return;
                    if (e.target.closest('.navigate-dup-btn')) return;
                    if (e.target.closest('.editing-textarea')) return;
                    if (e.target.closest('.edit-toolbar')) return;
                    if (p.type === 'table' || p.type === 'image') return;
                    e.preventDefault();
                    startEditing(idx);
                } catch (ex) { console.warn('Error in dblclick handler:', ex); }
            });

            pElement.addEventListener('click', (e) => {
                if (!e || !e.target) return;
                try {
                    if (e.target.classList.contains('p-checkbox')) return;
                    if (e.target.closest('.navigate-dup-btn')) return;
                    if (e.target.closest('.editing-textarea')) return;
                    if (e.target.closest('.edit-toolbar')) return;
                    checkbox.checked = !checkbox.checked;
                    checkbox.dispatchEvent(new Event('change'));
                } catch (ex) { console.warn('Error in click handler:', ex); }
            });

            documentViewer.appendChild(pElement);
        } catch (e) {
            console.warn('Error rendering paragraph ' + idx + ':', e);
        }
    });
}

window.deleteParagraph = function(pIdx, gIdx) {
    try {
        if (typeof pushUndoState === 'function') pushUndoState();
        const el = document.getElementById(`viewer-p-${pIdx}`);
        if (el) {
            el.classList.add('deleting');
            setTimeout(() => {
                try {
                    removeParagraphAtIndex(pIdx);
                    analyzeAndRender();
                    const targetText = duplicateGroups && duplicateGroups[gIdx] ? duplicateGroups[gIdx].text : null;
                    if (targetText) {
                        const newGIdx = duplicateGroups.findIndex(g => g && g.text === targetText);
                        if (newGIdx !== -1) toggleCardExpand(newGIdx);
                    }
                } catch (ex) { console.warn('Error in deleteParagraph timeout:', ex); }
            }, 400);
        } else {
            removeParagraphAtIndex(pIdx);
            analyzeAndRender();
        }
    } catch (ex) { console.warn('Error deleteParagraph:', ex); }
};

window.deleteExtraOccurrences = function(gIdx) {
    try {
        if (typeof pushUndoState === 'function') pushUndoState();
        const group = duplicateGroups && duplicateGroups[gIdx];
        if (!group || !Array.isArray(group.indices)) return;

        const indicesToDelete = group.indices.slice(1).sort((a, b) => b - a);
        indicesToDelete.forEach(idx => {
            const el = document.getElementById(`viewer-p-${idx}`);
            if (el) el.classList.add('deleting');
        });

        setTimeout(() => {
            try {
                indicesToDelete.forEach(idx => removeParagraphAtIndex(idx));
                analyzeAndRender();
            } catch (ex) { console.warn('Error in deleteExtraOccurrences timeout:', ex); }
        }, 400);
    } catch (ex) { console.warn('Error deleteExtraOccurrences:', ex); }
};
