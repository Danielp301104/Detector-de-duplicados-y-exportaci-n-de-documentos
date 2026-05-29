// App Logic for DupliCheck

// Global error handler — catch ANY uncaught exception so the page never goes white
window.onerror = function (msg, url, line, col, err) {
    console.warn('Global error caught:', msg, 'at', line + ':' + col);
    try { hideLoading(); } catch (e) {}
    return true; // prevent default browser error handling
};
window.addEventListener('unhandledrejection', function (e) {
    console.warn('Unhandled promise rejection:', e.reason);
    try { hideLoading(); } catch (e) {}
});

// App state
let paragraphs = []; // Array of { text, type: 'paragraph'|'heading' }
let duplicateGroups = []; // Array of duplicate group objects
let currentFileName = "";
let currentFileBytes = 0;

// Multi-document state
let multiDocs = []; // Array of { paragraphs, fileName, fileBytes, fileType }
let currentDocSource = 0; // Which document each paragraph belongs to (index into multiDocs, or -1 for single)
let isMultiDocMode = false;
let originalFileBuffer = null; // Store original file bytes for format-preserving export
let originalFileType = '';     // 'docx', 'odt', or 'txt'
let originalDocxXmlDoc = null;
let originalOdtXmlDoc = null;
let isTranslatedVersion = false;
let currentTargetLanguage = 'en';
let viewerMode = 'full';

// Paragraph comments
let paragraphComments = {};
// Version history
let versionHistory = [];
// Sound on complete
let soundEnabled = localStorage.getItem('duplicheck_sound') !== 'false';
// Do not disturb
let dndEnabled = localStorage.getItem('duplicheck_dnd') === 'true';

// Search state
let currentSearchResults = [];
let currentSearchIndex = -1;

// Chart instance
let dupChartInstance = null;

// Undo/Redo history
const MAX_HISTORY = 50;
let undoStack = [];
let redoStack = [];

const SESSION_KEY = 'duplicheck_session';

function saveSession() {
    try {
        const data = {
            paragraphs: paragraphs,
            duplicateGroups: duplicateGroups,
            currentFileName: currentFileName,
            currentFileBytes: currentFileBytes,
            originalFileType: originalFileType,
            isTranslatedVersion: isTranslatedVersion,
            viewerMode: viewerMode,
            paragraphComments: paragraphComments,
            versionHistory: versionHistory,
            timestamp: Date.now()
        };
        localStorage.setItem(SESSION_KEY, JSON.stringify(data));
    } catch (e) { /* localStorage may be full */ }
}

function restoreSession() {
    try {
        const raw = localStorage.getItem(SESSION_KEY);
        if (!raw) return false;
        const data = JSON.parse(raw);
        if (!data.paragraphs || data.paragraphs.length === 0) return false;
        // Don't restore sessions older than 2 hours
        if (data.timestamp && (Date.now() - data.timestamp) > 2 * 60 * 60 * 1000) {
            localStorage.removeItem(SESSION_KEY);
            return false;
        }
        // Validate paragraphs data
        if (!Array.isArray(data.paragraphs)) return false;
        paragraphs = data.paragraphs.filter(p => p && typeof p.text === 'string');
        if (paragraphs.length === 0) return false;
        duplicateGroups = Array.isArray(data.duplicateGroups) ? data.duplicateGroups : [];
        currentFileName = data.currentFileName || '';
        currentFileBytes = data.currentFileBytes || 0;
        originalFileType = data.originalFileType || '';
        isTranslatedVersion = data.isTranslatedVersion || false;
        viewerMode = data.viewerMode || 'full';
        paragraphComments = data.paragraphComments || {};
        versionHistory = Array.isArray(data.versionHistory) ? data.versionHistory : [];
        return true;
    } catch (e) {
        return false;
    }
}

function pushUndoState() {
    if (undoStack.length >= MAX_HISTORY) {
        undoStack.shift();
    }
    undoStack.push(JSON.stringify(paragraphs));
    redoStack = [];
    updateUndoRedoButtons();
}

function undoAction() {
    try {
        if (undoStack.length === 0) return;
        redoStack.push(JSON.stringify(paragraphs));
        paragraphs = JSON.parse(undoStack.pop());
        analyzeAndRender();
        updateUndoRedoButtons();
    } catch (ex) {
        console.warn('Error en undoAction:', ex);
    }
}

function redoAction() {
    try {
        if (redoStack.length === 0) return;
        undoStack.push(JSON.stringify(paragraphs));
        paragraphs = JSON.parse(redoStack.pop());
        analyzeAndRender();
        updateUndoRedoButtons();
    } catch (ex) {
        console.warn('Error en redoAction:', ex);
    }
}

function updateUndoRedoButtons() {
    const undoBtn = document.getElementById('undoBtn');
    const redoBtn = document.getElementById('redoBtn');
    if (undoBtn) undoBtn.style.opacity = undoStack.length > 0 ? '1' : '0.3';
    if (redoBtn) redoBtn.style.opacity = redoStack.length > 0 ? '1' : '0.3';
}

// DOM Elements
const dropZone = document.getElementById('dropZone');
const fileInput = document.getElementById('fileInput');
const selectFileBtn = document.getElementById('selectFileBtn');
const reanalyzeBtn = document.getElementById('reanalyzeBtn');
const minWordsInput = document.getElementById('minWords');
const matchModeSelect = document.getElementById('matchMode');
const txtSeparatorSelect = document.getElementById('txtSeparator');
const similarityThresholdInput = document.getElementById('similarityThreshold');
const similarityThresholdValue = document.getElementById('similarityThresholdValue');
const similarityThresholdGroup = document.getElementById('similarityThresholdGroup');

const citationsOnlyInput = document.getElementById('citationsOnly');
const loadingOverlay = document.getElementById('loadingOverlay');
const loadingText = document.getElementById('loadingText');
const loadingSubText = document.getElementById('loadingSubText');

const emptyState = document.getElementById('emptyState');
const workspaceGrid = document.getElementById('workspaceGrid');
const heroSection = document.getElementById('heroSection');
const toolSection = document.getElementById('toolSection');
const featuresSection = document.getElementById('featuresSection');

const statTotalParagraphs = document.getElementById('statTotalParagraphs');
const statDupParagraphs = document.getElementById('statDupParagraphs');
const statDupGroups = document.getElementById('statDupGroups');
const statDupRate = document.getElementById('statDupRate');
const statTotalWords = document.getElementById('statTotalWords');
const statSavedWords = document.getElementById('statSavedWords');

const duplicatesList = document.getElementById('duplicatesList');
const documentViewer = document.getElementById('documentViewer');
const activeFileName = document.getElementById('activeFileName');
const exportReportBtn = document.getElementById('exportReportBtn');
const exportTxtBtn = document.getElementById('exportTxtBtn');
const exportDocxBtn = document.getElementById('exportDocxBtn');
const exportOdtBtn = document.getElementById('exportOdtBtn');
const exportPdfBtn = document.getElementById('exportPdfBtn');
const viewerModeSelect = document.getElementById('viewerModeSelect');
const themeToggleBtn = document.getElementById('themeToggleBtn');
const languageSelect = document.getElementById('languageSelect');
const translateBtn = document.getElementById('translateBtn');
const restoreLanguageBtn = document.getElementById('restoreLanguageBtn');
const languageStatus = document.getElementById('languageStatus');
const translationProgress = document.getElementById('translationProgress');
const translationProgressBar = document.getElementById('translationProgressBar');
const translationProgressText = document.getElementById('translationProgressText');
const translationETA = document.getElementById('translationETA');
const translationSpeed = document.getElementById('translationSpeed');

const selectionBar = document.getElementById('selectionBar');
const selectionText = document.getElementById('selectionText');
const clearSelectionBtn = document.getElementById('clearSelectionBtn');
const deleteSelectedBtn = document.getElementById('deleteSelectedBtn');

const selectAllDuplicatesBtn = document.getElementById('selectAllDuplicatesBtn');
const undoBtn = document.getElementById('undoBtn');
const redoBtn = document.getElementById('redoBtn');
const searchInput = document.getElementById('searchInput');
const searchCount = document.getElementById('searchCount');
const searchPrevBtn = document.getElementById('searchPrevBtn');
const searchNextBtn = document.getElementById('searchNextBtn');
const readingModeBtn = document.getElementById('readingModeBtn');
const expandAllGroupsBtn = document.getElementById('expandAllGroupsBtn');
const collapseAllGroupsBtn = document.getElementById('collapseAllGroupsBtn');
const addDocBtn = document.getElementById('addDocBtn');
const showDiffBtn = document.getElementById('showDiffBtn');
const exportHtmlReportBtn = document.getElementById('exportHtmlReportBtn');
const exportHtmlReportBtn2 = document.getElementById('exportHtmlReportBtn2');
const exportMdBtn = document.getElementById('exportMdBtn');
const dupChartCanvas = document.getElementById('dupChart');

const statusBar = document.getElementById('statusBar');
const statusBarWords = document.getElementById('statusBarWords');
const statusBarChars = document.getElementById('statusBarChars');
const statusBarParas = document.getElementById('statusBarParas');
const copyDocBtn = document.getElementById('copyDocBtn');
const deleteAllDuplicatesBtn = document.getElementById('deleteAllDuplicatesBtn');
const exportCsvBtn = document.getElementById('exportCsvBtn');
const printDocBtn = document.getElementById('printDocBtn');
const generateSummaryBtn = document.getElementById('generateSummaryBtn');
const summaryOverlay = document.getElementById('summaryOverlay');
const summaryContent = document.getElementById('summaryContent');
const summaryCloseBtn = document.getElementById('summaryCloseBtn');
const copySummaryBtn = document.getElementById('copySummaryBtn');
const heatMapGrid = document.getElementById('heatMapGrid');
const saveVersionBtn = document.getElementById('saveVersionBtn');
const saveVersionSnapshotBtn = document.getElementById('saveVersionSnapshotBtn');
const versionsList = document.getElementById('versionsList');
const openGoogleDocsBtn = document.getElementById('openGoogleDocsBtn');
const openWordOnlineBtn = document.getElementById('openWordOnlineBtn');
const soundEnabledInput = document.getElementById('soundEnabled');
const dndEnabledInput = document.getElementById('dndEnabled');

let selectedIndices = new Set();

// ========== NOTIFICATION ==========
function requestNotificationPermission() {
    if ('Notification' in window && Notification.permission === 'default') {
        Notification.requestPermission();
    }
}

function sendNotification(title, body) {
    if ('Notification' in window && Notification.permission === 'granted') {
        try {
            new Notification(title, { body, icon: 'data:image/svg+xml,<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="%233b82f6"><path d="M12 2C6.48 2 2 6.48 2 12s4.48 10 10 10 10-4.48 10-10S17.52 2 12 2z"/></svg>' });
        } catch (e) { /* ignore */ }
    }
}

// ========== READING MODE ==========
function toggleReadingMode() {
    try {
        document.body?.classList.toggle('reading-mode');
        const isReading = document.body?.classList.contains('reading-mode');
        if (readingModeBtn) {
            readingModeBtn.innerHTML = isReading
                ? '<i data-lucide="book-open-check" style="width:16px;height:16px;"></i>'
                : '<i data-lucide="book" style="width:16px;height:16px;"></i>';
            try { if (typeof lucide !== 'undefined') lucide.createIcons(); } catch (e) {}
        }
    } catch (ex) { console.warn('Error toggleReadingMode:', ex); }
}

// ========== SEARCH ==========
function performSearch() {
    try {
        const query = (searchInput?.value || '').trim().toLowerCase();
        if (!query) {
            currentSearchResults = [];
            currentSearchIndex = -1;
            document.querySelectorAll('.search-highlight, .search-current').forEach(el => {
                try { el.classList.remove('search-highlight', 'search-current'); } catch (e) {}
            });
            if (searchCount) searchCount.textContent = '';
            return;
        }

        currentSearchResults = [];
        const viewerParas = document.querySelectorAll('.viewer-p');
        viewerParas.forEach((para, idx) => {
            const text = (paragraphs && paragraphs[idx]) ? (paragraphs[idx].text || '') : (para.textContent || '');
            if (text.toLowerCase().includes(query)) {
                currentSearchResults.push(idx);
            }
        });

        currentSearchIndex = currentSearchResults.length > 0 ? 0 : -1;
        navigateSearch(0);
    } catch (ex) { console.warn('Error performSearch:', ex); }
}

function navigateSearch(direction) {
    try {
        document.querySelectorAll('.search-highlight, .search-current').forEach(el => {
            try { el.classList.remove('search-highlight', 'search-current'); } catch (e) {}
        });

        if (!Array.isArray(currentSearchResults) || currentSearchResults.length === 0) {
            if (searchCount) searchCount.textContent = '0/0';
            return;
        }

        if (direction === 'prev') {
            currentSearchIndex = (currentSearchIndex - 1 + currentSearchResults.length) % currentSearchResults.length;
        } else if (direction === 'next') {
            currentSearchIndex = (currentSearchIndex + 1) % currentSearchResults.length;
        }

        currentSearchResults.forEach(idx => {
            const el = document.getElementById(`viewer-p-${idx}`);
            if (el) el.classList.add('search-highlight');
        });

        const currentIdx = currentSearchResults[currentSearchIndex];
        const currentEl = document.getElementById(`viewer-p-${currentIdx}`);
        if (currentEl) {
            currentEl.classList.add('search-current');
            currentEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
        }

        if (searchCount) searchCount.textContent = (currentSearchIndex + 1) + '/' + currentSearchResults.length;
    } catch (ex) { console.warn('Error navigateSearch:', ex); }
}

// ========== INLINE EDITING ==========
function startEditing(pIdx) {
    try {
        const pEl = document.getElementById(`viewer-p-${pIdx}`);
        if (!pEl || !paragraphs[pIdx]) return;
        if (paragraphs[pIdx].type === 'table' || paragraphs[pIdx].type === 'image') return;

        pEl.classList.add('editing');
        const textSpan = pEl.querySelector('.p-text-content');
        if (!textSpan) return;

        const origText = paragraphs[pIdx].text;
        const textarea = document.createElement('textarea');
        textarea.className = 'editing-textarea';
        textarea.value = origText;
        textarea.style.display = 'block';
        textSpan.style.display = 'none';

        const toolbar = document.createElement('div');
        toolbar.className = 'edit-toolbar';
        toolbar.innerHTML = `
            <button class="btn btn-sm btn-secondary" onclick="cancelEditing(${pIdx})">Cancelar</button>
            <button class="btn btn-sm btn-primary" onclick="saveEditing(${pIdx})">Guardar</button>
        `;
        toolbar.style.display = 'flex';

        pEl.appendChild(textarea);
        pEl.appendChild(toolbar);
        textarea.focus();
        textarea.select();
    } catch (ex) {
        console.warn('Error startEditing:', ex);
    }
}

window.startEditing = startEditing;

window.saveEditing = function(pIdx) {
    try {
        const pEl = document.getElementById(`viewer-p-${pIdx}`);
        if (!pEl) return;

        const textarea = pEl.querySelector('.editing-textarea');
        const textSpan = pEl.querySelector('.p-text-content');
        const toolbar = pEl.querySelector('.edit-toolbar');

        if (textarea && textSpan) {
            const newText = textarea.value.trim();
            if (newText && newText !== paragraphs[pIdx].text) {
                pushUndoState();
                paragraphs[pIdx].text = newText;
                textSpan.textContent = newText;
                analyzeAndRender();
                return;
            }
        }

        cancelEditing(pIdx);
    } catch (ex) {
        console.warn('Error saveEditing:', ex);
    }
};

window.cancelEditing = function(pIdx) {
    try {
        const pEl = document.getElementById(`viewer-p-${pIdx}`);
        if (!pEl) return;

        pEl.classList.remove('editing');
        const textarea = pEl.querySelector('.editing-textarea');
        const textSpan = pEl.querySelector('.p-text-content');
        const toolbar = pEl.querySelector('.edit-toolbar');

        if (textarea) textarea.remove();
        if (toolbar) toolbar.remove();
        if (textSpan) textSpan.style.display = '';
    } catch (ex) {
        console.warn('Error cancelEditing:', ex);
    }
};

// ========== DIFF VIEW ==========
function showDiffView(groupIdx) {
    try {
        const group = duplicateGroups && duplicateGroups[groupIdx];
        if (!group || !Array.isArray(group.indices) || group.indices.length < 2) return;

        const existing = document.getElementById('diffOverlay');
        if (existing) existing.remove();

        const overlay = document.createElement('div');
        overlay.id = 'diffOverlay';
        overlay.className = 'diff-overlay active';

        const modal = document.createElement('div');
        modal.className = 'diff-modal';

        const idxA = group.indices[0];
        const idxB = group.indices[1];
        const textA = (paragraphs && paragraphs[idxA] && paragraphs[idxA].text) || '';
        const textB = (paragraphs && paragraphs[idxB] && paragraphs[idxB].text) || '';
        const similarity = group.similarities
            ? Math.round(group.similarity * 100)
            : Math.round(wordSetSimilarity(textA, textB) * 100);

        modal.innerHTML = [
            '<div class="diff-modal-header">',
                '<h3><i data-lucide="columns" style="width:16px;height:16px;margin-right:8px;"></i> Comparaci&oacute;n: P&aacute;rrafo ' + (idxA + 1) + ' vs P&aacute;rrafo ' + (idxB + 1) + '</h3>',
                '<button class="diff-close-btn" onclick="closeDiffView()"><i data-lucide="x"></i></button>',
            '</div>',
            '<div class="diff-container">',
                '<div class="diff-side">',
                    '<div class="diff-side-label">Original (P&aacute;rrafo ' + (idxA + 1) + ')</div>',
                    '<div class="diff-text">' + generateDiffHtml(textA, textB, 'left') + '</div>',
                '</div>',
                '<div class="diff-side">',
                    '<div class="diff-side-label">Comparado (P&aacute;rrafo ' + (idxB + 1) + ')</div>',
                    '<div class="diff-text">' + generateDiffHtml(textA, textB, 'right') + '</div>',
                '</div>',
            '</div>',
            '<div class="diff-similarity-score">Similitud: ' + similarity + '%</div>'
        ].join('');

        overlay.appendChild(modal);
        document.body.appendChild(overlay);
        try { if (typeof lucide !== 'undefined') lucide.createIcons(); } catch (e) {}
        overlay.addEventListener('click', (e) => { if (e && e.target === overlay) closeDiffView(); });
    } catch (ex) {
        console.warn('Error showDiffView:', ex);
    }
}

window.showDiffView = showDiffView;

window.closeDiffView = function() {
    try {
        const overlay = document.getElementById('diffOverlay');
        if (overlay) {
            overlay.classList.remove('active');
            setTimeout(() => { try { overlay.remove(); } catch (e) {} }, 300);
        }
    } catch (ex) { console.warn('Error closeDiffView:', ex); }
};

function generateDiffHtml(textA, textB, side) {
    try {
        if (typeof textA !== 'string') textA = '';
        if (typeof textB !== 'string') textB = '';
        const wordsA = textA.split(/(\s+)/);
        const wordsB = textB.split(/(\s+)/);
        let result = '';

        if (side === 'left') {
            let bIdx = 0;
            for (let i = 0; i < wordsA.length; i++) {
                if (bIdx < wordsB.length && wordsA[i] === wordsB[bIdx]) {
                    result += '<span class="diff-word-unchanged">' + escapeHtml(wordsA[i]) + '</span>';
                    bIdx++;
                } else {
                    result += '<span class="diff-word-removed">' + escapeHtml(wordsA[i]) + '</span>';
                }
            }
        } else {
            let aIdx = 0;
            for (let i = 0; i < wordsB.length; i++) {
                if (aIdx < wordsA.length && wordsB[i] === wordsA[aIdx]) {
                    result += '<span class="diff-word-unchanged">' + escapeHtml(wordsB[i]) + '</span>';
                    aIdx++;
                } else {
                    result += '<span class="diff-word-added">' + escapeHtml(wordsB[i]) + '</span>';
                }
            }
        }

        return result || '<em>Sin contenido</em>';
    } catch (ex) {
        console.warn('Error generateDiffHtml:', ex);
        return '<em>Error generando la comparación</em>';
    }
}

function escapeHtml(str) {
    try {
        return String(str).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    } catch (ex) {
        return '';
    }
}

// ========== CHART ==========
function renderChart() {
    try {
        if (!dupChartCanvas) return;

        if (dupChartInstance) {
            dupChartInstance.destroy();
            dupChartInstance = null;
        }

        if (!window.Chart) return;

        const ctx = dupChartCanvas.getContext('2d');
        if (!ctx) return;

        if (!Array.isArray(duplicateGroups) || duplicateGroups.length === 0) return;

        const labels = duplicateGroups.map((_, i) => `Grupo #${i + 1}`);
        const data = duplicateGroups.map(g => (g && g.count) || 0);
        const colors = duplicateGroups.map(g => {
            const cnt = (g && g.count) || 0;
            return cnt > 3 ? '#ef4444' : cnt > 2 ? '#f59e0b' : '#3b82f6';
        });

        dupChartInstance = new Chart(ctx, {
            type: 'bar',
            data: {
                labels: labels,
                datasets: [{
                    label: 'Repeticiones',
                    data: data,
                    backgroundColor: colors,
                    borderColor: colors.map(c => c),
                    borderWidth: 1,
                    borderRadius: 4
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: true,
                plugins: {
                    legend: { display: false },
                    tooltip: {
                        callbacks: {
                            label: (ctx) => `${ctx.raw} repeticiones`
                        }
                    }
                },
                scales: {
                    y: {
                        beginAtZero: true,
                        ticks: {
                            stepSize: 1,
                            color: '#9ca3af'
                        },
                        grid: { color: 'rgba(255,255,255,0.05)' }
                    },
                    x: {
                        ticks: {
                            color: '#9ca3af',
                            maxRotation: 45
                        },
                        grid: { display: false }
                    }
                }
            }
        });
    } catch (e) { console.warn('renderChart error:', e); }
}

// ========== OPEN ADD DOC ==========
function openAddDoc() {
    try {
        const input = document.createElement('input');
        input.type = 'file';
        input.accept = '.docx,.odt,.txt,.pdf';
        input.style.display = 'none';
        document.body.appendChild(input);
        input.addEventListener('change', async (e) => {
            try {
                if (e.target.files && e.target.files.length > 0) {
                    const file = e.target.files[0];
                    const name = file.name;
                    const ext = name.substring(name.lastIndexOf('.')).toLowerCase();
                    
                    if (multiDocs.length === 0) {
                        multiDocs.push({
                            paragraphs: JSON.parse(JSON.stringify(paragraphs)),
                            fileName: currentFileName,
                            fileBytes: currentFileBytes,
                            fileType: originalFileType
                        });
                    }
                    
                    showLoading('Agregando documento...');
                    
                    try {
                        await new Promise((resolve, reject) => {
                            window.__onAddDocComplete = function() {
                                try {
                                    multiDocs.push({
                                        paragraphs: JSON.parse(JSON.stringify(paragraphs)),
                                        fileName: name,
                                        fileBytes: file.size,
                                        fileType: ext.replace('.', '')
                                    });
                                    resolve();
                                } catch (ex) { reject(ex); }
                            };
                            handleFile(file);
                        });
                    } finally {
                        delete window.__onAddDocComplete;
                    }
                    
                    mergeAllDocuments();
                    hideLoading();
                }
                try { document.body.removeChild(input); } catch (e) {}
            } catch (ex) {
                console.warn('Error in addDoc change handler:', ex);
                hideLoading();
                try { document.body.removeChild(input); } catch (e) {}
            }
        });
        input.click();
    } catch (ex) { console.warn('Error openAddDoc:', ex); }
}

window.openAddDoc = openAddDoc;

function mergeAllDocuments() {
    try {
        if (!Array.isArray(multiDocs) || multiDocs.length <= 1) return;
        
        isMultiDocMode = true;
        
        const allParas = [];
        multiDocs.forEach((doc, docIdx) => {
            if (!doc || !Array.isArray(doc.paragraphs)) return;
            doc.paragraphs.forEach((p, pIdx) => {
                if (!p) return;
                allParas.push({
                    ...p,
                    sourceDoc: docIdx,
                    sourceFileName: doc.fileName || '',
                    originalDocIndex: pIdx
                });
            });
        });
        
        paragraphs = allParas;
        currentFileName = multiDocs.map(d => d.fileName || '').filter(Boolean).join(' + ');
        
        if (activeFileName) activeFileName.textContent = currentFileName;
        setSidebarFileName(currentFileName);
        
        pushUndoState();
        analyzeAndRender();
    } catch (ex) { console.warn('Error mergeAllDocuments:', ex); }
}

// ========== EXPORT HTML REPORT ==========
function exportHtmlReport() {
    try {
        if (!Array.isArray(duplicateGroups) || duplicateGroups.length === 0) return;

        const dateStr = new Date().toLocaleString();
        let groupsHtml = '';
        duplicateGroups.forEach((g, i) => {
            if (!g) return;
            groupsHtml += [
                '<div class="group-card">',
                    '<div class="group-header" onclick="this.parentElement.classList.toggle(\'expanded\')">',
                        '<span class="group-badge">Repetido ' + (g.count || 0) + 'x</span>',
                        '<span class="group-meta">' + (g.wordCount || 0) + ' palabras</span>',
                    '</div>',
                    '<div class="group-body">',
                        '<div class="group-text">' + escapeHtml(g.text || '') + '</div>',
                        '<div class="group-occs">Ocurrencias: ' + (Array.isArray(g.indices) ? g.indices.map(idx => 'Párrafo #' + (idx + 1)).join(', ') : '') + '</div>',
                    '</div>',
                '</div>'
            ].join('');
        });

        const html = '<!DOCTYPE html>\n<html lang="es">\n<head>\n' +
            '<meta charset="UTF-8">\n<meta name="viewport" content="width=device-width, initial-scale=1.0">\n' +
            '<title>Reporte de Duplicados - ' + escapeHtml(currentFileName || '') + '</title>\n<style>\n' +
            '* { margin: 0; padding: 0; box-sizing: border-box; }\n' +
            'body { font-family: -apple-system, BlinkMacSystemFont, \'Segoe UI\', Roboto, sans-serif; background: #f1f5f9; color: #0f172a; padding: 40px; }\n' +
            '.container { max-width: 800px; margin: 0 auto; }\n' +
            'h1 { font-size: 1.5rem; margin-bottom: 8px; }\n' +
            '.meta { color: #64748b; font-size: 0.9rem; margin-bottom: 24px; }\n' +
            '.stats { display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin-bottom: 30px; }\n' +
            '.stat { background: white; border-radius: 8px; padding: 16px; text-align: center; box-shadow: 0 1px 3px rgba(0,0,0,0.08); }\n' +
            '.stat-value { font-size: 1.5rem; font-weight: 700; }\n' +
            '.stat-label { font-size: 0.75rem; color: #64748b; text-transform: uppercase; margin-top: 4px; }\n' +
            '.group-card { background: white; border-radius: 8px; margin-bottom: 12px; overflow: hidden; box-shadow: 0 1px 3px rgba(0,0,0,0.08); }\n' +
            '.group-header { padding: 12px 16px; display: flex; justify-content: space-between; align-items: center; cursor: pointer; background: #f8fafc; border-bottom: 1px solid #e2e8f0; }\n' +
            '.group-badge { font-size: 0.8rem; background: #fef3c7; color: #92400e; padding: 2px 8px; border-radius: 20px; font-weight: 600; }\n' +
            '.group-meta { font-size: 0.8rem; color: #64748b; }\n' +
            '.group-body { padding: 16px; display: none; }\n' +
            '.group-card.expanded .group-body { display: block; }\n' +
            '.group-text { font-size: 0.9rem; line-height: 1.6; padding: 12px; background: #f8fafc; border-radius: 6px; border-left: 3px solid #f59e0b; margin-bottom: 10px; }\n' +
            '.group-occs { font-size: 0.8rem; color: #64748b; }\n' +
            '@media (max-width: 600px) { .stats { grid-template-columns: repeat(2, 1fr); } body { padding: 20px; } }\n' +
            '</style>\n</head>\n<body>\n<div class="container">\n' +
            '<h1>📋 Reporte de Párrafos Duplicados</h1>\n' +
            '<div class="meta">Archivo: ' + escapeHtml(currentFileName || '') + ' • Fecha: ' + dateStr + '</div>\n' +
            '<div class="stats">\n' +
            '<div class="stat"><div class="stat-value">' + (Array.isArray(paragraphs) ? paragraphs.length : 0) + '</div><div class="stat-label">Párrafos</div></div>\n' +
            '<div class="stat"><div class="stat-value">' + (Array.isArray(duplicateGroups) ? duplicateGroups.length : 0) + '</div><div class="stat-label">Grupos Dup.</div></div>\n' +
            '<div class="stat"><div class="stat-value">' + countDupParagraphs() + '</div><div class="stat-label">Párrafos Dup.</div></div>\n' +
            '<div class="stat"><div class="stat-value">' + (Array.isArray(paragraphs) && paragraphs.length > 0 ? Math.round(countDupParagraphs() / paragraphs.length * 100) : 0) + '%</div><div class="stat-label">Tasa Dup.</div></div>\n' +
            '</div>\n' + groupsHtml +
            '<div style="text-align:center; margin-top:30px; font-size:0.8rem; color:#94a3b8;">Generado por DupliCheck • ' + dateStr + '</div>\n' +
            '</div>\n</body>\n</html>';

        const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
        const link = document.createElement('a');
        link.href = URL.createObjectURL(blob);
        link.download = 'reporte_duplicados_' + (currentFileName || 'documento').replace(/\.[^/.]+$/, '') + '.html';
        link.click();
    } catch (ex) { console.warn('Error exportHtmlReport:', ex); }
}

function countDupParagraphs() {
    const counted = new Set();
    duplicateGroups.forEach(g => g.indices.forEach(idx => counted.add(idx)));
    return counted.size;
}

// ========== N-GRAM MATCHING ==========
function ngramSimilarity(textA, textB, n = 3) {
    const wordsA = normalizeText(textA).split(/\s+/).filter(w => w.length > 0);
    const wordsB = normalizeText(textB).split(/\s+/).filter(w => w.length > 0);
    if (wordsA.length === 0 || wordsB.length === 0) return 0;
    if (wordsA.length < n || wordsB.length < n) {
        // Fall back to word set similarity for short texts
        return wordSetSimilarity(textA, textB);
    }

    const ngramsA = new Set();
    const ngramsB = new Set();

    for (let i = 0; i <= wordsA.length - n; i++) {
        ngramsA.add(wordsA.slice(i, i + n).join(' '));
    }
    for (let i = 0; i <= wordsB.length - n; i++) {
        ngramsB.add(wordsB.slice(i, i + n).join(' '));
    }

    let intersection = 0;
    for (const gram of ngramsA) {
        if (ngramsB.has(gram)) intersection++;
    }
    const union = new Set([...ngramsA, ...ngramsB]).size;
    return union > 0 ? intersection / union : 0;
}

// Initialize Theme
function initTheme() {
    try {
        const savedTheme = localStorage.getItem("theme");
        if (savedTheme === "light") {
            document.body?.classList.add("light-theme");
        } else if (savedTheme === "dark") {
            document.body?.classList.remove("light-theme");
        } else {
            const prefersLight = window.matchMedia('(prefers-color-scheme: light)').matches;
            if (prefersLight) {
                document.body?.classList.add("light-theme");
            } else {
                document.body?.classList.remove("light-theme");
            }
        }
    } catch (ex) { console.warn('Error initTheme:', ex); }
}
try { initTheme(); } catch (e) { console.warn('initTheme failed:', e); }

// Live theme follow system preference
(function initThemeAuto() {
    try {
        const mq = window.matchMedia('(prefers-color-scheme: light)');
        mq.addEventListener('change', function(e) {
            try {
                const savedTheme = localStorage.getItem("theme");
                if (savedTheme) return;
                if (e.matches) {
                    document.body?.classList.add("light-theme");
                } else {
                    document.body?.classList.remove("light-theme");
                }
            } catch (ex) { console.warn('Error theme change listener:', ex); }
        });
    } catch (ex) { console.warn('Error initThemeAuto:', ex); }
})();

themeToggleBtn?.addEventListener("click", () => {
    try {
        document.body?.classList.toggle("light-theme");
        const isLight = document.body?.classList.contains("light-theme");
        localStorage.setItem("theme", isLight ? "light" : "dark");
    } catch (ex) { console.warn('Error theme toggle:', ex); }
});

// Setup Lucide Icons (non-fatal if CDN fails)
try { lucide.createIcons(); } catch (e) { console.warn('Lucide icons not available:', e); }

// ========== INTERSECTION OBSERVER — SCROLL REVEAL ==========
function initScrollReveal() {
    const revealEls = document.querySelectorAll('.feature-card, .widget');
    if (revealEls.length === 0) return;

    const observer = new IntersectionObserver((entries) => {
        entries.forEach(entry => {
            if (entry.isIntersecting) {
                entry.target.classList.add('visible');
                observer.unobserve(entry.target);
            }
        });
    }, {
        threshold: 0.15,
        rootMargin: '0px 0px -40px 0px'
    });

    revealEls.forEach(el => observer.observe(el));
}

initScrollReveal();

try { populateLanguageOptions(); } catch (e) { console.warn('populateLanguageOptions failed:', e); }
try { updateTranslationUI(); } catch (e) { console.warn('updateTranslationUI failed:', e); }

viewerModeSelect?.addEventListener('change', (e) => {
    try {
        viewerMode = e.target.value || 'full';
        if (viewerMode === 'reading') {
            if (!document.body.classList.contains('reading-mode')) toggleReadingMode();
        } else {
            if (document.body.classList.contains('reading-mode')) toggleReadingMode();
        }
        renderDocumentViewer();
        try { updateStatusBar(); } catch (ex) {}
    } catch (ex) {
        console.error('Error al cambiar modo de visualización:', ex);
    }
});

// Initialize upload handlers immediately (DOM elements are ready since script loads at end of body)
selectFileBtn?.addEventListener('click', (ev) => {
    ev.preventDefault();
    fileInput?.click();
});

fileInput?.addEventListener('change', (e) => {
    try {
        if (e.target.files && e.target.files.length > 0) {
            handleFile(e.target.files[0]);
        }
    } catch (ex) { console.warn('Error fileInput change:', ex); }
});

const onDragOver = (e) => {
    try {
        if (e) e.preventDefault();
        if (e && e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
        dropZone?.classList.add('dragover');
    } catch (ex) { /* ignore */ }
};
const onDragLeave = (e) => {
    try { dropZone?.classList.remove('dragover'); } catch (ex) {}
};
const onDrop = (e) => {
    try {
        if (e) e.preventDefault();
        dropZone?.classList.remove('dragover');
        const dt = e.dataTransfer;
        if (!dt) return;
        let files = dt.files && dt.files.length ? dt.files : null;
        if (!files && dt.items) {
            files = Array.from(dt.items).filter(i => i.kind === 'file').map(i => i.getAsFile()).filter(Boolean);
        }
        if (files && files.length > 0) {
            handleFile(files[0]);
        }
    } catch (ex) { console.warn('Error onDrop:', ex); }
};

dropZone?.addEventListener('dragover', onDragOver);
dropZone?.addEventListener('dragenter', onDragOver);
dropZone?.addEventListener('dragleave', onDragLeave);
dropZone?.addEventListener('drop', onDrop);

translateBtn?.addEventListener('click', (e) => { try { translateDocument(); } catch (ex) { console.warn('Error translate:', ex); } });
restoreLanguageBtn?.addEventListener('click', (e) => { try { restoreDocumentLanguage(); } catch (ex) { console.warn('Error restore language:', ex); } });

// Sidebar navigation
const sidebarItems = document.querySelectorAll('.sidebar-item');
const sidebarEl = document.getElementById('analysisSidebar');
const sidebarToggle = document.getElementById('sidebarToggle');
const sidebarMinimize = document.getElementById('sidebarMinimize');
const sidebarFileName = document.getElementById('sidebarFileName');
const sidebarFileNameWidget = document.getElementById('sidebarFileNameWidget');

function setSidebarFileName(name) {
    if (sidebarFileName) sidebarFileName.textContent = name;
    if (sidebarFileNameWidget) sidebarFileNameWidget.textContent = name;
}

function switchView(viewId) {
    try {
        if (!viewId) return;
        document.querySelectorAll('.analysis-view').forEach(v => v.classList.remove('active'));
        document.querySelectorAll('.sidebar-item').forEach(i => i.classList.remove('active'));
        const target = document.getElementById('view-' + viewId);
        if (target) target.classList.add('active');
        const item = document.querySelector('.sidebar-item[data-view="' + viewId + '"]');
        if (item) item.classList.add('active');
    } catch (ex) { console.warn('Error switchView:', ex); }
}

sidebarItems?.forEach(item => {
    item.addEventListener('click', () => {
        try {
            switchView(item.dataset.view);
            if (window.innerWidth <= 768) {
                sidebarEl?.classList.remove('open');
            }
        } catch (ex) { console.warn('Error sidebar click:', ex); }
    });
});

sidebarMinimize?.addEventListener('click', () => {
    sidebarEl?.classList.toggle('minimized');
});

sidebarToggle?.addEventListener('click', () => {
    sidebarEl?.classList.toggle('open');
});

function showLanding() {
    try {
        if (!heroSection || !featuresSection) {
            // Emergency: show a simple fallback message
            const body = document.body;
            if (body) {
                var msg = document.getElementById('emergencyMsg');
                if (!msg) {
                    msg = document.createElement('div');
                    msg.id = 'emergencyMsg';
                    msg.style.cssText = 'padding:40px;text-align:center;font-family:sans-serif;color:#3A3028;background:#FAF6F0;min-height:100vh;';
                    msg.innerHTML = '<h1 style="font-size:1.5rem;margin-bottom:12px;">DupliCheck</h1><p>La p&aacute;gina de inicio no est&aacute; disponible. Usa el bot&oacute;n de inicio o recarga la p&aacute;gina.</p>';
                    body.prepend(msg);
                }
            }
        }
        if (heroSection) heroSection.style.display = '';
        if (featuresSection) featuresSection.style.display = '';
        if (toolSection) toolSection.style.display = 'none';
        // Extra safety: ensure body is not hidden
        if (document.body && document.body.style.display === 'none') {
            document.body.style.display = '';
        }
    } catch (ex) { console.warn('Error en showLanding:', ex); }
}

function showAppWorkspace() {
    if (heroSection) heroSection.style.display = 'none';
    if (featuresSection) featuresSection.style.display = 'none';
    if (toolSection) toolSection.style.display = '';
}

// ========== GO HOME ==========
function goHome() {
    try {
        showLanding();
        try { document.body.classList.remove('reading-mode'); } catch (e) {}
        try { workspaceGrid.style.display = 'none'; } catch (e) {}
        try { emptyState.style.display = ''; } catch (e) {}
        document.querySelectorAll('.analysis-view').forEach(v => v.classList.remove('active'));
        document.querySelectorAll('.sidebar-item').forEach(i => i.classList.remove('active'));
        try { reanalyzeBtn.disabled = true; } catch (e) {}
        setSidebarFileName('—');
        try { activeFileName.textContent = ''; } catch (e) {}
        try { addDocBtn.style.display = 'none'; } catch (e) {}
        try { if (statusBar) statusBar.style.display = 'none'; } catch (e) {}
        // Don't remove session — keep it so back navigation can restore if needed
        try { sessionStorage.setItem('_dc_home', 'true'); } catch (e) {}
        try {
            if (window.innerWidth <= 768) {
                sidebarEl?.classList.remove('open');
            }
        } catch (e) {}
        // Final safety: force body to be visible
        try {
            if (document.body) document.body.style.visibility = 'visible';
        } catch (e) {}
        // Update nav link active state
        document.querySelectorAll('.nav-link').forEach(l => l.classList.remove('active'));
        const inicioLink = document.querySelector('.nav-link:first-child');
        if (inicioLink) inicioLink.classList.add('active');
    } catch (ex) { console.warn('Error goHome:', ex); }
}

document.getElementById('homeBtn')?.addEventListener('click', goHome);
document.getElementById('homeInlineBtn')?.addEventListener('click', goHome);
document.getElementById('logoArea')?.addEventListener('click', goHome);

// Citation pattern detection (APA/MLA and common formats)
function hasCitation(text) {
    const patterns = [
        /\([^)]*\d{4}[^)]*\)/,       // (Author, 2020) or (Author et al., 2020, p. 15)
        /\[[\w\s,.;]+\d{4}[\w\s,.;]*?\]/,  // [Author, 2020]
        /\b(?:pp?\.\s*\d+|pág\.\s*\d+)/i,   // p. 15, pp. 15-20, pág. 15
        /\(citado\s+(?:en|por)\s+[^)]+\)/i, // (citado en ...)
    ];
    return patterns.some(r => r.test(text));
}

// Analysis & Detection Algorithm
function analyzeAndRender() {
    const onlyCitations = citationsOnlyInput?.checked || false;
    showLoading(onlyCitations ? "Detectando citas duplicadas..." : "Detectando párrafos duplicados...");

    const minWords = parseInt(minWordsInput.value) || 5;
    const matchMode = matchModeSelect.value;
    const similarityThreshold = parseInt(similarityThresholdInput?.value || 75) / 100;

    // Group duplicates
    const groups = {};

    paragraphs.forEach((p, idx) => {
        if (onlyCitations && !hasCitation(p.text)) return;
        const words = countWords(p.text);
        if (words < minWords) return;

        if (matchMode === 'fuzzy' || matchMode === 'ngram') {
            return; // We'll handle fuzzy/ngram differently below
        }

        const key = matchMode === 'exact' ? p.text : normalizeText(p.text);
        if (!key) return;

        if (!groups[key]) {
            groups[key] = [];
        }
        groups[key].push(idx);
    });

    if (matchMode === 'fuzzy' || matchMode === 'ngram') {
        // Pairwise matching
        duplicateGroups = [];
        const used = new Set();
        const simFunc = matchMode === 'ngram' ? ngramSimilarity : wordSetSimilarity;

        for (let i = 0; i < paragraphs.length; i++) {
            if (used.has(i)) continue;
            if (onlyCitations && !hasCitation(paragraphs[i].text)) continue;
            if (countWords(paragraphs[i].text) < minWords) continue;
            if (!normalizeText(paragraphs[i].text)) continue;

            const cluster = [i];

            for (let j = i + 1; j < paragraphs.length; j++) {
                if (used.has(j)) continue;
                if (onlyCitations && !hasCitation(paragraphs[j].text)) continue;
                if (countWords(paragraphs[j].text) < minWords) continue;
                if (!normalizeText(paragraphs[j].text)) continue;

                const sim = simFunc(paragraphs[i].text, paragraphs[j].text);
                if (sim >= similarityThreshold) {
                    cluster.push(j);
                }
            }

            if (cluster.length > 1) {
                cluster.forEach(idx => used.add(idx));
                const simValues = cluster.map((idx, pos) => ({
                    idx,
                    sim: pos === 0 ? 1 : simFunc(paragraphs[cluster[0]].text, paragraphs[idx].text)
                }));
                const avgSim = simValues.length > 1
                    ? simValues.filter(s => s.sim < 1).reduce((sum, s) => sum + s.sim, 0) / (simValues.length - 1)
                    : 1;
                duplicateGroups.push({
                    key: normalizeText(paragraphs[i].text),
                    indices: cluster,
                    text: paragraphs[cluster[0]].text,
                    count: cluster.length,
                    wordCount: countWords(paragraphs[cluster[0]].text),
                    similarity: Math.round(avgSim * 100) / 100,
                    similarities: simValues
                });
            }
        }
    } else {
        // Filter out groups with only one paragraph (non-duplicates)
        duplicateGroups = [];
        for (const key in groups) {
            if (groups[key].length > 1) {
                duplicateGroups.push({
                    key: key,
                    indices: groups[key],
                    text: paragraphs[groups[key][0]].text,
                    count: groups[key].length,
                    wordCount: countWords(paragraphs[groups[key][0]].text)
                });
            }
        }
    }

    // Sort groups: most repeated first, then by word count, then by first occurrence
    duplicateGroups.sort((a, b) => {
        if (b.count !== a.count) return b.count - a.count;
        if (b.wordCount !== a.wordCount) return b.wordCount - a.wordCount;
        return a.indices[0] - b.indices[0];
    });

    // Render Results
    try { renderStats(); } catch (e) { console.warn('renderStats failed:', e); }
    try { renderDuplicatesList(); } catch (e) { console.warn('renderDuplicatesList failed:', e); }
    try { renderDocumentViewer(); } catch (e) { console.warn('renderDocumentViewer failed:', e); }
    try { renderChart(); } catch (e) { console.warn('renderChart failed:', e); }
    try { renderHeatMap(); } catch (e) { console.warn('renderHeatMap failed:', e); }
    try { updateStatusBar(); } catch (e) { console.warn('updateStatusBar failed:', e); }

    // Update Layout states
    showAppWorkspace();
    try { emptyState.style.display = 'none'; } catch (e) {}
    try { workspaceGrid.style.display = 'flex'; } catch (e) {}
    try { reanalyzeBtn.disabled = false; } catch (e) {}
    try { updateTranslationUI(); } catch (e) {}
    try { switchView('viewer'); } catch (e) {}
    if (statusBar) statusBar.style.display = 'flex';

    hideLoading();

    // Save session
    saveSession();

    // Send notification
    if (!dndEnabled) {
        requestNotificationPermission();
        const dupCount = duplicateGroups.length;
        if (dupCount > 0) {
            sendNotification('Análisis completado',
                `Se encontraron ${dupCount} grupo${dupCount !== 1 ? 's' : ''} de párrafos duplicados en "${currentFileName}".`);
        } else {
            sendNotification('Análisis completado', 'No se encontraron párrafos duplicados. ¡Documento limpio!');
        }
    }

    // Play chime
    if (soundEnabled) {
        try { playChime(); } catch (e) { console.warn('playChime failed:', e); }
    }

    // Update showDiffBtn visibility
    if (showDiffBtn) {
        showDiffBtn.style.display = 'none';
    }
    
    // Show addDocBtn after analysis
    if (addDocBtn) {
        addDocBtn.style.display = 'inline-flex';
    }
}

// Show/hide similarity threshold based on match mode
function updateMatchModeVisibility() {
    try {
        if (similarityThresholdGroup) {
            similarityThresholdGroup.style.display = (matchModeSelect?.value === 'fuzzy' || matchModeSelect?.value === 'ngram') ? 'block' : 'none';
        }
    } catch (ex) { console.warn('Error updateMatchModeVisibility:', ex); }
}

matchModeSelect?.addEventListener('change', updateMatchModeVisibility);
updateMatchModeVisibility();

similarityThresholdInput?.addEventListener('input', () => {
    try {
        if (similarityThresholdValue && similarityThresholdInput) {
            similarityThresholdValue.textContent = similarityThresholdInput.value + '%';
        }
    } catch (ex) { /* ignore */ }
});

// Undo/Redo buttons
undoBtn?.addEventListener('click', undoAction);
redoBtn?.addEventListener('click', redoAction);
updateUndoRedoButtons();

// Search handlers
searchInput?.addEventListener('input', performSearch);
searchPrevBtn?.addEventListener('click', () => navigateSearch('prev'));
searchNextBtn?.addEventListener('click', () => navigateSearch('next'));

// Reading mode
readingModeBtn?.addEventListener('click', toggleReadingMode);

expandAllGroupsBtn?.addEventListener('click', () => {
    try {
        document.querySelectorAll('.duplicate-group-card').forEach(card => {
            try { card.classList.add('expanded'); } catch (e) {}
            const gIdx = parseInt((card.id || '').replace('dup-group-', ''));
            if (!isNaN(gIdx) && duplicateGroups && duplicateGroups[gIdx] && Array.isArray(duplicateGroups[gIdx].indices) && duplicateGroups[gIdx].indices.length > 0) {
                showOccurrenceContext(duplicateGroups[gIdx].indices[0], gIdx);
            }
        });
    } catch (ex) { console.warn('Error expandAllGroups:', ex); }
});

collapseAllGroupsBtn?.addEventListener('click', () => {
    try {
        document.querySelectorAll('.duplicate-group-card').forEach(card => {
            try { card.classList.remove('expanded'); } catch (e) {}
        });
    } catch (ex) { console.warn('Error collapseAllGroups:', ex); }
});

selectAllDuplicatesBtn?.addEventListener('click', () => {
    try {
        const dupIndices = new Set();
        if (Array.isArray(duplicateGroups)) {
            duplicateGroups.forEach(g => {
                if (g && Array.isArray(g.indices)) {
                    g.indices.forEach(idx => dupIndices.add(idx));
                }
            });
        }

        const allSelected = [...dupIndices].every(idx => selectedIndices && selectedIndices.has(idx));

        if (allSelected) {
            document.querySelectorAll('.p-checkbox').forEach(cb => { try { cb.checked = false; } catch (e) {} });
            document.querySelectorAll('.viewer-p').forEach(row => { try { row.classList.remove('selected-row'); } catch (e) {} });
            try { selectedIndices.clear(); } catch (e) {}
        } else {
            document.querySelectorAll('.p-checkbox').forEach(cb => { try { cb.checked = false; } catch (e) {} });
            document.querySelectorAll('.viewer-p').forEach(row => { try { row.classList.remove('selected-row'); } catch (e) {} });
            try { selectedIndices.clear(); } catch (e) {}

            dupIndices.forEach(idx => {
                try { selectedIndices.add(idx); } catch (e) {}
                try {
                    const cb = document.querySelector(`.p-checkbox[value="${idx}"]`);
                    if (cb) cb.checked = true;
                } catch (e) {}
                try {
                    const pRow = document.getElementById(`viewer-p-${idx}`);
                    if (pRow) pRow.classList.add('selected-row');
                } catch (e) {}
            });
        }

        updateSelectionBar();
    } catch (ex) { console.warn('Error selectAllDuplicates:', ex); }
});

// HTML Report export
exportHtmlReportBtn?.addEventListener('click', exportHtmlReport);
exportHtmlReportBtn2?.addEventListener('click', exportHtmlReport);

reanalyzeBtn?.addEventListener('click', () => {
    try {
        if (Array.isArray(paragraphs) && paragraphs.length > 0) {
            pushUndoState();
            analyzeAndRender();
        }
    } catch (ex) { console.warn('Error reanalyze:', ex); }
});

citationsOnlyInput?.addEventListener('change', () => {
    try {
        if (Array.isArray(paragraphs) && paragraphs.length > 0) {
            pushUndoState();
            analyzeAndRender();
        }
    } catch (ex) { console.warn('Error citationsOnly change:', ex); }
});

// ========== STATUS BAR ==========
function updateStatusBar() {
    try {
        if (!statusBar || !statusBarWords || !statusBarChars || !statusBarParas) return;
        if (!Array.isArray(paragraphs) || paragraphs.length === 0) {
            statusBar.style.display = 'none';
            return;
        }
        if (statusBar) statusBar.style.display = 'flex';
        const totalWords = paragraphs.reduce((sum, p) => sum + countWords(p.text), 0);
        const totalChars = paragraphs.reduce((sum, p) => sum + (p.text || '').length, 0);
        statusBarWords.textContent = 'Palabras: ' + totalWords.toLocaleString();
        statusBarChars.textContent = 'Caracteres: ' + totalChars.toLocaleString();
        statusBarParas.textContent = 'Párrafos: ' + paragraphs.length;
    } catch (ex) { console.warn('Error updateStatusBar:', ex); }
}

// ========== DELETE ALL DUPLICATES ==========
function deleteAllDuplicates() {
    try {
        if (!Array.isArray(duplicateGroups) || duplicateGroups.length === 0) return;
        if (typeof pushUndoState === 'function') pushUndoState();

        const allIndices = new Set();
        duplicateGroups.forEach(g => {
            if (g && Array.isArray(g.indices) && g.indices.length > 1) {
                g.indices.slice(1).forEach(idx => allIndices.add(idx));
            }
        });
        const indicesToDelete = [...allIndices].sort((a, b) => b - a);
        indicesToDelete.forEach(idx => {
            const el = document.getElementById(`viewer-p-${idx}`);
            if (el) el.classList.add('deleting');
        });
        setTimeout(() => {
            try {
                indicesToDelete.forEach(idx => removeParagraphAtIndex(idx));
                analyzeAndRender();
            } catch (ex) { console.warn('Error in deleteAllDuplicates timeout:', ex); }
        }, 400);
    } catch (ex) { console.warn('Error deleteAllDuplicates:', ex); }
}

// ========== COPY TO CLIPBOARD ==========
function copyDocumentToClipboard() {
    try {
        if (!Array.isArray(paragraphs) || paragraphs.length === 0) return;
        const text = paragraphs.map(p => p.text).join('\n\n');
        navigator.clipboard.writeText(text).then(() => {
            if (copyDocBtn) {
                const original = copyDocBtn.innerHTML;
                copyDocBtn.innerHTML = '<i data-lucide="check" style="width:14px;height:14px;"></i>';
                copyDocBtn.style.color = 'var(--color-success)';
                try { if (typeof lucide !== 'undefined') lucide.createIcons(); } catch (e) {}
                setTimeout(() => {
                    copyDocBtn.innerHTML = original;
                    copyDocBtn.style.color = '';
                    try { if (typeof lucide !== 'undefined') lucide.createIcons(); } catch (e) {}
                }, 2000);
            }
        }).catch(() => {
            // Fallback
            const ta = document.createElement('textarea');
            ta.value = text;
            document.body.appendChild(ta);
            ta.select();
            document.execCommand('copy');
            document.body.removeChild(ta);
        });
    } catch (ex) { console.warn('Error copyDocumentToClipboard:', ex); }
}

// ========== EXPORT CSV ==========
function exportCsv() {
    try {
        if (!Array.isArray(paragraphs) || paragraphs.length === 0) return;
        const BOM = '\uFEFF';
        let csv = BOM + 'Párrafo#,Tipo,Palabras,Es_Duplicado,Grupo#,Texto\n';
        const dupMap = {};
        if (Array.isArray(duplicateGroups)) {
            duplicateGroups.forEach((g, gIdx) => {
                if (g && Array.isArray(g.indices)) {
                    g.indices.forEach(idx => { dupMap[idx] = gIdx + 1; });
                }
            });
        }
        paragraphs.forEach((p, idx) => {
            const type = p.type || 'paragraph';
            const words = countWords(p.text);
            const isDup = dupMap[idx] !== undefined ? 'Sí' : 'No';
            const groupNum = dupMap[idx] || '';
            const text = (p.text || '').replace(/"/g, '""');
            csv += `${idx + 1},"${type}",${words},"${isDup}","${groupNum}","${text}"\n`;
        });
        const blob = new Blob([csv], { type: 'text/csv;charset=utf-8' });
        const link = document.createElement('a');
        link.href = URL.createObjectURL(blob);
        link.download = (currentFileName || 'documento').replace(/\.[^/.]+$/, '') + '_metadatos.csv';
        link.click();
    } catch (ex) { console.warn('Error exportCsv:', ex); }
}

// ========== HEAT MAP ==========
function renderHeatMap() {
    try {
        if (!heatMapGrid) return;
        if (!Array.isArray(paragraphs) || paragraphs.length === 0) {
            heatMapGrid.innerHTML = '';
            return;
        }
        const dupCountMap = {};
        if (Array.isArray(duplicateGroups)) {
            duplicateGroups.forEach(g => {
                if (g && Array.isArray(g.indices) && g.count > 1) {
                    g.indices.forEach(idx => { dupCountMap[idx] = g.count; });
                }
            });
        }
        let html = '';
        paragraphs.forEach((_, idx) => {
            const count = dupCountMap[idx] || 0;
            let cls = 'heat-unique';
            if (count >= 4) cls = 'heat-high';
            else if (count >= 2) cls = 'heat-medium';
            else if (count > 0) cls = 'heat-low';
            const title = count > 0 ? `Párrafo ${idx + 1} — ${count} repeticiones` : `Párrafo ${idx + 1} — Único`;
            html += `<div class="heat-map-block ${cls}" title="${title}" data-idx="${idx}"></div>`;
        });
        heatMapGrid.innerHTML = html;
        heatMapGrid.querySelectorAll('.heat-map-block').forEach(block => {
            block.addEventListener('click', function() {
                const idx = parseInt(this.dataset.idx);
                if (!isNaN(idx)) {
                    switchView('viewer');
                    const el = document.getElementById(`viewer-p-${idx}`);
                    if (el) el.scrollIntoView({ behavior: 'smooth', block: 'center' });
                }
            });
        });
    } catch (ex) { console.warn('Error renderHeatMap:', ex); }
}

// ========== PRINT ==========
function printDocument() {
    try {
        window.print();
    } catch (ex) { console.warn('Error printDocument:', ex); }
}

// ========== PARAGRAPH COMMENTS ==========
function toggleComment(idx) {
    try {
        const el = document.getElementById(`viewer-p-${idx}`);
        if (!el) return;
        let commentArea = el.querySelector('.comment-inline');
        if (commentArea) {
            if (commentArea.style.display === 'block') {
                const val = commentArea.value.trim();
                if (val) {
                    paragraphComments[idx] = val;
                } else {
                    delete paragraphComments[idx];
                }
                commentArea.style.display = 'none';
            } else {
                commentArea.value = paragraphComments[idx] || '';
                commentArea.style.display = 'block';
                commentArea.focus();
            }
        } else {
            commentArea = document.createElement('textarea');
            commentArea.className = 'comment-inline';
            commentArea.placeholder = 'Añade un comentario...';
            commentArea.value = paragraphComments[idx] || '';
            commentArea.style.display = 'block';
            commentArea.addEventListener('blur', function() {
                const val = this.value.trim();
                if (val) {
                    paragraphComments[idx] = val;
                } else {
                    delete paragraphComments[idx];
                }
                updateCommentBadge(idx);
            });
            el.appendChild(commentArea);
            commentArea.focus();
        }
        updateCommentBadge(idx);
    } catch (ex) { console.warn('Error toggleComment:', ex); }
}

function updateCommentBadge(idx) {
    try {
        const btn = document.querySelector(`.comment-btn[data-idx="${idx}"]`);
        if (!btn) return;
        if (paragraphComments[idx]) {
            btn.classList.add('has-comment');
            btn.title = 'Editar comentario';
        } else {
            btn.classList.remove('has-comment');
            btn.title = 'Añadir comentario';
        }
    } catch (ex) { console.warn('Error updateCommentBadge:', ex); }
}

// ========== VERSION HISTORY ==========
function saveVersion(name) {
    try {
        if (!Array.isArray(paragraphs) || paragraphs.length === 0) return;
        const label = name || 'Versión ' + (versionHistory.length + 1);
        versionHistory.push({
            name: label,
            paragraphs: JSON.parse(JSON.stringify(paragraphs)),
            timestamp: new Date().toLocaleString()
        });
        renderVersions();
        if (saveVersionBtn) {
            const original = saveVersionBtn.innerHTML;
            saveVersionBtn.innerHTML = '<i data-lucide="check" style="width:14px;height:14px;"></i>';
            saveVersionBtn.style.color = 'var(--color-success)';
            try { if (typeof lucide !== 'undefined') lucide.createIcons(); } catch (e) {}
            setTimeout(() => {
                saveVersionBtn.innerHTML = original;
                saveVersionBtn.style.color = '';
                try { if (typeof lucide !== 'undefined') lucide.createIcons(); } catch (e) {}
            }, 2000);
        }
    } catch (ex) { console.warn('Error saveVersion:', ex); }
}

function renderVersions() {
    try {
        if (!versionsList) return;
        if (!Array.isArray(versionHistory) || versionHistory.length === 0) {
            versionsList.innerHTML = '<p class="helper-text">No hay versiones guardadas aún.</p>';
            return;
        }
        let html = '';
        versionHistory.forEach((v, idx) => {
            html += '<div class="version-item">' +
                '<div class="version-meta">' +
                    '<span class="version-name">' + escapeXml(v.name) + '</span>' +
                    '<span class="version-date">' + escapeXml(v.timestamp) + ' — ' + v.paragraphs.length + ' párrafos</span>' +
                '</div>' +
                '<div class="version-actions">' +
                    '<button class="btn btn-sm btn-primary" onclick="restoreVersion(' + idx + ')">Restaurar</button>' +
                '</div>' +
            '</div>';
        });
        versionsList.innerHTML = html;
    } catch (ex) { console.warn('Error renderVersions:', ex); }
}

window.restoreVersion = function(idx) {
    try {
        const v = versionHistory && versionHistory[idx];
        if (!v || !Array.isArray(v.paragraphs) || v.paragraphs.length === 0) return;
        if (typeof pushUndoState === 'function') pushUndoState();
        paragraphs = JSON.parse(JSON.stringify(v.paragraphs));
        analyzeAndRender();
        switchView('viewer');
    } catch (ex) { console.warn('Error restoreVersion:', ex); }
};

// ========== CHIME (Web Audio API) ==========
function playChime() {
    try {
        const ctx = new (window.AudioContext || window.webkitAudioContext)();
        const osc = ctx.createOscillator();
        const gain = ctx.createGain();
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.frequency.value = 880;
        osc.type = 'sine';
        gain.gain.setValueAtTime(0.3, ctx.currentTime);
        gain.gain.exponentialRampToValueAtTime(0.01, ctx.currentTime + 0.4);
        osc.start(ctx.currentTime);
        osc.stop(ctx.currentTime + 0.4);
        setTimeout(() => { try { ctx.close(); } catch (e) {} }, 500);
    } catch (ex) { console.warn('Error playChime:', ex); }
}

// ========== AUTO-SUMMARY ==========
function generateSummary() {
    try {
        if (!Array.isArray(paragraphs) || paragraphs.length === 0) return;
        const seen = new Set();
        const sentences = [];
        paragraphs.forEach(p => {
            const text = (p.text || '').trim();
            if (!text) return;
            const norm = normalizeText(text);
            if (seen.has(norm)) return;
            seen.add(norm);
            const firstSentence = text.split(/[.!?]+/).filter(s => s.trim().length > 0)[0];
            if (firstSentence) {
                sentences.push(firstSentence.trim() + '.');
            }
        });
        const summary = sentences.join(' ');
        if (summaryContent) summaryContent.textContent = summary || 'No se pudo generar un resumen.';
        if (summaryOverlay) summaryOverlay.classList.add('active');
        if (summaryContent) summaryContent.scrollTop = 0;
    } catch (ex) { console.warn('Error generateSummary:', ex); }
}

// ========== OPEN IN SERVICE ==========
function openInService(service) {
    try {
        if (!Array.isArray(paragraphs) || paragraphs.length === 0) return;
        const text = paragraphs.map(p => p.text).join('\n\n');
        navigator.clipboard.writeText(text).then(() => {
            const urls = {
                google: 'https://docs.google.com/document/create',
                word: 'https://office.live.com/start/Word.aspx'
            };
            const url = urls[service];
            if (url) window.open(url, '_blank');
            alert('Texto copiado al portapapeles. Pégalo en ' + (service === 'google' ? 'Google Docs' : 'Word Online') + '.');
        }).catch(() => {
            alert('No se pudo copiar al portapapeles. Copia el texto manualmente.');
        });
    } catch (ex) { console.warn('Error openInService:', ex); }
}

// ========== RESTORE SESSION ON LOAD ==========
if (restoreSession()) {
try {
        showAppWorkspace();
        activeFileName.textContent = currentFileName;
        setSidebarFileName(currentFileName);
        if (viewerModeSelect) viewerModeSelect.value = viewerMode;

        emptyState.style.display = 'none';
        workspaceGrid.style.display = 'flex';
        reanalyzeBtn.disabled = false;
        try { updateTranslationUI(); } catch (e) {}
        switchView('viewer');

        renderStats();
        renderDuplicatesList();
        renderDocumentViewer();
        renderChart();
        try { renderHeatMap(); } catch (e) {}
        try { updateStatusBar(); } catch (e) {}
        if (statusBar) statusBar.style.display = 'flex';

        localStorage.removeItem('duplicheck_restored');
    } catch (e) {
        console.warn('Session restoration failed:', e);
        showLanding();
        try { localStorage.removeItem(SESSION_KEY); } catch (ex) {}
    }
}

// ========== NAV LINKS: Funciones, Acerca de, Contacto ==========
document.querySelectorAll('.nav-link').forEach(link => {
    link.addEventListener('click', function(e) {
        e.preventDefault();
        const text = this.textContent.trim().toLowerCase();

        if (text === 'inicio') {
            goHome();
            // Update active state
            document.querySelectorAll('.nav-link').forEach(l => l.classList.remove('active'));
            this.classList.add('active');
        } else if (text === 'funciones') {
            // Open tutorial overlay
            const overlay = document.getElementById('tutorialOverlay');
            if (overlay) {
                overlay.classList.add('active');
                document.body.style.overflow = 'hidden';
                try { lucide.createIcons(); } catch (ex) {}
            }
            document.querySelectorAll('.nav-link').forEach(l => l.classList.remove('active'));
            this.classList.add('active');
        } else if (text === 'acerca de' || text === 'contacto') {
            // Open about overlay
            const overlay = document.getElementById('aboutOverlay');
            if (overlay) {
                overlay.classList.add('active');
                document.body.style.overflow = 'hidden';
                try { lucide.createIcons(); } catch (ex) {}
            }
            document.querySelectorAll('.nav-link').forEach(l => l.classList.remove('active'));
            this.classList.add('active');
        }
    });
});

// About overlay close
const aboutOverlay = document.getElementById('aboutOverlay');
const aboutCloseBtn = document.getElementById('aboutCloseBtn');

function closeAboutOverlay() {
    if (aboutOverlay) {
        aboutOverlay.classList.remove('active');
        document.body.style.overflow = '';
    }
}

if (aboutCloseBtn) {
    aboutCloseBtn.addEventListener('click', closeAboutOverlay);
}

if (aboutOverlay) {
    aboutOverlay.addEventListener('click', function(e) {
        if (e.target === this) {
            closeAboutOverlay();
        }
    });
}

// Tutorial overlay close
const tutorialOverlay = document.getElementById('tutorialOverlay');
const tutorialCloseBtn = document.getElementById('tutorialCloseBtn');

function closeTutorialOverlay() {
    if (tutorialOverlay) {
        tutorialOverlay.classList.remove('active');
        document.body.style.overflow = '';
    }
}

if (tutorialCloseBtn) {
    tutorialCloseBtn.addEventListener('click', closeTutorialOverlay);
}

if (tutorialOverlay) {
    tutorialOverlay.addEventListener('click', function(e) {
        if (e.target === this) {
            closeTutorialOverlay();
        }
    });
}

// ========== NEW BUTTON EVENT LISTENERS ==========

// Copy document
copyDocBtn?.addEventListener('click', copyDocumentToClipboard);

// Delete all duplicates
deleteAllDuplicatesBtn?.addEventListener('click', deleteAllDuplicates);

// Export CSV
exportCsvBtn?.addEventListener('click', exportCsv);

// Print
printDocBtn?.addEventListener('click', printDocument);

// Generate summary
generateSummaryBtn?.addEventListener('click', generateSummary);

// Summary modal close
summaryCloseBtn?.addEventListener('click', () => {
    try { summaryOverlay?.classList.remove('active'); } catch (ex) {}
});
summaryOverlay?.addEventListener('click', function(e) {
    if (e.target === this) {
        try { summaryOverlay?.classList.remove('active'); } catch (ex) {}
    }
});

// Copy summary
copySummaryBtn?.addEventListener('click', () => {
    try {
        const text = summaryContent?.textContent || '';
        if (text) {
            navigator.clipboard.writeText(text).catch(() => {});
        }
    } catch (ex) {}
});

// Save version buttons
saveVersionBtn?.addEventListener('click', () => saveVersion());
saveVersionSnapshotBtn?.addEventListener('click', () => {
    const name = prompt('Nombre para esta versión:', 'Versión ' + (versionHistory.length + 1));
    if (name !== null) saveVersion(name || 'Versión ' + (versionHistory.length + 1));
});

// Open in services
openGoogleDocsBtn?.addEventListener('click', () => openInService('google'));
openWordOnlineBtn?.addEventListener('click', () => openInService('word'));

// Sound toggle
soundEnabledInput?.addEventListener('change', function() {
    soundEnabled = this.checked;
    localStorage.setItem('duplicheck_sound', this.checked);
});

// DnD toggle
dndEnabledInput?.addEventListener('change', function() {
    dndEnabled = this.checked;
    localStorage.setItem('duplicheck_dnd', this.checked);
});

// Initialize toggle states from saved preferences
try {
    if (soundEnabledInput) soundEnabledInput.checked = soundEnabled;
    if (dndEnabledInput) dndEnabledInput.checked = dndEnabled;
} catch (ex) {}

// Auto-collapse sidebar on scroll
(function initSidebarAutoCollapse() {
    try {
        const viewerBody = document.querySelector('.viewer-body');
        if (!viewerBody) return;
        let wasAtTop = true;
        viewerBody.addEventListener('scroll', function() {
            try {
                const sidebar = document.getElementById('analysisSidebar');
                if (!sidebar) return;
                const scrollTop = this.scrollTop || 0;
                if (scrollTop > 50 && wasAtTop) {
                    sidebar.classList.add('minimized');
                    wasAtTop = false;
                } else if (scrollTop < 10 && !wasAtTop) {
                    sidebar.classList.remove('minimized');
                    wasAtTop = true;
                }
            } catch (ex) { console.warn('Error sidebar scroll:', ex); }
        });
    } catch (ex) { console.warn('Error initSidebarAutoCollapse:', ex); }
})();

// Update versions list when switching to versions view
document.querySelector('.sidebar-item[data-view="versions"]')?.addEventListener('click', function() {
    try { renderVersions(); } catch (e) {}
});

// Close with Escape key
document.addEventListener('keydown', function(e) {
    if (e.key === 'Escape') {
        closeAboutOverlay();
        closeTutorialOverlay();
        try { summaryOverlay?.classList.remove('active'); } catch (ex) {}
    }
});
