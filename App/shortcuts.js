document.addEventListener('keydown', (e) => {
    const isMac = navigator.platform.includes('Mac');
    const mod = isMac ? e.metaKey : e.ctrlKey;

    if (mod && e.key === 'o') {
        e.preventDefault();
        fileInput?.click();
    }

    if (mod && e.key === 'e') {
        e.preventDefault();
        if (paragraphs.length > 0) {
            const cleanedText = paragraphs.map(p => p.text).join('\n\n');
            const blob = new Blob([cleanedText], { type: 'text/plain;charset=utf-8' });
            const link = document.createElement('a');
            link.href = URL.createObjectURL(blob);
            link.download = `${currentFileName.replace(/\.[^/.]+$/, '')}_limpio.txt`;
            link.click();
        }
    }

    // Ctrl+M: Export Markdown
    if (mod && e.key === 'm') {
        e.preventDefault();
        if (typeof exportMarkdown === 'function' && paragraphs.length > 0) {
            exportMarkdown();
        }
    }

    // Undo: Ctrl+Z
    if (mod && !e.shiftKey && e.key === 'z') {
        e.preventDefault();
        if (typeof undoAction === 'function') undoAction();
    }

    // Redo: Ctrl+Shift+Z
    if (mod && e.shiftKey && e.key === 'z') {
        e.preventDefault();
        if (typeof redoAction === 'function') redoAction();
    }

    if (e.key === 'Delete' || e.key === 'Backspace') {
        if (selectedIndices.size > 0 && !e.target.closest('input, select, textarea')) {
            e.preventDefault();
            if (typeof pushUndoState === 'function') pushUndoState();
            const indicesToDelete = Array.from(selectedIndices).sort((a, b) => b - a);
            indicesToDelete.forEach(idx => document.getElementById(`viewer-p-${idx}`)?.classList.add('deleting'));
            setTimeout(() => {
                indicesToDelete.forEach(idx => removeParagraphAtIndex(idx));
                analyzeAndRender();
            }, 400);
        }
    }

    if (e.key === 'r' && !e.target.closest('input, select, textarea')) {
        if (paragraphs.length > 0) {
            e.preventDefault();
            if (typeof pushUndoState === 'function') pushUndoState();
            analyzeAndRender();
        }
    }

    if (e.key === 'Escape') {
        if (selectedIndices.size > 0) {
            document.querySelectorAll('.p-checkbox').forEach(cb => cb.checked = false);
            document.querySelectorAll('.viewer-p').forEach(row => row.classList.remove('selected-row'));
            selectedIndices.clear();
            updateSelectionBar();
        }
    }

    if ((e.key === '?' || (mod && e.key === '/')) && !e.target.closest('input, select, textarea')) {
        e.preventDefault();
        const shortcutsItem = document.querySelector('.sidebar-item[data-view="shortcuts"]');
        if (shortcutsItem) {
            shortcutsItem.click();
        }
    }

    // Ctrl+F: Focus search
    if (mod && e.key === 'f') {
        e.preventDefault();
        const searchInput = document.getElementById('searchInput');
        if (searchInput) {
            searchInput.focus();
            searchInput.select();
        }
    }

    // Ctrl+Shift+R: Toggle reading mode
    if (mod && e.shiftKey && (e.key === 'r' || e.key === 'R')) {
        e.preventDefault();
        if (typeof toggleReadingMode === 'function') {
            toggleReadingMode();
        }
    }
});
