// Selection handlers for DupliCheck

function handleCheckboxChange(e) {
    if (!e || !e.target) return;
    try {
        const idx = parseInt(e.target.value);
        if (isNaN(idx)) return;
        const checked = e.target.checked;
        const pRow = document.getElementById(`viewer-p-${idx}`);

        if (checked) {
            selectedIndices.add(idx);
            if (pRow) pRow.classList.add('selected-row');
        } else {
            selectedIndices.delete(idx);
            if (pRow) pRow.classList.remove('selected-row');
        }

        updateSelectionBar();
    } catch (ex) {
        console.warn('Error en handleCheckboxChange:', ex);
    }
}

clearSelectionBtn?.addEventListener('click', () => {
    try {
        document.querySelectorAll('.p-checkbox').forEach(cb => cb.checked = false);
        document.querySelectorAll('.viewer-p').forEach(row => row.classList.remove('selected-row'));
        selectedIndices.clear();
        updateSelectionBar();
    } catch (ex) { console.warn('Error clearing selection:', ex); }
});

deleteSelectedBtn?.addEventListener('click', () => {
    try {
        if (selectedIndices.size === 0) return;
        if (typeof pushUndoState === 'function') pushUndoState();
        const indicesToDelete = Array.from(selectedIndices).sort((a, b) => b - a);
        indicesToDelete.forEach(idx => document.getElementById(`viewer-p-${idx}`)?.classList.add('deleting'));

        setTimeout(() => {
            try {
                indicesToDelete.forEach(idx => removeParagraphAtIndex(idx));
                analyzeAndRender();
            } catch (ex) { console.warn('Error deleting paragraphs:', ex); }
        }, 400);
    } catch (ex) { console.warn('Error in deleteSelected click:', ex); }
});
