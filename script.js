document.addEventListener('DOMContentLoaded', () => {
    const dropZone = document.getElementById('drop-zone');
    const fileInput = document.getElementById('file-input');
    const selectBtn = document.getElementById('select-btn');
    const viewerContainer = document.getElementById('viewer-container');
    const tabsContainer = document.getElementById('tabs-container');
    const spreadsheetContainer = document.getElementById('spreadsheet-container');

    let workbook = null;

    // Trigger file selection
    selectBtn.addEventListener('click', () => fileInput.click());

    // File input change
    fileInput.addEventListener('change', (e) => {
        const file = e.target.files[0];
        if (file) handleFile(file);
    });

    // Drag and Drop handlers
    dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropZone.style.background = 'rgba(255, 255, 255, 0.15)';
    });

    dropZone.addEventListener('dragleave', () => {
        dropZone.style.background = 'rgba(255, 255, 255, 0.08)';
    });

    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropZone.style.background = 'rgba(255, 255, 255, 0.08)';
        const file = e.dataTransfer.files[0];
        if (file) handleFile(file);
    });

    function handleFile(file) {
        const reader = new FileReader();
        reader.onload = (e) => {
            const data = new Uint8Array(e.target.result);
            try {
                workbook = XLSX.read(data, { type: 'array' });
                renderWorkbook();
                viewerContainer.classList.remove('hidden');
            } catch (err) {
                alert('Error reading Excel file: ' + err.message);
            }
        };
        reader.readAsArrayBuffer(file);
    }

    function renderWorkbook() {
        tabsContainer.innerHTML = '';
        workbook.SheetNames.forEach((sheetName, index) => {
            const tab = document.createElement('div');
            tab.className = 'tab' + (index === 0 ? ' active' : '');
            tab.textContent = sheetName;
            tab.onclick = () => {
                document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
                tab.classList.add('active');
                renderSheet(sheetName);
            };
            tabsContainer.appendChild(tab);
        });

        // Initial render of first sheet
        renderSheet(workbook.SheetNames[0]);
    }

    function renderSheet(sheetName) {
        const worksheet = workbook.Sheets[sheetName];
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "" });

        if (jsonData.length === 0) {
            spreadsheetContainer.innerHTML = '<p style="padding: 2rem;">Sheet is empty</p>';
            return;
        }

        const table = document.createElement('table');

        // Find max columns to ensure grid consistency
        const maxCols = jsonData.reduce((max, row) => Math.max(max, row.length), 0);

        let completeRows = 0;
        let incompleteRows = 0;

        for (let rowIndex = 0; rowIndex < jsonData.length; rowIndex++) {
            const row = jsonData[rowIndex];

            // Check if the row is completely empty (all cells are empty strings or null/undefined)
            const isEmptyRow = row.every(cell => cell === "" || cell === null || cell === undefined);

            // If we find a completely empty row (after headers), stop rendering
            if (rowIndex > 0 && isEmptyRow) {
                break;
            }

            const tr = document.createElement('tr');

            // Normalize row length
            const fullRow = Array.from({ length: maxCols }, (_, i) => row[i] || "");

            let emptyCellCount = 0;
            fullRow.forEach((cell, cellIndex) => {
                const tag = rowIndex === 0 ? 'th' : 'td';
                const el = document.createElement(tag);
                el.textContent = cell;

                // Highlight empty cells
                if (cell === "" || cell === null || cell === undefined) {
                    emptyCellCount++;
                    el.classList.add('empty-cell');
                }

                tr.appendChild(el);
            });

            // If at least one empty cell (and not the header), highlight the whole row
            if (rowIndex > 0) {
                if (emptyCellCount > 0) {
                    tr.classList.add('multi-empty-row');
                    incompleteRows++;
                } else {
                    completeRows++;
                }
            }

            table.appendChild(tr);
        }

        // Update stats
        document.getElementById('complete-count').textContent = completeRows;
        document.getElementById('incomplete-count').textContent = incompleteRows;
        window.currentCompleteRows = completeRows; // Store globally for upload button
        window.currentIncompleteRowsData = []; // Reset for each sheet or file? The user said "missing celled rows".
        // Let's store headers and incomplete rows
        const headers = jsonData[0];
        const incompleteRowsData = [headers];

        // Re-calculate to populate incompleteRowsData for current sheet
        for (let i = 1; i < jsonData.length; i++) {
            const row = jsonData[i];
            const isEmptyRow = row.every(cell => cell === "" || cell === null || cell === undefined);
            if (isEmptyRow) break;
            const hasEmptyCell = row.some((cell, idx) => idx < maxCols && (cell === "" || cell === null || cell === undefined));
            if (hasEmptyCell) {
                incompleteRowsData.push(row);
            }
        }
        window.currentIncompleteRowsData = incompleteRowsData;

        spreadsheetContainer.innerHTML = '';
        spreadsheetContainer.appendChild(table);
    }

    // Modal logic
    const uploadBtn = document.getElementById('upload-db-btn');
    const modalOverlay = document.getElementById('modal-overlay');
    const closeModalBtn = document.getElementById('close-modal-btn');
    const modalRowsCount = document.getElementById('modal-rows-count');

    uploadBtn.addEventListener('click', () => {
        modalRowsCount.textContent = window.currentCompleteRows || 0;
        modalOverlay.classList.remove('hidden');
    });

    closeModalBtn.addEventListener('click', () => {
        modalOverlay.classList.add('hidden');
    });

    // Download Missing Entries logic (Styled with ExcelJS)
    const downloadMissingBtn = document.getElementById('download-missing-btn');
    downloadMissingBtn.addEventListener('click', async () => {
        if (!window.currentIncompleteRowsData || window.currentIncompleteRowsData.length <= 1) {
            alert('No missing entries found to download.');
            return;
        }

        const workbook = new ExcelJS.Workbook();
        const worksheet = workbook.addWorksheet('Missing Entries');

        // Add rows
        window.currentIncompleteRowsData.forEach((row, rowIndex) => {
            const excelRow = worksheet.addRow(row);

            // Highlight empty cells in red (skip header row)
            if (rowIndex > 0) {
                excelRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
                    if (!cell.value && cell.value !== 0) {
                        cell.fill = {
                            type: 'pattern',
                            pattern: 'solid',
                            fgColor: { argb: 'FFFFCCCC' } // Soft red background
                        };
                        cell.border = {
                            top: { style: 'thin', color: { argb: 'FFFF0000' } },
                            left: { style: 'thin', color: { argb: 'FFFF0000' } },
                            bottom: { style: 'thin', color: { argb: 'FFFF0000' } },
                            right: { style: 'thin', color: { argb: 'FFFF0000' } }
                        };
                    }
                });
            } else {
                // Style header
                excelRow.font = { bold: true, color: { argb: 'FFFFFFFF' } };
                excelRow.fill = {
                    type: 'pattern',
                    pattern: 'solid',
                    fgColor: { argb: 'FF2D3748' }
                };
            }
        });

        // Column widths
        worksheet.columns.forEach(column => {
            column.width = 20;
        });

        // Write and download
        const buffer = await workbook.xlsx.writeBuffer();
        const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        const url = window.URL.createObjectURL(blob);
        const anchor = document.createElement('a');
        anchor.href = url;
        anchor.download = 'missing_entries_highlighted.xlsx';
        anchor.click();
        window.URL.revokeObjectURL(url);
    });

    // Close on overlay click
    modalOverlay.addEventListener('click', (e) => {
        if (e.target === modalOverlay) {
            modalOverlay.classList.add('hidden');
        }
    });
});
