(() => {
    const status = document.getElementById('sheet-status');
    const actions = document.querySelectorAll('#sheet-actions button, #sheet-actions input');

    function setBusy(isBusy) {
        actions.forEach(action => { action.disabled = isBusy; });
    }

    async function getSpreadsheet() {
        const control = TXTextControl.TXSheetControl.getControl('spread');
        if (!control) {
            throw new Error('The spreadsheet has not been created yet.');
        }
        await control.ready;
        return control;
    }

    async function runAction(action) {
        setBusy(true);
        try {
            const control = await getSpreadsheet();
            await action(control);
        } catch (error) {
            status.textContent = error instanceof Error ? error.message : 'The operation failed.';
        } finally {
            setBusy(false);
        }
    }

    function showLoadResult(result) {
        status.textContent = result.warnings.length
            ? `Document loaded with ${result.warnings.length} conversion warning(s). See the console.`
            : 'Document loaded.';
        result.warnings.forEach(warning => console.warn(warning));
    }

    document.addEventListener('txsheetcontrolready', event => {
        if (event.target.id !== 'spread') {
            return;
        }
        const control = event.detail;
        control.workbook.sheets.at(0).cell('A1').setText('Hello from TX Sheet Control');
        status.textContent = 'Ready. Load a document or update the cells.';
        setBusy(false);
    });

    document.addEventListener('txsheetcontrolerror', event => {
        if (event.target.id === 'spread') {
            status.textContent = 'The editor could not start. Check the license and browser console.';
            setBusy(true);
        }
    });

    document.getElementById('load-template').addEventListener('click', event => {
        const url = event.currentTarget.dataset.url;
        runAction(async control => {
            const response = await fetch(url);
            if (!response.ok) {
                throw new Error(`Could not load the sample workbook (HTTP ${response.status}).`);
            }
            const bytes = new Uint8Array(await response.arrayBuffer());
            const result = await control.load(bytes, TXTextControl.TXSheetControl.StreamType.SpreadsheetML);
            showLoadResult(result);
        });
    });

    document.getElementById('open-workbook').addEventListener('change', event => {
        const input = event.target;
        const file = input.files[0];
        if (!file) {
            return;
        }
        runAction(async control => {
            try {
                const bytes = new Uint8Array(await file.arrayBuffer());
                const result = await control.load(bytes, TXTextControl.TXSheetControl.StreamType.SpreadsheetML);
                showLoadResult(result);
            } finally {
                input.value = '';
            }
        });
    });

    document.getElementById('load-csv').addEventListener('click', () => {
        runAction(async control => {
            const csv = 'Item,Quantity,Unit price\nConsulting,2,120\nTraining,3,80';
            const result = await control.load(csv, TXTextControl.TXSheetControl.StreamType.CSV, {
                sheetName: 'Orders',
                delimiter: ',',
                decimalSeparator: '.'
            });
            showLoadResult(result);
        });
    });

    document.getElementById('update-cells').addEventListener('click', () => {
        runAction(control => {
            // Acquire handles from the current document after any load.
            const sheet = control.workbook.sheets.at(0);
            sheet.cell('A1').setText('Service');
            sheet.cell('B1').setText('Quantity');
            sheet.cell('C1').setText('Unit price');
            sheet.cell('D1').setText('Total');
            sheet.cell('A2').setText('Consulting');
            sheet.cell('B2').setValue(2);
            sheet.cell('C2').setValue(120);
            sheet.cell('D2').setFormula('=B2*C2');
            sheet.range('A1:D1').format({ bold: true, fillColor: '#e5eef4' });
            sheet.range('C2:D2').format({ numberFormatCode: '#,##0.00' });
            sheet.columns.at(0).setWidth({ pixels: 160 });
            sheet.columns.at(1).setWidth({ pixels: 100 });
            sheet.columns.at(2).setWidth({ pixels: 120 });
            sheet.columns.at(3).setWidth({ pixels: 100 });
            status.textContent = 'Cells updated. D2 calculates 2 × 120 = 240.';
        });
    });
})();
