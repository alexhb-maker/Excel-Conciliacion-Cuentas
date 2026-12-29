type Cell = string | number | boolean;

function main(workbook: ExcelScript.Workbook) {
    // Pon a false si NO quieres tocar las filas "Total cuenta"
    const ARREGLAR_TOTALES = true;

    const sheet = workbook.getWorksheet("Cuentas corrientes");
    if (!sheet) {
        console.log("Hoja no encontrada");
        return;
    }

    const used = sheet.getUsedRange();
    if (!used) return;

    // Siempre A1:K{última fila}: los índices coinciden con los números de fila reales
    const lastRow = used.getRowIndex() + used.getRowCount();
    const block = sheet.getRange(`A1:K${lastRow}`);
    const values: Cell[][] = block.getValues();
    const formulas: Cell[][] = block.getFormulas();

    // ---------- Helpers ----------
    const isAccountHeader = (row: Cell[]): boolean =>
        typeof row[0] === "number" && typeof row[1] === "string" && row[1].length > 3;

    const isTotalRow = (row: Cell[]): boolean =>
        typeof row[4] === "string" && row[4].trim() === "Total cuenta";

    const isTransaction = (row: Cell[]): boolean =>
        (typeof row[6] === "number" || typeof row[7] === "number") &&
        !isTotalRow(row) &&
        !isAccountHeader(row);

    const setIfDifferent = (r: number, colIdx: number, colLetter: string, expected: string): boolean => {
        const current = String(formulas[r - 1][colIdx] ?? "");
        if (current.replace(/\$/g, "").toUpperCase() === expected.toUpperCase()) return false;
        sheet.getRange(`${colLetter}${r}`).setFormula(expected);
        return true;
    };

    // ---------- Recorrido por cuentas ----------
    let inAccount = false;
    let firstTxRow = -1;
    let prevTxRow = -1;
    let fixedSaldos = 0;
    let fixedTotales = 0;

    for (let r = 1; r <= values.length; r++) {
        const row: Cell[] = values[r - 1];

        if (isAccountHeader(row)) {
            inAccount = true;
            firstTxRow = -1;
            prevTxRow = -1;
            continue;
        }

        if (isTotalRow(row)) {
            if (ARREGLAR_TOTALES && inAccount && firstTxRow !== -1) {
                if (setIfDifferent(r, 6, "G", `=SUM(G${firstTxRow}:G${prevTxRow})`)) fixedTotales++;
                if (setIfDifferent(r, 7, "H", `=SUM(H${firstTxRow}:H${prevTxRow})`)) fixedTotales++;
                if (setIfDifferent(r, 8, "I", `=I${prevTxRow}`)) fixedTotales++;
            }
            inAccount = false;
            firstTxRow = -1;
            prevTxRow = -1;
            continue;
        }

        if (inAccount && isTransaction(row)) {
            const expected = prevTxRow === -1
                ? `=G${r}-H${r}`
                : `=G${r}-H${r}+I${prevTxRow}`;
            if (setIfDifferent(r, 8, "I", expected)) fixedSaldos++;
            if (firstTxRow === -1) firstTxRow = r;
            prevTxRow = r;
        }
    }

    console.log(`Saldos corregidos: ${fixedSaldos} | Celdas de total corregidas: ${fixedTotales}`);
}
