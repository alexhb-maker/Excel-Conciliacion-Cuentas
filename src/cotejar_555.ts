type Cell = string | number | boolean;

interface Entry {
  row: number;
  amount: number;   // importe absoluto, redondeado a 2 decimales
  side: number;     // +1 = debe, -1 = haber
  code: number;
  name: string;
  fecha: string;
  concepto: string;
  used: boolean;
}

function main(workbook: ExcelScript.Workbook) {
  // ---------- Configuración ----------
  const SHEET_CUENTAS = "Cuentas corrientes";
  const SHEET_555 = "555";
  const PREFIJOS: string[] = ["40", "41", "43"]; // cuentas a cotejar; [] = todas
  const TOLERANCIA = 1;                           // 0 = solo importes exactos
  const SOLO_LADO_OPUESTO = false;                // true = solo debe contra haber (y viceversa)
  const COLOR = "#FFFF00";
  const COL_NOTA = "K";
  const COLOR_EXACTO = "#A9D08E";                 // verde flojo para la nota si el importe es exacto

  const sheetC = workbook.getWorksheet(SHEET_CUENTAS);
  const sheet555 = workbook.getWorksheet(SHEET_555);
  if (!sheetC || !sheet555) {
    console.log(`Faltan hojas: "${SHEET_CUENTAS}" y/o "${SHEET_555}"`);
    return;
  }

  // ---------- Helpers ----------
  const readBlock = (ws: ExcelScript.Worksheet): Cell[][] => {
    const u = ws.getUsedRange();
    if (!u) return [];
    const lastRow = u.getRowIndex() + u.getRowCount();
    return ws.getRange(`A1:K${lastRow}`).getValues();
  };

  const isAccountHeader = (row: Cell[]): boolean =>
    typeof row[0] === "number" && typeof row[1] === "string" && row[1].length > 3;

  const isTotalRow = (row: Cell[]): boolean =>
    typeof row[4] === "string" && row[4].trim() === "Total cuenta";

  const isTransaction = (row: Cell[]): boolean =>
    (typeof row[6] === "number" || typeof row[7] === "number") &&
    !isTotalRow(row) &&
    !isAccountHeader(row);

  const round2 = (n: number): number => Math.round(n * 100) / 100;

  const fmtFecha = (v: Cell): string => {
    if (typeof v !== "number") return String(v ?? "");
    const d = new Date(Date.UTC(1899, 11, 30) + v * 86400000);
    const dd = String(d.getUTCDate()).padStart(2, "0");
    const mm = String(d.getUTCMonth() + 1).padStart(2, "0");
    return `${dd}/${mm}/${d.getUTCFullYear()}`;
  };

  const toEntry = (row: Cell[], r: number, code: number, name: string): Entry => {
    const net = round2((Number(row[6]) || 0) - (Number(row[7]) || 0));
    return {
      row: r,
      amount: Math.abs(net),
      side: net >= 0 ? 1 : -1,
      code: code,
      name: name,
      fecha: fmtFecha(row[3]),
      concepto: String(row[4] || ""),
      used: false
    };
  };

  // ---------- 1. Partidas de "Cuentas corrientes" ----------
  const valsC = readBlock(sheetC);
  const candidatas: Entry[] = [];
  let code = 0;
  let name = "";
  let accionable = false;

  for (let i = 0; i < valsC.length; i++) {
    const row = valsC[i];
    if (isAccountHeader(row)) {
      code = Number(row[0]);
      name = String(row[1]);
      const prefix = String(code).substring(0, 2);
      accionable = PREFIJOS.length === 0 || PREFIJOS.indexOf(prefix) !== -1;
      continue;
    }
    if (isTotalRow(row)) {
      accionable = false;
      continue;
    }
    if (accionable && isTransaction(row)) {
      const e = toEntry(row, i + 1, code, name);
      if (e.amount > 0) candidatas.push(e);
    }
  }

  // ---------- 2. Partidas de la hoja 555 ----------
  const vals555 = readBlock(sheet555);
  const entradas555: Entry[] = [];
  for (let i = 0; i < vals555.length; i++) {
    const row = vals555[i];
    if (isTransaction(row)) {
      entradas555.push(toEntry(row, i + 1, 555, "555"));
    }
  }

  // ---------- 3. Limpiar marcas anteriores de este script ----------
  for (const e of entradas555) {
    const rng = sheet555.getRange(`D${e.row}:J${e.row}`);
    if (rng.getFormat().getFill().getColor().toUpperCase() === COLOR.toUpperCase()) {
      rng.getFormat().getFill().clear();
    }
    sheet555.getRange(`${COL_NOTA}${e.row}`).clear(ExcelScript.ClearApplyTo.all);
  }

  // ---------- 4. Cotejo ----------
  interface Match {
    e555: Entry;
    cc: Entry;
    diff: number;
    mismoLado: boolean;
  }
  const matches: Match[] = [];
  const matched555 = new Set<number>();

  const tolerancias: number[] = TOLERANCIA > 0 ? [0, TOLERANCIA] : [0];
  const modos: boolean[] = SOLO_LADO_OPUESTO ? [false] : [false, true]; // false = lado opuesto, true = mismo lado

  for (const mismoLado of modos) {
    for (const tol of tolerancias) {
      for (const e of entradas555) {
        if (matched555.has(e.row)) continue;
        let best: Entry | null = null;
        let bestDiff = 0;
        for (const c of candidatas) {
          if (c.used) continue;
          const lado = (c.side === e.side);
          if (lado !== mismoLado) continue;
          const diff = round2(Math.abs(c.amount - e.amount));
          if (diff > tol) continue;
          if (best === null || diff < bestDiff) {
            best = c;
            bestDiff = diff;
          }
        }
        if (best !== null) {
          best.used = true;
          matched555.add(e.row);
          matches.push({ e555: e, cc: best, diff: bestDiff, mismoLado: mismoLado });
        }
      }
    }
  }

  // ---------- 5. Marcar en la hoja 555 ----------
  for (const m of matches) {
    const r = m.e555.row;
    sheet555.getRange(`D${r}:J${r}`).getFormat().getFill().setColor(COLOR);

    let nota = `${SHEET_CUENTAS} · fila ${m.cc.row} · ${m.cc.code} ${m.cc.name} · ${m.cc.fecha}`;
    if (m.diff > 0) nota += ` · dif. ${m.diff.toFixed(2).replace(".", ",")} €`;
    if (m.mismoLado) nota += " · ⚠ mismo lado del asiento";

    sheet555.getRange(`${COL_NOTA}${r}`).setHyperlink({
      documentReference: `'${SHEET_CUENTAS}'!D${m.cc.row}`,
      textToDisplay: nota,
      screenTip: m.cc.concepto
    });
    if (m.diff === 0) {
      sheet555.getRange(`${COL_NOTA}${r}`).getFormat().getFill().setColor(COLOR_EXACTO);
    }
  }

  for (const e of entradas555) {
    if (!matched555.has(e.row)) {
      sheet555.getRange(`${COL_NOTA}${e.row}`).setValue("sin cotejar");
    }
  }

  console.log(
    `Partidas en 555: ${entradas555.length} | cotejadas: ${matches.length} | sin cotejar: ${entradas555.length - matches.length}`
  );
}
