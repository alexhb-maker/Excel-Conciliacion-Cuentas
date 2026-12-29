// conciliacion de la hoja "Cuentas corrientes" v3 pro
//
// que hace, en este orden:
//  1. busca pares debe/haber dentro de todas las cuentas y los borra
//     (todas admiten la tolerancia indicada al ejecutar)
//  2. los pares con diferencia se copian antes a la pestana "tolerancia" para revisarlos
//  3. borra lo que ya cuadra a 0 en el saldo acumulado
//  4. rehace las formulas del saldo (columna I)
//  5. pinta lo que queda y pone nota en la K
//
// columnas (posicion en la lista, empezando en 0):
//  0=A cuenta, 1=B descripcion, 2=C punteo, 3=D fecha, 4=E concepto, 5=F documento,
//  6=G debe, 7=H haber, 8=I saldo, 9=J contrapartida, 10=K notas


// office scripts no deja usar "any", asi que defino los tipos aqui

// lo que devuelve excel al leer una celda
type Cell = string | number | boolean;

// una partida (una linea de movimiento)
interface Tx {
    row: number;       // fila real de excel (empieza en 1)
    debe: number;
    haber: number;
    concepto: string;
}

// una cuenta con todas sus partidas
interface Account {
    headerRow: number; // fila de la cabecera gris, me hace falta para la pestana tolerancia
    code: number;
    name: string;
    txs: Tx[];
}

// un par que se ha emparejado con algo de diferencia
interface PairInfo {
    headerRow: number; // para agrupar por cuenta en la pestana tolerancia
    diff: number;
    accountCode: number;
    accountName: string;
    row1: number;
    row2: number;
    amount: number;
    tolerance: boolean; // no se usa luego, queda de informativo
}


/**
 * @param tolerancia Diferencia maxima permitida en euros (ejemplo: 0.05).
 * @param modalidad Escribe M (Mensual, aplica regla de 5 dias) o G (Generico, sin regla de 5 dias).
 */
function main(workbook: ExcelScript.Workbook, tolerancia: number, modalidad: string) {
    // Evitar una tolerancia negativa o no valida antes de modificar el libro.
    if (!Number.isFinite(tolerancia) || tolerancia < 0) {
        throw new Error("La tolerancia debe ser un numero mayor o igual que cero.");
    }

    const modo = modalidad.trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
    if (modo !== "m" && modo !== "g" && modo !== "mensual" && modo !== "generico") {
        throw new Error("Modalidad no valida. Escribe M (Mensual) o G (Generico).");
    }
    const esMensual = modo === "m" || modo === "mensual";

    // ---- 0. hoja y lectura de datos ----

    // si no encuentra la hoja avisa y sale sin tocar nada
    const sheet = workbook.getWorksheet("Cuentas corrientes");
    if (!sheet) {
        console.log("Hoja no encontrada");
        return;
    }

    // leo siempre A1:K{ultima fila}. asi el indice de la lista es siempre
    // fila de excel - 1, aunque el rango usado empiece o acabe en otro sitio
    // (esto arreglo el error de dimensiones de antes)
    const NCOLS = 11; // A..K
    const getBlock = (): ExcelScript.Range | undefined => {
        const u = sheet.getUsedRange();
        if (!u) return undefined;
        const lastRow = u.getRowIndex() + u.getRowCount();
        return sheet.getRange(`A1:K${lastRow}`);
    };

    const used = getBlock();
    if (!used) return;

    // let porque lo vuelvo a leer mas abajo cuando cambien las filas
    let values: Cell[][] = used.getValues();
    const rowCount = values.length;


    // ---- funciones para reconocer cada tipo de fila ----

    // cabecera de cuenta: A es numero (el codigo) y B es el nombre
    const isAccountHeader = (row: Cell[]): boolean =>
        typeof row[0] === "number" && typeof row[1] === "string" && row[1].length > 3;

    // dos primeros digitos del codigo (400000058 -> "40")
    const accountPrefix = (code: number): string =>
        String(code).substring(0, 2);

    // fila de total: en la E pone "Total cuenta"
    const isTotalRow = (row: Cell[]): boolean =>
        typeof row[4] === "string" && row[4].trim() === "Total cuenta";

    // partida: numero en debe o haber (vale 0) y que no sea cabecera ni total
    const isTransaction = (row: Cell[]): boolean =>
        (typeof row[6] === "number" || typeof row[7] === "number") && !isTotalRow(row) && !isAccountHeader(row);


    // ---- 1. emparejar partidas ----
    // ojo: aqui solo decido que filas van juntas, todavia no borro nada

    // filas que se borraran luego
    const pairsToDelete: number[] = [];
    // pares con diferencia (van a la pestana tolerancia)
    const tolerancePairs: PairInfo[] = [];

    // se llama una vez por cuenta
    function processAccount(acc: Account): void {
        // Todas las cuentas admiten conciliacion por tolerancia.

        // partidas que ya tienen pareja, para no usarlas dos veces
        const usedIdx = new Set<number>();

        // cada partida (i) contra las siguientes (j)
        for (let i = 0; i < acc.txs.length; i++) {
            if (usedIdx.has(i)) continue;
            for (let j = i + 1; j < acc.txs.length; j++) {
                if (usedIdx.has(j)) continue;
                const a = acc.txs[i];
                const b = acc.txs[j];

                // el importe es el lado que no sea 0
                const amountA = a.debe || a.haber;
                const amountB = b.debe || b.haber;

                // solo valen lados contrarios: una al debe y otra al haber
                const isOpposite =
                    (a.debe > 0 && b.haber > 0 && a.haber === 0 && b.debe === 0) ||
                    (a.haber > 0 && b.debe > 0 && a.debe === 0 && b.haber === 0);
                if (!isOpposite) continue;

                const diff = Math.abs(amountA - amountB);

                if (diff === 0) {
                    // exacto: marco las dos filas para borrar
                    pairsToDelete.push(a.row, b.row);
                    usedIdx.add(i);
                    usedIdx.add(j);
                    break; // la i ya tiene pareja, siguiente
                } else if (diff <= tolerancia + 0.000000001) {
                    // con tolerancia: igual, pero lo guardo aparte para la pestana tolerancia
                    tolerancePairs.push({
                        headerRow: acc.headerRow,
                        diff: diff,
                        accountCode: acc.code,
                        accountName: acc.name,
                        row1: a.row,
                        row2: b.row,
                        amount: amountA,
                        tolerance: true
                    });
                    pairsToDelete.push(a.row, b.row);
                    usedIdx.add(i);
                    usedIdx.add(j);
                    break;
                }
            }
        }
    }

    // cuenta que voy leyendo en cada momento
    let currentAccount: Account | null = null;

    // recorro la hoja agrupando partidas por cuenta
    // (r empieza en 0, por eso a excel le paso r + 1)
    for (let r = 0; r < rowCount; r++) {
        const row: Cell[] = values[r];

        if (isAccountHeader(row)) {
            // cabecera nueva: si habia una cuenta abierta la proceso antes
            if (currentAccount) processAccount(currentAccount);
            currentAccount = { headerRow: r + 1, code: Number(row[0]), name: String(row[1]), txs: [] };
            continue;
        }
        if (isTotalRow(row)) {
            // fin de cuenta: la proceso y la cierro
            if (currentAccount) processAccount(currentAccount);
            currentAccount = null;
            continue;
        }
        if (currentAccount && isTransaction(row)) {
            // partida dentro de una cuenta abierta
            currentAccount.txs.push({
                row: r + 1,
                debe: Number(row[6]) || 0,
                haber: Number(row[7]) || 0,
                concepto: String(row[4] || "")
            });
        }
    }
    // por si el listado acaba sin fila de total
    if (currentAccount) processAccount(currentAccount);


    // ---- 2. pestana "tolerancia" ----
    // la creo ANTES de borrar nada: mientras las filas siguen en su sitio las puedo
    // copiar con su formato, y "values" todavia coincide con la hoja.
    // sirve para el check visual: las dos partidas de cada par una encima de otra
    if (tolerancePairs.length > 0) {
        // si habia una de otra ejecucion la quito
        const oldTol = workbook.getWorksheet("tolerancia");
        if (oldTol) oldTol.delete();
        const tolSheet = workbook.addWorksheet("tolerancia");

        // anchos de columna (copiar formato no copia el ancho)
        const cols = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K"];
        for (const c of cols) {
            const w = sheet.getRange(`${c}1`).getFormat().getColumnWidth();
            tolSheet.getRange(`${c}1`).getFormat().setColumnWidth(w);
        }

        // cabecera (filas 1-7) con su formato, y cambio el titulo de A1
        tolSheet.getRange("A1:K7").copyFrom(sheet.getRange("A1:K7"), ExcelScript.RangeCopyType.all);
        tolSheet.getRange("A1").setValue(
            `Cuentas corrientes - partidas conciliadas por tolerancia (±${tolerancia.toFixed(2).replace(".", ",")} €)`
        );

        // copia una fila: primero el formato y luego los valores.
        // los valores y no las formulas, porque las del saldo son relativas y en
        // otra hoja apuntarian a cualquier sitio
        const copyRow = (srcRow: number, destRow: number): void => {
            const dest = tolSheet.getRange(`A${destRow}:K${destRow}`);
            dest.copyFrom(sheet.getRange(`A${srcRow}:K${srcRow}`), ExcelScript.RangeCopyType.formats);

            // fuerzo siempre NCOLS columnas (relleno con "" o recorto), si no
            // setValues da error de dimensiones
            const src: Cell[] = values[srcRow - 1] || [];
            const rowVals: Cell[] = [];
            for (let c = 0; c < NCOLS; c++) {
                rowVals.push(c < src.length ? src[c] : "");
            }
            dest.setValues([rowVals]);

            // limpio la K para no arrastrar notas viejas
            tolSheet.getRange(`K${destRow}`).clear(ExcelScript.ClearApplyTo.contents);
        };

        // cuentas distintas (por fila de cabecera), en el orden de la hoja
        const headers: number[] = [];
        for (const p of tolerancePairs) {
            if (headers.indexOf(p.headerRow) === -1) headers.push(p.headerRow);
        }
        headers.sort((x, y) => x - y);

        // empiezo en la 9, la 8 queda en blanco como en la hoja original
        let outRow = 9;
        for (const h of headers) {
            // fila gris con el nombre de la cuenta
            copyRow(h, outRow);
            outRow++;

            // pares de esa cuenta, ordenados por fila
            const group = tolerancePairs
                .filter((p) => p.headerRow === h)
                .sort((x, y) => x.row1 - y.row1);
            for (const p of group) {
                copyRow(p.row1, outRow);       // primera partida
                copyRow(p.row2, outRow + 1);   // segunda, justo debajo
                // en la K de la primera pongo la diferencia
                tolSheet.getRange(`K${outRow}`).setValue(
                    "dif. " + p.diff.toFixed(2).replace(".", ",") + " €"
                );
                outRow += 2;
            }
            outRow++; // fila en blanco antes de la siguiente cuenta
        }
    }


    // ---- 3. borrar los pares ----
    // de abajo hacia arriba! si borro de arriba abajo las filas se van moviendo
    // y los numeros que guarde ya no apuntan a lo que toca
    pairsToDelete.sort((a, b) => b - a);
    for (const row of pairsToDelete) {
        sheet.getRange(`${row}:${row}`).delete(ExcelScript.DeleteShiftDirection.up);
    }


    // ---- 4. limpieza por saldo cero ----
    // si el saldo acumulado de una cuenta llega a 0, esa partida y todas las
    // anteriores (desde el ultimo cero) estan conciliadas y se borran.
    // si la cuenta se queda sin partidas se borra el bloque entero
    // (cabecera + total + fila en blanco).
    // el saldo lo calculo yo con debe y haber, sin leer la columna I, asi no
    // depende de que las formulas esten bien ni de que excel haya recalculado

    // releo la hoja porque las filas han cambiado
    const usedZ = getBlock();
    if (!usedZ) return;
    const valsZ: Cell[][] = usedZ.getValues();
    const zeroRows: number[] = []; // filas a borrar en este paso

    let hdrRow = -1;                // cabecera de la cuenta actual (-1 = ninguna)
    let totalTx = 0;                // partidas de la cuenta
    let deletedTx = 0;              // partidas marcadas para borrar
    let running = 0;                // saldo acumulado
    let segRows: number[] = [];     // partidas desde el ultimo cero
    let accDel: number[] = [];      // partidas confirmadas para borrar

    for (let r = 0; r < valsZ.length; r++) {
        const rowZ: Cell[] = valsZ[r];

        if (isAccountHeader(rowZ)) {
            // cuenta nueva, reinicio todo
            hdrRow = r + 1;
            totalTx = 0;
            deletedTx = 0;
            running = 0;
            segRows = [];
            accDel = [];
            continue;
        }

        if (isTotalRow(rowZ)) {
            // fin de cuenta, decido que se borra
            if (hdrRow !== -1 && totalTx > 0 && deletedTx === totalTx) {
                // esta todo conciliado: fuera el bloque entero
                // (cabecera, partidas, total y la fila en blanco de despues si esta vacia)
                for (let k = hdrRow; k <= r + 1; k++) zeroRows.push(k);
                const next = valsZ[r + 1];
                if (next && next.every((c: Cell) => c === "")) zeroRows.push(r + 2);
            } else {
                // solo las partidas conciliadas
                for (const k of accDel) zeroRows.push(k);
            }
            hdrRow = -1;
            continue;
        }

        if (hdrRow !== -1 && isTransaction(rowZ)) {
            totalTx++;
            running += (Number(rowZ[6]) || 0) - (Number(rowZ[7]) || 0); // debe - haber
            segRows.push(r + 1);

            // redondeo a centimos para que los decimales no den guerra (0.30000000000000004 y cosas asi)
            if (Math.round(running * 100) === 0) {
                // saldo a cero: todo lo acumulado desde el ultimo cero esta conciliado
                for (const k of segRows) accDel.push(k);
                deletedTx += segRows.length;
                segRows = [];
                running = 0;
            }
        }
    }

    // otra vez de abajo hacia arriba
    zeroRows.sort((a, b) => b - a);
    for (const row of zeroRows) {
        sheet.getRange(`${row}:${row}`).delete(ExcelScript.DeleteShiftDirection.up);
    }


    // ---- 5. rehacer formulas del saldo (columna I) ----
    // al borrar filas las formulas pueden quedar con #REF! o apuntando mal.
    //  - primera partida de la cuenta: =G-H
    //  - las siguientes: =G-H + saldo de la fila anterior
    // el saldo nunca pasa de una cuenta a otra

    // releo valores y tambien formulas para comparar lo que hay con lo esperado
    const usedAfter = getBlock();
    if (!usedAfter) return;
    values = usedAfter.getValues();
    const formulas: Cell[][] = usedAfter.getFormulas();

    let prevSaldoRow = -1;  // fila de la partida anterior de la misma cuenta
    let inAccount = false;

    for (let r = 0; r < values.length; r++) {
        const row = r + 1; // fila real de excel
        if (isAccountHeader(values[r])) {
            inAccount = true;
            prevSaldoRow = -1;
            continue;
        }
        if (isTotalRow(values[r])) {
            inAccount = false;
            prevSaldoRow = -1;
            continue;
        }
        if (inAccount && isTransaction(values[r])) {
            // la formula que deberia tener
            const expected = prevSaldoRow === -1
                ? `=G${row}-H${row}`
                : `=G${row}-H${row}+I${prevSaldoRow}`;
            const current = String(formulas[r][8] ?? ""); // la I es la posicion 8
            // solo escribo si esta rota o es distinta
            if (current.includes("#REF!") || current !== expected) {
                sheet.getRange(`I${row}`).setFormula(expected);
            }
            prevSaldoRow = row;
        }
    }


    // ---- 6. colores y notas en la K ----
    // reglas (se colorea de la D a la J):
    //  - concepto empieza por "Su Fra." (40, 41 y resto) o "Nuestra Fra." (43)
    //      -> azul + "no veiem pagament"
    //  - lo demas con fecha de los ultimos dias del mes anterior
    //      -> sin color + "en espera"
    //  - el resto -> amarillo + "falta factura"

    // ultima lectura, las filas han vuelto a cambiar
    const usedFinal = getBlock();
    if (!usedFinal) return;
    values = usedFinal.getValues();

    // las fechas las comparo como numero de serie de excel (dias enteros),
    // asi no me afecta la zona horaria ni el cambio de hora
    const today = new Date();
    const toSerial = (y: number, m: number, d: number): number =>
        Math.round((Date.UTC(y, m, d) - Date.UTC(1899, 11, 30)) / 86400000);

    // el dia 0 del mes actual es el ultimo dia del mes anterior
    const prevMonthEnd = new Date(today.getFullYear(), today.getMonth(), 0);
    const prevMonthEndSerial = toSerial(prevMonthEnd.getFullYear(), prevMonthEnd.getMonth(), prevMonthEnd.getDate());
    // ventana de "en espera": 5 dias antes del fin de mes hasta el fin de mes
    // (los dos incluidos, o sea 6 dias en total)
    const thresholdSerial = prevMonthEndSerial - 5;

    // prefijo de la cuenta por la que voy (40, 41, 43...)
    let curPrefix = "";
    let cuentaActual = "";
    let proveedorActual = "";
    const resumen: (string | number | boolean)[][] = [];

    for (let r = 0; r < values.length; r++) {
        const row = r + 1;

        // en cada cabecera actualizo el prefijo
        if (isAccountHeader(values[r])) {
            curPrefix = accountPrefix(Number(values[r][0]));
            cuentaActual = String(values[r][0]);
            proveedorActual = String(values[r][1]);
            continue;
        }
        if (!isTransaction(values[r])) continue;

        // concepto sin espacios de mas y en minuscula
        const concepto = String(values[r][4] || "").trim().toLowerCase();
        const dateSerial = values[r][3]; // fecha de la partida (columna D)

        // 43 = clientes, facturas nuestras -> "Nuestra Fra."
        // resto = proveedores -> "Su Fra."
        const marcador = curPrefix === "43" ? "nuestra fra." : "su fra.";
        const isSuFra = concepto.startsWith(marcador);

        // zona que se colorea
        const rangeDJ = sheet.getRange(`D${row}:J${row}`);

        let tipoPendiente = "";
        if (isSuFra) {
            tipoPendiente = "Falta pago";
            // factura sin pago a la vista
            rangeDJ.getFormat().getFill().setColor("#B4C6E7");
            sheet.getRange(`K${row}`).setValue("No vemos el pago");
        } else {
            // miro si la fecha cae en la ventana de los ultimos dias del mes anterior
            let markEspera = false;
            if (esMensual && typeof dateSerial === "number") {
                const dia = Math.floor(dateSerial); // quita la hora si la tuviera
                if (dia >= thresholdSerial && dia <= prevMonthEndSerial) markEspera = true;
            }
            if (markEspera) {
                tipoPendiente = "En espera";
                // muy reciente para reclamar
                rangeDJ.getFormat().getFill().clear();
                sheet.getRange(`K${row}`).setValue("En espera");
            } else {
                tipoPendiente = "Falta factura";
                // falta el documento
                rangeDJ.getFormat().getFill().setColor("#FFFF00");
                sheet.getRange(`K${row}`).setValue("Falta factura");
            }
        }

        // Resumen de las partidas que permanecen sin conciliar.
        // Se toma el importe individual, no el saldo acumulado.
        const debe = typeof values[r][6] === "number" ? Number(values[r][6]) : 0;
        const haber = typeof values[r][7] === "number" ? Number(values[r][7]) : 0;
        const importe = debe !== 0 ? Math.abs(debe) : Math.abs(haber);
        const fecha = typeof dateSerial === "number" ? dateSerial : String(dateSerial ?? "");
        // Los saldos de apertura no son documentos pendientes y no deben figurar en el resumen.
        const conceptoResumen = String(values[r][4] ?? "");
        const conceptoNormalizado = conceptoResumen.trim().toLowerCase()
            .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
            .replace(/\s+/g, " ");
        if (!conceptoNormalizado.startsWith("saldos anteriores") &&
            !conceptoNormalizado.startsWith("saldo anterior")) {
            resumen.push([cuentaActual, proveedorActual, tipoPendiente, fecha, conceptoResumen, importe]);
        }
    }

    // ---- 7. hoja filtrable de pendientes ----
    // Se regenera en cada ejecucion para no acumular duplicados.
    const oldResumen = workbook.getWorksheet("Resumen pendientes");
    if (oldResumen) oldResumen.delete();
    const resumenSheet = workbook.addWorksheet("Resumen pendientes");
    const encabezados = [["Cuenta", "Proveedor", "Tipo", "Fecha", "Concepto", "Importe"]];
    resumenSheet.getRange("A1:F1").setValues(encabezados);
    if (resumen.length > 0) {
        resumenSheet.getRange(`A2:F${resumen.length + 1}`).setValues(resumen);
    }
    const lastResumenRow = resumen.length + 1;
    const tabla = resumenSheet.addTable(`A1:F${lastResumenRow}`, true);
    tabla.setName("TablaResumenPendientes");
    tabla.setPredefinedTableStyle("TableStyleMedium2");
    resumenSheet.getRange("D2:D" + Math.max(lastResumenRow, 2)).setNumberFormat("dd/mm/yyyy");
    resumenSheet.getRange("F2:F" + Math.max(lastResumenRow, 2)).setNumberFormatLocal("#.##0,00");
    resumenSheet.getRange(`A1:F${lastResumenRow}`).getFormat().autofitColumns();
    resumenSheet.getRange("A:A").getFormat().setColumnWidth(100);
    resumenSheet.getRange("B:B").getFormat().setColumnWidth(180);
    resumenSheet.getRange("C:C").getFormat().setColumnWidth(110);
    resumenSheet.getRange("E:E").getFormat().setColumnWidth(340);

    console.log(`Proceso completado. Partidas en resumen: ${resumen.length}.`);
}
