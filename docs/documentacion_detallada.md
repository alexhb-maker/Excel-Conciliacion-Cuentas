# Scripts de Excel (Office Scripts) para conciliación de cuentas corrientes

Documentación detallada de las versiones finales de los tres scripts:

1. **`conciliador.ts`**: concilia partidas (con tolerancia y modalidad elegidas al ejecutar), limpia saldos a cero, arregla fórmulas, colorea y genera la hoja `Resumen pendientes`.
2. **`arreglar_formulas.ts`**: script independiente que solo arregla fórmulas de saldo y totales.
3. **`cotejar_555.ts`**: coteja la pestaña `555` con `Cuentas corrientes`.

Cada script está dividido en pasos. Debajo de cada fragmento de código hay una explicación de qué hace y por qué. **Los fragmentos, copiados en orden, forman el script completo.**

---

## 0. Conceptos generales

### Lenguaje y entorno
- Lenguaje: **TypeScript** ejecutado como **Office Scripts** (en Excel: *Automatizar → Nuevo script*).
- No es VBA ni Python. Es JavaScript con tipos, con un objeto especial `ExcelScript` para manejar el libro.
- Restricciones propias de Office Scripts que condicionan el código:
  - No se permite `any` explícito. Por eso existe el tipo `Cell`.
  - Hay que declarar el tipo de las variables cuando no se puede inferir.
  - No existen todos los métodos de la API clásica (por ejemplo, `removeWorksheet` no existe; se usa `hoja.delete()`).

### Orden recomendado de uso
1. Pegar el listado de cuentas corrientes en la hoja `Cuentas corrientes`.
2. Ejecutar **`conciliador.ts`** (pide la tolerancia y la modalidad M/G). Esto borra lo conciliado, crea la pestaña `tolerancia`, colorea lo pendiente y genera la hoja `Resumen pendientes`.
3. Trabajar con el resumen (incidencias, avisos al cliente) y, si hace falta, ejecutar **`arreglar_formulas.ts`** (el conciliador ya arregla los saldos, pero este también corrige las filas "Total cuenta"). Todos los scripts se pueden volver a ejecutar tantas veces como haga falta.
4. Ejecutar **`cotejar_555.ts`** *después* de la conciliación. La conciliación borra filas y los hipervínculos de la hoja 555 apuntan a números de fila concretos.

### Mapa de columnas de la hoja
Los scripts leen cada fila como una lista. El primer elemento es la columna A, y se cuenta desde 0.

| Índice en el código | Columna | Contenido |
|---|---|---|
| `row[0]` | A | Cuenta (código numérico, solo en la fila de cabecera de cuenta) |
| `row[1]` | B | Descripción (nombre de la cuenta) |
| `row[2]` | C | Punteo |
| `row[3]` | D | Fecha (como número de serie de Excel) |
| `row[4]` | E | Concepto (en la fila de total pone "Total cuenta") |
| `row[5]` | F | Documento |
| `row[6]` | G | Debe |
| `row[7]` | H | Haber |
| `row[8]` | I | Saldo (fórmula acumulada) |
| `row[9]` | J | Contrapartida |
| `row[10]` | K | Notas que escriben los scripts |

### Tipos de fila que reconocen los scripts
| Tipo | Cómo se detecta |
|---|---|
| **Cabecera de cuenta** | Columna A es número y columna B es texto de más de 3 caracteres (ej. `400000001 PROVEEDOR EJEMPLO, SL`) |
| **Fila "Total cuenta"** | Columna E contiene exactamente `Total cuenta` |
| **Partida (transacción)** | Debe o Haber es un número (aunque sea 0) y la fila no es cabecera ni total |

### Dos numeraciones que conviene no confundir
- **Posición en la lista (`r`)**: empieza en 0. La fila 1 de Excel es `values[0]`.
- **Número de fila de Excel**: empieza en 1. Por eso el código usa `r + 1` cada vez que habla con Excel.

### Mini-glosario de sintaxis usada
| Sintaxis | Significado |
|---|---|
| `const x = ...` / `let x = ...` | Variable que no cambia / que sí puede cambiar |
| `(a: number): string => ...` | Función flecha con tipos de entrada y salida |
| `interface Tx { ... }` | Define la "forma" de un objeto (como una ficha con campos) |
| `Cell[][]` | Lista de listas (tabla de filas y columnas) |
| `` `G${row}` `` | Texto con valores insertados (con `row = 5` da `G5`) |
| `a ?? b` | Usa `a`, pero si es nulo o indefinido usa `b` |
| `a \|\| b` | Usa `a`, pero si es 0, vacío o falso usa `b` |
| `new Set<number>()` | Conjunto de números sin repetidos (para marcar "ya usado") |
| `for (const x of lista)` | Recorre una lista elemento a elemento |
| `continue` / `break` | Salta a la siguiente vuelta del bucle / sale del bucle |
| `x!.y` / `x?.y` | `?.` accede solo si `x` existe, sin dar error si es nulo |

---

# SCRIPT 1: `conciliador.ts`

**Objetivo:** dejar en la hoja `Cuentas corrientes` solo lo que está pendiente, marcar con colores y notas qué hay que hacer con cada partida, y generar una **lista resumen filtrable** para abrir incidencias y avisar al cliente de lo que falta.

**Parámetros que pide al ejecutarse**
| Parámetro | Valores | Para qué sirve |
|---|---|---|
| `tolerancia` | número ≥ 0 (por defecto `0,05`) | Diferencia máxima en euros para dar por conciliado un par debe/haber |
| `modalidad` | `M` (mensual) o `G` (genérico) | En **M** se aplica la regla de "en espera" (últimos 6 días del mes anterior); en **G** no |

**Resumen de lo que hace, en orden:**
1. Valida los parámetros antes de tocar nada.
2. Empareja partidas de lados contrarios con el mismo importe (o con diferencia dentro de la tolerancia) en **todas** las cuentas y las borra.
3. Copia antes los pares con diferencia a una pestaña `tolerancia` para revisarlos.
4. Si el saldo acumulado de una cuenta llega a 0, borra esas partidas.
5. Reconstruye las fórmulas de la columna Saldo (I).
6. Colorea y anota cada partida que queda (azul, amarillo o sin color).
7. Genera la hoja **`Resumen pendientes`**: una tabla con una fila por cada partida pendiente.

---

## Paso 0: Tipos de datos
```typescript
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
```

**Explicación**
- `Cell` es lo que Excel devuelve en cada celda al leer valores (texto, número o booleano). Se declara porque Office Scripts prohíbe `any`.
- `Tx` es **una partida**: fila real de Excel, debe, haber y concepto.
- `Account` es **una cuenta**: su fila de cabecera (`headerRow`, necesaria para copiarla luego a la pestaña `tolerancia`), código, nombre y lista de partidas.
- `PairInfo` es **un par conciliado con diferencia**: cuenta, las dos filas (`row1`, `row2`), importe y la diferencia exacta (`diff`).

---

## Paso 1: Parámetros y validación
```typescript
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
```

**Explicación**
- Los comentarios `@param` son los que Office Scripts usa para describir los parámetros al ejecutar el script.
- **Validación de la tolerancia:** `Number.isFinite` descarta valores no numéricos (texto, `NaN`, infinito) y se rechazan los negativos. Se lanza un error **antes de modificar el libro**, así que una tolerancia mal escrita no deja nada a medias.
- **Normalización de la modalidad:** `trim()` quita espacios, `toLowerCase()` pasa a minúsculas y `normalize("NFD")` junto con el `replace` quita los acentos (así `Genérico` y `generico` valen igual).
- Se aceptan `m`, `g`, `mensual` y `generico`. Cualquier otro valor lanza un error.
- `esMensual` es un booleano que se usa más adelante, en el paso 6.

---

## Paso 2: Localizar la hoja, leer los datos y reconocer los tipos de fila
```typescript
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
```

**Explicación**
- Si no existe la hoja `Cuentas corrientes`, avisa y termina sin tocar nada.
- `getBlock()` devuelve siempre **A1:K{última fila}**. Así la posición en la lista equivale siempre al número de fila de Excel menos 1, aunque el rango usado empiece o acabe en otro sitio.
- `values` es la tabla de valores leída. Es `let` porque se vuelve a leer tras cada borrado.
- **Reconocimiento de filas:**
  - *Cabecera de cuenta*: columna A numérica (el código) y columna B de texto con más de 3 caracteres.
  - *Prefijo*: los dos primeros dígitos del código (`40`, `41`, `43`…), que se usa en el paso 6.
  - *Fila de total*: la columna E contiene exactamente `Total cuenta`.
  - *Partida*: número en Debe o en Haber (el 0 vale) y que no sea cabecera ni total.

---

## Paso 3: Reglas de emparejado
```typescript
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
```

**Explicación**
- Aquí solo se **decide** qué filas van juntas; todavía no se borra nada.
- **Cambio importante respecto a la versión anterior:** ya no hay reglas distintas por tipo de cuenta. **Todas las cuentas** admiten tolerancia, y el valor lo marca el parámetro `tolerancia`.
- Cada partida `i` se compara con las siguientes `j` de la misma cuenta. El importe de una partida es el lado que no sea 0.
- Solo se emparejan partidas de **lados contrarios** (una al debe y otra al haber).
- Se calcula `diff` como la diferencia absoluta de importes:
  - `diff === 0`: par **exacto**. Las dos filas se marcan para borrar.
  - `diff <= tolerancia + 0.000000001`: par **con tolerancia**. Se borran igual y además se guardan en `tolerancePairs`. El pequeño margen `0.000000001` evita que una diferencia de `0,05` calculada como `0.05000000000000071` se rechace por error de decimales binarios.
- `usedIdx` impide usar una partida en dos pares, y el `break` pasa a la siguiente `i` en cuanto una encuentra pareja.
- El emparejado es **voraz**: gana la primera partida que encaja, en el orden de la hoja.

---

## Paso 4: Recorrer la hoja y agrupar por cuenta
```typescript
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
```

**Explicación**
- Es una máquina de estados: recorre las filas de arriba abajo y recuerda la cuenta actual (`currentAccount`).
- Al llegar a una **cabecera**: procesa la cuenta anterior (si la había) y abre una nueva.
- Al llegar a una fila **Total cuenta**: procesa la cuenta y la cierra.
- Al llegar a una **partida** dentro de una cuenta: la añade a la lista (`r + 1` porque la lista empieza en 0 y las filas de Excel en 1).
- La última línea cubre un listado que termine sin fila de total.
- Hasta aquí no se ha modificado nada en Excel.

---

## Paso 5: Pestaña `tolerancia` (antes de borrar nada)
```typescript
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
```

**Explicación**
- Se crea **antes de borrar**, mientras las filas siguen en su sitio, para poder copiarlas con su formato.
- Si ya existía una pestaña `tolerancia`, se elimina y se crea de nuevo (así no se acumulan ejecuciones).
- Copia los **anchos de columna**, porque copiar formato no los copia, y la **cabecera** (filas 1 a 7). El título incluye la tolerancia usada, por ejemplo `±0,05 €`.
- `copyRow` copia una fila en dos pasos: primero el **formato** y luego los **valores** (no las fórmulas: las del saldo son relativas y, en otra hoja, apuntarían a celdas equivocadas). Fuerza siempre 11 columnas, rellenando con `""`, para evitar el error de dimensiones de `setValues`.
- La pestaña se organiza por cuenta: fila gris de la cuenta, luego cada par con sus dos partidas una encima de otra y, en la columna K de la primera, la diferencia (`dif. 0,03 €`). Entre cuentas queda una fila en blanco.
- Sirve para el **check visual** de los pares que se han dado por buenos con diferencia.

---

## Paso 6: Borrar los pares conciliados
```typescript
    // ---- 3. borrar los pares ----
    // de abajo hacia arriba! si borro de arriba abajo las filas se van moviendo
    // y los numeros que guarde ya no apuntan a lo que toca
    pairsToDelete.sort((a, b) => b - a);
    for (const row of pairsToDelete) {
        sheet.getRange(`${row}:${row}`).delete(ExcelScript.DeleteShiftDirection.up);
    }
```

**Explicación**
- Se borra **de abajo hacia arriba**. Al borrar una fila, las de debajo suben una posición; si se borrara de arriba abajo, los números de fila guardados dejarían de apuntar a lo que se quiere borrar.
- `getRange("14:14")` selecciona la fila entera y `delete(up)` la elimina desplazando el resto hacia arriba.

---

## Paso 7: Limpieza por saldo cero
```typescript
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
```

**Explicación**
- **Idea:** si el saldo acumulado de una cuenta llega a 0 en una partida, todo lo anterior (desde el último cero) está compensado y se puede borrar.
- Tras el borrado de pares, las filas han cambiado, así que **se vuelve a leer la hoja**.
- El saldo se **calcula en el propio script** (`running += debe - haber`) en vez de leer la columna I, para no depender de fórmulas rotas (`#REF!`) ni de que Excel haya recalculado.
- `segRows` acumula las partidas desde el último cero. Cuando `Math.round(running * 100) === 0` (redondeo a céntimos para evitar problemas de decimales), esas partidas pasan a `accDel` y se reinicia.
- Al llegar al **Total cuenta**:
  - Si **todas** las partidas de la cuenta quedan conciliadas, se borra el bloque entero (cabecera, partidas, total y la fila en blanco siguiente si está vacía).
  - Si no, solo se borran las partidas conciliadas.
- Se borra otra vez de abajo hacia arriba.

---

## Paso 8: Reconstruir las fórmulas de saldo
```typescript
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
```

**Explicación**
- Tras borrar filas, las fórmulas pueden quedar rotas o apuntar mal. Se vuelven a leer valores **y fórmulas** para comparar lo que hay con lo esperado.
- Fórmula esperada de cada partida:
  - Primera de la cuenta: `=G{fila}-H{fila}`
  - Siguientes: `=G{fila}-H{fila}+I{fila anterior}`
- `prevSaldoRow` se reinicia en cada cabecera y en cada total, así que **el saldo nunca pasa de una cuenta a otra**.
- Solo se reescribe la celda si contiene `#REF!` o es distinta de la esperada.
- Las filas **Total cuenta** no se tocan aquí (para eso está el script 2).

---

## Paso 9: Colores, notas y recogida del resumen
```typescript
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
```

**Explicación**

**Reglas** (se colorean las columnas D a J y se escribe una nota en la K):

| Situación | Color | Nota en K | Tipo en el resumen |
|---|---|---|---|
| Concepto empieza por `Su Fra.` (cuentas 40, 41…) o `Nuestra Fra.` (cuenta 43) | Azul `#B4C6E7` | `No vemos el pago` | `Falta pago` |
| Otra partida con fecha de los últimos 6 días del mes anterior **(solo modalidad M)** | Sin color | `En espera` | `En espera` |
| Resto | Amarillo `#FFFF00` | `Falta factura` | `Falta factura` |

**Qué significa cada tipo, para las incidencias**
- **Falta pago:** hay factura pero no se ve el pago. Se pregunta si está pagada o se pide el justificante.
- **Falta factura:** hay un movimiento (pago, cobro, transferencia…) sin factura que lo respalde. Se pide la factura.
- **En espera:** es demasiado reciente para reclamar.

**Detalles del código**
- Las fechas se comparan como **números de serie de Excel** (días enteros), para que no influyan la zona horaria ni el cambio de hora.
- `prevMonthEnd` usa `new Date(año, mes, 0)`: el "día 0" del mes actual es el último día del mes anterior. La ventana "en espera" va de `fin de mes - 5` a `fin de mes` (6 días naturales).
- **Modalidad:** `esMensual && ...` hace que en modalidad **G** nunca se marque "En espera": esas partidas pasan a `Falta factura`.
- `curPrefix`, `cuentaActual` y `proveedorActual` se actualizan en cada cabecera para saber a qué cuenta pertenece cada partida.
- **Recogida del resumen:** por cada partida que queda se guarda `[cuenta, proveedor, tipo, fecha, concepto, importe]`.
  - El importe es el **individual** (debe si lo hay, si no haber, en valor absoluto), no el saldo acumulado.
  - Se **excluyen** las filas cuyo concepto empieza por "Saldos anteriores" o "Saldo anterior" (comparación sin acentos, sin mayúsculas y con espacios normalizados), porque son saldos de apertura y no documentos pendientes.

---

## Paso 10: Hoja `Resumen pendientes`
```typescript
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
```

**Explicación**
- La hoja se **regenera en cada ejecución** (si existe, se borra y se crea de nuevo), para no acumular duplicados.
- Columnas: `Cuenta`, `Proveedor`, `Tipo`, `Fecha`, `Concepto`, `Importe`.
- Se convierte en una **tabla de Excel** (`TablaResumenPendientes`, estilo `TableStyleMedium2`), lo que da filtros y ordenación en cada columna sin hacer nada más.
- Formatos: fecha `dd/mm/yyyy` e importe con formato local español (`#.##0,00`). Después se autoajustan las columnas y se fijan anchos para las más largas.
- **Uso típico:** filtrar por `Tipo` o por `Proveedor`, copiar las filas y pegarlas en el aviso al cliente o en la incidencia.

---

## Flujo de trabajo iterativo
Los scripts están pensados para **usarse una y otra vez** mientras se trabaja:
1. Se ejecuta el conciliador y se obtiene el resumen.
2. Se trabaja con él (se reclaman facturas, se piden justificantes, se contabilizan partidas).
3. Se vuelve a pegar el mayor actualizado y se ejecuta de nuevo: la hoja `tolerancia` y la hoja `Resumen pendientes` se regeneran con lo que sigue pendiente.
4. Se puede ejecutar `arreglar_formulas.ts` en cualquier momento para limpiar fórmulas rotas.

---

## Limitaciones y cosas a vigilar del Script 1
- El emparejado es automático por importe y signo contrario: **no mira concepto ni fecha**. Con varias partidas del mismo importe puede emparejar una equivocada.
- Ahora la tolerancia se aplica a **todas** las cuentas, incluidas las de clientes. Con tolerancias altas aumenta el riesgo de falsos emparejados, así que conviene revisar la hoja `tolerancia`.
- Las hojas `tolerancia` y `Resumen pendientes` se **borran y recrean** en cada ejecución: cualquier cambio manual en ellas se pierde.
- Si una cuenta se queda sin partidas solo por el emparejado de pares, conserva su cabecera y su fila de total vacías.
- El formato numérico de la columna Importe (`#.##0,00`) es local: está pensado para Excel con configuración regional española.
- Si no quedara ninguna partida pendiente, la hoja de resumen se crearía solo con la fila de encabezados; conviene probar ese caso con un libro concreto.
- Si las filas "Total cuenta" son valores fijos y no `SUM`, no se recalculan al borrar filas (para eso, `arreglar_formulas.ts`).

---

# SCRIPT 2: `arreglar_formulas.ts`

**Objetivo:** corregir **solo** las fórmulas de Saldo (columna I) y de las filas "Total cuenta". No borra filas ni cambia colores o notas, así que se puede ejecutar en cualquier momento.

---

## Paso 0: Inicio y lectura de datos
```typescript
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
```

**Explicación**
- `ARREGLAR_TOTALES` es un interruptor. En `true` también arregla las filas "Total cuenta". Si se pone en `false`, solo se arreglan los saldos de las partidas.
- Como en el script 1, se lee siempre A1:K{última fila}, de modo que la posición en la lista y el número de fila coincidan.
- Se leen **dos tablas**: `values` (lo que se ve en cada celda) y `formulas` (la fórmula escrita en cada celda). Con `formulas` se comprueba qué hay escrito, no solo el resultado.

---

## Paso 1: Funciones auxiliares
```typescript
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
```

**Explicación**
- `isAccountHeader`, `isTotalRow` e `isTransaction` son las mismas que en el script 1.
- `setIfDifferent(r, colIdx, colLetter, expected)` es la pieza clave:
  1. Lee la fórmula actual de esa celda (`formulas[r-1][colIdx]`).
  2. La **normaliza**: quita los `$` y pasa a mayúsculas, de modo que `=g5-h5` y `=G5-H5` cuentan como iguales.
  3. Si ya es igual a la esperada, **no hace nada** y devuelve `false`.
  4. Si es distinta, escribe la fórmula esperada y devuelve `true`.
  - El valor devuelto sirve para **contar** cuántas celdas se han corregido.

---

## Paso 2: Recorrido por cuentas y corrección
```typescript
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
```

**Explicación**
- Variables de estado:
  - `inAccount`: indica si se está dentro de una cuenta.
  - `firstTxRow` y `prevTxRow`: primera y última partida de la cuenta actual.
  - `fixedSaldos` y `fixedTotales`: contadores para el mensaje final.
- Aquí el bucle va de `r = 1` hasta el final y usa `values[r - 1]`, así que `r` es **directamente el número de fila de Excel**.
- Al llegar a una **cabecera**: se reinicia el estado de la cuenta.
- Al llegar a una **partida**:
  - Si es la primera de la cuenta: `=G{r}-H{r}`.
  - Si no: `=G{r}-H{r}+I{partida anterior}`.
  - Se anota cuál fue la primera y la última.
- Al llegar al **Total cuenta** (si `ARREGLAR_TOTALES` está activo y la cuenta tiene partidas):
  - Debe total: `=SUM(G{primera}:G{última})`
  - Haber total: `=SUM(H{primera}:H{última})`
  - Saldo total: `=I{última}` (el saldo de la última partida)
- Al terminar, `console.log` muestra cuántas celdas ha corregido. Se ve en el panel de resultados del editor de scripts.

---

# SCRIPT 3: `cotejar_555.ts`

**Objetivo:** buscar en `Cuentas corrientes` cada partida de la pestaña `555`. Si la encuentra, la pinta en amarillo en la 555 y escribe en la columna K dónde está (con enlace a la celda).

**Suposición importante:** la pestaña `555` tiene el mismo formato de columnas que `Cuentas corrientes` (Fecha en D, Concepto en E, Debe en G, Haber en H). Si no fuera así, habría que ajustar los índices.

---

## Paso 0: Tipos de datos
```typescript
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
```

**Explicación**
- `Cell` es el mismo tipo que en los otros scripts.
- `Entry` representa **una partida** ya preparada para comparar:
  - `amount`: importe en **valor absoluto** y redondeado a 2 decimales.
  - `side`: `+1` si va al debe, `-1` si va al haber.
  - `code`, `name`, `fecha` y `concepto`: datos para construir la nota de la columna K.
  - `used`: marca si esa partida de Cuentas corrientes ya se ha emparejado con una de la 555. Así cada partida se usa **una sola vez**.

---

## Paso 1: Configuración y comprobación de hojas
```typescript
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
```

**Explicación**
Estas constantes son lo que se puede ajustar sin tocar la lógica:

| Constante | Valor actual | Efecto |
|---|---|---|
| `SHEET_CUENTAS` / `SHEET_555` | nombres de las pestañas | Deben coincidir exactamente con los de tu libro |
| `PREFIJOS` | `["40","41","43"]` | Qué cuentas de Cuentas corrientes se consideran. `[]` = todas |
| `TOLERANCIA` | `1` | Diferencia máxima admitida en euros. `0` = solo importes exactos |
| `SOLO_LADO_OPUESTO` | `false` | Con `true`, solo se cotejan debe contra haber y no se mira el mismo lado |
| `COLOR` | amarillo | Color de las partidas cotejadas en la 555 |
| `COLOR_EXACTO` | verde `#A9D08E` | Fondo de la nota en K cuando el importe es exacto |
| `COL_NOTA` | `K` | Columna donde se escribe la nota |

Después se buscan las dos hojas. Si falta alguna, el script avisa y termina sin hacer nada.

---

## Paso 2: Funciones auxiliares
```typescript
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
```

**Explicación**
- `readBlock(ws)` lee cualquier hoja como A1:K{última fila} (igual que en los otros scripts). Devuelve una lista vacía si la hoja está vacía.
- `isAccountHeader`, `isTotalRow` e `isTransaction`: las mismas reglas de siempre.
- `round2` redondea a céntimos. Se usa para que las comparaciones de importes no fallen por decimales binarios (`0.1 + 0.2`).
- `fmtFecha` convierte el número de serie de Excel a `dd/mm/aaaa` para la nota. Usa `Date.UTC` y los métodos `getUTC...` para que el resultado **no dependa de la zona horaria**.
- `toEntry` transforma una fila en una `Entry`:
  - Calcula el neto `debe - haber` (redondeado).
  - `amount` es su valor absoluto y `side` su signo.
  - Guarda el número de fila, cuenta, fecha y concepto.
  - La **partida es siempre un neto único**: un debe de 100 y un haber de 0 da `amount = 100`, `side = +1`.

---

## Paso 3: Leer las partidas de Cuentas corrientes
```typescript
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
```

**Explicación**
- Recorre `Cuentas corrientes` y construye la lista `candidatas`.
- Al encontrar una **cabecera**, guarda el código y el nombre de la cuenta y decide con `accionable` si esa cuenta entra en el cotejo, según `PREFIJOS`.
- Al encontrar una fila **Total cuenta**, se desactiva `accionable` para no leer nada hasta la siguiente cabecera.
- Solo se añaden las partidas de cuentas "accionables" y con importe mayor que 0 (las partidas con neto 0 no sirven para cotejar).
- Se guarda `i + 1` como número de fila: el número real de Excel, necesario para el hipervínculo.

---

## Paso 4: Leer las partidas de la hoja 555
```typescript
  // ---------- 2. Partidas de la hoja 555 ----------
  const vals555 = readBlock(sheet555);
  const entradas555: Entry[] = [];
  for (let i = 0; i < vals555.length; i++) {
    const row = vals555[i];
    if (isTransaction(row)) {
      entradas555.push(toEntry(row, i + 1, 555, "555"));
    }
  }
```

**Explicación**
- Recorre la hoja `555` y guarda cada partida con `toEntry`. En esta hoja no se filtra por cuenta ni se exige cabecera: cualquier fila con importe en Debe o Haber cuenta como partida a cotejar.
- Para estas partidas el código y el nombre de cuenta son fijos (`555`).

---

## Paso 5: Limpiar marcas de ejecuciones anteriores
```typescript
  // ---------- 3. Limpiar marcas anteriores de este script ----------
  for (const e of entradas555) {
    const rng = sheet555.getRange(`D${e.row}:J${e.row}`);
    if (rng.getFormat().getFill().getColor().toUpperCase() === COLOR.toUpperCase()) {
      rng.getFormat().getFill().clear();
    }
    sheet555.getRange(`${COL_NOTA}${e.row}`).clear(ExcelScript.ClearApplyTo.all);
  }
```

**Explicación**
- Permite **ejecutar el script varias veces** sin que se acumulen marcas antiguas.
- Para cada partida de la 555:
  - Si el relleno de D:J es exactamente el amarillo del script, se quita. No se toca ningún otro color que pudieras haber puesto a mano.
  - Se borra por completo la celda K (contenido, formato e hipervínculo).

---

## Paso 6: El cotejo (emparejar por importe)
```typescript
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
```

**Explicación**

**Estructuras:** `Match` guarda cada pareja encontrada (partida de la 555, partida de Cuentas corrientes, diferencia y si fue del mismo lado). `matched555` es el conjunto de filas de la 555 que ya tienen pareja.

**Orden de búsqueda (tres bucles anidados):**
1. **Primero** se buscan coincidencias en el **lado opuesto**, que es lo lógico contablemente (un haber en la 555 aplicado a un debe de una factura).
2. **Después** (si `SOLO_LADO_OPUESTO` es `false`) se buscan en el **mismo lado**. Se marcan con un aviso.
3. Dentro de cada modo, primero se prueba con **diferencia 0** (exacto) y luego con la **tolerancia** (1 €).

El orden efectivo de intentos es por tanto:
1. Lado opuesto, importe exacto
2. Lado opuesto, hasta 1 € de diferencia
3. Mismo lado, importe exacto
4. Mismo lado, hasta 1 € de diferencia

**Elección de la mejor candidata:** para cada partida de la 555 que aún no tiene pareja, se recorren las candidatas libres. Se descartan las del lado incorrecto para ese modo y las que superan la tolerancia. De las restantes se elige la de **menor diferencia**. Si se encuentra, se marca como usada y se anota la pareja.

**Consecuencias a tener en cuenta**
- Cada partida de Cuentas corrientes se empareja **como máximo una vez** (relación uno a uno).
- Dentro de cada pasada, las partidas de la 555 se procesan en el orden de la hoja, así que las primeras tienen prioridad si hay varias candidatas iguales.
- Solo se compara por **importe**. No se tiene en cuenta el concepto, ni la fecha, ni combinaciones de varias facturas que sumen un cobro.

---

## Paso 7: Marcar el resultado en la hoja 555
```typescript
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
```

**Explicación**
- Para cada pareja encontrada:
  1. Se pinta de **amarillo** la fila de la 555 (columnas D a J).
  2. Se construye la **nota** con el texto `Cuentas corrientes · fila N · cuenta nombre · fecha`.
  3. Si hay diferencia de importe, se añade `· dif. 0,40 €`.
  4. Si la pareja es del mismo lado, se añade `· ⚠ mismo lado del asiento`.
  5. La nota se escribe en la columna K como **hipervínculo** (`setHyperlink`). Al hacer clic, Excel salta a la celda D de esa fila en `Cuentas corrientes`. El `screenTip` muestra el concepto al pasar el ratón.
  6. Si la diferencia es exactamente 0, el fondo de la celda K se pone **verde** (`COLOR_EXACTO`), para distinguir de un vistazo las coincidencias exactas de las aproximadas.
- Las partidas de la 555 que no encontraron pareja reciben el texto `sin cotejar` en K.
- Al terminar, `console.log` muestra el resumen: partidas en 555, cotejadas y sin cotejar.

---

## Cómo interpretar el resultado en la hoja 555
| Lo que ves | Significado |
|---|---|
| Fila amarilla + K con fondo **verde** | Coincidencia por importe exacto |
| Fila amarilla + K sin color, con `dif. X €` | Coincidencia aproximada (dentro de la tolerancia) |
| K con `⚠ mismo lado del asiento` | El importe coincide, pero va al mismo lado del asiento: revisar con más cuidado |
| Fila sin color + `sin cotejar` | No se encontró ninguna partida equivalente |

## Limitaciones y cosas a vigilar del Script 3
- Los números de fila de los hipervínculos corresponden al estado de `Cuentas corrientes` **en el momento de ejecutar**. Si después se borran o insertan filas, los enlaces quedan desplazados. La nota incluye cuenta y fecha precisamente para poder localizar la partida aunque eso pase.
- Con 1 € de tolerancia aumenta la posibilidad de falsos emparejados en importes pequeños. Las notas con diferencia conviene revisarlas.
- Como el cotejo es solo por importe, si hay varias partidas con el mismo importe puede asociar una equivocada.
