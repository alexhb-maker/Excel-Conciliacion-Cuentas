# Excel: conciliación de cuentas corrientes en minutos, no en horas

Tres **Office Scripts** (TypeScript para Excel) que automatizan la conciliación de cuentas corrientes de proveedores, acreedores y clientes a partir del listado de mayor, generan una **lista resumen de pendientes** para abrir incidencias y avisar al cliente de lo que falta, y cotejan la cuenta 555 (partidas pendientes de aplicar).

**La idea:** una conciliación que a mano lleva unas 4 horas queda en menos de 1 (estimación del autor, sobre carteras de pymes españolas). Y no es un proceso de un solo uso: los scripts se pueden ejecutar y volver a ejecutar mientras se trabaja, sacando listados nuevos cada vez con lo que sigue pendiente.

> **Privacidad:** este repositorio no contiene datos reales. El Excel de `data/` está **anonimizado**: nombres de cuentas, conceptos, documentos y contrapartidas sustituidos por valores genéricos, e importes grandes alterados con una constante (las sumas, los pares y las tolerancias siguen funcionando igual). No subas nunca listados de clientes reales: el `.gitignore` bloquea los `.xlsx` salvo el de ejemplo.

## Contenido

| Archivo | Qué hace |
|---|---|
| [`src/conciliador.ts`](src/conciliador.ts) | Concilia partidas, limpia saldos a cero, rehace fórmulas, colorea lo pendiente y genera la hoja `Resumen pendientes` |
| [`src/arreglar_formulas.ts`](src/arreglar_formulas.ts) | Solo repara las fórmulas de saldo y de "Total cuenta" |
| [`src/cotejar_555.ts`](src/cotejar_555.ts) | Coteja la pestaña `555` con `Cuentas corrientes` y marca dónde está cada partida |
| [`data/ejemplo_cuentas_demo.xlsx`](data/ejemplo_cuentas_demo.xlsx) | Libro de ejemplo anonimizado (64 cuentas, 847 partidas y una hoja 555 con 83 partidas) |
| [`docs/documentacion_detallada.md`](docs/documentacion_detallada.md) | Explicación paso a paso de cada script |

## Cómo usarlos

1. Abre el libro en Excel (versión web o escritorio compatible con Office Scripts).
2. Pestaña **Automatizar → Nuevo script**.
3. Pega el contenido del `.ts` que quieras ejecutar y guárdalo.
4. Pulsa **Ejecutar**.

El conciliador pide dos parámetros al ejecutarse:

| Parámetro | Valores | Efecto |
|---|---|---|
| `tolerancia` | número ≥ 0 (por defecto `0,05`) | Diferencia máxima en euros para dar por conciliado un par debe/haber |
| `modalidad` | `M` (mensual) o `G` (genérico) | En **M** se aplica la regla de "en espera" (partidas de los últimos 6 días del mes anterior); en **G** no |

### Flujo de trabajo recomendado

1. Pega el mayor en `Cuentas corrientes` tal cual sale del programa contable y ejecuta **`conciliador.ts`**.
2. Revisa la hoja `tolerancia` (pares dados por buenos con diferencia) y trabaja con la hoja **`Resumen pendientes`**: filtra por proveedor o por tipo y prepara las incidencias y los avisos al cliente.
3. Mientras trabajas puedes ejecutar **`arreglar_formulas.ts`** cuando quieras para limpiar fórmulas rotas.
4. Pega el mayor de la cuenta 555 en su pestaña y ejecuta **`cotejar_555.ts`**.
5. Vuelve a pegar el mayor actualizado y repite: cada ejecución regenera los listados con lo que sigue pendiente.

Ejecuta el cotejo **después** del conciliador: este borra filas y los hipervínculos de la 555 apuntan a números de fila concretos.

### Formato de hoja esperado

Hoja `Cuentas corrientes` con el formato de un listado contable: filas 1 a 7 de cabecera y, desde la fila 9, bloques por cuenta (fila gris con código y nombre, partidas, fila `Total cuenta`).

| Col. | Contenido | Col. | Contenido |
|---|---|---|---|
| A | Cuenta | F | Documento |
| B | Descripción | G | Debe |
| C | Punteo | H | Haber |
| D | Fecha | I | Saldo (fórmula) |
| E | Concepto | J | Contrapartida |
|   |   | K | Notas (las escriben los scripts) |

La hoja `555` debe tener el mismo formato de columnas.

## Reglas del conciliador

1. **Pares debe/haber** dentro de cada cuenta, de lados contrarios y con el mismo importe. Todas las cuentas admiten la tolerancia elegida; los pares con diferencia se copian a una pestaña `tolerancia` (con el mismo formato) para revisarlos.
2. **Saldo cero**: si el saldo acumulado de una cuenta llega a 0, esa partida y las anteriores se eliminan (ya están conciliadas).
3. **Fórmulas** de saldo rehechas (`=G-H` la primera, `=G-H+I anterior` las siguientes).
4. **Colores y notas** (columna K) para lo que queda:

| Situación | Color | Nota | Tipo en el resumen |
|---|---|---|---|
| Concepto empieza por `Su Fra.` (40, 41…) o `Nuestra Fra.` (43) | Azul | `No vemos el pago` | `Falta pago` |
| Otra partida con fecha de los últimos 6 días del mes anterior (solo modalidad M) | Sin color | `En espera` | `En espera` |
| Resto | Amarillo | `Falta factura` | `Falta factura` |

5. **Hoja `Resumen pendientes`**: tabla de Excel filtrable con una fila por partida pendiente (`Cuenta`, `Proveedor`, `Tipo`, `Fecha`, `Concepto`, `Importe`). Se excluyen los saldos de apertura (`Saldos anteriores`). Se regenera en cada ejecución.

### Qué hacer con cada tipo de pendiente

| Tipo | Significa | Acción típica |
|---|---|---|
| `Falta pago` | Hay factura y no se ve el pago | Preguntar si está pagada o pedir el justificante |
| `Falta factura` | Hay un movimiento (pago, cobro…) sin factura que lo respalde | Pedir la factura |
| `En espera` | Demasiado reciente para reclamar | No hacer nada todavía |

## Reglas del cotejo con la 555

- Compara por **importe**, primero en el lado opuesto del asiento y luego en el mismo lado (con aviso `⚠`), primero exacto y luego con tolerancia (por defecto **1 €**).
- Las partidas cotejadas se pintan en amarillo en la 555; en la columna K se escribe el destino con **hipervínculo**. Si el importe es exacto, la celda K queda en verde.
- Las que no encuentran pareja quedan como `sin cotejar`.
- Parámetros ajustables al inicio de `cotejar_555.ts`: `PREFIJOS`, `TOLERANCIA`, `SOLO_LADO_OPUESTO`, colores.

## Probar con los datos de ejemplo

El libro `data/ejemplo_cuentas_demo.xlsx` tiene la hoja `START` (instrucciones), `Cuentas corrientes` (64 cuentas ficticias: `PROVEEDOR 001`, `ACREEDOR 001`, `CLIENTE 001`…) y `555`. Ejecuta primero `conciliador.ts` (tolerancia `0,05`, modalidad `M`) y después `cotejar_555.ts`.

Resultado esperado (calculado con una réplica en Python de la lógica de los scripts, ejecutada el 28/12/2026; no con una ejecución real en Excel):

| Paso | Resultado esperado |
|---|---|
| Pares debe/haber | 281 pares (562 filas) eliminados, de los cuales **5 pares con diferencia** (van a la pestaña `tolerancia`) |
| Saldo cero | 30 filas más eliminadas por quedar conciliadas |
| Colores y notas | 148 partidas `Falta pago` (azul), 99 `Falta factura` (amarillo) y 8 `En espera` |
| Hoja `Resumen pendientes` | 252 filas (las 255 pendientes menos 3 saldos de apertura) |
| Modalidad `G` | Mismo resultado pero sin `En espera`: las 8 pasan a `Falta factura` |
| Cotejo 555 | 44 partidas cotejadas (11 con importe exacto en verde, 15 con aviso de mismo lado) y 39 `sin cotejar` |

Las partidas `En espera` dependen de la fecha en la que se ejecute el script (ventana de los últimos 6 días del mes anterior), así que ese número cambiará según el mes.

## Limitaciones conocidas

- El emparejado es voraz y **solo por importe y signo**: no mira concepto ni fecha. Con importes repetidos puede emparejar la partida equivocada; por eso existen la pestaña `tolerancia` y las notas de la 555 para el check visual.
- La tolerancia del conciliador se aplica a **todas** las cuentas. Con valores altos aumenta el riesgo de falsos emparejados.
- Las hojas `tolerancia` y `Resumen pendientes` se borran y recrean en cada ejecución: no guardes cambios manuales en ellas.
- Si una cuenta se queda sin partidas solo por el emparejado de pares, conserva su cabecera y su fila de total vacías.
- El formato de importe de `Resumen pendientes` (`#.##0,00`) es local y está pensado para Excel con configuración regional española.
- Los números de fila de los hipervínculos de la 555 corresponden al estado de `Cuentas corrientes` en el momento de ejecutar.
- Las filas `Total cuenta` deben ser fórmulas `SUM` para recalcularse al borrar filas (o usar `arreglar_formulas.ts`).
- Los textos de las notas (`No vemos el pago`, `Falta factura`…) están en el código y se pueden cambiar.

## Licencia

MIT. Ver [LICENSE](LICENSE).
