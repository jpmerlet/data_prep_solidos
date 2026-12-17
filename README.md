# data_prep_solidos

Extracción de los libros de muestreo diario ("REPORTE DIARIO MUESTREO
METALURGICO") a un dataset ordenado en formato largo, centrado en la familia
de mediciones "% Solido" pero capturando todas las mediciones presentes
(pH, OD, % Pasante / P80, Lectura densimetro, % Humedad, HORA, ...), y luego
a un archivo de carga para OpLog.

> Nota: los nombres de archivos, columnas, opciones y la salida de consola de
> los scripts se mantienen tal como aparecen en el código (en inglés).

## Resumen

El laboratorio de muestreo de la planta llena una hoja Excel por día, con
varias tablas por área armadas a mano (MOLIENDA, LIXIVIACIÓN, CCD, CIP, RELAVE,
BX-0023, ...) con lecturas horarias. El formato cambia de un mes a otro y las
celdas se digitan a mano, por lo que los datos no se pueden leer con rangos de
celdas fijos. El pipeline tiene dos etapas:

```
data/raw/*.xlsx ──► [1] src/extract_solidos.py ──► data/processed/solidos_long.csv  (+ .parquet)
 (libros de                                         data/processed/resumen_turno_cp.csv
  muestreo diario)                                  data/processed/extraction_report.txt
                                                          │
                                                          ▼
                    [2] src/build_carga_oplog.py ──► data/processed/carga_oplog.xlsx
                                                     (carga OpLog: ventanas de 2 h × ubicaciones)
```

1. **Extracción**: encuentra cada bloque de tabla en cada hoja a partir de su
   eje de horas, lee los encabezados de área / ubicación / medición sobre él,
   limpia cada celda (reparación de errores de digitación, valores centinela,
   porcentajes 0-100 vs 0-1) y escribe una fila por lectura. Nada se descarta en
   silencio: cada decisión de limpieza deja un `flag`, y cada corrección
   estructural queda registrada en `extraction_report.txt`.
2. **Construcción OpLog**: conserva las lecturas `% Solido` utilizables, las
   asigna a las columnas de ubicación de la plantilla y las promedia en ventanas
   de 2 horas.

## Contenido del paquete

El código son dos scripts independientes: biblioteca estándar + `pandas` +
`openpyxl`. No se importan entre sí; la etapa 2 solo lee el CSV de la etapa 1.

| archivo | función |
|---|---|
| `src/extract_solidos.py` | etapa 1 — libros originales → tabla larga |
| `src/build_carga_oplog.py` | etapa 2 — tabla larga → `carga_oplog.xlsx` |
| `requirements.txt` | `openpyxl`, `pandas` (`pyarrow` opcional) |
| `README.md` | este documento |

La carpeta `data/` **no** se incluye. La plantilla
`data/template_carga_oplog.xlsx` es solo de referencia: su formato está
reproducido en el código (`MAPPING` en `build_carga_oplog.py`), así que no se
necesita para ejecutar.

## Datos de entrada (no incluidos — obtener por separado)

Ubicar los libros de muestreo en `data/raw/`. Los usados hasta ahora:

| archivo | cubre |
|---|---|
| `REPORTE DIARIO MUESTREO METALURGICO ENERO 2026 FULL.xlsx` | ene 2026 (31 hojas) |
| `REPORTE DIARIO MUESTREO METALURGICO FEBRERO 2026 FULL.xlsx` | feb 2026 (28 hojas) |
| `Reporte Diario de Muestreo Metalúrgico  turno dia 10-08-2026.xlsx` | libro acumulativo, mar – 10 ago 2026 (138 hojas) |
| `Reporte Diario de Muestreo turno dia  06-09-26.xlsx` | libro acumulativo más reciente, mar – 6 sep 2026 (138 hojas) |

> **Los libros acumulativos se traslapan.** Cada nueva edición del libro
> acumulativo vuelve a incluir las fechas anteriores. Nunca leer dos ediciones
> juntas: los días traslapados se contarían dos veces. Usar `--include` para
> elegir los archivos de cada corrida (ver más abajo). Los nombres de archivo
> tienen dobles espacios; ponerlos entre comillas o usar un patrón (glob).
>
> Las ediciones `10-08-2026` y `06-09-26` comparten 131 días con valores
> idénticos, pero **ninguna está completa**: del 4 al 10 de agosto solo están en
> `10-08-2026`, y el 29 de agosto y del 1 al 6 de septiembre solo en
> `06-09-26`. Si se necesita esa semana de agosto, procesar `10-08-2026` en su
> propia carpeta `--out` y tomar esos días de ahí.

## Inicio rápido

Python 3.11+ (desarrollado en 3.11.9). Desde la raíz del repositorio:

```
pip install -r requirements.txt

# etapa 1 – todos los libros en data/raw (solo es seguro si no se traslapan)
python src/extract_solidos.py

# etapa 2 – lee data/processed/solidos_long.csv
python src/build_carga_oplog.py
```

Cada script imprime un resumen en la consola. Revisar `extraction_report.txt`
después de cada corrida de la etapa 1 (correcciones de fecha, títulos
recuperados, días faltantes, claves duplicadas; esta última debe ser `0`).

Ejemplo: procesar solo el libro acumulativo más reciente en una carpeta con
fecha, como se hizo para la corrida `data/processed/2026-09-06/`:

```
python src/extract_solidos.py --include "*06-09-26.xlsx" --out data/processed/2026-09-06
python src/build_carga_oplog.py --long data/processed/2026-09-06/solidos_long.csv --out data/processed/2026-09-06/carga_oplog.xlsx
```

Corridas de referencia guardadas en el repositorio:

* `data/processed/` — archivos mensuales de enero y febrero + acumulativo
  `10-08-2026` (2026-01-01 .. 2026-08-10, 197 días, 41.358 filas). Las
  estadísticas citadas en las secciones siguientes provienen de esta corrida.
* `data/processed/2026-09-06/` — solo el acumulativo `06-09-26` (2026-03-01 ..
  2026-09-06, 138 días, 28.109 filas; 52 días calendario ausentes en ese archivo).

## Ejemplo práctico — convertir un libro nuevo en archivo OpLog

Esta es la tarea habitual: el laboratorio envía una nueva edición del libro de
muestreo y hay que convertirla en un archivo de carga OpLog. Los pasos
siguientes corresponden a la corrida real de
`Reporte Diario de Muestreo turno dia  06-09-26.xlsx`. El resultado está en
`data/processed/2026-09-06/`.

**1. Copiar el archivo en `data/raw/`.** No cambiarle el nombre ni borrar las
ediciones anteriores: `--include` elige el archivo para la corrida.

**2. Ejecutar la etapa 1 solo sobre ese archivo, en una carpeta con fecha.** La
carpeta con fecha mantiene intactas las corridas anteriores. Sin `--out`, la
corrida sobrescribe `data/processed/`.

```
python src/extract_solidos.py --include "*06-09-26.xlsx" --out data/processed/2026-09-06
```

```
Files processed : 1
Hourly rows     : 28109
  % Solido rows : 10833
Summary rows    : 7055 -> resumen_turno_cp.csv
Date coverage   : 2026-03-01 .. 2026-09-06 (138 days)
Areas           : ['BX-0023', 'CCD', 'CIP', 'DETOXIFICACIÓN', 'LIXIVIACIÓN', 'MOLIENDA', ...]
Duplicate keys  : 0
Sheets skipped  : 0  |  date fixes: 0  (see extraction_report.txt)
```

**3. Revisar la corrida antes de seguir.** Mirar estas líneas de la salida de
consola y de `extraction_report.txt`:

| revisión | esperado | si no |
|---|---|---|
| `Duplicate keys` | `0` | se leyeron juntos dos libros que se traslapan; acotar `--include` |
| `Sheets skipped` | `0` | el reporte indica la hoja y el error. Normalmente es un formato nuevo que el detector de bloques no reconoce |
| `Date coverage` / días faltantes | el período esperado | los días faltantes se listan en el reporte. Comparar con las pestañas del libro |
| `Areas` | el conjunto habitual | aquí aparece un título de área nuevo o renombrado. Ver paso 5 |

**4. Ejecutar la etapa 2 sobre la tabla larga de esa corrida.**

```
python src/build_carga_oplog.py --long data/processed/2026-09-06/solidos_long.csv --out data/processed/2026-09-06/carga_oplog.xlsx
```

```
Windows written : 4560  (2280 Par / 2280 Impar)
Span            : 2026-03-01 07:00 .. 2026-09-07 08:00
Columns         : 15
Cells filled    : 17599 / 68400 (25.7%)
Readings placed : 9121 (each lands in 2 overlapping windows)
Windows w/ >1 reading averaged: 643
Unmapped % Solido readings    : 1432

per-column fill (values are fractions 0-1):
  Molino SAG                 997 windows  mean 0.7168  range 0.07-0.81
  Leach Tank 1              2115 windows  mean 0.5370  range 0.01-0.61
  Leach Tank 2                 0 windows  <-- EMPTY (no source data)
  ...
```

El resultado es la hoja `Carga`, con filas como estas:

| Date | Hasta | Shift | Molino SAG | … | Leach Tank 1 | Leach Tank 3 | … | Ventana | Rango |
|---|---|---|---|---|---|---|---|---|---|
| 2026-03-01 07:00 | 2026-03-01 09:00 | Día | | | | | | Impar | 07:00 - 09:00 |
| 2026-03-01 08:00 | 2026-03-01 10:00 | Día | | | 0.53 | 0.52 | | Par | 08:00 - 10:00 |
| 2026-03-01 09:00 | 2026-03-01 11:00 | Día | | | 0.53 | 0.52 | | Impar | 09:00 - 11:00 |

Para obtener la grilla de carga, filtrar `Ventana` en `Impar` en Excel, o
generar el archivo solo con esas ventanas usando `--only impar`.

**5. Leer el resumen por columna.** `Leach Tank 2` y `UF TH-0001` siempre
quedan vacías (no hay datos de origen para ellas). Cualquier otra columna con
`0 windows` significa que una ubicación o área fue renombrada en el libro nuevo,
y hay que actualizar `MAPPING` en `build_carga_oplog.py`. Las lecturas sin
columna asignada (1432 en este caso: BX-0002, `% Solido Deslame` y TA-0012) se
listan en la hoja `Mapeo`; revisarla por si aparece algo nuevo. Los rangos que
llegan cerca de 0 (p. ej. `0.01`, `0.07`) son valores dentro de la banda
plausible que conviene revisar en `solidos_long.csv` (filtrar por `location` y
ordenar por `value`) antes de cargar.

**Combinar libros.** Si el archivo nuevo cubre un período que ningún otro
archivo tiene (p. ej. un nuevo libro mensual `FULL`), indicar cada archivo de la
corrida con un `--include` por archivo:

```
python src/extract_solidos.py --include "*ENERO 2026*" --include "*FEBRERO 2026*" --include "*06-09-26.xlsx" --out data/processed/2026-09-06_full
```

Nunca combinar dos ediciones acumulativas (`10-08-2026` + `06-09-26`). Se
traslapan desde marzo en adelante y `Duplicate keys` sería distinto de cero.

## Uso — etapa 1 (`extract_solidos.py`)

```
python src/extract_solidos.py [--raw data/raw] [--out data/processed]
                              [--only-solido] [--include GLOB ...]
```

| opción | por defecto | significado |
|---|---|---|
| `--raw` | `data/raw` | carpeta con los libros `.xlsx` (se ignoran los archivos de bloqueo `~$`) |
| `--out` | `data/processed` | carpeta de salida, se crea si no existe; los archivos se sobrescriben |
| `--only-solido` | desactivado | escribe solo las filas de la familia `% Solido` |
| `--include GLOB` | `*.xlsx` | restringe qué libros se leen; se puede repetir |

Salidas en `data/processed/`:

| archivo | contenido |
|---|---|
| `solidos_long.csv` | tabla larga horaria: una fila por (día, área, ubicación, medición, hora) con celda no vacía. Columnas: `source_file, sheet_name, date, area, area_note, location, measurement, is_solido, timestamp, hour, shift, value_raw, value, unit_hint, flag, p_pasante, p80` |
| `solidos_long.parquet` | lo mismo, solo si `pyarrow` está instalado |
| `resumen_turno_cp.csv` | resúmenes por turno: el bloque Cp % "Uso de Metalurgia" y las filas "Promedio T Dia / T Noche" (fuera de la tabla horaria) |
| `extraction_report.txt` | hojas procesadas/omitidas, correcciones de fecha nombre de hoja vs FECHA, encabezados corruptos recuperados, conteos de filas y de flags, días calendario faltantes, revisión de claves duplicadas |

Para filtrar las filas `% Solido` se usa la columna booleana `is_solido`
(coincide con `% Solido`, `%Solido`, `% Solido SAG/Bolas/OVER/Deslame`, sin
distinguir acentos ni mayúsculas), o se pasa `--only-solido` para escribir solo
esas filas.

## Convenciones

* Un "día" de reporte va de 09:00 a 08:00 del día calendario siguiente.
  `timestamp` es la fecha y hora real (las horas después de medianoche pasan al
  día siguiente); `shift` es `dia` (09-20 h) o `noche` (21-08 h).
* **Los porcentajes son fracciones entre 0 y 1** (`0.55` = 55 % de sólidos). El
  origen mezcla ambas convenciones dentro de una misma columna (casi siempre
  `0.55`, a veces `55`), así que un valor bruto mayor que 1.5 se interpreta como
  cifra 0-100 y se divide por 100. Aplica a `% Solido`, `% Humedad` y `Cp %`;
  `value_raw` siempre conserva la celda original.
* **Los números mal digitados se reparan, no se descartan**
  (`flag = 'repaired'`): se eliminan caracteres basura (`55}%` → 0.55,
  `60'%` → 0.60, `6+2%` → 0.62), la `,` y el `.` duplicado se reducen a un solo
  punto decimal (`10..8` → 10.8), una `O` suelta se lee como cero, y `79(78` se
  recupera como el compuesto `79/78`. Las celdas que siguen siendo ambiguas (dos
  puntos decimales, un `-` o `:` sueltos) quedan como `text` en vez de adivinar;
  en particular, un `:` nunca se elimina, porque eso fabricaría un número a
  partir de una hora (`18:071`).
* Las celdas sucias quedan con `value = NaN` y un `flag`: `sentinel` (`-`, `x`,
  `.`), `stopped` (`Detenido` y sus variantes mal escritas, más `sin flujo` /
  `fuera servicio` / `sin llegada`), `time`, `composite`, `text`. Los compuestos
  de `% Pasante / P80` como `87/85` se separan en `p_pasante` / `p80`.
* Los valores de `% Solido` fuera de la banda plausible `0.01`–`1.00` conservan
  su valor pero se marcan **`suspect`**, de modo que se pueden auditar sin
  entrar al análisis. La etapa 2 los excluye.
* La fecha de cada hoja se toma de la celda `FECHA:` de la hoja cuando no
  coincide con el nombre (desordenado) de la pestaña; cada corrección queda en
  el reporte.

## Etapa 2 — archivo de carga OpLog

`src/build_carga_oplog.py` pivotea la tabla larga al formato de carga de
`data/template_carga_oplog.xlsx` (ventanas de tiempo hacia abajo, ubicaciones
hacia la derecha):

```
python src/build_carga_oplog.py            -> data/processed/carga_oplog.xlsx
python src/build_carga_oplog.py --only impar   # solo la grilla original del colega
```

| opción | por defecto | significado |
|---|---|---|
| `--long` | `data/processed/solidos_long.csv` | tabla larga de la etapa 1 a leer |
| `--out` | `data/processed/carga_oplog.xlsx` | libro de salida (se sobrescribe) |
| `--only par\|impar` | las 24 ventanas/día | conserva solo las ventanas que parten en hora par o impar |

La asignación de origen a columna está en la lista `MAPPING` al inicio del
script; editarla ahí si cambian las columnas de OpLog o los nombres de
ubicación.

La hoja `Carga` mantiene las columnas de la plantilla en su lugar (`B=Date`,
`C=Hasta`, `D=Shift`, `E..Q` = las 13 columnas de ubicación de la plantilla,
valores como **fracciones 0-1**) y agrega:

* `R` / `S` — `BX-0023 Llegada` y `BX-0023 Recirculacion`, la división de la
  única columna `BX-0023` de la plantilla, en ese orden.
* `T=Ventana` (`Par` / `Impar`) y `U=Rango` (`08:00 - 10:00`), con un
  autofiltro en la fila 5: ese desplegable es el botón de filtro.

La hoja `Mapeo` documenta el origen de cada columna y lista los flujos
`% Solido` de origen que *no* pasan al archivo de carga.

### Ventanas

La plantilla solo trae ventanas que parten en hora impar (07-09, 09-11, …
05-07). Se generan **las 24** ventanas de dos horas por día, una que parte cada
hora, por lo que las ventanas consecutivas se traslapan y cada lectura cae en
dos de ellas. Filtrar `Ventana` por una paridad devuelve una grilla limpia sin
traslape: `Impar` reproduce exactamente la grilla original del colega, `Par` da
08-10, 10-12, … 06-08.

Como el **90,9 %** de las lecturas se toma en horas pares, ambas vistas
contienen en gran parte las *mismas* mediciones con distintas etiquetas de
ventana: `Par` no son datos adicionales, es un reetiquetado donde la ventana
parte en la hora de la muestra.

Otras convenciones: la pertenencia es semiabierta `[inicio, fin)`; un bloque de
día va de 07:00 a 07:00; `Shift` sigue la regla de la **plantilla** (`Día` para
ventanas que parten entre 07:00 y 18:00), distinta de la columna `shift` de
`solidos_long.csv` (regla del origen, 09:00-20:00); solo se cargan filas con
`is_solido & flag in ('ok','repaired')`, así que los centinelas, `Detenido` y
los valores `suspect` dejan la celda en blanco, mientras que las celdas
`repaired` sí se cargan; varias lecturas en una misma ventana se promedian
(1.606 ventanas).

### Columnas vacías y sin asignar

`Leach Tank 2` y `UF TH-0001` se generan **vacías**: los libros de origen no
traen ninguna lectura de TA-0002 ni de TH-0001. Tres flujos de origen *no* están
en el archivo de carga y se listan en la hoja `Mapeo`: `LIXIVIACIÓN / BX-0002`
(1.313 lecturas), `MOLIENDA / % Solido Deslame` (997) y `CIP / TA-0012` (22).

## Anomalías conocidas del origen (ya manejadas)

* Las pestañas son inconsistentes: espacios al final, años de 2 dígitos
  (`11-03-26`), un guion bajo (`22_03-26`), sufijos de copia `(n)` y un año
  equivocado (`13-01-2023`, cuya `FECHA` dice 2026-01-13). Las fechas se
  resuelven desde `FECHA`.
* El encabezado de fecha del bloque normalmente es una fórmula de fecha, pero
  es *texto* plano en `02-07-2026` .. `06-07-2026`; esas cinco hojas solo se
  detectan porque se permite un texto con forma de fecha sobre un eje de horas.
* Los títulos de área varían: la misma área aparece como `BX-23` y `BX-0023`,
  así que los códigos de área se completan con ceros a 4 dígitos
  (`canon_area`). Las ubicaciones se dejan tal como fueron escritas.
* Dos tablas `RELAVE` distintas comparten una fila de encabezado. Se
  distinguen por su conjunto de ubicaciones (`RELAVE [ALIM. TH-06]` y
  `RELAVE [FL-0010]`), no por la letra de columna, que cambia entre meses.
* Desde mayo en adelante la celda de título `LIXIVIACIÓN` aparece corrupta como
  `,`; el título se recupera comparando el conjunto de ubicaciones del bloque
  con hojas anteriores (81 recuperaciones, todas registradas).

## Notas de calidad de datos (NO corregidas — revisar antes de usar)

* 1547 filas tienen `measurement = "(sin encabezado)"`: columnas con datos cuyo
  encabezado de medición fue borrado en el origen.
* Tres celdas de `% Solido` están marcadas `suspect`: `1.07` (MOLIENDA /
  M. BOLAS, 2026-01-04 00:00, imposible como proporción) y dos lecturas `0`
  exactas (LIXIVIACIÓN TA-0003/TA-0004, 2026-03-26 04:00). Son errores reales
  del origen, se conservan en la tabla larga y se excluyen del archivo de carga.
* Una celda reparada merece revisión: `10.5%` → `0.105` (LIXIVIACIÓN / TA-0001,
  2026-05-16 10:00). La reparación no es ambigua, pero 10,5 % de sólidos no es
  plausible para un estanque de lixiviación con promedio de 53 %; parece una
  lectura de pH digitada en la columna equivocada. Está dentro de la banda
  plausible, así que *no* está marcada `suspect`.
* Cinco celdas de `% Solido` se escribieron en 0-100 en vez de 0-1 (17, 38, 46,
  56, 62) y se dividen por 100.
* `MOLIENDA` cubre 186 de 197 días y `CCD` 194; algunos días legítimamente no
  tienen lecturas para un área.

## Requisitos

Python 3.11+, `pip install -r requirements.txt` (openpyxl + pandas; pyarrow
opcional para parquet).
