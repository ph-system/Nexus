# Proyecto ETL Carterizados — Documentación completa (para fusión)

> Documento de referencia con **toda** la información técnica y de negocio del proyecto `carterizados`, pensado para integrarlo en otro proyecto. Describe el estado del código a la fecha de 2026-12-11.

---

## 1. Resumen

ETL en Python que lee archivos Excel de **carterizado** (asignación de clientes u operaciones a ejecutivos por mes), los valida y normaliza, y los carga en **SQL Server**. Cada carga **reemplaza el periodo completo** que trae el archivo y conserva los demás meses (histórico mes a mes).

| Ítem | Valor |
|---|---|
| Lenguaje | Python 3.10+ |
| Dependencias | `pandas==2.2.2`, `openpyxl==3.1.5`, `pyodbc==5.1.0`, `python-dotenv==1.0.1` |
| Base de datos | SQL Server (esquema `dbo`), vía ODBC Driver 17 for SQL Server |
| Ejecución | CLI: `python -m src.main --etl <nombre> --file <ruta.xlsx>` |
| Entrada | Excel (`.xlsx`), se lee todo como texto (`dtype=str`) |
| Salidas | Tabla SQL, log por corrida, CSV de rechazos |
| Git | Repo inicializado en rama `master`, **sin commits** y sin remoto configurado |

### Carterizados soportados (7)

| `--etl` | Cartera | Tabla destino | Clave de negocio (dedupe) | Transform usado |
|---|---|---|---|---|
| `gm` | GM | `dbo.tmp_carterizado_GM` | `op + mes_carterizado` | `transform_dataframe` |
| `sth` | STH | `dbo.tmp_carterizado_STH` | `rut + ejecutivo + mes_carterizado` | `transform_dataframe_sth` |
| `itau_castigo` | Itaú Castigo | `dbo.tmp_carterizado_ITAU_CASTIGO` | `rut + ejecutivo + mes_carterizado` | `transform_dataframe_sth` |
| `itau_vencida` | Itaú Vencida | `dbo.tmp_carterizado_ITAU_VENCIDA` | `rut + ejecutivo + mes_carterizado` | `transform_dataframe_sth` |
| `sct` | SCT | `dbo.tmp_carterizado_SCT` | `op + mes_carterizado` | `transform_dataframe_sct` |
| `sc_mt_telefonia` | SC MT Telefonía | `dbo.tmp_carterizado_SC_MT_TELEFONIA` | `op + mes_carterizado` | `transform_dataframe_sct` |
| `bit` | BIT | `dbo.tmp_BIT_carterizado` | `periodo + nro_operacion` (ver reglas BIT) | `transform_dataframe_bit` |

---

## 2. Estructura de carpetas

```text
carterizados/
├── .env                       # credenciales SQL Server (NO versionar)
├── .gitignore                 # ignora .env, input/, output/, logs/, *.xlsx, *.csv, *.log, etc.
├── README.md                  # manual de uso
├── requirements.txt
├── cart.txt                   # apuntes con los comandos de ejecución
├── _inspect_schema.py         # script utilitario: lista tablas "*carterizado*"/"*bench*" y columnas de STH
├── configs/
│   └── etl/
│       ├── bit.json
│       ├── gm.json
│       ├── itau_castigo.json
│       ├── itau_vencida.json
│       ├── sc_mt_telefonia.json
│       ├── sct.json
│       └── sth.json
├── sql/
│   └── ddl/
│       ├── tmp_carterizado_GM.sql
│       ├── tmp_carterizado_ITAU_CASTIGO.sql
│       ├── tmp_carterizado_ITAU_VENCIDA.sql
│       ├── tmp_carterizado_SC_MT_TELEFONIA.sql
│       ├── tmp_carterizado_SCT.sql
│       └── tmp_carterizado_STH.sql        # (no hay DDL de tmp_BIT_carterizado: la tabla ya existía)
├── src/
│   ├── __init__.py
│   ├── main.py                # CLI + una función run_<etl> por carterizado
│   ├── core/
│   │   ├── config.py          # carga configs/etl/<etl>.json
│   │   ├── db.py              # conexión pyodbc desde .env
│   │   ├── extract.py         # lectura del Excel
│   │   ├── transform.py       # normalización, validación, rechazos, dedupe
│   │   ├── load.py            # carga a SQL (staging #temp + DELETE periodo + INSERT)
│   │   └── logger.py          # logger a archivo + consola
│   └── etl/
│       └── gm/__init__.py     # vacío (placeholder para reglas específicas)
├── input/                     # Excel de entrada (ignorado por git)
├── output/                    # CSV de rechazos (ignorado por git)
└── logs/                      # logs por corrida (ignorado por git)
```

**Archivos `* - copia.*`**: existen copias de respaldo de casi todo (`src/main - copia.py`, `src/core/load - copia.py`, configs, DDL, etc.). Son **versiones antiguas** que usaban lógica *upsert* (`upsert_tmp_carterizado_*`) en lugar del reemplazo por periodo actual. **No se usan** y no deberían migrarse en la fusión.

---

## 3. Configuración

### 3.1 Variables de entorno (`.env`)

```env
DB_SERVER=host_o_ip,puerto
DB_NAME=nombre_bd
DB_USER=usuario
DB_PASSWORD=password
DB_DRIVER=ODBC Driver 17 for SQL Server   # opcional, este es el valor por defecto
```

`DB_SERVER`, `DB_NAME`, `DB_USER` y `DB_PASSWORD` son obligatorias; si falta alguna se lanza `ValueError("Faltan variables en .env: ...")`. La conexión usa autenticación SQL (UID/PWD) y `TrustServerCertificate=yes`.

### 3.2 Config por ETL (`configs/etl/<etl>.json`)

Formato:

```json
{
  "etl_name": "sct",
  "target_table": "dbo.tmp_carterizado_SCT",
  "unique_key": ["op", "mes_carterizado"],
  "required_columns": ["rut", "op", "ejecutivo", "mes_carterizado"],
  "column_aliases": {
    "rut": ["rut"],
    "op": ["op"],
    "ejecutivo": ["ejecutivo"],
    "mes_carterizado": ["mes_del_carterizado", "mes_carterizado", "mes del carterizado"]
  }
}
```

Qué usa realmente el código:

| Campo | ¿Se usa? | Detalle |
|---|---|---|
| `column_aliases` | **Sí** | Mapea columna canónica → lista de encabezados aceptados. Todas las columnas listadas son obligatorias como encabezado. |
| `unique_key` | **Solo en SCT / SC MT Telefonía** | `transform_dataframe_sct` lo usa para el dedupe (por defecto `["op","mes_carterizado"]`). En el resto la clave está fija en el código. |
| `etl_name`, `target_table`, `required_columns` | **No** | Son informativos; la tabla destino y las validaciones de obligatoriedad están fijas en el código. |

Aliases por ETL:

| ETL | Columnas canónicas y aliases |
|---|---|
| gm | `op`←[op]; `ejecutivo`←[ejecutivo]; `deuda`←[deuda]; `bucket`←[bucket]; `mes_carterizado`←[mes_del_carterizado, mes_carterizado, mes del carterizado] |
| sth / itau_castigo / itau_vencida | `rut`←[rut]; `ejecutivo`←[ejecutivo]; `mes_carterizado`←[mes_del_carterizado, mes_carterizado, mes del carterizado] |
| sct / sc_mt_telefonia | `rut`←[rut]; `op`←[op]; `ejecutivo`←[ejecutivo]; `mes_carterizado`←[ídem] |
| bit | `rut`←[rut]; `dv`←[dv]; `nro_operacion`←[nro_operacion, operacion, op]; `usuario`←[usuario, ejecutivo]; `cartera`←[cartera]; `periodo`←[periodo, mes_carterizado, mes_del_carterizado] |

> Nota: como los encabezados se normalizan (espacios → `_`), el alias `"mes del carterizado"` con espacios nunca coincide; en la práctica funciona gracias a `mes_del_carterizado`.

---

## 4. Flujo del ETL (pipeline)

```text
main.py --etl X --file Y
   │
   ├─ lote_id = uuid4()                     # identificador único de la corrida
   ├─ setup_logger → logs/<etl>_<lote_id>.log
   ├─ load_etl_config → configs/etl/<etl>.json
   ├─ read_excel(Y)  (pandas, dtype=str)
   ├─ transform_*    → valid_df, rejected_df
   │     ├─ normalizar encabezados (strip, lower, espacios→_)
   │     ├─ mapear aliases → columnas canónicas (falta alguna → ValueError)
   │     ├─ limpiar texto, parsear fecha/periodo, parsear deuda
   │     ├─ agregar fecha_carga, archivo_origen, lote_id
   │     ├─ rechazar inválidos (columna motivo_rechazo)
   │     └─ deduplicar por clave de negocio (keep="last")
   ├─ si hay rechazos → output/rechazos_<etl>_<lote_id>.csv (utf-8-sig)
   └─ replace_* (load.py), en UNA transacción:
         1. CREATE TABLE #stg_<etl>
         2. executemany INSERT en #stg (fast_executemany)
         3. DELETE FROM destino WHERE periodo IN (SELECT DISTINCT periodo FROM #stg)
         4. INSERT INTO destino SELECT ... FROM #stg
         5. COMMIT  → log: filas eliminadas / insertadas
```

Ruta relativa en `--file` se resuelve contra la raíz del proyecto. El nombre del ETL se normaliza con `strip().lower()`; uno desconocido lanza `ValueError("ETL no soportado")`.

### 4.1 Estrategia de carga: reemplazo por periodo

- Se borran **todos** los registros de los meses/periodos presentes en el archivo y se insertan los nuevos.
- Los meses no presentes en el archivo no se tocan.
- DELETE + INSERT van en la misma transacción (pyodbc con autocommit desactivado): si algo falla no hay commit y queda lo anterior.
- Si no hay filas válidas, la función retorna `(0, 0)` sin tocar la tabla.
- Implicancia: el Excel de un mes debe venir **completo**; una carga parcial borra el resto del mes.

---

## 5. Reglas de transformación

### 5.1 Utilidades comunes (`transform.py`)

- **`_normalize_headers`**: `str(col).strip().lower()` y espacios → `_`.
- **`_clean_text`**: `fillna("")` → `str` → `strip`; `"nan"`/`"None"` → `""`. (El `fillna` previo evita que llegue `NaN` numérico a columnas de texto en SQL).
- **`_parse_mes_to_date`**: intenta formatos `%Y-%m`, `%Y/%m`, `%Y-%m-%d`, `%d-%m-%Y`, `%d/%m/%Y`, `%Y%m`; si no, `pd.to_datetime(..., dayfirst=True)`. Siempre devuelve el **día 1** del mes (`date`). Inválido → `None`.
- **`_parse_periodo`** (BIT): igual que arriba pero devuelve texto `YYYY-MM`.
- **`_clean_deuda`** (GM): quita `$` y espacios; si hay `,` y `.` asume formato chileno (`1.234,56` → `1234.56`); si solo hay `,` la trata como decimal. No numérico → `None`.
- Columnas técnicas agregadas: `fecha_carga = datetime.now()`, `archivo_origen = nombre del archivo`, `lote_id`.

### 5.2 GM (`transform_dataframe`)

- Texto: `op`, `ejecutivo`, `bucket`.
- `deuda` vacía o no numérica → **se carga como 0** (columna NOT NULL).
- Rechazo: `op` vacía (`op vacia;`), `mes_carterizado` inválido (`mes_carterizado invalido;`).
- Dedupe: `op + mes_carterizado`, conserva la última. Los duplicados descartados **no** van al CSV de rechazos.

### 5.3 STH / Itaú Castigo / Itaú Vencida (`transform_dataframe_sth`)

- Texto: `rut`, `ejecutivo`.
- Rechazo: `rut vacio;`, `ejecutivo vacio;`, `mes_carterizado invalido;`.
- Dedupe: `rut + ejecutivo + mes_carterizado`, conserva la última (descartes silenciosos, no van a rechazos).
  - Ejemplo real (log STH 2026-12-10): 17.795 leídos, 15.219 válidos, 0 rechazados → 2.576 filas eliminadas silenciosamente por duplicado.

### 5.4 SCT / SC MT Telefonía (`transform_dataframe_sct`)

- Texto: `rut`, `op`, `ejecutivo`.
- Rechazo: `rut vacio;`, `op vacia;`, `ejecutivo vacio;`, `mes_carterizado invalido;`.
- Dedupe: `unique_key` de la config (`op + mes_carterizado`). El RUT puede repetirse (varias operaciones por cliente). Descartes silenciosos.

### 5.5 BIT (`transform_dataframe_bit`)

- Texto: `rut`, `dv`, `nro_operacion`, `usuario`, `cartera`; `dv` y `cartera` en mayúsculas.
- `periodo` como texto `YYYY-MM`.
- En cartera `CASTIGO` no viene `nro_operacion` → se guarda `''`.
- Rechazo: `rut vacio;`, `usuario vacio;`, `cartera vacia;`, `periodo invalido;`.
- Duplicados (a diferencia de los demás, **sí van al CSV de rechazos**):
  - Con operación: repetido `periodo + nro_operacion` → `operacion duplicada en el periodo;` (se carga la última aparición).
  - Sin operación (CASTIGO): repetido `periodo + rut + cartera` → `rut sin operacion duplicado en la misma cartera;`.
- Al recargar se borra el periodo completo (todas las carteras): el archivo debe traer `VIGENTE` y `CASTIGO` juntos.
- La tabla no tiene `archivo_origen` ni `lote_id`; el lote solo queda en el log.

---

## 6. Modelo de datos (SQL Server)

Todas las tablas `tmp_carterizado_*` tienen `id BIGINT IDENTITY(1,1) PRIMARY KEY` y las columnas técnicas `fecha_carga DATETIME2(0)`, `archivo_origen`, `lote_id UNIQUEIDENTIFIER`. Los DDL son idempotentes (`IF OBJECT_ID(...) IS NULL`, `IF NOT EXISTS (sys.indexes ...)`).

### 6.1 `dbo.tmp_carterizado_GM`

| Columna | Tipo | Null |
|---|---|---|
| id | BIGINT IDENTITY PK | NO |
| op | NVARCHAR(100) | NO |
| ejecutivo | NVARCHAR(200) | SÍ |
| deuda | DECIMAL(18,2) | NO |
| bucket | NVARCHAR(100) | SÍ |
| mes_carterizado | DATE | NO |
| fecha_carga | DATETIME2(0) | NO |
| archivo_origen | NVARCHAR(260) | NO |
| lote_id | UNIQUEIDENTIFIER | NO |

Índice único: `UX_tmp_carterizado_GM_op_mes (op, mes_carterizado)`.

### 6.2 `dbo.tmp_carterizado_STH`, `dbo.tmp_carterizado_ITAU_CASTIGO`, `dbo.tmp_carterizado_ITAU_VENCIDA` (misma estructura)

| Columna | Tipo | Null |
|---|---|---|
| id | BIGINT IDENTITY PK | NO |
| rut | NVARCHAR(100) | NO |
| ejecutivo | NVARCHAR(200) | NO |
| mes_carterizado | DATE | NO |
| fecha_carga | DATETIME2(0) | NO |
| archivo_origen | NVARCHAR(260) | NO |
| lote_id | UNIQUEIDENTIFIER | NO |

Índices únicos: `UX_tmp_carterizado_<STH|ITAU_CASTIGO|ITAU_VENCIDA>_rut_ejecutivo_mes (rut, ejecutivo, mes_carterizado)`.

### 6.3 `dbo.tmp_carterizado_SCT`, `dbo.tmp_carterizado_SC_MT_TELEFONIA` (misma estructura)

| Columna | Tipo | Null |
|---|---|---|
| id | BIGINT IDENTITY PK | NO |
| rut | NVARCHAR(20) | NO |
| op | NVARCHAR(20) | NO |
| ejecutivo | NVARCHAR(50) | NO |
| mes_carterizado | DATE | NO |
| fecha_carga | DATETIME2(0) | NO |
| archivo_origen | NVARCHAR(50) | NO |
| lote_id | UNIQUEIDENTIFIER | NO |

Índices únicos: `UX_tmp_carterizado_SCT_op_mes` y `UX_tmp_carterizado_SC_MT_TELEFONIA_op_mes` sobre `(op, mes_carterizado)`. Los DDL eliminan índices anteriores si existen (`..._rut_ejecutivo_mes`, `..._rut_op_ejecutivo_mes`).

### 6.4 `dbo.tmp_BIT_carterizado` (tabla preexistente, sin DDL en el repo)

Columnas usadas por el INSERT: `periodo CHAR(7)`, `fecha_carga DATETIME2`, `rut`, `dv`, `nro_operacion`, `usuario`, `CARTERA`. Staging: `rut NVARCHAR(20)`, `dv NVARCHAR(5)`, `nro_operacion NVARCHAR(50)`, `usuario NVARCHAR(100)`, `cartera NVARCHAR(100)`. Sin `archivo_origen` ni `lote_id`.

---

## 7. Formato de los Excel de entrada

| ETL | Columnas | Obligatorias (rechazo si vacías) |
|---|---|---|
| gm | op, ejecutivo, deuda, bucket, mes del carterizado | op, mes |
| sth | rut, ejecutivo, mes del carterizado | todas |
| itau_castigo | rut, ejecutivo, mes del carterizado | todas |
| itau_vencida | rut, ejecutivo, mes del carterizado | todas |
| sct | rut, op, ejecutivo, mes del carterizado | todas |
| sc_mt_telefonia | rut, op, ejecutivo, mes del carterizado | todas |
| bit | rut, dv, nro_operacion, usuario, cartera, periodo | rut, usuario, cartera, periodo |

Todas las columnas listadas deben existir como encabezado (aunque vengan vacías); si falta una: `ValueError("Faltan columnas requeridas en el Excel: [...]")`. Se lee solo la primera hoja.

---

## 8. Ejecución

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt

python -m src.main --etl gm              --file input\carterizado_gm.xlsx
python -m src.main --etl sth             --file input\carterizado_sth.xlsx
python -m src.main --etl itau_castigo    --file input\carterizado_itau_castigo.xlsx
python -m src.main --etl itau_vencida    --file input\carterizado_itau_vencida.xlsx
python -m src.main --etl sct             --file input\carterizado_sct.xlsx
python -m src.main --etl sc_mt_telefonia --file input\carterizado_sc_mt_telefonia.xlsx
python -m src.main --etl bit             --file input\carterizado_bit.xlsx
```

### Trazabilidad

- Log: `logs/<etl>_<lote_id>.log` (formato `fecha | NIVEL | mensaje`, también a consola). Registra archivo, lote, leídos, válidos, rechazados, eliminados del periodo e insertados.
- Rechazos: `output/rechazos_<etl>_<lote_id>.csv` con las columnas canónicas + `motivo_rechazo`.
- En las tablas (excepto BIT): `lote_id` y `archivo_origen` permiten rastrear qué corrida cargó cada fila.

### Errores comunes

- `No existe el archivo de entrada` → revisar `--file`.
- `Faltan columnas requeridas` → revisar encabezados.
- Error ODBC/Driver → instalar ODBC Driver 17 for SQL Server.
- Error de conexión → revisar `.env`, red y permisos.

---

## 9. API interna (para reutilizar en la fusión)

| Módulo | Función | Firma / retorno |
|---|---|---|
| `core.config` | `load_etl_config(project_root, etl_name)` | `dict` |
| `core.db` | `get_connection()` | `pyodbc.Connection` |
| `core.extract` | `read_excel(file_path)` | `pd.DataFrame` (todo str) |
| `core.transform` | `transform_dataframe` / `_sth` / `_sct` / `_bit` `(df, config, file_path, lote_id)` | `TransformResult(valid_df, rejected_df)` |
| `core.load` | `replace_tmp_carterizado_{gm,sth,itau_castigo,itau_vencida,sct,sc_mt_telefonia}(conn, rows)`, `replace_tmp_bit_carterizado(conn, rows)` | `(deleted, inserted)` |
| `core.logger` | `setup_logger(project_root, etl_name, lote_id)` | `logging.Logger` |
| `main` | `run_<etl>(project_root, file_path, lote_id)` | `None` |

Orden de columnas de las tuplas `rows` que espera cada `replace_*`:

- GM: `op, ejecutivo, deuda, bucket, mes_carterizado, fecha_carga, archivo_origen, lote_id`
- STH / Itaú Castigo / Itaú Vencida: `rut, ejecutivo, mes_carterizado, fecha_carga, archivo_origen, lote_id`
- SCT / SC MT Telefonía: `rut, op, ejecutivo, mes_carterizado, fecha_carga, archivo_origen, lote_id`
- BIT: `periodo, rut, dv, nro_operacion, usuario, cartera, fecha_carga`

---

## 10. Observaciones y puntos a resolver antes/durante la fusión

1. **Mucha duplicación de código.** `main.py` tiene 7 funciones `run_*` casi idénticas y `load.py` 7 funciones `replace_*` que solo cambian tabla y columnas. Al fusionar conviene un único `run_etl(etl_name)` y un `replace_period(conn, table, columns, period_col, rows)` genérico guiado por la config (`target_table`, columnas, columna de periodo), además de un registro `{etl: transform_fn}`.
2. **Campos de config sin usar**: `target_table` y `required_columns` existen en los JSON pero el código no los lee. Una fusión podría hacerlos efectivos.
3. **Tamaños de columna inconsistentes en SCT / SC MT Telefonía**: la tabla define `rut NVARCHAR(20)`, `op NVARCHAR(20)`, `ejecutivo NVARCHAR(50)`, `archivo_origen NVARCHAR(50)`, pero el staging usa 100/100/200/260. Un nombre de archivo de más de 50 caracteres o un ejecutivo de más de 50 haría fallar el INSERT (truncamiento).
4. **README desactualizado** en SC MT Telefonía: dice que el índice es `rut_ejecutivo_mes`, pero el DDL actual lo reemplaza por `op_mes`.
5. **Duplicados silenciosos**: excepto BIT, las filas descartadas por clave duplicada no quedan en el CSV de rechazos ni se cuentan en el log (solo se infiere por `leídos − válidos − rechazados`).
6. **GM `deuda`**: el README la declara obligatoria, pero el código convierte vacíos/no numéricos a `0` en vez de rechazarlos.
7. **Formatos de periodo distintos**: las tablas `tmp_carterizado_*` usan `mes_carterizado DATE` (día 01); BIT usa `periodo CHAR(7)` `YYYY-MM`. Unificar si el otro proyecto cruza por mes.
8. **BIT sin trazabilidad en tabla** (no tiene `archivo_origen`/`lote_id`) y su DDL no está en el repo.
9. **Archivos `* - copia.*`**: respaldos de la versión upsert anterior; descartarlos en la fusión.
10. **`_inspect_schema.py`**: utilitario de diagnóstico que repite la lógica de conexión de `db.py` (podría usar `get_connection()`).
11. **Sin tests** ni commits en git todavía; `.env` y datos (`input/`, `output/`, `logs/`) están correctamente ignorados por `.gitignore`.
12. **`src/etl/gm/`** está vacío: era el lugar previsto para reglas específicas por cartera.

### Cómo agregar un carterizado nuevo (patrón actual)

1. Crear `configs/etl/<xx>.json` con `column_aliases` (y `unique_key`).
2. Crear el DDL en `sql/ddl/` y ejecutarlo en SQL Server.
3. Reutilizar un `transform_*` existente o crear uno nuevo en `core/transform.py`.
4. Agregar `replace_tmp_carterizado_<xx>` en `core/load.py`.
5. Agregar `run_<xx>` y la rama `elif etl_name == "<xx>"` en `src/main.py`.
