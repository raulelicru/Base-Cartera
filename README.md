# Base de Cartera — Generación automática de la Base de Gestión

App en **Streamlit** que genera la *Base de Gestión* de una Campaña de Trabajo a partir de:

1. **Cartera de la campaña** (ej. `Cartera_Campaña_19.xlsx`, hoja `BASE`).
2. **Estructura General de Bases** (`Estructura_General_de_Bases.xlsx`, hojas *Base de Zonas*, *Calendario de Cierre* y *Campaña de Trabajo*).
3. **Catálogo Nacional de Códigos Postales** (SEPOMEX / Correos de México).

## Instalación y ejecución

```bash
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

La app abre en `http://localhost:8501`.

## Conexión a Supabase

La app guarda todo en el proyecto de Supabase **base-cartera** (`https://irqpuydmkqgvpcbdiydc.supabase.co`):

| Qué | Dónde |
|---|---|
| Estructura General de Bases | Storage, bucket privado `referencias` (+ copias en `historial/`) |
| Catálogo de códigos postales | Tabla `catalogo_cp` |
| Cada base generada | Tablas `corridas` (resumen) y `base_gestion` (filas, con `requiere_revision`) |
| Cartera original de cada corrida | Storage, `referencias/carteras/{corrida}/` (para volver a descargarla desde Historial) |

El esquema está en `supabase/migrations/`. Las tablas tienen RLS activo sin políticas: sólo el servidor
con la llave secreta puede leer o escribir.

**Configurar la llave (una sola vez):**

1. En Supabase: *Project Settings → API Keys* y copie la llave **secret** (`sb_secret_…`) o la legacy **service_role**.
2. Local: copie `.streamlit/secrets.toml.example` como `.streamlit/secrets.toml` y pegue la llave.
   En Streamlit Cloud: péguelo en *App settings → Secrets*.
   (También puede usar las variables de entorno `SUPABASE_URL` y `SUPABASE_KEY`.)

Sin llave, la app funciona en **modo local**: guarda la Estructura y el catálogo en `data/` y no guarda historial.

> El plan Free de Supabase pausa el proyecto tras ~7 días sin actividad; se reactiva desde el panel de Supabase.

## Uso

1. **Barra lateral → Estructura General de Bases**: suba el archivo y pulse *Guardar*. Se guarda (en Supabase, o en `data/` en modo local) y se reutiliza en cada corrida; reemplácelo cuando cambien rutas, zonas, divisiones o el calendario (normalmente cada 14 días).
2. **Barra lateral → Catálogo de Códigos Postales**: la app ya incluye el catálogo SEPOMEX
   (`datos/catalogo_cp_sepomex.txt.gz`, 32,467 CP) y lo usa si no se ha cargado otro. Opcionalmente, descargue el catálogo oficial de Correos de México
   (correosdemexico.gob.mx, formato TXT, XLS o el ZIP tal cual) y súbalo. Se convierte a una tabla
   de 1 fila por CP (`catalogo_cp` en Supabase o `data/catalogo_cp.parquet` en modo local). Actualícelo al menos una vez al año.
3. **Pantalla principal**: suba la Cartera; el número de Campaña de Trabajo se infiere del nombre del archivo
   (`…Campaña_19…` → 19) y puede corregirse. Pulse **Generar base**.
4. Revise el resumen y descargue la **base de gestión**: sale con el orden de columnas, colores y letra del
   ejemplo acordado (plantilla `plantillas/Base_gestion.xlsx`, 40 columnas): ZONA, REGION, RUTA, DIVISION,
   ID COBRADOR (gris); los datos de la cartera con Direccion Calle, Colonia, Municipio / Poblacion, Cp y Estado
   (azul); CONCATENADO, FECHA DE CIERRE, MOROCIDAD (`Mora N`), CAMPAÑA DE TRABAJO, REFERENCIA DE PAGO y la
   Direccion original al final. Cada dato de la cartera se coloca bajo el encabezado con su mismo nombre; las
   columnas de la cartera que no están en la plantilla se agregan al final. En filas que requieren revisión,
   los datos calculados que faltan se marcan en amarillo; se agregan las hojas *Revision* y *Resumen*.

   En **Otros formatos**: la cartera original con columnas anexadas, el formato estándar de 22 columnas y CSV.

**Base para visitas de gestores:** debajo de las descargas se genera la base de visitas con el mismo formato
de la plantilla `plantillas/Base_para_visitas.xlsx` (encabezado, colores, anchos y fecha `d-mmm`). Todas las
columnas salen llenas y sólo **ASIGNACION** va en blanco:

| Columna | Origen |
|---|---|
| FECHA DE ASIGNACION | Fecha elegida en la app (hoy por defecto) |
| ZONA, NoDama, DIGITO VERIFICADOR, REFERENCIA | Cartera |
| DIRECCION | Dirección generada por el sistema (*Direccion Calle*); si no se pudo armar, la original |
| NOMBRE, DescSituacionCie | Cartera (columnas con esos nombres) |
| IMPORTE NETO FACTURA | Columna **SaldoDama** de la cartera |
| TELEFONO CELULAR | Columna **TelefonoCelular** de la cartera (columna W) |
| COLONIA | Colonia extraída de la dirección, sin el prefijo "COLONIA" |
| CP Extraido | CP extraído (numérico) |
| LOCALIDAD | Municipio del catálogo de CP, en mayúsculas |
| TEMPORALIDAD | `Mora {Morosidad}` |
| CAMPANA | `{AnioSaldo}{CampaniaSaldo a 2 dígitos}` (ej. 202512) |

Se puede filtrar por zonas. Los nombres de columna se reconocen sin importar mayúsculas, acentos o espacios. Si la cartera no trae NOMBRE, SaldoDama, TelefonoCelular o DescSituacionCie, la app lo avisa.

**Campaña sin tabla de Mora:** si la hoja *Campaña de Trabajo* de la Estructura no tiene el bloque de la
campaña (pero *Calendario de Cierre* sí), la app muestra una tabla editable CampaniaSaldo → Mora con una
sugerencia (la tabla de la última campaña disponible, recorrida las campañas que faltan). Al confirmarla se
puede generar la base y queda una advertencia en el resumen. Lo correcto es agregar el bloque al archivo.

**Zona que cambió de ruta:** REGION, RUTA, DIVISION e ID COBRADOR salen siempre de *Base de Zonas*. Si una zona
de la cartera aparece ahí más de una vez con datos distintos (la ruta anterior y la nueva), la app pide elegir la
vigente antes de generar. Lo correcto es dejar una sola fila por zona. Si se elige una Estructura nueva y no se
guarda, la app no deja generar con la anterior; al guardarla hay que volver a generar la base.

**Fecha de cierre (Campaña de Trabajo 1 y cambios de año):** las rutas se comparan sin ceros a la izquierda ni el
prefijo "R"/"RUTA" (01 = 1 = R-01 = Ruta 1). Las fechas de cierre sospechosas (año 1900, texto, o a más de 60
días de la Fecha Inicio) se señalan con su celda al elegir la campaña; se usan tal cual vienen en el archivo. Si el bloque de la campaña está más de una vez en *Calendario de Cierre* (p. ej. el
del año anterior y el nuevo), se usa el que tiene más fechas. Si quedan cuentas sin fecha, la app muestra qué
bloque leyó (celda y columnas) y qué rutas de la cartera no encontraron fecha.

**Formato de salida (barra lateral, sólo para *Su cartera + columnas del sistema*):** color de las columnas que anexa el sistema (azul claro por defecto)
y la opción (activada por defecto) de pintar también las columnas que ya venían vacías en la cartera y llena el sistema. En las filas que requieren
revisión, las celdas anexadas se marcan en amarillo y el motivo va en *Motivo de revisión*; las celdas
originales no se tocan.

La carpeta de datos puede cambiarse con la variable de entorno `BASE_CARTERA_DATA_DIR`.

Con Supabase conectado aparece la pestaña **Historial**: permite volver a abrir, descargar o borrar
cualquier base generada anteriormente, filtrando por Campaña de Trabajo.

## Lógica implementada (según la especificación)

| Paso | Descripción |
|---|---|
| 4.1 | CP con `CP\s*(\d{1,5})\s*$`, relleno a 5 dígitos; `00000` o sin match → vacío y revisión. |
| 4.2 | Cruce con SEPOMEX: Municipio, Estado y Zona (`d_zona`; si no existe, se infiere del tipo de asentamiento). |
| 4.3–4.4 | Segmentación por palabras clave `No`, `Mza`, `Int`, `Lt` → *Direccion Calle* en MAYÚSCULAS (`{VIALIDAD} NO. {x} INTERIOR {x} MZ {x} L- {x}`) y *Colonia*. |
| 4.5 | `ZONA` → REGION, RUTA, DIVISION, ID COBRADOR (hoja *Base de Zonas*). |
| 4.6 | `Concatenado = NoDama-CampaniaSaldo`. |
| 4.7 | Fecha de cierre: bloque `Campaña de Trabajo N` de *Calendario de Cierre*, por RUTA. |
| 4.8 | Morosidad: bloque `Campaña de Trabajo N` de *Campaña de Trabajo*, por CampaniaSaldo. |
| 4.9 | Campaña de trabajo = N. |
| 4.10 | `Referencia de Pago = NoDama-DigitoVerificador`. |
| 6 | Ninguna fila se elimina ni se inventa; las incompletas se marcan con su motivo. |

## Estructura del código

- `app.py` — interfaz Streamlit.
- `procesamiento.py` — toda la lógica (independiente de Streamlit, reutilizable).
- `almacenamiento.py` — persistencia en Supabase o en disco local.
- `tests/` — pruebas: `python -m pytest`.
