# Arquitectura de archivos y flujo de trabajo — Serpuga (`01_CAD_V5`)

> **Estado del documento:** Documento de referencia viva. Distingue explícitamente entre lo que ya está **implementado** en el repositorio y la **arquitectura objetivo (propuesta)** para las siguientes iteraciones.

---

## 1. Propósito y principios de diseño

Este documento define la organización de archivos, la nomenclatura de piezas (*Part Numbers*), la estructura del BOM, los procedimientos de edición segura en CAD y el sistema de automatización del proyecto **Serpuga** (`01_CAD_V5`).

El diseño del sistema se apoya en cuatro principios:

1. **Ligero y multi-ordenador:** todo vive dentro del repositorio Git (`21_Serpuga`), usando **rutas relativas** y herramientas nativas de Windows/Solid Edge sin servidores ni bases de datos externas.
2. **Dos entradas y corte manual intencionado:** el flujo combina el CAD maestro ([`01_CAD_V5/ASM/SERPUGA.asm`](../01_CAD_V5/ASM/SERPUGA.asm)) con un **BOM en Excel gestionado manualmente** ([`BOM_Serpuga.xlsx`](../BOM_Serpuga.xlsx)). Ese punto de corte humano absorbe de forma sencilla la variabilidad de fabricación (qué se imprime, qué se mecaniza, simetrías o cambios de proceso) sin sobrecomplicar el CAD.
3. **Respeto a los enlaces CAD:** los archivos de Solid Edge mantienen referencias internas entre ensamblajes, piezas derivadas y planos `.dft`; **ningún usuario ni script debe renombrar o mover `.par`/`.psm`/`.asm` fuera de Solid Edge Design Manager**.
4. **Automatización no destructiva:** los scripts leen el CAD y el Excel en **solo lectura** (sin alterar fórmulas ni formatos manuales del BOM) y generan salidas reproducibles (`STL/`, informes de diferencias o listados de verificación).

---

## 2. Estructura de carpetas del repositorio

Estructura actual de `21_Serpuga/`:

```text
21_Serpuga/
├── BOM_Serpuga.xlsx                  # BOM global multipestaña (Resumen, BOM_Global, Impresion_3D, Fabricacion, STD, Electronica)
├── README.md                         # Presentación general e índice en GitHub
│
├── 01_CAD_V5/                        # Proyecto CAD unificado (Solid Edge)
│   ├── ASM/                          # Ensamblajes (.asm, .cfg, .dft) — sin Part Number
│   │   ├── SERPUGA.asm               # Ensamblaje maestro del robot completo
│   │   ├── Modulo.asm                # Subensamblaje principal de módulo
│   │   ├── Articulacion/
│   │   ├── Chasis/
│   │   ├── Drivetrain/
│   │   └── Old/                      # Ensamblajes obsoletos (excluidos del rastreo)
│   ├── PAR/                          # Piezas de diseño propio (.par), normales, *_3dprint y BASE_*
│   │   ├── Tambores/                 # BASE_Tambor_maestro.par y variantes (centered/, Offset2/)
│   │   └── Old/                      # Piezas en desuso (excluidas del rastreo)
│   ├── PSM/                          # Piezas de chapa (.psm), una carpeta con su nombre por pieza
│   │   ├── PSM-001_Chapa_lateral_recorte/
│   │   ├── PSM-002_Chapa_lateral/
│   │   ├── PSM-003_Travesano_trasero/
│   │   ├── PSM-004_Travesano_delantero/
│   │   ├── Travesano_pequeno/        # Inactiva en SERPUGA.asm (sin Part Number)
│   │   ├── PSM-006_Soporte_ejes/
│   │   ├── PSM-007_Cubierta_oruga/
│   │   ├── PSM-008_Articulacion_brazo/
│   │   ├── PSM-009_Articulacion_soporte_actuador/
│   │   └── PSM-010_Articulacion_barra_central/
│   ├── STD/                          # Componentes comerciales y mecánicos unificados (rodamiento, tornillería, Oruga2...)
│   │   └── STD_Parts/                # Librería categorizada (Ball Bearing, Screw, Timing Belt...)
│   ├── Manufacturing/                # Entregables históricos/fabricación (STEP, DXF, paquetes CNC/láser)
│   ├── Planos ejes/                  # Planos 2D de ejes (ej. PAR-015_shaft_8x100.dft/.pdf)
│   └── IMG/                          # Imágenes y etiquetas usadas en el proyecto
│
├── 02_Documentacion/                 # Documentación oficial de arquitectura y manuales
│   ├── Arquitectura_archivos.md      # Este documento (referencia de arquitectura, catálogo y procedimientos)
│   └── BOM_Guia.md                   # Manual de uso y mantenimiento del BOM Excel
│
├── 03_scripts/                       # Automatización local (PowerShell 5.1)
│   ├── bom_utils.ps1                 # Helpers compartidos (PN, lectura XML de Excel, Design Manager)
│   ├── export_stls.ps1               # Exportación de STL guiada por BOM_Serpuga.xlsx (o -IgnoreBOM)
│   ├── exportar_stls.bat             # Lanzador rápido con doble clic
│   ├── check_bom.ps1                 # Auditoría de solo lectura CAD <-> BOM
│   ├── verificar_bom.bat             # Lanzador rápido con doble clic
│   └── README.md                     # Manual de uso de los scripts
│
├── 04_Impresion_3D/                  # Flujo completo de fabricación aditiva
│   ├── Proyecto_OrcaSlicer.3mf       # Proyecto de laminado en OrcaSlicer
│   ├── STL/                          # Mallas exportadas desde 01_CAD_V5 (+ stl_manifest.json)
│   └── Gcodes/                       # Archivos .gcode listos para impresora (Prusa MK4)
│
└── 05_Notas/                         # Notas de apoyo del proyecto
    ├── Bibliografía.docx
    └── Tolerancias.docx
```

### Rol de cada bloque

| Carpeta / Archivo | Rol | ¿En Git? | ¿Rastreado por `03_scripts/`? |
| :--- | :--- | :---: | :---: |
| `01_CAD_V5/ASM/` | Ensamblajes activos (`SERPUGA.asm` como raíz). | Sí | Sí (excepto `Old/`) |
| `01_CAD_V5/PAR/` | Piezas diseñadas a medida (mecanizado, `_3dprint` y `BASE_`). | Sí | Sí (excepto `Old/` y `BASE_`/inter-part) |
| `01_CAD_V5/PSM/` | Piezas de chapa metálica (una carpeta nombrada como la pieza). | Sí | Auditado por `check_bom.ps1` (no va a STL) |
| `01_CAD_V5/STD/` | Comerciales (tornillos, tuercas, rodamientos, motores, correas, `Oruga2.par`). | Sí | **No** (solo listado con `-ListSTD`) |
| `01_CAD_V5/*/Old/` (`ASM/Old`, `PAR/Old`) | Histórico de piezas y ensamblajes retirados. | Sí (histórico) | **No** (excluido por defecto) |
| `01_CAD_V5/Manufacturing/` | Exportaciones para talleres externos (chapa, CNC). | Sí | **No** (excluido por defecto) |
| `02_Documentacion/` | Documentación viva de arquitectura y guía del BOM. | Sí | — |
| `03_scripts/` | Scripts de exportación, auditoría BOM y utilidades. | Sí | Herramientas del flujo |
| `04_Impresion_3D/STL/` | STLs binarios en mm generados automáticamente (`stl_manifest.json`). | Sí | Destino de salida |
| `04_Impresion_3D/Gcodes/` | Gcodes laminados en OrcaSlicer. | Sí | Seguimiento futuro |
| `05_Notas/` | Documentos de apoyo (`Bibliografía.docx`, `Tolerancias.docx`). | Sí | — |
| `BOM_Serpuga.xlsx` | Maestro multipestaña del robot (`Tabla_3D`, `Tabla_Fab`, `Tabla_STD`, `Tabla_ELE`). | Sí | Entrada maestra para scripts |

> **Documentación oficial vs. notas personales:** en el repositorio (`README.md`, `02_Documentacion/`, `03_scripts/README.md`) vive la documentación técnica y reproducible del proyecto; las notas de trabajo personales o borradores de estudio permanecen en la bóveda de Obsidian.

---

## 3. Convención de Part Number y nomenclatura *(Implementado en `PAR` y `PSM`)*

Cada pieza fabricable activa lleva un **Part Number (PN)** único al inicio del nombre de archivo **y** grabado en la propiedad interna `Document Number` de Solid Edge (*ProjectInformation*). Los subensamblajes (`ASM`) y las piezas en `Old` **no** llevan Part Number.

### Formato oficial

```text
<CAT>-<NNN>[-<LETRA>]_<descripcion>[_3dprint].<ext>
```

Para piezas maestras auxiliares (*inter-part*) que no se fabrican ni entran al BOM:

```text
BASE_<Nombre>.par
```

**Por qué una sola `_` funciona sin ambigüedad:** el Part Number utiliza exclusivamente guiones (`-`) y **nunca** contiene guiones bajos (`_`). Cualquier script puede cortar por el **primer `_`** del nombre de archivo para obtener el PN exacto (`PAR-011-A_tensioner_carriage_3dprint.par` → `PAR-011-A`) sin riesgo de que un usuario se equivoque escribiendo un doble `__`.

### Desglose de campos

| Campo | Obligatorio | Formato | Función |
| :--- | :---: | :--- | :--- |
| `<CAT>` | Sí | 3 letras mayúsculas | Familia o disciplina del componente (`PAR`, `PSM`, etc.). |
| `<NNN>` | Sí | 3 dígitos (`001`–`999`) | Número correlativo único dentro de la categoría. |
| `-<LETRA>` | Opcional | 1 letra mayúscula (`A`, `B`, `L`, `R`...) | Sub-piezas cuando una pieza funcional se divide en varios archivos (`-A`/`-B` al partir para impresión 3D, o `-L`/`-R` en versiones asimétricas izquierda/derecha). |
| `_` | Sí | Guion bajo simple | Separador entre el PN y la descripción legible (siempre el primer `_` del nombre). |
| `<descripcion>` | Sí | Texto descriptivo en ASCII (`snake_case`) | Nombre corto y claro sin `ñ`, tildes ni espacios (`Tambor_idler_centered`, `Travesano_trasero`). |
| `_3dprint` | Opcional | Sufijo literal | Variante adaptada a impresión 3D. Comparte **el mismo PN base** que su equivalente en mecanizado cuando cumple la misma función. |
| `BASE_` | Solo maestras | Prefijo literal (sin número) | Identifica piezas base *inter-part* no fabricables (p. ej. `BASE_Tambor_maestro.par`). Los scripts las ignoran automáticamente. |

### Categorías del sistema (`<CAT>`)

| Código | Estado | Significado | Alcance |
| :--- | :---: | :--- | :--- |
| `PAR` | **En uso** | Piezas mecanizadas o impresas a medida | `01_CAD_V5/PAR/` (y sus planos en `Planos ejes/`) |
| `PSM` | **En uso** | Piezas de chapa metálica | `01_CAD_V5/PSM/` (carpeta homónima por componente) |
| `STD` | En uso en BOM | Comerciales y mecánicos unificados (tornillería, rodamientos, correas, engranajes) | `01_CAD_V5/STD/` *(numeración masiva pendiente de depurar la librería)* |
| `ELE` | En uso en BOM | Electrónica, motores, baterías, sensores | Hoja `Electronica` de `BOM_Serpuga.xlsx` |
| `HER` | Reservado | Utillajes, plantillas o herramientas de montaje | Futuro uso |
| `ASM` | No aplicado | Ensamblajes y subensamblajes | Por decisión actual, los `.asm` no llevan PN |

> **Precaución en Excel con `<CAT>`:** no crear códigos que coincidan con abreviaturas de meses en español o inglés (`MAR`, `MAY`, `JUN`, `ABR`, `AGO`, `SEP`, `OCT`, `NOV`, `DEC`), ya que Excel tiende a convertir códigos como `MAR-001` en fechas automáticamente.

### Reglas de caracteres seguros y compatibilidad

- **Solo ASCII seguro:** letras, números, `-` y `_`. Sin `ñ`, tildes ni espacios (`Travesano_trasero`, `Travesano_pequeno`).
- **Guion corto (`-`):** completamente seguro en Windows, GitHub, OneDrive, Solid Edge, OrcaSlicer y firmwares de impresora.
- **Qué evitar:** empezar nombres por `-`, usar guiones largos (`–`/`—`), espacios y símbolos `.` (salvo la extensión), `#`, `%`, `&`, `+`, `@`, `/`, `\`, `:`, `*`, `?`, `"`, `<`, `>`, `|`.

---

## 4. Catálogo actual de Part Numbers (`01_CAD_V5`)

### 4.1. Piezas `PAR` (25 archivos con PN + 1 pieza `BASE_`)

| PN (`Document Number`) | Archivo en `01_CAD_V5/PAR/` | Notas / Variantes |
| :--- | :--- | :--- |
| *(vacío — Base)* | `Tambores/BASE_Tambor_maestro.par` | Pieza maestra *inter-part* de tambores (no se fabrica) |
| `PAR-001` | `Tambores/PAR-001_Tambor_motriz.par` | Normal / imprimible (`PLA`) |
| `PAR-002` | `Tambores/centered/PAR-002_Tambor_idler_centered.par` | Normal / imprimible (`PLA`) |
| `PAR-003` | `PAR-003_track_shaft.par` / `PAR-003_track_shaft_3dprint.par` | Mismo PN base; el script exporta `_3dprint` |
| `PAR-004` | `PAR-004_bearing_holder.par` / `PAR-004_bearing_holder_3dprint.par` | Subensamblaje enlaza `_3dprint` |
| `PAR-005` | `PAR-005_pulley_HTD3M_22T15_driven.par` | Única versión |
| `PAR-006` | `PAR-006_pulley_HTD3M_22T15_toothless.par` | Única versión |
| `PAR-007` | `PAR-007_pulley_HTD3M_30T15_driven.par` | Única versión |
| `PAR-008` | `PAR-008_pulley_HTD3M_60T15_hex.par` | Única versión |
| `PAR-009` | `PAR-009_pulley_HTD8M_20T15_motor.par` | Única versión |
| `PAR-010` | `PAR-010_pulley_HTD8M_29T20_hex.par` | Única versión |
| `PAR-011` | `PAR-011_tensioner_carriage.par` | Versión CNC |
| `PAR-011-A` | `PAR-011-A_tensioner_carriage_3dprint.par` | Mitad principal en 3D |
| `PAR-011-B` | `PAR-011-B_tensioner_carriage_sub_3dprint.par` | Sub-pieza atornillada en 3D |
| `PAR-012` | `PAR-012_tensioner_nut.par` / `PAR-012_tensioner_nut_3dprint.par` | Subensamblaje enlaza `_3dprint` |
| `PAR-013` | `PAR-013_tensioner2_carrier.par` / `PAR-013_tensioner2_carrier_3dprint.par` | Subensamblaje enlaza `_3dprint` |
| `PAR-014` | `PAR-014_tensioner2_holder.par` / `PAR-014_tensioner2_holder_3dprint.par` | Subensamblaje enlaza `_3dprint` |
| `PAR-015` | `PAR-015_shaft_8x100.par` | Acero (no 3D). Plano: `Planos ejes/PAR-015_shaft_8x100.dft` |
| `PAR-016` | `PAR-016_shaft_motriz.par` | Acero (no 3D) |
| `PAR-017-L` | `Tambores/Offset2/PAR-017-L_joint_elbow_left.par` | Aluminio (lado izquierdo) |
| `PAR-017-R` | `Tambores/Offset2/PAR-017-R_joint_elbow_right.par` | Aluminio (lado derecho) |

### 4.2. Chapas `PSM` (9 piezas activas con PN + 1 inactiva sin PN)

| PN (`Document Number`) | Carpeta y archivo principal en `01_CAD_V5/PSM/` | Archivos auxiliares en la carpeta |
| :--- | :--- | :--- |
| `PSM-001` | `PSM-001_Chapa_lateral_recorte/PSM-001_Chapa_lateral_recorte.psm` | `.dft`, `.asm`, `.cfg`, `plantilla.dft`, `test.cfg` |
| `PSM-002` | `PSM-002_Chapa_lateral/PSM-002_Chapa_lateral.psm` | `.dft`, `_agujeros.dft`, `.asm`, `.cfg`, `PSMXX.dft` |
| `PSM-003` | `PSM-003_Travesano_trasero/PSM-003_Travesano_trasero.psm` | `.dft` |
| `PSM-004` | `PSM-004_Travesano_delantero/PSM-004_Travesano_delantero.psm` | `.dft` |
| *(sin PN — inactiva)* | `Travesano_pequeno/Travesano_pequeno.psm` | `.dft` *(no enlazada en `SERPUGA.asm`)* |
| `PSM-006` | `PSM-006_Soporte_ejes/PSM-006_Soporte_ejes.psm` | `.dft` |
| `PSM-007` | `PSM-007_Cubierta_oruga/PSM-007_Cubierta_oruga.psm` | `.dft`, `_cut.psm` *(sin PN)*, `_bent.stp`, `_cut.stp` |
| `PSM-008` | `PSM-008_Articulacion_brazo/PSM-008_Articulacion_brazo.psm` | `.dft` |
| `PSM-009` | `PSM-009_Articulacion_soporte_actuador/PSM-009_Articulacion_soporte_actuador.psm` | `.dft`, `_cut.psm` *(sin PN)* |
| `PSM-010` | `PSM-010_Articulacion_barra_central/PSM-010_Articulacion_barra_central.psm` | `.dft` |

---

## 5. Gestión de variantes: normal vs. `_3dprint` y divisiones `-L` / `-R`

### 5.1. Piezas normales vs. `_3dprint`

- **Situación vigente:** las versiones `_3dprint.par` se mantienen como `.par` independientes cuando difieren topológicamente de la pieza mecanizada (vaciados hexagonales para tuercas en lugar de roscas, o división en varias piezas atornilladas como `PAR-011-A` y `PAR-011-B`).
- **Control de desfase:** mientras existan pares `pieza.par` + `pieza_3dprint.par`, el script de exportación compara fechas y avisa si el `_3dprint` es más antiguo que el normal (`_3dprint mas antiguo que normal`).
- **Evaluación futura:** se deja abierta la posible migración a *Part Copy / inter-part* en aquellas piezas donde solo cambien tolerancias o cotas parametrizables.

### 5.2. División en versiones `-L` y `-R`

Las piezas simétricas nacen con un único Part Number (`PAR-001_...` o `PSM-002_...`). Si en el futuro requieren detalles asimétricos (por ejemplo, avellanados o recortes solo en un lado), se dividen en `-L` y `-R` manteniendo estable todo el ensamblaje siguiendo el procedimiento del apartado **6.3**.

---

## 6. Procedimientos operativos *(sin romper dependencias)*

> **Regla previa universal:** antes de mover, renombrar o ejecutar cualquier script sobre el CAD, **guarda y cierra Solid Edge** (Excel puede quedarse abierto al leer el BOM con scripts tras guardar cambios, pero ciérralo antes de hacer commit en Git).

### 6.1. Crear una pieza nueva

1. Asignar el **siguiente número correlativo libre** dentro de su categoría (`PAR-018_...`, `PSM-011_...`) o usar `BASE_<Nombre>.par` si es una pieza maestra *inter-part* no fabricable.
2. Guardar el archivo en la carpeta correspondiente (`01_CAD_V5/PAR/` o creando su carpeta homónima en `01_CAD_V5/PSM/`), en ASCII puro y sin espacios.
3. En Solid Edge: **Propiedades de archivo (`File Properties`) → `Project` → `Document Number`** → escribir el PN exacto (p. ej. `PAR-018`). Dejar vacío en `BASE_*`.
4. Insertarla en el ensamblaje correspondiente y añadir la fila en el BOM (si aplica a fabricación).

### 6.2. Renombrar un archivo o cambiar su Part Number

1. **Nunca renombrar desde el Explorador de Windows.**
2. Abrir la raíz afectada (normalmente `01_CAD_V5/ASM/SERPUGA.asm` y la carpeta de planos correspondiente) en **Solid Edge Design Manager** (botón derecho → *Design Manager*).
3. Usar la acción **Rename** sobre la pieza y **Perform Actions** para que Design Manager actualice automáticamente los enlaces en todos los `.asm`, `.dft` y piezas derivadas (*Where Used*). Si se trata de una chapa en `01_CAD_V5/PSM/`, actualizar también el nombre de su carpeta y verificar enlaces en Design Manager.
4. Actualizar la propiedad interna **`Document Number`** si cambió el PN.
5. Actualizar la referencia en el **BOM** (y en OrcaSlicer si es una pieza imprimible).

### 6.3. Dividir una pieza simétrica en `-L` y `-R` (ej. al añadir avellanados)

1. **Design Manager → `Rename`** sobre la pieza existente (p. ej. `PAR-001_pieza.par` → `PAR-001-L_pieza_left.par`) y aplicar (*Perform Actions*). Todos los ensamblajes, relaciones de posición y planos existentes quedan apuntando a `-L` sin errores. Actualizar `Document Number` a `PAR-001-L`.
2. **Crear la simétrica `-R`:** en Solid Edge, crear `PAR-001-R_pieza_right.par` usando **Part Copy / Mirror Part** apuntando a `PAR-001-L` (para propagar cambios comunes automáticamente), o bien extraer la geometría común a una `BASE_pieza.par` y derivar ambas (`-L` y `-R`) si difieren en varias operaciones. Rellenar `Document Number` con `PAR-001-R`.
3. **Reemplazar solo el lado derecho:** abrir el ensamblaje en Solid Edge, seleccionar únicamente las ocurrencias derechas y usar **Replace Part** (`-L` → `-R`), revisando las relaciones de posición si hiciera falta.
4. **Actualizar el BOM:** dividir la fila original (ej. de `PAR-001` cant. 2 a `PAR-001-L` cant. 1 y `PAR-001-R` cant. 1).

### 6.4. Retirar o mover una pieza a `Old`

1. Abrir **Design Manager → Where Used** buscando en todo `01_CAD_V5/` para confirmar que ningún ensamblaje ni plano activo sigue enlazándola.
2. Si algún ensamblaje ya obsoleto aún la referencia, mover primero ese ensamblaje a `ASM/Old/` o reemplazar la pieza en el ensamblaje activo.
3. Mover el `.par`/`.asm`/`.psm` a `Old/` (replicando subcarpeta si aplica, p. ej. `PAR/Old/Tambores/`), vaciar su `Document Number` si ya no aplica y retirarla o marcarla como omitida en el BOM.

---

## 7. Arquitectura del BOM y flujo completo (CAD → BOM → STL → OrcaSlicer → Gcodes)

### Estructura implementada (`BOM_Serpuga.xlsx`)

El libro maestro está en [`BOM_Serpuga.xlsx`](../BOM_Serpuga.xlsx) (detallado paso a paso en [`BOM_Guia.md`](BOM_Guia.md)) con flujo unidireccional **de abajo arriba**:

- **Pestañas editables de trabajo** (`Impresion_3D` → `Tabla_3D`, `Fabricacion` → `Tabla_Fab`, `STD` → `Tabla_STD`, `Electronica` → `Tabla_ELE`): comparten las 9 columnas comunes `A:I` (`Part_Number`, `Pieza`, `Alcance`, `Cant_Base`, `Total_Requeridos`, `Disponibles`, `Pendientes`, `Estado` [desplegable manual `Pendiente` / `En proceso` / `Disponible` desde `Resumen!$I$2:$I$4`], `Comentarios`) y añaden columnas específicas desde `J` (como `Exportar_STL` y datos de `GCODE` en `Tabla_3D`).
- **`BOM_Global` (solo lectura):** apila automáticamente `A:I` de las 4 tablas mediante una única fórmula `VSTACK` / `APILARV` en `A2`.
- **`Resumen`:** parámetros globales (`N_Modulos`, `N_Robots`), lista maestra `Estados_validos` (`Resumen!$I$2:$I$4`) y totales directos (`CONTARA` / `SUMA`) por tabla.

**Regla de oro:** los scripts leen [`BOM_Serpuga.xlsx`](../BOM_Serpuga.xlsx) en **solo lectura** (sin tocar formato ni fórmulas) y la columna `Exportar_STL` de `Tabla_3D` decide qué piezas exporta el script de STL.

### Flujo operativo completo

```mermaid
flowchart TD
    CAD["Solid Edge: 01_CAD_V5/ASM/SERPUGA.asm y piezas PAR/PSM"] -->|"1. Auditoria solo lectura: check_bom.ps1"| CHECK["03_scripts/check_bom.ps1: cruce CAD vs BOM, Document Number y cantidades"]
    CHECK -->|"2. Revision humana - CORTE MANUAL"| BOM["Excel Maestro: BOM_Serpuga.xlsx"]
    CAD -->|"Geometria activa + prioridad _3dprint"| EXPORT["03_scripts/export_stls.ps1: lectura Tabla_3D y Exportar_STL=SI"]
    BOM -->|"Que piezas exportar - solo lectura"| EXPORT
    EXPORT -->|"3. Salida STL binario en mm - manifest SHA-256"| STL["Carpeta 04_Impresion_3D/STL/"]
    STL -->|"4. Recargar desde disco en OrcaSlicer"| ORCA["04_Impresion_3D/Proyecto_OrcaSlicer.3mf"]
    ORCA -->|"5. Laminado por lotes / placas"| GCODE["04_Impresion_3D/Gcodes/"]
    GCODE -->|"6. Actualizar Disponibles + commit"| GIT["Repositorio GitHub: sincronizacion entre PCs"]
```

---

## 8. Sistema de scripts y trabajo multi-ordenador

### 8.1. Implementado actualmente

Ubicado en [`03_scripts/`](../03_scripts) (documentación completa en [`03_scripts/README.md`](../03_scripts/README.md)):

- [`03_scripts/export_stls.ps1`](../03_scripts/export_stls.ps1) y [`03_scripts/exportar_stls.bat`](../03_scripts/exportar_stls.bat): lee `Tabla_3D` en [`BOM_Serpuga.xlsx`](../BOM_Serpuga.xlsx) (`Exportar_STL = SI`), resuelve cada `PN_` en `01_CAD_V5/PAR/` excluyendo `BASE_*.par`, prioriza `*_3dprint.par`, exporta `.stl` binarios en mm con `SolidEdge.Application` (o por ensamblaje con `-IgnoreBOM`), usa `stl_manifest.json` (SHA-256) para `-OnlyChanged` y limpia huérfanos con `-CleanOld`.
- [`03_scripts/check_bom.ps1`](../03_scripts/check_bom.ps1) y [`03_scripts/verificar_bom.bat`](../03_scripts/verificar_bom.bat): audita en solo lectura el cruce CAD ↔ BOM (`PAR` y `PSM`), enlaces rotos/externos, formato de nombres, propiedad `Document Number`, tablas/fórmulas de Excel, componentes `STD` activos (`-ListSTD`) y recuento real de ocurrencias (`-CheckQuantities`).
- [`03_scripts/bom_utils.ps1`](../03_scripts/bom_utils.ps1): librería compartida PowerShell 5.1.

### 8.2. Posibles mejoras futuras *(Opcional)*

1. Vincular automáticamente el estado/hash de `04_Impresion_3D/STL/` con los `.gcode` generados para detectar si algún `.gcode` se laminó con un `.stl` antiguo.
2. Asistente para depuración y numeración selectiva de `01_CAD_V5/STD/` activos.
3. Evaluar migración a Python (`pywin32` + `openpyxl`) solo si en el futuro se requiere analizar `.3mf` o generar miniaturas.

### 8.3. Requisitos en varios ordenadores (GitHub + OneDrive + Solid Edge)

- Usar siempre rutas relativas al repositorio (`$PSScriptRoot`).
- Cerrar Solid Edge antes de ejecutar scripts o sincronizar Git (Excel sí puede permanecer abierto durante la lectura del BOM).
- Usar una versión de Solid Edge igual o superior a aquella con la que se guardó `01_CAD_V5` (`ST10 / 2019` o superior; actualmente `2024`).
- Añadir un `.gitignore` para temporales (`*.log`, `~$*.xlsx`, `.~lock.*`) cuando se considere oportuno, y decidir más adelante cómo gestionar el crecimiento histórico de `STL/`, `Gcodes/` y `.3mf` en Git.

---

## 9. Estado y pendientes del plan

- [x] Cerrar convención definitiva: `<CAT>-<NNN>[-<LETRA>]_<descripcion>[_3dprint].<ext>`, `BASE_<Nombre>.par`, subensamblajes sin PN y nombres ASCII sin `ñ`.
- [x] Generar y aplicar Part Numbers en archivos activos `PAR` y `PSM` vía Design Manager + rellenar `Document Number` en Solid Edge + reparar enlace de `STD/Oruga2.par`.
- [x] Documentar procedimientos operativos (crear, renombrar, dividir `L`/`R` y retirar a `Old`).
- [x] Estructurar el **BOM global multipestaña** (`Resumen`, `BOM_Global`, `Impresion_3D`, `Fabricacion`, `STD`, `Electronica`) en [`BOM_Serpuga.xlsx`](../BOM_Serpuga.xlsx) y documentarlo en [`BOM_Guia.md`](BOM_Guia.md).
- [x] Reorganizar carpetas raíz (`01_CAD_V5`, `02_Documentacion`, `03_scripts`, `04_Impresion_3D`, `05_Notas`), actualizar [`export_stls.ps1`](../03_scripts/export_stls.ps1) (BOM + PN + SHA-256 + `BASE_`) y crear [`check_bom.ps1`](../03_scripts/check_bom.ps1).
- [x] Añadir las chapas activas `PSM-001`..`PSM-010` en `Fabricacion` y configurar `Estado` como desplegable en [`BOM_Serpuga.xlsx`](../BOM_Serpuga.xlsx).
- [ ] Completar en [`BOM_Serpuga.xlsx`](../BOM_Serpuga.xlsx) los `STD` activos, la electrónica y revisar las cantidades de ejes (`PAR-015` / `PAR-016`).
- [ ] Re-exportar `04_Impresion_3D/STL/` con `-CleanOld` para sustituir los `.stl` sin PN y reimportarlos en [`Proyecto_OrcaSlicer.3mf`](../04_Impresion_3D/Proyecto_OrcaSlicer.3mf).
- [ ] Evaluar caso por caso qué piezas `_3dprint` conviene migrar a *Part Copy / inter-part*.
- [ ] Depurar `01_CAD_V5/STD/` para identificar piezas estándar en uso y decidir si se les asigna `STD-NNN`.
- [ ] Añadir `.gitignore` en la raíz del repositorio y decidir política de binarios grandes (`STL/`, `Gcodes/`, `.3mf`).
