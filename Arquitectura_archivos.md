# Arquitectura de archivos y flujo de trabajo — Serpuga (`CAD_V5`)

> **Estado del documento:** Documento de referencia viva. Distingue explícitamente entre lo que ya está **implementado** en el repositorio y la **arquitectura objetivo (propuesta)** para las siguientes iteraciones.

---

## 1. Propósito y principios de diseño

Este documento define la organización de archivos, la nomenclatura de piezas (*Part Numbers*), la estructura del BOM y el sistema de automatización del proyecto **Serpuga** (`CAD_V5`).

El diseño del sistema se apoya en cuatro principios:

1. **Ligero y multi-ordenador:** todo vive dentro del repositorio Git (`21_Serpuga`), usando **rutas relativas** y herramientas nativas de Windows/Solid Edge sin servidores ni bases de datos externas.
2. **Dos entradas y corte manual intencionado:** el flujo combina el CAD maestro ([`CAD_V5/ASM/SERPUGA.asm`](CAD_V5/ASM/SERPUGA.asm)) con un **BOM en Excel gestionado manualmente** ([`Impresion_3D/BOM_Impresion3D.xlsx`](Impresion_3D/BOM_Impresion3D.xlsx)). Ese punto de corte humano absorbe de forma sencilla la variabilidad de fabricación (qué se imprime, qué se mecaniza, simetrías o cambios de proceso) sin sobrecomplicar el CAD.
3. **Respeto a los enlaces CAD:** los archivos de Solid Edge mantienen referencias internas entre ensamblajes y piezas; ningún script ni usuario debe renombrar o mover `.par`/`.asm` fuera de **Solid Edge Design Manager**.
4. **Automatización no destructiva:** los scripts leen el CAD y el Excel en **solo lectura** (sin alterar fórmulas ni formatos manuales del BOM) y generan salidas reproducibles (`STL/`, informes de diferencias o listados de verificación).

---

## 2. Estructura de carpetas del repositorio

Estructura actual de `21_Serpuga/`:

```text
21_Serpuga/
├── Arquitectura_archivos.md          # Este documento (referencia de arquitectura y convenciones)
├── README.md                         # Presentación general del proyecto en GitHub
├── Bibliografía.docx                 # Documentación de apoyo
├── Tolerancias.docx                  # Notas y criterios de tolerancias
│
├── CAD_V5/                           # Proyecto CAD unificado (Solid Edge)
│   ├── ASM/                          # Ensamblajes (.asm, .cfg, .dft)
│   │   ├── SERPUGA.asm               # Ensamblaje maestro del robot completo
│   │   ├── Modulo.asm                # Subensamblaje principal de módulo
│   │   ├── Articulacion/
│   │   ├── Chasis/
│   │   ├── Drivetrain/
│   │   └── Old/                      # Ensamblajes obsoletos (excluidos del rastreo)
│   ├── PAR/                          # Piezas de diseño propio (.par), normales y *_3dprint
│   │   ├── Tambores/                 # Subcarpeta por familia (centered, Offset1, Offset2)
│   │   └── Old/                      # Piezas en desuso (excluidas del rastreo)
│   ├── PSM/                          # Piezas de chapa (.psm), organizadas en PSM01..PSM10
│   ├── STD/                          # Componentes comerciales/estándar (tornillería, rodamientos, motores...)
│   │   └── STD_Parts/                # Librería categorizada (Ball Bearing, Screw, Timing Belt...)
│   ├── Manufacturing/                # Entregables de fabricación (STEP, DXF, paquetes para CNC/láser)
│   ├── Planos ejes/                  # Planos 2D de ejes
│   ├── piezas_serpuga2/              # Carpeta auxiliar CAD
│   └── IMG/                          # Imágenes y etiquetas usadas en el proyecto
│
└── Impresion_3D/                     # Flujo completo de fabricación aditiva
    ├── BOM_Impresion3D.xlsx          # Maestro manual de piezas a imprimir y seguimiento
    ├── Proyecto_OrcaSlicer.3mf       # Proyecto de laminado en OrcaSlicer
    ├── STL/                          # Mallas exportadas desde CAD_V5 (solo piezas activas)
    ├── Gcodes/                       # Archivos .gcode listos para impresora (Prusa MK4)
    └── scripts/                      # Automatización local
        ├── export_stls.ps1           # Script principal PowerShell (implementado)
        ├── exportar_stls.bat         # Lanzador rápido con doble clic (implementado)
        └── README.md                 # Manual de uso del script de exportación
```

### Rol de cada bloque

| Carpeta / Archivo | Rol | ¿En Git? | ¿Rastreado por scripts STL? |
| :--- | :--- | :---: | :---: |
| `CAD_V5/ASM/` | Ensamblajes activos (`SERPUGA.asm` como raíz). | Sí | Sí (excepto `Old/`) |
| `CAD_V5/PAR/` | Piezas diseñadas a medida (mecanizado y `_3dprint`). | Sí | Sí (excepto `Old/`) |
| `CAD_V5/PSM/` | Piezas de chapa metálica. | Sí | Reservado / futuro BOM global |
| `CAD_V5/STD/` | Comerciales (tornillos, tuercas, rodamientos, motores, correas). | Sí | **No** (excluido por defecto) |
| `CAD_V5/Old/` (`ASM/Old`, `PAR/Old`) | Histórico de piezas y ensamblajes retirados. | Sí (histórico) | **No** (excluido por defecto) |
| `CAD_V5/Manufacturing/` | Exportaciones para talleres externos (chapa, CNC). | Sí | **No** (excluido por defecto) |
| `Impresion_3D/STL/` | STLs binarios en mm generados automáticamente. | Sí | Destino de salida |
| `Impresion_3D/Gcodes/` | Gcodes laminados en OrcaSlicer. | Sí | Seguimiento / vinculación futura |
| `Impresion_3D/BOM_Impresion3D.xlsx` | Lista maestra manual y estado de impresión. | Sí | Entrada maestra (en evolución) |
| `Impresion_3D/scripts/` | Scripts de exportación, chequeo y utilidades. | Sí | Herramientas del flujo |

> **Documentación oficial vs. notas personales:** en el repositorio (`README.md`, `Arquitectura_archivos.md`, `Impresion_3D/scripts/README.md`) vive la documentación técnica y reproducible del proyecto; las notas de trabajo personales o borradores de estudio permanecen en la bóveda de Obsidian.

---

## 3. Convención de Part Number y nomenclatura de archivos *(Propuesta)*

Para unificar el proyecto más allá de los `.par` (incluyendo chapa, estándar, electrónica y piezas divididas) se propone asignar un **Part Number (PN)** global a cada ítem y reflejarlo de forma estable al inicio del nombre de archivo.

### Formato propuesto

```text
<CAT>-<NNN>[-<LETRA>]__<descripcion>[_3dprint].<ext>
```

*(Variante equivalente si se prefiere usar únicamente guiones bajos dentro del código: `<CAT>_<NNN>[_<LETRA>]__<descripcion>[_3dprint].<ext>`).*

### Desglose de campos

| Campo | Obligatorio | Formato | Función |
| :--- | :---: | :--- | :--- |
| `<CAT>` | Sí | 3 letras mayúsculas | Familia o disciplina del componente (ver tabla abajo). |
| `<NNN>` | Sí | 3 dígitos (`001`–`999`) | Número correlativo único dentro de la categoría. |
| `-<LETRA>` | Opcional | 1 letra mayúscula (`A`, `B`, `C`...) | Sub-pieza cuando una misma pieza funcional se divide en varios archivos (p. ej. una pieza CNC partida en dos piezas imprimibles atornilladas). |
| `__` | Sí | Doble guion bajo | **Delimitador exacto** entre el PN y la descripción legible. Permite parsear en una línea (`split('__')`) aunque haya `_` en la descripción o `-LETRA` opcional. |
| `<descripcion>` | Sí | Texto descriptivo en `snake_case` | Nombre humano corto y claro (`track_shaft`, `pulley_HTD3M_22T15_driven`). **No debe contener `__`**. |
| `_3dprint` | Opcional | Sufijo literal | Identifica la variante adaptada a impresión 3D. Comparte **el mismo PN base** que su equivalente en mecanizado porque cumple la misma función. |

### Categorías propuestas (`<CAT>`)

| Código | Significado | Ejemplos |
| :--- | :--- | :--- |
| `ASM` | Ensamblajes y subensamblajes | `SERPUGA.asm`, `Modulo.asm`, `Assembly_motriz.asm` |
| `PAR` | Piezas mecanizadas o impresas a medida | `track_shaft`, `Tambor_motriz`, `tensioner_nut` |
| `PSM` | Piezas de chapa metálica | Piezas de `CAD_V5/PSM/` |
| `STD` | Tornillería, rodamientos, correas, insertos | Tornillos DIN 7991, rodamientos, poleas comerciales |
| `ELE` | Electrónica, motores, baterías, cableado | Motores `X640_RMDX6S2_1_36_V2`, drivers, sensores |
| `MEC` | Elementos mecánicos comprados o conjuntos comerciales | Acoplamientos, engranajes cónicos comerciales |
| `HER` | Utillajes, plantillas o herramientas de montaje | Jigs de taladrado o alineación |

> **Precaución en Excel con `<CAT>`:** no usar códigos de 3 letras que coincidan con abreviaturas de meses en español o inglés (`MAR`, `MAY`, `JUN`, `ABR`, `AGO`, `SEP`, `OCT`, `NOV`, `DEC`), ya que Excel tiende a convertir códigos como `MAR-001` en fechas automáticamente.

### Ejemplos aplicados a piezas reales de `CAD_V5`

| Pieza actual | Nombre propuesto | Interpretación automática por script |
| :--- | :--- | :--- |
| `track_shaft.par` | `PAR-001__track_shaft.par` | PN `PAR-001`, variante normal |
| `track_shaft_3dprint.par` | `PAR-001__track_shaft_3dprint.par` | PN `PAR-001`, variante `_3dprint` (mismo PN base) |
| `tensioner_carriage_3dprint.par` | `PAR-002-A__tensioner_carriage_3dprint.par` | PN `PAR-002-A` (sub-pieza A), variante `_3dprint` |
| `tensioner_carriage_sub_3dprint.par` | `PAR-002-B__tensioner_carriage_sub_3dprint.par` | PN `PAR-002-B` (sub-pieza B), variante `_3dprint` |
| `Tambor_motriz.par` | `PAR-003__tambor_motriz.par` | PN `PAR-003`, variante normal |
| `shaft_8x100.par` | `PAR-004__shaft_8x100.par` | PN `PAR-004`, variante normal (acero, excluido de impresión 3D en BOM) |
| `joint_elbow_left.par` | `PAR-005-L__joint_elbow_left.par` o `PAR-005-A__joint_elbow_left.par` | PN específico para lado izquierdo |

### Reglas de caracteres seguros y compatibilidad

- **Guion corto (`-`):** completamente seguro en Windows, GitHub, OneDrive, Solid Edge, OrcaSlicer y firmwares de impresora.
- **Qué respetar:**
  - Nunca empezar un nombre de archivo por `-` (en consola se confunde con una bandera/parámetro).
  - Usar siempre el guion ASCII corto (`-`), nunca guiones largos (`–`, `—`) copiados de editores de texto.
  - Evitar espacios en nuevos nombres (eliminan la necesidad de comillas en terminal) y evitar `.` (salvo la extensión), `#`, `%`, `&`, `+`, `@`, `/`, `\`, `:`, `*`, `?`, `"`, `<`, `>`, `|`.
- **Detalle ergonómico (`-` vs `_` dentro del PN):**
  - `PAR-002-A__...` es visualmente más claro en tablas y planos, aunque en muchos editores el doble clic selecciona solo un segmento (`PAR` o `002`).
  - `PAR_002_A__...` permite seleccionar el código entero más rápido en algunos visores, manteniendo igualmente el corte exacto en `__`. Ambos funcionan igual para los scripts.

> **Regla crítica de Solid Edge:** **nunca** renombres archivos `.par`, `.psm` o `.asm` desde el Explorador de Windows, ya que romperías las referencias de [`CAD_V5/ASM/SERPUGA.asm`](CAD_V5/ASM/SERPUGA.asm). Todo renombrado debe ejecutarse mediante **Solid Edge Design Manager** (interfaz gráfica o script automatizado vía su API COM).

---

## 4. Gestión de variantes: normal vs. `_3dprint`

Tras analizar la estructura real de las piezas del proyecto, se mantiene la siguiente decisión de diseño:

- **Piezas independientes (sin forzar *Part Copy / inter-part*):** las versiones `_3dprint.par` continúan como archivos `.par` independientes cuando presentan cambios topológicos respecto a la versión mecanizada (por ejemplo, sustituir agujeros roscados por alojamientos hexagonales para tuercas, añadir chaflanes de apoyo o dividir una pieza CNC en dos piezas impresas atornilladas).
- **Control de desfase entre versiones:** mientras existan pares `pieza.par` + `pieza_3dprint.par`, el script de exportación compara fechas de modificación y emite una advertencia automática (`_3dprint mas antiguo que normal`) cuando la versión mecanizada se editó después que su homóloga de impresión 3D.
- **Unificación funcional por PN:** al compartir el mismo PN base (con o sin letra `-A`/`-B` según si se divide), el BOM y los scripts reconocen que ambas responden al mismo elemento de diseño aunque tengan procesos de fabricación distintos.

---

## 5. Arquitectura del BOM (Maestro del flujo)

### Estado actual

Actualmente existe [`Impresion_3D/BOM_Impresion3D.xlsx`](Impresion_3D/BOM_Impresion3D.xlsx) (`Hoja1`) con seguimiento manual de impresión:

- **Columnas actuales:** `Pieza`, `Material`, `Cantidad por Módulo`, `Total requeridos`, `Archivo_impresion`, `Cantidad por GCODE`, `Cantidad impresa`, `Por imprimir`, `Comentarios`, `GCODE`.
- Ya contempla tanto piezas de `PLA` como piezas no imprimibles presentes en los subensamblajes (`Acero` para ejes como `shaft_8x100` y `shaft_motriz`, `Aluminio` para `joint_elbow_left` y `joint_elbow_right`).

### Evolución prevista: BOM como maestro de decisión

El BOM pasará de ser únicamente una hoja de seguimiento a ser la **fuente maestra que decide qué piezas deben exportarse y fabricarse**:

1. **BOM global en un único libro Excel** (o libro maestro con pestañas por vista, p. ej. `Global`, `Impresion_3D`, `Chapa_CNC`, `Comerciales_STD`, `Electronica`), manteniendo compatibilidad con la hoja de impresión 3D actual.
2. **Columna explícita de proceso/exportación** (por ejemplo `Proceso` o `Exportar_STL` = `3D_PRINT` / `CNC` / `CHAPA` / `COMPRADO` / `OMITIR`):
   - Permite excluir fácilmente piezas que no se imprimen (`shaft_8x100`, `shaft_motriz`, `Oruga2`, correas o piezas metálicas).
   - Permite activar temporalmente una versión `_3dprint` o normal cambiando un valor en el BOM, sin reestructurar el ensamblaje principal.
3. **Regla de oro sobre el Excel:** los scripts **no modifican ni sobrescriben** el libro oficial del usuario para no destruir formato, validaciones ni fórmulas. Cuando haga falta extraer datos del CAD hacia Excel, el script generará un informe en consola o un CSV/borrador separado para revisión humana.

---

## 6. Flujo de trabajo completo (CAD → BOM → STL → OrcaSlicer → Gcodes)

```mermaid
flowchart TD
    CAD["Solid Edge: CAD_V5/ASM/SERPUGA.asm y piezas .par/.psm"] -->|"1. Auditoria opcional: comparar CAD vs BOM"| CHECK["Script de verificacion: piezas nuevas, faltantes, cantidades y fechas"]
    CHECK -->|"2. Revision humana - CORTE MANUAL"| BOM["Excel Maestro: Impresion_3D/BOM_Impresion3D.xlsx"]
    CAD -->|"Geometria activa + prioridad _3dprint"| EXPORT["Script: Impresion_3D/scripts/export_stls.ps1"]
    BOM -->|"Que piezas exportar - solo lectura"| EXPORT
    EXPORT -->|"3. Salida STL binario en mm - solo modificados"| STL["Carpeta Impresion_3D/STL/"]
    STL -->|"4. Recargar desde disco en OrcaSlicer"| ORCA["Impresion_3D/Proyecto_OrcaSlicer.3mf"]
    ORCA -->|"5. Laminado por lotes / placas"| GCODE["Impresion_3D/Gcodes/"]
    GCODE -->|"6. Actualizar impresas + commit"| GIT["Repositorio GitHub: sincronizacion entre PCs"]
```

### Secuencia operativa resumida

1. **Edición CAD:** se modifican piezas o ensamblajes en `CAD_V5/` con Solid Edge y se guarda (cerrando Solid Edge antes de automatizar o sincronizar).
2. **Corte manual en el BOM:** cuando se añaden, eliminan o cambian piezas de fabricación, el usuario revisa el BOM (apoyado por un chequeo rápido contra `SERPUGA.asm`) y decide qué ítems van a impresión 3D.
3. **Exportación selectiva a STL:** se ejecuta el script (`-OnlyChanged` en uso diario) para regenerar en [`Impresion_3D/STL/`](Impresion_3D/STL) únicamente los `.stl` afectados y detectar si alguna copia `_3dprint` quedó desactualizada respecto a su versión normal.
4. **Laminado en OrcaSlicer:** se abre [`Impresion_3D/Proyecto_OrcaSlicer.3mf`](Impresion_3D/Proyecto_OrcaSlicer.3mf), se recargan los STLs actualizados y se exportan los `.gcode` en [`Impresion_3D/Gcodes/`](Impresion_3D/Gcodes).
5. **Control y Git:** se actualiza el progreso en el BOM y se hace commit/push a GitHub para tener el mismo estado en cualquier ordenador.

---

## 7. Sistema de scripts

### 7.1. Implementado actualmente

Ubicado en [`Impresion_3D/scripts/`](Impresion_3D/scripts):

- [`Impresion_3D/scripts/export_stls.ps1`](Impresion_3D/scripts/export_stls.ps1): script en **PowerShell 5.1** usando APIs COM nativas de Solid Edge.
- [`Impresion_3D/scripts/exportar_stls.bat`](Impresion_3D/scripts/exportar_stls.bat): lanzador directo con doble clic (`-ExecutionPolicy Bypass` acotado a la ejecución).
- [`Impresion_3D/scripts/README.md`](Impresion_3D/scripts/README.md): documentación operativa completa (requisitos, políticas de PowerShell, tiempos y parámetros).

**Comportamiento actual de `export_stls.ps1`:**

1. Abre [`CAD_V5/ASM/SERPUGA.asm`](CAD_V5/ASM/SERPUGA.asm) (o cualquier `.asm` pasado en `-RootAsm`) en segundo plano mediante `DesignManager.Application`.
2. Recorre recursivamente los subensamblajes omitiendo enlaces *inter-part* (piezas maestras de referencia como `Tambor_maestro.par`) y excluyendo `STD`, `Old` y `Manufacturing`.
3. Detecta automáticamente variantes `*_3dprint.par` (si ya están enlazadas directamente o si existen en `PAR/`) y avisa si la variante `_3dprint` es más antigua que la normal.
4. Exporta `.stl` binarios en milímetros a [`Impresion_3D/STL/`](Impresion_3D/STL) usando `SolidEdge.Application` en segundo plano y limpia los `.log` generados por Solid Edge.
5. Soporta `-OnlyChanged`, `-DryRun`, `-PassThru`, `-IncludeInterpart` y `-KeepLogs`.

### 7.2. Hoja de ruta de scripts *(Planificado / por refinar)*

| Capacidad | Descripción | Prioridad |
| :--- | :--- | :---: |
| **Exportación filtrada por BOM** | Leer [`Impresion_3D/BOM_Impresion3D.xlsx`](Impresion_3D/BOM_Impresion3D.xlsx) en solo lectura (p. ej. vía XML/ZIP o módulo sin requerir Excel abierto) para exportar solo las filas marcadas como imprimibles, evitando generar STLs de ejes o piezas metálicas. | Alta |
| **Modo `-CheckBOM` / `-DumpBOM`** | Analizar `SERPUGA.asm` (incluyendo recuento real de instancias por subensamblaje) y reportar: piezas en CAD que faltan en el BOM, filas del BOM que ya no están en el ensamblaje y diferencias de cantidades. | Alta |
| **Emparejamiento por Part Number** | Usar el prefijo `PN` extraído antes de `__` para cruzar de forma exacta CAD ↔ BOM ↔ STL ↔ Gcodes sin depender de coincidencias aproximadas de texto. | Media |
| **Renombrado seguro con Design Manager** | Script auxiliar que lea una tabla `Archivo_actual -> Nuevo_nombre_con_PN` y ejecute el renombrado a través de `DesignManager.Application`, manteniendo íntegros todos los enlaces del ensamblaje y rellenando la propiedad `Document Number` de Solid Edge. | Media |
| **Generación opcional de miniaturas** | Exportar vistas previas ligeras (PNG) para incrustar o consultar junto al BOM si se desea identificación visual rápida. | Baja |

### 7.3. Elección tecnológica: PowerShell vs. Python

- **Situación actual (PowerShell 5.1):** ya viene preinstalado en cualquier Windows 10/11, no requiere instalar intérpretes ni entornos virtuales y conversa directamente con COM (`DesignManager.Application`, `SolidEdge.Application`). Ideal para que funcione "recién clonado" en otro ordenador.
- **Cuándo migrar a Python:** si el proyecto incorpora parsing complejo de `.xlsx`/`.3mf`/`.gcode`, generación automática de imágenes o interfaces más ricas, Python (`pywin32` + `openpyxl`) resulta más cómodo y mantenible, manteniendo igualmente `.bat` lanzadores para conservar la comodidad del doble clic.

---

## 8. Uso colaborativo y multi-ordenador (GitHub + OneDrive)

Para que el sistema funcione de forma fiable entre varios PCs:

1. **Sin rutas absolutas en scripts:** todo script calcula la raíz del repositorio a partir de su propia ubicación (`$PSScriptRoot`), nunca con rutas fijas tipo `D:\Vault\...`.
2. **Cerrar Solid Edge y Excel antes de correr scripts o hacer commit:** evita errores por archivos bloqueados (`~$*.xlsx`), exportaciones con cambios sin guardar y conflictos binarios en Git.
3. **Versión de Solid Edge en otros ordenadores:** los scripts usan APIs COM compatibles desde **Solid Edge ST10 / 2019 en adelante**, siempre que el Solid Edge instalado sea de versión igual o superior a aquella con la que se guardaron los archivos de `CAD_V5`.
4. **Política de ejecución en un PC nuevo:** si Windows bloquea `export_stls.ps1`, usar [`exportar_stls.bat`](Impresion_3D/scripts/exportar_stls.bat) o ejecutar una vez:
   ```powershell
   Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned
   ```
5. **Higiene Git (`.gitignore` recomendado):** actualmente no existe archivo `.gitignore` en la raíz; conviene añadir uno para ignorar temporales de Solid Edge, Excel y LibreOffice (`*.log`, `~$*.xlsx`, `.~lock.*`) y evitar subir archivos basura al repositorio.

---

## 9. Decisiones abiertas / Puntos por refinar

- [ ] Cerrar el catálogo definitivo de categorías de Part Number (`ASM`, `PAR`, `PSM`, `STD`, `ELE`, `MEC`, `HER`...).
- [ ] Elegir formato interno del PN antes del separador `__`: con guion (`PAR-002-A__...`) o con guion bajo (`PAR_002_A__...`).
- [ ] Decidir si mantener [`Impresion_3D/BOM_Impresion3D.xlsx`](Impresion_3D/BOM_Impresion3D.xlsx) independiente o evolucionarlo hacia un BOM global multipestaña en la raíz o en carpeta específica.
- [ ] Decidir si los `.stl` y `.gcode` adoptarán también el prefijo `PN__` (recomendado una vez renombrado el CAD para trazar todo el flujo sin ambigüedades).
- [ ] Definir si el paso a **BOM → Script de exportación + `-CheckBOM`** se implementa extendiendo `export_stls.ps1` en PowerShell o dando el salto a Python.
- [ ] Añadir `.gitignore` en la raíz del repositorio antes de escalar la automatización.
