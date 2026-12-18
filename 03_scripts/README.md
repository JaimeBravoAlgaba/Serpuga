# Scripts de automatización CAD / BOM / STL (`03_scripts/`)

Herramientas PowerShell 5.1 reutilizables para el repositorio **Serpuga** *(ver también la visión general en [`Arquitectura_archivos.md`](../02_Documentacion/Arquitectura_archivos.md) y la guía del Excel en [`BOM_Guia.md`](../02_Documentacion/BOM_Guia.md))*:

- [`export_stls.ps1`](export_stls.ps1) / [`exportar_stls.bat`](exportar_stls.bat): exportación automática de `.stl` guiada por [`BOM_Serpuga.xlsx`](../BOM_Serpuga.xlsx) (o por ensamblaje `.asm` con `-IgnoreBOM`).
- [`check_bom.ps1`](check_bom.ps1) / [`verificar_bom.bat`](verificar_bom.bat): auditoría de solo lectura entre [`01_CAD_V5/ASM/SERPUGA.asm`](../01_CAD_V5/ASM/SERPUGA.asm) y [`BOM_Serpuga.xlsx`](../BOM_Serpuga.xlsx).
- [`bom_utils.ps1`](bom_utils.ps1): librería compartida de funciones (parseo de Part Numbers, lectura XML de `.xlsx`, recorrido de Design Manager y lectura de `Document Number`).

---

## Requisitos

- Windows con **Solid Edge** instalado (**ST10 / 2019 o superior**, de versión `>=` a la usada para guardar `01_CAD_V5`). No requiere módulos externos de Python ni de Excel.
- **Cierra Solid Edge** antes de ejecutar los scripts (evita archivos bloqueados o exportaciones con cambios sin guardar). Ambos scripts **sí funcionan con `BOM_Serpuga.xlsx` abierto en Excel**, ya que leen el libro en solo lectura.
- Si PowerShell bloquea los `.ps1` (`UnauthorizedAccess`), habilita una sola vez para tu usuario:
  ```powershell
  Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned
  ```
  *(O utiliza directamente [`exportar_stls.bat`](exportar_stls.bat) y [`verificar_bom.bat`](verificar_bom.bat), que aplican `-ExecutionPolicy Bypass` solo a esa ejecución).*

---

## 1. Exportación de STL (`export_stls.ps1`)

### Qué hace

1. Lee la tabla `Tabla_3D` (`Impresion_3D`) de [`BOM_Serpuga.xlsx`](../BOM_Serpuga.xlsx) y selecciona las filas con `Exportar_STL = SI` (omitiendo ejes y piezas metálicas).
2. Resuelve cada `Part_Number` contra `01_CAD_V5/PAR/` (ignorando siempre `BASE_*.par`, `STD`, `Old` y `Manufacturing`), priorizando `*_3dprint.par` y avisando si el `_3dprint` es más antiguo que el normal o si la pieza no está activa en `SERPUGA.asm`.
3. Exporta a `.stl` binario en milímetros en [`04_Impresion_3D/STL/`](../04_Impresion_3D/STL) mediante `SolidEdge.Application` y borra los `.log` automáticos.
4. Guarda las huellas **SHA-256** en `04_Impresion_3D/STL/stl_manifest.json` para que `-OnlyChanged` sea fiable entre varios ordenadores tras hacer `git pull`.
5. Avisa si quedan `.stl` antiguos/huérfanos en la carpeta de salida (y los elimina si se pasa `-CleanOld`).

### Ejemplos de uso (desde la raíz `21_Serpuga`)

```powershell
# Exportacion normal guiada por BOM_Serpuga.xlsx
.\03_scripts\export_stls.ps1

# Exportar solo piezas cuyo .par ha cambiado (comparacion por SHA-256)
.\03_scripts\export_stls.ps1 -OnlyChanged

# Simular sin abrir Solid Edge ni modificar archivos
.\03_scripts\export_stls.ps1 -DryRun

# Exportar solo cambiados y limpiar STL huerfanos/antiguos
.\03_scripts\export_stls.ps1 -OnlyChanged -CleanOld

# Exportar un subensamblaje suelto sin consultar el BOM
.\03_scripts\export_stls.ps1 -IgnoreBOM -RootAsm "01_CAD_V5\ASM\Drivetrain\Assembly_motriz.asm" -OutputDir ".\STL_motriz"
```

### Parámetros de `export_stls.ps1`

| Parámetro | Por defecto | Descripción |
| :--- | :--- | :--- |
| `-BomPath` | `BOM_Serpuga.xlsx` | Ruta del BOM maestro. |
| `-RootAsm` | `01_CAD_V5\ASM\SERPUGA.asm` | Ensamblaje raíz para validar piezas activas (o fuente con `-IgnoreBOM`). |
| `-OutputDir` | `04_Impresion_3D\STL` | Carpeta destino de los `.stl`. |
| `-PartsSearchDir` | `01_CAD_V5\PAR` | Carpeta donde resolver piezas por PN y variantes `_3dprint`. |
| `-ManifestPath` | `04_Impresion_3D\STL\stl_manifest.json` | Archivo de hashes SHA-256 para `-OnlyChanged`. |
| `-ExcludeDirNames` | `@('STD','Old','Manufacturing')` | Carpetas ignoradas. |
| `-Suffix3DPrint` | `'_3dprint'` | Sufijo de variantes 3D. |
| `-IgnoreBOM` | `$false` | Ignora el BOM y exporta todas las `.par` activas del `-RootAsm`. |
| `-OnlyChanged` | `$false` | Omite piezas cuyo `.stl` ya existe y coincide en SHA-256 con el manifiesto. |
| `-CleanOld` | `$false` | Elimina de `OutputDir` los `.stl` que ya no figuran en `Exportar_STL = SI`. |
| `-IncludeInterpart` | `$false` | Incluye enlaces *inter-part* en el rastreo del ensamblaje. |
| `-DryRun` | `$false` | Simula la ejecución sin abrir Solid Edge ni escribir en disco. |
| `-KeepLogs` | `$false` | Conserva los `.log` de exportación. |
| `-PassThru` | `$false` | Devuelve objetos PowerShell por pipeline. |

---

## 2. Verificación CAD ↔ BOM (`check_bom.ps1`)

Script **100 % de solo lectura** para validar antes de imprimir o hacer commit:

1. **Cruce CAD ↔ BOM (`PAR` y `PSM`, excluyendo `BASE_`):** lista piezas activas en `SERPUGA.asm` que faltan en el BOM y filas `PAR`/`PSM` del BOM que ya no están en el ensamblaje.
2. **Integridad CAD:** detecta enlaces rotos o externos fuera de `01_CAD_V5`, nombres sin formato `<CAT>-<NNN>[-<LETRA>]_<desc>` / `BASE_`, discrepancias con la propiedad `Document Number` de Solid Edge y archivos `_3dprint` más antiguos que su versión normal.
3. **Integridad Excel:** valida las 4 tablas (`Tabla_3D`, `Tabla_Fab`, `Tabla_STD`, `Tabla_ELE`), las 9 columnas comunes `A:I`, Part Numbers duplicados/vacíos, `Alcance` y `Exportar_STL`.

### Ejemplos de uso (desde la raíz `21_Serpuga`)

```powershell
# Verificacion rapida (~5-10 s, sin abrir Solid Edge completo)
.\03_scripts\check_bom.ps1

# Incluir listado de piezas comerciales activas en 01_CAD_V5\STD\
.\03_scripts\check_bom.ps1 -ListSTD

# Contrastar tambien cantidades reales de ocurrencias en SERPUGA.asm (~25-35 s)
.\03_scripts\check_bom.ps1 -CheckQuantities

# Exportar piezas faltantes a CSV para pegar en Excel
.\03_scripts\check_bom.ps1 -ExportMissingCsv .\faltan_bom.csv
```

### Parámetros de `check_bom.ps1`

| Parámetro | Por defecto | Descripción |
| :--- | :--- | :--- |
| `-RootAsm` | `01_CAD_V5\ASM\SERPUGA.asm` | Ensamblaje raíz a auditar. |
| `-BomPath` | `BOM_Serpuga.xlsx` | Ruta del BOM maestro. |
| `-PartsSearchDir` | `01_CAD_V5\PAR` | Carpeta donde revisar desfases `_3dprint` vs. normal. |
| `-ExcludeDirNames` | `@('STD','Old','Manufacturing')` | Carpetas excluidas de la auditoría de piezas propias. |
| `-ListSTD` | `$false` | Lista los archivos activos de `01_CAD_V5\STD\` en el ensamblaje. |
| `-CheckQuantities` | `$false` | Abre `SERPUGA.asm` en Solid Edge oculto para contrastar cantidades reales. |
| `-ExportMissingCsv` | `''` | Exporta las piezas faltantes en el BOM a un archivo CSV. |
| `-PassThru` | `$false` | Devuelve el objeto de resultados por pipeline. |

### Tiempos orientativos

- `check_bom.ps1` (normal o `-ListSTD`): **~5 – 10 s**.
- `check_bom.ps1 -CheckQuantities`: **~20 – 35 s** (abre `SERPUGA.asm` en Solid Edge oculto para contar todas las ocurrencias).
- `export_stls.ps1 -DryRun` o `-OnlyChanged` sin cambios: **~5 – 10 s**.
- `export_stls.ps1` completo (15 piezas): **~45 – 70 s**.
