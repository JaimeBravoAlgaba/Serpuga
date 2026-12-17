# Exportación automática de STL (`export_stls.ps1`)

Script reutilizable para exportar a `.stl` las piezas `.par` activas de cualquier ensamblaje (`.asm`) de Solid Edge y todos sus subensamblajes.

## Qué hace

1. **Rastrea dependencias activas** desde el ensamblaje raíz mediante `DesignManager.Application`.
   - Omite por defecto enlaces *inter-part* (piezas maestras usadas solo como referencia de geometría, p. ej. `Tambor_maestro.par`).
   - Excluye por defecto las carpetas `STD`, `Old` y `Manufacturing`.
2. **Prioriza versiones `_3dprint`**: si una pieza activa tiene homólogo `<nombre>_3dprint.par` (en la misma carpeta o dentro de `PAR/`), exporta esa versión en lugar de la normal.
3. **Exporta a STL binario** en segundo plano mediante `SolidEdge.Application`, borra los `.log` automáticos de exportación y muestra en consola el listado final de piezas procesadas.

## Requisitos

- Windows con **Solid Edge** instalado (**ST10 / 2019 o superior**, siempre de versión igual o superior a la usada para guardar los archivos CAD; usa sus APIs COM nativas, sin módulos adicionales).
- **No hace falta tener Solid Edge abierto** (de hecho es mejor tenerlo cerrado): el script abre y cierra automáticamente Design Manager y Solid Edge en segundo plano. Si lo tienes abierto, guarda antes tus cambios para evitar archivos bloqueados o exportaciones desactualizadas.

### Si PowerShell bloquea la ejecución de scripts (`UnauthorizedAccess`)

Si al ejecutar `.\Impresion_3D\scripts\export_stls.ps1` (o `.\export_stls.ps1` desde dentro de la carpeta `scripts`) aparece que *la ejecución de scripts está deshabilitada*, habilítala una sola vez para tu usuario (sin permisos de administrador):

```powershell
Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned
```

Alternativas sin cambiar la configuración de Windows:
- Usar [`exportar_stls.bat`](exportar_stls.bat) (ejecuta con `-ExecutionPolicy Bypass` solo en esa ventana).
- O lanzar: `powershell -ExecutionPolicy Bypass -File .\Impresion_3D\scripts\export_stls.ps1`

## Uso rápido

### Opción 1: Doble clic
Ejecuta [`exportar_stls.bat`](exportar_stls.bat) para exportar todo el robot (`CAD_V5\ASM\SERPUGA.asm`) hacia `Impresion_3D\STL\`.

### Opción 2: PowerShell (desde la raíz del proyecto `21_Serpuga`, o `.\export_stls.ps1` dentro de `Impresion_3D\scripts\`)

```powershell
# Exportación completa por defecto (SERPUGA.asm -> Impresion_3D\STL\)
.\Impresion_3D\scripts\export_stls.ps1

# Exportar solo las piezas modificadas desde el último STL
.\Impresion_3D\scripts\export_stls.ps1 -OnlyChanged

# Simular sin abrir Solid Edge ni escribir archivos (ver qué exportaría)
.\Impresion_3D\scripts\export_stls.ps1 -DryRun

# Exportar únicamente un subensamblaje a una carpeta concreta
.\Impresion_3D\scripts\export_stls.ps1 -RootAsm "CAD_V5\ASM\Drivetrain\Assembly_motriz.asm" -OutputDir ".\STL_motriz"

# Guardar el listado resultante en CSV
.\Impresion_3D\scripts\export_stls.ps1 -OnlyChanged -PassThru | Export-Csv .\piezas_stl.csv -NoTypeInformation -Encoding UTF8
```

> El lanzador `.bat` también admite argumentos por línea de comandos, por ejemplo: `exportar_stls.bat -OnlyChanged`.

## Tiempos orientativos

Para el robot completo (`SERPUGA.asm`, ~20 piezas activas):
- **Exportación completa:** ~`1 – 1,5 min` (~10 s rastreando el ensamblaje + ~15–20 s arrancando Solid Edge oculto + ~2–3 s por pieza).
- **Con `-OnlyChanged` (sin cambios) o `-DryRun`:** ~`5 – 10 s` (no arranca Solid Edge).
- **Con `-OnlyChanged` (1–3 piezas editadas):** ~`25 – 35 s`.

> Mientras Solid Edge exporta en segundo plano, la consola puede parecer quieta durante 20–60 s antes de imprimir la tabla completa al finalizar.

## Parámetros disponibles

| Parámetro | Por defecto | Descripción |
| --- | --- | --- |
| `-RootAsm` | `CAD_V5\ASM\SERPUGA.asm` | Ensamblaje `.asm` raíz a analizar. |
| `-OutputDir` | `Impresion_3D\STL\` | Carpeta donde se guardan los `.stl` (se crea si no existe). |
| `-PartsSearchDir` | Carpeta `PAR\` más cercana | Directorio donde buscar versiones `_3dprint` cuando están en otra subcarpeta. |
| `-ExcludeDirNames` | `@('STD','Old','Manufacturing')` | Nombres de carpeta a ignorar durante el rastreo y búsqueda. |
| `-Suffix3DPrint` | `'_3dprint'` | Sufijo usado para identificar variantes de impresión 3D. |
| `-IncludeInterpart` | `$false` | Incluye enlaces *inter-part* (piezas maestras no colocadas físicamente). |
| `-OnlyChanged` | `$false` | Omite piezas cuyo `.stl` ya existe y es igual o más reciente que el `.par`. |
| `-DryRun` | `$false` | Muestra la tabla de piezas sin abrir Solid Edge ni exportar archivos. |
| `-KeepLogs` | `$false` | Conserva los `.log` generados por Solid Edge en la carpeta de salida. |
| `-PassThru` | `$false` | Devuelve objetos PowerShell (`Pieza`, `Modo`, `Estado`, `Aviso`, `Origen`, `ArchivoSTL`) por pipeline además de imprimir la tabla. |

## Interpretación del listado y avisos

- **`Modo`**:
  - `3dprint (directo)`: el ensamblaje ya enlaza directamente al archivo `*_3dprint.par`.
  - `3dprint (sustituido)`: el ensamblaje enlaza al `.par` normal, pero el script encontró y exportó su equivalente `*_3dprint.par`.
  - `normal`: no existe variante `_3dprint`; se exporta el `.par` activo tal cual.
- **Avisos habituales**:
  - `_3dprint mas antiguo que normal`: el `.par` normal se modificó después que su copia `_3dprint`. Conviene revisar si falta trasladar algún cambio antes de imprimir.
  - `AVISO - Enlaces rotos detectados`: algún subensamblaje tiene referencias que no existen en disco y podrían quedar piezas fuera de la exportación.
