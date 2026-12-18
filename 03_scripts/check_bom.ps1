<#
.SYNOPSIS
    Audita la coherencia entre 01_CAD_V5 (SERPUGA.asm) y BOM_Serpuga.xlsx en modo solo lectura.

.DESCRIPTION
    Comprueba sin modificar ningun archivo:
    1. Integridad del Excel BOM_Serpuga.xlsx (tablas Tabla_3D, Tabla_Fab, Tabla_STD, Tabla_ELE,
       columnas comunes A:I, Part Numbers duplicados o vacios y valores validos).
    2. Integridad del CAD (enlaces rotos o externos en SERPUGA.asm, nomenclatura PN_<desc> o BASE_,
       coincidencia de la propiedad Document Number de Solid Edge y avisos de _3dprint obsoletos).
    3. Cruce CAD <-> BOM para piezas PAR y PSM (excluyendo BASE_* y Old): piezas faltantes en BOM
       y filas sobrantes que ya no estan activas en SERPUGA.asm.
    Opcionalmente lista los STD activos (-ListSTD), contrasta cantidades reales de ocurrencias en
    SERPUGA.asm (-CheckQuantities) y exporta las piezas faltantes a CSV (-ExportMissingCsv).
#>
[CmdletBinding()]
param(
    [string]$RootAsm = '',
    [string]$BomPath = '',
    [string]$PartsSearchDir = '',
    [string[]]$ExcludeDirNames = @('STD', 'Old', 'Manufacturing'),
    [string]$ExportMissingCsv = '',
    [switch]$ListSTD,
    [switch]$CheckQuantities,
    [switch]$PassThru
)

$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'bom_utils.ps1')
$defaults = Get-SerpugaPaths -ScriptDir $PSScriptRoot

if (-not $RootAsm)        { $RootAsm = $defaults.DefaultAsm }
if (-not $BomPath)        { $BomPath = $defaults.DefaultBom }
if (-not $PartsSearchDir) { $PartsSearchDir = $defaults.DefaultPar }

$rootAsmFull = [System.IO.Path]::GetFullPath($RootAsm)
$bomFull = [System.IO.Path]::GetFullPath($BomPath)
$partsSearchFull = [System.IO.Path]::GetFullPath($PartsSearchDir)
$anchorBase = $defaults.RepoRoot
$stdRoot = Join-Path $defaults.CadRoot 'STD'

# --- 1. Auditoria del Excel BOM ---
$bom = Read-BomWorkbook -BomPath $bomFull
$excelErrors = New-Object System.Collections.ArrayList
foreach ($be in $bom.Errors) { [void]$excelErrors.Add("Error de formula en Excel: $be") }

$requiredTables = @('Tabla_3D', 'Tabla_Fab', 'Tabla_STD', 'Tabla_ELE')
$requiredCommon = @('Part_Number','Pieza','Alcance','Cant_Base','Total_Requeridos','Disponibles','Pendientes','Estado','Comentarios')

foreach ($rt in $requiredTables) {
    if (-not $bom.Tables.ContainsKey($rt)) {
        [void]$excelErrors.Add("Falta la tabla obligatoria '$rt' en BOM_Serpuga.xlsx.")
        continue
    }
    $t = $bom.Tables[$rt]
    if ($t.Headers.Count -lt $requiredCommon.Count) {
        [void]$excelErrors.Add("Tabla '$rt' tiene menos de 9 columnas.")
    } else {
        for ($i = 0; $i -lt $requiredCommon.Count; $i++) {
            if ($t.Headers[$i] -ne $requiredCommon[$i]) {
                [void]$excelErrors.Add("Tabla '$rt' col $($i+1): esperada '$($requiredCommon[$i])', encontrada '$($t.Headers[$i])'.")
            }
        }
    }
    if ($rt -eq 'Tabla_3D' -and ($t.Headers -notcontains 'Exportar_STL')) {
        [void]$excelErrors.Add("Tabla_3D requiere la columna 'Exportar_STL'.")
    }
    if ($rt -eq 'Tabla_Fab' -and ($t.Headers -notcontains 'Proceso')) {
        [void]$excelErrors.Add("Tabla_Fab requiere la columna 'Proceso'.")
    }
}

$bomRowsByPN = @{}
$duplicatePNs = New-Object System.Collections.ArrayList
$bomWarnings = New-Object System.Collections.ArrayList

foreach ($rt in $requiredTables) {
    if (-not $bom.Tables.ContainsKey($rt)) { continue }
    $tbl = $bom.Tables[$rt]
    foreach ($row in $tbl.Rows) {
        $pn = ([string]$row['Part_Number']).Trim()
        if (-not $pn) {
            [void]$excelErrors.Add("${rt} fila $($row._RowNumber): Part_Number vacio (si borraste una pieza con Supr, elimina la fila de la tabla).")
            continue
        }
        $pnKey = $pn.ToUpperInvariant()
        if ($bomRowsByPN.ContainsKey($pnKey)) {
            $prev = $bomRowsByPN[$pnKey]
            [void]$duplicatePNs.Add("$pn ($($prev.Table) fila $($prev.RowNumber) y ${rt} fila $($row._RowNumber))")
        } else {
            $reqVal = 0.0
            [void][double]::TryParse(([string]$row['Total_Requeridos']).Replace(',', '.'), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$reqVal)
            $bomRowsByPN[$pnKey] = [PSCustomObject]@{
                PN        = $pn
                Pieza     = [string]$row['Pieza']
                Alcance   = [string]$row['Alcance']
                TotalReq  = $reqVal
                Table     = $rt
                Sheet     = $tbl.SheetName
                RowNumber = $row._RowNumber
                RowData   = $row
            }
        }

        $alc = ([string]$row['Alcance']).Trim()
        if ($alc -notin @('Modulo', 'Robot')) {
            [void]$excelErrors.Add("${rt} fila $($row._RowNumber) ($pn): Alcance invalido '$alc' (esperado 'Modulo' o 'Robot').")
        }
        if ($rt -eq 'Tabla_3D' -and $tbl.Headers -contains 'Exportar_STL') {
            $exp = ([string]$row['Exportar_STL']).Trim().ToUpperInvariant()
            if ($exp -notin @('SI', 'SÍ', 'NO')) {
                [void]$bomWarnings.Add("Tabla_3D fila $($row._RowNumber) ($pn): Exportar_STL='$exp' (use SI o NO).")
            }
        }
    }
}

# --- 2. Auditoria CAD (SERPUGA.asm + Document Number) ---
$cadTree = Get-ActiveCadTree -RootAsmFull $rootAsmFull -AnchorBase $anchorBase -CadRootFull $defaults.CadRoot -ExcludeDirNames $ExcludeDirNames -CollectSTD
$cadPartsAll = @($cadTree.ActivePar) + @($cadTree.ActivePsm)
$docNumMap = Get-SolidEdgeDocNumberMap -FilePaths $cadPartsAll

$invalidNames = New-Object System.Collections.ArrayList
$docNumMismatches = New-Object System.Collections.ArrayList
$activeCadByPN = @{}

foreach ($cp in $cadPartsAll) {
    $parsed = Parse-PartFileName $cp
    $rel = Get-RelativeRepoPath -FullPath $cp -AnchorDir $anchorBase
    $docNum = if ($docNumMap.ContainsKey($cp)) { $docNumMap[$cp] } else { '' }

    if (-not $parsed.ValidName) {
        [void]$invalidNames.Add([PSCustomObject]@{ Archivo = $rel; DocNumber = $docNum })
        continue
    }

    if ($parsed.IsBase) {
        if ($docNum -ne '') {
            [void]$docNumMismatches.Add([PSCustomObject]@{ Archivo = $rel; Esperado = '(vacio BASE)'; Real = $docNum })
        }
        continue
    }

    if ($docNum -ne $parsed.PN) {
        [void]$docNumMismatches.Add([PSCustomObject]@{ Archivo = $rel; Esperado = $parsed.PN; Real = $(if ($docNum) { $docNum } else { '(vacio)' }) })
    }

    $pnKey = $parsed.PN.ToUpperInvariant()
    if (-not $activeCadByPN.ContainsKey($pnKey)) {
        $activeCadByPN[$pnKey] = New-Object System.Collections.ArrayList
    }
    [void]$activeCadByPN[$pnKey].Add([PSCustomObject]@{
        Full   = $cp
        Rel    = $rel
        Parsed = $parsed
    })
}

# Detectar _3dprint mas antiguos que su equivalente normal en PAR/
$stale3d = New-Object System.Collections.ArrayList
if (Test-Path -LiteralPath $partsSearchFull -PathType Container) {
    $parDisk = Get-ChildItem -LiteralPath $partsSearchFull -Recurse -File -Filter '*.par' | Where-Object {
        -not (Test-IsExcludedPath -FullPath $_.FullName -BaseAnchor $anchorBase -ExcludedNames $ExcludeDirNames)
    }
    $parDiskByStem = @{}
    foreach ($pf in $parDisk) {
        $parDiskByStem[[System.IO.Path]::GetFileNameWithoutExtension($pf.Name).ToLowerInvariant()] = $pf
    }
    foreach ($pf in $parDisk) {
        $stem = [System.IO.Path]::GetFileNameWithoutExtension($pf.Name)
        if ($stem.EndsWith('_3dprint', [System.StringComparison]::OrdinalIgnoreCase)) { continue }
        $key3d = ($stem + '_3dprint').ToLowerInvariant()
        if ($parDiskByStem.ContainsKey($key3d)) {
            $pf3d = $parDiskByStem[$key3d]
            if (($pf.LastWriteTime - $pf3d.LastWriteTime).TotalSeconds -gt 2.0) {
                [void]$stale3d.Add([PSCustomObject]@{
                    Normal  = Get-RelativeRepoPath -FullPath $pf.FullName -AnchorDir $anchorBase
                    Print3D = Get-RelativeRepoPath -FullPath $pf3d.FullName -AnchorDir $anchorBase
                })
            }
        }
    }
}

# --- 3. Cruce CAD <-> BOM (PAR y PSM) ---
$faltanEnBOM = New-Object System.Collections.ArrayList
foreach ($pnKey in ($activeCadByPN.Keys | Sort-Object)) {
    $entries = $activeCadByPN[$pnKey]
    $rep = $entries[0]
    if (-not $bomRowsByPN.ContainsKey($pnKey)) {
        [void]$faltanEnBOM.Add([PSCustomObject]@{
            Part_Number = $rep.Parsed.PN
            Pieza       = $rep.Parsed.Description
            Categoria   = $rep.Parsed.Category
            Origen      = ($entries | ForEach-Object { $_.Rel }) -join '; '
        })
    }
}

$sobranEnBOM = New-Object System.Collections.ArrayList
foreach ($pnKey in ($bomRowsByPN.Keys | Sort-Object)) {
    $bRow = $bomRowsByPN[$pnKey]
    if ($bRow.PN -match '^(PAR|PSM)-\d+') {
        if (-not $activeCadByPN.ContainsKey($pnKey)) {
            [void]$sobranEnBOM.Add([PSCustomObject]@{
                Part_Number = $bRow.PN
                Pieza       = $bRow.Pieza
                Ubicacion   = "$($bRow.Sheet) (fila $($bRow.RowNumber))"
            })
        }
    }
}

# --- 4. Opcional: Conteo real de ocurrencias (-CheckQuantities) ---
$qtyDiffs = New-Object System.Collections.ArrayList
$qtyCheckedCount = 0

if ($CheckQuantities) {
    $cadCountsByPN = @{}

    function Walk-SubOccurrences {
        param($SubOccCollection, [string]$CadAnchor, [string[]]$ExclNames, [hashtable]$Counts)
        if ($null -eq $SubOccCollection) { return }
        $st = $SubOccCollection.GetType()
        $cnt = [int]$st.InvokeMember('Count', 'GetProperty', $null, $SubOccCollection, $null)
        for ($i = 1; $i -le $cnt; $i++) {
            $sub = $st.InvokeMember('Item', 'InvokeMethod', $null, $SubOccCollection, @($i))
            $subT = $sub.GetType()

            $include = $true
            try {
                $asOcc = $subT.InvokeMember('ThisAsOccurrence', 'GetProperty', $null, $sub, $null)
                if ($null -ne $asOcc) {
                    $include = [bool]$asOcc.GetType().InvokeMember('IncludeInBom', 'GetProperty', $null, $asOcc, $null)
                }
            } catch {}
            if (-not $include) { continue }

            $isSubAsm = $false
            try { $isSubAsm = [bool]$subT.InvokeMember('Subassembly', 'GetProperty', $null, $sub, $null) } catch {}
            $fn = ''
            try { $fn = [string]$subT.InvokeMember('SubOccurrenceFileName', 'GetProperty', $null, $sub, $null) } catch {}

            if ($isSubAsm) {
                $children = $subT.InvokeMember('SubOccurrences', 'GetProperty', $null, $sub, $null)
                Walk-SubOccurrences -SubOccCollection $children -CadAnchor $CadAnchor -ExclNames $ExclNames -Counts $Counts
            } elseif ($fn) {
                if (Test-IsExcludedPath -FullPath $fn -BaseAnchor $CadAnchor -ExcludedNames $ExclNames) { continue }
                $parsed = Parse-PartFileName $fn
                if (-not $parsed.IsBase -and $parsed.PN) {
                    $k = $parsed.PN.ToUpperInvariant()
                    if (-not $Counts.ContainsKey($k)) { $Counts[$k] = 0 }
                    $Counts[$k]++
                }
            }
        }
    }

    $se = $null
    $asmDoc = $null
    try {
        $se = New-Object -ComObject SolidEdge.Application
        $se.DisplayAlerts = $false
        $se.Visible = $false
        $docs = $se.GetType().InvokeMember('Documents', 'GetProperty', $null, $se, $null)
        $asmDoc = $docs.GetType().InvokeMember('Open', 'InvokeMethod', $null, $docs, @([string]$rootAsmFull))
        $occs = $asmDoc.GetType().InvokeMember('Occurrences', 'GetProperty', $null, $asmDoc, $null)
        $occsT = $occs.GetType()
        $occCount = [int]$occsT.InvokeMember('Count', 'GetProperty', $null, $occs, $null)

        for ($i = 1; $i -le $occCount; $i++) {
            $occ = $occsT.InvokeMember('Item', 'InvokeMethod', $null, $occs, @($i))
            $occT = $occ.GetType()
            $include = $true
            try { $include = [bool]$occT.InvokeMember('IncludeInBom', 'GetProperty', $null, $occ, $null) } catch {}
            if (-not $include) { continue }

            $isSubAsm = $false
            try { $isSubAsm = [bool]$occT.InvokeMember('Subassembly', 'GetProperty', $null, $occ, $null) } catch {}
            $fn = ''
            try { $fn = [string]$occT.InvokeMember('OccurrenceFileName', 'GetProperty', $null, $occ, $null) } catch {}

            if ($isSubAsm) {
                $children = $occT.InvokeMember('SubOccurrences', 'GetProperty', $null, $occ, $null)
                Walk-SubOccurrences -SubOccCollection $children -CadAnchor $anchorBase -ExclNames $ExcludeDirNames -Counts $cadCountsByPN
            } elseif ($fn) {
                if (Test-IsExcludedPath -FullPath $fn -BaseAnchor $anchorBase -ExcludedNames $ExcludeDirNames) { continue }
                $parsed = Parse-PartFileName $fn
                if (-not $parsed.IsBase -and $parsed.PN) {
                    $k = $parsed.PN.ToUpperInvariant()
                    if (-not $cadCountsByPN.ContainsKey($k)) { $cadCountsByPN[$k] = 0 }
                    $cadCountsByPN[$k]++
                }
            }
        }
    } finally {
        if ($null -ne $asmDoc) {
            try { [void]($asmDoc.GetType().InvokeMember('Close', 'InvokeMethod', $null, $asmDoc, @($false))) } catch {}
        }
        if ($null -ne $se) {
            try { $se.Quit() } catch {}
            try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($se) | Out-Null } catch {}
        }
    }

    foreach ($pnKey in ($bomRowsByPN.Keys | Sort-Object)) {
        $bRow = $bomRowsByPN[$pnKey]
        if ($bRow.PN -notmatch '^(PAR|PSM)-\d+') { continue }
        $qtyCheckedCount++
        $cadQty = if ($cadCountsByPN.ContainsKey($pnKey)) { [int]$cadCountsByPN[$pnKey] } else { 0 }
        $bomQty = [int][math]::Round($bRow.TotalReq)
        if ($cadQty -ne $bomQty) {
            [void]$qtyDiffs.Add([PSCustomObject]@{
                Part_Number = $bRow.PN
                Pieza       = $bRow.Pieza
                En_CAD      = $cadQty
                En_BOM      = $bomQty
                Diferencia  = ($cadQty - $bomQty)
                Hoja        = $bRow.Sheet
            })
        }
    }
}

# --- 5. Exportar CSV opcional ---
if ($ExportMissingCsv) {
    $csvFull = [System.IO.Path]::GetFullPath($ExportMissingCsv)
    $faltanEnBOM | Export-Csv -LiteralPath $csvFull -NoTypeInformation -Encoding UTF8
}

# --- 6. Informe en consola ---
Write-Host ""
Write-Host "=== Verificacion CAD <-> BOM (Serpuga) ==="
Write-Host ("Ensamblaje raiz : $rootAsmFull")
Write-Host ("BOM analizado   : $bomFull")
Write-Host ("Docs CAD leidos : $($cadTree.VisitedCount) | PAR activos: $($cadTree.ActivePar.Count) | PSM activos: $($cadTree.ActivePsm.Count) | STD activos: $($cadTree.ActiveStd.Count)")
Write-Host ("Filas BOM (PN)  : $($bomRowsByPN.Count)")

Write-Host ""
Write-Host ("1) Faltan en el BOM ($($faltanEnBOM.Count)):")
if ($faltanEnBOM.Count -gt 0) {
    ($faltanEnBOM | Format-Table -AutoSize | Out-String -Width 220).TrimEnd() | Write-Host
} else {
    Write-Host "   OK - Todas las piezas PAR/PSM activas de SERPUGA.asm estan en el BOM."
}

Write-Host ""
Write-Host ("2) En el BOM pero no activos en SERPUGA.asm ($($sobranEnBOM.Count)):")
if ($sobranEnBOM.Count -gt 0) {
    ($sobranEnBOM | Format-Table -AutoSize | Out-String -Width 220).TrimEnd() | Write-Host
} else {
    Write-Host "   OK - Todos los PAR/PSM del BOM estan activos en el ensamblaje."
}

Write-Host ""
Write-Host ("3) Integridad CAD (enlaces rotos: $($cadTree.BrokenLinks.Count) | externos: $($cadTree.ExternalLinks.Count) | nombres invalidos: $($invalidNames.Count) | Document Number: $($docNumMismatches.Count) | _3dprint obsoletos: $($stale3d.Count)):")
if ($cadTree.BrokenLinks.Count -gt 0) {
    Write-Host "   Enlaces rotos:"
    $cadTree.BrokenLinks | ForEach-Object { Write-Host "     - $($_.Origen) -> $($_.Destino)" }
}
if ($cadTree.ExternalLinks.Count -gt 0) {
    Write-Host "   Enlaces externos a 01_CAD_V5:"
    $cadTree.ExternalLinks | ForEach-Object { Write-Host "     - $($_.Origen) -> $($_.Destino)" }
}
if ($invalidNames.Count -gt 0) {
    Write-Host "   Nombres sin formato PN_desc:"
    $invalidNames | ForEach-Object { Write-Host "     - $($_.Archivo)" }
}
if ($docNumMismatches.Count -gt 0) {
    Write-Host "   Document Number distinto al archivo:"
    ($docNumMismatches | Format-Table -AutoSize | Out-String -Width 220).TrimEnd() | Write-Host
}
if ($stale3d.Count -gt 0) {
    Write-Host "   Variantes _3dprint mas antiguas que su version normal:"
    ($stale3d | Format-Table -AutoSize | Out-String -Width 220).TrimEnd() | Write-Host
}
if ($cadTree.BrokenLinks.Count -eq 0 -and $cadTree.ExternalLinks.Count -eq 0 -and $invalidNames.Count -eq 0 -and $docNumMismatches.Count -eq 0 -and $stale3d.Count -eq 0) {
    Write-Host "   OK - CAD integro y sincronizado."
}

Write-Host ""
Write-Host ("4) Integridad del Excel (errores: $($excelErrors.Count) | PN duplicados: $($duplicatePNs.Count) | avisos: $($bomWarnings.Count)):")
if ($excelErrors.Count -gt 0)  { $excelErrors  | ForEach-Object { Write-Host "   ERROR: $_" } }
if ($duplicatePNs.Count -gt 0) { $duplicatePNs | ForEach-Object { Write-Host "   DUPLICADO: $_" } }
if ($bomWarnings.Count -gt 0)  { $bomWarnings  | ForEach-Object { Write-Host "   AVISO: $_" } }
if ($excelErrors.Count -eq 0 -and $duplicatePNs.Count -eq 0 -and $bomWarnings.Count -eq 0) {
    Write-Host "   OK - Tablas, cabeceras, formulas y PNs validos."
}

if ($CheckQuantities) {
    Write-Host ""
    Write-Host ("5) Contraste de cantidades reales en SERPUGA.asm ($qtyCheckedCount piezas PAR/PSM revisadas):")
    if ($qtyDiffs.Count -gt 0) {
        ($qtyDiffs | Format-Table -AutoSize | Out-String -Width 220).TrimEnd() | Write-Host
    } else {
        Write-Host "   OK - Todas las cantidades del BOM coinciden con las ocurrencias de SERPUGA.asm."
    }
}

if ($ListSTD) {
    Write-Host ""
    Write-Host ("6) Componentes STD activos en SERPUGA.asm ($($cadTree.ActiveStd.Count)):")
    foreach ($sp in $cadTree.ActiveStd) {
        Write-Host ("   - " + (Get-RelativeRepoPath -FullPath $sp -AnchorDir $stdRoot))
    }
}

if ($ExportMissingCsv) {
    Write-Host ""
    Write-Host ("CSV de piezas faltantes guardado en: $([System.IO.Path]::GetFullPath($ExportMissingCsv))")
}

$hardErrors = $cadTree.BrokenLinks.Count + $excelErrors.Count + $duplicatePNs.Count
Write-Host ""
Write-Host ("Resumen -> Faltan BOM: $($faltanEnBOM.Count) | Sobran BOM: $($sobranEnBOM.Count) | Errores graves: $hardErrors")

if ($PassThru) {
    [PSCustomObject]@{
        FaltanEnBOM      = @($faltanEnBOM)
        SobranEnBOM      = @($sobranEnBOM)
        BrokenLinks      = @($cadTree.BrokenLinks)
        ExternalLinks    = @($cadTree.ExternalLinks)
        DocNumMismatches = @($docNumMismatches)
        Stale3D          = @($stale3d)
        ExcelErrors      = @($excelErrors)
        DuplicatePNs     = @($duplicatePNs)
        QtyDiffs         = @($qtyDiffs)
        ActiveStd        = @($cadTree.ActiveStd)
    }
}

if ($hardErrors -gt 0) {
    exit 1
}
