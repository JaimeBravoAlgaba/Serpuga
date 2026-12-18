<#
.SYNOPSIS
    Exporta a STL las piezas 3D de Serpuga guiado por BOM_Serpuga.xlsx (o por ensamblaje con -IgnoreBOM).

.DESCRIPTION
    Por defecto lee la tabla Tabla_3D (hoja Impresion_3D) de BOM_Serpuga.xlsx en modo solo lectura,
    filtra las filas con Exportar_STL = SI, resuelve cada Part_Number contra 01_CAD_V5\PAR\ (excluyendo
    siempre BASE_*.par y carpetas STD/Old/Manufacturing, y priorizando *_3dprint.par), y exporta a
    STL binario en 04_Impresion_3D\STL\ via SolidEdge.Application.
    Usa hashes SHA-256 en stl_manifest.json para que -OnlyChanged funcione de forma fiable entre PCs
    tras hacer git pull, y detecta STL huerfanos en la carpeta de salida (-CleanOld para borrarlos).
#>
[CmdletBinding()]
param(
    [string]$RootAsm = '',
    [string]$BomPath = '',
    [string]$OutputDir = '',
    [string]$PartsSearchDir = '',
    [string]$ManifestPath = '',
    [string[]]$ExcludeDirNames = @('STD', 'Old', 'Manufacturing'),
    [string]$Suffix3DPrint = '_3dprint',
    [switch]$IgnoreBOM,
    [switch]$IncludeInterpart,
    [switch]$OnlyChanged,
    [switch]$CleanOld,
    [switch]$DryRun,
    [switch]$KeepLogs,
    [switch]$PassThru
)

$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'bom_utils.ps1')
$defaults = Get-SerpugaPaths -ScriptDir $PSScriptRoot

if (-not $RootAsm)        { $RootAsm = $defaults.DefaultAsm }
if (-not $BomPath)        { $BomPath = $defaults.DefaultBom }
if (-not $OutputDir)      { $OutputDir = $defaults.DefaultStl }
if (-not $PartsSearchDir) { $PartsSearchDir = $defaults.DefaultPar }
if (-not $ManifestPath)   { $ManifestPath = $defaults.DefaultManif }

$rootAsmFull = [System.IO.Path]::GetFullPath($RootAsm)
$bomFull = [System.IO.Path]::GetFullPath($BomPath)
$partsSearchFull = [System.IO.Path]::GetFullPath($PartsSearchDir)
$outputDirFull = [System.IO.Path]::GetFullPath($OutputDir)
$manifestFull = [System.IO.Path]::GetFullPath($ManifestPath)
$anchorBase = $defaults.RepoRoot

if (-not (Test-Path -LiteralPath $rootAsmFull -PathType Leaf)) {
    throw "No se encuentra el ensamblaje raiz: $rootAsmFull"
}
if (-not (Test-Path -LiteralPath $partsSearchFull -PathType Container)) {
    throw "No existe PartsSearchDir: $partsSearchFull"
}

# --- FASE 1: Inventario local de .par (excluyendo BASE_* y ExcludeDirNames) ---
$parByPN = @{}
$parByStem = @{}
$parByFull = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)

Get-ChildItem -LiteralPath $partsSearchFull -Recurse -File -Filter '*.par' | ForEach-Object {
    if (Test-IsExcludedPath -FullPath $_.FullName -BaseAnchor $anchorBase -ExcludedNames $ExcludeDirNames) {
        return
    }
    $parsed = Parse-PartFileName $_.Name
    if ($parsed.IsBase) { return }

    $full = [System.IO.Path]::GetFullPath($_.FullName)
    $entry = [PSCustomObject]@{
        File   = $_
        Full   = $full
        Parsed = $parsed
    }
    $parByFull[$full] = $entry

    $stemKey = $parsed.Stem.ToLowerInvariant()
    if (-not $parByStem.ContainsKey($stemKey)) { $parByStem[$stemKey] = New-Object System.Collections.ArrayList }
    [void]$parByStem[$stemKey].Add($entry)

    if ($parsed.PN) {
        $pnKey = $parsed.PN.ToUpperInvariant()
        if (-not $parByPN.ContainsKey($pnKey)) { $parByPN[$pnKey] = New-Object System.Collections.ArrayList }
        [void]$parByPN[$pnKey].Add($entry)
    }
}

# --- FASE 2: Arbol activo desde Solid Edge Design Manager ---
$cadTree = Get-ActiveCadTree -RootAsmFull $rootAsmFull -AnchorBase $anchorBase -CadRootFull $defaults.CadRoot -ExcludeDirNames $ExcludeDirNames -IncludeInterpart:$IncludeInterpart
$activeSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
foreach ($ap in $cadTree.ActivePar) { [void]$activeSet.Add($ap) }

# --- Cargar manifiesto SHA-256 si existe ---
$oldManifest = @{}
if (Test-Path -LiteralPath $manifestFull -PathType Leaf) {
    try {
        $rawJson = Get-Content -LiteralPath $manifestFull -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($null -ne $rawJson -and $null -ne $rawJson.Items) {
            foreach ($prop in $rawJson.Items.PSObject.Properties) {
                $oldManifest[$prop.Name] = $prop.Value
            }
        }
    } catch {
        Write-Warning "No se pudo leer el manifiesto existente ($manifestFull): $($_.Exception.Message)"
    }
}

function Add-ExportJob {
    param(
        [hashtable]$Map,
        [string]$PN,
        $SelectedEntry,
        [string]$Mode,
        [string]$WarningMsg,
        [string]$OutDir,
        [string]$AnchorDir,
        [hashtable]$Manifest,
        [switch]$OnlyChangedMode
    )
    $selFull = $SelectedEntry.Full
    $selKey = $selFull.ToLowerInvariant()
    if ($Map.ContainsKey($selKey)) { return }

    $stlName = $SelectedEntry.Parsed.Stem + '.stl'
    $dstPath = Join-Path $OutDir $stlName
    $relOrigin = Get-RelativeRepoPath -FullPath $selFull -AnchorDir $AnchorDir
    $sha = (Get-FileHash -LiteralPath $selFull -Algorithm SHA256).Hash

    $needsExport = $true
    if ($OnlyChangedMode -and (Test-Path -LiteralPath $dstPath -PathType Leaf)) {
        if ($Manifest.ContainsKey($stlName)) {
            $mEntry = $Manifest[$stlName]
            if ($mEntry.SHA256 -and $mEntry.SHA256.Equals($sha, [System.StringComparison]::OrdinalIgnoreCase)) {
                $needsExport = $false
            }
        }
    }

    $Map[$selKey] = [PSCustomObject]@{
        PN          = $PN
        Pieza       = $stlName
        Modo        = $Mode
        Estado      = ''
        Aviso       = $WarningMsg
        Origen      = $relOrigin
        SourcePath  = $selFull
        ArchivoSTL  = $dstPath
        SHA256      = $sha
        NeedsExport = $needsExport
    }
}

# --- FASE 3: Construir lista de exportacion (BOM vs IgnoreBOM) ---
$jobsList = New-Object System.Collections.ArrayList
$bomWarnings = New-Object System.Collections.ArrayList
$selectedMap = @{}

if (-not $IgnoreBOM) {
    $bom = Read-BomWorkbook -BomPath $bomFull
    if (-not $bom.Tables.ContainsKey('Tabla_3D')) {
        throw "El BOM ($bomFull) no contiene la tabla requerida 'Tabla_3D' (hoja Impresion_3D)."
    }
    $tbl3d = $bom.Tables['Tabla_3D']
    if (($tbl3d.Headers -notcontains 'Part_Number') -or ($tbl3d.Headers -notcontains 'Exportar_STL')) {
        throw "Tabla_3D debe contener las columnas 'Part_Number' y 'Exportar_STL'."
    }

    foreach ($row in $tbl3d.Rows) {
        $pn = ([string]$row['Part_Number']).Trim()
        if (-not $pn) {
            [void]$bomWarnings.Add("Tabla_3D fila $($row._RowNumber): Part_Number vacio (omitida).")
            continue
        }
        $expVal = ([string]$row['Exportar_STL']).Trim().ToUpperInvariant()
        if ($expVal -notin @('SI', 'SÍ', 'NO', '')) {
            [void]$bomWarnings.Add("Tabla_3D fila $($row._RowNumber) ($pn): valor desconocido en Exportar_STL='$expVal' (use SI o NO).")
            continue
        }
        if ($expVal -notin @('SI', 'SÍ')) { continue }

        $pnKey = $pn.ToUpperInvariant()
        $cands = @()
        if ($parByPN.ContainsKey($pnKey)) {
            $cands = @($parByPN[$pnKey])
        } elseif ($tbl3d.Headers -contains 'Archivo_impresion') {
            $stemCand = ([string]$row['Archivo_impresion']).Trim().ToLowerInvariant()
            if ($stemCand -and $parByStem.ContainsKey($stemCand)) {
                $cands = @($parByStem[$stemCand])
            }
        }

        if ($cands.Count -eq 0) {
            [void]$jobsList.Add([PSCustomObject]@{
                PN          = $pn
                Pieza       = if ($row['Archivo_impresion']) { "$($row['Archivo_impresion']).stl" } else { "$pn.stl" }
                Modo        = 'No encontrado'
                Estado      = 'Error'
                Aviso       = "No se encontro .par para PN $pn"
                Origen      = ''
                SourcePath  = ''
                ArchivoSTL  = ''
                SHA256      = ''
                NeedsExport = $false
            })
            continue
        }

        $cands3d = @($cands | Where-Object { $_.Parsed.Is3DPrint })
        $candsNorm = @($cands | Where-Object { -not $_.Parsed.Is3DPrint })

        $chosen = $null
        $warnParts = New-Object System.Collections.ArrayList
        $mode = 'normal'

        if ($cands3d.Count -gt 0) {
            $chosen = $cands3d | Sort-Object { $_.File.LastWriteTime } -Descending | Select-Object -First 1
            if ($cands3d.Count -gt 1) { [void]$warnParts.Add('Multiples _3dprint; se eligio el mas reciente') }
            $anyNormActive = $false
            foreach ($cn in $candsNorm) {
                if ($activeSet.Contains($cn.Full)) { $anyNormActive = $true }
                if (($cn.File.LastWriteTime - $chosen.File.LastWriteTime).TotalSeconds -gt 2.0) {
                    [void]$warnParts.Add('_3dprint mas antiguo que normal')
                    break
                }
            }
            $mode = if ($activeSet.Contains($chosen.Full)) { '3dprint (directo)' } elseif ($anyNormActive) { '3dprint (sustituido)' } else { '3dprint' }
        } else {
            $chosen = $candsNorm | Select-Object -First 1
            $mode = 'normal'
        }

        $isAnyActive = $false
        foreach ($c in $cands) {
            if ($activeSet.Contains($c.Full)) { $isAnyActive = $true; break }
        }
        if (-not $isAnyActive) {
            [void]$warnParts.Add('No activo en SERPUGA.asm')
        }

        $warnStr = ($warnParts -join '; ')
        Add-ExportJob -Map $selectedMap -PN $pn -SelectedEntry $chosen -Mode $mode -WarningMsg $warnStr -OutDir $outputDirFull -AnchorDir $anchorBase -Manifest $oldManifest -OnlyChangedMode:$OnlyChanged
    }
} else {
    foreach ($parPath in $cadTree.ActivePar) {
        if (-not $parByFull.ContainsKey($parPath)) {
            $fi = Get-Item -LiteralPath $parPath
            $parsedTmp = Parse-PartFileName $fi.Name
            if ($parsedTmp.IsBase) { continue }
            $parEntry = [PSCustomObject]@{ File = $fi; Full = $parPath; Parsed = $parsedTmp }
        } else {
            $parEntry = $parByFull[$parPath]
        }

        $chosen = $parEntry
        $mode = 'normal'
        $warnStr = ''
        $pn = $parEntry.Parsed.PN

        if ($parEntry.Parsed.Is3DPrint) {
            $mode = '3dprint (directo)'
        } else {
            $cand3dStem = ($parEntry.Parsed.Stem + $Suffix3DPrint).ToLowerInvariant()
            $sameDirCand = Join-Path $parEntry.File.DirectoryName ($parEntry.Parsed.Stem + $Suffix3DPrint + '.par')
            $cand3d = $null
            if (Test-Path -LiteralPath $sameDirCand -PathType Leaf) {
                $fi3d = Get-Item -LiteralPath $sameDirCand
                $cand3d = [PSCustomObject]@{ File = $fi3d; Full = [System.IO.Path]::GetFullPath($fi3d.FullName); Parsed = (Parse-PartFileName $fi3d.Name) }
            } elseif ($parByStem.ContainsKey($cand3dStem)) {
                $cand3d = $parByStem[$cand3dStem] | Sort-Object { $_.File.LastWriteTime } -Descending | Select-Object -First 1
                if ($parByStem[$cand3dStem].Count -gt 1) { $warnStr = 'Multiples _3dprint; se eligio el mas reciente' }
            }

            if ($null -ne $cand3d) {
                $chosen = $cand3d
                $mode = '3dprint (sustituido)'
                if (($parEntry.File.LastWriteTime - $cand3d.File.LastWriteTime).TotalSeconds -gt 2.0) {
                    $warnStr = if ($warnStr) { "$warnStr; _3dprint mas antiguo que normal" } else { '_3dprint mas antiguo que normal' }
                }
            }
        }

        Add-ExportJob -Map $selectedMap -PN $pn -SelectedEntry $chosen -Mode $mode -WarningMsg $warnStr -OutDir $outputDirFull -AnchorDir $anchorBase -Manifest $oldManifest -OnlyChangedMode:$OnlyChanged
    }
}

foreach ($j in $selectedMap.Values) { [void]$jobsList.Add($j) }
$jobs = @($jobsList | Sort-Object PN, Pieza)
$toExport = @($jobs | Where-Object { $_.NeedsExport -and $_.Estado -ne 'Error' })

# --- FASE 4: Exportacion STL via SolidEdge.Application ---
$exportedLogs = New-Object System.Collections.ArrayList

if ($DryRun) {
    foreach ($j in $jobs) {
        if ($j.Estado -eq 'Error') { continue }
        $j.Estado = if ($j.NeedsExport) { 'Pendiente (DryRun)' } else { 'Omitida (sin cambios)' }
    }
} elseif ($toExport.Count -eq 0) {
    foreach ($j in $jobs) {
        if ($j.Estado -eq 'Error') { continue }
        $j.Estado = 'Omitida (sin cambios)'
    }
} else {
    if (-not (Test-Path -LiteralPath $outputDirFull -PathType Container)) {
        New-Item -ItemType Directory -Path $outputDirFull -Force | Out-Null
    }

    $se = $null
    try {
        $se = New-Object -ComObject SolidEdge.Application
        $se.DisplayAlerts = $false
        $se.Visible = $false
        $docs = $se.GetType().InvokeMember('Documents', 'GetProperty', $null, $se, $null)

        foreach ($j in $jobs) {
            if ($j.Estado -eq 'Error') { continue }
            if (-not $j.NeedsExport) {
                $j.Estado = 'Omitida (sin cambios)'
                continue
            }

            [string]$srcPath = $j.SourcePath
            [string]$dstPath = $j.ArchivoSTL
            $doc = $null
            try {
                if (Test-Path -LiteralPath $dstPath -PathType Leaf) {
                    Remove-Item -LiteralPath $dstPath -Force
                }
                $doc = $docs.GetType().InvokeMember('Open', 'InvokeMethod', $null, $docs, @($srcPath))
                if ($null -eq $doc) {
                    throw "SolidEdge.Documents.Open devolvio null"
                }
                $doc.SaveCopyAs($dstPath)
                $j.Estado = 'Exportada'

                $logPath = [System.IO.Path]::ChangeExtension($dstPath, '.log')
                if (-not $KeepLogs -and (Test-Path -LiteralPath $logPath -PathType Leaf)) {
                    [void]$exportedLogs.Add($logPath)
                }
            } catch {
                $j.Estado = 'Error'
                $errTxt = $_.Exception.Message
                $j.Aviso = if ($j.Aviso) { "$($j.Aviso); $errTxt" } else { $errTxt }
            } finally {
                if ($null -ne $doc) {
                    try { [void]($doc.GetType().InvokeMember('Close', 'InvokeMethod', $null, $doc, @($false))) } catch {}
                }
            }
        }
    } finally {
        if ($null -ne $se) {
            try { $se.Quit() } catch {}
            try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($se) | Out-Null } catch {}
        }
    }

    foreach ($lp in $exportedLogs) {
        if (Test-Path -LiteralPath $lp -PathType Leaf) {
            Remove-Item -LiteralPath $lp -Force -ErrorAction SilentlyContinue
        }
    }
}

# --- FASE 5: Actualizar manifiesto SHA-256 y revisar STL huerfanos ---
if (-not $DryRun -and (Test-Path -LiteralPath $outputDirFull -PathType Container)) {
    $newItems = [ordered]@{}
    foreach ($j in $jobs) {
        if ($j.Estado -in @('Exportada', 'Omitida (sin cambios)') -and (Test-Path -LiteralPath $j.ArchivoSTL -PathType Leaf)) {
            $newItems[$j.Pieza] = [ordered]@{
                PN         = $j.PN
                Origen     = $j.Origen
                SHA256     = $j.SHA256
                ExportedAt = (Get-Date).ToString('s')
            }
        }
    }
    $manifestObj = [ordered]@{
        UpdatedAt = (Get-Date).ToString('s')
        RootAsm   = (Get-RelativeRepoPath -FullPath $rootAsmFull -AnchorDir $anchorBase)
        Items     = $newItems
    }
    $manDir = Split-Path -Path $manifestFull -Parent
    if (-not (Test-Path -LiteralPath $manDir -PathType Container)) {
        New-Item -ItemType Directory -Path $manDir -Force | Out-Null
    }
    ($manifestObj | ConvertTo-Json -Depth 4) | Set-Content -LiteralPath $manifestFull -Encoding UTF8
}

$expectedStlNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
foreach ($j in $jobs) {
    if ($j.Pieza) { [void]$expectedStlNames.Add($j.Pieza) }
}
$orphanStls = @()
if (Test-Path -LiteralPath $outputDirFull -PathType Container) {
    $orphanStls = @(Get-ChildItem -LiteralPath $outputDirFull -File -Filter '*.stl' | Where-Object { -not $expectedStlNames.Contains($_.Name) } | Sort-Object Name)
}

$removedOrphans = 0
if ($CleanOld -and -not $DryRun -and $orphanStls.Count -gt 0) {
    foreach ($orf in $orphanStls) {
        Remove-Item -LiteralPath $orf.FullName -Force
        $removedOrphans++
    }
    $orphanStls = @()
}

# --- FASE 6: Resumen por consola ---
Write-Host ""
Write-Host "=== Exportacion STL $(if ($IgnoreBOM) { '(modo CAD sin BOM)' } else { 'desde BOM_Serpuga.xlsx' }) ==="
Write-Host ("Ensamblaje raiz : $rootAsmFull")
if (-not $IgnoreBOM) { Write-Host ("BOM maestro     : $bomFull") }
Write-Host ("Carpeta salida  : $outputDirFull")
Write-Host ("Inter-part      : " + $(if ($IncludeInterpart) { 'Incluido' } else { 'Omitido' }))
Write-Host ("Piezas objetivo : $($jobs.Count)")

if ($jobs.Count -gt 0) {
    $tableStr = ($jobs | Select-Object PN, Pieza, Modo, Estado, Aviso, Origen | Format-Table -AutoSize | Out-String -Width 260).TrimEnd()
    Write-Host $tableStr
}

$cntExported = @($jobs | Where-Object { $_.Estado -eq 'Exportada' }).Count
$cntSkipped  = @($jobs | Where-Object { $_.Estado -like 'Omitida*' }).Count
$cntPending  = @($jobs | Where-Object { $_.Estado -like 'Pendiente*' }).Count
$cntErrors   = @($jobs | Where-Object { $_.Estado -eq 'Error' }).Count

Write-Host ""
Write-Host ("Resumen -> Exportadas: $cntExported | Omitidas: $cntSkipped | Pendientes(DryRun): $cntPending | Errores: $cntErrors | Logs borrados: $($exportedLogs.Count) | Huerfanos borrados: $removedOrphans")

if ($bomWarnings.Count -gt 0) {
    Write-Host ""
    Write-Host "AVISOS DEL BOM ($($bomWarnings.Count)):"
    foreach ($bw in $bomWarnings) { Write-Host "  - $bw" }
}

if ($orphanStls.Count -gt 0) {
    Write-Host ""
    Write-Host "AVISO - STL huerfanos/antiguos en $outputDirFull ($($orphanStls.Count)):"
    foreach ($orf in $orphanStls) { Write-Host "  - $($orf.Name)" }
    Write-Host "  (Ejecuta con -CleanOld para eliminarlos automaticamente al exportar)"
}

if ($cadTree.BrokenLinks.Count -gt 0) {
    Write-Host ""
    Write-Host "AVISO - Enlaces rotos detectados ($($cadTree.BrokenLinks.Count)):"
    foreach ($b in $cadTree.BrokenLinks) {
        Write-Host ("  - $($b.Origen) -> $($b.Destino)")
    }
}

if ($PassThru) {
    $jobs | Select-Object PN, Pieza, Modo, Estado, Aviso, Origen, ArchivoSTL
}

if ($cntErrors -gt 0) {
    exit 1
}
