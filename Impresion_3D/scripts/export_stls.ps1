<#
.SYNOPSIS
    Exporta a STL las piezas .par activas de un ensamblaje de Solid Edge y sus subensamblajes.

.DESCRIPTION
    Recorre recursivamente un ensamblaje (.asm) mediante DesignManager.Application para
    detectar las piezas .par activas (omitiendo por defecto enlaces solo inter-part como
    piezas maestras, y excluyendo carpetas como STD, Old o Manufacturing).
    Si una pieza activa tiene version _3dprint, exporta automaticamente esa version en su
    lugar (avisando si el archivo _3dprint es mas antiguo que el normal).
    Finalmente exporta los .stl mediante SolidEdge.Application, elimina los .log que genera
    Solid Edge y muestra el listado de piezas exportadas.
#>
[CmdletBinding()]
param(
    [string]$RootAsm = '',
    [string]$OutputDir = '',
    [string]$PartsSearchDir = '',
    [string[]]$ExcludeDirNames = @('STD', 'Old', 'Manufacturing'),
    [string]$Suffix3DPrint = '_3dprint',
    [switch]$IncludeInterpart,
    [switch]$OnlyChanged,
    [switch]$DryRun,
    [switch]$KeepLogs,
    [switch]$PassThru
)

$ErrorActionPreference = 'Stop'

$impresionDir = Split-Path -Path $PSScriptRoot -Parent
$repoRoot = Split-Path -Path $impresionDir -Parent

if (-not $RootAsm) {
    $searchCur = $impresionDir
    for ($i = 0; $i -lt 3 -and $searchCur; $i++) {
        $asmCand = Join-Path $searchCur 'CAD_V5\ASM\SERPUGA.asm'
        if (Test-Path -LiteralPath $asmCand -PathType Leaf) {
            $repoRoot = $searchCur
            $RootAsm = $asmCand
            break
        }
        $searchCur = Split-Path -Path $searchCur -Parent
    }
    if (-not $RootAsm) {
        $RootAsm = Join-Path $repoRoot 'CAD_V5\ASM\SERPUGA.asm'
    }
}
if (-not $OutputDir) { $OutputDir = Join-Path $impresionDir 'STL' }

function Resolve-PartsSearchDir {
    param([string]$ExplicitDir, [string]$AsmPath)
    if ($ExplicitDir) {
        if (-not (Test-Path -LiteralPath $ExplicitDir)) {
            throw "No existe PartsSearchDir: $ExplicitDir"
        }
        return [System.IO.Path]::GetFullPath($ExplicitDir)
    }
    $cur = Split-Path -Path ([System.IO.Path]::GetFullPath($AsmPath)) -Parent
    for ($i = 0; $i -lt 4 -and $cur; $i++) {
        $candidate = Join-Path $cur 'PAR'
        if (Test-Path -LiteralPath $candidate -PathType Container) {
            return [System.IO.Path]::GetFullPath($candidate)
        }
        $cur = Split-Path -Path $cur -Parent
    }
    return Split-Path -Path ([System.IO.Path]::GetFullPath($AsmPath)) -Parent
}

function Test-IsExcludedPath {
    param(
        [string]$FullPath,
        [string]$BaseAnchor,
        [string[]]$ExcludedNames
    )
    if (-not $FullPath -or -not $ExcludedNames -or $ExcludedNames.Count -eq 0) { return $false }
    $normFull = [System.IO.Path]::GetFullPath($FullPath)
    $dirOnly = [System.IO.Path]::GetDirectoryName($normFull)
    if (-not $dirOnly) { return $false }

    $relDir = $dirOnly
    if ($BaseAnchor) {
        $normAnchor = [System.IO.Path]::GetFullPath($BaseAnchor).TrimEnd('\')
        if ($dirOnly.StartsWith($normAnchor + '\', [System.StringComparison]::OrdinalIgnoreCase)) {
            $relDir = $dirOnly.Substring($normAnchor.Length + 1)
        } elseif ($dirOnly.Equals($normAnchor, [System.StringComparison]::OrdinalIgnoreCase)) {
            return $false
        }
    }

    $segments = $relDir.Split([char[]]@('\', '/'), [System.StringSplitOptions]::RemoveEmptyEntries)
    foreach ($seg in $segments) {
        foreach ($ex in $ExcludedNames) {
            if ($seg.Equals($ex, [System.StringComparison]::OrdinalIgnoreCase)) {
                return $true
            }
        }
    }
    return $false
}

if (-not (Test-Path -LiteralPath $RootAsm -PathType Leaf)) {
    throw "No se encuentra el ensamblaje raiz: $RootAsm"
}

$rootAsmFull = [System.IO.Path]::GetFullPath($RootAsm)
$partsSearchFull = Resolve-PartsSearchDir -ExplicitDir $PartsSearchDir -AsmPath $rootAsmFull
$outputDirFull = [System.IO.Path]::GetFullPath($OutputDir)

# Ancla comun para filtrar ExcludeDirNames sin falsos positivos en carpetas superiores al proyecto
$anchorBase = if ($rootAsmFull.StartsWith($repoRoot + '\', [System.StringComparison]::OrdinalIgnoreCase)) {
    $repoRoot
} else {
    Split-Path -Path $partsSearchFull -Parent
}

# --- FASE 1: Descubrimiento de .par activos via DesignManager.Application ---
$activeParPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$brokenLinks = New-Object System.Collections.ArrayList
$visitedDocs = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$queue = New-Object 'System.Collections.Generic.Queue[string]'

[void]$visitedDocs.Add($rootAsmFull)
$queue.Enqueue($rootAsmFull)

$linkTypeArg = if ($IncludeInterpart) { 0 } else { 1 } # 0=seLinkTypeAll, 1=seLinkTypeNormal

$dm = $null
try {
    $dm = New-Object -ComObject DesignManager.Application
    $dm.DisplayAlerts = 0
    $dm.Visible = 0

    while ($queue.Count -gt 0) {
        [string]$curPath = $queue.Dequeue()
        $doc = $null
        try {
            $doc = $dm.Open($curPath)
            if ($null -eq $doc) {
                throw "DesignManager.Open devolvio null"
            }
            $dt = $doc.GetType()
            # Asignacion directa (sin helper) para evitar que PowerShell desenrolle la coleccion COM
            $links = $dt.InvokeMember('LinkedDocuments', 'GetProperty', $null, $doc, @($linkTypeArg))
            if ($null -ne $links) {
                $lt = $links.GetType()
                $cnt = [int]($lt.InvokeMember('Count', 'GetProperty', $null, $links, $null))
                for ($i = 1; $i -le $cnt; $i++) {
                    $item = $lt.InvokeMember('Item', 'GetProperty', $null, $links, @($i))
                    $it = $item.GetType()
                    $fn = $null
                    $ap = $null
                    try { $fn = $it.InvokeMember('FullName', 'GetProperty', $null, $item, $null) } catch {}
                    try { $ap = $it.InvokeMember('AbsolutePath', 'GetProperty', $null, $item, $null) } catch {}

                    if (-not $fn -or -not (Test-Path -LiteralPath $fn)) {
                        $targetDisplay = if ($fn) { $fn } else { $ap }
                        [void]$brokenLinks.Add([PSCustomObject]@{
                            Origen  = $curPath
                            Destino = $targetDisplay
                        })
                        continue
                    }

                    $normTarget = [System.IO.Path]::GetFullPath([string]$fn)
                    if (Test-IsExcludedPath -FullPath $normTarget -BaseAnchor $anchorBase -ExcludedNames $ExcludeDirNames) {
                        continue
                    }

                    $ext = [System.IO.Path]::GetExtension($normTarget).ToLowerInvariant()
                    if ($ext -eq '.par') {
                        [void]$activeParPaths.Add($normTarget)
                        if ($IncludeInterpart -and (-not $visitedDocs.Contains($normTarget))) {
                            [void]$visitedDocs.Add($normTarget)
                            $queue.Enqueue($normTarget)
                        }
                    } elseif ($ext -eq '.asm') {
                        if (-not $visitedDocs.Contains($normTarget)) {
                            [void]$visitedDocs.Add($normTarget)
                            $queue.Enqueue($normTarget)
                        }
                    } elseif ($IncludeInterpart -and (@('.psm', '.pwd') -contains $ext)) {
                        if (-not $visitedDocs.Contains($normTarget)) {
                            [void]$visitedDocs.Add($normTarget)
                            $queue.Enqueue($normTarget)
                        }
                    }
                }
            }
        } finally {
            if ($null -ne $doc) {
                try { [void]($doc.GetType().InvokeMember('Close', 'InvokeMethod', $null, $doc, $null)) } catch {}
            }
        }
    }
} finally {
    if ($null -ne $dm) {
        try { $dm.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($dm) | Out-Null } catch {}
    }
}

# --- FASE 2: Resolucion automatica de versiones _3dprint ---
$parIndex = @{}
if (Test-Path -LiteralPath $partsSearchFull -PathType Container) {
    Get-ChildItem -LiteralPath $partsSearchFull -Recurse -File -Filter '*.par' | ForEach-Object {
        if (-not (Test-IsExcludedPath -FullPath $_.FullName -BaseAnchor $anchorBase -ExcludedNames $ExcludeDirNames)) {
            $k = $_.Name.ToLowerInvariant()
            if (-not $parIndex.ContainsKey($k)) {
                $parIndex[$k] = New-Object System.Collections.ArrayList
            }
            [void]$parIndex[$k].Add($_)
        }
    }
}

$selectedMap = @{} # SelectedFullPath (lower) -> job object
foreach ($parPath in $activeParPaths) {
    $parFile = Get-Item -LiteralPath $parPath
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($parFile.Name)

    $selectedFile = $parFile
    $mode = 'normal'
    $warning = ''

    if ($stem.EndsWith($Suffix3DPrint, [System.StringComparison]::OrdinalIgnoreCase)) {
        $mode = '3dprint (directo)'
    } else {
        $target3dName = $stem + $Suffix3DPrint + '.par'
        $sameDirCandidate = Join-Path $parFile.DirectoryName $target3dName
        $cand3d = $null

        if (Test-Path -LiteralPath $sameDirCandidate -PathType Leaf) {
            $cand3d = Get-Item -LiteralPath $sameDirCandidate
        } else {
            $key = $target3dName.ToLowerInvariant()
            if ($parIndex.ContainsKey($key) -and $parIndex[$key].Count -gt 0) {
                $cand3d = $parIndex[$key] | Sort-Object LastWriteTime -Descending | Select-Object -First 1
                if ($parIndex[$key].Count -gt 1) {
                    $warning = 'Multiples _3dprint; se eligio la mas reciente'
                }
            }
        }

        if ($null -ne $cand3d) {
            $selectedFile = $cand3d
            $mode = '3dprint (sustituido)'
            if (($parFile.LastWriteTime - $cand3d.LastWriteTime).TotalSeconds -gt 2.0) {
                $staleMsg = '_3dprint mas antiguo que normal'
                $warning = if ($warning) { "$warning; $staleMsg" } else { $staleMsg }
            }
        }
    }

    $selFull = [System.IO.Path]::GetFullPath($selectedFile.FullName)
    $selKey = $selFull.ToLowerInvariant()
    if (-not $selectedMap.ContainsKey($selKey)) {
        $selectedBase = [System.IO.Path]::GetFileNameWithoutExtension($selFull)
        $dstPath = Join-Path $outputDirFull ($selectedBase + '.stl')
        $relOrigin = if ($selFull.StartsWith($anchorBase + '\', [System.StringComparison]::OrdinalIgnoreCase)) {
            $selFull.Substring($anchorBase.Length + 1)
        } else {
            $selFull
        }

        $needsExport = $true
        if ($OnlyChanged -and (Test-Path -LiteralPath $dstPath -PathType Leaf)) {
            $stlItem = Get-Item -LiteralPath $dstPath
            if ($stlItem.LastWriteTime -ge $selectedFile.LastWriteTime) {
                $needsExport = $false
            }
        }

        $selectedMap[$selKey] = [PSCustomObject]@{
            Pieza       = $selectedBase + '.stl'
            Modo        = $mode
            Estado      = ''
            Aviso       = $warning
            Origen      = $relOrigin
            SourcePath  = $selFull
            ArchivoSTL  = $dstPath
            NeedsExport = $needsExport
        }
    }
}

$jobs = @($selectedMap.Values | Sort-Object Pieza)
$toExport = @($jobs | Where-Object { $_.NeedsExport })

# --- FASE 3: Exportacion STL via SolidEdge.Application ---
$exportedLogs = New-Object System.Collections.ArrayList

if ($DryRun) {
    foreach ($j in $jobs) {
        $j.Estado = if ($j.NeedsExport) { 'Pendiente (DryRun)' } else { 'Omitida (sin cambios)' }
    }
} elseif ($toExport.Count -eq 0) {
    foreach ($j in $jobs) {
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

# --- FASE 4: Resumen y listado de piezas ---
Write-Host ""
Write-Host "=== Exportacion STL desde ensamblaje ==="
Write-Host ("Ensamblaje raiz : $rootAsmFull")
Write-Host ("Carpeta salida  : $outputDirFull")
Write-Host ("Inter-part      : " + $(if ($IncludeInterpart) { 'Incluido' } else { 'Omitido' }))
Write-Host ("Piezas activas  : $($jobs.Count)")

if ($jobs.Count -gt 0) {
    $tableStr = ($jobs | Select-Object Pieza, Modo, Estado, Aviso, Origen | Format-Table -AutoSize | Out-String -Width 240).TrimEnd()
    Write-Host $tableStr
}

$cntExported = @($jobs | Where-Object { $_.Estado -eq 'Exportada' }).Count
$cntSkipped = @($jobs | Where-Object { $_.Estado -like 'Omitida*' }).Count
$cntPending = @($jobs | Where-Object { $_.Estado -like 'Pendiente*' }).Count
$cntErrors = @($jobs | Where-Object { $_.Estado -eq 'Error' }).Count

Write-Host ""
Write-Host ("Resumen -> Exportadas: $cntExported | Omitidas: $cntSkipped | Pendientes(DryRun): $cntPending | Errores: $cntErrors | Logs borrados: $($exportedLogs.Count)")

if ($brokenLinks.Count -gt 0) {
    Write-Host ""
    Write-Host "AVISO - Enlaces rotos detectados ($($brokenLinks.Count)):"
    foreach ($b in $brokenLinks) {
        Write-Host ("  - $($b.Origen) -> $($b.Destino)")
    }
}

if ($PassThru) {
    $jobs | Select-Object Pieza, Modo, Estado, Aviso, Origen, ArchivoSTL
}

if ($cntErrors -gt 0) {
    exit 1
}
