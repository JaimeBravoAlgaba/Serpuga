# Shared helpers for Serpuga BOM and STL scripts (PowerShell 5.1)

function Get-SerpugaPaths {
    param([string]$ScriptDir)
    $repoRoot = Split-Path -Path $ScriptDir -Parent
    return [PSCustomObject]@{
        RepoRoot     = $repoRoot
        CadRoot      = Join-Path $repoRoot '01_CAD_V5'
        DefaultAsm   = Join-Path $repoRoot '01_CAD_V5\ASM\SERPUGA.asm'
        DefaultPar   = Join-Path $repoRoot '01_CAD_V5\PAR'
        DefaultBom   = Join-Path $repoRoot 'BOM_Serpuga.xlsx'
        DefaultStl   = Join-Path $repoRoot '04_Impresion_3D\STL'
        DefaultManif = Join-Path $repoRoot '04_Impresion_3D\STL\stl_manifest.json'
    }
}

function Get-RelativeRepoPath {
    param([string]$FullPath, [string]$AnchorDir)
    if (-not $FullPath) { return '' }
    $normFull = [System.IO.Path]::GetFullPath($FullPath)
    if ($AnchorDir) {
        $normAnchor = [System.IO.Path]::GetFullPath($AnchorDir).TrimEnd('\')
        if ($normFull.StartsWith($normAnchor + '\', [System.StringComparison]::OrdinalIgnoreCase)) {
            return $normFull.Substring($normAnchor.Length + 1)
        }
    }
    return $normFull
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

function Parse-PartFileName {
    param([string]$FileNameOrStem)
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($FileNameOrStem)
    if ($stem -match '^BASE_(.+)$') {
        return [PSCustomObject]@{
            Stem        = $stem
            ValidName   = $true
            IsBase      = $true
            PN          = ''
            BasePN      = ''
            Category    = 'BASE'
            SubLetter   = ''
            Description = $Matches[1]
            Is3DPrint   = $false
        }
    }
    if ($stem -cmatch '^([A-Z]{3})-(\d{3})(?:-([A-Z]))?_(.+)$') {
        $cat = $Matches[1]
        $num = $Matches[2]
        $sub = if ($Matches[3]) { $Matches[3] } else { '' }
        $desc = $Matches[4]
        $pn = if ($sub) { "$cat-$num-$sub" } else { "$cat-$num" }
        return [PSCustomObject]@{
            Stem        = $stem
            ValidName   = $true
            IsBase      = $false
            PN          = $pn
            BasePN      = "$cat-$num"
            Category    = $cat
            SubLetter   = $sub
            Description = $desc
            Is3DPrint   = $desc.EndsWith('_3dprint', [System.StringComparison]::OrdinalIgnoreCase)
        }
    }
    return [PSCustomObject]@{
        Stem        = $stem
        ValidName   = $false
        IsBase      = $false
        PN          = ''
        BasePN      = ''
        Category    = ''
        SubLetter   = ''
        Description = $stem
        Is3DPrint   = $stem.EndsWith('_3dprint', [System.StringComparison]::OrdinalIgnoreCase)
    }
}

function Convert-ColLettersToIndex {
    param([string]$Letters)
    $idx = 0
    foreach ($ch in $Letters.ToUpperInvariant().ToCharArray()) {
        $idx = ($idx * 26) + ([int]$ch - [int][char]'A' + 1)
    }
    return $idx
}

function Parse-CellRef {
    param([string]$CellRef)
    if ($CellRef -match '^([A-Za-z]+)(\d+)$') {
        return [PSCustomObject]@{
            Col = Convert-ColLettersToIndex $Matches[1]
            Row = [int]$Matches[2]
        }
    }
    return $null
}

function Read-XmlFromZipEntry {
    param($Entry)
    $sr = New-Object System.IO.StreamReader($Entry.Open(), [System.Text.Encoding]::UTF8)
    try {
        [xml]$xml = $sr.ReadToEnd()
        return $xml
    } finally {
        $sr.Close()
    }
}

function Read-BomWorkbook {
    param([string]$BomPath)
    if (-not (Test-Path -LiteralPath $BomPath -PathType Leaf)) {
        throw "No se encuentra el archivo BOM: $BomPath"
    }

    Add-Type -AssemblyName System.IO.Compression | Out-Null

    $fs = New-Object System.IO.FileStream($BomPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $zip = $null
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read, $false)

        # 1. Shared strings
        $sharedStrings = New-Object System.Collections.ArrayList
        $ssEntry = $zip.GetEntry('xl/sharedStrings.xml')
        if ($null -ne $ssEntry) {
            $ssXml = Read-XmlFromZipEntry $ssEntry
            foreach ($si in $ssXml.sst.si) {
                if ($null -ne $si.t) {
                    $txt = if ($si.t -is [string]) { $si.t } else { [string]$si.t.'#text' }
                    [void]$sharedStrings.Add($txt)
                } elseif ($null -ne $si.r) {
                    $joined = ($si.r | ForEach-Object {
                        if ($_.t -is [string]) { $_.t } else { [string]$_.t.'#text' }
                    }) -join ''
                    [void]$sharedStrings.Add($joined)
                } else {
                    [void]$sharedStrings.Add('')
                }
            }
        }

        # 2. Workbook sheets and rels
        $wbXml = Read-XmlFromZipEntry ($zip.GetEntry('xl/workbook.xml'))
        $wbRelsXml = Read-XmlFromZipEntry ($zip.GetEntry('xl/_rels/workbook.xml.rels'))
        $wbRelMap = @{}
        foreach ($rel in $wbRelsXml.Relationships.Relationship) {
            $target = ([string]$rel.Target).TrimStart('/')
            if (-not $target.StartsWith('xl/', [System.StringComparison]::OrdinalIgnoreCase)) {
                $target = 'xl/' + $target
            }
            $wbRelMap[[string]$rel.Id] = $target
        }

        $sheets = New-Object System.Collections.ArrayList
        $tables = @{}
        $errors = New-Object System.Collections.ArrayList

        foreach ($shMeta in $wbXml.workbook.sheets.sheet) {
            $shName = [string]$shMeta.name
            $rid = $shMeta.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $shEntryPath = $wbRelMap[$rid]
            [void]$sheets.Add($shName)

            $shEntry = $zip.GetEntry($shEntryPath)
            if ($null -eq $shEntry) { continue }
            $shXml = Read-XmlFromZipEntry $shEntry

            # Build sparse cell grid: "row,col" -> value
            $grid = @{}
            foreach ($rowNode in $shXml.worksheet.sheetData.row) {
                foreach ($cNode in $rowNode.c) {
                    $pos = Parse-CellRef ([string]$cNode.r)
                    if ($null -eq $pos) { continue }
                    $tAttr = [string]$cNode.t
                    $rawV = [string]$cNode.v
                    $val = ''
                    if ($tAttr -eq 's') {
                        if ($rawV -ne '') { $val = $sharedStrings[[int]$rawV] }
                    } elseif ($tAttr -eq 'inlineStr') {
                        if ($cNode.is -and $cNode.is.t) {
                            $val = if ($cNode.is.t -is [string]) { $cNode.is.t } else { [string]$cNode.is.t.'#text' }
                        }
                    } elseif ($tAttr -eq 'b') {
                        $val = if ($rawV -eq '1') { 'TRUE' } else { 'FALSE' }
                    } elseif ($tAttr -eq 'e') {
                        $val = $rawV
                        [void]$errors.Add("${shName}!$($cNode.r): $rawV")
                    } else {
                        $val = $rawV
                    }
                    $grid["$($pos.Row),$($pos.Col)"] = $val
                }
            }

            # Inspect worksheet rels for Excel Tables
            $shFile = [System.IO.Path]::GetFileName($shEntryPath)
            $shDir = ([System.IO.Path]::GetDirectoryName($shEntryPath)).Replace('\', '/')
            $shRelsPath = "$shDir/_rels/$shFile.rels"
            $shRelsEntry = $zip.GetEntry($shRelsPath)
            if ($null -ne $shRelsEntry) {
                $shRelsXml = Read-XmlFromZipEntry $shRelsEntry
                foreach ($sRel in $shRelsXml.Relationships.Relationship) {
                    if ([string]$sRel.Type -like '*/table') {
                        $tRelTarget = [string]$sRel.Target
                        # Normalize ../tables/table1.xml relative to xl/worksheets
                        if ($tRelTarget.StartsWith('../')) {
                            $tEntryPath = 'xl/' + $tRelTarget.Substring(3)
                        } elseif ($tRelTarget.StartsWith('/')) {
                            $tEntryPath = $tRelTarget.TrimStart('/')
                        } else {
                            $tEntryPath = "$shDir/$tRelTarget"
                        }
                        $tEntry = $zip.GetEntry($tEntryPath)
                        if ($null -eq $tEntry) { continue }
                        $tXml = Read-XmlFromZipEntry $tEntry
                        $tName = [string]$tXml.table.name
                        $tRef = [string]$tXml.table.ref
                        if ($tRef -match '^([A-Za-z]+\d+):([A-Za-z]+\d+)$') {
                            $p1 = Parse-CellRef $Matches[1]
                            $p2 = Parse-CellRef $Matches[2]
                            $headers = New-Object System.Collections.ArrayList
                            for ($col = $p1.Col; $col -le $p2.Col; $col++) {
                                $hKey = "$($p1.Row),$col"
                                $hName = if ($grid.ContainsKey($hKey)) { ([string]$grid[$hKey]).Trim() } else { "Col$col" }
                                [void]$headers.Add($hName)
                            }
                            $rows = New-Object System.Collections.ArrayList
                            for ($rw = ($p1.Row + 1); $rw -le $p2.Row; $rw++) {
                                $rowObj = [ordered]@{ _RowNumber = $rw }
                                for ($col = $p1.Col; $col -le $p2.Col; $col++) {
                                    $hName = $headers[$col - $p1.Col]
                                    $cKey = "$rw,$col"
                                    $rowObj[$hName] = if ($grid.ContainsKey($cKey)) { [string]$grid[$cKey] } else { '' }
                                }
                                [void]$rows.Add($rowObj)
                            }
                            $tables[$tName] = [PSCustomObject]@{
                                Name      = $tName
                                SheetName = $shName
                                Ref       = $tRef
                                Headers   = @($headers)
                                Rows      = @($rows)
                            }
                        }
                    }
                }
            }
        }

        return [PSCustomObject]@{
            Sheets = @($sheets)
            Tables = $tables
            Errors = @($errors)
        }
    } finally {
        if ($null -ne $zip) { $zip.Dispose() }
        if ($null -ne $fs) { $fs.Dispose() }
    }
}

function Get-ActiveCadTree {
    param(
        [string]$RootAsmFull,
        [string]$AnchorBase,
        [string]$CadRootFull,
        [string[]]$ExcludeDirNames = @('STD', 'Old', 'Manufacturing'),
        [switch]$IncludeInterpart,
        [switch]$CollectSTD
    )
    if (-not (Test-Path -LiteralPath $RootAsmFull -PathType Leaf)) {
        throw "No se encuentra el ensamblaje raiz: $RootAsmFull"
    }

    $activePar = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $activePsm = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $activeStd = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $brokenLinks = New-Object System.Collections.ArrayList
    $externalLinks = New-Object System.Collections.ArrayList
    $visitedDocs = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $queue = New-Object 'System.Collections.Generic.Queue[string]'

    $stdAnchor = if ($CadRootFull) { (Join-Path $CadRootFull 'STD').TrimEnd('\') + '\' } else { '' }
    $cadAnchor = if ($CadRootFull) { $CadRootFull.TrimEnd('\') + '\' } else { '' }

    [void]$visitedDocs.Add($RootAsmFull)
    $queue.Enqueue($RootAsmFull)
    $linkTypeArg = if ($IncludeInterpart) { 0 } else { 1 }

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
                                Origen  = Get-RelativeRepoPath -FullPath $curPath -AnchorDir $AnchorBase
                                Destino = $targetDisplay
                            })
                            continue
                        }

                        $normTarget = [System.IO.Path]::GetFullPath([string]$fn)
                        if ($cadAnchor -and (-not $normTarget.StartsWith($cadAnchor, [System.StringComparison]::OrdinalIgnoreCase))) {
                            [void]$externalLinks.Add([PSCustomObject]@{
                                Origen  = Get-RelativeRepoPath -FullPath $curPath -AnchorDir $AnchorBase
                                Destino = $normTarget
                            })
                        }

                        if ($CollectSTD -and $stdAnchor -and $normTarget.StartsWith($stdAnchor, [System.StringComparison]::OrdinalIgnoreCase)) {
                            [void]$activeStd.Add($normTarget)
                            continue
                        }

                        if (Test-IsExcludedPath -FullPath $normTarget -BaseAnchor $AnchorBase -ExcludedNames $ExcludeDirNames) {
                            continue
                        }

                        $ext = [System.IO.Path]::GetExtension($normTarget).ToLowerInvariant()
                        if ($ext -eq '.par') {
                            [void]$activePar.Add($normTarget)
                            if ($IncludeInterpart -and (-not $visitedDocs.Contains($normTarget))) {
                                [void]$visitedDocs.Add($normTarget)
                                $queue.Enqueue($normTarget)
                            }
                        } elseif ($ext -eq '.psm') {
                            [void]$activePsm.Add($normTarget)
                            if ($IncludeInterpart -and (-not $visitedDocs.Contains($normTarget))) {
                                [void]$visitedDocs.Add($normTarget)
                                $queue.Enqueue($normTarget)
                            }
                        } elseif ($ext -eq '.asm') {
                            if (-not $visitedDocs.Contains($normTarget)) {
                                [void]$visitedDocs.Add($normTarget)
                                $queue.Enqueue($normTarget)
                            }
                        } elseif ($IncludeInterpart -and ($ext -eq '.pwd')) {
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

    return [PSCustomObject]@{
        ActivePar     = @($activePar | Sort-Object)
        ActivePsm     = @($activePsm | Sort-Object)
        ActiveStd     = @($activeStd | Sort-Object)
        BrokenLinks   = @($brokenLinks)
        ExternalLinks = @($externalLinks)
        VisitedCount  = $visitedDocs.Count
    }
}

function Get-SolidEdgeDocNumberMap {
    param([string[]]$FilePaths)
    $map = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)
    if (-not $FilePaths -or $FilePaths.Count -eq 0) { return $map }

    $ps = $null
    try {
        $ps = New-Object -ComObject SolidEdge.FileProperties
        foreach ($fp in $FilePaths) {
            if (-not (Test-Path -LiteralPath $fp -PathType Leaf)) { continue }
            $docNum = ''
            $ps.Open([string]$fp, $true)
            try {
                for ($i = 0; $i -lt $ps.Count; $i++) {
                    $set = $ps.Item($i)
                    if ($set.Name -eq 'ProjectInformation') {
                        for ($j = 0; $j -lt $set.Count; $j++) {
                            $prop = $set.Item($j)
                            if ($prop.Name -eq 'Document Number') {
                                $docNum = ([string]$prop.Value).Trim()
                                break
                            }
                        }
                        break
                    }
                }
            } finally {
                try { $ps.Close() } catch {}
            }
            $map[$fp] = $docNum
        }
    } finally {
        if ($null -ne $ps) {
            try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ps) | Out-Null } catch {}
        }
    }
    return $map
}
