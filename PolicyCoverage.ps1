<#
.SYNOPSIS
  Creates an Excel policy-coverage report from a ZIP containing Symantec EdgeSWG policy coverage text files.

.DESCRIPTION
  Parses every file extracted from the ZIP and creates one XLSX workbook per extracted policy file, each with:
    1. Summary - metrics for that policy file
    2. Zero-Hit Conditions - zero-hit 'define condition' names by source file
    3. Zero-Hit URL Domains - zero-hit 'define url.domain condition' names by source file
    4. Zero-Hit ALLOW Layers - unique layer names per source file containing zero-hit ALLOW statements
    5. Zero-Hit DENY Layers - unique layer names per source file containing zero-hit DENY statements

  A definition block is zero-hit only when every numeric far-left coverage counter from
  the define line through its matching end line is zero. Blank and repeated coverage
  display prefixes before define/end are normalized before block matching.

  ALLOW and DENY are counted only when they are the exact first policy token after the
  far-left counter. For example, ALLOW.request is not counted as ALLOW.

.REQUIREMENTS
  Windows PowerShell 5.1 or PowerShell 7 on Windows, plus Microsoft Excel desktop.

.EXAMPLE
  .\New-EdgeSWGPolicyCoverageWorkbooks.ps1 -zip coverage.zip
  Uses coverage.zip from the script directory.

.EXAMPLE
  .\New-EdgeSWGPolicyCoverageWorkbooks.ps1
  Automatically uses the only ZIP file in the script directory.

.EXAMPLE
  .\New-EdgeSWGPolicyCoverageWorkbooks.ps1 -ZipPath .\coverage.zip

.EXAMPLE
  .\New-EdgeSWGPolicyCoverageWorkbooks.ps1 -ZipPath C:\Reports\coverage.zip -OutputDirectory C:\Reports\EdgeSWG-Workbooks
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false, Position = 0)]
    [Alias('zip')]
    [string]$ZipPath,

    [Parameter(Mandatory = $false)]
    [string]$OutputDirectory
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-UniquePreserveOrder {
    param([System.Collections.IEnumerable]$Values)
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $result = [System.Collections.Generic.List[string]]::new()
    foreach ($value in $Values) {
        if (-not [string]::IsNullOrWhiteSpace([string]$value) -and $seen.Add([string]$value)) {
            $result.Add([string]$value)
        }
    }
    return $result
}

function Get-EdgeSWGCoverageData {
    param([Parameter(Mandatory = $true)][string]$Path)

    $lines = [System.IO.File]::ReadAllLines($Path)
    $definitionBlocks = @{
        Condition = [System.Collections.Generic.List[object]]::new()
        UrlDomain = [System.Collections.Generic.List[object]]::new()
    }
    $currentDefinition = $null
    $currentLayer = $null
    $zeroAllowLayers = [System.Collections.Generic.List[string]]::new()
    $zeroDenyLayers = [System.Collections.Generic.List[string]]::new()
    [int]$allowTotal = 0
    [int]$allowZero = 0
    [int]$denyTotal = 0
    [int]$denyZero = 0
    $parseWarnings = [System.Collections.Generic.List[string]]::new()

    for ($index = 0; $index -lt $lines.Count; $index++) {
        $line = $lines[$index]
        $lineNumber = $index + 1

        # Match the canonical policy-layer identifier even when the line has a coverage prefix
        # and/or a trailing [local:n] field.
        if ($line -match '<(?<Type>[^>]+)>\s*\[layer\s+(?<Number>\d+)\]') {
            $currentLayer = '<{0}> [layer {1}]' -f $Matches.Type, $Matches.Number
        }

        # Coverage exports can prefix policy text in more than one way, for example:
        #   "        0: ALLOW ..."
        #   "         : end"
        #   "         :         : define condition ..."
        # Capture a numeric far-left counter when present, but independently remove all
        # leading coverage-display columns before testing define/end policy syntax.
        $hasCoverageCount = $line -match '^\s*(?<Count>\d+)\s*:'
        $coverageCount = if ($hasCoverageCount) { [int64]$Matches.Count } else { $null }
        $payload = [regex]::Replace($line, '^\s*(?:(?:\d+)?\s*:\s*)+', '').Trim()

        # A URL-domain definition must be tested before the more general condition expression.
        $definitionType = $null
        $definitionMatch = $null
        $urlMatch = [regex]::Match($payload, '\bdefine\s+url\.domain\s+condition\b', 'IgnoreCase')
        if ($urlMatch.Success) {
            $definitionType = 'UrlDomain'
            $definitionMatch = $urlMatch
        }
        else {
            $conditionMatch = [regex]::Match($payload, '\bdefine\s+condition\b', 'IgnoreCase')
            if ($conditionMatch.Success) {
                $definitionType = 'Condition'
                $definitionMatch = $conditionMatch
            }
        }

        # If a new definition starts before the previous one has a recognizable end,
        # exclude the malformed/incomplete prior block instead of aborting the entire ZIP.
        # This handles coverage exports that are truncated or omit an end marker.
        if ($null -ne $currentDefinition -and $null -ne $definitionType) {
            $parseWarnings.Add("Skipped unclosed $($currentDefinition.Type) definition beginning at line $($currentDefinition.StartLine); a new definition begins at line $lineNumber.")
            $currentDefinition = $null
        }

        if ($null -eq $currentDefinition -and $null -ne $definitionType) {
            $currentDefinition = [ordered]@{
                Type = $definitionType
                Name = $payload.Substring($definitionMatch.Index).Trim()
                StartLine = $lineNumber
                Counts = [System.Collections.Generic.List[int64]]::new()
            }
            if ($hasCoverageCount) { $currentDefinition.Counts.Add($coverageCount) }
            continue
        }

        if ($null -ne $currentDefinition) {
            if ($hasCoverageCount) { $currentDefinition.Counts.Add($coverageCount) }

            # Accept a normal end plus common trailing comment forms found in exported policy text.
            if ($payload -match '^end(?:\s*(?:;.*|#.*)?)?$') {
                if ($currentDefinition.Counts.Count -eq 0) {
                    $parseWarnings.Add("Skipped $($currentDefinition.Type) definition beginning at line $($currentDefinition.StartLine) because it contains no numeric coverage counters.")
                }
                else {
                    $allZero = $true
                    foreach ($count in $currentDefinition.Counts) {
                        if ($count -ne 0) { $allZero = $false; break }
                    }
                    $definitionBlocks[$currentDefinition.Type].Add([pscustomobject]@{
                        Name = $currentDefinition.Name
                        AllZero = $allZero
                        StartLine = $currentDefinition.StartLine
                        EndLine = $lineNumber
                    })
                }
                $currentDefinition = $null
            }
            continue
        }

        if ($hasCoverageCount) {
            # Exact token matching intentionally excludes ALLOW.request and DENY.request.
            if ($payload -match '^(?<Action>ALLOW|DENY)(?:\s|$)') {
                $action = $Matches.Action.ToUpperInvariant()
                if ($action -eq 'ALLOW') {
                    $allowTotal++
                    if ($coverageCount -eq 0) {
                        $allowZero++
                        if ($null -eq $currentLayer) { throw "Zero-hit ALLOW at line $lineNumber in '$Path' has no preceding layer header." }
                        $zeroAllowLayers.Add($currentLayer)
                    }
                }
                else {
                    $denyTotal++
                    if ($coverageCount -eq 0) {
                        $denyZero++
                        if ($null -eq $currentLayer) { throw "Zero-hit DENY at line $lineNumber in '$Path' has no preceding layer header." }
                        $zeroDenyLayers.Add($currentLayer)
                    }
                }
            }
        }
    }

    if ($null -ne $currentDefinition) {
        $parseWarnings.Add("Skipped unclosed $($currentDefinition.Type) definition beginning at line $($currentDefinition.StartLine) at end of file.")
        $currentDefinition = $null
    }

    $conditionZeroNames = @($definitionBlocks.Condition | Where-Object AllZero | ForEach-Object Name)
    $urlDomainZeroNames = @($definitionBlocks.UrlDomain | Where-Object AllZero | ForEach-Object Name)

    [pscustomobject]@{
        SourceFile = [System.IO.Path]::GetFileName($Path)
        FullPath = $Path
        ConditionTotal = $definitionBlocks.Condition.Count
        ConditionZero = $conditionZeroNames.Count
        ConditionZeroNames = $conditionZeroNames
        UrlDomainTotal = $definitionBlocks.UrlDomain.Count
        UrlDomainZero = $urlDomainZeroNames.Count
        UrlDomainZeroNames = $urlDomainZeroNames
        AllowTotal = $allowTotal
        AllowZero = $allowZero
        AllowZeroLayers = @(Get-UniquePreserveOrder $zeroAllowLayers)
        DenyTotal = $denyTotal
        DenyZero = $denyZero
        DenyZeroLayers = @(Get-UniquePreserveOrder $zeroDenyLayers)
        ParseWarnings = @($parseWarnings)
    }
}

function Set-HeaderStyle {
    param($Range)
    $Range.Font.Bold = $true
    $Range.Font.Color = 0xFFFFFF
    $Range.Interior.Color = 0x5D3617 # BGR representation of RGB 17,54,93
    $Range.HorizontalAlignment = -4108
}

function Add-ExcelTable {
    param($Worksheet, [int]$LastRow, [int]$LastColumn, [string]$Name)
    if ($LastRow -lt 2) { return }
    $range = $Worksheet.Range($Worksheet.Cells.Item(1,1), $Worksheet.Cells.Item($LastRow,$LastColumn))
    $table = $Worksheet.ListObjects.Add(1, $range, $null, 1)
    $table.Name = $Name
    $table.TableStyle = 'TableStyleMedium2'
}

$resolvedZip = (Resolve-Path -LiteralPath $ZipPath).Path
if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory = $PSScriptRoot
}
$OutputDirectory = [System.IO.Path]::GetFullPath($OutputDirectory)

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('EdgeSWGCoverage_' + [guid]::NewGuid().ToString('N'))
$excel = $null
$workbook = $null
$summary = $null
$sheet = $null
try {
    New-Item -ItemType Directory -Path $tempRoot | Out-Null
    Expand-Archive -LiteralPath $resolvedZip -DestinationPath $tempRoot -Force

    $inputFiles = @(Get-ChildItem -LiteralPath $tempRoot -File -Recurse | Where-Object {
        $_.Extension -match '^\.(txt|log|pol|cfg)$'
    } | Sort-Object FullName)
    if ($inputFiles.Count -eq 0) {
        throw 'The ZIP contains no .txt, .log, .pol, or .cfg files.'
    }

    # Two files in different ZIP folders can have the same base name. Since both would map
    # to the same XLSX name, stop instead of silently overwriting a report.
    $duplicateBaseNames = @($inputFiles | Group-Object { [System.IO.Path]::GetFileNameWithoutExtension($_.Name) } | Where-Object Count -gt 1)
    if ($duplicateBaseNames.Count -gt 0) {
        $names = ($duplicateBaseNames | ForEach-Object Name) -join ', '
        throw "The ZIP contains duplicate input base names: $names. Each input must have a unique base name so its XLSX output is not overwritten."
    }

    if (-not (Test-Path -LiteralPath $OutputDirectory)) {
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    }

    try { $excel = New-Object -ComObject Excel.Application }
    catch { throw 'Microsoft Excel desktop is required because the script uses Excel COM automation to create the workbooks and pie charts.' }
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $createdFiles = [System.Collections.Generic.List[string]]::new()
    foreach ($file in $inputFiles) {
        $result = Get-EdgeSWGCoverageData -Path $file.FullName
        $outputName = [System.IO.Path]::GetFileNameWithoutExtension($file.Name) + '.xlsx'
        $outputPath = Join-Path $OutputDirectory $outputName

        $workbook = $excel.Workbooks.Add()
        while ($workbook.Worksheets.Count -lt 6) { $null = $workbook.Worksheets.Add() }
        while ($workbook.Worksheets.Count -gt 6) { $workbook.Worksheets.Item($workbook.Worksheets.Count).Delete() }
        $sheetNames = @('Summary','Zero-Hit Conditions','Zero-Hit URL Domains','Zero-Hit ALLOW Layers','Zero-Hit DENY Layers','Parse Warnings')
        for ($i=1; $i -le 6; $i++) { $workbook.Worksheets.Item($i).Name = $sheetNames[$i-1] }

        $summary = $workbook.Worksheets.Item('Summary')
        $summary.Cells.Item(1,1) = 'Symantec EdgeSWG Policy Coverage Analysis'
        $summary.Range('A1:E1').Merge()
        Set-HeaderStyle $summary.Range('A1:E1')
        $summary.Range('A1').Font.Size = 16
        $summary.Cells.Item(2,1) = 'Source file'
        $summary.Cells.Item(2,2) = $result.SourceFile
        $headers = @('Metric','Total','Zero Hit','Non-Zero Hit','Zero-Hit Percentage')
        for ($c=0; $c -lt $headers.Count; $c++) { $summary.Cells.Item(4,$c+1) = $headers[$c] }
        Set-HeaderStyle $summary.Range('A4:E4')

        $metrics = @(
            @('define condition blocks', $result.ConditionTotal, $result.ConditionZero),
            @('define url.domain condition blocks', $result.UrlDomainTotal, $result.UrlDomainZero),
            @('ALLOW statements', $result.AllowTotal, $result.AllowZero),
            @('DENY statements', $result.DenyTotal, $result.DenyZero)
        )
        $row = 5
        foreach ($metric in $metrics) {
            $summary.Cells.Item($row,1) = $metric[0]
            $summary.Cells.Item($row,2) = $metric[1]
            $summary.Cells.Item($row,3) = $metric[2]
            $summary.Cells.Item($row,4).Formula = "=B$row-C$row"
            $summary.Cells.Item($row,5).Formula = "=IF(B$row=0,0,C$row/B$row)"
            $summary.Cells.Item($row,5).NumberFormat = '0.00%'
            $row++
        }
        Add-ExcelTable $summary 8 5 'tblSummary'
        $summary.Cells.Item(10,1) = 'Parser warnings'
        $summary.Cells.Item(10,2) = $result.ParseWarnings.Count
        $summary.Columns.Item('A:E').AutoFit() | Out-Null
        $summary.Columns.Item('A').ColumnWidth = 38
        # Remove the obsolete blank sixth column left by the earlier chart layout.
        $summary.Columns.Item('F').Delete()

        $detailDefinitions = @(
            @{ Name='Zero-Hit Conditions'; Header='Zero-hit define condition block'; Values=$result.ConditionZeroNames; Table='tblZeroConditions' },
            @{ Name='Zero-Hit URL Domains'; Header='Zero-hit define url.domain condition block'; Values=$result.UrlDomainZeroNames; Table='tblZeroUrlDomains' },
            @{ Name='Zero-Hit ALLOW Layers'; Header='Unique layer containing zero-hit ALLOW statement'; Values=$result.AllowZeroLayers; Table='tblZeroAllowLayers' },
            @{ Name='Zero-Hit DENY Layers'; Header='Unique layer containing zero-hit DENY statement'; Values=$result.DenyZeroLayers; Table='tblZeroDenyLayers' }
        )
        foreach ($definition in $detailDefinitions) {
            $sheet = $workbook.Worksheets.Item($definition.Name)
            $sheet.Cells.Item(1,1) = $definition.Header
            Set-HeaderStyle $sheet.Range('A1:A1')
            $detailRow = 2
            foreach ($value in $definition.Values) {
                $sheet.Cells.Item($detailRow,1) = $value
                $detailRow++
            }
            Add-ExcelTable $sheet ($detailRow-1) 1 $definition.Table
            $sheet.Columns.Item('A').AutoFit() | Out-Null
            $sheet.Columns.Item('A').ColumnWidth = [Math]::Min(100, $sheet.Columns.Item('A').ColumnWidth)
            $sheet.Activate()
            $excel.ActiveWindow.SplitRow = 1
            $excel.ActiveWindow.FreezePanes = $true
        }

        $warningSheet = $workbook.Worksheets.Item('Parse Warnings')
        $warningSheet.Cells.Item(1,1) = 'Parser warnings'
        Set-HeaderStyle $warningSheet.Range('A1:A1')
        $warningRow = 2
        if ($result.ParseWarnings.Count -eq 0) {
            $warningSheet.Cells.Item($warningRow,1) = 'No parser warnings.'
        }
        else {
            foreach ($warning in $result.ParseWarnings) {
                $warningSheet.Cells.Item($warningRow,1) = $warning
                $warningRow++
            }
        }
        $warningSheet.Columns.Item('A').ColumnWidth = 120
        $warningSheet.Columns.Item('A').WrapText = $true

        $summary.Activate()
        if (Test-Path -LiteralPath $outputPath) { Remove-Item -LiteralPath $outputPath -Force }
        $workbook.SaveAs($outputPath, 51)
        $workbook.Close($true)
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($workbook)
        $workbook = $null
        $createdFiles.Add($outputPath)
        Write-Host "Created: $outputPath"
    }

    Write-Host "Created $($createdFiles.Count) workbook(s) in: $OutputDirectory"
}
finally {
    if ($null -ne $workbook) { try { $workbook.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    foreach ($comObject in @($summary, $sheet, $workbook, $excel)) {
        if ($null -ne $comObject -and [System.Runtime.InteropServices.Marshal]::IsComObject($comObject)) {
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($comObject)
        }
    }
    [gc]::Collect(); [gc]::WaitForPendingFinalizers()
    if (Test-Path -LiteralPath $tempRoot) { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
}
