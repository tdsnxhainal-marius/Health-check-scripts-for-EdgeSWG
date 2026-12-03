<#

.SYNOPSIS
    Summarize usage/throughput metrics from ProxySG SysInfo files into an Excel report. 
.DESCRIPTION
    PowerShell port of ProxySGHealthCheck.py. Requires the ImportExcel module
    (Install-Module ImportExcel -Scope CurrentUser) for Excel generation via EPPlus.
    Vibe coded in Claude by Jim Taft (james.taft@broadcom.com). Please let me know if you have any requests for features of if you found any bugs.

    Changelog:
    1.1  
    -Added support for .zip and .gz files.  The script will unzip then look at any .txt files. 
    -Added a check to .txt files to see if there is a serial number. If not, it skips the file.
    -Made a Powershell version of the script for people that can't use Python.  It's slower, but has the same functionality.
.PARAMETER Inputs
    Directories and/or .txt/.zip/.gz/.gzip files to scan. Defaults to the script's own directory.
.PARAMETER OutputPath
    Output .xlsx path. Defaults to ProxySG_Health_Check_Report.xlsx in the script directory.
.PARAMETER Pattern
    Glob pattern for plain-text SysInfo files when scanning a directory. Default: *.txt
.EXAMPLE
    .\ProxySGHealthCheck.ps1 data file.gz another.zip -OutputPath report.xlsx
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0, ValueFromRemainingArguments = $true)]
    [string[]]$Inputs,

    [Alias('o')]
    [string]$OutputPath,

    [string]$Pattern = '*.txt'
)

$ErrorActionPreference = 'Stop'

if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Error "Missing dependency 'ImportExcel'. Install it with: Install-Module ImportExcel -Scope CurrentUser"
    exit 1
}
Import-Module ImportExcel -ErrorAction Stop

Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

#region Regex patterns
$TrendLineRegex = [regex]'^(?<metric>.+?)~(?<period>hourly|daily15minute|daily|weekly|monthly|yearly)@[^\[]*\[\d+\]\((?<count>\d+),\s*(?<interval>\d+)\):\s*(?<values>.*)$'
$ModelRegex = [regex]'^Model:\s*(.+)$'
$IdentifierRegex = [regex]'^Appliance identifier is\s*(.+)$'
$SerialRegex = [regex]'^Serial number is\s*(.+)$'
$VersionRegex = [regex]'^Version:\s*(.+)$'
$CpuCoresRegex = [regex]'^Number of cores:\s*(\d+)'
$RamRegex = [regex]'^RAM:\s*(\d+)\s*MB'
$HostnameRegex = [regex]'^hostname\s+(\S+)$'
$MaxWorkersRegex = [regex]'^HTTP_MAIN_0090\s+(\d+)'
$CurrentWorkersRegex = [regex]'^HTTP_MAIN_0091\s+(\d+)'
$ActiveHighWaterRegex = [regex]'^HTTP_MAIN_0103\s+(\d+)'
$FullConnQueueRegex = [regex]'^TCP1\.186\s+(\d+)'
$CertCacheTimeoutRegex = [regex]'^proxy set-cert-cache-timeout\s+(\d+)'
$DefaultCertCacheTimeout = 2
$Tcp1DnsRegex = [regex]'^TCP1\.(322|323|327|343|344|345)\s+(\d+)'
$Tcp1ErrRegex = [regex]'^TCP1\.(59|60)\s+(\d+)'
$IcapServiceBytesRegex = [regex]'^icap:service:(.+):bytes_sent$'
$IcapTxnRegex = [regex]'^icap:service:(?<service>.+):(?<kind>successful_transaction_count|failed_transaction_count|queued_transaction_count)~monthly@[^\[]*\[\d+\]\(\d+,\s*\d+\):\s*(?<values>.*)$'
$IcapTxnKinds = @('successful_transaction_count', 'failed_transaction_count', 'queued_transaction_count')

$DnsDwellMsMetric = 'http:dwell:ms:dns'
$DnsDwellCountMetric = 'http:dwell:count:dns'
#endregion

#region Layout / config data
$DiagnosticHeaders = @(
    'Max Workers', 'Current Client Workers', 'Client Worker Active High Water',
    'Interface Errors', 'Full Connection Queue', 'Cert Cache Timeout',
    'Delete on Abandonment', 'DNS % of Bad Name Responses', 'DNS Server Failures',
    'Peak DNS Response Time (ms)'
)

# sub-column short label -> info key, grouped by ICAP method for the "ICAP" sheet
$IcapTxnColumns = @{
    'REQMOD'  = @(
        [PSCustomObject]@{ ShortLabel = 'Successful'; InfoKey = 'reqmod_successful_transaction_count' }
        [PSCustomObject]@{ ShortLabel = 'Failed'; InfoKey = 'reqmod_failed_transaction_count' }
        [PSCustomObject]@{ ShortLabel = 'Queued'; InfoKey = 'reqmod_queued_transaction_count' }
    )
    'RESPMOD' = @(
        [PSCustomObject]@{ ShortLabel = 'Successful'; InfoKey = 'respmod_successful_transaction_count' }
        [PSCustomObject]@{ ShortLabel = 'Failed'; InfoKey = 'respmod_failed_transaction_count' }
        [PSCustomObject]@{ ShortLabel = 'Queued'; InfoKey = 'respmod_queued_transaction_count' }
    )
}

# window label -> PDM trend period name (order matters: Hour, Day, Week)
$Periods = [ordered]@{ Hour = 'hourly'; Day = 'daily15minute'; Week = 'weekly' }

# (Label, Metric, Kind)
$Metrics = @(
    [PSCustomObject]@{ Label = 'CPU Utilization'; Metric = 'system:cpu-usage'; Kind = 'percent' }
    [PSCustomObject]@{ Label = 'Memory Utilization'; Metric = 'system:memory-usage'; Kind = 'percent' }
    [PSCustomObject]@{ Label = 'HTTPS Forward Proxy Decrypted Client Throughput'; Metric = 'svc:proxy:HTTPS Forward Proxy:intercepted_client_bytes'; Kind = 'bytes' }
    [PSCustomObject]@{ Label = 'TLS Undecrypted Client Throughput'; Metric = 'svc:proxy:SSL:intercepted_client_bytes'; Kind = 'bytes' }
    [PSCustomObject]@{ Label = 'HTTP Intercepted Client Throughput'; Metric = 'svc:proxy:HTTP:intercepted_client_bytes'; Kind = 'bytes' }
    [PSCustomObject]@{ Label = 'Peak Client Intercepted Bandwidth'; Metric = 'svc:ds:service:intercepted_client_bytes'; Kind = 'bytes' }
    [PSCustomObject]@{ Label = 'Peak Server Intercepted Bandwidth'; Metric = 'svc:ds:service:intercepted_server_bytes'; Kind = 'bytes' }
    [PSCustomObject]@{ Label = 'Peak Bypassed Bandwidth'; Metric = 'svc:ds:service:bypassed_bytes'; Kind = 'bytes' }
    [PSCustomObject]@{ Label = 'Peak Intercepted Connections'; Metric = 'svc:ds:proxy:peak_active_intercepted_connections'; Kind = 'raw' }
)

# (Label, Metric, Kind) for the throughput groups on the "ICAP" sheet
$IcapMetrics = @(
    [PSCustomObject]@{ Label = 'REQMOD Peak Bytes Transferred'; Metric = '__reqmod_bytes__'; Kind = 'bytes' }
    [PSCustomObject]@{ Label = 'RESPMOD Peak Bytes Transferred'; Metric = '__respmod_bytes__'; Kind = 'bytes' }
)

$UnitSuffix = @{ percent = '%'; bytes = 'Mbps'; raw = 'count' }

$AveragingExplanation = "Hour/Day/Week are averages of the 3 highest periods during that time frame. `n" + `
    "Hour = per 1 minute interval`n" + `
    "Day = per 15 minute interval`n" + `
    "Week = per 6 hour interval`n" + `
    "Max is the highest value during any timeframe, not averaged."

# header text -> {Text, Author}, carried over from annotations added by hand in Excel
$HeaderComments = @{
    'Current Client Workers'          = @{ Text = "The total number of client workers created, but not necessarily active.`n"; Author = 'Jim Taft' }
    'Client Worker Active High Water' = @{ Text = "High water mark of active client workers since reboot. An appliance is overloaded and can't accept new connections if this exceeds the max workers number.`n"; Author = 'Jim Taft' }
    'Interface Errors'                = @{ Text = "Input/Output errors from all interfaces added together.`n"; Author = 'Jim Taft' }
    'Full Connection Queue'           = @{ Text = 'The number of connections that were not accepted because there were no resources available. This can happen if an appliance is overloaded or during sudden massive shifts in traffic by the load balancer.'; Author = 'Jim Taft' }
    'Cert Cache Timeout'              = @{ Text = "This should be 72 hours or more, the default of 2 hours causes frequent emulated certificate creation.`n"; Author = 'Jim Taft' }
    'Delete on Abandonment'           = @{ Text = "Checks to see if `"delete_on_abandonment (yes)`" exists in policy. This prevents finishing the download of a file where the client has disconnected.`n"; Author = 'Jim Taft' }
    'DNS % of Bad Name Responses'     = @{ Text = "The percentage of DNS requests that came back with a response saying the domain doesn't exist. This is nomally due to captive portal checks.`n"; Author = 'Jim Taft' }
    'DNS Server Failures'             = @{ Text = 'All DNS lookup failures due to timeout, server not available, and server errors are included in this total.'; Author = 'Jim Taft' }
    'Peak DNS Response Time (ms)'     = @{ Text = "The highest average response time for DNS resolution over the past 24 hours. Average calculated in 15 minute intervals.`n"; Author = 'Jim Taft' }
}
foreach ($m in (@($Metrics) + @($IcapMetrics))) {
    $HeaderComments["$($m.Label) ($($UnitSuffix[$m.Kind]))"] = @{ Text = $AveragingExplanation; Author = 'Jim Taft' }
}

$HeaderFillColor = [System.Drawing.Color]::FromArgb(0x1F, 0x4E, 0x78)
$BorderColor = [System.Drawing.Color]::Black
$ThinBorder = [OfficeOpenXml.Style.ExcelBorderStyle]::Thin
$ThickBorder = [OfficeOpenXml.Style.ExcelBorderStyle]::Thick
#endregion

#region Helper functions - trend math
function Get-TopNAverage {
    param([double[]]$Values, [int]$N = 3)
    if (-not $Values -or $Values.Count -eq 0) { return $null }
    $top = @($Values | Sort-Object -Descending | Select-Object -First $N)
    $sum = ($top | Measure-Object -Sum).Sum
    return $sum / $top.Count
}

function Convert-TrendValues {
    param([double[]]$RawValues, [int]$Interval, [string]$Kind)
    if ($Kind -eq 'percent' -or $Kind -eq 'raw') {
        return @($RawValues)
    }
    if ($Kind -eq 'bytes') {
        return @($RawValues | ForEach-Object { $_ * 8 / $Interval / 1000000 })
    }
    throw "Unknown kind: $Kind"
}

function Merge-TrendMetrics {
    <# Sum trend value arrays for a set of metric names, per period. #>
    param($Trend, [string[]]$MetricNames)
    $result = @{}
    foreach ($name in $MetricNames) {
        if (-not $Trend.ContainsKey($name)) { continue }
        foreach ($period in $Trend[$name].Keys) {
            $entry = $Trend[$name][$period]
            if (-not $result.ContainsKey($period)) {
                $result[$period] = [PSCustomObject]@{ Interval = $entry.Interval; Values = @($entry.Values) }
            }
            else {
                $prev = $result[$period]
                $maxLen = [Math]::Max($prev.Values.Count, $entry.Values.Count)
                $summed = New-Object 'double[]' $maxLen
                for ($i = 0; $i -lt $maxLen; $i++) {
                    $a = 0.0; $b = 0.0
                    if ($i -lt $prev.Values.Count) { $a = $prev.Values[$i] }
                    if ($i -lt $entry.Values.Count) { $b = $entry.Values[$i] }
                    $summed[$i] = $a + $b
                }
                $result[$period] = [PSCustomObject]@{ Interval = $prev.Interval; Values = $summed }
            }
        }
    }
    return $result
}

function Get-MetricStats {
    param($Trend, [string]$MetricName, [string]$Kind)
    $metricPeriods = @{}
    if ($Trend.ContainsKey($MetricName)) { $metricPeriods = $Trend[$MetricName] }

    $stats = @{}
    $allConverted = New-Object System.Collections.Generic.List[double]
    foreach ($window in $script:Periods.Keys) {
        $periodKey = $script:Periods[$window]
        if (-not $metricPeriods.ContainsKey($periodKey)) {
            $stats[$window] = $null
            continue
        }
        $entry = $metricPeriods[$periodKey]
        $converted = Convert-TrendValues -RawValues $entry.Values -Interval $entry.Interval -Kind $Kind
        $stats[$window] = Get-TopNAverage -Values $converted
        foreach ($c in $converted) { $allConverted.Add($c) }
    }
    if ($allConverted.Count -gt 0) {
        $stats['Max'] = ($allConverted | Measure-Object -Maximum).Maximum
    }
    else {
        $stats['Max'] = $null
    }
    return $stats
}
#endregion

#region Parsing
function Parse-SysInfo {
    <# Read lines from an open TextReader and return @{Info=...; Trend=...}. #>
    param([System.IO.TextReader]$Reader)

    $info = [ordered]@{
        hostname = ''; model = ''; version = ''; identifier = ''; serial = ''
        cpu_cores = ''; ram_gb = ''
        max_workers = $null; current_workers = $null; active_high_water = $null
        full_conn_queue = $null; cert_cache_timeout = $null; delete_on_abandon = $false
    }
    $trend = @{}

    $wantedMetrics = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($m in $Metrics) {
        if (-not $m.Metric.StartsWith('__')) { [void]$wantedMetrics.Add($m.Metric) }
    }
    [void]$wantedMetrics.Add($DnsDwellMsMetric)
    [void]$wantedMetrics.Add($DnsDwellCountMetric)

    $tcp1Dns = @{}
    $ifaceErrorsTotal = 0
    $inOppServices = $false
    $currentService = $null
    $reqmodServices = [System.Collections.Generic.HashSet[string]]::new()
    $respmodServices = [System.Collections.Generic.HashSet[string]]::new()
    $icapTxnTotals = @{}
    foreach ($k in $IcapTxnKinds) { $icapTxnTotals[$k] = @{} }

    while ($null -ne ($line = $Reader.ReadLine())) {

        if ($inOppServices) {
            $stripped = $line.Trim()
            if ($stripped.StartsWith('URL_Path')) {
                $inOppServices = $false
            }
            elseif ($stripped -and $stripped -ne 'External content analysis services:') {
                if ($line.StartsWith(' ')) {
                    if ($stripped.StartsWith('Methods:')) {
                        $colonIdx = $stripped.IndexOf(':')
                        $methodsPart = $stripped.Substring($colonIdx + 1)
                        foreach ($method in $methodsPart.Split(',')) {
                            $methodUpper = $method.Trim().ToUpperInvariant()
                            if ($currentService -and $methodUpper -eq 'REQMOD') {
                                [void]$reqmodServices.Add($currentService)
                            }
                            elseif ($currentService -and $methodUpper -eq 'RESPMOD') {
                                [void]$respmodServices.Add($currentService)
                            }
                        }
                    }
                }
                else {
                    $currentService = $stripped
                }
            }
            continue
        }
        if ($line.Trim() -eq 'URL_Path /OPP/services') {
            $inOppServices = $true
            continue
        }

        $stripped = $line.Trim()

        if (-not $info.hostname -and $stripped.StartsWith('hostname ')) {
            $m = $HostnameRegex.Match($stripped)
            if ($m.Success) { $info.hostname = $m.Groups[1].Value.Trim(); continue }
        }
        if (-not $info.model -and $line.Contains('Model:')) {
            $m = $ModelRegex.Match($stripped)
            if ($m.Success) { $info.model = $m.Groups[1].Value.Trim(); continue }
        }
        if (-not $info.identifier -and $line.Contains('Appliance identifier is')) {
            $m = $IdentifierRegex.Match($stripped)
            if ($m.Success) { $info.identifier = $m.Groups[1].Value.Trim(); continue }
        }
        if (-not $info.serial -and $line.Contains('Serial number is')) {
            $m = $SerialRegex.Match($stripped)
            if ($m.Success) { $info.serial = $m.Groups[1].Value.Trim(); continue }
        }
        if (-not $info.version -and $stripped.StartsWith('Version: SGOS')) {
            $m = $VersionRegex.Match($stripped)
            if ($m.Success) { $info.version = $m.Groups[1].Value.Trim(); continue }
        }
        if (-not $info.cpu_cores -and $stripped.StartsWith('Number of cores:')) {
            $m = $CpuCoresRegex.Match($stripped)
            if ($m.Success) { $info.cpu_cores = $m.Groups[1].Value.Trim(); continue }
        }
        if (-not $info.ram_gb -and $stripped.StartsWith('RAM:')) {
            $m = $RamRegex.Match($stripped)
            if ($m.Success) { $info.ram_gb = [math]::Round([int]$m.Groups[1].Value / 1024); continue }
        }
        if ($null -eq $info.max_workers -and $stripped.StartsWith('HTTP_MAIN_0090')) {
            $m = $MaxWorkersRegex.Match($stripped)
            if ($m.Success) { $info.max_workers = [int]$m.Groups[1].Value; continue }
        }
        if ($null -eq $info.current_workers -and $stripped.StartsWith('HTTP_MAIN_0091')) {
            $m = $CurrentWorkersRegex.Match($stripped)
            if ($m.Success) { $info.current_workers = [int]$m.Groups[1].Value; continue }
        }
        if ($null -eq $info.active_high_water -and $stripped.StartsWith('HTTP_MAIN_0103')) {
            $m = $ActiveHighWaterRegex.Match($stripped)
            if ($m.Success) { $info.active_high_water = [int]$m.Groups[1].Value; continue }
        }
        if ($null -eq $info.full_conn_queue -and $stripped.StartsWith('TCP1.186')) {
            $m = $FullConnQueueRegex.Match($stripped)
            if ($m.Success) { $info.full_conn_queue = [int]$m.Groups[1].Value; continue }
        }
        if ($null -eq $info.cert_cache_timeout -and $stripped.StartsWith('proxy set-cert-cache-timeout')) {
            $m = $CertCacheTimeoutRegex.Match($stripped)
            if ($m.Success) { $info.cert_cache_timeout = [int]$m.Groups[1].Value; continue }
        }
        if (-not $info.delete_on_abandon -and $line.Contains('delete_on_abandonment')) {
            $info.delete_on_abandon = $true
            continue
        }
        if ($stripped.StartsWith('TCP1.')) {
            $m = $Tcp1DnsRegex.Match($stripped)
            if ($m.Success) {
                $tcp1Dns[$m.Groups[1].Value] = [int]$m.Groups[2].Value
                continue
            }
            $m = $Tcp1ErrRegex.Match($stripped)
            if ($m.Success) {
                $ifaceErrorsTotal += [int]$m.Groups[2].Value
                continue
            }
        }
        if ($line.Contains('icap:service:') -and $line.Contains('~monthly@')) {
            $m = $IcapTxnRegex.Match($stripped)
            if ($m.Success) {
                $service = $m.Groups['service'].Value
                $kind = $m.Groups['kind'].Value
                $vals = @($m.Groups['values'].Value.Trim() -split '\s+' | Where-Object { $_ -ne '' } | ForEach-Object { [double]$_ })
                $sumVals = 0.0
                if ($vals.Count -gt 0) { $sumVals = ($vals | Measure-Object -Sum).Sum }
                if (-not $icapTxnTotals[$kind].ContainsKey($service)) { $icapTxnTotals[$kind][$service] = 0.0 }
                $icapTxnTotals[$kind][$service] += $sumVals
                continue
            }
        }

        if (-not ($line.Contains('~hourly@') -or $line.Contains('~daily15minute@') -or $line.Contains('~weekly@'))) {
            continue
        }

        $m = $TrendLineRegex.Match($line)
        if (-not $m.Success) { continue }
        $metric = $m.Groups['metric'].Value
        $icapMatch = $IcapServiceBytesRegex.Match($metric)
        $isIcapServiceBytes = $icapMatch.Success -and $icapMatch.Groups[1].Value -ne '_total_service_stats'
        if (-not $wantedMetrics.Contains($metric) -and -not $isIcapServiceBytes) { continue }

        $period = $m.Groups['period'].Value
        $interval = [int]$m.Groups['interval'].Value
        $values = @($m.Groups['values'].Value.Trim() -split '\s+' | Where-Object { $_ -ne '' } | ForEach-Object { [double]$_ })
        if (-not $trend.ContainsKey($metric)) { $trend[$metric] = @{} }
        $trend[$metric][$period] = [PSCustomObject]@{ Interval = $interval; Values = $values }
    }

    if ($null -eq $info.cert_cache_timeout) { $info.cert_cache_timeout = $DefaultCertCacheTimeout }

    $t322 = 0; if ($tcp1Dns.ContainsKey('322')) { $t322 = $tcp1Dns['322'] }
    $t323 = 0; if ($tcp1Dns.ContainsKey('323')) { $t323 = $tcp1Dns['323'] }
    $t327 = 0; if ($tcp1Dns.ContainsKey('327')) { $t327 = $tcp1Dns['327'] }
    $t343 = 0; if ($tcp1Dns.ContainsKey('343')) { $t343 = $tcp1Dns['343'] }
    $t344 = 0; if ($tcp1Dns.ContainsKey('344')) { $t344 = $tcp1Dns['344'] }
    $t345 = 0; if ($tcp1Dns.ContainsKey('345')) { $t345 = $tcp1Dns['345'] }
    $goodResponses = $t322 + $t323
    if ($goodResponses) {
        $info.dns_bad_pct = [math]::Round($t344 / $goodResponses * 100)
    }
    else {
        $info.dns_bad_pct = $null
    }
    $info.dns_server_failures = $t327 + $t343 + $t345
    $info.iface_errors = $ifaceErrorsTotal

    $reqmodNames = @($reqmodServices | ForEach-Object { "icap:service:${_}:bytes_sent" })
    $respmodNames = @($respmodServices | ForEach-Object { "icap:service:${_}:bytes_sent" })
    $trend['__reqmod_bytes__'] = Merge-TrendMetrics -Trend $trend -MetricNames $reqmodNames
    $trend['__respmod_bytes__'] = Merge-TrendMetrics -Trend $trend -MetricNames $respmodNames

    foreach ($pair in @(
            [PSCustomObject]@{ Prefix = 'reqmod'; Services = $reqmodServices },
            [PSCustomObject]@{ Prefix = 'respmod'; Services = $respmodServices }
        )) {
        foreach ($kind in $IcapTxnKinds) {
            $total = 0.0
            foreach ($svc in $pair.Services) {
                if ($icapTxnTotals[$kind].ContainsKey($svc)) { $total += $icapTxnTotals[$kind][$svc] }
            }
            $info["$($pair.Prefix)_$kind"] = [math]::Round($total)
        }
    }

    $peakDnsMs = $null
    if ($trend.ContainsKey($DnsDwellMsMetric) -and $trend[$DnsDwellMsMetric].ContainsKey('daily15minute') -and
        $trend.ContainsKey($DnsDwellCountMetric) -and $trend[$DnsDwellCountMetric].ContainsKey('daily15minute')) {
        $msValues = $trend[$DnsDwellMsMetric]['daily15minute'].Values
        $countValues = $trend[$DnsDwellCountMetric]['daily15minute'].Values
        $ratios = New-Object System.Collections.Generic.List[double]
        for ($i = 0; $i -lt $msValues.Count; $i++) {
            if ($countValues[$i]) { $ratios.Add($msValues[$i] / $countValues[$i]) }
        }
        if ($ratios.Count -gt 0) {
            $peakDnsMs = [math]::Round((($ratios | Measure-Object -Maximum).Maximum), 2)
        }
    }
    $info.peak_dns_ms = $peakDnsMs

    return [PSCustomObject]@{ Info = $info; Trend = $trend }
}
#endregion

#region Source discovery
function Get-SysInfoPaths {
    <# Resolve inputs (dirs/files) into a sorted, de-duplicated list of FileInfo. #>
    param([string[]]$InputPaths, [string]$FilePattern)

    $paths = New-Object System.Collections.Generic.List[System.IO.FileInfo]
    $seen = New-Object System.Collections.Generic.HashSet[string]
    foreach ($raw in $InputPaths) {
        if (Test-Path -LiteralPath $raw -PathType Container) {
            foreach ($pat in @($FilePattern, '*.zip', '*.gz', '*.gzip')) {
                Get-ChildItem -LiteralPath $raw -Filter $pat -File | ForEach-Object {
                    if ($seen.Add($_.FullName)) { $paths.Add($_) }
                }
            }
        }
        elseif (Test-Path -LiteralPath $raw -PathType Leaf) {
            $item = Get-Item -LiteralPath $raw
            if ($seen.Add($item.FullName)) { $paths.Add($item) }
        }
        else {
            throw "Input not found: $raw"
        }
    }
    return @($paths | Sort-Object -Property FullName)
}

function Get-SysInfoRecords {
    <# Expand zip/gzip archives as needed, parse every SysInfo file found, and
    skip any that don't contain a serial number (invalid SysInfo file). #>
    param([System.IO.FileInfo[]]$Paths)

    $records = New-Object System.Collections.Generic.List[object]

    foreach ($path in $Paths) {
        $ext = $path.Extension.ToLowerInvariant()

        if ($ext -eq '.zip') {
            $zip = [System.IO.Compression.ZipFile]::OpenRead($path.FullName)
            try {
                foreach ($entry in $zip.Entries) {
                    if ($entry.FullName.EndsWith('/')) { continue }
                    $displayName = "$($path.Name):$($entry.FullName)"
                    Write-Host "Parsing $displayName ..."
                    $stream = $entry.Open()
                    $result = $null
                    try {
                        $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8)
                        $result = Parse-SysInfo -Reader $reader
                    }
                    finally {
                        if ($reader) { $reader.Dispose() }
                        $stream.Dispose()
                    }
                    if (-not $result.Info.serial) {
                        Write-Host "  Skipping ${displayName}: no serial number found (invalid SysInfo file)"
                        continue
                    }
                    $records.Add($result)
                }
            }
            finally {
                $zip.Dispose()
            }
        }
        elseif ($ext -eq '.gz' -or $ext -eq '.gzip') {
            $displayName = $path.Name
            Write-Host "Parsing $displayName ..."
            $fileStream = [System.IO.File]::OpenRead($path.FullName)
            $result = $null
            try {
                $gzStream = New-Object System.IO.Compression.GZipStream($fileStream, [System.IO.Compression.CompressionMode]::Decompress)
                $reader = New-Object System.IO.StreamReader($gzStream)
                $result = Parse-SysInfo -Reader $reader
            }
            finally {
                if ($reader) { $reader.Dispose() }
                if ($gzStream) { $gzStream.Dispose() }
                $fileStream.Dispose()
            }
            if (-not $result.Info.serial) {
                Write-Host "  Skipping ${displayName}: no serial number found (invalid SysInfo file)"
                continue
            }
            $records.Add($result)
        }
        else {
            $displayName = $path.Name
            Write-Host "Parsing $displayName ..."
            $result = $null
            try {
                $reader = New-Object System.IO.StreamReader($path.FullName)
                $result = Parse-SysInfo -Reader $reader
            }
            finally {
                if ($reader) { $reader.Dispose() }
            }
            if (-not $result.Info.serial) {
                Write-Host "  Skipping ${displayName}: no serial number found (invalid SysInfo file)"
                continue
            }
            $records.Add($result)
        }
    }

    return $records
}
#endregion

#region Excel helpers
function Add-CommentIfKnown {
    param($Cell, [string]$Label)
    if ($HeaderComments.ContainsKey($Label)) {
        $entry = $HeaderComments[$Label]
        $comment = $Cell.AddComment($entry.Text, $entry.Author)
        $comment.AutoFit = $false
        $comment.To.Column += 4
        $comment.To.Row += 8
    }
}

function Set-CellBorder {
    param($Cell, $Left = $null, $Right = $null, $Top = $null, $Bottom = $null)
    if ($Left) { $Cell.Style.Border.Left.Style = $Left; $Cell.Style.Border.Left.Color.SetColor($BorderColor) }
    if ($Right) { $Cell.Style.Border.Right.Style = $Right; $Cell.Style.Border.Right.Color.SetColor($BorderColor) }
    if ($Top) { $Cell.Style.Border.Top.Style = $Top; $Cell.Style.Border.Top.Color.SetColor($BorderColor) }
    if ($Bottom) { $Cell.Style.Border.Bottom.Style = $Bottom; $Cell.Style.Border.Bottom.Color.SetColor($BorderColor) }
}

function Set-RowValues {
    param($Worksheet, [int]$Row, [object[]]$Values)
    for ($i = 0; $i -lt $Values.Count; $i++) {
        $colIdx = $i + 1
        $Worksheet.Cells[$Row, $colIdx].Value = $Values[$i]
    }
}

function Set-HeaderCellStyle {
    param($Cell)
    $Cell.Style.Font.Bold = $true
    $Cell.Style.Font.Color.SetColor([System.Drawing.Color]::White)
    $Cell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
    $Cell.Style.Fill.BackgroundColor.SetColor($HeaderFillColor)
    $Cell.Style.HorizontalAlignment = [OfficeOpenXml.Style.ExcelHorizontalAlignment]::Center
    $Cell.Style.VerticalAlignment = [OfficeOpenXml.Style.ExcelVerticalAlignment]::Center
    $Cell.Style.WrapText = $true
}

function Add-TotalsRow {
    <# Append a bold 'Total' row summing every numeric column from ValueStartCol onward,
    skipping any column whose row-1 header text is in ExcludeLabels. Returns the total row number. #>
    param($Worksheet, [int]$DataStartRow, [int]$LastDataRow, [int]$ValueStartCol, [int]$TotalCols, [string[]]$ExcludeLabels = @())

    $totalRowNum = $LastDataRow + 1
    $Worksheet.Cells[$totalRowNum, 1].Value = 'Total'
    for ($c = $ValueStartCol; $c -le $TotalCols; $c++) {
        $headerLabel = [string]$Worksheet.Cells[1, $c].Value
        if ($ExcludeLabels -contains $headerLabel) { continue }
        $sum = 0.0
        $count = 0
        for ($r = $DataStartRow; $r -le $LastDataRow; $r++) {
            $v = $Worksheet.Cells[$r, $c].Value
            if ($v -is [double] -or $v -is [int]) {
                $sum += [double]$v
                $count++
            }
        }
        if ($count -gt 0) {
            $Worksheet.Cells[$totalRowNum, $c].Value = [math]::Round($sum)
        }
        else {
            $Worksheet.Cells[$totalRowNum, $c].Value = 'N/A'
        }
    }
    for ($c = 1; $c -le $TotalCols; $c++) {
        $Worksheet.Cells[$totalRowNum, $c].Style.Font.Bold = $true
    }
    return $totalRowNum
}
#endregion

function Build-Report {
    param([string[]]$InputPaths, [string]$OutputFile, [string]$FilePattern)

    $paths = Get-SysInfoPaths -InputPaths $InputPaths -FilePattern $FilePattern
    if (-not $paths -or $paths.Count -eq 0) {
        throw "No files matching `"$FilePattern`" (or .zip/.gz/.gzip archives) found in: $($InputPaths -join ', ')"
    }

    $records = Get-SysInfoRecords -Paths $paths
    if (-not $records -or $records.Count -eq 0) {
        throw "No valid SysInfo files found (all inputs were missing a serial number)."
    }
    $records = @($records | Sort-Object { $_.Info.hostname.ToLowerInvariant() })

    $pkg = New-Object OfficeOpenXml.ExcelPackage

    #region Sheet 1: ProxySG Health Check
    $ws = $pkg.Workbook.Worksheets.Add('ProxySG Health Check')

    $fixedHeaders = @('Hostname', 'Serial Number', 'Appliance Identifier', 'SGOS Version', 'Model', 'CPU Core Count', 'RAM (GB)')
    $secondaryFixedHeaders = @($fixedHeaders | Where-Object { $_ -notin @('SGOS Version', 'Model') })
    $colsPerMetric = $Periods.Count + 1  # Hour/Day/Week + Max

    for ($c = 1; $c -le $fixedHeaders.Count; $c++) {
        $ws.Cells[1, $c].Value = $fixedHeaders[$c - 1]
        $ws.Cells[1, $c, 2, $c].Merge = $true
    }

    $sectionBounds = New-Object System.Collections.Generic.List[object]
    $sectionBounds.Add([PSCustomObject]@{ Start = 1; End = $fixedHeaders.Count })

    $col = $fixedHeaders.Count + 1
    foreach ($metricDef in $Metrics) {
        $unit = $UnitSuffix[$metricDef.Kind]
        $label = "$($metricDef.Label) ($unit)"

        $ws.Cells[1, $col].Value = $label
        $groupEndCol = $col + $colsPerMetric - 1
        $ws.Cells[1, $col, 1, $groupEndCol].Merge = $true
        Add-CommentIfKnown -Cell $ws.Cells[1, $col] -Label $label

        $subCol = $col
        foreach ($periodName in $Periods.Keys) {
            $ws.Cells[2, $subCol].Value = $periodName
            $subCol++
        }
        $ws.Cells[2, $subCol].Value = 'Max'

        $sectionBounds.Add([PSCustomObject]@{ Start = $col; End = $col + $colsPerMetric - 1 })
        $col += $colsPerMetric
    }
    $totalCols = $col - 1

    for ($r = 1; $r -le 2; $r++) {
        for ($c = 1; $c -le $totalCols; $c++) {
            Set-HeaderCellStyle -Cell $ws.Cells[$r, $c]
        }
    }

    $ws.View.FreezePanes(3, $fixedHeaders.Count + 1)

    $rowIdx = 3
    foreach ($rec in $records) {
        $info = $rec.Info
        $rowValues = New-Object System.Collections.Generic.List[object]
        $rowValues.AddRange([object[]]@($info.hostname, $info.serial, $info.identifier, $info.version, $info.model, $info.cpu_cores, $info.ram_gb))
        foreach ($metricDef in $Metrics) {
            $stats = Get-MetricStats -Trend $rec.Trend -MetricName $metricDef.Metric -Kind $metricDef.Kind
            foreach ($window in (@($Periods.Keys) + @('Max'))) {
                $val = $stats[$window]
                if ($null -ne $val) { $rowValues.Add([math]::Round($val)) } else { $rowValues.Add('N/A') }
            }
        }
        Set-RowValues -Worksheet $ws -Row $rowIdx -Values $rowValues.ToArray()
        $rowIdx++
    }
    $lastDataRow = $rowIdx - 1

    $noTotalLabels = @('CPU Utilization', 'Memory Utilization')
    $metricColLabel = @{}
    for ($i = 0; $i -lt $Metrics.Count; $i++) {
        $bounds = $sectionBounds[$i + 1]
        for ($c = $bounds.Start; $c -le $bounds.End; $c++) { $metricColLabel[$c] = $Metrics[$i].Label }
    }

    $totalRowNum = $lastDataRow + 1
    $ws.Cells[$totalRowNum, 1].Value = 'Total'
    $firstMetricCol = $fixedHeaders.Count + 1
    for ($c = $firstMetricCol; $c -le $totalCols; $c++) {
        if ($metricColLabel.ContainsKey($c) -and ($noTotalLabels -contains $metricColLabel[$c])) { continue }
        $sum = 0.0
        $count = 0
        for ($r = 3; $r -le $lastDataRow; $r++) {
            $v = $ws.Cells[$r, $c].Value
            if ($v -is [double] -or $v -is [int]) { $sum += [double]$v; $count++ }
        }
        if ($count -gt 0) { $ws.Cells[$totalRowNum, $c].Value = [math]::Round($sum) }
        else { $ws.Cells[$totalRowNum, $c].Value = 'N/A' }
    }
    for ($c = 1; $c -le $totalCols; $c++) { $ws.Cells[$totalRowNum, $c].Style.Font.Bold = $true }

    for ($r = 3; $r -le $totalRowNum; $r++) {
        for ($c = 6; $c -le $totalCols; $c++) {
            $ws.Cells[$r, $c].Style.HorizontalAlignment = [OfficeOpenXml.Style.ExcelHorizontalAlignment]::Center
            $ws.Cells[$r, $c].Style.VerticalAlignment = [OfficeOpenXml.Style.ExcelVerticalAlignment]::Center
        }
    }

    for ($r = 1; $r -le $totalRowNum; $r++) {
        for ($c = 1; $c -le $totalCols; $c++) {
            Set-CellBorder -Cell $ws.Cells[$r, $c] -Left $ThinBorder -Right $ThinBorder -Top $ThinBorder -Bottom $ThinBorder
        }
    }
    foreach ($bound in $sectionBounds) {
        for ($r = 1; $r -le $totalRowNum; $r++) {
            Set-CellBorder -Cell $ws.Cells[$r, $bound.Start] -Left $ThickBorder
            Set-CellBorder -Cell $ws.Cells[$r, $bound.End] -Right $ThickBorder
        }
    }

    $ws.Column(1).Width = 24
    for ($c = 2; $c -le $totalCols; $c++) { $ws.Column($c).Width = 14 }
    #endregion

    #region Sheet 2: Diagnostics
    $ws2 = $pkg.Workbook.Worksheets.Add('Diagnostics')
    $diagHeaders = @($secondaryFixedHeaders) + @($DiagnosticHeaders)
    for ($c = 1; $c -le $diagHeaders.Count; $c++) {
        $ws2.Cells[1, $c].Value = $diagHeaders[$c - 1]
        Add-CommentIfKnown -Cell $ws2.Cells[1, $c] -Label $diagHeaders[$c - 1]
        Set-HeaderCellStyle -Cell $ws2.Cells[1, $c]
    }
    $diagTotalCols = $diagHeaders.Count

    $rowIdx = 2
    foreach ($rec in $records) {
        $info = $rec.Info
        $dnsBadPct = 'N/A'; if ($null -ne $info.dns_bad_pct) { $dnsBadPct = $info.dns_bad_pct }
        $peakDns = 'N/A'; if ($null -ne $info.peak_dns_ms) { $peakDns = $info.peak_dns_ms }
        $deleteFlag = 'N'; if ($info.delete_on_abandon) { $deleteFlag = 'Y' }
        $rowValues = @(
            $info.hostname, $info.serial, $info.identifier,
            $info.cpu_cores, $info.ram_gb,
            $info.max_workers, $info.current_workers, $info.active_high_water,
            $info.iface_errors,
            $info.full_conn_queue, $info.cert_cache_timeout,
            $deleteFlag,
            $dnsBadPct,
            $info.dns_server_failures,
            $peakDns
        )
        Set-RowValues -Worksheet $ws2 -Row $rowIdx -Values $rowValues
        $rowIdx++
    }
    $diagLastDataRow = $rowIdx - 1

    $diagTotalRow = Add-TotalsRow -Worksheet $ws2 -DataStartRow 2 -LastDataRow $diagLastDataRow `
        -ValueStartCol ($secondaryFixedHeaders.Count + 1) -TotalCols $diagTotalCols `
        -ExcludeLabels @('Delete on Abandonment', 'DNS % of Bad Name Responses', 'Peak DNS Response Time (ms)', 'Cert Cache Timeout')

    for ($r = 1; $r -le $diagTotalRow; $r++) {
        for ($c = 1; $c -le $diagTotalCols; $c++) {
            Set-CellBorder -Cell $ws2.Cells[$r, $c] -Left $ThinBorder -Right $ThinBorder -Top $ThinBorder -Bottom $ThinBorder
        }
    }
    for ($r = 2; $r -le $diagTotalRow; $r++) {
        for ($c = ($secondaryFixedHeaders.Count - 1); $c -le $diagTotalCols; $c++) {
            $ws2.Cells[$r, $c].Style.HorizontalAlignment = [OfficeOpenXml.Style.ExcelHorizontalAlignment]::Center
            $ws2.Cells[$r, $c].Style.VerticalAlignment = [OfficeOpenXml.Style.ExcelVerticalAlignment]::Center
        }
    }

    $ws2.Column(1).Width = 24
    for ($c = 2; $c -le $diagTotalCols; $c++) { $ws2.Column($c).Width = 16 }
    $ws2.View.FreezePanes(2, $secondaryFixedHeaders.Count + 1)
    #endregion

    #region Sheet 3: ICAP
    $ws3 = $pkg.Workbook.Worksheets.Add('ICAP')

    for ($c = 1; $c -le $secondaryFixedHeaders.Count; $c++) {
        $ws3.Cells[1, $c].Value = $secondaryFixedHeaders[$c - 1]
        $ws3.Cells[1, $c, 2, $c].Merge = $true
    }

    $icapSectionBounds = New-Object System.Collections.Generic.List[object]
    $icapSectionBounds.Add([PSCustomObject]@{ Start = 1; End = $secondaryFixedHeaders.Count })

    $col = $secondaryFixedHeaders.Count + 1
    foreach ($method in @('REQMOD', 'RESPMOD')) {
        $metricDef = $IcapMetrics | Where-Object { $_.Label.StartsWith($method) } | Select-Object -First 1
        $unit = $UnitSuffix[$metricDef.Kind]
        $label = "$($metricDef.Label) ($unit)"

        $ws3.Cells[1, $col].Value = $label
        $groupEndCol = $col + $colsPerMetric - 1
        $ws3.Cells[1, $col, 1, $groupEndCol].Merge = $true
        Add-CommentIfKnown -Cell $ws3.Cells[1, $col] -Label $label

        $subCol = $col
        foreach ($periodName in $Periods.Keys) {
            $ws3.Cells[2, $subCol].Value = $periodName
            $subCol++
        }
        $ws3.Cells[2, $subCol].Value = 'Max'

        $icapSectionBounds.Add([PSCustomObject]@{ Start = $col; End = $col + $colsPerMetric - 1 })
        $col += $colsPerMetric

        $txnCols = $IcapTxnColumns[$method]
        $txnLabel = "$method Transactions (Monthly Total)"
        $ws3.Cells[1, $col].Value = $txnLabel
        $txnGroupEndCol = $col + $txnCols.Count - 1
        $ws3.Cells[1, $col, 1, $txnGroupEndCol].Merge = $true

        $subCol = $col
        foreach ($txnCol in $txnCols) {
            $ws3.Cells[2, $subCol].Value = $txnCol.ShortLabel
            $subCol++
        }

        $icapSectionBounds.Add([PSCustomObject]@{ Start = $col; End = $col + $txnCols.Count - 1 })
        $col += $txnCols.Count
    }
    $icapTotalCols = $col - 1

    for ($r = 1; $r -le 2; $r++) {
        for ($c = 1; $c -le $icapTotalCols; $c++) {
            Set-HeaderCellStyle -Cell $ws3.Cells[$r, $c]
        }
    }

    $ws3.View.FreezePanes(3, $secondaryFixedHeaders.Count + 1)

    $rowIdx = 3
    foreach ($rec in $records) {
        $info = $rec.Info
        $rowValues = New-Object System.Collections.Generic.List[object]
        $rowValues.AddRange([object[]]@($info.hostname, $info.serial, $info.identifier, $info.cpu_cores, $info.ram_gb))
        foreach ($pair in @(
                [PSCustomObject]@{ Method = 'REQMOD'; Key = '__reqmod_bytes__' },
                [PSCustomObject]@{ Method = 'RESPMOD'; Key = '__respmod_bytes__' }
            )) {
            $stats = Get-MetricStats -Trend $rec.Trend -MetricName $pair.Key -Kind 'bytes'
            foreach ($window in (@($Periods.Keys) + @('Max'))) {
                $val = $stats[$window]
                if ($null -ne $val) { $rowValues.Add([math]::Round($val)) } else { $rowValues.Add('N/A') }
            }
            foreach ($txnCol in $IcapTxnColumns[$pair.Method]) {
                $rowValues.Add($info[$txnCol.InfoKey])
            }
        }
        Set-RowValues -Worksheet $ws3 -Row $rowIdx -Values $rowValues.ToArray()
        $rowIdx++
    }
    $icapLastDataRow = $rowIdx - 1

    $icapTotalRow = Add-TotalsRow -Worksheet $ws3 -DataStartRow 3 -LastDataRow $icapLastDataRow `
        -ValueStartCol ($secondaryFixedHeaders.Count + 1) -TotalCols $icapTotalCols -ExcludeLabels @()

    for ($r = 1; $r -le $icapTotalRow; $r++) {
        for ($c = 1; $c -le $icapTotalCols; $c++) {
            Set-CellBorder -Cell $ws3.Cells[$r, $c] -Left $ThinBorder -Right $ThinBorder -Top $ThinBorder -Bottom $ThinBorder
        }
    }
    foreach ($bound in $icapSectionBounds) {
        for ($r = 1; $r -le $icapTotalRow; $r++) {
            Set-CellBorder -Cell $ws3.Cells[$r, $bound.Start] -Left $ThickBorder
            Set-CellBorder -Cell $ws3.Cells[$r, $bound.End] -Right $ThickBorder
        }
    }
    for ($r = 3; $r -le $icapTotalRow; $r++) {
        for ($c = ($secondaryFixedHeaders.Count - 1); $c -le $icapTotalCols; $c++) {
            $ws3.Cells[$r, $c].Style.HorizontalAlignment = [OfficeOpenXml.Style.ExcelHorizontalAlignment]::Center
            $ws3.Cells[$r, $c].Style.VerticalAlignment = [OfficeOpenXml.Style.ExcelVerticalAlignment]::Center
        }
    }

    $ws3.Column(1).Width = 24
    for ($c = 2; $c -le $icapTotalCols; $c++) { $ws3.Column($c).Width = 16 }
    #endregion

    #region Number formats across all sheets
    $peakDnsCol = [array]::IndexOf($diagHeaders, 'Peak DNS Response Time (ms)') + 1

    $sheetsToFormat = @(
        [PSCustomObject]@{ Sheet = $ws; ExemptCol = -1; LastRow = $totalRowNum; LastCol = $totalCols }
        [PSCustomObject]@{ Sheet = $ws2; ExemptCol = $peakDnsCol; LastRow = $diagTotalRow; LastCol = $diagTotalCols }
        [PSCustomObject]@{ Sheet = $ws3; ExemptCol = -1; LastRow = $icapTotalRow; LastCol = $icapTotalCols }
    )
    foreach ($sf in $sheetsToFormat) {
        for ($r = 1; $r -le $sf.LastRow; $r++) {
            for ($c = 1; $c -le $sf.LastCol; $c++) {
                $cell = $sf.Sheet.Cells[$r, $c]
                if ($cell.Value -is [double] -or $cell.Value -is [int]) {
                    if ($c -eq $sf.ExemptCol) { $cell.Style.Numberformat.Format = '#,##0.00' }
                    else { $cell.Style.Numberformat.Format = '#,##0' }
                }
            }
        }
    }
    #endregion

    $pkg.SaveAs([System.IO.FileInfo]::new($OutputFile))
    $pkg.Dispose()
    Write-Host "Report written to $OutputFile"
}

#region Entry point
if (-not $Inputs -or $Inputs.Count -eq 0) { $Inputs = @($ScriptDir) }
if (-not $OutputPath) { $OutputPath = Join-Path $ScriptDir 'ProxySG_Health_Check_Report.xlsx' }

Build-Report -InputPaths $Inputs -OutputFile $OutputPath -FilePattern $Pattern
#endregion
