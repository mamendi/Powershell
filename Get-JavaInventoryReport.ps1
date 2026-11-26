<#
.SYNOPSIS
    Inventories Java (JDK/JRE) on Windows Servers from a CSV list, builds an HTML
    report and emails it. Read-only: nothing is installed or changed on the servers.

.DESCRIPTION
    For each server (checked in parallel over PowerShell remoting) the script finds Java from:
      - the Uninstall registry keys (64-bit and 32-bit)
      - common vendor install folders (Oracle, Eclipse Adoptium/Temurin, Microsoft
        OpenJDK, Amazon Corretto, Azul Zulu)
      - JAVA_HOME and the machine PATH
      - any extra folders you pass in -ExtraScanPaths (e.g. app folders with bundled Java)
    It reads the version and vendor from java.exe, so unregistered "copied in" Java shows up.

    Optionally compares each install to an approved baseline per major version
    (Compliant / Outdated / Unapproved).

    Windows PowerShell 5.1 compatible.

.PARAMETER CsvPath
    CSV of servers. Uses the column named by -ComputerColumn, or auto-detects
    ComputerName / Name / Server / Hostname / FQDN.

.PARAMETER ApprovedVersions
    Optional hashtable: major version -> minimum approved version.
    e.g. @{ '8' = '8.0.4710'; '17' = '17.0.17'; '21' = '21.0.9' }
    Majors not in the table are flagged Unapproved.

.EXAMPLE
    .\Get-JavaInventoryReport.ps1 -CsvPath .\servers.csv -NoEmail

.EXAMPLE
    .\Get-JavaInventoryReport.ps1 -CsvPath .\servers.csv `
        -ApprovedVersions @{ '8'='8.0.4710'; '17'='17.0.17'; '21'='21.0.9' } `
        -SmtpServer smtp-relay.example.org -From javareport@example.org `
        -To 'cloudops@example.org','security@example.org'
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateScript({ Test-Path $_ })][string]$CsvPath,
    [string]$ComputerColumn,
    [hashtable]$ApprovedVersions,
    [string[]]$ExtraScanPaths = @(),
    [int]$ThrottleLimit = 32,
    [string]$OutputFolder = '.\Reports',

    # Email
    [switch]$NoEmail,
    [string]$SmtpServer,
    [int]$SmtpPort = 25,
    [switch]$UseSsl,
    [pscredential]$SmtpCredential,
    [string]$From,
    [string[]]$To,
    [string]$Subject = "Java Inventory Report - $(Get-Date -Format 'yyyy-MM-dd')"
)

$ErrorActionPreference = 'Stop'

if (-not $NoEmail -and (-not $SmtpServer -or -not $From -or -not $To)) {
    throw 'To send email, supply -SmtpServer, -From and -To (or use -NoEmail).'
}

# ---------------- Load server list ----------------
$rows = Import-Csv -Path $CsvPath
if (-not $rows) { throw "No rows in $CsvPath" }
if (-not $ComputerColumn) {
    $cols = $rows[0].PSObject.Properties.Name
    $ComputerColumn = 'ComputerName', 'Name', 'Server', 'ServerName', 'Hostname', 'FQDN', 'DNSHostName' |
        Where-Object { $cols -contains $_ } | Select-Object -First 1
    if (-not $ComputerColumn) { throw "Can't find a server column in $CsvPath. Columns: $($cols -join ', '). Use -ComputerColumn." }
}
$servers = $rows | ForEach-Object { "$($_.$ComputerColumn)".Trim() } |
    Where-Object { $_ } | Sort-Object -Unique
Write-Host "Scanning $($servers.Count) servers (column '$ComputerColumn')..."

# ---------------- Runs on each server ----------------
$remote = {
    param([string[]]$ExtraPaths)
    $ErrorActionPreference = 'SilentlyContinue'

    # 1. Candidate java.exe files
    $exes = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)

    $rootPatterns = @(
        "$env:ProgramFiles\Java", "${env:ProgramFiles(x86)}\Java",
        "$env:ProgramFiles\Eclipse Adoptium", "$env:ProgramFiles\Eclipse Foundation",
        "$env:ProgramFiles\AdoptOpenJDK", "$env:ProgramFiles\Microsoft\jdk-*",
        "$env:ProgramFiles\Amazon Corretto", "$env:ProgramFiles\Zulu",
        "$env:ProgramFiles\RedHat", "$env:ProgramFiles\OpenJDK"
    ) + $ExtraPaths
    foreach ($root in (Get-Item -Path $rootPatterns)) {
        Get-ChildItem -Path $root.FullName -Filter java.exe -Recurse -Depth 4 -File |
            ForEach-Object { [void]$exes.Add($_.FullName) }
    }
    $javaHome = [Environment]::GetEnvironmentVariable('JAVA_HOME', 'Machine')
    if ($javaHome -and (Test-Path "$javaHome\bin\java.exe")) { [void]$exes.Add((Resolve-Path "$javaHome\bin\java.exe").Path) }
    foreach ($p in ([Environment]::GetEnvironmentVariable('Path', 'Machine') -split ';')) {
        if ($p -and (Test-Path (Join-Path $p 'java.exe'))) {
            $full = (Resolve-Path (Join-Path $p 'java.exe')).Path
            # Skip Oracle's javapath shim; it points at a real install found elsewhere
            if ($full -notmatch '\\Oracle\\Java\\javapath') { [void]$exes.Add($full) }
        }
    }

    # 2. Collapse to Java home folders (drop JDK 8's nested \jre)
    $homes = $exes | ForEach-Object { Split-Path (Split-Path $_ -Parent) -Parent } |
        Select-Object -Unique | Sort-Object { $_.Length }
    $kept = @()
    foreach ($h in $homes) {
        if (-not ($kept | Where-Object { $h.StartsWith($_ + '\', [StringComparison]::OrdinalIgnoreCase) })) { $kept += $h }
    }

    # 3. Registry entries
    $keys = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
    $reg = @(Get-ItemProperty $keys | Where-Object {
        $_.DisplayName -match 'Java|JDK|JRE|OpenJDK|Temurin|Corretto|Zulu' -and
        $_.DisplayName -notmatch 'Auto Updater|JavaScript|Documentation|Java Update' -and
        $_.DisplayVersion
    })
    $matchedReg = @()

    # 4. One row per install folder
    foreach ($h in $kept) {
        $exe  = Join-Path $h 'bin\java.exe'
        $vi   = (Get-Item $exe).VersionInfo
        $ver  = if ($vi.FileVersion) { $vi.FileVersion } else { $vi.ProductVersion }
        $r    = $reg | Where-Object { $_.InstallLocation -and $_.InstallLocation.TrimEnd('\') -ieq $h.TrimEnd('\') } |
                Select-Object -First 1
        if ($r) { $matchedReg += $r.PSChildName }
        [pscustomobject]@{
            Computer = $env:COMPUTERNAME
            Product  = if ($r) { $r.DisplayName } else { $vi.ProductName }
            Vendor   = $vi.CompanyName
            Version  = ($ver -replace '[^\d\.].*$', '')
            Path     = $h
            Source   = if ($r) { 'Registry+File' } else { 'File only (unregistered)' }
        }
    }

    # 5. Registry entries whose files weren't found (often Oracle installs with no InstallLocation)
    foreach ($r in ($reg | Where-Object { $matchedReg -notcontains $_.PSChildName })) {
        [pscustomobject]@{
            Computer = $env:COMPUTERNAME
            Product  = $r.DisplayName
            Vendor   = $r.Publisher
            Version  = $r.DisplayVersion
            Path     = $r.InstallLocation
            Source   = 'Registry only'
        }
    }

    # Marker so servers with no Java still show up in the report
    if (-not $kept -and -not $reg) {
        [pscustomobject]@{ Computer = $env:COMPUTERNAME; Product = '(no Java found)'; Vendor = ''; Version = ''; Path = ''; Source = '' }
    }
}

$results = Invoke-Command -ComputerName $servers -ScriptBlock $remote -ArgumentList (, $ExtraScanPaths) `
    -ThrottleLimit $ThrottleLimit -ErrorAction SilentlyContinue -ErrorVariable remoteErr

# ---------------- Classify ----------------
function ConvertTo-Ver([string]$v) {
    $o = $null
    if ([version]::TryParse(($v -replace '[^\d\.]', '').Trim('.'), [ref]$o)) { $o } else { $null }
}
function Get-Major([string]$v) {
    $p = $v -split '\.'
    if ($p[0] -eq '1' -and $p.Count -gt 1) { $p[1] } else { $p[0] }   # 1.8.x -> 8
}

$report = foreach ($r in $results) {
    $major = if ($r.Version) { Get-Major $r.Version } else { '' }
    $status = 'Info'; $detail = ''
    if ($r.Product -eq '(no Java found)') { $status = 'No Java' }
    elseif ($ApprovedVersions) {
        $ver = ConvertTo-Ver $r.Version
        if (-not $ApprovedVersions.ContainsKey($major)) {
            $status = 'Unapproved'; $detail = "Java $major is not in the approved list"
        } elseif ($ver -and $ver -ge (ConvertTo-Ver $ApprovedVersions[$major])) {
            $status = 'Compliant'
        } else {
            $status = 'Outdated'; $detail = "Minimum approved: $($ApprovedVersions[$major])"
        }
    }
    [pscustomobject]@{
        Computer = $r.PSComputerName; Status = $status; Product = $r.Product; Vendor = $r.Vendor
        Major = $major; Version = $r.Version; Path = $r.Path; Source = $r.Source; Detail = $detail
    }
}
$report = @($report) + @(foreach ($e in $remoteErr) {
    [pscustomobject]@{
        Computer = "$($e.TargetObject)"; Status = 'Unreachable'; Product = ''; Vendor = ''; Major = ''
        Version = ''; Path = ''; Source = ''; Detail = ($e.Exception.Message -split "`n")[0]
    }
})

$order  = @{ 'Unreachable' = 0; 'Outdated' = 1; 'Unapproved' = 2; 'Info' = 3; 'Compliant' = 4; 'No Java' = 5 }
$report = $report | Sort-Object @{ e = { $order[$_.Status] } }, Computer, Version

# ---------------- Build HTML ----------------
New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
$stamp    = Get-Date -Format 'yyyyMMdd_HHmm'
$htmlPath = Join-Path $OutputFolder "JavaInventory_$stamp.html"
$csvOut   = Join-Path $OutputFolder "JavaInventory_$stamp.csv"
$report | Export-Csv -Path $csvOut -NoTypeInformation

function E([object]$s) { [System.Net.WebUtility]::HtmlEncode("$s") }
$colors = @{
    'Unreachable' = '#6b7280'; 'Outdated' = '#b91c1c'; 'Unapproved' = '#c2410c'
    'Compliant' = '#15803d'; 'Info' = '#1d4ed8'; 'No Java' = '#4b5563'
}

$installs     = @($report | Where-Object { $_.Status -notin 'Unreachable', 'No Java' })
$unreachable  = @($report | Where-Object Status -eq 'Unreachable').Count
$withJava     = @($installs | Select-Object -ExpandProperty Computer -Unique).Count
$statusCounts = $report | Group-Object Status

$cell  = 'style="border:1px solid #d1d5db;padding:6px 8px;font-size:12px;vertical-align:top"'
$hcell = 'style="border:1px solid #d1d5db;padding:6px 8px;font-size:12px;background:#1f2937;color:#ffffff;text-align:left"'
$sb = New-Object System.Text.StringBuilder
[void]$sb.Append(@"
<html><head><meta charset="utf-8"></head>
<body style="font-family:Segoe UI,Arial,sans-serif;color:#111827">
<h2 style="margin-bottom:4px">Java Inventory Report</h2>
<div style="font-size:12px;color:#4b5563">Generated $(E (Get-Date -Format 'yyyy-MM-dd HH:mm')) from $(E $env:COMPUTERNAME) &middot; Source list: $(E (Split-Path $CsvPath -Leaf))</div>
<table style="border-collapse:collapse;margin:14px 0"><tr>
<td $cell><b>Servers in list</b><br>$($servers.Count)</td>
<td $cell><b>Reachable</b><br>$($servers.Count - $unreachable)</td>
<td $cell><b>Unreachable</b><br>$unreachable</td>
<td $cell><b>Servers with Java</b><br>$withJava</td>
<td $cell><b>Java installs found</b><br>$($installs.Count)</td>
"@)
foreach ($g in $statusCounts) {
    [void]$sb.Append("<td $cell><b style=`"color:$($colors[$g.Name])`">$(E $g.Name)</b><br>$($g.Count)</td>")
}
[void]$sb.Append('</tr></table>')

if ($ApprovedVersions) {
    $base = ($ApprovedVersions.GetEnumerator() | Sort-Object { [int]$_.Key } |
        ForEach-Object { "Java $($_.Key) &ge; $(E $_.Value)" }) -join ' &middot; '
    [void]$sb.Append("<div style=`"font-size:12px;margin-bottom:10px`"><b>Approved baseline:</b> $base</div>")
}

# Versions found across the environment
[void]$sb.Append("<h3 style=`"margin:16px 0 6px`">Versions in the environment</h3><table style=`"border-collapse:collapse`">")
[void]$sb.Append("<tr><th $hcell>Product</th><th $hcell>Version</th><th $hcell>Servers</th></tr>")
foreach ($g in ($installs | Group-Object Product, Version | Sort-Object Count -Descending)) {
    $f = $g.Group[0]
    $n = @($g.Group | Select-Object -ExpandProperty Computer -Unique).Count
    [void]$sb.Append("<tr><td $cell>$(E $f.Product)</td><td $cell>$(E $f.Version)</td><td $cell>$n</td></tr>")
}
[void]$sb.Append('</table>')

# Detail
[void]$sb.Append("<h3 style=`"margin:16px 0 6px`">Detail by server</h3><table style=`"border-collapse:collapse`">")
[void]$sb.Append("<tr><th $hcell>Server</th><th $hcell>Status</th><th $hcell>Product</th><th $hcell>Vendor</th><th $hcell>Version</th><th $hcell>Path</th><th $hcell>Source</th><th $hcell>Detail</th></tr>")
foreach ($r in $report) {
    $c = $colors[$r.Status]
    [void]$sb.Append("<tr><td $cell>$(E $r.Computer)</td><td $cell><b style=`"color:$c`">$(E $r.Status)</b></td><td $cell>$(E $r.Product)</td><td $cell>$(E $r.Vendor)</td><td $cell>$(E $r.Version)</td><td $cell>$(E $r.Path)</td><td $cell>$(E $r.Source)</td><td $cell>$(E $r.Detail)</td></tr>")
}
[void]$sb.Append('</table><p style="font-size:11px;color:#6b7280">Full data attached as CSV.</p></body></html>')

$html = $sb.ToString()
$html | Out-File -FilePath $htmlPath -Encoding utf8
Write-Host "HTML report: $htmlPath"
Write-Host "CSV report:  $csvOut"
$statusCounts | Format-Table Count, Name -AutoSize

# ---------------- Email ----------------
if (-not $NoEmail) {
    $mail = @{
        SmtpServer  = $SmtpServer; Port = $SmtpPort; From = $From; To = $To
        Subject     = $Subject; Body = $html; BodyAsHtml = $true; Attachments = $csvOut
        UseSsl      = $UseSsl.IsPresent; Encoding = [System.Text.Encoding]::UTF8
    }
    if ($SmtpCredential) { $mail.Credential = $SmtpCredential }
    Send-MailMessage @mail -WarningAction SilentlyContinue
    Write-Host "Emailed to $($To -join ', ')"
}
