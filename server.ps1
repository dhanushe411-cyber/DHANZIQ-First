param(
    [int]$Port = 8080
)

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Web

$RootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$DatabaseDir = Join-Path $RootDir "database"
if (-not (Test-Path $DatabaseDir)) {
    New-Item -ItemType Directory -Path $DatabaseDir | Out-Null
}

$DbFile = Join-Path $DatabaseDir "dhanziq_database.json"
$ExcelFile = Join-Path $DatabaseDir "DHANZIQ_Customers.xlsx"
$CsvFile = Join-Path $DatabaseDir "DHANZIQ_Customers.csv"

function Initialize-Database {
    if (-not (Test-Path $DbFile)) {
        $initial = @{
            customers = @()
            inquiries = @()
        }
        $initial | ConvertTo-Json -Depth 6 | Set-Content -Path $DbFile -Encoding UTF8
    }
}

function Read-Database {
    Initialize-Database
    $raw = Get-Content -Path $DbFile -Raw -Encoding UTF8
    if ([string]::IsNullOrWhiteSpace($raw)) {
        return [PSCustomObject]@{ customers = @(); inquiries = @() }
    }
    $data = $raw | ConvertFrom-Json
    if ($null -eq $data.customers) { $data | Add-Member -NotePropertyName customers -NotePropertyValue @() -Force }
    if ($null -eq $data.inquiries) { $data | Add-Member -NotePropertyName inquiries -NotePropertyValue @() -Force }
    return $data
}

function Save-Database($db) {
    # Ensure arrays remain arrays even with 0 or 1 item
    $payload = [PSCustomObject]@{
        customers = @($db.customers)
        inquiries = @($db.inquiries)
    }
    $payload | ConvertTo-Json -Depth 6 | Set-Content -Path $DbFile -Encoding UTF8
    Export-DatabaseToCsv $payload
    Export-DatabaseToXlsx $payload
}

function Escape-Xml([string]$value) {
    if ($null -eq $value) { return "" }
    return [System.Security.SecurityElement]::Escape($value)
}

function Get-ExcelColumnName([int]$colIndex) {
    $name = ""
    $dividend = $colIndex
    while ($dividend -gt 0) {
        $modulo = ($dividend - 1) % 26
        $name = [char](65 + $modulo) + $name
        $dividend = [math]::Floor(($dividend - $modulo) / 26)
    }
    return $name
}

function Build-WorksheetXml($headers, $rows) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    [void]$sb.Append('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>')
    [void]$sb.Append('<cols>')
    for ($c = 1; $c -le $headers.Count; $c++) {
        [void]$sb.Append("<col min=`"$c`" max=`"$c`" width=`"22`" customWidth=`"1`"/>")
    }
    [void]$sb.Append('</cols>')
    [void]$sb.Append('<sheetData>')

    # Header row (style s="1" bold)
    [void]$sb.Append('<row r="1">')
    for ($c = 0; $c -lt $headers.Count; $c++) {
        $ref = (Get-ExcelColumnName ($c + 1)) + "1"
        $val = Escape-Xml ([string]$headers[$c])
        [void]$sb.Append("<c r=`"$ref`" t=`"inlineStr`" s=`"1`"><is><t>$val</t></is></c>")
    }
    [void]$sb.Append('</row>')

    # Data rows
    for ($r = 0; $r -lt $rows.Count; $r++) {
        $rowNum = $r + 2
        [void]$sb.Append("<row r=`"$rowNum`">")
        $rowValues = $rows[$r]
        for ($c = 0; $c -lt $headers.Count; $c++) {
            $ref = (Get-ExcelColumnName ($c + 1)) + "$rowNum"
            $cellVal = ""
            if ($c -lt $rowValues.Count -and $null -ne $rowValues[$c]) {
                $cellVal = [string]$rowValues[$c]
            }
            $escaped = Escape-Xml $cellVal
            [void]$sb.Append("<c r=`"$ref`" t=`"inlineStr`"><is><t>$escaped</t></is></c>")
        }
        [void]$sb.Append('</row>')
    }

    [void]$sb.Append('</sheetData></worksheet>')
    return $sb.ToString()
}

function Add-ZipTextEntry($archive, [string]$entryPath, [string]$content) {
    $entry = $archive.CreateEntry($entryPath, [System.IO.Compression.CompressionLevel]::Optimal)
    $writer = New-Object System.IO.StreamWriter($entry.Open(), (New-Object System.Text.UTF8Encoding($false)))
    try {
        $writer.Write($content)
    } finally {
        $writer.Dispose()
    }
}

function Export-DatabaseToCsv($db) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("Customer Code,Name,Age,Phone Number,Address,Registered At")
    foreach ($c in @($db.customers)) {
        $fields = @(
            $c.id,
            $c.name,
            $c.age,
            $c.phone,
            $c.address,
            $c.createdAt
        ) | ForEach-Object {
            $s = if ($null -eq $_) { "" } else { ([string]$_).Replace('"', '""') }
            "`"$s`""
        }
        $lines.Add(($fields -join ","))
    }
    $lines | Set-Content -Path $CsvFile -Encoding UTF8
}

function Export-DatabaseToXlsx($db) {
    $tempFile = "$ExcelFile.tmp"
    if (Test-Path $tempFile) { Remove-Item $tempFile -Force }

    $customerHeaders = @("Customer ID", "Name", "Age", "Phone Number", "Address", "Registered At")
    $customerRows = @()
    foreach ($c in @($db.customers)) {
        $customerRows += ,@(
            $c.id,
            $c.name,
            $c.age,
            $c.phone,
            $c.address,
            $c.createdAt
        )
    }

    $inquiryHeaders = @("Inquiry ID", "Customer Name", "Phone Number", "Selected Websites", "Platform", "Notes", "Sent To Gmail", "Submitted At")
    $inquiryRows = @()
    foreach ($inq in @($db.inquiries)) {
        $services = if ($inq.services -is [System.Array]) { ($inq.services -join ", ") } else { [string]$inq.services }
        $inquiryRows += ,@(
            $inq.id,
            $inq.customerName,
            $inq.phone,
            $services,
            $inq.platform,
            $inq.notes,
            $inq.sentTo,
            $inq.createdAt
        )
    }

    $contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        '</Types>'

    $rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        '</Relationships>'

    $workbookXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets>' +
        '<sheet name="Customers" sheetId="1" r:id="rId1"/>' +
        '<sheet name="Website_Inquiries" sheetId="2" r:id="rId2"/>' +
        '</sheets>' +
        '</workbook>'

    $workbookRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        '</Relationships>'

    $stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<fonts count="2">' +
        '<font><sz val="11"/><name val="Calibri"/></font>' +
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>' +
        '</fonts>' +
        '<fills count="3">' +
        '<fill><patternFill patternType="none"/></fill>' +
        '<fill><patternFill patternType="gray125"/></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1E293B"/><bgColor indexed="64"/></patternFill></fill>' +
        '</fills>' +
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        '<cellXfs count="2">' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
        '</cellXfs>' +
        '</styleSheet>'

    $sheet1Xml = Build-WorksheetXml $customerHeaders $customerRows
    $sheet2Xml = Build-WorksheetXml $inquiryHeaders $inquiryRows

    $fs = New-Object System.IO.FileStream($tempFile, [System.IO.FileMode]::Create)
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        Add-ZipTextEntry $zip "[Content_Types].xml" $contentTypes
        Add-ZipTextEntry $zip "_rels/.rels" $rootRels
        Add-ZipTextEntry $zip "xl/workbook.xml" $workbookXml
        Add-ZipTextEntry $zip "xl/_rels/workbook.xml.rels" $workbookRels
        Add-ZipTextEntry $zip "xl/styles.xml" $stylesXml
        Add-ZipTextEntry $zip "xl/worksheets/sheet1.xml" $sheet1Xml
        Add-ZipTextEntry $zip "xl/worksheets/sheet2.xml" $sheet2Xml
    } finally {
        $zip.Dispose()
        $fs.Dispose()
    }

    if (Test-Path $ExcelFile) { Remove-Item $ExcelFile -Force }
    Move-Item -Path $tempFile -Destination $ExcelFile -Force
}

function Send-TcpHttpResponse($stream, [int]$statusCode, [string]$statusText, [string]$contentType, [byte[]]$bodyBytes, [hashtable]$extraHeaders = @{}) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("HTTP/1.1 $statusCode $statusText`r`n")
    [void]$sb.Append("Content-Type: $contentType`r`n")
    [void]$sb.Append("Content-Length: $($bodyBytes.Length)`r`n")
    [void]$sb.Append("Access-Control-Allow-Origin: *`r`n")
    [void]$sb.Append("Access-Control-Allow-Methods: GET, POST, DELETE, OPTIONS`r`n")
    [void]$sb.Append("Access-Control-Allow-Headers: Content-Type`r`n")
    [void]$sb.Append("Connection: close`r`n")
    foreach ($k in $extraHeaders.Keys) {
        [void]$sb.Append("${k}: $($extraHeaders[$k])`r`n")
    }
    [void]$sb.Append("`r`n")

    $headerBytes = [System.Text.Encoding]::ASCII.GetBytes($sb.ToString())
    $stream.Write($headerBytes, 0, $headerBytes.Length)
    if ($bodyBytes.Length -gt 0) {
        $stream.Write($bodyBytes, 0, $bodyBytes.Length)
    }
    $stream.Flush()
}

function Send-JsonResponse($stream, [int]$statusCode, $data) {
    $statusText = switch ($statusCode) {
        200 { "OK" }
        201 { "Created" }
        400 { "Bad Request" }
        403 { "Forbidden" }
        404 { "Not Found" }
        default { "Internal Server Error" }
    }
    $json = $data | ConvertTo-Json -Depth 6
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    Send-TcpHttpResponse $stream $statusCode $statusText "application/json; charset=utf-8" $bytes
}

function Read-HttpRequest($stream) {
    $buffer = New-Object byte[] 65536
    $ms = New-Object System.IO.MemoryStream
    $headerEndIdx = -1

    while ($true) {
        $read = $stream.Read($buffer, 0, $buffer.Length)
        if ($read -le 0) { break }
        $ms.Write($buffer, 0, $read)
        $arr = $ms.ToArray()
        $text = [System.Text.Encoding]::ASCII.GetString($arr)
        $headerEndIdx = $text.IndexOf("`r`n`r`n")
        if ($headerEndIdx -ge 0) { break }
    }

    if ($headerEndIdx -lt 0) { return $null }

    $allBytes = $ms.ToArray()
    $headerText = [System.Text.Encoding]::ASCII.GetString($allBytes, 0, $headerEndIdx)
    $headerLines = $headerText -split "`r`n"
    $requestLine = $headerLines[0] -split " "
    if ($requestLine.Count -lt 2) { return $null }

    $method = $requestLine[0].ToUpperInvariant()
    $rawTarget = $requestLine[1]
    $path = ($rawTarget -split "\?")[0]

    $contentLength = 0
    foreach ($line in $headerLines[1..($headerLines.Count - 1)]) {
        if ($line -match "^Content-Length:\s*(\d+)$") {
            $contentLength = [int]$Matches[1]
        }
    }

    $bodyStart = $headerEndIdx + 4
    $bodyBytes = New-Object System.Collections.Generic.List[byte]
    if ($allBytes.Length -gt $bodyStart) {
        for ($i = $bodyStart; $i -lt $allBytes.Length; $i++) {
            [void]$bodyBytes.Add($allBytes[$i])
        }
    }

    while ($bodyBytes.Count -lt $contentLength) {
        $remaining = $contentLength - $bodyBytes.Count
        $read = $stream.Read($buffer, 0, [Math]::Min($buffer.Length, $remaining))
        if ($read -le 0) { break }
        for ($i = 0; $i -lt $read; $i++) {
            [void]$bodyBytes.Add($buffer[$i])
        }
    }

    $bodyString = if ($bodyBytes.Count -gt 0) {
        [System.Text.Encoding]::UTF8.GetString($bodyBytes.ToArray())
    } else {
        ""
    }

    return [PSCustomObject]@{
        Method = $method
        Path   = $path
        Body   = $bodyString
    }
}

function Get-MimeType([string]$path) {
    switch ([System.IO.Path]::GetExtension($path).ToLowerInvariant()) {
        ".html" { return "text/html; charset=utf-8" }
        ".css"  { return "text/css; charset=utf-8" }
        ".js"   { return "application/javascript; charset=utf-8" }
        ".json" { return "application/json; charset=utf-8" }
        ".svg"  { return "image/svg+xml" }
        ".png"  { return "image/png" }
        ".jpg"  { return "image/jpeg" }
        ".ico"  { return "image/x-icon" }
        ".xlsx" { return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }
        ".csv"  { return "text/csv; charset=utf-8" }
        default { return "application/octet-stream" }
    }
}

# Initialize DB and Excel files on startup
$initDb = Read-Database
Save-Database $initDb

$listener = [System.Net.Sockets.TcpListener]::Create($Port)
$listener.Start()

Write-Host "================================================="
Write-Host " DHANZIQ Server running at http://localhost:$Port/"
Write-Host " Database JSON : $DbFile"
Write-Host " Excel Sheet   : $ExcelFile"
Write-Host " CSV Export    : $CsvFile"
Write-Host " Press Ctrl+C to stop."
Write-Host "================================================="

try {
    while ($true) {
        $client = $listener.AcceptTcpClient()
        $client.ReceiveTimeout = 5000
        try {
            $stream = $client.GetStream()
            $req = Read-HttpRequest $stream
            if ($null -eq $req) {
                $client.Close()
                continue
            }

            $method = $req.Method
            $path = $req.Path

            if ($method -eq "OPTIONS") {
                Send-JsonResponse $stream 200 @{ ok = $true }
                continue
            }

            try {
                if ($path -eq "/api/health" -and $method -eq "GET") {
                    $db = Read-Database
                    Send-JsonResponse $stream 200 @{
                        ok = $true
                        company = "DHANZIQ"
                        customerCount = @($db.customers).Count
                        inquiryCount = @($db.inquiries).Count
                        excelPath = $ExcelFile
                    }
                    continue
                }

                if ($path -eq "/api/customers" -and $method -eq "GET") {
                    $db = Read-Database
                    Send-JsonResponse $stream 200 @{
                        ok = $true
                        customers = @($db.customers)
                        excelPath = $ExcelFile
                    }
                    continue
                }

                if ($path -eq "/api/customers" -and $method -eq "POST") {
                    $payload = $req.Body | ConvertFrom-Json
                    $name = ([string]$payload.name).Trim()
                    $ageStr = ([string]$payload.age).Trim()
                    $phone = ([string]$payload.phone).Trim()
                    $address = ([string]$payload.address).Trim()

                    $parsedAge = 0
                    if ([string]::IsNullOrWhiteSpace($name) -or -not [int]::TryParse($ageStr, [ref]$parsedAge) -or [string]::IsNullOrWhiteSpace($phone) -or [string]::IsNullOrWhiteSpace($address)) {
                        Send-JsonResponse $stream 400 @{ ok = $false; error = "Valid Name, Age, Phone Number, and Address are required." }
                        continue
                    }

                    $db = Read-Database
                    $newCustomer = [PSCustomObject]@{
                        id        = "DZQ-" + (Get-Date -Format "yyyyMMddHHmmss") + "-" + (Get-Random -Minimum 100 -Maximum 999)
                        name      = $name
                        age       = $parsedAge
                        phone     = $phone
                        address   = $address
                        createdAt = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                    }

                    $list = New-Object System.Collections.ArrayList
                    foreach ($item in @($db.customers)) { [void]$list.Add($item) }
                    [void]$list.Add($newCustomer)
                    $db.customers = $list.ToArray()
                    Save-Database $db

                    Send-JsonResponse $stream 201 @{
                        ok = $true
                        customer = $newCustomer
                        totalCustomers = $db.customers.Count
                        excelPath = $ExcelFile
                    }
                    continue
                }

                if ($path -eq "/api/inquiries" -and $method -eq "GET") {
                    $db = Read-Database
                    Send-JsonResponse $stream 200 @{
                        ok = $true
                        inquiries = @($db.inquiries)
                    }
                    continue
                }

                if ($path -eq "/api/inquiries" -and $method -eq "POST") {
                    $payload = $req.Body | ConvertFrom-Json
                    $db = Read-Database
                    $newInquiry = [PSCustomObject]@{
                        id           = "INQ-" + (Get-Date -Format "yyyyMMddHHmmss") + "-" + (Get-Random -Minimum 100 -Maximum 999)
                        customerName = ([string]$payload.customerName).Trim()
                        phone        = ([string]$payload.phone).Trim()
                        services     = @($payload.services)
                        platform     = if ([string]::IsNullOrWhiteSpace($payload.platform)) { "Mobile & Laptop" } else { [string]$payload.platform }
                        notes        = ([string]$payload.notes).Trim()
                        sentTo       = "dhanushe311@gmail.com"
                        createdAt    = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                    }

                    $list = New-Object System.Collections.ArrayList
                    foreach ($item in @($db.inquiries)) { [void]$list.Add($item) }
                    [void]$list.Add($newInquiry)
                    $db.inquiries = $list.ToArray()
                    Save-Database $db

                    Send-JsonResponse $stream 201 @{
                        ok = $true
                        inquiry = $newInquiry
                        excelPath = $ExcelFile
                    }
                    continue
                }

                if ($path -eq "/api/export-excel" -and $method -eq "GET") {
                    $db = Read-Database
                    Save-Database $db
                    $bytes = [System.IO.File]::ReadAllBytes($ExcelFile)
                    Send-TcpHttpResponse $stream 200 "OK" "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" $bytes @{
                        "Content-Disposition" = "attachment; filename=`"DHANZIQ_Customers.xlsx`""
                    }
                    continue
                }

                if ($path -eq "/api/export-csv" -and $method -eq "GET") {
                    $db = Read-Database
                    Save-Database $db
                    $bytes = [System.IO.File]::ReadAllBytes($CsvFile)
                    Send-TcpHttpResponse $stream 200 "OK" "text/csv; charset=utf-8" $bytes @{
                        "Content-Disposition" = "attachment; filename=`"DHANZIQ_Customers.csv`""
                    }
                    continue
                }

                # Static file serving
                $relPath = $path.TrimStart("/")
                if ([string]::IsNullOrWhiteSpace($relPath)) { $relPath = "index.html" }
                $relPath = $relPath.Replace("/", [System.IO.Path]::DirectorySeparatorChar)
                $fullPath = [System.IO.Path]::GetFullPath((Join-Path $RootDir $relPath))

                if (-not $fullPath.StartsWith($RootDir, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $forbiddenBytes = [System.Text.Encoding]::UTF8.GetBytes("403 - Forbidden")
                    Send-TcpHttpResponse $stream 403 "Forbidden" "text/plain; charset=utf-8" $forbiddenBytes
                    continue
                }

                if (-not (Test-Path $fullPath -PathType Leaf)) {
                    $notFoundBytes = [System.Text.Encoding]::UTF8.GetBytes("404 - File Not Found")
                    Send-TcpHttpResponse $stream 404 "Not Found" "text/plain; charset=utf-8" $notFoundBytes
                    continue
                }

                $fileBytes = [System.IO.File]::ReadAllBytes($fullPath)
                Send-TcpHttpResponse $stream 200 "OK" (Get-MimeType $fullPath) $fileBytes
            } catch {
                Send-JsonResponse $stream 500 @{ ok = $false; error = $_.Exception.Message }
            }
        } finally {
            $client.Close()
        }
    }
} finally {
    $listener.Stop()
}
