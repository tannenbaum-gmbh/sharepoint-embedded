# Run with: pwsh -NoProfile -File test/powershell-upload.test.ps1
$ErrorActionPreference = 'Stop'
$guide = Get-Content -LiteralPath (Join-Path $PSScriptRoot '../docs/sharepoint-embedded-powershell-rest-guide.md') -Raw
foreach ($functionName in @('ConvertTo-PlainText', 'Invoke-Graph', 'Send-GraphLargeFile')) {
    $helper = [regex]::Match($guide, "(?ms)^function $functionName \{.*?^\}")
    if (-not $helper.Success) { throw "$functionName not found in the guide." }
    Invoke-Expression $helper.Value
}

$GraphRoot = 'https://graph.microsoft.com/v1.0'
$testToken = ConvertTo-SecureString 'test-token' -AsPlainText -Force
$script:calls = [Collections.Generic.List[object]]::new()
$script:chunks = [Collections.Generic.List[object]]::new()
$script:rootId = 'root-item-id'
$script:expectedBytes = $null

function Invoke-RestMethod {
    param($Method, $Uri, $Headers, $MaximumRedirection, $TimeoutSec, $Body,
        $ContentType, $ErrorAction)
    if ($Headers.Authorization -ne 'Bearer test-token' -or $MaximumRedirection -ne 0) {
        throw 'Graph authentication or redirect protection was not preserved.'
    }
    $script:calls.Add(@{ Method = $Method; Uri = $Uri; Body = $Body })
    if ($Method -eq 'GET') { return @{ id = $script:rootId } }
    if ($Method -ne 'POST') { throw "Unexpected Graph method: $Method" }
    if ($Uri -ne "$GraphRoot/drives/test-drive/items/root-item-id:/a%20%23%25%20file.pptx:/createUploadSession") {
        throw "Unexpected session URL: $Uri"
    }
    if ($Body -isnot [byte[]] -or $ContentType -ne 'application/json; charset=utf-8') {
        throw 'Session body must be UTF-8 JSON.'
    }
    $json = [Text.Encoding]::UTF8.GetString($Body) | ConvertFrom-Json
    if ($json.item.'@microsoft.graph.conflictBehavior' -ne 'replace' -or
        $json.item.PSObject.Properties['name']) {
        throw 'Session must use the minimal replace body without redundant item.name.'
    }
    return @{ uploadUrl = 'https://upload.example.test/session' }
}

function Invoke-WebRequest {
    param([switch]$UseBasicParsing, $Method, $Uri, $Headers, $ContentType, $Body,
        $MaximumRedirection, $TimeoutSec, $ErrorAction)
    if ($Method -ne 'PUT' -or $Uri -ne 'https://upload.example.test/session' -or
        $Headers.ContainsKey('Authorization') -or $MaximumRedirection -ne 0) {
        throw 'Unsafe chunk request.'
    }
    $offset = $script:chunks.Count * 10MB
    $count = [Math]::Min(10MB, $script:expectedBytes.Length - $offset)
    $end = $offset + $count - 1
    if ($Headers['Content-Range'] -ne "bytes $offset-$end/$($script:expectedBytes.Length)" -or
        $Body -isnot [byte[]] -or $Body.Length -ne $count) {
        throw 'Incorrect chunk range or body length.'
    }
    for ($i = 0; $i -lt $count; $i++) {
        if ($Body[$i] -ne $script:expectedBytes[$offset + $i]) {
            throw "Incorrect byte at offset $($offset + $i)."
        }
    }
    $script:chunks.Add($Headers['Content-Range'])
    if ($end + 1 -lt $script:expectedBytes.Length) {
        return @{ StatusCode = 202; Content = '{"nextExpectedRanges":["10485760-"]}' }
    }
    return @{
        StatusCode = 201
        Content = (@{ id = 'completed-item'; size = $script:expectedBytes.Length } | ConvertTo-Json)
    }
}

$directory = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
$null = New-Item -ItemType Directory -Path $directory
$path = Join-Path $directory 'a #% file.pptx'
try {
    foreach ($size in @(17, (10MB + 37))) {
        $script:calls.Clear()
        $script:chunks.Clear()
        $script:expectedBytes = [byte[]]::new($size)
        [Random]::new(42).NextBytes($script:expectedBytes)
        [IO.File]::WriteAllBytes($path, $script:expectedBytes)
        $item = Send-GraphLargeFile -DriveId 'test-drive' -Path $path -Token $testToken
        if ($script:calls.Count -ne 2 -or $script:calls[0].Method -ne 'GET' -or
            $script:calls[0].Uri -ne "$GraphRoot/drives/test-drive/root" -or
            $script:chunks.Count -ne [Math]::Ceiling($size / 10MB) -or
            $item.id -ne 'completed-item' -or $item.size -ne $size) {
            throw "Upload failed for size $size."
        }
    }

    $script:rootId = $null
    $script:calls.Clear()
    $script:chunks.Clear()
    $failed = $false
    try {
        Send-GraphLargeFile -DriveId 'test-drive' -Path $path -Token $testToken
    } catch {
        if ($_.Exception.Message -ne 'The drive root response did not contain a driveItem ID.') { throw }
        $failed = $true
    }
    if (-not $failed -or $script:calls.Count -ne 1 -or $script:chunks.Count -ne 0) {
        throw 'Missing root ID must stop the upload before session creation.'
    }
    Write-Output 'PASS: serialized session body, single chunk, multiple chunks, encoded filename, and missing root ID.'
} finally {
    Remove-Item -LiteralPath $path -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $directory
}
