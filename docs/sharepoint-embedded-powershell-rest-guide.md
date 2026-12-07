# SharePoint Embedded REST walkthrough with PowerShell

This step-by-step guide tests SharePoint Embedded through raw Microsoft Graph
REST calls from PowerShell. It simulates what a backend does: acquire tokens,
then create, list, upload to, and delete containers and files.

It covers both token types the same Entra app registration can use:

| Flow | OAuth grant | Token contains | Acts as |
| --- | --- | --- | --- |
| **App-only** | Client credentials (client ID + secret) | `roles` claim | The application itself, no user |
| **Delegated** | Authorization code + PKCE, redeemed with the client secret | `scp` claim | The signed-in user, through the application |

Both flows run as a **confidential client** (the secret never leaves your
PowerShell session). This matters: SharePoint Embedded **rejects container
creation with tokens from public clients**, including device-code or desktop
flows, so the delegated flow here deliberately uses the authorization code
flow with a client secret.

> **Assumptions.** The container type already exists and is registered in this
> tenant, and you know its owning app. Commands are written for **Windows PowerShell 5.1**
> (`powershell.exe`) and use its built-in cmdlets and .NET Framework APIs.

## Contents

1. [Collect the IDs](#1-collect-the-ids)
2. [Configure the Entra app registration](#2-configure-the-entra-app-registration)
3. [Check the container type registration grants](#3-check-the-container-type-registration-grants)
4. [Prepare the PowerShell session](#4-prepare-the-powershell-session)
5. [Get an app-only access token](#5-get-an-app-only-access-token)
6. [App-only: create, list, upload, delete](#6-app-only-create-list-upload-delete)
7. [Get a delegated access token](#7-get-a-delegated-access-token)
8. [Delegated: create, list, upload, delete](#8-delegated-create-list-upload-delete)
   - [Optional: archive a container and observe Azure costs](#85-optional-archive-a-container-and-observe-azure-costs)
9. [Clean up](#9-clean-up)
10. [Troubleshooting](#10-troubleshooting)

## 1. Collect the IDs

From the SharePoint Embedded VS Code extension or Entra admin center, note:

| Value | Where to find it |
| --- | --- |
| Directory (tenant) ID | Entra admin center > **Overview** |
| Application (client) ID of the owning app | Entra admin center > **App registrations** > your app > **Overview** |
| Container type ID | SharePoint Admin > SharePoint Embedded > Apps > click on App Name -> **SharePoint Embedded app ID** or VS Code extension > container type > **Copy container type ID** |
| Test user (for delegated flow) | A tenant user with a SharePoint/OneDrive license |

All three IDs are GUIDs. Do not use a SharePoint site URL.

## 2. Configure the Entra app registration

Open [Entra admin center](https://entra.microsoft.com) > **Identity** >
**Applications** > **App registrations** > the **owning app** of the container
type. The steps below only add what is missing; the VS Code extension may have
already configured some of them.

### 2.1 Overview

- **Supported account types:** *Accounts in this organizational directory only*
  (single tenant) is enough for this test.
- Confirm an **Enterprise application** (service principal) exists for the app
  in this tenant. *Overview* shows **Managed application in local directory**
  with a link; if it says *Create Service Principal*, select it.

### 2.2 Authentication (needed for the delegated flow)

1. **Add a platform** > **Web**.
2. Redirect URI: `http://localhost`
   Nothing needs to listen on that port. After sign-in, the browser shows a
   "can't connect" page, and you copy the code from its address bar.
3. Leave **Front-channel logout URL** empty.
4. Under **Implicit grant and hybrid flows**, leave **Access tokens** and
   **ID tokens** **unchecked**.
5. Under **Advanced settings**, keep **Allow public client flows** set to **No**.
   The app must stay a confidential client so container creation works.
6. **Save**.

Do not add the redirect under *Single-page application* or *Mobile and desktop
applications*: those are public client platforms and their tokens cannot create
containers.

### 2.3 Certificates & secrets (needed for both flows)

1. **Client secrets** > **New client secret**.
2. Description `spe-powershell-test`, expiry **the shortest available option**.
3. Copy the secret **Value** immediately (not the *Secret ID*). It is shown once.

Use certificates or managed identity for real backends. Never commit the secret
or paste it into tickets, screenshots, or terminal recordings.

### 2.4 API permissions

**Add a permission** > **Microsoft Graph**, and add:

| Type | Permission | Needed for |
| --- | --- | --- |
| Application | `FileStorageContainer.Selected` | App-only container and file calls |
| Application | `FileStorageContainerTypeReg.Selected` | Reading/updating the registration grants (step 3) |
| Delegated | `FileStorageContainer.Selected` | Delegated container and file calls |
| Delegated | `openid`, `profile` | Sign-in (usually already present with `User.Read`) |

Then select **Grant admin consent for &lt;tenant&gt;** and confirm every row shows
**Granted**. Application permissions always need admin consent; granting it
for the delegated permission as well avoids a per-user consent prompt.

> Graph consent only allows the app to *call* SharePoint Embedded APIs.
> Access to containers is also controlled by the **container type
> registration** (step 3). Both layers are required.

### 2.5 Enterprise application (optional checks)

**Enterprise applications** > your app > **Properties**:

- If **Assignment required?** is **Yes**, add the test user under
  **Users and groups**, otherwise delegated sign-in fails with `AADSTS50105`.
- Conditional Access policies apply to the delegated sign-in like any other app.

### 2.6 The resulting app manifest (for review)

In **Manifest**, the relevant parts should look like this (GUIDs abbreviated):

```json
"isFallbackPublicClient": false,
"web": { "redirectUris": ["http://localhost"],
         "implicitGrantSettings": { "enableAccessTokenIssuance": false,
                                    "enableIdTokenIssuance": false } },
"requiredResourceAccess": [{
  "resourceAppId": "00000003-0000-0000-c000-000000000000",
  "resourceAccess": [
    { "id": "<FileStorageContainer.Selected app role>",      "type": "Role"  },
    { "id": "<FileStorageContainerTypeReg.Selected role>",   "type": "Role"  },
    { "id": "<FileStorageContainer.Selected scope>",         "type": "Scope" }
  ]
}]
```

`Role` = application permission, `Scope` = delegated permission.

## 3. Check the container type registration grants

The registration decides **which SharePoint Embedded operations** the app may
perform, separately for app-only (`applicationPermissions`) and delegated
(`delegatedPermissions`) tokens. For this walkthrough the owning app needs at
least:

| Grant | Used in step |
| --- | --- |
| `create` | Create container |
| `read` | List / get containers |
| `write` | Update container metadata; optional archive/unarchive (step 8.5) |
| `delete` | Delete (recycle) and permanently delete a container |
| `readContent`, `writeContent` | List, upload, download, delete files |
| `enumeratePermissions` | List container members (step 8.1) |
| `addPermissions` | Optional: add the test user to an app-only container (step 8.4) |

`full` covers all of these. You verify the grants with PowerShell in
[step 5.3](#53-verify-the-container-type-registration), after the session is set up.

## 4. Prepare the PowerShell session

Start `powershell.exe` and keep the **same session** for all following steps. Paste the
blocks in order. Avoid `Start-Transcript` while secrets or tokens are in memory.

```powershell
$PSVersionTable.PSVersion   # must be 5.1
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$TenantId        = '<tenant-guid>'
$ClientId        = '<owning-app-client-id-guid>'
$ContainerTypeId = '<container-type-guid>'

# Prompted without echo and kept as a SecureString.
$ClientSecret = Read-Host 'Client secret value' -AsSecureString

$parsedGuid = [guid]::Empty
foreach ($id in $TenantId, $ClientId, $ContainerTypeId) {
    if (-not [guid]::TryParse($id, [ref]$parsedGuid)) { throw "Not a GUID: $id" }
}
Add-Type -AssemblyName System.Web   # HttpUtility, used in step 7

$GraphRoot     = 'https://graph.microsoft.com/v1.0'
$TokenEndpoint = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"
```

Define the helpers below. `ConvertTo-PlainText` replaces the
`ConvertFrom-SecureString -AsPlainText` option that is unavailable in 5.1.
Secrets and tokens remain `SecureString` values between requests, but must
briefly become plaintext in memory for HTTP requests and local JWT decoding.
Do not print or log those plaintext values.

`Invoke-Graph` uses an explicit `Authorization` header because 5.1 does not
support `Invoke-RestMethod -Authentication Bearer -Token`. It only sends the bearer token to
`https://graph.microsoft.com/v1.0/`, refuses redirects, and prints Graph's error
body directly to the host on failure, then rethrows the original error. This
avoids relying on PowerShell's formatted error display to show the full body
and keeps diagnostics out of the success pipeline.
`Get-GraphCollection` follows `@odata.nextLink` paging.
`Show-TokenClaims` decodes the JWT payload locally (without validating it) so you can
see whether a token is app-only or delegated; it never sends the token anywhere.

```powershell
function ConvertTo-PlainText {
    param([Parameter(Mandatory)][securestring]$Value)
    [Net.NetworkCredential]::new('', $Value).Password
}

function Invoke-Graph {
    param(
        [Parameter(Mandatory)][string]$Method,
        [Parameter(Mandatory)][string]$Uri,
        [Parameter(Mandatory)][securestring]$Token,
        [object]$Body,
        [string]$InFile,
        [string]$ContentType = 'application/json'
    )
    $target = [uri]$Uri
    if ($target.Scheme -ne 'https' -or $target.Host -ne 'graph.microsoft.com' -or
        -not $target.AbsolutePath.StartsWith('/v1.0/')) {
        throw "Refusing to send the token to a non-Graph v1.0 URL: $Uri"
    }
    $request = @{
        Method             = $Method
        Uri                = $target
        Headers            = @{ Authorization = 'Bearer ' + (ConvertTo-PlainText -Value $Token) }
        MaximumRedirection = 0
        TimeoutSec         = 60
    }
    if ($PSBoundParameters.ContainsKey('Body')) {
        $json = if ($Body -is [string]) { $Body } else { $Body | ConvertTo-Json -Depth 10 }
        $request.Body = [Text.Encoding]::UTF8.GetBytes($json)
        $request.ContentType = "$ContentType; charset=utf-8"
    }
    if ($InFile) {
        $request.InFile = $InFile
        $request.ContentType = $ContentType
    }
    try {
        Invoke-RestMethod @request -ErrorAction Stop
    } catch {
        $errorMessage = $_.Exception.Message
        $errorBody = $_.ErrorDetails.Message
        if (-not $errorBody -and $_.Exception.Response) {
            try {
                $stream = $_.Exception.Response.GetResponseStream()
                if ($stream) {
                    if ($stream.CanSeek) { $stream.Position = 0 }
                    $reader = [IO.StreamReader]::new($stream)
                    try { $errorBody = $reader.ReadToEnd() } finally { $reader.Dispose() }
                }
            } catch {
                Write-Warning "Could not read the Graph error response body: $($_.Exception.Message)"
            }
        }
        Write-Host "Graph $Method $($target.AbsolutePath) failed: $errorMessage" -ForegroundColor Red
        if ($errorBody) {
            Write-Host $errorBody -ForegroundColor Red
        } else {
            Write-Host 'No response body was available.' -ForegroundColor Red
        }
        throw
    } finally {
        $request.Headers.Clear()
    }
}

function Get-GraphCollection {
    param([Parameter(Mandatory)][string]$Uri, [Parameter(Mandatory)][securestring]$Token)
    $items = [System.Collections.Generic.List[object]]::new()
    for ($page = 0; $Uri; $page++) {
        if ($page -ge 100) { throw 'Too many pages.' }
        $response = Invoke-Graph -Method GET -Uri $Uri -Token $Token
        foreach ($item in @($response.value)) { $items.Add($item) }
        $Uri = $response.'@odata.nextLink'
    }
    $items
}

function Show-TokenClaims {
    param([Parameter(Mandatory)][securestring]$Token)
    $payload = (ConvertTo-PlainText -Value $Token).Split('.')[1].Replace('-', '+').Replace('_', '/')
    switch ($payload.Length % 4) { 2 { $payload += '==' } 3 { $payload += '=' } }
    $claims = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($payload)) | ConvertFrom-Json
    [pscustomobject]@{
        Audience   = $claims.aud
        TenantId   = $claims.tid
        AppId      = if ($claims.appid) { $claims.appid } else { $claims.azp }
        User       = $claims.upn
        Roles      = $claims.roles -join ' '
        Scopes     = $claims.scp
        ExpiresUtc = ([datetime]'1970-01-01T00:00:00Z').ToUniversalTime().AddSeconds($claims.exp)
    }
}

# Reused by both flows.
$FilterByType = '?$filter=' + [uri]::EscapeDataString("containerTypeId eq $ContainerTypeId")
```

Create a small local test file:

```powershell
$TestFile = Join-Path ([IO.Path]::GetTempPath()) 'spe-powershell-sample.txt'
"SharePoint Embedded PowerShell sample $(Get-Date -Format o)" | Set-Content -Path $TestFile -Encoding utf8
```

## 5. Get an app-only access token

### 5.1 Client credentials request

`scope` must be `https://graph.microsoft.com/.default`: app-only tokens carry
all *consented application permissions*; you cannot pick individual ones.

```powershell
$tokenResponse = Invoke-RestMethod -Method POST -Uri $TokenEndpoint -MaximumRedirection 0 `
    -ContentType 'application/x-www-form-urlencoded' -Body @{
        client_id     = $ClientId
        client_secret = ConvertTo-PlainText -Value $ClientSecret
        scope         = 'https://graph.microsoft.com/.default'
        grant_type    = 'client_credentials'
    }
$AppToken = ConvertTo-SecureString $tokenResponse.access_token -AsPlainText -Force
Remove-Variable tokenResponse
```

Equivalent raw HTTP request:

```http
POST https://login.microsoftonline.com/{tenant-id}/oauth2/v2.0/token
Content-Type: application/x-www-form-urlencoded

client_id={client-id}&client_secret={secret}&scope=https%3A%2F%2Fgraph.microsoft.com%2F.default&grant_type=client_credentials
```

### 5.2 Inspect the token

```powershell
Show-TokenClaims -Token $AppToken
```

Expected: `Audience` is `https://graph.microsoft.com` (or the Graph app ID
`00000003-0000-0000-c000-000000000000`), `Roles` contains
`FileStorageContainer.Selected` (and `FileStorageContainerTypeReg.Selected`),
`Scopes` and `User` are empty. If `Roles` is empty, admin consent from
step 2.4 is missing; consent changes require a **new** token.

### 5.3 Verify the container type registration

```powershell
Invoke-Graph -Method GET -Token $AppToken `
    -Uri "$GraphRoot/storage/fileStorage/containerTypeRegistrations/$ContainerTypeId/applicationPermissionGrants" |
    Select-Object -ExpandProperty value |
    Format-List appId, applicationPermissions, delegatedPermissions
```

Find the entry whose `appId` equals `$ClientId` and compare it to the table in
[step 3](#3-check-the-container-type-registration-grants).
A `403` here means `FileStorageContainerTypeReg.Selected` is not consented.

If grants are missing, the owning app can set them. **`PUT` replaces the entire
registration**, including grants for other (guest) apps. Only run this on a
dedicated test registration after reviewing the output above, and add any other
existing app entries to the array:

```powershell
$grants = @('create', 'read', 'write', 'delete', 'readContent', 'writeContent', 'enumeratePermissions', 'addPermissions')
$registration = @{
    applicationPermissionGrants = @(
        @{ appId = $ClientId; applicationPermissions = $grants; delegatedPermissions = $grants }
    )
}
Invoke-Graph -Method PUT -Token $AppToken -Body $registration `
    -Uri "$GraphRoot/storage/fileStorage/containerTypeRegistrations/$ContainerTypeId"
```

Registration changes can take **up to one hour** to propagate. Do not retry
container creation in a loop while waiting: failed attempts don't count, but
successful ones do against the trial's five-container limit.

## 6. App-only: create, list, upload, delete

### 6.1 Create a container

```powershell
$newContainer = @{
    displayName     = "ps-apponly-$(Get-Date -Format yyyyMMdd-HHmmss)"
    description     = 'Created by the PowerShell REST walkthrough (app-only)'
    containerTypeId = $ContainerTypeId
}
$AppContainer = Invoke-Graph -Method POST -Token $AppToken -Body $newContainer `
    -Uri "$GraphRoot/storage/fileStorage/containers"
$AppContainer | Format-List id, displayName, containerTypeId, status, createdDateTime
```

Response `201 Created`. The returned `id` starts with `b!` and is also the
**drive ID** used for file operations. `status` may be `inactive`: an inactive
container is activated by the first write (upload below) or explicitly:

```powershell
Invoke-Graph -Method POST -Token $AppToken -Uri "$GraphRoot/storage/fileStorage/containers/$($AppContainer.id)/activate"
```

Activate or upload soon after creating; unused inactive containers may be
removed automatically. An app-only-created container has **no user members**.

### 6.2 List containers of the container type

`$filter=containerTypeId eq ...` is **required** for this endpoint.

```powershell
Get-GraphCollection -Token $AppToken -Uri "$GraphRoot/storage/fileStorage/containers$FilterByType" |
    Format-Table id, displayName, status, createdDateTime
```

Get one container with full details:

```powershell
Invoke-Graph -Method GET -Token $AppToken -Uri "$GraphRoot/storage/fileStorage/containers/$($AppContainer.id)"
```

### 6.3 Upload a file

Simple upload (`PUT .../content`) supports files up to 250 MB and **replaces**
an existing file with the same name. For larger files, use the upload-session
alternative below. Upload sessions are also recommended for files larger than
10 MiB, even when they fit within the simple-upload limit.

```powershell
$fileName = [uri]::EscapeDataString((Split-Path $TestFile -Leaf))
$AppItem = Invoke-Graph -Method PUT -Token $AppToken -InFile $TestFile -ContentType 'text/plain' `
    -Uri "$GraphRoot/drives/$($AppContainer.id)/root:/${fileName}:/content"
$AppItem | Format-List id, name, size, webUrl
```

#### Large files: chunked upload session

Define this helper after the helpers in step 4. It uploads a local file to the
container root and **replaces** an existing file with the same name, just like
the simple upload. It reads only one chunk at a time instead of loading the
whole file into memory.

An [upload session](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0)
uses sequential chunks smaller than 60 MiB. Non-final chunks must be a multiple
of 320 KiB; the helper uses 10 MiB (32 x 320 KiB), with a shorter final chunk
when necessary.

The helper first resolves the root folder's driveItem ID, then creates the
session with the documented
`/drives/{driveId}/items/{parentItemId}:/{fileName}:/createUploadSession` route.
The filename is supplied in the URL. The request body contains only
`item.@microsoft.graph.conflictBehavior = 'replace'`; omit the redundant
`item.name` property. In this walkthrough's tenant, including it caused
`400 invalidRequest`, while the minimal body succeeded. Changing only the
URL from root shorthand to a parent-item ID did not resolve that error.
Both Graph requests go through `Invoke-Graph`. The returned
`uploadUrl` is a **pre-authenticated secret** and can point outside
`graph.microsoft.com`. Do not print, log, or share it, and do not send an
`Authorization` header to it. Chunk requests use HTTPS without redirects;
do not relax `Invoke-Graph`'s URL checks to accommodate them.

```powershell
function Send-GraphLargeFile {
    param(
        [Parameter(Mandatory)][string]$DriveId,
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][securestring]$Token
    )
    $file = Get-Item -LiteralPath $Path -ErrorAction Stop
    if ($file -isnot [IO.FileInfo]) { throw 'Path must refer to a local file.' }
    $stream = [IO.File]::OpenRead($file.FullName)
    try {
        $length = $stream.Length
        if ($length -eq 0) { throw 'Use the simple upload for an empty file.' }
        $root = Invoke-Graph -Method GET -Token $Token -Uri "$GraphRoot/drives/$DriveId/root"
        if (-not $root.id) { throw 'The drive root response did not contain a driveItem ID.' }
        $rootId = [uri]::EscapeDataString($root.id)
        $fileName = [uri]::EscapeDataString($file.Name)
        $session = Invoke-Graph -Method POST -Token $Token -Body @{
            item = @{
                '@microsoft.graph.conflictBehavior' = 'replace'
            }
        } -Uri "$GraphRoot/drives/$DriveId/items/${rootId}:/${fileName}:/createUploadSession"
        $uploadUri = [uri]$session.uploadUrl
        if (-not $uploadUri.IsAbsoluteUri -or $uploadUri.Scheme -ne 'https') {
            throw 'The upload session did not return an absolute HTTPS upload URL.'
        }

        $chunkSize = 10MB
        $offset = [long]0
        while ($offset -lt $length) {
            $count = [int][Math]::Min([long]$chunkSize, $length - $offset)
            $buffer = [byte[]]::new($count)
            $read = 0
            while ($read -lt $count) {
                $n = $stream.Read($buffer, $read, $count - $read)
                if ($n -eq 0) { throw 'The file ended before the expected upload length.' }
                $read += $n
            }
            $end = $offset + $count - 1
            $response = Invoke-WebRequest -UseBasicParsing -Method PUT -Uri $uploadUri `
                -Headers @{ 'Content-Range' = "bytes $offset-$end/$length" } `
                -ContentType 'application/octet-stream' -Body $buffer `
                -MaximumRedirection 0 -TimeoutSec 300 -ErrorAction Stop
            $offset += $count

            if ($offset -lt $length) {
                if ($response.StatusCode -ne 202) {
                    throw "Expected HTTP 202 for an intermediate chunk, got $($response.StatusCode)."
                }
            } else {
                if ($response.StatusCode -notin 200, 201) {
                    throw "Expected HTTP 200 or 201 to complete the upload, got $($response.StatusCode)."
                }
                $item = $response.Content | ConvertFrom-Json -ErrorAction Stop
                if (-not $item.id -or $item.size -ne $length) {
                    throw 'The completed upload did not return a driveItem with the expected size.'
                }
                return $item
            }
        }
    } finally {
        $stream.Dispose()
    }
}
```

`Invoke-WebRequest` sets `Content-Length` from each byte-array body. Intermediate
requests must return `202 Accepted`; the final request must return `200 OK` or
`201 Created` with the completed `driveItem`. The helper returns only that item,
so the list/delete steps below work unchanged.

Select an existing large file; the example does not generate or delete it:

```powershell
$LargeFile = 'C:\Temp\large-file.zip'   # replace with an existing local file
$AppItem = Send-GraphLargeFile -DriveId $AppContainer.id -Path $LargeFile -Token $AppToken
$AppItem | Format-List id, name, size, webUrl
```

This walkthrough stops on any failed chunk; it does not automatically retry or
resume. After resolving the error, rerun the call to start a new session.
Unfinished sessions expire and their temporary data is cleaned up by the
service. Upload sessions support resuming via `GET uploadUrl` and
`nextExpectedRanges`; see the linked API documentation for a resumable client.
Service file-size and storage-quota limits still apply.

### 6.4 List files in the container root

```powershell
Get-GraphCollection -Token $AppToken -Uri "$GraphRoot/drives/$($AppContainer.id)/root/children" |
    Format-Table id, name, size, lastModifiedDateTime
```

For the small text file only (not the large-file ZIP example), optionally
download and print the content. Graph answers with a `302` redirect to a
short-lived, pre-authenticated URL. Read that URL from the item metadata
instead, and **do not** send the bearer token to it:

```powershell
$downloadUrl = (Invoke-Graph -Method GET -Token $AppToken `
    -Uri "$GraphRoot/drives/$($AppContainer.id)/items/$($AppItem.id)").'@microsoft.graph.downloadUrl'
Invoke-RestMethod -Uri $downloadUrl -MaximumRedirection 0
Remove-Variable downloadUrl
```

### 6.5 Delete the file

`204 No Content` on success. The file moves to the container's recycle bin.

```powershell
Invoke-Graph -Method DELETE -Token $AppToken -Uri "$GraphRoot/drives/$($AppContainer.id)/items/$($AppItem.id)"
Get-GraphCollection -Token $AppToken -Uri "$GraphRoot/drives/$($AppContainer.id)/root/children" |
    Format-Table name, size        # file is gone
```

Container deletion is covered in [step 9](#9-clean-up), so you can keep this
container for the optional delegated test in step 8.4.

## 7. Get a delegated access token

The authorization code flow has two legs: the **user** signs in in a browser and
returns a one-time `code`; the **backend** (here: PowerShell, with the client
secret) redeems that code for an access token. PKCE and `state` protect the code.

### 7.1 Build the sign-in URL

Request only the delegated Graph scope you need. Unlike app-only, delegated
requests list individual scopes.

```powershell
function ConvertTo-Base64Url([byte[]]$Bytes) {
    [Convert]::ToBase64String($Bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_')
}

$RedirectUri   = 'http://localhost'
$DelegatedScope = 'openid profile https://graph.microsoft.com/FileStorageContainer.Selected'

$verifierBytes = [byte[]]::new(32)
$rng = [Security.Cryptography.RandomNumberGenerator]::Create()
try { $rng.GetBytes($verifierBytes) } finally { $rng.Dispose() }
$CodeVerifier  = ConvertTo-Base64Url $verifierBytes
$sha256 = [Security.Cryptography.SHA256]::Create()
try {
    $CodeChallenge = ConvertTo-Base64Url ($sha256.ComputeHash([Text.Encoding]::ASCII.GetBytes($CodeVerifier)))
} finally {
    $sha256.Dispose()
}
$State         = [guid]::NewGuid().ToString()

$authorizeQuery = [ordered]@{
    client_id             = $ClientId
    response_type         = 'code'
    redirect_uri          = $RedirectUri
    response_mode         = 'query'
    scope                 = $DelegatedScope
    state                 = $State
    code_challenge        = $CodeChallenge
    code_challenge_method = 'S256'
    prompt                = 'select_account'
}
$AuthorizeUrl = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/authorize?" + (
    ($authorizeQuery.GetEnumerator() | ForEach-Object { "$($_.Key)=$([uri]::EscapeDataString($_.Value))" }) -join '&')

$AuthorizeUrl   # open in a browser (private window recommended) or: Start-Process $AuthorizeUrl
```

### 7.2 Sign in and copy the redirect URL

1. Open the URL and sign in as the **test user**.
2. If prompted, accept the consent screen (not shown when admin consent was granted).
3. The browser lands on `http://localhost/?code=...&state=...` and shows a
   connection error. That is expected.
4. Copy the **full URL** from the address bar within a few minutes; codes are
   short-lived and single-use.

```powershell
$redirected = [uri](Read-Host 'Paste the full redirected URL')
$response   = [System.Web.HttpUtility]::ParseQueryString($redirected.Query)
if ($response['error']) { throw "$($response['error']): $($response['error_description'])" }
if ($response['state'] -ne $State) { throw 'State mismatch: do not use this code.' }
$AuthCode = $response['code']
Remove-Variable redirected, response
```

### 7.3 Redeem the code (confidential client)

```powershell
$tokenResponse = Invoke-RestMethod -Method POST -Uri $TokenEndpoint -MaximumRedirection 0 `
    -ContentType 'application/x-www-form-urlencoded' -Body @{
        client_id     = $ClientId
        client_secret = ConvertTo-PlainText -Value $ClientSecret
        grant_type    = 'authorization_code'
        code          = $AuthCode
        redirect_uri  = $RedirectUri
        code_verifier = $CodeVerifier
        scope         = $DelegatedScope
    }
$UserToken = ConvertTo-SecureString $tokenResponse.access_token -AsPlainText -Force
Remove-Variable tokenResponse, AuthCode, CodeVerifier

Show-TokenClaims -Token $UserToken
```

Expected: `User` is the test user, `Scopes` contains
`FileStorageContainer.Selected`, and `Roles` is empty. The token is valid for
about an hour; repeat 7.1–7.3 for a new one (no refresh token is requested).

## 8. Delegated: create, list, upload, delete

Effective delegated access is the **intersection** of the app's
`delegatedPermissions` in the registration and the **user's role on the
container**. A user only sees containers they are a member of.

### 8.1 Create a container (user becomes Owner)

```powershell
$newContainer = @{
    displayName     = "ps-delegated-$(Get-Date -Format yyyyMMdd-HHmmss)"
    description     = 'Created by the PowerShell REST walkthrough (delegated)'
    containerTypeId = $ContainerTypeId
}
$UserContainer = Invoke-Graph -Method POST -Token $UserToken -Body $newContainer `
    -Uri "$GraphRoot/storage/fileStorage/containers"
$UserContainer | Format-List id, displayName, status

# The signed-in user is the owner.
Get-GraphCollection -Token $UserToken -Uri "$GraphRoot/storage/fileStorage/containers/$($UserContainer.id)/permissions" |
    Format-Table roles, @{ n = 'user'; e = { $_.grantedToV2.user.userPrincipalName } }
```

### 8.2 List containers visible to the user

```powershell
Get-GraphCollection -Token $UserToken -Uri "$GraphRoot/storage/fileStorage/containers$FilterByType" |
    Format-Table id, displayName, createdDateTime
```

Compare with the app-only list from 6.2: the app-only container is **not**
listed for the user unless the user was added to it (8.4). Delegated listing
returns `403` if the user has no provisioned OneDrive.

### 8.3 Upload, list, and delete a file

```powershell
$fileName = [uri]::EscapeDataString((Split-Path $TestFile -Leaf))
$UserItem = Invoke-Graph -Method PUT -Token $UserToken -InFile $TestFile -ContentType 'text/plain' `
    -Uri "$GraphRoot/drives/$($UserContainer.id)/root:/${fileName}:/content"
$UserItem | Format-List id, name, size, @{ n = 'createdBy'; e = { $_.createdBy.user.displayName } }

Get-GraphCollection -Token $UserToken -Uri "$GraphRoot/drives/$($UserContainer.id)/root/children" |
    Format-Table id, name, size

Invoke-Graph -Method DELETE -Token $UserToken -Uri "$GraphRoot/drives/$($UserContainer.id)/items/$($UserItem.id)"
```

Unlike app-only uploads, `createdBy` shows the user, which is useful for audit.

For a large file, define `Send-GraphLargeFile` from
[step 6.3](#large-files-chunked-upload-session) and use this **instead of** the
simple `PUT` above, before running the list/delete commands:

```powershell
$LargeFile = 'C:\Temp\large-file.zip'   # replace with an existing local file
$UserItem = Send-GraphLargeFile -DriveId $UserContainer.id -Path $LargeFile -Token $UserToken
$UserItem | Format-List id, name, size, @{ n = 'createdBy'; e = { $_.createdBy.user.displayName } }
```

### 8.4 Optional: give the user access to the app-only container

An app-only token (with the `addPermissions` grant) can add a user as a
container member. Roles are `reader`, `writer`, `manager`, and `owner`.

```powershell
$userUpn = (Show-TokenClaims -Token $UserToken).User
$member = @{
    roles       = @('writer')
    grantedToV2 = @{ user = @{ userPrincipalName = $userUpn } }
}
Invoke-Graph -Method POST -Token $AppToken -Body $member `
    -Uri "$GraphRoot/storage/fileStorage/containers/$($AppContainer.id)/permissions"

# The user now sees both containers.
Get-GraphCollection -Token $UserToken -Uri "$GraphRoot/storage/fileStorage/containers$FilterByType" |
    Format-Table id, displayName
```

### 8.5 Optional: archive a container and observe Azure costs

The **Archived storage** meter measures storage consumed by archived
containers, not the number of archive requests. This sample reuses the app-only
test container from step 6 and uploads an existing file before archiving it.
Do not use a production container: **archived content is inaccessible until
reactivated**, not merely read-only.

> **Preview and cost warning.** SharePoint Embedded archival currently uses
> Microsoft Graph **beta** and is in preview. Confirm availability in your
> tenant. Use a paid container type with Azure billing configured; a free trial
> does not demonstrate a charged Azure meter. Uploaded data, archived storage,
> and application API calls can incur charges. Agree on a test budget and
> cleanup time before starting.

#### Enable archival on the container type

A SharePoint Embedded Administrator must enable archival. In a **separate
admin PowerShell session**, with the current
`Microsoft.Online.SharePoint.PowerShell` module installed, connect to the
owning tenant and substitute its admin URL and the container type ID:

```powershell
Connect-SPOService -Url 'https://<tenant>-admin.sharepoint.com'
Set-SPOContainerTypeConfiguration -ContainerTypeId '<container-type-guid>' -IsArchiveEnabled $true
```

This setting affects all containers of the type and can take **up to 24 hours**
to propagate to the consuming tenant. See
[Set-SPOContainerTypeConfiguration](https://learn.microsoft.com/en-us/powershell/module/microsoft.online.sharepoint.powershell/set-spocontainertypeconfiguration?view=sharepoint-ps).
Return to the walkthrough session afterward; refresh `$AppToken` using step 5
if it has expired.

The owning app needs `FileStorageContainer.Selected` application permission
and the container type's `write` grant (`full` also covers it). A delegated
caller instead needs the delegated permission, the delegated `write` grant,
and the container's `Owner` or `PrincipalOwner` role.

#### Archive the test data and verify the state

Define this narrowly scoped beta helper. `Invoke-Graph` intentionally accepts
only v1.0 URLs; leave its checks and `$GraphRoot` unchanged. The new helper
constructs its own Graph URL and permits only archive, unarchive, and archive
status requests, with no redirects.

```powershell
function Invoke-ContainerArchive {
    param(
        [Parameter(Mandatory)][string]$ContainerId,
        [Parameter(Mandatory)][securestring]$Token,
        [Parameter(Mandatory)][ValidateSet('archive', 'unarchive', 'status')][string]$Action
    )
    $id = [uri]::EscapeDataString($ContainerId)
    $uri = "https://graph.microsoft.com/beta/storage/fileStorage/containers/$id"
    $method = 'POST'
    if ($Action -eq 'status') {
        $method = 'GET'
        $uri += '?$select=id,displayName,status,archivalDetails'
    } else {
        $uri += "/$Action"
    }
    $request = @{
        Method             = $method
        Uri                = $uri
        Headers            = @{ Authorization = 'Bearer ' + (ConvertTo-PlainText -Value $Token) }
        MaximumRedirection = 0
        TimeoutSec         = 60
    }
    try {
        Invoke-RestMethod @request -ErrorAction Stop
    } catch {
        Write-Host "Container $Action failed: $($_.Exception.Message)" -ForegroundColor Red
        if ($_.ErrorDetails.Message) { Write-Host $_.ErrorDetails.Message -ForegroundColor Red }
        throw
    } finally {
        $request.Headers.Clear()
    }
}
```

Use the still-existing `$AppContainer` from step 6. Define
`Send-GraphLargeFile` from step 6.3 if necessary. The earlier file-delete step
may already have removed the payload, so upload it again here. Choose an
existing test file of an agreed size; an empty or tiny container might not
produce a visibly rounded cost. The local file is not deleted by this sample.

```powershell
$ArchiveContainerId = $AppContainer.id
$ArchiveFile = 'C:\Temp\large-file.zip'   # replace with an existing test file
$ArchiveItem = Send-GraphLargeFile -DriveId $ArchiveContainerId -Path $ArchiveFile -Token $AppToken
$ArchiveItem | Format-List id, name, size

# Stop other uploads, edits, and background processing for this container first.
$ArchiveRequestedUtc = [datetime]::UtcNow
Invoke-ContainerArchive -ContainerId $ArchiveContainerId -Token $AppToken -Action archive

$ArchiveState = Invoke-ContainerArchive -ContainerId $ArchiveContainerId -Token $AppToken -Action status
$ArchiveState | ConvertTo-Json -Depth 5
$ArchiveRequestedUtc
```

Archive returns `204 No Content`. Check
`archivalDetails.archiveStatus` for `recentlyArchived` or `fullyArchived`,
and `archivalDetails.archivedDateTime` for the archive timestamp. Repeat the
**status query only** if the state has not appeared yet; don't repeatedly
submit archive requests. The ordinary container `status` property alone is
not evidence of archival.

#### Find the Archived storage meter in Azure

1. **Leave the data archived** while it accrues usage and billing data is
   ingested. Do not immediately unarchive or run step 9. Cost reporting is not
   real-time, and the archive response does not guarantee an immediate cost
   entry or a particular charge.
2. Open **Azure portal > Cost Management + Billing > Cost analysis** at the
   subscription linked to the container type's billing profile. Standard
   billing charges the owning/developer tenant; pass-through billing charges
   the consuming tenant.
3. Select a date range covering `$ArchiveRequestedUtc`, group or filter by
   **Meter**, and look for **Archived storage** under SharePoint Embedded.
   If available, use app, tenant, or container type dimensions to narrow the
   results. Review usage quantities or exported cost details as well as
   rounded cost totals.
4. If the meter is missing, verify paid billing, the subscription/date range,
   archived state, retained data size, and billing ingestion delay before
   archiving more containers. Deleting files or moving a container to the
   recycle bin is **not** the archive operation.

See [billing meters](https://learn.microsoft.com/en-us/sharepoint/dev/embedded/reference/billing-meters)
and [monitor usage, billing, and cost](https://learn.microsoft.com/en-us/sharepoint/dev/embedded/admin/monitor-usage-billing-cost).

#### Reactivate after observing the meter

Run this **only when the billing observation is finished**, refreshing the
token first if necessary:

```powershell
Invoke-ContainerArchive -ContainerId $ArchiveContainerId -Token $AppToken -Action unarchive
$ArchiveState = Invoke-ContainerArchive -ContainerId $ArchiveContainerId -Token $AppToken -Action status
$ArchiveState | ConvertTo-Json -Depth 5
```

Unarchive returns `202 Accepted`, not a guarantee of completed reactivation.
Repeat the status query until archival details are cleared and the container
is active before resuming file operations or proceeding to step 9.
Reactivation is immediate within the first seven days after archival; later,
it can take up to 24 hours. Review current pricing before reactivation.
Do not confuse `unarchive` with restoring a deleted container from the recycle
bin. Step 9 then deletes and purges the same `$AppContainer`, including the
archive-test upload.

## 9. Clean up

A trial container type allows **five containers including recycled ones**, so
recycle **and** permanently delete test containers. Container deletion needs
the `delete` grant; delegated deletion also requires the user to be the
container **owner**. Only delete the containers created in this walkthrough.
If you ran step 8.5, finish the cost observation and reactivate the app-only
container before running this cleanup.

```powershell
# 1. Recycle (204 No Content). The container moves to the deleted containers list.
Invoke-Graph -Method DELETE -Token $UserToken -Uri "$GraphRoot/storage/fileStorage/containers/$($UserContainer.id)"
Invoke-Graph -Method DELETE -Token $AppToken  -Uri "$GraphRoot/storage/fileStorage/containers/$($AppContainer.id)"

# 2. Inspect recycled containers of this type.
Get-GraphCollection -Token $AppToken -Uri "$GraphRoot/storage/fileStorage/deletedContainers$FilterByType" |
    Format-Table id, displayName

# 3. Permanently delete (204 No Content). This cannot be undone.
foreach ($id in $UserContainer.id, $AppContainer.id) {
    Invoke-Graph -Method DELETE -Token $AppToken -Uri "$GraphRoot/storage/fileStorage/deletedContainers/$id"
}
```

To restore instead of purging, call
`POST $GraphRoot/storage/fileStorage/deletedContainers/{id}/restore`.

Finally, clear secrets, tokens, and the test file, then delete the client
secret in Entra (**Certificates & secrets**) if it was created only for this test:

```powershell
Remove-Variable ClientSecret, AppToken, UserToken -ErrorAction SilentlyContinue
Remove-Item $TestFile -ErrorAction SilentlyContinue
```

## 10. Troubleshooting

| Symptom | Likely cause |
| --- | --- |
| `A parameter cannot be found` for `Authentication`, `Token`, or `AsPlainText` on `ConvertFrom-SecureString` | A PowerShell 7 snippet was mixed in; use the helpers in step 4 and rerun the dependent steps. |
| `Could not create SSL/TLS secure channel` | Run the TLS 1.2 setup in step 4; also check Windows/.NET updates and any HTTPS-inspecting proxy. Do not disable certificate validation. |
| `AADSTS7000215` invalid client secret | Copied the *Secret ID* instead of the *Value*, or the secret expired. |
| `AADSTS50011` redirect URI mismatch | `http://localhost` not registered under the **Web** platform, or a trailing `/` differs. |
| `AADSTS65001` consent required | Delegated permission not consented; grant admin consent (step 2.4). |
| `AADSTS50105` user not assigned | Enterprise app has *Assignment required* on; assign the user (step 2.5). |
| `AADSTS700016` / `AADSTS90002` | Wrong client ID or tenant ID. |
| Token `Roles` empty (app-only) | Application permission added but admin consent not granted; request a new token after consenting. |
| `401 Unauthorized` from Graph | Token expired (about one hour) or wrong audience; request a new token. |
| `403` on create/list/upload | Missing container type registration grant (step 5.3), or registration change not yet propagated (up to one hour). |
| `403` on delegated create only | Token from a public client flow; use the Web platform + client secret flow in step 7. |
| `403` on delegated list | User has no OneDrive provisioned or no license. |
| `403` on delegated file/container calls | User isn't a member of that container (step 8.4). |
| `400` on container list | `$filter=containerTypeId eq ...` missing. |
| Simple upload fails for a file larger than 250 MB | Use `Send-GraphLargeFile` in step 6.3 to upload through an upload session. |
| `400 invalidRequest` when creating an upload session | Redefine `Send-GraphLargeFile` from step 6.3. It puts the filename in the URL and sends only `{"item":{"@microsoft.graph.conflictBehavior":"replace"}}`, omitting the redundant `item.name` field that failed in this walkthrough's tenant. Changing the URL alone did not fix that failure. If it persists, retain the Graph error body and request ID for diagnosis; no chunks have been sent yet. |
| `409 nameAlreadyExists`: a file with the same name is currently being uploaded | An unfinished upload session can reserve the filename, even with `replace`. Cancel that session using `DELETE` to its original secret `uploadUrl` over HTTPS without Authorization or redirects, or wait for it to expire before retrying. Do not print or share the URL. |
| Chunk upload fails with `401` or `416` | Do not send the Graph bearer token to `uploadUrl` (`401`). A range might already have been received (`416`); this helper stops rather than retrying blindly. Rerun to start a new session, or implement status-based resume as described in the upload-session API reference. |
| Create fails on trial | Five-container limit reached (active + recycled); purge with step 9. |
| Archive fails or Archived storage is missing in Azure costs | See step 8.5: archival is a beta/preview feature, requires container-type enablement (allow up to 24 hours), app write access, and an owner role for delegated callers. For cost visibility, also check paid billing, archived state, stored data, billing scope, and ingestion delay. |
| `Refusing to send the token...` | `Invoke-Graph` blocked a non-Graph URL by design. |
| Graph error body is missing or shortened in the error display | Redefine `Invoke-Graph` using step 4. It prints the body separately before rethrowing the original error. To inspect the latest error without the default error formatting, use `$Error[0].Exception.Message` and `$Error[0].ErrorDetails.Message`. A response body is not always available, for example on a connection failure. |

## References

- [Invoke-RestMethod (Windows PowerShell 5.1)](https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.utility/invoke-restmethod?view=powershell-5.1)
- [Configure authentication and authorization](https://learn.microsoft.com/en-us/sharepoint/dev/embedded/build/configure-authentication-authorization)
- [Register application permissions](https://learn.microsoft.com/en-us/sharepoint/dev/embedded/build/register-application-permissions)
- [Create and manage containers](https://learn.microsoft.com/en-us/sharepoint/dev/embedded/build/create-manage-containers)
- [Upload, download, and manage files](https://learn.microsoft.com/en-us/sharepoint/dev/embedded/build/manage-files)
- [Upload large files with an upload session](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0)
- [Archive and restore containers (preview)](https://learn.microsoft.com/en-us/sharepoint/dev/embedded/build/archive-restore-containers)
- [SharePoint Embedded billing meters](https://learn.microsoft.com/en-us/sharepoint/dev/embedded/reference/billing-meters)
- [Monitor usage, billing, and cost](https://learn.microsoft.com/en-us/sharepoint/dev/embedded/admin/monitor-usage-billing-cost)
- [Client credentials flow](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-client-creds-grant-flow)
- [Authorization code flow](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-auth-code-flow)
- Graph API reference: [create](https://learn.microsoft.com/en-us/graph/api/filestoragecontainer-post?view=graph-rest-1.0),
  [list](https://learn.microsoft.com/en-us/graph/api/filestorage-list-containers?view=graph-rest-1.0),
  [activate](https://learn.microsoft.com/en-us/graph/api/filestoragecontainer-activate?view=graph-rest-1.0),
  [archive (beta)](https://learn.microsoft.com/en-us/graph/api/filestoragecontainer-archive?view=graph-rest-beta),
  [unarchive (beta)](https://learn.microsoft.com/en-us/graph/api/filestoragecontainer-unarchive?view=graph-rest-beta),
  [delete](https://learn.microsoft.com/en-us/graph/api/filestorage-delete-containers?view=graph-rest-1.0),
  [purge deleted container](https://learn.microsoft.com/en-us/graph/api/filestorage-delete-deletedcontainers?view=graph-rest-1.0),
  [upload](https://learn.microsoft.com/en-us/graph/api/driveitem-put-content?view=graph-rest-1.0)
