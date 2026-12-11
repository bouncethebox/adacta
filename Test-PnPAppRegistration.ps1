#Requires -Version 7.4
<#
.SYNOPSIS
    Smoke-tests a PnP PowerShell app registration after provisioning.

.DESCRIPTION
    Reads pnp-app.json written by New-PnPAppRegistration.ps1 (or takes -ClientId etc.
    directly) and runs these checks, printing PASS/FAIL for each:

      1. Certificate is in the store and not expired         (AppOnly)
      2. Connect-PnPOnline to -SiteUrl
      3. Read the site (Get-PnPWeb)
      4. List the site's lists (Get-PnPList)
      5. SharePoint token carries the expected roles/scopes
      6. Graph token carries the expected roles/scopes
      7. Graph call (users?$top=1 for AppOnly, /me for Interactive)
      8. Tenant admin access (Get-PnPTenant)                 (skip with -SkipTenantAdmin)

    Exits with code 1 if any check fails, so it can be used in a pipeline.

.EXAMPLE
    .\Test-PnPAppRegistration.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Intranet

.EXAMPLE
    # On another machine, using the exported .pfx instead of the cert store
    .\Test-PnPAppRegistration.ps1 -SiteUrl https://contoso.sharepoint.com -ClientId <guid> `
        -Tenant contoso.onmicrosoft.com -CertificatePath .\PnPApp\PnP.pfx
#>
[CmdletBinding()]
param(
    # Any site the app should reach, e.g. https://contoso.sharepoint.com/sites/Intranet
    [Parameter(Mandatory)]
    [string]$SiteUrl,

    [string]$ConfigPath = (Join-Path $PSScriptRoot 'PnPApp\pnp-app.json'),

    # Overrides for values in the config file
    [string]$ClientId,
    [string]$Tenant,
    [string]$Thumbprint,
    [ValidateSet('AppOnly', 'Interactive')]
    [string]$Mode,
    [ValidateSet('Production', 'USGovernment', 'USGovernmentHigh', 'USGovernmentDoD', 'China')]
    [string]$AzureEnvironment,

    # Use a .pfx file instead of the certificate store (AppOnly)
    [string]$CertificatePath,
    [securestring]$CertificatePassword,

    # Skip the SharePoint admin center check
    [switch]$SkipTenantAdmin
)

$ErrorActionPreference = 'Stop'

# --- Load settings -----------------------------------------------------------
$config = @{}
if (Test-Path $ConfigPath) {
    $json = Get-Content $ConfigPath -Raw | ConvertFrom-Json
    $json.PSObject.Properties | ForEach-Object { $config[$_.Name] = $_.Value }
    Write-Host "Loaded settings from $ConfigPath" -ForegroundColor Cyan
}
if (-not $ClientId)         { $ClientId = $config.ClientId }
if (-not $Tenant)           { $Tenant = $config.Tenant }
if (-not $Thumbprint)       { $Thumbprint = $config.Thumbprint }
if (-not $Mode)             { $Mode = $config.Mode ?? 'AppOnly' }
if (-not $AzureEnvironment) { $AzureEnvironment = $config.AzureEnvironment ?? 'Production' }

if (-not $ClientId) { throw "No ClientId. Pass -ClientId or point -ConfigPath at pnp-app.json." }
if ($Mode -eq 'AppOnly') {
    if (-not $Tenant) { throw "AppOnly needs -Tenant (e.g. contoso.onmicrosoft.com)." }
    if (-not $Thumbprint -and -not $CertificatePath) { throw "AppOnly needs -Thumbprint or -CertificatePath." }
}

Import-Module PnP.PowerShell
$SiteUrl = $SiteUrl.TrimEnd('/')
$siteUri = [uri]$SiteUrl
$adminUrl = "https://$($siteUri.Host -replace '^([^.]+)\.', '$1-admin.')"

Write-Host "Testing app $ClientId ($Mode, $AzureEnvironment) against $SiteUrl" -ForegroundColor Cyan
Write-Host ''

# --- Helpers -----------------------------------------------------------------
$results = [System.Collections.Generic.List[object]]::new()

function Invoke-Check {
    param([string]$Name, [scriptblock]$Script)
    Write-Host "  $Name ... " -NoNewline
    try {
        $detail = & $Script
        $results.Add([pscustomobject]@{ Check = $Name; Result = 'PASS'; Detail = "$detail" })
        Write-Host 'PASS' -ForegroundColor Green
    }
    catch {
        $results.Add([pscustomobject]@{ Check = $Name; Result = 'FAIL'; Detail = $_.Exception.Message })
        Write-Host 'FAIL' -ForegroundColor Red
    }
}

function Add-Skip {
    param([string]$Name, [string]$Reason)
    $results.Add([pscustomobject]@{ Check = $Name; Result = 'SKIP'; Detail = $Reason })
    Write-Host "  $Name ... " -NoNewline; Write-Host 'SKIP' -ForegroundColor DarkGray
}

function ConvertFrom-Jwt {
    param([string]$Token)
    $payload = $Token.Split('.')[1].Replace('-', '+').Replace('_', '/')
    switch ($payload.Length % 4) { 2 { $payload += '==' } 3 { $payload += '=' } }
    [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($payload)) | ConvertFrom-Json
}

function Get-TokenPermissions {
    param([string]$Resource, $Connection)
    $token = Get-PnPAccessToken -ResourceTypeName $Resource -Connection $Connection
    if ($token -isnot [string]) { $token = "$token" }
    $claims = ConvertFrom-Jwt $token
    if ($claims.appid -and $claims.appid -ne $ClientId -and $claims.azp -ne $ClientId) {
        throw "Token was issued to $($claims.appid ?? $claims.azp), not $ClientId"
    }
    $perms = if ($claims.roles) { $claims.roles } elseif ($claims.scp) { $claims.scp -split ' ' } else { @() }
    if (-not $perms) { throw "Token has no roles or scopes. Admin consent probably was not granted." }
    ($perms | Sort-Object) -join ', '
}

function Get-ConnectParams {
    param([string]$Url)
    $p = @{ Url = $Url; ClientId = $ClientId; AzureEnvironment = $AzureEnvironment; ReturnConnection = $true }
    if ($Tenant) { $p.Tenant = $Tenant }
    if ($Mode -eq 'AppOnly') {
        if ($CertificatePath) {
            $p.CertificatePath = $CertificatePath
            if ($CertificatePassword) { $p.CertificatePassword = $CertificatePassword }
        }
        else { $p.Thumbprint = $Thumbprint }
    }
    else { $p.Interactive = $true }
    $p
}

# --- Checks ------------------------------------------------------------------
if ($Mode -eq 'AppOnly' -and -not $CertificatePath) {
    Invoke-Check 'Certificate in CurrentUser\My' {
        $cert = Get-Item "Cert:\CurrentUser\My\$Thumbprint" -ErrorAction SilentlyContinue
        if (-not $cert) { throw "Thumbprint $Thumbprint not found in Cert:\CurrentUser\My" }
        if (-not $cert.HasPrivateKey) { throw 'Certificate has no private key' }
        $days = [int]($cert.NotAfter - (Get-Date)).TotalDays
        if ($days -le 0) { throw "Certificate expired $($cert.NotAfter.ToString('yyyy-MM-dd'))" }
        "Expires $($cert.NotAfter.ToString('yyyy-MM-dd')) ($days days)"
    }
}

$conn = $null
Invoke-Check 'Connect-PnPOnline' {
    $p = Get-ConnectParams $SiteUrl
    $script:conn = Connect-PnPOnline @p
    if (-not $script:conn) { throw 'No connection returned' }
    "Connected to $SiteUrl"
}

if ($conn) {
    Invoke-Check 'Read site (Get-PnPWeb)' {
        $web = Get-PnPWeb -Connection $conn
        "Title: $($web.Title)"
    }

    Invoke-Check 'List lists (Get-PnPList)' {
        $lists = Get-PnPList -Connection $conn
        "$(@($lists).Count) lists"
    }

    Invoke-Check 'SharePoint token permissions' { Get-TokenPermissions -Resource SharePoint -Connection $conn }
    Invoke-Check 'Graph token permissions'      { Get-TokenPermissions -Resource Graph -Connection $conn }

    Invoke-Check 'Graph call' {
        if ($Mode -eq 'AppOnly') {
            $r = Invoke-PnPGraphMethod -Url 'v1.0/users?$top=1&$select=id' -Connection $conn
            "users?`$top=1 returned $(@($r.value).Count) item(s)"
        }
        else {
            $r = Invoke-PnPGraphMethod -Url 'v1.0/me?$select=displayName' -Connection $conn
            "Signed in as $($r.displayName)"
        }
    }
}
else {
    'Read site (Get-PnPWeb)', 'List lists (Get-PnPList)', 'SharePoint token permissions',
    'Graph token permissions', 'Graph call' | ForEach-Object { Add-Skip $_ 'Not connected' }
}

if ($SkipTenantAdmin) {
    Add-Skip 'Tenant admin (Get-PnPTenant)' '-SkipTenantAdmin'
}
else {
    Invoke-Check 'Tenant admin (Get-PnPTenant)' {
        $p = Get-ConnectParams $adminUrl
        $adminConn = Connect-PnPOnline @p
        $t = Get-PnPTenant -Connection $adminConn
        "$adminUrl SharingCapability: $($t.SharingCapability)"
    }
}

# --- Summary -----------------------------------------------------------------
Write-Host ''
$results | Format-Table -AutoSize -Wrap

$failed = @($results | Where-Object Result -eq 'FAIL').Count
if ($failed) {
    Write-Host "$failed check(s) failed." -ForegroundColor Red
    exit 1
}
Write-Host 'All checks passed.' -ForegroundColor Green
exit 0
