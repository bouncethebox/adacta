#Requires -Version 7.4
<#
.SYNOPSIS
    Creates an Entra ID app registration for PnP PowerShell.

.DESCRIPTION
    Since September 2024 PnP PowerShell no longer ships a shared multi-tenant app,
    so every tenant needs its own app registration.

    Mode AppOnly (default)
        Uses Register-PnPEntraIDApp. Creates a self-signed certificate, uploads it to
        the app, installs it in Cert:\CurrentUser\My, and grants APPLICATION permissions.
        Use this for unattended scripts and scheduled jobs.

    Mode Interactive
        Uses Register-PnPEntraIDAppForInteractiveLogin. Creates a public-client app with
        DELEGATED permissions only (you sign in as yourself). No certificate.

    Both modes open a browser to sign in and then prompt for admin consent, so run this
    as a Global Admin, or as an Application Admin with a Global/Privileged Role Admin
    available to grant consent.

    Writes pnp-app.json to -OutPath so Test-PnPAppRegistration.ps1 can pick it up.

.EXAMPLE
    .\New-PnPAppRegistration.ps1 -Tenant contoso.onmicrosoft.com

.EXAMPLE
    .\New-PnPAppRegistration.ps1 -Tenant contoso.onmicrosoft.com -Mode Interactive -ApplicationName "PnP PowerShell (Interactive)"

.EXAMPLE
    # GCC High / DoD tenants
    .\New-PnPAppRegistration.ps1 -Tenant contoso.onmicrosoft.us -AzureEnvironment USGovernmentHigh
#>
[CmdletBinding()]
param(
    # Tenant domain, e.g. contoso.onmicrosoft.com
    [Parameter(Mandatory)]
    [string]$Tenant,

    [string]$ApplicationName = 'PnP PowerShell',

    [ValidateSet('AppOnly', 'Interactive')]
    [string]$Mode = 'AppOnly',

    # Commercial and GCC (Moderate) = Production. GCC High = USGovernmentHigh. DoD = USGovernmentDoD.
    [ValidateSet('Production', 'USGovernment', 'USGovernmentHigh', 'USGovernmentDoD', 'China')]
    [string]$AzureEnvironment = 'Production',

    # --- AppOnly permissions (application) ---
    [string[]]$SharePointApplicationPermissions = @('Sites.FullControl.All'),
    [string[]]$GraphApplicationPermissions = @('Sites.Read.All', 'User.Read.All', 'Group.Read.All'),

    # --- Interactive permissions (delegated) ---
    [string[]]$SharePointDelegatePermissions = @('AllSites.FullControl'),
    [string[]]$GraphDelegatePermissions = @('User.Read', 'Group.Read.All'),

    # Certificate lifetime (AppOnly only)
    [ValidateRange(1, 30)]
    [int]$ValidYears = 1,

    # Optional password for the exported .pfx (AppOnly only)
    [securestring]$CertificatePassword,

    # Where the .pfx/.cer and pnp-app.json go
    [string]$OutPath = (Join-Path $PSScriptRoot 'PnPApp'),

    # Use device code sign-in instead of a browser pop-up
    [switch]$DeviceLogin
)

$ErrorActionPreference = 'Stop'

# --- Module check (does not auto-install) -----------------------------------
$module = Get-Module PnP.PowerShell -ListAvailable | Sort-Object Version -Descending | Select-Object -First 1
if (-not $module) {
    throw "PnP.PowerShell is not installed. Run: Install-Module PnP.PowerShell -Scope CurrentUser"
}
Import-Module PnP.PowerShell -RequiredVersion $module.Version
Write-Host "Using PnP.PowerShell $($module.Version)" -ForegroundColor Cyan

if (-not (Test-Path $OutPath)) { New-Item -ItemType Directory -Path $OutPath | Out-Null }

# Results come back as a hashtable or a PSObject depending on version; read either.
function Get-ResultValue {
    param($Object, [string[]]$Names)
    foreach ($name in $Names) {
        if ($Object -is [System.Collections.IDictionary]) {
            if ($Object.Contains($name) -and $Object[$name]) { return $Object[$name] }
        }
        else {
            $prop = $Object.PSObject.Properties[$name]
            if ($prop -and $prop.Value) { return $prop.Value }
        }
    }
}

$common = @{
    ApplicationName  = $ApplicationName
    Tenant           = $Tenant
    AzureEnvironment = $AzureEnvironment
}
if ($DeviceLogin) { $common.DeviceLogin = $true } else { $common.Interactive = $true }

Write-Host "Registering '$ApplicationName' in $Tenant ($Mode, $AzureEnvironment)..." -ForegroundColor Cyan
Write-Host "Sign in when prompted, then grant admin consent in the browser." -ForegroundColor Yellow

if ($Mode -eq 'AppOnly') {
    $params = $common + @{
        Store                            = 'CurrentUser'
        OutPath                          = $OutPath
        ValidYears                       = $ValidYears
        SharePointApplicationPermissions = $SharePointApplicationPermissions
        GraphApplicationPermissions      = $GraphApplicationPermissions
    }
    if ($CertificatePassword) { $params.CertificatePassword = $CertificatePassword }

    $result = Register-PnPEntraIDApp @params
}
else {
    $params = $common + @{
        SharePointDelegatePermissions = $SharePointDelegatePermissions
        GraphDelegatePermissions      = $GraphDelegatePermissions
    }
    $result = Register-PnPEntraIDAppForInteractiveLogin @params
}

if (-not $result) { throw "Registration returned no result. Check the output above for errors." }

$clientId = Get-ResultValue $result 'AzureAppId/ClientId', 'ClientId', 'AppId'
if (-not $clientId) {
    $result | Format-List | Out-String | Write-Host
    throw "Could not read the client ID from the registration result (shown above)."
}

$config = [ordered]@{
    ApplicationName  = $ApplicationName
    Tenant           = $Tenant
    ClientId         = $clientId
    Mode             = $Mode
    AzureEnvironment = $AzureEnvironment
    CreatedOn        = (Get-Date).ToString('o')
}

if ($Mode -eq 'AppOnly') {
    $config.Thumbprint = Get-ResultValue $result 'Certificate Thumbprint', 'Thumbprint'
    $config.PfxFile    = Get-ResultValue $result 'Pfx file'
    $config.CerFile    = Get-ResultValue $result 'Cer file'
    $config.CertExpires = (Get-Date).AddYears($ValidYears).ToString('yyyy-MM-dd')
}

$configPath = Join-Path $OutPath 'pnp-app.json'
$config | ConvertTo-Json | Set-Content -Path $configPath -Encoding utf8

Write-Host ''
Write-Host 'App registration created.' -ForegroundColor Green
[pscustomobject]$config | Format-List
Write-Host "Saved settings to $configPath" -ForegroundColor Green
Write-Host ''
Write-Host 'Next: run the test, for example' -ForegroundColor Cyan
Write-Host "  .\Test-PnPAppRegistration.ps1 -SiteUrl https://<tenant>.sharepoint.com/sites/<site>"
if ($Mode -eq 'AppOnly') {
    Write-Host ''
    Write-Host 'Keep the .pfx somewhere safe; it is the credential for this app.' -ForegroundColor Yellow
}
