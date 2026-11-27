#Requires -Version 7.0
[CmdletBinding()]
param(
    [guid]$ClientId = [guid]::Empty,
    [uri]$HostedOrigin,
    [switch]$Apply
)

$ErrorActionPreference = 'Stop'
$tenantDomain = 'peaknet.dk'
$appName = 'Peaknet Assistent til Outlook'
$marker = 'PeaknetOutlookAssistantCopilot setup'
$graphAppId = '00000003-0000-0000-c000-000000000000'
$graph = 'https://graph.microsoft.com/v1.0'
$scopes = Get-Content -Raw (Join-Path $PSScriptRoot '../graph-scopes.json') | ConvertFrom-Json
$redirects = @('brk-multihub://localhost:3445')
if ($HostedOrigin) {
    if (-not $HostedOrigin.IsAbsoluteUri -or $HostedOrigin.Scheme -ne 'https' -or
        $HostedOrigin.PathAndQuery -ne '/' -or $HostedOrigin.Fragment -or
        $HostedOrigin.UserInfo -or $HostedOrigin.IsLoopback) {
        throw 'HostedOrigin skal være den hostede HTTPS-adresse uden sti, f.eks. https://outlook-app.peaknet.dk.'
    }
    $redirects += "brk-multihub://$($HostedOrigin.Authority)"
}

Write-Host "Tenant: $tenantDomain"
Write-Host "SPA broker-URI'er: $($redirects -join ', ')"
Write-Host "Delegerede Graph-rettigheder: $($scopes -join ', ')"
if (-not $Apply) {
    Write-Host 'Forhåndsvisning. Kør med -Apply for at oprette eller opdatere appregistreringen.'
    return
}
if (-not (Get-Module -ListAvailable Microsoft.Graph.Authentication)) {
    throw 'Installér modulet med Install-Module Microsoft.Graph.Authentication -Scope CurrentUser.'
}

$discovery = Invoke-RestMethod "https://login.microsoftonline.com/$tenantDomain/v2.0/.well-known/openid-configuration"
if ($discovery.issuer -notmatch '^https://login\.microsoftonline\.com/([a-f0-9-]{36})/v2\.0$') {
    throw "Kunne ikke afklare tenant-id for $tenantDomain."
}
$tenantId = [guid]$Matches[1]
Connect-MgGraph -TenantId $tenantId.ToString() -Scopes 'Application.ReadWrite.All' -ContextScope Process -NoWelcome
if ((Get-MgContext).TenantId -ne $tenantId.ToString()) {
    throw "Microsoft Graph er ikke forbundet til $tenantDomain."
}

function Get-GraphList($Path, $Filter, $Select) {
    $uri = "$graph/${Path}?`$filter=$([uri]::EscapeDataString($Filter))&`$select=$Select"
    (Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType Hashtable).value
}

function Write-GraphObject($Method, $Path, $Body) {
    $json = ConvertTo-Json -InputObject $Body -Depth 12 -Compress
    Invoke-MgGraphRequest -Method $Method -Uri "$graph/$Path" -Body $json -ContentType 'application/json' -OutputType Hashtable
}

$graphPrincipal = @(Get-GraphList 'servicePrincipals' "appId eq '$graphAppId'" 'appId,oauth2PermissionScopes')
if ($graphPrincipal.Count -ne 1) { throw 'Microsoft Graph-serviceprincipal blev ikke fundet entydigt.' }

$requiredScopes = foreach ($scope in $scopes) {
    $matchesForScope = @($graphPrincipal[0].oauth2PermissionScopes | Where-Object { $_.value -eq $scope -and $_.isEnabled })
    if ($matchesForScope.Count -ne 1) { throw "Graph-rettigheden $scope kunne ikke findes entydigt." }
    @{ id = $matchesForScope[0].id; type = 'Scope' }
}

$lookup = if ($ClientId -ne [guid]::Empty) { "appId eq '$ClientId'" } else { "displayName eq '$appName'" }
$apps = @(Get-GraphList 'applications' $lookup 'id,appId,displayName,signInAudience,notes,spa,requiredResourceAccess')
if ($apps.Count -gt 1) { throw 'Flere registreringer matcher. Angiv den ønskede med -ClientId.' }
if ($ClientId -ne [guid]::Empty -and $apps.Count -eq 0) { throw "Appen $ClientId findes ikke i $tenantDomain." }

if ($apps.Count -eq 0) {
    $app = Write-GraphObject 'POST' 'applications' @{
        displayName = $appName
        signInAudience = 'AzureADMyOrg'
        notes = $marker
        spa = @{ redirectUris = $redirects }
        requiredResourceAccess = @(@{ resourceAppId = $graphAppId; resourceAccess = @($requiredScopes) })
    }
    Write-Host "Oprettede appregistreringen $appName."
} else {
    $app = $apps[0]
    if ($ClientId -eq [guid]::Empty -and $app.notes -ne $marker) {
        throw 'En registrering med samme navn findes allerede. Brug kun -ClientId, hvis den er den tilsigtede Peaknet-app.'
    }
    if ($app.signInAudience -ne 'AzureADMyOrg') { throw 'Registreringen skal være single-tenant.' }

    $existingRedirects = @($app.spa.redirectUris | Where-Object { $_ })
    $existingAccess = @($app.requiredResourceAccess | Where-Object { $_ })
    $existingGraph = @($existingAccess | Where-Object { $_.resourceAppId -eq $graphAppId })
    $installedScopes = @($existingGraph.resourceAccess | Where-Object { $_.type -eq 'Scope' } | ForEach-Object { $_.id })
    $missingScopes = @($requiredScopes | Where-Object { $_.id -notin $installedScopes })
    $missingRedirects = @($redirects | Where-Object { $_ -notin $existingRedirects })
    if ($missingScopes.Count -or $missingRedirects.Count) {
        $body = @{}
        if ($missingRedirects.Count) { $body.spa = @{ redirectUris = $existingRedirects + $missingRedirects } }
        if ($missingScopes.Count) {
            $otherAccess = @($existingAccess | Where-Object { $_.resourceAppId -ne $graphAppId })
            $currentGraphAccess = @($existingGraph.resourceAccess | Where-Object { $_ })
            $body.requiredResourceAccess = $otherAccess + @(@{ resourceAppId = $graphAppId; resourceAccess = $currentGraphAccess + $missingScopes })
        }
        Write-GraphObject 'PATCH' "applications/$($app.id)" $body | Out-Null
        Write-Host "Opdaterede appregistreringen $($app.displayName)."
    } else {
        Write-Host "Appregistreringen $($app.displayName) er allerede konfigureret."
    }
}

$principal = @(Get-GraphList 'servicePrincipals' "appId eq '$($app.appId)'" 'id,appId')
if ($principal.Count -eq 0) {
    Write-GraphObject 'POST' 'servicePrincipals' @{ appId = $app.appId } | Out-Null
}
Write-Host 'Giv derefter administratorsamtykke under API permissions i Entra.'
[pscustomobject]@{ TenantId = $tenantId; ClientId = [guid]$app.appId }
