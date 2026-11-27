#Requires -Version 7.0
[CmdletBinding()]
param(
    [Parameter(Mandatory)][guid]$TenantId,
    [Parameter(Mandatory)][guid]$ClientId,
    [switch]$TrustCertificate
)

$ErrorActionPreference = 'Stop'
if ($TenantId -eq [guid]::Empty -or $ClientId -eq [guid]::Empty) {
    throw 'Angiv tenant-id og appens client-id fra Entra.'
}

function Invoke-Step($Executable, [string[]]$Arguments) {
    & $Executable @Arguments
    if ($LASTEXITCODE -ne 0) { throw "Kommandoen fejlede: $Executable $Arguments" }
}

if ($IsWindows) {
    $nodeFolder = Join-Path $env:ProgramFiles 'nodejs'
    if (Test-Path (Join-Path $nodeFolder 'node.exe')) { $env:PATH = "$nodeFolder;$env:PATH" }
    $npm = Get-Command npm.cmd -ErrorAction SilentlyContinue
    $bash = Join-Path $env:ProgramFiles 'Git/bin/bash.exe'
    if (-not (Test-Path $bash)) { throw 'Installér Git for Windows med Git Bash på standardplaceringen.' }
} else {
    $npm = Get-Command npm -ErrorAction SilentlyContinue
    $bash = (Get-Command bash).Source
}
if (-not $npm) { throw 'Installér Node.js 24 LTS, og genåbn PowerShell.' }
$nodeMajor = & node -p 'process.versions.node.split(".")[0]'
if ($LASTEXITCODE -ne 0 -or [int]$nodeMajor -lt 24) { throw 'Node.js 24 eller nyere er påkrævet.' }
if ($TrustCertificate -and -not $IsWindows) { throw 'Brug operativsystemets certifikattillid på denne platform.' }

Push-Location (Join-Path $PSScriptRoot '..')
try {
    Invoke-Step $npm.Source @('ci')
    Invoke-Step $npm.Source @('run', 'build')
    Invoke-Step $bash @('-c', 'export PATH="/usr/bin:/mingw64/bin:$PATH"; bash scripts/setup-local.sh')

    $envPath = Join-Path (Get-Location).Path '.env'
    $lines = @([IO.File]::ReadAllLines($envPath) | Where-Object { $_ -notmatch '^\s*(?:export\s+)?COPILOT_(TENANT|CLIENT)_ID\s*=' })
    [IO.File]::WriteAllLines($envPath, [string[]]($lines + @(
        "COPILOT_TENANT_ID=$TenantId"
        "COPILOT_CLIENT_ID=$ClientId"
    )))

    Invoke-Step $npm.Source @('run', 'manifest')
    if ($TrustCertificate) {
        $pem = (Resolve-Path '.certs/localhost.pem').Path
        Invoke-Step 'certutil.exe' @('-user', '-addstore', 'Root', $pem)
    }

    Write-Host 'Start udviklingsserveren med npm run dev.'
    Write-Host 'Upload peaknet-assistent-dev.xml i Outlook: https://aka.ms/olksideload'
} finally {
    Pop-Location
}
