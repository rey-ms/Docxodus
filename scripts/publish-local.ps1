<#
.SYNOPSIS
  Build and publish this repo's artifacts for LOCAL consumption.

.DESCRIPTION
  Two independent targets, selected with -Target:

    nuget   Release-build + pack Docxodus into a local NuGet feed under
            artifacts/local-feed, and register that feed in nuget.config so any
            project on this machine can `dotnet add package Mobisystems.Docxodus`.

    pyhost  Self-contained single-file publish of the stdio NDJSON host
            (docxodus-pyhost) into artifacts/pyhost/<rid>. This is the binary a
            native caller (OfficeCppWin) subprocesses; it bundles the .NET
            runtime, so the target machine needs nothing installed.

    both    (default) Do both.

  WHY THE VERSION IS STAMPED
  Docxodus.csproj pins <Version> to 1.0.0 on purpose (release versioning lives
  on git tags, not the csproj -- see CLAUDE.md "Release Process"). NuGet caches
  by id+version, so re-packing 1.0.0 would leave every consumer resolving the
  first copy it ever cached and silently ignoring your rebuild. So the pack step
  stamps a unique prerelease version -- 1.0.0-local.<UTC yyyyMMddHHmmss> -- which
  the cache cannot shadow. Nothing in the repo is modified: the version is passed
  on the command line only.

.PARAMETER Target
  nuget | pyhost | both. Default: both.

.PARAMETER Rid
  Runtime identifier for the pyhost publish. Default: win-x64.

.PARAMETER Version
  Override the stamped package version (e.g. to pin one for a colleague).

.PARAMETER Clean
  Remove artifacts/ (and the pinned local-feed packages) before building.

.EXAMPLE
  ./scripts/publish-local.ps1
.EXAMPLE
  ./scripts/publish-local.ps1 -Target pyhost -Rid win-x64
.EXAMPLE
  ./scripts/publish-local.ps1 -Target nuget -Version 1.0.0-local.trial
#>
[CmdletBinding()]
param(
    [ValidateSet('nuget', 'pyhost', 'both')]
    [string]$Target = 'both',

    [string]$Rid = 'win-x64',

    [string]$Version,

    [switch]$Clean
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$repo = Split-Path -Parent $PSScriptRoot
$artifacts = Join-Path $repo 'artifacts'
$feed = Join-Path $artifacts 'local-feed'
$nugetConfig = Join-Path $repo 'nuget.config'

function Write-Step([string]$text) {
    Write-Host ''
    Write-Host "==> $text" -ForegroundColor Cyan
}

function Invoke-Checked([string]$what, [scriptblock]$block) {
    & $block
    if ($LASTEXITCODE -ne 0) {
        throw "$what failed (exit $LASTEXITCODE)"
    }
}

if (-not $Version) {
    $Version = '1.0.0-local.' + (Get-Date).ToUniversalTime().ToString('yyyyMMddHHmmss')
}

if ($Clean -and (Test-Path $artifacts)) {
    Write-Step "Cleaning $artifacts"
    Remove-Item $artifacts -Recurse -Force
}

# ---------------------------------------------------------------- nuget package
function Publish-NuGet {
    Write-Step "Packing Mobisystems.Docxodus $Version -> $feed"

    New-Item -ItemType Directory -Force -Path $feed | Out-Null

    Invoke-Checked 'dotnet pack' {
        dotnet pack (Join-Path $repo 'Docxodus\Docxodus.csproj') `
            -c Release `
            -p:Version=$Version `
            -o $feed
    }

    $nupkg = Get-ChildItem $feed -Filter "*.$Version.nupkg" | Select-Object -First 1
    if (-not $nupkg) { throw "pack reported success but produced no .nupkg for $Version in $feed" }
    Write-Host "    package: $($nupkg.FullName)" -ForegroundColor Green

    # Register the feed so `dotnet add package` resolves it with no extra flags.
    # Written only if absent or missing the entry, so a hand-edited config survives.
    $needsConfig = $true
    if (Test-Path $nugetConfig) {
        $needsConfig = -not ((Get-Content $nugetConfig -Raw) -match 'docxodus-local')
    }
    if ($needsConfig) {
        Write-Host "    registering feed in nuget.config" -ForegroundColor Green
        @"
<?xml version="1.0" encoding="utf-8"?>
<!-- Local development feed produced by scripts/publish-local.ps1.
     Not for CI or release: packages here carry stamped 1.0.0-local.* versions. -->
<configuration>
  <packageSources>
    <add key="docxodus-local" value="artifacts/local-feed" />
  </packageSources>
</configuration>
"@ | Set-Content -Path $nugetConfig -Encoding UTF8
    }
    else {
        Write-Host "    nuget.config already registers docxodus-local" -ForegroundColor DarkGray
    }

    Write-Host ''
    Write-Host '    consume it with:' -ForegroundColor Yellow
    Write-Host "      dotnet add package Mobisystems.Docxodus --version $Version" -ForegroundColor Yellow
}

# ------------------------------------------------------------------ stdio host
function Publish-PyHost {
    $out = Join-Path $artifacts "pyhost\$Rid"
    Write-Step "Publishing docxodus-pyhost ($Rid, self-contained) -> $out"

    # ReadyToRun is on in pyhost.csproj but needs an explicit RID; passing -r
    # satisfies it. Single-file so a native caller has one path to invoke.
    Invoke-Checked 'dotnet publish' {
        dotnet publish (Join-Path $repo 'tools\python-host\pyhost.csproj') `
            -c Release `
            -r $Rid `
            --self-contained true `
            -p:PublishSingleFile=true `
            -o $out
    }

    $exeName = if ($Rid -like 'win-*') { 'docxodus-pyhost.exe' } else { 'docxodus-pyhost' }
    $exe = Join-Path $out $exeName
    if (-not (Test-Path $exe)) { throw "publish produced no $exeName in $out" }

    $sizeMb = [math]::Round((Get-Item $exe).Length / 1MB, 1)
    Write-Host "    binary: $exe ($sizeMb MB)" -ForegroundColor Green

    # Smoke-test the protocol, not just the file's existence: a self-contained
    # single-file build can publish fine and still fail to start (missing native
    # asset, trimmed dependency). One ping over stdin proves it actually runs.
    if ($Rid -like 'win-*') {
        Write-Host '    smoke-testing the NDJSON protocol...' -ForegroundColor DarkGray
        $response = '{"id":1,"op":"ping","args":{}}' | & $exe 2>$null
        if ($response -match '"ok"\s*:\s*true') {
            Write-Host "    ping ok: $response" -ForegroundColor Green
        }
        else {
            throw "host did not answer ping. got: $response"
        }
    }

    Write-Host ''
    Write-Host '    a native caller subprocesses it and speaks one JSON object per line:' -ForegroundColor Yellow
    Write-Host '      {"id":1,"op":"ping","args":{}}' -ForegroundColor Yellow
}

switch ($Target) {
    'nuget' { Publish-NuGet }
    'pyhost' { Publish-PyHost }
    'both' { Publish-NuGet; Publish-PyHost }
}

Write-Step 'Done.'
