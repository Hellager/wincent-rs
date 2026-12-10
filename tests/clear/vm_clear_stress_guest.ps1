param([string]$Root = 'C:\WincentTrack\clear-stress-20261210-v1')

$ErrorActionPreference = 'Stop'
$Recent = Join-Path $env:APPDATA 'Microsoft\Windows\Recent'
$Auto = Join-Path $Recent 'AutomaticDestinations'
$RecentCfb = Join-Path $Auto '5f7b5f1e01b83767.automaticDestinations-ms'
$FrequentCfb = Join-Path $Auto 'f01b4d95cf55d32a.automaticDestinations-ms'
$Binary = Join-Path $Root 'wincent-tests.exe'
$Backup = Join-Path $Root 'baseline'
$Fixture = Join-Path $Root 'fixture'
$Evidence = Join-Path $Root 'evidence'
$Session = (Get-Process -Id $PID).SessionId
$Failure = Join-Path $Root 'FAILURE.txt'
$RestoreFailure = Join-Path $Root 'RESTORE_FAILURE.txt'

function Manifest([string]$Directory, [string]$Filter) {
    @((Get-ChildItem -LiteralPath $Directory -Filter $Filter -File |
        Sort-Object Name | ForEach-Object {
            "$($_.Name)|$($_.Length)|$((Get-FileHash $_.FullName -Algorithm SHA256).Hash)"
        })) -join "`n"
}

function Save-State([string]$Destination) {
    New-Item -ItemType Directory -Path $Destination -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $Destination 'links') -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $Destination 'automatic') -Force | Out-Null
    Copy-Item -LiteralPath $RecentCfb -Destination (Join-Path $Destination 'recent.cfb') -Force
    Copy-Item -LiteralPath $FrequentCfb -Destination (Join-Path $Destination 'frequent.cfb') -Force
    Get-ChildItem -LiteralPath $Auto -Filter '*.automaticDestinations-ms' -File |
        Copy-Item -Destination (Join-Path $Destination 'automatic') -Force
    Get-ChildItem -LiteralPath $Recent -Filter '*.lnk' -File |
        Copy-Item -Destination (Join-Path $Destination 'links') -Force
    Manifest $Auto '*.automaticDestinations-ms' |
        Set-Content (Join-Path $Destination 'auto-manifest.txt') -Encoding UTF8
    Manifest $Recent '*.lnk' |
        Set-Content (Join-Path $Destination 'link-manifest.txt') -Encoding UTF8
}

function Restart-Explorer {
    Get-Process explorer -ErrorAction SilentlyContinue |
        Where-Object SessionId -eq $Session |
        Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 1400
}

function Restore-State([string]$Source) {
    Restart-Explorer
    $names = @(Get-ChildItem -LiteralPath (Join-Path $Source 'automatic') -File |
        Select-Object -ExpandProperty Name)
    Get-ChildItem -LiteralPath $Auto -Filter '*.automaticDestinations-ms' -File |
        Where-Object Name -notin $names |
        Remove-Item -Force
    Get-ChildItem -LiteralPath (Join-Path $Source 'automatic') -File |
        Copy-Item -Destination $Auto -Force
    Copy-Item -LiteralPath (Join-Path $Source 'recent.cfb') -Destination $RecentCfb -Force
    Copy-Item -LiteralPath (Join-Path $Source 'frequent.cfb') -Destination $FrequentCfb -Force
    Get-ChildItem -LiteralPath $Recent -Filter '*.lnk' -File | Remove-Item -Force
    Get-ChildItem -LiteralPath (Join-Path $Source 'links') -Filter '*.lnk' -File |
        Copy-Item -Destination $Recent -Force
    Start-Process explorer.exe 'shell:::{679f85cb-0220-4080-b29b-5540cc05aab6}'
    Start-Sleep -Seconds 3
}

function Verify-State([string]$Source) {
    $expected = Get-Content (Join-Path $Source 'link-manifest.txt') -Raw
    if ((Get-FileHash $RecentCfb -Algorithm SHA256).Hash -ne
            (Get-FileHash (Join-Path $Source 'recent.cfb') -Algorithm SHA256).Hash -or
        (Get-FileHash $FrequentCfb -Algorithm SHA256).Hash -ne
            (Get-FileHash (Join-Path $Source 'frequent.cfb') -Algorithm SHA256).Hash -or
        (Manifest $Recent '*.lnk') -ne $expected.TrimEnd() -or
        (Manifest $Auto '*.automaticDestinations-ms') -ne
            (Get-Content (Join-Path $Source 'auto-manifest.txt') -Raw).TrimEnd()) {
        throw "State differs from $Source"
    }
}

function Invoke-Phase([string]$Phase) {
    $env:WINCENT_CLEAR_STRESS_ROOT = $Root
    $env:WINCENT_CLEAR_STRESS_ACK = 'clear-stress-20261210'
    $env:WINCENT_CLEAR_STRESS_GUEST = $env:COMPUTERNAME
    $env:WINCENT_CLEAR_STRESS_PHASE = $Phase
    & $Binary --exact clear_stress_diagnostics::clear_stress_vm --ignored --nocapture `
        *> (Join-Path $Evidence "$Phase.log")
    if ($LASTEXITCODE -ne 0) { throw "Phase $Phase failed" }
}

function Capture-Phase([string]$Phase) {
    $dest = Join-Path $Evidence $Phase
    New-Item -ItemType Directory -Path $dest -Force | Out-Null
    Copy-Item -LiteralPath $RecentCfb -Destination (Join-Path $dest 'recent.cfb') -Force
    Copy-Item -LiteralPath $FrequentCfb -Destination (Join-Path $dest 'frequent.cfb') -Force
    Manifest $Recent '*.lnk' | Set-Content (Join-Path $dest 'links.txt') -Encoding UTF8
    [pscustomobject]@{
        recent_sha256 = (Get-FileHash $RecentCfb -Algorithm SHA256).Hash
        frequent_sha256 = (Get-FileHash $FrequentCfb -Algorithm SHA256).Hash
        link_count = @(Get-ChildItem -LiteralPath $Recent -Filter '*.lnk' -File).Count
        recent_fixture_links = @(Get-ChildItem -LiteralPath $Recent -Filter 'recent-*.lnk' -File).Count
        ordinary_fixture_links = @(Get-ChildItem -LiteralPath $Recent -Filter 'ordinary-*.lnk' -File).Count
    } | ConvertTo-Json | Set-Content (Join-Path $dest 'summary.json') -Encoding UTF8
}

if ($Root -notin @('C:\WincentTrack\clear-stress-20261210-v1',
                   'C:\WincentTrack\clear-stress-20261210-v2') -or $Session -ne 1) {
    throw 'Unexpected root or noninteractive session'
}
if (-not (Get-Process explorer -ErrorAction Stop | Where-Object SessionId -eq $Session)) {
    throw 'Explorer is not running in the test session'
}
foreach ($path in @($Binary, $RecentCfb, $FrequentCfb)) {
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "Missing $path" }
}
New-Item -ItemType Directory -Path $Evidence -Force | Out-Null
Save-State $Backup
[pscustomobject]@{
    user = [Security.Principal.WindowsIdentity]::GetCurrent().Name
    os = (Get-CimInstance Win32_OperatingSystem).Caption
    build = [Environment]::OSVersion.Version.ToString()
    session = $Session
    explorer = @(Get-Process explorer | Where-Object SessionId -eq $Session |
        Select-Object Id, SessionId)
    binary_sha256 = (Get-FileHash $Binary -Algorithm SHA256).Hash
    script_sha256 = (Get-FileHash $PSCommandPath -Algorithm SHA256).Hash
} | ConvertTo-Json -Depth 4 | Set-Content (Join-Path $Root 'environment.json') -Encoding UTF8
'ready' | Set-Content (Join-Path $Root 'backup-ready.txt')

$runFailure = $null
try {
    Invoke-Phase 'seed'
    Save-State $Fixture
    Capture-Phase 'fixture'
    foreach ($phase in @('native_recent', 'direct_recent', 'native_frequent', 'direct_frequent')) {
        Restore-State $Fixture
        Verify-State $Fixture
        Invoke-Phase $phase
        Capture-Phase $phase
        $phase | Set-Content (Join-Path $Root "$phase.complete")
    }
} catch {
    $runFailure = $_ | Out-String
    $runFailure | Set-Content $Failure -Encoding UTF8
} finally {
    try {
        Restore-State $Backup
        Verify-State $Backup
        'restored' | Set-Content (Join-Path $Root 'restored.complete')
    } catch {
        $_ | Out-String | Set-Content $RestoreFailure -Encoding UTF8
    }
    [pscustomobject]@{
        restored = (Test-Path (Join-Path $Root 'restored.complete'))
        failure = $runFailure
        restore_failure = if (Test-Path $RestoreFailure) {
            Get-Content $RestoreFailure -Raw
        } else { $null }
    } | ConvertTo-Json | Set-Content (Join-Path $Root 'final-state.json') -Encoding UTF8
    $archive = "$Root.zip"
    Compress-Archive -LiteralPath $Root -DestinationPath $archive -Force
    'complete' | Set-Content (Join-Path $Root 'archive.complete')
}

if ($runFailure) { exit 1 }
