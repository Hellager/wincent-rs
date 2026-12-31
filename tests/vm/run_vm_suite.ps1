# Single host entry point for wincent VM suites.
#
# The host only builds, transfers files, controls VMware, polls markers and
# collects evidence. All Quick Access operations run inside the guest.

[CmdletBinding()]
param(
    [ValidateSet('smoke', 'api', 'full', 'parity', 'bench', 'experiment')][string]$Suite = 'full',
    [string]$Profile = '',
    [string]$EvidenceDir = '',
    [string]$EnvFile = '',
    [string]$Vmx = '',
    [string]$Vmrun = '',
    [string]$VmPassword = '',
    [string]$GuestUser = '',
    [string]$GuestPassword = '',
    [ValidateSet('', 'win10', 'win11')][string]$Platform = '',
    [switch]$IncludeDestListUnitTests,
    [switch]$EmptyItemsStress,
    [switch]$ClearStress,
    [switch]$RemoveItemsStress,
    [switch]$AddEntries,
    [switch]$EditBoundaries,
    [switch]$P0Boundaries,
    [switch]$UsageBoundaries,
    [string]$UsageCases = '',
    [ValidateSet('all', 'add', 'get')][string]$Benchmark = 'all',
    [string]$Series = '',
    [int]$AddIterations = 0,
    [int]$AddWarmup = -1,
    [int]$GetIterations = 0,
    [int]$GetWarmup = -1,
    [int]$PhaseSleepMs = 0,
    [int]$TimeoutSeconds = 0
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
if ($PSVersionTable.PSVersion.Major -lt 7) {
    throw 'PowerShell 7 or later is required for the unified VM harness'
}
$RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
Import-Module (Join-Path $PSScriptRoot 'VmHarness.psm1') -Force -DisableNameChecking

if ($IncludeDestListUnitTests -and $Suite -notin @('full', 'parity')) {
    throw '-IncludeDestListUnitTests requires -Suite full or parity'
}
if ($UsageCases) {
    if (-not $UsageBoundaries) { throw '-UsageCases requires -UsageBoundaries' }
    $selectedUsageCases = @($UsageCases.Split(',') | ForEach-Object { $_.Trim() })
    $knownUsageCases = @('ordering', 'timing', 'score', 'recent', 'lifecycle', 'corruption')
    if (@($selectedUsageCases | Where-Object { $_ -cnotin $knownUsageCases }).Count -or
        @($selectedUsageCases | Select-Object -Unique).Count -ne $selectedUsageCases.Count) {
        throw '-UsageCases requires unique comma-separated usage group names'
    }
    $UsageCases = $selectedUsageCases -join ','
}
if ($Suite -ne 'full' -and ($EmptyItemsStress -or
    $ClearStress -or $RemoveItemsStress -or $AddEntries -or $EditBoundaries -or
    $P0Boundaries -or $UsageBoundaries)) {
    throw 'DestList specialty switches require -Suite full'
}
if (@($EmptyItemsStress, $ClearStress, $RemoveItemsStress, $AddEntries, $EditBoundaries,
    $P0Boundaries, $UsageBoundaries | Where-Object { $_ }).Count -gt 1) {
    throw 'Select only one DestList specialty mode'
}
if ($Suite -ne 'bench' -and $Benchmark -ne 'all') {
    throw '-Benchmark requires -Suite bench'
}
$overrides = @{}
if ($Vmx) { $overrides['WINCENT_VM_VMX'] = $Vmx }
if ($Vmrun) { $overrides['WINCENT_VM_VMRUN'] = $Vmrun }
if ($VmPassword) { $overrides['WINCENT_VM_PASSWORD'] = $VmPassword }
if ($GuestUser) { $overrides['WINCENT_VM_GUEST_USER'] = $GuestUser }
if ($GuestPassword) { $overrides['WINCENT_VM_GUEST_PASSWORD'] = $GuestPassword }
if ($Platform) { $overrides['WINCENT_VM_PLATFORM'] = $Platform }

$Vm = Initialize-WincentVmHarness -RepoRoot $RepoRoot -Suite $Suite -EnvFile $EnvFile `
    -ProfileName $Profile -Overrides $overrides
if ($Suite -eq 'parity' -and ($Vm.Profile.expected_destlist -ne 'v4' -or
    -not $Vm.Profile.recent_tracking)) {
    throw 'Parity requires a Windows 10 v4 profile with native Recent tracking'
}
if ($UsageBoundaries -and ($Vm.Profile.platform -ne 'win10' -or
    $Vm.Profile.min_build -ne 19045 -or $Vm.Profile.max_build -ne 19045)) {
    throw 'Usage boundary reference experiments require the Windows 10 22H2 profile'
}
if (($Suite -eq 'parity' -or $ClearStress -or $EmptyItemsStress -or $RemoveItemsStress -or $AddEntries -or
    $EditBoundaries -or $P0Boundaries -or $UsageBoundaries) -and $Vm.Profile.direct_write -ne 'supported') {
    throw "DestList specialty modes require a profile with supported direct writes"
}
New-WincentEvidenceDirectory -Suite $Suite -EvidenceDir $EvidenceDir | Out-Null
if ($Vm.ProfileFromDefault) {
    Write-WincentLog "profile not specified; defaulting to $($Vm.ProfileName)"
}

function Get-FailurePaths([string]$GuestRoot) {
    return @("$GuestRoot\FAILURE.txt", "$GuestRoot\RESTORE_FAILURE.txt")
}

function Pull-CommonArtifacts {
    param(
        [Parameter(Mandatory = $true)][string]$GuestRoot,
        [Parameter(Mandatory = $true)][string]$Destination
    )
    $names = @(
        'result.json', 'timings.csv', 'final-state.json', 'environment.json',
        'benchmark.log', 'checks.tsv', 'test.log', 'unit-tests.log',
        'unit-tests-list.txt', 'unit-tests-count.txt', 'FAILURE.txt',
        'RESTORE_FAILURE.txt', 'ARTIFACT_FAILURE.txt', 'timings.tsv',
        'empty-timings.tsv', 'empty-rebuild-probe.tsv', 'empty-suite-probe.tsv',
        'clear-stress-timings.tsv',
        'probe-FrequentFolders-immediate.cfb', 'probe-FrequentFolders-idle.cfb',
        'probe-FrequentFolders-shell.cfb', 'probe-FrequentFolders-shell-idle.cfb',
        'probe-FrequentFolders-shell.txt', 'p0-boundaries.tsv', 'p0-boundaries.txt'
    )
    Pull-WincentGuestFiles -GuestRoot $GuestRoot -Names $names -Destination $Destination | Out-Null
}

function Read-EvidenceJson([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { throw "missing evidence file: $Path" }
    return Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json
}

function Invoke-QamSuite {
    param(
        [ValidateSet('smoke', 'api', 'full', 'parity')][string]$SuiteName,
        [switch]$IncludeDestList,
        [switch]$StressEmpty,
        [switch]$StressClear,
        [switch]$StressRemove,
        [switch]$DirectAdd,
        [switch]$EditBoundary,
        [switch]$P0Boundary,
        [switch]$UsageBoundary,
        [string]$UsageCaseSelection = '',
        [int]$Timeout
    )
    $Vm = Get-WincentVmContext
    $guestRoot = "C:\WincentTrack\qam-$($Vm.RunId)"
    $Vm.GuestRoot = $guestRoot
    $failures = Get-FailurePaths $guestRoot
    Ensure-WincentGuestDirectory 'C:\WincentTrack'
    Ensure-WincentGuestDirectory $guestRoot

    $exe = Get-WincentTestExecutable
    Copy-WincentToGuest $exe.Path "$guestRoot\quick-access-manager.exe"
    Copy-WincentToGuest $exe.Path "$guestRoot\library-unit-tests.exe"
    Copy-WincentToGuest (Join-Path $Vm.RepoRoot 'tests\quick_access_manager\vm_quick_access_manager_guest.ps1') `
        "$guestRoot\guest.ps1"
    Copy-WincentToGuest (Join-Path $Vm.RepoRoot 'tests\quick_access_manager\vm_quick_access_manager_start.ps1') `
        "$guestRoot\start.ps1"
    Copy-WincentToGuest (Join-Path $Vm.RepoRoot 'tests\quick_access_manager\vm_quick_access_manager_tests.ps1') `
        "$guestRoot\tests.ps1"

    $commitPath = Join-Path $Vm.EvidenceDir 'source-commit.txt'
    $commit = if (Test-Path -LiteralPath $commitPath) { (Get-Content -LiteralPath $commitPath -Raw).Trim() } else { '' }
    $config = [ordered]@{
        run_id = $Vm.RunId
        guest_user = $Vm.GuestUser
        platform = $Vm.Platform
        exe_sha256 = $exe.Hash
        unit_exe_sha256 = $exe.Hash
        include_destlist_unit_tests = [bool]$IncludeDestList
        empty_items_stress = [bool]$StressEmpty
        clear_stress = [bool]$StressClear
        remove_items_stress = [bool]$StressRemove
        add_entries = [bool]$DirectAdd
        edit_boundaries = [bool]$EditBoundary
        p0_boundaries = [bool]$P0Boundary
        usage_boundaries = [bool]$UsageBoundary
        usage_cases = $UsageCaseSelection
        source_commit = $commit
        suite = $SuiteName
        min_build = $Vm.Profile.min_build
        max_build = $Vm.Profile.max_build
    }
    $configPath = Join-Path $Vm.EvidenceDir 'config.json'
    $config | ConvertTo-Json | Set-Content -LiteralPath $configPath -Encoding UTF8
    Copy-WincentToGuest $configPath "$guestRoot\config.json"

    Write-WincentLog "starting QuickAccessManager $SuiteName suite"
    Start-WincentGuestScript -GuestScript "$guestRoot\start.ps1" `
        -Arguments @('-ConfigPath', "$guestRoot\config.json")
    Wait-WincentGuestPath -Path "$guestRoot\started.txt" -TimeoutSeconds 180 `
        -Label 'guest run started' -IgnoreFailureMarkers

    $deadline = (Get-Date).AddSeconds($Timeout)
    $captured = $false
    $uiStages = @()
    if ($DirectAdd) {
        $uiStages = @('recent', 'frequent', 'pinned')
    } elseif ($SuiteName -eq 'parity') {
        $uiStages = @('recent-native-removed', 'recent-native-readded',
            'recent-direct-removed', 'recent-direct-readded', 'frequent-visible')
    }
    $nextStage = 0
    while (-not (Test-WincentGuestPath "$guestRoot\finished.txt")) {
        # Differential failures still need the guest's finally block to produce
        # restoration evidence and the archive with the failing case's reports.
        if ($SuiteName -ne 'parity' -and -not $UsageBoundary) {
            foreach ($failurePath in $failures) {
                if (Test-WincentGuestPath $failurePath) {
                    throw "guest reported failure: $failurePath"
                }
            }
        }
        if ($nextStage -lt $uiStages.Count) {
            $stage = $uiStages[$nextStage]
            if (Test-WincentGuestPath "$guestRoot\ui-$stage.ready") {
                $screenshot = Join-Path $Vm.EvidenceDir "ui-$stage.png"
                Capture-WincentGuestScreen $screenshot
                if (-not (Test-Path -LiteralPath $screenshot -PathType Leaf)) {
                    throw "UI screenshot was not captured for $stage"
                }
                Copy-WincentToGuest $commitPath "$guestRoot\ui-$stage.captured"
                $nextStage++
                Write-WincentLog "captured UI stage $stage"
            }
        }
        if (-not $captured -and (Test-WincentGuestPath "$guestRoot\backup-ready.txt")) {
            Capture-WincentGuestScreen (Join-Path $Vm.EvidenceDir 'guest-running.png')
            $captured = $true
        }
        if ((Get-Date) -ge $deadline) {
            throw 'QuickAccessManager guest completion timeout; snapshot rollback required'
        }
        Start-Sleep -Seconds 3
    }

    Pull-CommonArtifacts -GuestRoot $guestRoot -Destination $Vm.EvidenceDir
    if (Test-WincentGuestPath "$guestRoot\evidence.zip") {
        Copy-WincentFromGuest "$guestRoot\evidence.zip" (Join-Path $Vm.EvidenceDir 'evidence.zip')
        Verify-WincentArchive (Join-Path $Vm.EvidenceDir 'evidence.zip')
    }
    $result = Read-EvidenceJson (Join-Path $Vm.EvidenceDir 'result.json')
    $final = Read-EvidenceJson (Join-Path $Vm.EvidenceDir 'final-state.json')
    $environment = Read-EvidenceJson (Join-Path $Vm.EvidenceDir 'environment.json')
    if ($SuiteName -eq 'parity') {
        if (-not $result.unit_passed) {
            throw "Parity prerequisites failed; inspect $($Vm.EvidenceDir)\unit-tests.log and FAILURE.txt"
        }
        $reports = @('comparison/comparison-summary.tsv', 'comparison/comparison-operations.tsv',
            'comparison/comparison-metrics.tsv', 'verify/recent-remove-readd.tsv',
            'verify/frequent-display-order.tsv', 'verify/existing-usage-display.txt')
        $archive = [IO.Compression.ZipFile]::OpenRead((Join-Path $Vm.EvidenceDir 'evidence.zip'))
        try {
            foreach ($entry in $archive.Entries) {
                $name = $entry.FullName.Replace('\', '/')
                if ($name -cin $reports -and $entry.Length -gt 0) {
                    $path = Join-Path $Vm.EvidenceDir $entry.Name
                    [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $path)
                }
            }
        } finally { $archive.Dispose() }
        foreach ($case in $result.cases) {
            Write-WincentLog "$($case.name): $($case.checks) checks, passed=$($case.passed)"
        }
        $expected = 'manager_comparison_vm,visibility_verify_vm,existing_usage_display_vm'
        if ($result.suite -ne 'parity' -or ($result.cases.name -join ',') -cne $expected -or
            @($result.cases | Where-Object { -not $_.passed }).Count -or
            $nextStage -ne $uiStages.Count) {
            throw "Incomplete or failed parity run; inspect $($Vm.EvidenceDir)\result.json and test.log"
        }
        foreach ($report in $reports) {
            if (-not (Test-Path -LiteralPath (Join-Path $Vm.EvidenceDir (Split-Path $report -Leaf)))) {
                throw "Missing parity evidence: $report"
            }
        }
    }
    if ($result.run_id -ne $Vm.RunId -or $final.run_id -ne $Vm.RunId -or
        $environment.exe_sha256 -ne $exe.Hash -or
        $environment.unit_exe_sha256 -ne $exe.Hash -or
        $environment.platform -ne $Vm.Platform) {
        throw 'evidence identity, platform or binary hash mismatch'
    }
    if (-not $result.passed -or -not $result.completed -or $result.checks -le 0 -or
        $result.failures -ne 0 -or -not $result.unit_passed -or $result.unit_checks -le 0 -or
        -not $final.restored -or $final.restore_failure -or
        -not $final.targets_removed -or $final.remaining_test_processes -ne 0) {
        throw "suite or restoration failed; inspect $($Vm.EvidenceDir)"
    }
    if (-not (Test-Path -LiteralPath (Join-Path $Vm.EvidenceDir 'evidence.zip')) -or
        (Test-Path -LiteralPath (Join-Path $Vm.EvidenceDir 'ARTIFACT_FAILURE.txt'))) {
        throw 'evidence archive is incomplete'
    }
    Assert-WincentProfileEnvironment -Environment $environment -Profile $Vm.Profile
    Write-WincentLog "passed $($result.checks) checks and $($result.unit_checks) unit tests; restoration verified"
}

function Invoke-BenchmarkKind {
    param(
        [ValidateSet('add', 'get')][string]$Kind,
        [string]$Destination,
        [int]$Iterations,
        [int]$Warmup,
        [string]$BenchmarkSeries,
        [int]$Timeout
    )
    $Vm = Get-WincentVmContext
    $prefix = if ($Kind -eq 'add') { 'add-item-latency' } else { 'get-item-latency' }
    $guestRoot = "C:\WincentTrack\$prefix-current"
    $guestExe = "C:\WincentTrack\wincent-$prefix.exe"
    $guestScript = "C:\WincentTrack\run-$prefix.ps1"
    $guestStart = "C:\WincentTrack\start-$prefix.ps1"
    $guestConfig = "C:\WincentTrack\$prefix-config.json"
    $guestArchive = "C:\WincentTrack\$prefix-evidence.zip"
    $startedMarker = "C:\WincentTrack\$prefix-started-$($Vm.RunId).txt"
    $Vm.GuestRoot = $guestRoot
    $failures = Get-FailurePaths $guestRoot
    Ensure-WincentGuestDirectory 'C:\WincentTrack'

    $exe = Get-WincentTestExecutable
    Copy-WincentToGuest $exe.Path $guestExe
    Copy-WincentToGuest (Join-Path $Vm.RepoRoot "tests\$($prefix.Replace('-', '_'))\vm_$($prefix.Replace('-', '_'))_guest.ps1") $guestScript
    Copy-WincentToGuest (Join-Path $Vm.RepoRoot "tests\$($prefix.Replace('-', '_'))\vm_$($prefix.Replace('-', '_'))_start.ps1") $guestStart

    $config = [ordered]@{
        run_id = $Vm.RunId
        exe = $guestExe
        guest_user = $Vm.GuestUser
        platform = $Vm.Platform
        iters = $Iterations
        warmup = $Warmup
    }
    if ($Kind -eq 'add') { $config.series = $BenchmarkSeries }
    $configPath = Join-Path $Vm.EvidenceDir "$Kind-config.json"
    $config | ConvertTo-Json | Set-Content -LiteralPath $configPath -Encoding UTF8
    Copy-WincentToGuest $configPath $guestConfig

    Write-WincentLog "starting $Kind benchmark"
    Start-WincentGuestScript -GuestScript $guestStart
    Wait-WincentGuestPath -Path $startedMarker -TimeoutSeconds 180 `
        -Label "$Kind benchmark started" -IgnoreFailureMarkers
    Wait-WincentGuestPath -Path "$guestRoot\markers\10-baseline-ready.txt" `
        -FailurePaths $failures -Label "$Kind baseline ready"
    Capture-WincentGuestScreen (Join-Path $Destination '10-baseline-ready.png')
    Wait-WincentGuestPath -Path "$guestRoot\markers\80-benchmark-complete.txt" `
        -FailurePaths $failures -Label "$Kind benchmark complete" -TimeoutSeconds $Timeout
    Wait-WincentGuestPath -Path "$guestRoot\markers\90-restored.txt" `
        -FailurePaths $failures -Label "$Kind restored" -TimeoutSeconds 600
    Capture-WincentGuestScreen (Join-Path $Destination '90-restored.png')

    Pull-CommonArtifacts -GuestRoot $guestRoot -Destination $Destination
    if (Test-WincentGuestPath $guestArchive) {
        $zipPath = Join-Path $Destination "$prefix-evidence.zip"
        Copy-WincentFromGuest $guestArchive $zipPath
        Expand-WincentEvidenceArchive -ZipPath $zipPath -Destination (Join-Path $Destination 'extracted')
    }
    $final = Read-EvidenceJson (Join-Path $Destination 'final-state.json')
    $environment = Read-EvidenceJson (Join-Path $Destination 'environment.json')
    if (-not $final.restored) { throw "$Kind guest state was not restored" }
    if ($environment.exe_sha256 -ne $exe.Hash) {
        throw "$Kind guest executable hash mismatch"
    }
    if ($environment.detected_platform -ne $Vm.Platform) {
        throw "$Kind guest platform $($environment.detected_platform) != $($Vm.Platform)"
    }
    foreach ($failureName in @('FAILURE.txt', 'RESTORE_FAILURE.txt')) {
        if (Test-Path -LiteralPath (Join-Path $Destination $failureName)) {
            throw "$Kind guest failure marker present: $failureName"
        }
    }
    $result = Read-EvidenceJson (Join-Path $Destination 'result.json')
    if ($result.platform -ne $Vm.Platform) { throw "$Kind result platform mismatch" }
    if ($Kind -eq 'add') {
        if ([int]$result.failure_count -ne 0) {
            throw "add benchmark recorded $($result.failure_count) failed calls"
        }
        Write-Host ''
        Write-Host ('{0,-16} {1,6} {2,12} {3,12} {4,12} {5,12}' -f 'series', 'n', 'mean_ms', 'median_ms', 'p95_ms', 'max_ms')
        foreach ($property in $result.stats.PSObject.Properties) {
            $stats = $property.Value
            Write-Host ('{0,-16} {1,6} {2,12:N3} {3,12:N3} {4,12:N3} {5,12:N3}' -f `
                $property.Name, $stats.count, $stats.mean_ms, $stats.median_ms, $stats.p95_ms, $stats.max_ms)
        }
    } else {
        if ($result.fixture_mode -ne 'native') { throw 'get benchmark fixture_mode must be native' }
        if (-not $result.fixture_capabilities.frequent) {
            throw 'native Frequent Folders fixture is unavailable'
        }
        $requiredScenarios = @('frequent_native')
        if ($result.fixture_capabilities.recent) { $requiredScenarios += 'recent_native' }
        foreach ($requiredScenario in $requiredScenarios) {
            if (-not $result.scenarios.PSObject.Properties[$requiredScenario]) {
                throw "result.json is missing scenario $requiredScenario"
            }
            foreach ($requiredMethod in @('shell_query', 'cfb_parse')) {
                if (-not $result.scenarios.$requiredScenario.PSObject.Properties[$requiredMethod]) {
                    throw "result.json is missing $requiredScenario/$requiredMethod"
                }
            }
        }
        Write-Host ''
        Write-Host ('{0,-16} {1,-12} {2,6} {3,12} {4,12} {5,12} {6,12}' -f 'scenario', 'method', 'n', 'mean_ms', 'median_ms', 'p95_ms', 'max_ms')
        foreach ($scenarioProperty in $result.scenarios.PSObject.Properties) {
            foreach ($methodName in @('shell_query', 'cfb_parse')) {
                $stats = $scenarioProperty.Value.$methodName
                if (-not $stats) { continue }
                Write-Host ('{0,-16} {1,-12} {2,6} {3,12:N3} {4,12:N3} {5,12:N3} {6,12:N3}' -f `
                    $scenarioProperty.Name, $methodName, $stats.count, $stats.mean_ms, $stats.median_ms, $stats.p95_ms, $stats.max_ms)
            }
        }
    }
    Assert-WincentProfileEnvironment -Environment $environment -Profile $Vm.Profile
    Write-WincentLog "$Kind benchmark passed"
}

function Invoke-ExperimentSuite {
    param([int]$SleepMs, [int]$Timeout)
    $Vm = Get-WincentVmContext
    $guestRoot = 'C:\WincentTrack\refresh-sync-current'
    $guestExe = 'C:\WincentTrack\wincent-refresh-sync.exe'
    $guestScript = 'C:\WincentTrack\run-refresh-sync.ps1'
    $guestStart = 'C:\WincentTrack\start-refresh-sync.ps1'
    $guestConfig = 'C:\WincentTrack\refresh-sync-config.json'
    $guestArchive = 'C:\WincentTrack\refresh-sync-evidence.zip'
    $startedMarker = "C:\WincentTrack\refresh-sync-started-$($Vm.RunId).txt"
    $Vm.GuestRoot = $guestRoot
    $failures = Get-FailurePaths $guestRoot
    Ensure-WincentGuestDirectory 'C:\WincentTrack'

    $exe = Get-WincentTestExecutable
    Copy-WincentToGuest $exe.Path $guestExe
    Copy-WincentToGuest (Join-Path $Vm.RepoRoot 'tests\refresh_sync\vm_refresh_sync_guest.ps1') $guestScript
    Copy-WincentToGuest (Join-Path $Vm.RepoRoot 'tests\refresh_sync\vm_refresh_sync_start.ps1') $guestStart

    $config = [ordered]@{
        run_id = $Vm.RunId
        exe = $guestExe
        guest_user = $Vm.GuestUser
        platform = $Vm.Platform
        phase_sleep_ms = $SleepMs
    }
    $configPath = Join-Path $Vm.EvidenceDir 'config.json'
    $config | ConvertTo-Json | Set-Content -LiteralPath $configPath -Encoding UTF8
    Copy-WincentToGuest $configPath $guestConfig

    Write-WincentLog 'starting refresh synchronization experiment'
    Start-WincentGuestScript -GuestScript $guestStart
    Wait-WincentGuestPath -Path $startedMarker -TimeoutSeconds 180 `
        -Label 'refresh experiment started' -IgnoreFailureMarkers
    Wait-WincentGuestPath -Path "$guestRoot\markers\10-baseline-ready.txt" `
        -FailurePaths $failures -Label 'baseline ready'
    Capture-WincentGuestScreen (Join-Path $Vm.EvidenceDir '10-baseline-ready.png')

    $phaseNames = @(
        '10-baseline', '20-b-before-refresh', '30-after-current-refresh',
        '40-reset-a', '50-b-before-notify', '60-after-notify-refresh',
        '65-reset-a-2', '70-b-before-notify-only', '75-after-notify-only',
        '78-after-notify-only-refresh'
    )
    $captured = @{}
    $deadline = (Get-Date).AddSeconds($Timeout)
    while (-not (Test-WincentGuestPath "$guestRoot\markers\80-benchmark-complete.txt")) {
        foreach ($failurePath in $failures) {
            if (Test-WincentGuestPath $failurePath) {
                throw "guest reported failure: $failurePath"
            }
        }
        if ((Get-Date) -ge $deadline) {
            throw 'refresh experiment phase timeout'
        }
        foreach ($phaseName in $phaseNames) {
            if ($captured.ContainsKey($phaseName)) { continue }
            if (Test-WincentGuestPath "$guestRoot\targets\phases\$phaseName.txt") {
                Start-Sleep -Milliseconds 300
                Capture-WincentGuestScreen (Join-Path $Vm.EvidenceDir "phase-$phaseName.png")
                $captured[$phaseName] = $true
                Write-WincentLog "captured phase $phaseName"
            }
        }
        Start-Sleep -Milliseconds 500
    }
    Wait-WincentGuestPath -Path "$guestRoot\markers\90-restored.txt" `
        -FailurePaths $failures -Label 'experiment restored' -TimeoutSeconds 600
    Capture-WincentGuestScreen (Join-Path $Vm.EvidenceDir '90-restored.png')

    Pull-CommonArtifacts -GuestRoot $guestRoot -Destination $Vm.EvidenceDir
    if (Test-WincentGuestPath $guestArchive) {
        $zipPath = Join-Path $Vm.EvidenceDir 'refresh-sync-evidence.zip'
        Copy-WincentFromGuest $guestArchive $zipPath
        Expand-WincentEvidenceArchive -ZipPath $zipPath -Destination (Join-Path $Vm.EvidenceDir 'extracted')
    }
    $final = Read-EvidenceJson (Join-Path $Vm.EvidenceDir 'final-state.json')
    $environment = Read-EvidenceJson (Join-Path $Vm.EvidenceDir 'environment.json')
    if (-not $final.restored) { throw 'experiment guest state was not restored' }
    if ($environment.exe_sha256 -ne $exe.Hash) { throw 'experiment guest executable hash mismatch' }
    if ($environment.detected_platform -ne $Vm.Platform) {
        throw "experiment guest platform $($environment.detected_platform) != $($Vm.Platform)"
    }
    foreach ($failureName in @('FAILURE.txt', 'RESTORE_FAILURE.txt')) {
        if (Test-Path -LiteralPath (Join-Path $Vm.EvidenceDir $failureName)) {
            throw "experiment guest failure marker present: $failureName"
        }
    }
    $result = Read-EvidenceJson (Join-Path $Vm.EvidenceDir 'result.json')
    if ($result.platform -ne $Vm.Platform) { throw 'experiment result platform mismatch' }
    Assert-WincentProfileEnvironment -Environment $environment -Profile $Vm.Profile
    if ((Get-WincentPropertyValue -Object $result -Name 'status') -eq 'skipped') {
        Write-WincentLog "refresh experiment skipped: $((Get-WincentPropertyValue -Object $result -Name 'reason'))"
        return
    }
    if (-not $result.observations) { throw 'result.json is missing observations' }
    if (-not $result.timings) { throw 'result.json is missing timings' }
    Write-Host ''
    Write-Host ('refresh: current={0:N3} ms, notify={1:N3} ms, notify+refresh={2:N3} ms' -f `
        $result.timings.current_refresh_ms,
        ($result.timings.shchange_notify_us / 1000.0),
        $result.timings.notify_plus_refresh_ms)
    foreach ($phaseName in @('after_b_without_refresh', 'after_current_refresh',
        'after_b_before_notify', 'after_notify_refresh', 'after_notify_only',
        'after_notify_only_refresh')) {
        $observation = $result.observations.$phaseName
        Write-Host ('{0,-28} shell={1} marker={2} file={3}' -f `
            $phaseName, $observation.shell_count, $observation.shell_has_marker,
            $observation.file_has_marker)
    }
    Write-WincentLog 'refresh experiment passed'
}

$failure = $null
$runPassed = $false
try {
    Start-WincentVmIfNeeded
    Wait-WincentGuestControl
    Copy-WincentSourceEvidence -Suite @(
        'quick_access_manager', 'add_item_latency', 'get_item_latency', 'refresh_sync', 'clear'
    )
    New-WincentVmSnapshot

    switch ($Suite) {
        'smoke' {
            Invoke-QamSuite -SuiteName 'smoke' -Timeout 900
        }
        'api' {
            Invoke-QamSuite -SuiteName 'api' -Timeout 1200
        }
        'parity' {
            Invoke-QamSuite -SuiteName 'parity' -IncludeDestList:$IncludeDestListUnitTests `
                -Timeout $(if ($TimeoutSeconds -gt 0) { $TimeoutSeconds } else { 1800 })
        }
        'full' {
            Invoke-QamSuite -SuiteName 'full' -IncludeDestList:$IncludeDestListUnitTests `
                -StressEmpty:$EmptyItemsStress -StressClear:$ClearStress `
                -StressRemove:$RemoveItemsStress `
                -DirectAdd:$AddEntries -EditBoundary:$EditBoundaries `
                -P0Boundary:$P0Boundaries -UsageBoundary:$UsageBoundaries `
                -UsageCaseSelection $UsageCases `
                -Timeout $(if ($TimeoutSeconds -gt 0) { $TimeoutSeconds }
                    elseif ($UsageBoundaries) { 2400 } else { 1500 })
        }
        'bench' {
            $addIters = if ($AddIterations -gt 0) { $AddIterations } else {
                [int](Get-WincentEnvSetting 'WINCENT_ADD_LATENCY_ITERS' '20')
            }
            $addWarmup = if ($AddWarmup -ge 0) { $AddWarmup } else {
                [int](Get-WincentEnvSetting 'WINCENT_ADD_LATENCY_WARMUP' '2')
            }
            $getIters = if ($GetIterations -gt 0) { $GetIterations } else {
                [int](Get-WincentEnvSetting 'WINCENT_GET_ITEM_LATENCY_ITERS' '20')
            }
            $getWarmup = if ($GetWarmup -ge 0) { $GetWarmup } else {
                [int](Get-WincentEnvSetting 'WINCENT_GET_ITEM_LATENCY_WARMUP' '2')
            }
            $benchSeries = if ($Series) { $Series } else {
                Get-WincentEnvSetting 'WINCENT_ADD_LATENCY_SERIES' 'recent,frequent'
            }
            $benchTimeout = if ($TimeoutSeconds -gt 0) { $TimeoutSeconds } else { 2400 }
            if ($Benchmark -in @('all', 'add')) {
                $destination = Join-Path $Vm.EvidenceDir 'add'
                New-Item -ItemType Directory -Path $destination -Force | Out-Null
                Invoke-BenchmarkKind -Kind 'add' -Destination $destination -Iterations $addIters `
                    -Warmup $addWarmup -BenchmarkSeries $benchSeries -Timeout $benchTimeout
            }
            if ($Benchmark -in @('all', 'get')) {
                $destination = Join-Path $Vm.EvidenceDir 'get'
                New-Item -ItemType Directory -Path $destination -Force | Out-Null
                Invoke-BenchmarkKind -Kind 'get' -Destination $destination -Iterations $getIters `
                    -Warmup $getWarmup -BenchmarkSeries '' -Timeout $benchTimeout
            }
        }
        'experiment' {
            $sleep = if ($PhaseSleepMs -gt 0) { $PhaseSleepMs } else {
                [int](Get-WincentEnvSetting 'WINCENT_REFRESH_SYNC_PHASE_SLEEP_MS' '3000')
            }
            $experimentTimeout = if ($TimeoutSeconds -gt 0) { $TimeoutSeconds } else { 1800 }
            Invoke-ExperimentSuite -SleepMs $sleep -Timeout $experimentTimeout
        }
        default { throw "unknown suite: $Suite" }
    }
    $runPassed = $true
} catch {
    $failure = $_
    if ($Vm.GuestRoot) {
        try {
            Pull-CommonArtifacts -GuestRoot $Vm.GuestRoot -Destination $Vm.EvidenceDir
        } catch {
            Write-Warning "failed to collect failure artifacts: $($_.Exception.Message)"
        }
    }
} finally {
    try {
        Restore-WincentVmSnapshot -KeepSnapshot:($null -ne $failure)
    } catch {
        Write-Warning "snapshot rollback failed: $($_.Exception.Message)"
        if ($null -eq $failure) { $failure = $_ }
    }
    $passed = $runPassed -and $Vm.SnapshotReverted -and ($null -eq $failure)
    $message = if ($failure) { $failure.Exception.Message } else { '' }
    Write-WincentHostResult -Passed $passed -Failure $message
    Write-WincentMatrix -Passed $passed -Failure $message
    Write-WincentLog "host finished: snapshot_reverted=$($Vm.SnapshotReverted) passed=$passed"
}
if ($failure) { throw $failure }
Write-Host "Evidence: $($Vm.EvidenceDir)"
