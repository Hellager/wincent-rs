# Host driver for the Windows 11 DestList v6 direct-write experiment.
#
# The encrypted VM used for this milestone cannot create VMware snapshots, so
# isolation is provided by the guest harness, which backs up and restores the
# complete Recent tree. The host only builds, transfers, polls markers and
# collects evidence.
[CmdletBinding()]
param(
    [string]$EvidenceDir = '',
    [string]$EnvFile = '',
    [string]$ProfileName = 'win11-24h2',
    [int]$TimeoutSeconds = 2400
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
if ($PSVersionTable.PSVersion.Major -lt 7) {
    throw 'PowerShell 7 or later is required'
}
$RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
Import-Module (Join-Path $RepoRoot 'tests\vm\VmHarness.psm1') -Force -DisableNameChecking

$Vm = Initialize-WincentVmHarness -RepoRoot $RepoRoot -Suite 'v6-destlist' `
    -EnvFile $EnvFile -ProfileName $ProfileName
if ($Vm.Platform -ne 'win11') { throw 'The v6 experiment requires WINCENT_VM_PLATFORM=win11' }
if ($Vm.Profile.expected_destlist -ne 'v6') {
    throw "The v6 experiment requires a v6 profile, got $($Vm.Profile.expected_destlist)"
}
New-WincentEvidenceDirectory -Suite 'v6-destlist' -EvidenceDir $EvidenceDir | Out-Null

$failure = $null
$runPassed = $false
$guestRoot = "C:\WincentTrack\v6-$($Vm.RunId)"
$guestStarted = $false
$guestFinished = $false
$guestRestored = $false
$vmPowerRestored = $false
$screenshots = @()
$stageNames = @(
    '00-baseline',
    '01-direct-recent',
    '02-direct-frequent',
    '03-direct-pinned',
    '04-direct-updated',
    '05-direct-removed',
    '06-direct-cleared',
    '06b-direct-frequent-reinit',
    '07-direct-reinit'
)
$guestFiles = @(
    'result.json', 'final-state.json', 'environment.json', 'guest-version.txt',
    'checks.tsv', 'test.log', 'test.err.log', 'backup-attempts.tsv', 'recent-before.txt',
    'recent-restored.txt', 'recent-after-explorer.txt', 'FAILURE.txt',
    'RESTORE_FAILURE.txt', 'ARTIFACT_FAILURE.txt',
    '00-baseline-recent.cfb', '00-baseline-recent.txt',
    '00-baseline-frequent.cfb', '00-baseline-frequent.txt',
    '00-baseline-recent-shell.txt', '00-baseline-frequent-shell.txt',
    '01-direct-recent.cfb', '01-direct-recent.txt',
    '01-direct-recent-parent.cfb', '01-direct-recent-parent.txt',
    '01-direct-recent-shell.txt',
    '02-direct-frequent.cfb', '02-direct-frequent.txt', '02-direct-frequent-shell.txt',
    '03-direct-pinned.cfb', '03-direct-pinned.txt', '03-direct-pinned-shell.txt',
    '04-direct-updated.cfb', '04-direct-updated.txt',
    '05-direct-removed.cfb', '05-direct-removed.txt',
    '05-direct-removed-recent.cfb', '05-direct-removed-recent.txt',
    '06-direct-cleared.cfb', '06-direct-cleared.txt',
    '06b-direct-frequent-reinit.cfb', '06b-direct-frequent-reinit.txt',
    '07-direct-reinit.cfb', '07-direct-reinit.txt',
    '07-direct-reinit-parent.cfb', '07-direct-reinit-parent.txt'
)
foreach ($stage in $stageNames) {
    $guestFiles += "$stage.ready"
    $guestFiles += "$stage.captured"
}
try {
    Start-WincentVmIfNeeded
    Wait-WincentGuestControl
    Copy-WincentSourceEvidence -Suite @('v6_destlist')

    $exe = Get-WincentTestExecutable
    Ensure-WincentGuestDirectory 'C:\WincentTrack'
    Ensure-WincentGuestDirectory $guestRoot

    Copy-WincentToGuest $exe.Path "$guestRoot\library-unit-tests.exe"
    $config = [ordered]@{
        run_id = $Vm.RunId
        guest_user = $Vm.GuestUser
        platform = $Vm.Platform
        exe_sha256 = $exe.Hash
    }
    $configPath = Join-Path $Vm.EvidenceDir 'config.json'
    $config | ConvertTo-Json | Set-Content -LiteralPath $configPath -Encoding UTF8
    Copy-WincentToGuest $configPath "$guestRoot\config.json"
    Copy-WincentToGuest (Join-Path $PSScriptRoot 'vm_v6_destlist_guest.ps1') "$guestRoot\guest.ps1"

    Write-WincentLog 'starting v6 DestList direct-write experiment'
    Start-WincentGuestScript -GuestScript "$guestRoot\guest.ps1" `
        -Arguments @('-ConfigPath', "$guestRoot\config.json") -TimeoutSeconds 120 -NoWait
    $guestStarted = $true
    $failures = @("$guestRoot\FAILURE.txt", "$guestRoot\RESTORE_FAILURE.txt")
    Wait-WincentGuestPath -Path "$guestRoot\backup-ready.txt" -TimeoutSeconds 240 `
        -FailurePaths $failures -Label 'v6 baseline backup ready'
    $capturedStages = @{}
    $stageDeadline = (Get-Date).AddSeconds($TimeoutSeconds)
    $observedGuestFailure = $null
    while (-not (Test-WincentGuestPath "$guestRoot\finished.txt")) {
        foreach ($failurePath in $failures) {
            if (Test-WincentGuestPath $failurePath) {
                $observedGuestFailure = $failurePath
                break
            }
        }
        if ($observedGuestFailure) {
            if ((Get-Date) -ge $stageDeadline) {
                throw "guest cleanup timed out after reporting $observedGuestFailure"
            }
            Start-Sleep -Seconds 1
            continue
        }

        foreach ($stage in $stageNames) {
            if ($capturedStages.ContainsKey($stage) -or
                -not (Test-WincentGuestPath "$guestRoot\$stage.ready")) {
                continue
            }
            Start-Sleep -Milliseconds 1000
            $screenshotPath = Join-Path $Vm.EvidenceDir "$stage.png"
            Capture-WincentGuestScreen $screenshotPath
            if (-not (Test-Path -LiteralPath $screenshotPath -PathType Leaf) -or
                (Get-Item -LiteralPath $screenshotPath).Length -eq 0) {
                throw "UI screenshot was not captured for $stage"
            }
            $ackPath = Join-Path $Vm.EvidenceDir "$stage.captured"
            Set-Content -LiteralPath $ackPath -Value $Vm.RunId -Encoding ASCII
            Copy-WincentToGuest $ackPath "$guestRoot\$stage.captured"
            $capturedStages[$stage] = $true
            $screenshots += [pscustomobject]@{
                stage = $stage
                file = [IO.Path]::GetFileName($screenshotPath)
                sha256 = (Get-FileHash -LiteralPath $screenshotPath -Algorithm SHA256).Hash
            }
        }
        if ((Get-Date) -ge $stageDeadline) {
            throw 'v6 experiment stage timeout; guest restoration must finish before exit'
        }
        Start-Sleep -Milliseconds 500
    }
    $guestFinished = $true

    $missingStages = @($stageNames | Where-Object { -not $capturedStages.ContainsKey($_) })
    if ($missingStages.Count -gt 0) {
        throw "missing stage screenshots: $($missingStages -join ', ')"
    }
    Start-Sleep -Seconds 1
    $restoredScreenshot = Join-Path $Vm.EvidenceDir '90-restored.png'
    Capture-WincentGuestScreen $restoredScreenshot
    if (-not (Test-Path -LiteralPath $restoredScreenshot -PathType Leaf) -or
        (Get-Item -LiteralPath $restoredScreenshot).Length -eq 0) {
        throw 'restored-state UI screenshot was not captured'
    }
    $screenshots += [pscustomobject]@{
        stage = '90-restored'
        file = [IO.Path]::GetFileName($restoredScreenshot)
        sha256 = (Get-FileHash -LiteralPath $restoredScreenshot -Algorithm SHA256).Hash
    }

    Pull-WincentGuestFiles -GuestRoot $guestRoot -Names $guestFiles -Destination $Vm.EvidenceDir |
        Out-Null
    $screenshots | ConvertTo-Json -Depth 4 |
        Set-Content -LiteralPath (Join-Path $Vm.EvidenceDir 'screenshots.json') -Encoding UTF8
    $cfbHashes = @("file`tlength`tsha256")
    foreach ($cfb in Get-ChildItem -LiteralPath $Vm.EvidenceDir -Filter '*.cfb' -File |
        Sort-Object Name) {
        $cfbHashes += "{0}`t{1}`t{2}" -f $cfb.Name, $cfb.Length,
            (Get-FileHash -LiteralPath $cfb.FullName -Algorithm SHA256).Hash
    }
    $cfbHashes | Set-Content -LiteralPath (Join-Path $Vm.EvidenceDir 'cfb-hashes.tsv') -Encoding UTF8

    $resultPath = Join-Path $Vm.EvidenceDir 'result.json'
    $finalPath = Join-Path $Vm.EvidenceDir 'final-state.json'
    if (-not (Test-Path -LiteralPath $resultPath) -or -not (Test-Path -LiteralPath $finalPath)) {
        throw 'guest did not produce result.json/final-state.json'
    }
    $result = Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json
    $final = Get-Content -LiteralPath $finalPath -Raw | ConvertFrom-Json
    $environment = Get-Content -LiteralPath (Join-Path $Vm.EvidenceDir 'environment.json') -Raw |
        ConvertFrom-Json
    if (-not $final.restored -or $final.restore_failure) {
        throw "guest restoration failed; inspect $($Vm.EvidenceDir)"
    }
    $guestRestored = $true
    if (-not $final.explorer_running -or $final.explorer_session -ne $environment.script_session) {
        throw "Explorer did not return to the guest test session; inspect $($Vm.EvidenceDir)"
    }
    if (-not $result.passed -or -not $result.completed -or
        [int]$result.failures -ne 0 -or [int]$result.exit_code -ne 0) {
        throw "v6 experiment failed; inspect $($Vm.EvidenceDir)"
    }
    Assert-WincentProfileEnvironment -Environment $environment -Profile $Vm.Profile
    if ($observedGuestFailure) {
        throw "guest reported failure: $observedGuestFailure"
    }
    $runPassed = $true
} catch {
    $failure = $_
    if ($guestStarted -and -not $guestFinished) {
        try {
            Wait-WincentGuestPath -Path "$guestRoot\finished.txt" -TimeoutSeconds 600 `
                -Label 'v6 guest restoration after host-side failure' -IgnoreFailureMarkers
            $guestFinished = $true
        } catch {
            Write-Warning "guest cleanup completion was not observed: $($_.Exception.Message)"
        }
    }
    if ($guestFinished) {
        try {
            Pull-WincentGuestFiles -GuestRoot $guestRoot -Names $guestFiles `
                -Destination $Vm.EvidenceDir | Out-Null
            $finalPath = Join-Path $Vm.EvidenceDir 'final-state.json'
            if (Test-Path -LiteralPath $finalPath) {
                $final = Get-Content -LiteralPath $finalPath -Raw | ConvertFrom-Json
                $guestRestored = [bool]$final.restored -and -not $final.restore_failure
            }
        } catch {
            Write-Warning "failed to collect v6 failure artifacts: $($_.Exception.Message)"
        }
    }
} finally {
    if ($Vm.WasRunning) {
        $vmPowerRestored = $true
    } elseif ($guestFinished -and $guestRestored) {
        try {
            $runningList = Invoke-WincentVmrun -Arguments @('list') -TimeoutSeconds 60
            $wasStarted = @($runningList.Output -split "`r?`n" |
                Where-Object { $_.Trim() -ieq $Vm.Vmx }).Count -gt 0
            if ($wasStarted) {
                Write-WincentLog 'restoring the VM to its initially powered-off state'
                Invoke-WincentVmrun -Arguments @('stop', $Vm.Vmx, 'soft') `
                    -TimeoutSeconds 180 | Out-Null
            }
            $finalList = Invoke-WincentVmrun -Arguments @('list') -TimeoutSeconds 60
            $vmPowerRestored = @($finalList.Output -split "`r?`n" |
                Where-Object { $_.Trim() -ieq $Vm.Vmx }).Count -eq 0
            if (-not $vmPowerRestored) {
                throw 'VM remained running after restoring the initial powered-off state'
            }
        } catch {
            Write-Warning "failed to restore the initial VM power state: $($_.Exception.Message)"
            if ($null -eq $failure) { $failure = $_ }
        }
    }
    [ordered]@{
        run_id = $Vm.RunId
        suite = 'v6-destlist'
        profile = $Vm.ProfileName
        snapshot_created = $false
        snapshot_note = 'encrypted VM rejects vmrun snapshots; guest backup/restore is the isolation boundary'
        guest_started = $guestStarted
        guest_finished = $guestFinished
        guest_restored = $guestRestored
        initially_running = $Vm.WasRunning
        vm_power_restored = $vmPowerRestored
        screenshots = $screenshots.Count
        passed = ($runPassed -and $null -eq $failure)
        failure = if ($failure) { $failure.Exception.Message } else { $null }
    } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $Vm.EvidenceDir 'host-result.json') -Encoding UTF8
}
if ($failure) { throw $failure }
Write-Host "Evidence: $($Vm.EvidenceDir)"
