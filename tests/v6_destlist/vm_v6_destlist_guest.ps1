# Windows PowerShell 5.1. Run only through the v6 DestList experiment driver.
param([Parameter(Mandatory = $true)][string]$ConfigPath)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
if ([string]$config.run_id -notmatch '^[a-zA-Z0-9-]+$') { throw 'Invalid run ID' }
$Root = "C:\WincentTrack\v6-$($config.run_id)"
if ([System.IO.Path]::GetFullPath($ConfigPath) -ne "$Root\config.json") {
    throw 'Config must reside in its dedicated VM run directory'
}
$Exe = "$Root\library-unit-tests.exe"
$Recent = Join-Path $env:APPDATA 'Microsoft\Windows\Recent'
$Backup = Join-Path $Root 'original'
$Session = (Get-Process -Id $PID).SessionId
$failure = $null
$restoreFailure = $null
$backupReady = $false
$restored = $false
$restoredExplorer = $null
$exitCode = $null
$process = $null
$recentExisted = $false
$script:ExplorerTouched = $false

function Write-Json($Value, [string]$Name) {
    $Value | ConvertTo-Json -Depth 12 |
        Set-Content -LiteralPath (Join-Path $Root $Name) -Encoding UTF8
}

function Get-Manifest([string]$Directory) {
    if (-not (Test-Path -LiteralPath $Directory)) { return '<absent>' }
    $prefix = [System.IO.Path]::GetFullPath($Directory).TrimEnd('\') + '\'
    $lines = @(Get-ChildItem -LiteralPath $Directory -Recurse -Force |
        Sort-Object FullName | ForEach-Object {
            if ($_.Attributes -band [IO.FileAttributes]::ReparsePoint) {
                throw "Refusing reparse point in Recent backup: $($_.FullName)"
            }
            $relative = $_.FullName.Substring($prefix.Length)
            if ($_.PSIsContainer) { "directory|$relative" } else {
                "$relative|$($_.Length)|$((Get-FileHash -LiteralPath $_.FullName).Hash)"
            }
        })
    return $lines -join "`n"
}

function Stop-Explorer {
    $script:ExplorerTouched = $true
    Get-Process explorer -ErrorAction SilentlyContinue |
        Where-Object SessionId -eq $Session | Stop-Process -Force
    Start-Sleep -Seconds 2
}

function Start-Explorer {
    Start-Process -FilePath "$env:WINDIR\explorer.exe" -WindowStyle Hidden
    Start-Sleep -Seconds 3
}

function Clear-RecentChildren {
    $expected = [IO.Path]::GetFullPath((Join-Path $env:APPDATA 'Microsoft\Windows\Recent'))
    if ([IO.Path]::GetFullPath($Recent) -ne $expected) { throw 'Recent path mismatch' }
    if (Test-Path -LiteralPath $Recent) {
        $null = Get-Manifest $Recent
        foreach ($child in Get-ChildItem -LiteralPath $Recent -Force) {
            $resolved = [IO.Path]::GetFullPath($child.FullName)
            if (-not $resolved.StartsWith($expected + '\', [StringComparison]::OrdinalIgnoreCase)) {
                throw "Unsafe restore path: $resolved"
            }
            if ($child.Attributes -band [IO.FileAttributes]::ReparsePoint) {
                throw "Refusing reparse point in Recent restore: $resolved"
            }
            $removed = $false
            for ($attempt = 1; $attempt -le 15; $attempt++) {
                try {
                    Remove-Item -LiteralPath $resolved -Recurse -Force -ErrorAction Stop
                    $removed = $true
                    break
                } catch {
                    if ($attempt -eq 15) { throw }
                    # Explorer or Windows Search may briefly hold an AutomaticDestinations CFB.
                    Get-Process explorer -ErrorAction SilentlyContinue |
                        Where-Object SessionId -eq $Session |
                        Stop-Process -Force -ErrorAction SilentlyContinue
                    Start-Sleep -Seconds 2
                }
            }
            if (-not $removed -and (Test-Path -LiteralPath $resolved)) {
                throw "Recent child remained after restore retries: $resolved"
            }
        }
    }
}

try {
    $system = Get-CimInstance Win32_ComputerSystem
    if ($system.Manufacturer -notmatch 'VMware' -or $system.Model -notmatch 'VMware') {
        throw 'This destructive experiment requires a VMware guest'
    }
    $explorer = Get-Process explorer -ErrorAction Stop |
        Where-Object SessionId -eq $Session | Select-Object -First 1
    if ($Session -eq 0 -or -not $explorer) { throw 'Runner must share the interactive Explorer session' }
    if ($env:USERNAME -ine [string]$config.guest_user.Split('\')[-1]) {
        throw 'Guest user does not match the requested test profile'
    }
    $os = Get-CimInstance Win32_OperatingSystem
    $platform = if ([int]$os.BuildNumber -ge 22000) { 'win11' } else { 'win10' }
    if ($platform -ne $config.platform) { throw "Platform mismatch: $platform != $($config.platform)" }
    if ([int]$os.BuildNumber -lt 22000) { throw 'v6 experiment requires Windows 11' }
    $exeHash = (Get-FileHash -LiteralPath $Exe).Hash
    if ($exeHash -ne $config.exe_sha256) { throw 'Uploaded executable hash mismatch' }
    $version = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $guestVersion = & "$env:WINDIR\System32\cmd.exe" /c ver
    $guestVersion | Set-Content -LiteralPath "$Root\guest-version.txt" -Encoding UTF8
    $dlls = @('shell32.dll', 'windows.storage.dll', 'explorer.exe') | ForEach-Object {
        $path = if ($_ -eq 'explorer.exe') { "$env:WINDIR\$_" } else { "$env:WINDIR\System32\$_" }
        [pscustomobject]@{
            path = $path
            version = (Get-Item -LiteralPath $path).VersionInfo.FileVersion
            sha256 = (Get-FileHash -LiteralPath $path).Hash
        }
    }
    Write-Json ([ordered]@{
        run_id = $config.run_id
        timestamp = (Get-Date).ToString('o')
        computer = $env:COMPUTERNAME
        user = $env:USERNAME
        os_caption = $os.Caption
        os_build = $os.BuildNumber
        ubr = $version.UBR
        display_version = $version.DisplayVersion
        platform = $platform
        script_pid = $PID
        script_session = $Session
        explorer_pid = $explorer.Id
        explorer_session = $explorer.SessionId
        exe_sha256 = $exeHash
        dlls = @($dlls)
    }) 'environment.json'

    Stop-Explorer
    New-Item -ItemType Directory -Path $Backup -ErrorAction Stop | Out-Null
    $backupAttemptPath = Join-Path $Root 'backup-attempts.tsv'
    "attempt`tstable`tbefore_exists`tmanifest_matches_after_copy`tbackup_matches_before`tmessage" |
        Set-Content -LiteralPath $backupAttemptPath -Encoding UTF8
    $backupStable = $false
    $before = $null
    for ($attempt = 1; $attempt -le 5; $attempt++) {
        $candidateBefore = $null
        $candidateAfter = $null
        $candidateBackup = '<absent>'
        $candidateRecentExisted = $false
        $message = ''
        $stable = $false
        try {
            if (Test-Path -LiteralPath "$Backup\Recent") {
                Remove-Item -LiteralPath "$Backup\Recent" -Recurse -Force
            }
            $candidateRecentExisted = Test-Path -LiteralPath $Recent
            $candidateBefore = Get-Manifest $Recent
            if ($candidateRecentExisted) {
                New-Item -ItemType Directory -Path "$Backup\Recent" | Out-Null
                Get-ChildItem -LiteralPath $Recent -Force |
                    Copy-Item -Destination "$Backup\Recent" -Recurse -Force
                $candidateBackup = Get-Manifest "$Backup\Recent"
            }
            $candidateAfter = Get-Manifest $Recent
            $manifestMatches = $candidateBefore -ceq $candidateAfter
            $backupMatches = $candidateBefore -ceq $candidateBackup
            $stable = $manifestMatches -and $backupMatches
            if ($stable) {
                $before = $candidateBefore
                $recentExisted = $candidateRecentExisted
                $backupStable = $true
            }
            $message = "manifest=$manifestMatches;backup=$backupMatches"
        } catch {
            $message = $_.Exception.Message.Replace("`t", ' ').Replace("`r", ' ').Replace("`n", ' ')
        }
        "$attempt`t$stable`t$candidateRecentExisted`t$($candidateBefore -ceq $candidateAfter)`t$($candidateBefore -ceq $candidateBackup)`t$message" |
            Add-Content -LiteralPath $backupAttemptPath -Encoding UTF8
        if ($backupStable) { break }
        if ($attempt -lt 5) { Start-Sleep -Seconds 2 }
    }
    if (-not $backupStable) {
        throw 'Recent tree did not remain stable long enough to create a verified backup'
    }
    $before | Set-Content -LiteralPath "$Root\recent-before.txt" -Encoding UTF8
    $backupReady = $true
    Set-Content -LiteralPath "$Root\backup-ready.txt" -Value $config.run_id
    Start-Explorer
    Start-Process -FilePath "$env:WINDIR\explorer.exe" -WindowStyle Hidden `
        -ArgumentList 'shell:::{679f85cb-0220-4080-b29b-5540cc05aab6}'
    Start-Sleep -Seconds 2

    $env:WINCENT_V6_ROOT = $Root
    $env:WINCENT_V6_RUN_ID = [string]$config.run_id
    $env:WINCENT_V6_VM_ACK = [string]$config.run_id
    $env:WINCENT_V6_GUEST = $env:COMPUTERNAME
    $testLog = Join-Path $Root 'test.log'
    $arguments = @(
        '--ignored', '--exact', 'v6_destlist_diagnostics::v6_destlist_direct_write_vm',
        '--nocapture', '--test-threads=1'
    )
    Set-Content -LiteralPath "$Root\started.txt" -Value $config.run_id
    & $Exe @arguments *> $testLog
    $exitCode = $LASTEXITCODE
    if ($exitCode -ne 0) { throw "v6 test executable failed: exit=$exitCode (see test.log)" }
} catch {
    $failure = $_ | Out-String
    $failure | Set-Content -LiteralPath "$Root\FAILURE.txt" -Encoding UTF8
} finally {
    try {
        Get-CimInstance Win32_Process -Filter "Name='library-unit-tests.exe'" |
            Where-Object { $_.ExecutablePath -ieq $Exe } |
            ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction Stop }
        if ($null -ne $process -and -not $process.HasExited) { $process.Kill(); $process.WaitForExit() }
        if ($backupReady) {
            Stop-Explorer
            Clear-RecentChildren
            if ($recentExisted) {
                New-Item -ItemType Directory -Path $Recent -Force | Out-Null
                Get-ChildItem -LiteralPath "$Backup\Recent" -Force |
                    Copy-Item -Destination $Recent -Recurse -Force
            } elseif (Test-Path -LiteralPath $Recent) {
                Remove-Item -LiteralPath $Recent -Force
            }
            $after = Get-Manifest $Recent
            $after | Set-Content -LiteralPath "$Root\recent-restored.txt" -Encoding UTF8
            $restored = $after -ceq $before
            if (-not $restored) { throw 'Recent manifest restoration mismatch' }
        }
    } catch {
        $restoreFailure = $_ | Out-String
        $restoreFailure | Set-Content -LiteralPath "$Root\RESTORE_FAILURE.txt" -Encoding UTF8
    } finally {
        if ($script:ExplorerTouched) {
            try {
                Start-Explorer
                $restoredExplorer = Get-Process explorer -ErrorAction SilentlyContinue |
                    Where-Object SessionId -eq $Session | Select-Object -First 1
                if (-not $restoredExplorer) {
                    throw 'Explorer was not running in the test session after restore'
                }
            } catch {
                $restoreFailure = $_ | Out-String
                $restoreFailure | Set-Content -LiteralPath "$Root\RESTORE_FAILURE.txt" -Encoding UTF8
                $restored = $false
            }
        }
    }
    try {
        if ($backupReady) {
            $restored = $restored -and $null -ne $restoredExplorer
        }
        $targets = [IO.Path]::GetFullPath("$Root\targets")
        if ($targets -ne "$Root\targets") { throw 'Unsafe target cleanup path' }
        if ($backupReady -and (Test-Path -LiteralPath $targets)) {
            Remove-Item -LiteralPath $targets -Recurse -Force
        }
        $checks = @()
        if (Test-Path -LiteralPath "$Root\checks.tsv") {
            $checks = @(Import-Csv -LiteralPath "$Root\checks.tsv" -Delimiter "`t" |
                ForEach-Object {
                    [pscustomobject]@{ id = $_.id; ok = $_.ok -eq 'true'; detail = $_.detail }
                })
        }
        $completed = @($checks | Where-Object { $_.id -eq 'suite.completed' -and $_.ok }).Count -eq 1
        Write-Json ([ordered]@{
            run_id = $config.run_id
            platform = $config.platform
            exit_code = $exitCode
            completed = $completed
            checks = $checks.Count
            failures = @($checks | Where-Object { -not $_.ok }).Count
            passed = $completed -and $exitCode -eq 0 -and $null -eq $failure -and $restored
            check_results = $checks
        }) 'result.json'
        Write-Json ([ordered]@{
            run_id = $config.run_id
            backup_ready = $backupReady
            restored = $restored
            restore_check = 'full Recent tree, before Explorer restart'
            explorer_running = $null -ne $restoredExplorer
            explorer_pid = if ($restoredExplorer) { $restoredExplorer.Id } else { $null }
            explorer_session = if ($restoredExplorer) { $restoredExplorer.SessionId } else { $null }
            failure = $failure
            restore_failure = $restoreFailure
            targets_removed = -not (Test-Path -LiteralPath "$Root\targets")
            remaining_test_processes = @(
                Get-CimInstance Win32_Process -Filter "Name='library-unit-tests.exe'" |
                    Where-Object { $_.ExecutablePath -ieq $Exe }
            ).Count
            timestamp = (Get-Date).ToString('o')
        }) 'final-state.json'
        (Get-Manifest $Recent) |
            Set-Content -LiteralPath "$Root\recent-after-explorer.txt" -Encoding UTF8
    } catch {
        $_ | Out-String | Set-Content -LiteralPath "$Root\ARTIFACT_FAILURE.txt" -Encoding UTF8
    } finally {
        Set-Content -LiteralPath "$Root\finished.txt" -Value $config.run_id
    }
}
