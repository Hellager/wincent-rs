# Shared host-side orchestration for wincent VM suites.
#
# This module only builds, transfers files, controls the VM, polls markers and
# collects evidence. It never runs wincent code on the host.

Set-StrictMode -Version Latest
$script:WincentVm = $null

function Get-WincentVmContext {
    if ($null -eq $script:WincentVm) {
        throw 'VM harness has not been initialized'
    }
    return $script:WincentVm
}

function Get-WincentPropertyValue {
    param(
        [Parameter(Mandatory = $true)]$Object,
        [Parameter(Mandatory = $true)][string]$Name,
        $Default = $null
    )
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property) { return $Default }
    return $property.Value
}

function Read-WincentEnvFile {
    param([Parameter(Mandatory = $true)][string]$Path)
    $settings = @{}
    if (-not (Test-Path -LiteralPath $Path)) {
        return $settings
    }
    foreach ($line in Get-Content -LiteralPath $Path) {
        $trimmed = $line.Trim()
        if (-not $trimmed -or $trimmed.StartsWith('#')) { continue }
        $separator = $trimmed.IndexOf('=')
        if ($separator -lt 1) { throw "Invalid .env entry (expected key=value): $trimmed" }
        $key = $trimmed.Substring(0, $separator).Trim()
        $value = $trimmed.Substring($separator + 1).Trim()
        if ($value.Length -ge 2) {
            $first = $value.Substring(0, 1)
            $last = $value.Substring($value.Length - 1, 1)
            if (($first -eq '"' -and $last -eq '"') -or ($first -eq "'" -and $last -eq "'")) {
                $value = $value.Substring(1, $value.Length - 2)
            }
        }
        $settings[$key] = $value
    }
    return $settings
}

function Get-WincentProfile {
    param([Parameter(Mandatory = $true)][string]$Name)
    $path = Join-Path $PSScriptRoot "profiles\$Name.json"
    if (-not (Test-Path -LiteralPath $path)) {
        throw "VM profile not found: $Name ($path)"
    }
    $profile = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
    if (-not $profile.name -or -not $profile.platform) {
        throw "VM profile is incomplete: $path"
    }
    return $profile
}

function Initialize-WincentVmHarness {
    param(
        [Parameter(Mandatory = $true)][string]$RepoRoot,
        [Parameter(Mandatory = $true)][string]$Suite,
        [string]$EnvFile = '',
        [string]$ProfileName = '',
        [hashtable]$Overrides = @{}
    )

    if (-not $EnvFile) { $EnvFile = Join-Path $RepoRoot '.env' }
    elseif (-not [System.IO.Path]::IsPathRooted($EnvFile)) { $EnvFile = Join-Path $RepoRoot $EnvFile }
    $settings = Read-WincentEnvFile $EnvFile
    if (-not (Test-Path -LiteralPath $EnvFile) -and $EnvFile -ne (Join-Path $RepoRoot '.env')) {
        throw "environment file not found: $EnvFile"
    }

    function Get-Setting([string]$Name, [string]$Default = '') {
        if ($Overrides.ContainsKey($Name) -and $Overrides[$Name]) { return [string]$Overrides[$Name] }
        if ($settings.ContainsKey($Name) -and $settings[$Name]) { return [string]$settings[$Name] }
        return $Default
    }

    $Vmrun = Get-Setting 'WINCENT_VM_VMRUN'
    $Vmx = Get-Setting 'WINCENT_VM_VMX'
    $VmPassword = Get-Setting 'WINCENT_VM_PASSWORD'
    $GuestUser = Get-Setting 'WINCENT_VM_GUEST_USER'
    $GuestPassword = Get-Setting 'WINCENT_VM_GUEST_PASSWORD'
    $Platform = (Get-Setting 'WINCENT_VM_PLATFORM').ToLowerInvariant()
    $EvidenceRoot = Get-Setting 'WINCENT_EVIDENCE_ROOT' (Join-Path $RepoRoot 'temp\track_wincent\evidence')

    $missing = @()
    if (-not $Vmrun) { $missing += 'WINCENT_VM_VMRUN' }
    if (-not $Vmx) { $missing += 'WINCENT_VM_VMX' }
    if (-not $GuestUser) { $missing += 'WINCENT_VM_GUEST_USER' }
    if (-not $GuestPassword) { $missing += 'WINCENT_VM_GUEST_PASSWORD' }
    if ($Platform -notin @('win10', 'win11')) { $missing += 'WINCENT_VM_PLATFORM (win10 or win11)' }
    if ($missing.Count -gt 0) {
        throw "missing VM configuration: $($missing -join ', '). Copy .env.example to .env and fill it in."
    }
    if (-not (Test-Path -LiteralPath $Vmrun)) { throw "vmrun not found: $Vmrun" }
    if (-not (Test-Path -LiteralPath $Vmx)) { throw "VMX not found: $Vmx" }

    if (-not $ProfileName) {
        $ProfileName = Get-Setting 'WINCENT_VM_PROFILE'
    }
    $profileFromDefault = $false
    if (-not $ProfileName) {
        $ProfileName = if ($Platform -eq 'win11') { 'win11-24h2' } else { 'win10-22h2' }
        $profileFromDefault = $true
    }
    $profile = Get-WincentProfile $ProfileName
    if ($profile.platform -ne $Platform) {
        throw "profile '$ProfileName' is for $($profile.platform), but WINCENT_VM_PLATFORM is $Platform"
    }
    if (-not [System.IO.Path]::IsPathRooted($EvidenceRoot)) {
        $EvidenceRoot = Join-Path $RepoRoot $EvidenceRoot
    }

    $context = [pscustomobject]@{
        RepoRoot = $RepoRoot
        EnvFile = $EnvFile
        Suite = $Suite
        Vmrun = $Vmrun
        Vmx = $Vmx
        VmPassword = $VmPassword
        GuestUser = $GuestUser
        GuestPassword = $GuestPassword
        Platform = $Platform
        Settings = $settings
        EvidenceRoot = $EvidenceRoot
        EvidenceDir = ''
        RunId = ''
        Profile = $profile
        ProfileName = $ProfileName
        ProfileFromDefault = $profileFromDefault
        GuestRoot = ''
        SnapshotName = ''
        SnapshotCreated = $false
        SnapshotReverted = $false
        WasRunning = $false
        HostResultWritten = $false
    }
    $script:WincentVm = $context
    return $context
}

function Write-WincentLog {
    param([Parameter(Mandatory = $true)][string]$Message)
    $Vm = Get-WincentVmContext
    $line = "$(Get-Date -Format o) $Message"
    Write-Host $Message
    if ($Vm.EvidenceDir) {
        Add-Content -LiteralPath (Join-Path $Vm.EvidenceDir 'host.log') -Value $line -Encoding UTF8
    }
}

function Get-WincentEnvSetting {
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [string]$Default = ''
    )
    $settings = (Get-WincentVmContext).Settings
    if ($settings.ContainsKey($Name) -and $settings[$Name]) {
        return [string]$settings[$Name]
    }
    return $Default
}

function New-WincentEvidenceDirectory {
    param(
        [Parameter(Mandatory = $true)][string]$Suite,
        [string]$EvidenceDir = ''
    )
    $Vm = Get-WincentVmContext
    $Vm.RunId = (Get-Date -Format 'yyyyMMdd-HHmmss') + '-' + [guid]::NewGuid().ToString('N').Substring(0, 8)
    if (-not $EvidenceDir) {
        $EvidenceDir = Join-Path $Vm.EvidenceRoot "vm-$Suite-$($Vm.Profile.name)-$($Vm.RunId)"
    } elseif (-not [System.IO.Path]::IsPathRooted($EvidenceDir)) {
        $EvidenceDir = Join-Path $Vm.RepoRoot $EvidenceDir
    }
    $EvidenceDir = [System.IO.Path]::GetFullPath($EvidenceDir)
    if (Test-Path -LiteralPath $EvidenceDir) {
        throw "Evidence directory already exists: $EvidenceDir"
    }
    New-Item -ItemType Directory -Path $EvidenceDir | Out-Null
    $Vm.EvidenceDir = $EvidenceDir
    Write-WincentLog "evidence: $EvidenceDir"
    [ordered]@{
        suite = $Suite
        profile = $Vm.Profile.name
        platform = $Vm.Platform
        run_id = $Vm.RunId
        vmx = $Vm.Vmx
        expected_destlist = $Vm.Profile.expected_destlist
        direct_write = $Vm.Profile.direct_write
        recent_tracking = $Vm.Profile.recent_tracking
        started_at = (Get-Date).ToString('o')
    } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $EvidenceDir 'run.json') -Encoding UTF8
    return $EvidenceDir
}

function Invoke-WincentProcess {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][string[]]$Arguments,
        [int]$TimeoutSeconds = 120,
        [switch]$AllowFailure
    )
    $psi = [System.Diagnostics.ProcessStartInfo]::new()
    $psi.FileName = $FilePath
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.CreateNoWindow = $true
    foreach ($argument in $Arguments) {
        $psi.ArgumentList.Add([string]$argument)
    }
    $process = [System.Diagnostics.Process]::Start($psi)
    $stdoutTask = $process.StandardOutput.ReadToEndAsync()
    $stderrTask = $process.StandardError.ReadToEndAsync()
    if (-not $process.WaitForExit($TimeoutSeconds * 1000)) {
        try { $process.Kill($true) } catch { }
        throw "$FilePath timed out after ${TimeoutSeconds}s"
    }
    $process.WaitForExit()
    $stdout = $stdoutTask.Result
    $stderr = $stderrTask.Result
    $text = (($stdout, $stderr) -join "`n").Trim()
    if ($process.ExitCode -ne 0 -and -not $AllowFailure) {
        throw "$FilePath failed with exit $($process.ExitCode): $text"
    }
    return [pscustomobject]@{
        ExitCode = $process.ExitCode
        Output = $text
    }
}

function Invoke-WincentVmrun {
    param(
        [Parameter(Mandatory = $true)][string[]]$Arguments,
        [switch]$Guest,
        [switch]$AllowFailure,
        [int]$TimeoutSeconds = 120
    )
    $Vm = Get-WincentVmContext
    $vmArgs = @('-T', 'ws')
    if ($Vm.VmPassword) { $vmArgs += @('-vp', $Vm.VmPassword) }
    if ($Guest) { $vmArgs += @('-gu', $Vm.GuestUser, '-gp', $Vm.GuestPassword) }
    $vmArgs += $Arguments
    return Invoke-WincentProcess -FilePath $Vm.Vmrun -Arguments $vmArgs `
        -TimeoutSeconds $TimeoutSeconds -AllowFailure:$AllowFailure
}

# Guest control calls can briefly stall while the guest is under heavy Shell
# load. A 30s timeout aborted a valid destructive run mid-suite; allow up to
# 90s so transient stalls do not discard the whole test round.
function Test-WincentGuestPath {
    param([Parameter(Mandatory = $true)][string]$Path)
    $result = Invoke-WincentVmrun -Arguments @('fileExistsInGuest', (Get-WincentVmContext).Vmx, $Path) `
        -Guest -AllowFailure -TimeoutSeconds 90
    return $result.ExitCode -eq 0
}

function Test-WincentGuestDirectory {
    param([Parameter(Mandatory = $true)][string]$Path)
    $result = Invoke-WincentVmrun -Arguments @('directoryExistsInGuest', (Get-WincentVmContext).Vmx, $Path) `
        -Guest -AllowFailure -TimeoutSeconds 90
    return $result.ExitCode -eq 0
}

function Ensure-WincentGuestDirectory {
    param([Parameter(Mandatory = $true)][string]$Path)
    $Vm = Get-WincentVmContext
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        try {
            if (Test-WincentGuestDirectory $Path) { return }
            Invoke-WincentVmrun -Arguments @('createDirectoryInGuest', $Vm.Vmx, $Path) `
                -Guest -TimeoutSeconds 60 | Out-Null
            if (Test-WincentGuestDirectory $Path) { return }
        } catch {
            if ($attempt -eq 3) { throw }
        }
        Start-Sleep -Seconds $attempt
    }
    throw "Failed to create or verify guest directory: $Path"
}

function Start-WincentVmIfNeeded {
    $Vm = Get-WincentVmContext
    $list = Invoke-WincentVmrun -Arguments @('list') -TimeoutSeconds 60
    $Vm.WasRunning = @($list.Output -split "`r?`n" | Where-Object { $_.Trim() -ieq $Vm.Vmx }).Count -gt 0
    if (-not $Vm.WasRunning) {
        Write-WincentLog "starting VM: $($Vm.Vmx)"
        Invoke-WincentVmrun -Arguments @('start', $Vm.Vmx, 'nogui') -TimeoutSeconds 120 | Out-Null
    } else {
        Write-WincentLog "using running VM: $($Vm.Vmx)"
    }
}

function Wait-WincentGuestControl {
    param([int]$TimeoutSeconds = 240)
    $Vm = Get-WincentVmContext
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        try {
            $probe = Invoke-WincentVmrun -Arguments @('checkToolsState', $Vm.Vmx) `
                -Guest -AllowFailure -TimeoutSeconds 30
            if ($probe.ExitCode -eq 0 -and $probe.Output.Trim() -ieq 'running') { return }
        } catch {
            # VMware Tools may be temporarily unresponsive while the guest logs in.
        }
        Start-Sleep -Seconds 3
    }
    throw "guest control unavailable after ${TimeoutSeconds}s"
}

function New-WincentVmSnapshot {
    $Vm = Get-WincentVmContext
    $Vm.SnapshotName = "wincent-$($Vm.Suite)-$($Vm.RunId)"
    Write-WincentLog "creating whole-VM rollback snapshot: $($Vm.SnapshotName)"
    Invoke-WincentVmrun -Arguments @('snapshot', $Vm.Vmx, $Vm.SnapshotName) -TimeoutSeconds 900 | Out-Null
    $Vm.SnapshotCreated = $true
}

function Restore-WincentVmSnapshot {
    param([switch]$KeepSnapshot)
    $Vm = Get-WincentVmContext
    if (-not $Vm.SnapshotCreated) { return }
    Write-WincentLog 'restoring the pre-test whole-VM snapshot'
    Invoke-WincentVmrun -Arguments @('revertToSnapshot', $Vm.Vmx, $Vm.SnapshotName) -TimeoutSeconds 900 | Out-Null
    if ($Vm.WasRunning) {
        $list = Invoke-WincentVmrun -Arguments @('list') -TimeoutSeconds 60
        $running = @($list.Output -split "`r?`n" | Where-Object { $_.Trim() -ieq $Vm.Vmx }).Count -gt 0
        if (-not $running) {
            Invoke-WincentVmrun -Arguments @('start', $Vm.Vmx, 'nogui') -TimeoutSeconds 120 | Out-Null
        }
    } else {
        # The snapshot was taken after this harness started the VM. Restore the
        # caller's original powered-off state after rolling back.
        Invoke-WincentVmrun -Arguments @('stop', $Vm.Vmx, 'hard') `
            -AllowFailure -TimeoutSeconds 120 | Out-Null
        Start-Sleep -Seconds 2
    }
    $list = Invoke-WincentVmrun -Arguments @('list') -TimeoutSeconds 60
    $nowRunning = @($list.Output -split "`r?`n" | Where-Object { $_.Trim() -ieq $Vm.Vmx }).Count -gt 0
    if ($nowRunning -ne $Vm.WasRunning) {
        throw 'VM power state differs from the baseline after rollback'
    }
    $Vm.SnapshotReverted = $true
    if (-not $KeepSnapshot) {
        Invoke-WincentVmrun -Arguments @('deleteSnapshot', $Vm.Vmx, $Vm.SnapshotName) `
            -AllowFailure -TimeoutSeconds 300 | Out-Null
    }
}

function Copy-WincentToGuest {
    param(
        [Parameter(Mandatory = $true)][string]$HostPath,
        [Parameter(Mandatory = $true)][string]$GuestPath
    )
    Invoke-WincentVmrun -Arguments @(
        'copyFileFromHostToGuest', (Get-WincentVmContext).Vmx, $HostPath, $GuestPath
    ) -Guest -TimeoutSeconds 300 | Out-Null
}

function Copy-WincentFromGuest {
    param(
        [Parameter(Mandatory = $true)][string]$GuestPath,
        [Parameter(Mandatory = $true)][string]$HostPath
    )
    Invoke-WincentVmrun -Arguments @(
        'copyFileFromGuestToHost', (Get-WincentVmContext).Vmx, $GuestPath, $HostPath
    ) -Guest -TimeoutSeconds 300 | Out-Null
}

function Capture-WincentGuestScreen {
    param([Parameter(Mandatory = $true)][string]$HostPath)
    $result = Invoke-WincentVmrun -Arguments @(
        'captureScreen', (Get-WincentVmContext).Vmx, $HostPath
    ) -Guest -AllowFailure -TimeoutSeconds 60
    if ($result.ExitCode -ne 0) {
        Write-Warning "screenshot failed: $HostPath"
    }
}

function Start-WincentGuestScript {
    param(
        [Parameter(Mandatory = $true)][string]$GuestScript,
        [string[]]$Arguments = @(),
        [int]$TimeoutSeconds = 120,
        [switch]$NoWait
    )
    $vmArgs = @(
        'runProgramInGuest', (Get-WincentVmContext).Vmx
    )
    if ($NoWait) { $vmArgs += '-noWait' }
    $vmArgs += @(
        '-interactive', 'C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe',
        '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $GuestScript
    )
    $vmArgs += $Arguments
    Invoke-WincentVmrun -Arguments $vmArgs -Guest -TimeoutSeconds $TimeoutSeconds | Out-Null
}

function Wait-WincentGuestPath {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [int]$TimeoutSeconds = 1200,
        [string]$Label = '',
        [string[]]$FailurePaths = @(),
        [switch]$IgnoreFailureMarkers
    )
    if (-not $Label) { $Label = $Path }
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        if (-not $IgnoreFailureMarkers) {
            foreach ($failurePath in $FailurePaths) {
                if (Test-WincentGuestPath $failurePath) {
                    throw "guest reported failure: $failurePath"
                }
            }
        }
        if (Test-WincentGuestPath $Path) { return }
        Start-Sleep -Seconds 2
    }
    throw "timed out after ${TimeoutSeconds}s waiting for $Label"
}

function Pull-WincentGuestFiles {
    param(
        [Parameter(Mandatory = $true)][string]$GuestRoot,
        [Parameter(Mandatory = $true)][string[]]$Names,
        [string]$Destination = ''
    )
    $Vm = Get-WincentVmContext
    if (-not $Destination) { $Destination = $Vm.EvidenceDir }
    New-Item -ItemType Directory -Path $Destination -Force | Out-Null
    $pulled = 0
    foreach ($name in $Names) {
        $guestPath = "$GuestRoot\$name"
        if (Test-WincentGuestPath $guestPath) {
            Copy-WincentFromGuest $guestPath (Join-Path $Destination $name)
            $pulled++
        }
    }
    return $pulled
}

function Expand-WincentEvidenceArchive {
    param(
        [Parameter(Mandatory = $true)][string]$ZipPath,
        [string]$Destination = ''
    )
    if (-not (Test-Path -LiteralPath $ZipPath)) { return }
    $Vm = Get-WincentVmContext
    if (-not $Destination) { $Destination = Join-Path $Vm.EvidenceDir 'extracted' }
    if (Test-Path -LiteralPath $Destination) {
        Remove-Item -LiteralPath $Destination -Recurse -Force
    }
    Expand-Archive -LiteralPath $ZipPath -DestinationPath $Destination -Force
}

function Verify-WincentArchive {
    param([Parameter(Mandatory = $true)][string]$ZipPath)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($ZipPath)
    $hasher = [Security.Cryptography.SHA256]::Create()
    try {
        $entries = @{}
        foreach ($entry in $zip.Entries) {
            $entries[$entry.FullName.Replace('\', '/')] = $entry
        }
        if (-not $entries.ContainsKey('recent-before.txt')) {
            throw 'Archive has no baseline manifest'
        }
        $reader = [IO.StreamReader]::new($entries['recent-before.txt'].Open())
        try { $manifest = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $verified = 0
        foreach ($line in ($manifest -split "`r?`n")) {
            if (-not $line -or $line -eq '<absent>' -or $line.StartsWith('directory|')) { continue }
            $parts = $line -split '\|'
            if ($parts.Count -ne 3) { throw 'Malformed baseline manifest in archive' }
            $name = 'original/Recent/' + $parts[0].Replace('\', '/')
            $entry = $entries[$name]
            if (-not $entry -or $entry.Length -ne [long]$parts[1]) {
                throw "Missing or truncated archived backup: $name"
            }
            $stream = $entry.Open()
            try {
                $hash = [BitConverter]::ToString($hasher.ComputeHash($stream)).Replace('-', '')
            } finally { $stream.Dispose() }
            if ($hash -ne $parts[2]) { throw "Archived backup hash mismatch: $name" }
            $verified++
        }
        [ordered]@{ verified = $true; original_files_verified = $verified } |
            ConvertTo-Json | Set-Content -LiteralPath (Join-Path (Get-WincentVmContext).EvidenceDir 'archive-verification.json') -Encoding UTF8
    } finally {
        $hasher.Dispose()
        $zip.Dispose()
    }
}

function Get-WincentTestExecutable {
    param([switch]$SkipBuild)
    $Vm = Get-WincentVmContext
    Write-WincentLog 'building library test executable'
    Push-Location $Vm.RepoRoot
    try {
        $messages = & cargo test --release --lib --no-run --message-format=json
        if ($LASTEXITCODE -ne 0) { throw "cargo test --no-run failed with exit $LASTEXITCODE" }
    } finally {
        Pop-Location
    }
    $artifacts = @($messages | Where-Object { $_ -match '^\s*\{' } |
        ForEach-Object { $_ | ConvertFrom-Json } |
        Where-Object { $_.reason -eq 'compiler-artifact' -and $_.target.name -eq 'wincent' -and $_.executable })
    if ($artifacts.Count -ne 1) {
        throw "expected exactly one compiled wincent test executable, found $($artifacts.Count)"
    }
    $path = $artifacts[0].executable
    $hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
    Write-WincentLog "test executable: $path sha256=$hash"
    return [pscustomobject]@{ Path = $path; Hash = $hash }
}

function Copy-WincentSourceEvidence {
    param([Parameter(Mandatory = $true)][string[]]$Suite)
    $Vm = Get-WincentVmContext
    Push-Location $Vm.RepoRoot
    try {
        @(& rustc --version; & cargo --version) |
            Set-Content -LiteralPath (Join-Path $Vm.EvidenceDir 'toolchain.txt') -Encoding UTF8
        & git diff --no-ext-diff | Set-Content -LiteralPath (Join-Path $Vm.EvidenceDir 'source.diff') -Encoding UTF8
        & git status --short | Set-Content -LiteralPath (Join-Path $Vm.EvidenceDir 'source-status.txt') -Encoding UTF8
        (& git rev-parse HEAD | Out-String).Trim() |
            Set-Content -LiteralPath (Join-Path $Vm.EvidenceDir 'source-commit.txt') -Encoding UTF8
    } finally {
        Pop-Location
    }
    $librarySource = Join-Path $Vm.EvidenceDir 'library-source'
    if (-not (Test-Path -LiteralPath $librarySource)) {
        Copy-Item -LiteralPath (Join-Path $Vm.RepoRoot 'src') -Destination $librarySource -Recurse
        Copy-Item -LiteralPath (Join-Path $Vm.RepoRoot 'Cargo.toml'), (Join-Path $Vm.RepoRoot 'Cargo.lock') `
            -Destination $librarySource
    }
    $harnessSource = Join-Path $Vm.EvidenceDir 'harness-source'
    if (-not (Test-Path -LiteralPath $harnessSource)) {
        Copy-Item -LiteralPath (Join-Path $Vm.RepoRoot 'tests\vm') -Destination $harnessSource -Recurse
    }
    $suiteSourceRoot = Join-Path $Vm.EvidenceDir 'suite-source'
    New-Item -ItemType Directory -Path $suiteSourceRoot -Force | Out-Null
    foreach ($suiteName in $Suite) {
        $source = Join-Path $Vm.RepoRoot "tests\$suiteName"
        if (Test-Path -LiteralPath $source) {
            $destination = Join-Path $suiteSourceRoot $suiteName
            New-Item -ItemType Directory -Path $destination -Force | Out-Null
            Get-ChildItem -LiteralPath $source -File -Force |
                Where-Object { $_.Name -ne '.env' } |
                Copy-Item -Destination $destination
        }
    }
}

function Assert-WincentProfileEnvironment {
    param(
        [Parameter(Mandatory = $true)]$Environment,
        [Parameter(Mandatory = $true)]$Profile
    )
    $detected = Get-WincentPropertyValue -Object $Environment -Name 'detected_platform'
    $reported = Get-WincentPropertyValue -Object $Environment -Name 'platform'
    $platform = if ($detected) { [string]$detected } else { [string]$reported }
    if ($platform -ne $Profile.platform) {
        throw "guest platform $platform != profile platform $($Profile.platform)"
    }
    $build = [int](Get-WincentPropertyValue -Object $Environment -Name 'os_build')
    if ($build -lt [int]$Profile.min_build -or $build -gt [int]$Profile.max_build) {
        throw "guest build $build is outside profile $($Profile.name) range $($Profile.min_build)-$($Profile.max_build)"
    }
    $Vm = Get-WincentVmContext
    [ordered]@{
        profile = $Profile.name
        platform = $platform
        os_build = $build
        ubr = Get-WincentPropertyValue -Object $Environment -Name 'ubr'
        expected_destlist = $Profile.expected_destlist
        direct_write = $Profile.direct_write
        recent_tracking = $Profile.recent_tracking
        validated = $true
    } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $Vm.EvidenceDir 'profile-validation.json') -Encoding UTF8
}

function Write-WincentHostResult {
    param(
        [Parameter(Mandatory = $true)][bool]$Passed,
        [string]$Failure = ''
    )
    $Vm = Get-WincentVmContext
    if (-not $Vm.EvidenceDir) { return }
    [ordered]@{
        run_id = $Vm.RunId
        suite = $Vm.Suite
        profile = $Vm.ProfileName
        vmx = $Vm.Vmx
        snapshot = $Vm.SnapshotName
        snapshot_created = $Vm.SnapshotCreated
        snapshot_reverted = $Vm.SnapshotReverted
        initially_running = $Vm.WasRunning
        passed = $Passed
        failure = if ($Failure) { $Failure } else { $null }
    } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $Vm.EvidenceDir 'host-result.json') -Encoding UTF8
    $Vm.HostResultWritten = $true
}

function Write-WincentMatrix {
    param(
        [Parameter(Mandatory = $true)][bool]$Passed,
        [string]$Failure = ''
    )
    $Vm = Get-WincentVmContext
    if (-not $Vm.EvidenceDir) { return }
    $environmentPath = Join-Path $Vm.EvidenceDir 'environment.json'
    $environment = if (Test-Path -LiteralPath $environmentPath) {
        Get-Content -LiteralPath $environmentPath -Raw | ConvertFrom-Json
    } else { $null }
    $validationPath = Join-Path $Vm.EvidenceDir 'profile-validation.json'
    $validation = if (Test-Path -LiteralPath $validationPath) {
        Get-Content -LiteralPath $validationPath -Raw | ConvertFrom-Json
    } else { $null }
    $build = if ($environment) {
        Get-WincentPropertyValue -Object $environment -Name 'os_build'
    } elseif ($validation) {
        Get-WincentPropertyValue -Object $validation -Name 'os_build'
    } else { $null }
    $ubr = if ($environment) {
        Get-WincentPropertyValue -Object $environment -Name 'ubr'
    } elseif ($validation) {
        Get-WincentPropertyValue -Object $validation -Name 'ubr'
    } else { $null }
    @([ordered]@{
        suite = $Vm.Suite
        profile = $Vm.ProfileName
        platform = $Vm.Platform
        os_build = if ($null -ne $build) { [int]$build } else { $null }
        ubr = $ubr
        expected_destlist = $Vm.Profile.expected_destlist
        direct_write = $Vm.Profile.direct_write
        recent_tracking = $Vm.Profile.recent_tracking
        passed = $Passed
        failure = if ($Failure) { $Failure } else { $null }
    }) | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $Vm.EvidenceDir 'matrix.json') -Encoding UTF8
}

Export-ModuleMember -Function *
