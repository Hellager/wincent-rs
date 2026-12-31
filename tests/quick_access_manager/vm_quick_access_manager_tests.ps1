# Windows PowerShell 5.1. Invoked only by the guarded VM guest runner.
param(
    [Parameter(Mandatory = $true)][string]$Root,
    [ValidateSet('smoke', 'api', 'full', 'parity')][string]$Suite = 'full',
    [switch]$IncludeDestListUnitTests,
    [switch]$EmptyItemsStress,
    [switch]$ClearStress,
    [switch]$RemoveItemsStress,
    [switch]$AddEntries,
    [switch]$EditBoundaries,
    [switch]$P0Boundaries,
    [switch]$UsageBoundaries
)

$ErrorActionPreference = 'Stop'
$UnitExe = Join-Path $Root 'library-unit-tests.exe'
$SuiteExe = Join-Path $Root 'quick-access-manager.exe'
$UnitLog = Join-Path $Root 'unit-tests.log'
$UnitList = Join-Path $Root 'unit-tests-list.txt'
$UnitCount = Join-Path $Root 'unit-tests-count.txt'
$SuiteLog = Join-Path $Root 'test.log'

function Invoke-ParityCases {
    # Each Rust case creates checks.tsv from scratch and restores the same
    # original Recent backup before exercising its own targets.
    $names = @('manager_comparison_vm', 'visibility_verify_vm', 'existing_usage_display_vm')
    $caseDir = Join-Path $Root 'parity'
    New-Item -ItemType Directory -Path $caseDir -ErrorAction Stop | Out-Null
    $reports = @()
    $merged = @()
    $checksPath = Join-Path $Root 'checks.tsv'
    try {
        foreach ($name in $names) {
            $case = "quick_access_manager_diagnostics::$name"
            if (-not $ignoredNames.ContainsKey($case)) { throw "Missing VM test: $case" }
            [IO.File]::AppendAllText($SuiteLog, "=== $case ===`r`n")
            $caseLog = Join-Path $caseDir "$name.log"
            $command = "`"$SuiteExe`" --ignored --exact $case --nocapture > `"$caseLog`" 2>&1"
            & cmd.exe /d /c $command
            $code = $LASTEXITCODE
            $output = Get-Content -LiteralPath $caseLog -Raw -Encoding UTF8
            [IO.File]::AppendAllText($SuiteLog, "$output`r`n")
            $rows = @()
            if (Test-Path -LiteralPath $checksPath) {
                $saved = Join-Path $caseDir "$name.tsv"
                Move-Item -LiteralPath $checksPath -Destination $saved
                $rows = @(Import-Csv -LiteralPath $saved -Delimiter "`t" -Encoding UTF8)
            }
            $done = @($rows | Where-Object { $_.id -eq 'suite.completed' -and $_.ok -eq 'true' })
            $failed = @($rows | Where-Object { $_.ok -ne 'true' })
            $passed = $code -eq 0 -and $done.Count -eq 1 -and $rows.Count -gt 1 -and $failed.Count -eq 0
            $reports += [pscustomobject]@{
                name = $name
                exit_code = $code
                checks = $rows.Count
                failures = $failed.Count
                completed = $done.Count -eq 1
                passed = $passed
            }
            foreach ($row in $rows) {
                $row.id = "$name.$($row.id)"
                $merged += $row
            }
            if (-not $passed) { throw "Parity case failed or incomplete: $case (exit=$code)" }
        }
        $merged += [pscustomobject]@{ id = 'suite.completed'; ok = 'true'; detail = 'parity' }
    } finally {
        ConvertTo-Json -InputObject $reports | Set-Content "$Root\parity-cases.json" -Encoding UTF8
        $merged | Export-Csv -LiteralPath $checksPath -Delimiter "`t" -Encoding UTF8 -NoTypeInformation
    }
}

try {
    $listed = @(& $UnitExe '--list' 2>&1)
    if ($LASTEXITCODE -ne 0) { throw "Listing library tests failed: $LASTEXITCODE" }
    $ignored = @(& $UnitExe '--list' '--ignored' 2>&1)
    if ($LASTEXITCODE -ne 0) { throw "Listing ignored library tests failed: $LASTEXITCODE" }
    $ignoredNames = @{}
    foreach ($line in $ignored) {
        if ([string]$line -match '^(?<name>.+): test$') {
            $ignoredNames[$Matches.name] = $true
        }
    }
    $tests = @(
        $listed | ForEach-Object {
            if ([string]$_ -match '^(?<name>.+): test$') { $Matches.name }
        } | Where-Object {
            $_ -and -not $ignoredNames.ContainsKey($_) -and
            ($IncludeDestListUnitTests -or $_ -notmatch '^destlist::')
        }
    )
    if ($tests.Count -eq 0) { throw 'No non-destlist library tests were discovered' }
    $tests | Set-Content -LiteralPath $UnitList -Encoding UTF8
    Set-Content -LiteralPath $UnitLog -Value '' -Encoding UTF8

    $passed = 0
    foreach ($test in $tests) {
        # PS 5.1 Add-Content tries to read the stream to detect its encoding
        # and can fail when another process is collecting the log.
        [IO.File]::AppendAllText($UnitLog, "=== $test ===`r`n")
        $command = "`"$UnitExe`" `"$test`" --exact --test-threads=1 --nocapture >> `"$UnitLog`" 2>&1"
        & cmd.exe /d /c $command
        if ($LASTEXITCODE -ne 0) { throw "Library test failed: $test" }
        $passed++
    }
    Set-Content -LiteralPath $UnitCount -Value $passed -Encoding ASCII

    if ($Suite -eq 'parity') {
        Invoke-ParityCases
        exit 0
    }
    $case = if ($UsageBoundaries) {
        'quick_access_manager_diagnostics::usage_boundaries::usage_boundaries_vm'
    } elseif ($P0Boundaries) {
        'quick_access_manager_diagnostics::p0_boundaries_vm'
    } elseif ($EditBoundaries) {
        'quick_access_manager_diagnostics::edit_boundaries_vm'
    } elseif ($AddEntries) {
        'quick_access_manager_diagnostics::add_entries_vm'
    } elseif ($RemoveItemsStress) {
        'quick_access_manager_diagnostics::remove_items_stress'
    } elseif ($EmptyItemsStress) {
        'quick_access_manager_diagnostics::empty_items_stress'
    } elseif ($ClearStress) {
        'quick_access_manager_diagnostics::clear_stress_vm'
    } elseif ($Suite -eq 'smoke') {
        'quick_access_manager_diagnostics::quick_access_manager_smoke'
    } elseif ($Suite -eq 'api') {
        'quick_access_manager_diagnostics::quick_access_manager_api'
    } else {
        'quick_access_manager_diagnostics::quick_access_manager'
    }
    $command = "`"$SuiteExe`" --ignored --exact $case --nocapture >> `"$SuiteLog`" 2>&1"
    & cmd.exe /d /c $command
    exit $LASTEXITCODE
} catch {
    $log = if (Test-Path -LiteralPath $UnitCount) { $SuiteLog } else { $UnitLog }
    [IO.File]::AppendAllText($log, ($_ | Out-String))
    exit 1
}
