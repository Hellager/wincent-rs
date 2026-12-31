# Windows PowerShell 5.1. Invoked only by the guarded VM guest runner.
param(
    [Parameter(Mandatory = $true)][string]$Root,
    [ValidateSet('smoke', 'api', 'full')][string]$Suite = 'full',
    [switch]$IncludeDestListUnitTests,
    [switch]$EmptyItemsStress,
    [switch]$ClearStress,
    [switch]$RemoveItemsStress,
    [switch]$AddEntries,
    [switch]$EditBoundaries,
    [switch]$P0Boundaries
)

$ErrorActionPreference = 'Stop'
$UnitExe = Join-Path $Root 'library-unit-tests.exe'
$SuiteExe = Join-Path $Root 'quick-access-manager.exe'
$UnitLog = Join-Path $Root 'unit-tests.log'
$UnitList = Join-Path $Root 'unit-tests-list.txt'
$UnitCount = Join-Path $Root 'unit-tests-count.txt'
$SuiteLog = Join-Path $Root 'test.log'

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
        "=== $test ===" | Add-Content -LiteralPath $UnitLog -Encoding UTF8
        $command = "`"$UnitExe`" `"$test`" --exact --test-threads=1 --nocapture >> `"$UnitLog`" 2>&1"
        & cmd.exe /d /c $command
        if ($LASTEXITCODE -ne 0) { throw "Library test failed: $test" }
        $passed++
    }
    Set-Content -LiteralPath $UnitCount -Value $passed -Encoding ASCII

    $case = if ($P0Boundaries) {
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
    $_ | Out-String | Add-Content -LiteralPath $UnitLog -Encoding UTF8
    exit 1
}
