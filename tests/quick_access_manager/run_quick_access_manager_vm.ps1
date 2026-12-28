# Compatibility wrapper for the unified VM harness.
#
# New runs should use:
#   pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2
#
# This wrapper keeps the historical suite-specific entry point working while
# sharing the common host implementation in tests/vm/VmHarness.psm1.

[CmdletBinding()]
param(
    [string]$Vmx = '',
    [string]$Vmrun = '',
    [string]$VmPassword = '',
    [string]$GuestUser = '',
    [string]$GuestPassword = '',
    [ValidateSet('', 'win10', 'win11')][string]$Platform = '',
    [string]$Profile = '',
    [string]$EvidenceDir = '',
    [string]$EnvFile = '',
    [switch]$IncludeDestListUnitTests,
    [switch]$EmptyItemsStress,
    [switch]$ClearStress,
    [switch]$RemoveItemsStress,
    [switch]$AddEntries,
    [switch]$EditBoundaries,
    [ValidateRange(1200, 7200)][int]$TimeoutSeconds = 1500,
    [switch]$SkipBuild
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$runner = Join-Path $RepoRoot 'tests\vm\run_vm_suite.ps1'

if ($SkipBuild) {
    Write-Warning 'SkipBuild is ignored; the unified runner always performs an incremental cargo build.'
}

$arguments = @{ Suite = 'full' }
if ($Vmx) { $arguments.Vmx = $Vmx }
if ($Vmrun) { $arguments.Vmrun = $Vmrun }
if ($VmPassword) { $arguments.VmPassword = $VmPassword }
if ($GuestUser) { $arguments.GuestUser = $GuestUser }
if ($GuestPassword) { $arguments.GuestPassword = $GuestPassword }
if ($Platform) { $arguments.Platform = $Platform }
if ($Profile) { $arguments.Profile = $Profile }
if ($EvidenceDir) { $arguments.EvidenceDir = $EvidenceDir }
if ($EnvFile) { $arguments.EnvFile = $EnvFile }
if ($IncludeDestListUnitTests) { $arguments.IncludeDestListUnitTests = $true }
if ($EmptyItemsStress) { $arguments.EmptyItemsStress = $true }
if ($ClearStress) { $arguments.ClearStress = $true }
if ($RemoveItemsStress) { $arguments.RemoveItemsStress = $true }
if ($AddEntries) { $arguments.AddEntries = $true }
if ($EditBoundaries) { $arguments.EditBoundaries = $true }
if ($TimeoutSeconds -gt 0) { $arguments.TimeoutSeconds = $TimeoutSeconds }

& $runner @arguments
