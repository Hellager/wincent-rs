# Compatibility wrapper for the unified VM harness.
#
# New runs should use:
#   pwsh -File tests/vm/run_vm_suite.ps1 -Suite bench -Benchmark get -Profile win10-22h2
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
    [string]$EvidenceDir = '',
    [string]$Platform = '',
    [string]$Profile = '',
    [int]$Iters = 0,
    [int]$Warmup = -1,
    [string]$EnvFile = '',
    [switch]$SkipBuild
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$runner = Join-Path $RepoRoot 'tests\vm\run_vm_suite.ps1'

if ($SkipBuild) {
    Write-Warning 'SkipBuild is ignored; the unified runner always performs an incremental cargo build.'
}

$arguments = @{ Suite = 'bench'; Benchmark = 'get' }
if ($Vmx) { $arguments.Vmx = $Vmx }
if ($Vmrun) { $arguments.Vmrun = $Vmrun }
if ($VmPassword) { $arguments.VmPassword = $VmPassword }
if ($GuestUser) { $arguments.GuestUser = $GuestUser }
if ($GuestPassword) { $arguments.GuestPassword = $GuestPassword }
if ($EvidenceDir) { $arguments.EvidenceDir = $EvidenceDir }
if ($Platform) { $arguments.Platform = $Platform }
if ($Profile) { $arguments.Profile = $Profile }
if ($Iters -gt 0) { $arguments.GetIterations = $Iters }
if ($Warmup -ge 0) { $arguments.GetWarmup = $Warmup }
if ($EnvFile) { $arguments.EnvFile = $EnvFile }

& $runner @arguments
