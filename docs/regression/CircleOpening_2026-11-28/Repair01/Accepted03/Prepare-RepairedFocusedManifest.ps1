# Test-only preparation: validates generated geometry and the exact 122-case plan, without solving.
$ErrorActionPreference='Stop'
$root=(Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../..')).Path
Set-Location -LiteralPath $root
$source='outputs/CircleOpeningFull_2026-11-28/RepairBuild03/RC_Section_NDM.xlsm'
$hash=(Get-FileHash -LiteralPath $source).Hash
$acceptance=Get-Content -LiteralPath (Join-Path $root 'docs/regression/CircleOpening_2026-11-28/Repair01/Directed02/Acceptance.json') -Raw -Encoding UTF8|ConvertFrom-Json
if($acceptance.Status -cne 'PASS' -or $acceptance.SourceSHA256 -cne $hash){throw 'Finish the addressed No/Yes gate before starting another test Excel.'}
$output='docs/regression/CircleOpening_2026-11-28/Repair01/FocusedManifest'
if(Test-Path -LiteralPath $output){throw 'Existing preflight evidence must not be overwritten.'}
$helper=Join-Path $PSScriptRoot 'CombinedForManifest.bas'
if(Test-Path -LiteralPath $helper){throw 'Existing preparation helper must not be overwritten.'}
$body=(@('CoreRegressionBatchProbe.bas','FocusedSpecialProbe.bas','FocusedForceBounds.bas')|ForEach-Object {[IO.File]::ReadAllText((Join-Path $root ('tools/build_workbook/'+$_)),[Text.Encoding]::UTF8)}) -join "`r`n"
[IO.File]::WriteAllText($helper,$body,[Text.UTF8Encoding]::new($true))
$deadline=[DateTimeOffset]::UtcNow.AddHours(1).ToString('o')
function Test-ManifestMemory {
    $memory=Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory
    if($memory.AvailableMBytes -lt 4096 -or ($memory.CommitLimit-$memory.CommittedBytes) -lt 8GB){throw 'Insufficient memory reserve for a new test Excel.'}
}
Test-ManifestMemory
& (Join-Path $PSHOME 'powershell.exe') -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'tools/build_workbook/Prepare-FocusedAcceptance.ps1') -SourceWorkbook $source -OutputDirectory $output -ExtraHelperFile '../../outputs/CircleOpeningFull_2026-11-28/CombinedForManifest.bas' -SavedFixture (Join-Path $root 'tools/build_workbook/fixtures/FocusedSavedSection.json') -DeadlineUTC $deadline
if($LASTEXITCODE -ne 0){throw 'Focused probe preparation failed.'}
Test-ManifestMemory
& (Join-Path $PSHOME 'powershell.exe') -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'tools/build_workbook/Describe-FocusedAcceptance.ps1') -ProbeDirectory $output -DeadlineUTC $deadline
if($LASTEXITCODE -ne 0){throw 'Focused input manifest failed.'}
$manifest=Get-Content -LiteralPath (Join-Path $root ($output+'/InputManifest.json')) -Raw -Encoding UTF8|ConvertFrom-Json
$cases=2*($manifest.Groups|Measure-Object -Property CasesPerMode -Sum).Sum
if(-not $manifest.Passed -or $manifest.SourceSHA256 -cne $hash -or $manifest.Groups.Count -ne 6 -or $cases -ne 122 -or $manifest.SolverExecuted -or $manifest.AcceptanceExecuted){throw 'Focused preflight did not prove the exact plan without calculation.'}
[ordered]@{Status='PASS_PREPARATION_ONLY';SourceSHA256=$hash;Groups=$manifest.Groups.Count;SingleCasesTwoModes=$cases;SolverExecuted=$false;AcceptanceExecuted=$false;FinishedUTC=[DateTimeOffset]::UtcNow.ToString('o')}|ConvertTo-Json|Set-Content -LiteralPath (Join-Path $root ($output+'/PreflightAcceptance.json')) -Encoding UTF8
