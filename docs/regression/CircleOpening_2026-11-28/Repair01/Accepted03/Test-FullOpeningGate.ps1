# Test-only full-release supplement on the same frozen bytes as the primary run.
param([Parameter(Mandatory=$true)][string]$PrimaryDirectory,[Parameter(Mandatory=$true)][string]$ExpectedSHA256)
$ErrorActionPreference='Stop'
$root=(Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../..')).Path
Set-Location -LiteralPath $root
$primary=Join-Path $root $PrimaryDirectory
$run=Get-Content -LiteralPath (Join-Path $primary 'Run.json') -Raw -Encoding UTF8|ConvertFrom-Json
if($run.Status -eq 'RUNNING' -or -not $run.FinishedUTC -or $run.CompletedJobs.Count -ne 12){throw 'Primary groups must be terminal before the release supplement.'}
$source=Join-Path $primary 'Source/RC_Section_NDM.xlsm'
if((Get-FileHash -LiteralPath $source).Hash -cne $ExpectedSHA256){throw 'Frozen source differs.'}
$relative=$PrimaryDirectory+'/OpeningReleaseGate'
$directory=Join-Path $root $relative
if(Test-Path -LiteralPath $directory){throw 'Primary gate evidence must not be overwritten.'}
[void][IO.Directory]::CreateDirectory($directory)
Copy-Item -LiteralPath $PSCommandPath -Destination (Join-Path $directory 'GateRunner.ps1')
$macros=@('modTestOptionalOpenings.RunDefaultGeometryInputTests','modTestOptionalOpenings.RunOptionalOpeningTests','modTestOptionalOpenings.RunOptionalOpeningWorkbookTests')
$totals=@('TOTAL DEFAULT GEOMETRY INPUT','TOTAL OPTIONAL OPENINGS','TOTAL OPTIONAL OPENING WORKBOOK')
$records=@();$failed=$false
foreach($mode in @('No','Yes')){
    $reportRelative=$relative+'/'+$mode+'.txt'
    & (Join-Path $PSHOME 'powershell.exe') -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'tools/build_workbook/Run-Audit03Watchdog.ps1') -SourceWorkbook $source -ReportPath $reportRelative -Macro ($macros -join ',') -Mode $mode -TimeoutSeconds 1200
    $code=$LASTEXITCODE;$report=Join-Path $root $reportRelative;$body=[IO.File]::ReadAllText($report)
    $starts=@([regex]::Matches($body,'(?m)^SUITE_STARTED: ([^;]+);')|ForEach-Object {$_.Groups[1].Value})
    $ends=@([regex]::Matches($body,'(?m)^SUITE_FINISHED: ([^;]+);')|ForEach-Object {$_.Groups[1].Value})
    $errors=@([regex]::Matches($body,'(?m)^(FAIL[: ]|RUNTIME ERROR|SCRIPT ERROR|WATCHDOG_FAILURE|RESTORE ERROR|CLEANUP ERROR)[^\r\n]*')|ForEach-Object Value)
    $results=@()
    foreach($total in $totals){$matches=[regex]::Matches($body,'(?m)^'+[regex]::Escape($total)+': passed=([1-9][0-9]*); failed=0\r?$');$results+=@{Name=$total;Matches=$matches.Count;Assertions=$(if($matches.Count -eq 1){[int]$matches[0].Groups[1].Value}else{0})}}
    $closure=Get-Content -LiteralPath ($report+'.ProcessClosure.json') -Raw -Encoding UTF8|ConvertFrom-Json
    $passed=$code -eq 0 -and $errors.Count -eq 0 -and ($starts -join ',') -ceq ($macros -join ',') -and ($ends -join ',') -ceq ($macros -join ',') -and @($results|Where-Object {$_.Matches -ne 1}).Count -eq 0 -and $closure.Passed -and $body.Contains('WATCHDOG_COMPLETED: exit=0; source unchanged=True') -and (Get-FileHash -LiteralPath $source).Hash -ceq $ExpectedSHA256
    if(-not $passed){$failed=$true}
    $records+=@{Mode=$mode;Passed=$passed;ExitCode=$code;Report=$reportRelative;ReportSHA256=(Get-FileHash -LiteralPath $report).Hash;Errors=$errors;Totals=$results;ProcessClosed=$closure.Passed;Macros=$macros}
    [ordered]@{Status='RUNNING';SourceSHA256=$ExpectedSHA256;ExpectedExecutions=6;Results=$records}|ConvertTo-Json -Depth 8|Set-Content -LiteralPath (Join-Path $directory 'Acceptance.json') -Encoding UTF8
}
[ordered]@{Status=$(if($failed){'REVIEW_REQUIRED'}else{'PASS'});SourceSHA256=$ExpectedSHA256;ExpectedExecutions=6;Results=$records;FinishedUTC=[DateTimeOffset]::UtcNow.ToString('o')}|ConvertTo-Json -Depth 8|Set-Content -LiteralPath (Join-Path $directory 'Acceptance.json') -Encoding UTF8
if($failed){exit 1}
