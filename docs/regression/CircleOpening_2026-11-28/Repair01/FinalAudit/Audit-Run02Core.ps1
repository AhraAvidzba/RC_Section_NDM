# ДЛЯ ТЕСТОВ: сверяет все первичные журналы двенадцати завершённых основных групп.
$ErrorActionPreference='Stop'
$root=(Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../..')).Path
$directory=Join-Path $root 'docs/regression/CircleOpening_2026-11-28_Full_Run02'
$run=Get-Content -LiteralPath (Join-Path $directory 'Run.json') -Raw -Encoding UTF8|ConvertFrom-Json
if($run.CompletedJobs.Count -ne 12){throw 'All twelve core groups must finish before this audit.'}
$base=@('modTestGeometry.RunGeometryTests','modTestMaterialDiagrams.RunMaterialDiagramTests','modTestSectionSolver.RunSectionSolverTests','modTestCapacitySolver.RunCapacitySolverTests','modTestCrackWidth.RunCrackWidthTests','modTestBatchCalculation.RunBatchCalculationTests','modTestWorkbookInterface.RunWorkbookInterfaceTests','modTestRegressionBaseline.RunRegressionBaselineTests')
$records=@()
foreach($job in $run.CompletedJobs){
 $path=Join-Path $root $job.Report
 $body=[IO.File]::ReadAllText($path)
 $plan=@($run.Jobs|Where-Object {$_.Mode -ceq $job.Mode -and $_.Group -ceq $job.Group})
 if($plan.Count -ne 1){throw 'Core plan has a duplicate or missing group.'}
 $expected=if($job.Group -ceq 'Full'){$base}else{@($plan[0].Macro)}
 $starts=@([regex]::Matches($body,'(?m)^SUITE_STARTED: ([^;]+);')|ForEach-Object {$_.Groups[1].Value})
 $ends=@([regex]::Matches($body,'(?m)^SUITE_FINISHED: ([^;]+);')|ForEach-Object {$_.Groups[1].Value})
 $failures=@([regex]::Matches($body,'(?m)^(FAIL[: ]|RUNTIME ERROR|SCRIPT ERROR|WATCHDOG_FAILURE|RESTORE ERROR|CLEANUP ERROR)[^\r\n]*')|ForEach-Object Value)
 $failedTotals=@([regex]::Matches($body,'(?m)^TOTAL[^\r\n]*failed=[1-9][0-9]*[^\r\n]*')|ForEach-Object Value)
 $closure=Get-Content -LiteralPath ($path+'.ProcessClosure.json') -Raw -Encoding UTF8|ConvertFrom-Json
 $passed=$job.ExitCode -eq 0 -and $expected.Count -eq $job.ExpectedSuites -and ($starts -join ',') -ceq ($expected -join ',') -and ($ends -join ',') -ceq ($expected -join ',') -and $failures.Count -eq 0 -and $failedTotals.Count -eq 0 -and $closure.Passed -and $body.Contains('GLOBAL_MODE: General.DiagramExtension='+$job.Mode+';') -and $body.Contains('SOURCE_SHA256: '+$run.SourceSHA256) -and $body.Contains('WATCHDOG_COMPLETED: exit=0; source unchanged=True')
 $records+=@{Group=$job.Group;Mode=$job.Mode;Suites=$starts.Count;Expected=$job.ExpectedSuites;Passed=$passed;Failures=$failures;FailedTotals=$failedTotals;ProcessClosed=$closure.Passed;Report=$job.Report;ReportSHA256=(Get-FileHash -LiteralPath $path).Hash;ExactMacros=$expected}
}
foreach($mode in @('No','Yes')){
 $part=@($records|Where-Object {$_.Mode -ceq $mode})
 if($part.Count -ne 6 -or ($part.Group -join ',') -cne 'Full,Geometry,SP35,Recipes,SavedOffsets,CurrentFeatures' -or ($part|Measure-Object -Property Suites -Sum).Sum -ne 101){throw ('Incomplete core mode: '+$mode)}
}
if(@($records|Where-Object {-not $_.Passed}).Count -gt 0){throw 'A primary core report needs review.'}
if((Get-FileHash -LiteralPath $run.FrozenWorkbook).Hash -cne $run.SourceSHA256){throw 'Frozen source changed.'}
$audit=[ordered]@{Status='PASS_CORE_202_ONLY';GlobalAcceptance=$false;SourceSHA256=$run.SourceSHA256;SourceCommit=$run.SourceCommit;FrozenSourceUnchanged=$true;Groups=$records;NoCoreExecutions=101;YesCoreExecutions=101;ObservedUTC=[DateTimeOffset]::UtcNow.ToString('o');FocusedStillRequired=$true;SupplementStillRequired=$true;OpeningGateStillRequired=$true}
$target=Join-Path $PSScriptRoot 'Run02.CoreAudit.json'
if(Test-Path -LiteralPath $target){throw 'Core audit evidence already exists; do not overwrite.'}
$audit|ConvertTo-Json -Depth 8|Set-Content -LiteralPath $target -Encoding UTF8
Write-Output 'PRIMARY CORE AUDIT: 202 exact No/Yes executions; all source/mode/completion/closure checks passed; global acceptance remains pending.'
