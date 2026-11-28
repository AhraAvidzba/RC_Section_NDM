# Test controller: complete repeat and new default/opening gate; main delivery remains a separate audited step.
param([Parameter(Mandatory=$true)][string]$ExpectedWorkbookSHA256,[Parameter(Mandatory=$true)][string]$ExpectedExportSHA256)
$ErrorActionPreference='Stop'
$root=(Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../..')).Path
Set-Location -LiteralPath $root
$statePath=Join-Path $PSScriptRoot 'Run02.TaskState.json'
if(Test-Path -LiteralPath $statePath){throw 'Existing full-repeat state must not be overwritten.'}
$source='workbook/candidates/CircleOpening/RC_Section_NDM.xlsm'
$export='workbook/candidates/CircleOpening/VBA_All_Code.txt'
$relative='docs/regression/CircleOpening_2026-11-28_Full_Run02'
$directory=Join-Path $root $relative
if(Test-Path -LiteralPath $directory){throw 'Use fresh primary evidence.'}
$accepted=Get-Content -LiteralPath (Join-Path $PSScriptRoot 'RepairAcceptance.json') -Raw -Encoding UTF8|ConvertFrom-Json
if($accepted.Status -cne 'PASS' -or $accepted.WorkbookSHA256 -cne $ExpectedWorkbookSHA256 -or $accepted.ExportSHA256 -cne $ExpectedExportSHA256){throw 'The full repeat requires completed local acceptance on exact bytes.'}
if((Get-FileHash -LiteralPath $source).Hash -cne $ExpectedWorkbookSHA256 -or (Get-FileHash -LiteralPath $export).Hash -cne $ExpectedExportSHA256){throw 'Candidate/export differ from accepted bytes.'}
& git diff --quiet -- src tests tools/build_workbook
if($LASTEXITCODE -ne 0){throw 'Commit the accepted implementation before the full repeat.'}
$memory=Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory
if($memory.AvailableMBytes -lt 4096 -or ($memory.CommitLimit-$memory.CommittedBytes) -lt 8GB){throw 'Insufficient RAM/commit reserve before starting.'}
$identity=Get-Process -Id $PID
$deadline=[DateTimeOffset]::UtcNow.AddHours(16).ToString('o')
$protected=@($source,$export,'workbook/output/RC_Section_NDM.xlsm','workbook/output/VBA_All_Code.txt')
$state=[ordered]@{Status='RUNNING';Branch=(& git branch --show-current);SourceCommit=(& git rev-parse HEAD);MainAtStart=(& git rev-parse origin/main);WorkbookSHA256=$ExpectedWorkbookSHA256;ExportSHA256=$ExpectedExportSHA256;EvidenceDirectory=$relative;ControllerPID=$PID;ControllerStartUTC=$identity.StartTime.ToUniversalTime().ToString('o');StartedUTC=[DateTimeOffset]::UtcNow.ToString('o');SafetyDeadline=$deadline;SafetyDeadlineOrigin='Internal ceiling; user supplied no deadline';ForecastHours=8;CoreExecutions=202;FocusedCases=122;SupplementExecutions=14;OpeningDefaultExecutions=6;ProtectedFiles=@($protected|ForEach-Object {@{Path=$_;SHA256=(Get-FileHash -LiteralPath $_).Hash}});PreexistingUserProcesses=@(Get-Process EXCEL,acad -ErrorAction SilentlyContinue|ForEach-Object {@{PID=$_.Id;Name=$_.ProcessName;StartUTC=$_.StartTime.ToUniversalTime().ToString('o')}});MergeDone=$false;PushMainDone=$false}
function Save-TestFullRepeatState {$state|ConvertTo-Json -Depth 8|Set-Content -LiteralPath $statePath -Encoding UTF8}
Save-TestFullRepeatState
$primaryCode=1;$openingCode=1;$passed=$false
try{
    & (Join-Path $PSHOME 'powershell.exe') -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'tools/build_workbook/Run-NormativeFullAcceptance.ps1') -SourceWorkbook $source -EvidenceDirectory $relative -Deadline $deadline -ForecastHours 8
    $primaryCode=$LASTEXITCODE
    & (Join-Path $PSHOME 'powershell.exe') -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'Test-FullOpeningGate.ps1') -PrimaryDirectory $relative -ExpectedSHA256 $ExpectedWorkbookSHA256
    $openingCode=$LASTEXITCODE
    $goal=Get-Content -LiteralPath (Join-Path $directory 'GoalAcceptance.json') -Raw -Encoding UTF8|ConvertFrom-Json
    $opening=Get-Content -LiteralPath (Join-Path $directory 'OpeningReleaseGate/Acceptance.json') -Raw -Encoding UTF8|ConvertFrom-Json
    $passed=$primaryCode -eq 0 -and $openingCode -eq 0 -and $goal.Status -ceq 'PASS' -and $opening.Status -ceq 'PASS' -and $goal.SourceSHA256 -ceq $ExpectedWorkbookSHA256 -and $opening.SourceSHA256 -ceq $ExpectedWorkbookSHA256 -and $opening.ExpectedExecutions -eq 6 -and $opening.Results.Count -eq 2
    $state.Status=if($passed){'AWAITING_PRIMARY_LOG_AUDIT'}else{'REVIEW_REQUIRED'}
}catch{
    $state.Status='CONTROLLER_ERROR';$state['Error']=($_|Out-String)
    Write-Output ('CONTROLLER_ERROR: '+$_.Exception.Message)
}finally{
    $state['ProtectedFilesUnchanged']=@($state.ProtectedFiles|Where-Object {(Get-FileHash -LiteralPath $_.Path).Hash -cne $_.SHA256}).Count -eq 0
    if(-not $state.ProtectedFilesUnchanged){$passed=$false;$state.Status='PROTECTED_FILES_CHANGED_REVIEW_REQUIRED'}
    $state['FinishedUTC']=[DateTimeOffset]::UtcNow.ToString('o');$state['PrimaryExitCode']=$primaryCode;$state['OpeningExitCode']=$openingCode
    Save-TestFullRepeatState
    if(Test-Path -LiteralPath $directory){[ordered]@{Status=$(if($passed){'PASS'}else{'REVIEW_REQUIRED'});SourceSHA256=$ExpectedWorkbookSHA256;ExpectedCore=202;ExpectedFocused=122;ExpectedSupplement=14;ExpectedOpeningDefault=6;PrimaryExitCode=$primaryCode;OpeningExitCode=$openingCode;ProtectedFilesUnchanged=$state.ProtectedFilesUnchanged;FinishedUTC=$state.FinishedUTC;PrimaryLogAuditRequired=$true}|ConvertTo-Json|Set-Content -LiteralPath (Join-Path $directory 'ReleaseAcceptance.json') -Encoding UTF8}
}
if(-not $passed){exit 1}
