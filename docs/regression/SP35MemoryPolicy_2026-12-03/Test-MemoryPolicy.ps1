# -------------------- ДЛЯ ТЕСТОВ --------------------
# Проверяет настоящие блоки оценки памяти с имитацией счётчиков, без запуска Excel.
$ErrorActionPreference='Stop'
$folder=Join-Path $PSScriptRoot 'MemoryPolicyTests'
if(Test-Path $folder){throw 'Use a fresh test evidence directory.'}
[void][IO.Directory]::CreateDirectory($folder)
$workspace=Get-Item -LiteralPath $PSScriptRoot
while($workspace -and -not (Test-Path -LiteralPath (Join-Path $workspace.FullName 'tools/build_workbook/Run-Audit03Watchdog.ps1'))){$workspace=$workspace.Parent}
if(-not $workspace){throw 'Repository root not found.'}
$root=$workspace.FullName
$records=@()
function Get-CimInstance { param($ClassName,$ErrorAction)
    if($script:queryFails){throw 'Test memory counter unavailable'}
    [pscustomobject]@{AvailableMBytes=$script:physicalGiB*1024;CommitLimit=40GB;CommittedBytes=40GB-$script:commitGiB*1GB}
}
function Start-Sleep { param($Seconds,$Milliseconds)
    $script:sleepCalled=$true
    throw 'Test bounded wait observed'
}
$vectors=@(
    @{Name='available';Physical=15;Commit=7;Peak=2.5;Reserve=1.5;Ready=$true},
    @{Name='boundary';Physical=4;Commit=4;Peak=2.5;Reserve=1.5;Ready=$true},
    @{Name='commit-short';Physical=15;Commit=3.99;Peak=2.5;Reserve=1.5;Ready=$false},
    @{Name='physical-short';Physical=3.99;Commit=9;Peak=2.5;Reserve=1.5;Ready=$false},
    @{Name='larger-test';Physical=15;Commit=7;Peak=6;Reserve=2;Ready=$false},
    @{Name='small-test';Physical=3;Commit=3;Peak=1.5;Reserve=1;Ready=$true},
    @{Name='counter-error';Physical=15;Commit=7;Peak=2.5;Reserve=1.5;Ready=$false;QueryFails=$true}
)
foreach($name in 'Prepare-FocusedAcceptance.ps1','Describe-FocusedAcceptance.ps1','Run-Audit03Watchdog.ps1'){
    $file=Join-Path $root ('tools/build_workbook/'+$name)
    $tokens=$null;$errors=$null
    $ast=[Management.Automation.Language.Parser]::ParseFile($file,[ref]$tokens,[ref]$errors)
    if($errors.Count){throw 'Native PowerShell parse failed.'}
    if($name -eq 'Run-Audit03Watchdog.ps1'){
        $text=[IO.File]::ReadAllText($file)
        $start=$text.IndexOf('$memoryGateStarted=')
        $end=$text.IndexOf('$process = Start-Process',$start)
        if($start-lt0-or$end-le$start){throw 'Memory block not found.'}
        $gate=[scriptblock]::Create($text.Substring($start,$end-$start))
    }else{
        $function=$ast.Find({param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Wait-TestFocusedPrepareMemory'},$true)
        . ([scriptblock]::Create($function.Extent.Text))
    }
    foreach($v in $vectors){
        $script:physicalGiB=$v.Physical;$script:commitGiB=$v.Commit;$script:queryFails=[bool]$v.QueryFails;$script:sleepCalled=$false
        $dir=Join-Path $folder ($name.Replace('.ps1','')+'_'+$v.Name)
        [void][IO.Directory]::CreateDirectory($dir)
        $report=Join-Path $dir 'Report.txt'
        $ExpectedExcelPeakGiB=$v.Peak;$ConcurrentGrowthReserveGiB=$v.Reserve
        $accepted=$false;$reason=''
        try{
            if($name -eq 'Run-Audit03Watchdog.ps1'){. $gate}else{Wait-TestFocusedPrepareMemory -EvidenceDirectory $dir -ExpectedExcelPeakGiB $v.Peak -ConcurrentGrowthReserveGiB $v.Reserve}
            $accepted=$true
        }catch{$reason=$_.Exception.Message}
        $proofPath=if($name -eq 'Run-Audit03Watchdog.ps1'){$report+'.memory.json'}else{Join-Path $dir 'MemoryBeforeExcel.json'}
        if($accepted -ne $v.Ready){throw ('Wrong decision: '+$name+'/'+$v.Name+'; '+$reason)}
        if(Test-Path $proofPath){$proof=Get-Content $proofPath -Raw|ConvertFrom-Json;if($proof.NewExcelStarted){throw 'Test must not start Excel.'};if($proof.RequiredCommitGiB -ne ($v.Peak+$v.Reserve)){throw 'Estimate not recorded.'}}
        $records+=@{Guard=$name;Case=$v.Name;Passed=$true;Accepted=$accepted;Reason=$reason;SleepIntercepted=$script:sleepCalled}
    }
}
[ordered]@{Status='PASS';Cases=$records.Count;ExcelStarted=$false;Records=$records}|ConvertTo-Json -Depth 6|Set-Content (Join-Path $folder 'Acceptance.json') -Encoding UTF8
Write-Output ('Memory policy: '+$records.Count+' cases passed; no Excel started.')
