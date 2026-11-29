# Устанавливает побайтно принятую книгу и экспорт после полного аудита; пользовательские процессы не закрывает.
$ErrorActionPreference='Stop'
$root=(Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../..')).Path
$audit=Get-Content -LiteralPath (Join-Path $PSScriptRoot 'FinalAcceptanceAudit.json') -Raw -Encoding UTF8|ConvertFrom-Json
if($audit.Status -cne 'PASS_FULL_SCOPE'){throw 'Full audited acceptance is required.'}
$output=(Resolve-Path -LiteralPath (Join-Path $root 'workbook/output')).Path
$candidate=(Resolve-Path -LiteralPath (Join-Path $root 'workbook/candidates/CircleOpening')).Path
$backup=Join-Path $PSScriptRoot 'BeforeDelivery'
$pairs=@(
 @{Name='RC_Section_NDM.xlsm';ExpectedOld='CA57445B6AFFC701041B399ABBB57E16EFDFF5703BF02B568BA4EBA4200BC1D2';ExpectedNew=$audit.SourceSHA256;Stage='RC_Section_NDM.release-pending.xlsm'},
 @{Name='VBA_All_Code.txt';ExpectedOld='103F9E10E4144FEB13A0EF3A7B8FA77804EA5E0F2FE7D2BCF0D5A28A822092A8';ExpectedNew=$audit.ExportSHA256;Stage='VBA_All_Code.release-pending.txt'}
)
$unrelated=Join-Path $output 'NDM_Test_1232_30/RC_Section_NDM_execution_report.txt'
$unrelatedHash=(Get-FileHash -LiteralPath $unrelated).Hash
foreach($pair in $pairs){
 $target=Join-Path $output $pair.Name
 $source=Join-Path $candidate $pair.Name
 $stage=Join-Path $output $pair.Stage
 $currentHash=(Get-FileHash -LiteralPath $target).Hash
 if($currentHash -cne $pair.ExpectedOld -and $currentHash -cne $pair.ExpectedNew){throw ('Late changes must be preserved before installation: '+$pair.Name)}
 if((Get-FileHash -LiteralPath $source).Hash -cne $pair.ExpectedNew){throw ('Accepted source differs: '+$pair.Name)}
 if((Test-Path -LiteralPath $stage) -and (Get-FileHash -LiteralPath $stage).Hash -cne $pair.ExpectedNew){throw ('Unknown staging file: '+$stage)}
 $stream=[IO.File]::Open($target,[IO.FileMode]::Open,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)
 $stream.Dispose()
}
[void][IO.Directory]::CreateDirectory($backup)
foreach($pair in $pairs){
 $target=Join-Path $output $pair.Name
 $saved=Join-Path $backup $pair.Name
 if(-not (Test-Path -LiteralPath $saved)){
  if((Get-FileHash -LiteralPath $target).Hash -cne $pair.ExpectedOld){throw 'The original backup is missing.'}
  Copy-Item -LiteralPath $target -Destination $saved
 }
 if((Get-FileHash -LiteralPath $saved).Hash -cne $pair.ExpectedOld){throw 'Original backup is not byte-identical.'}
}
foreach($pair in $pairs){
 if((Get-FileHash -LiteralPath (Join-Path $output $pair.Name)).Hash -ceq $pair.ExpectedNew){continue}
 $stage=Join-Path $output $pair.Stage
 if(-not (Test-Path -LiteralPath $stage)){Copy-Item -LiteralPath (Join-Path $candidate $pair.Name) -Destination $stage}
 if((Get-FileHash -LiteralPath $stage).Hash -cne $pair.ExpectedNew){throw 'Staged release differs.'}
 $atomicBackup=Join-Path $backup ('Atomic_'+[Guid]::NewGuid().ToString('N')+'_'+$pair.Name) # Непустой путь исключает преобразование $null в пустую строку при вызове .NET.
 [IO.File]::Replace($stage,(Join-Path $output $pair.Name),$atomicBackup,$true)
 if((Get-FileHash -LiteralPath (Join-Path $output $pair.Name)).Hash -cne $pair.ExpectedNew){throw 'Installed release differs.'}
}
if((Get-FileHash -LiteralPath $unrelated).Hash -cne $unrelatedHash){throw 'Unrelated user report changed.'}
$proof=[ordered]@{Status='INSTALLED_BYTE_IDENTICAL_TO_FULL_PASS';SourceCommit=$audit.SourceCommit;WorkbookSHA256=$audit.SourceSHA256;ExportSHA256=$audit.ExportSHA256;OutputDirectory=$output;OriginalsPreserved=$true;OriginalWorkbookSHA256=$pairs[0].ExpectedOld;OriginalExportSHA256=$pairs[1].ExpectedOld;BackupDirectory=$backup;LateUserChangesPresent=$false;UnrelatedReportSHA256=$unrelatedHash;UnrelatedReportUnchanged=$true;ExcelOrCADClosed=$false;NativeNewDropdownCheck='Delegated to user; not claimed';InstalledUTC=[DateTimeOffset]::UtcNow.ToString('o');MainPublicationStillRequired=$true}
$proof|ConvertTo-Json -Depth 4|Set-Content -LiteralPath (Join-Path $PSScriptRoot 'OutputInstallProof.json') -Encoding UTF8
Write-Output ('INSTALLED: '+$audit.SourceSHA256+'; native export '+$audit.ExportSHA256+'; original approved files backed up; unrelated report unchanged.')
