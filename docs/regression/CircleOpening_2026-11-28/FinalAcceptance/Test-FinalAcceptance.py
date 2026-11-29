"""ДЛЯ ТЕСТОВ: итоговый аудит первичных доказательств до установки принятой книги."""
import hashlib
import json
import re
import shutil
import zipfile
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
OPS = Path(__file__).resolve().parent
PRIMARY = ROOT / 'docs/regression/CircleOpening_2026-11-28_Full_Run02'
DEST = ROOT / 'docs/regression/CircleOpening_2026-11-28/FinalAcceptance'
SOURCE = 'C9D74C4AA15AC97384454121C917BCB07A31D52E4634CAFCD5254051E72AC605'
EXPORT = 'FAB5D670159DE42EC7FD66B4944ABEB4EF12B7F77EACFB9493F98C2111A15384'

def test_read(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))

def test_sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()

def test_write(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')

def test_fields(line):
    return dict(part.split('=', 1) for part in line.split('|')[1:] if '=' in part)

def test_body(record):
    path = ROOT / record['Report']
    assert test_sha(path) == record['ReportSHA256'], record['ID']
    body = path.read_text(encoding='utf-8-sig')
    assert not re.search(r'(?m)^(FAIL[: ]|RUNTIME ERROR|SCRIPT ERROR|WATCHDOG_FAILURE|RESTORE ERROR|CLEANUP ERROR)', body)
    assert not re.search(r'(?m)^TOTAL[^\r\n]*failed=[1-9]', body)
    return body

assert not DEST.exists(), 'Do not overwrite accepted evidence'
goal = test_read(PRIMARY / 'GoalAcceptance.json')
release = test_read(PRIMARY / 'ReleaseAcceptance.json')
combined = test_read(PRIMARY / 'CompleteCurrentAcceptance.json')
core = test_read(OPS / 'Run02.CoreAudit.json')
for value in (goal, release, combined):
    assert value['Status'] == 'PASS' and value['SourceSHA256'] == SOURCE
assert release['ProtectedFilesUnchanged'] and combined['SameWorkbookBytes'] and combined['SingleInvocation']
assert combined['CoreSuites'] == 202 and combined['FocusedSingleCases'] == 122
assert core['Status'] == 'PASS_CORE_202_ONLY' and core['NoCoreExecutions'] == core['YesCoreExecutions'] == 101
for row in core['Groups']:
    assert row['Passed'] and test_sha(ROOT / row['Report']) == row['ReportSHA256']
focus = PRIMARY / 'Focused'
run = test_read(focus / 'Run.json')
accepted = test_read(focus / 'Acceptance.json')
inputs = test_read(focus / 'Probe/InputManifest.json')
assert run['Status'] == 'COMPLETED_PENDING_REVIEW' and run['ProtectedInputsUnchanged']
assert accepted['Status'] == 'PASS' and not accepted['Errors'] and accepted['IndividualCases'] == 122
assert accepted['SourceSHA256'] == run['SourceSHA256'] == inputs['SourceSHA256'] == SOURCE
assert run['ElapsedSeconds'] <= 3600 and datetime.fromisoformat(run['FinishedUTC']) <= datetime.fromisoformat(run['DeadlineUTC'])
for row in run['ProtectedInputs']:
    assert test_sha(Path(row['Path'])) == row['SHA256']
assert all(row['Passed'] for row in run['Records'])
assert len({row['ID'] for row in run['Records']}) == len(run['Records']) == 26
records = {row['ID']: row for row in run['Records']}
case_groups, max_seconds, cases = [], 0.0, 0
report_hashes = {}
for row in run['Records']:
    if row.get('Macro'):
        body = test_body(row)
        report_hashes[row['ID']] = row['ReportSHA256']
        if 'TestRunFocusedAcceptanceCases' in row['Macro']:
            group = next(g for g in inputs['Groups'] if (g['Shape'], g['Group']) == (row['Argument1'], row['Argument2']))
            input_path = Path(group['Report'])
            assert test_sha(input_path) == group['ReportSHA256']
            ids = [test_fields(line)['id'] for line in input_path.read_text(encoding='utf-8-sig').splitlines() if line.startswith('FOCUSED_INPUT|')]
            times = [test_fields(line) for line in body.splitlines() if line.startswith('FOCUSED_TIME|')]
            expected = 8 if row['Argument2'] == 'Generated' else 23 if row['Argument2'] == 'Saved' else 6
            assert [x['id'] for x in times] == ids and len(ids) == len(set(ids)) == expected
            assert [test_fields(line)['id'] for line in body.splitlines() if line.startswith('FOCUSED_COMPARE|')] == [x for x in ids if x != 'zero']
            local_max = max(float(x['elapsedSec']) for x in times)
            assert local_max <= 10
            max_seconds = max(max_seconds, local_max)
            cases += expected
            case_groups.append({'ID': row['ID'], 'Cases': expected, 'MaximumSeconds': local_max})
        if row['ID'].startswith(('Batch15_', 'Stability_', 'AsymmetricSteel_')) or 'TestRunFocusedAcceptanceCases' in row['Macro']:
            assert 'RESULTS_SAVE_REOPEN:' in body and 'STATUS_STYLE_SAVE_REOPEN:' in body and 'equal=False' not in body
assert len(case_groups) == 12 and cases == 122
batch_times = {}
for mode in ('No', 'Yes'):
    body = test_body(records['Batch15_' + mode])
    ids = [test_fields(line)['id'] for line in body.splitlines() if line.startswith('FOCUSED_COMPARE|')]
    times = [test_fields(line) for line in body.splitlines() if line.startswith('CORE_BATCH_TIME|')]
    assert len(ids) == len(set(ids)) == 15 and len(times) == 1 and float(times[0]['seconds']) <= 10
    batch_times[mode] = float(times[0]['seconds'])
    assert records['Stability_' + mode]['Passed'] and records['AsymmetricSteel_' + mode]['Passed']
assert records['OutputPresentation']['Passed']
independent = test_read(focus / 'Independent.json')
assert independent['Passed'] and independent['SourceSHA256'] == SOURCE and independent['ModelCount'] == 5
assert independent['ReportHashes'] == report_hashes and test_sha(focus / 'IndependentVerifier.py') == independent['VerifierSHA256']
assert independent['IndependentIntegrals'] == len(independent['Controls']) == 563
assert independent['ReviewedNumFailStates'] == len(independent['Failures']) == 7
assert not independent['Unsupported'] and all(x['Passed'] for x in independent['Controls'] + independent['Failures'])
assert all(x['Classification'] == 'ProvenImpossibleByNecessaryForceBounds' for x in independent['Failures'])
assert all(x['Covered'] for x in independent['NumericalMessages'])
native = test_read(focus / 'NativeCAD/Stage.json')
names = {'RunRealAutoCADFarOriginTests', 'RunRealAutoCADFarCapacityTests'}
assert native['Passed'] and not native['UserDocumentsUsed'] and {x['Macro'] for x in native['Results']} == names
native_pids = []
for row in native['Results']:
    folder = focus / 'NativeCAD' / row['Macro']
    invocation = test_read(folder / 'NativeInvocation.json')
    identity = test_read(folder / 'NativeCADIdentity.json')
    ownership = test_read(folder / 'NativeCADOwnership.json')
    assert invocation['Passed'] and invocation['SourceSHA256'] == SOURCE and invocation['SourceUnchanged']
    assert invocation['RunnerSHA256'] == native['RunnerSHA256'] == test_sha(focus / 'NativeCAD/NativeRunner.ps1')
    assert test_sha(folder / 'NativeCAD.txt') == row['ReportSHA256']
    assert invocation['OwnedCadPID'] == invocation['LaunchedCadPID'] == identity['OwnedPID'] == ownership['OwnedPID']
    assert invocation['LaunchedCadStartTicks'] == ownership['StartTicks'] and not ownership['UserDocumentsUsed'] and not identity['UserDocumentsUsed']
    assert identity['Executable'].lower().endswith('acad.exe') and Path(identity['Executable']).is_file()
    assert Path(invocation['ConnectionDrawing']).resolve().is_relative_to(folder.resolve())
    native_pids.append(invocation['OwnedCadPID'])
supplement_macros = ['modTestBatchCalculation.RunZeroLoadCombinationTests', 'modTestTorsionPost.RunTorsionOnlyTests', 'modTestWorkbookInterface.RunAudit03ExcelGuardTests', 'modTestWorkbookInterface.RunTestCalculationFreshnessWorkflow', 'modTestBatchCalculation.RunNormativeStabilityTests', 'modTestBatchCalculation.RunNormativePartialBranchFailureTest', 'modTestCrackWidth.RunNormativeBoundaryTests']
opening_macros = ['modTestOptionalOpenings.RunDefaultGeometryInputTests', 'modTestOptionalOpenings.RunOptionalOpeningTests', 'modTestOptionalOpenings.RunOptionalOpeningWorkbookTests']
for directory, count, macros in [('Supplement', 14, supplement_macros), ('OpeningReleaseGate', 6, opening_macros)]:
    value = test_read(PRIMARY / directory / 'Acceptance.json')
    assert value['Status'] == 'PASS' and value['SourceSHA256'] == SOURCE and value['ExpectedExecutions'] == count
    assert [x['Mode'] for x in value['Results']] == ['No', 'Yes']
    for row in value['Results']:
        assert row['Passed'] and row['ExitCode'] == 0 and row['Macros'] == macros
        body = (ROOT / row['Report']).read_text(encoding='utf-8-sig')
        assert test_sha(ROOT / row['Report']) == row['ReportSHA256']
        assert re.findall(r'(?m)^SUITE_STARTED: ([^;]+);', body) == macros == re.findall(r'(?m)^SUITE_FINISHED: ([^;]+);', body)
        assert not re.search(r'(?m)^(FAIL[: ]|RUNTIME ERROR|SCRIPT ERROR|WATCHDOG_FAILURE)', body)
        assert 'GLOBAL_MODE: General.DiagramExtension=' + row['Mode'] + ';' in body
        assert 'WATCHDOG_COMPLETED: exit=0; source unchanged=True' in body
        assert test_read(Path(str(ROOT / row['Report']) + '.ProcessClosure.json'))['Passed']
assert test_sha(PRIMARY / 'Source/RC_Section_NDM.xlsm') == test_sha(ROOT / 'workbook/candidates/CircleOpening/RC_Section_NDM.xlsm') == SOURCE
assert test_sha(ROOT / 'workbook/candidates/CircleOpening/VBA_All_Code.txt') == EXPORT
first = test_read(OPS / 'Run01PrimaryHashes.json')
assert len(first['Files']) == 142 and all(test_sha(ROOT / x['Path']) == x['SHA256'] for x in first['Files'])
proof = {'Status': 'PASS_FULL_SCOPE', 'SourceCommit': core['SourceCommit'], 'SourceSHA256': SOURCE, 'ExportSHA256': EXPORT, 'CoreExecutions': 202, 'FocusedCases': cases, 'FocusedCaseGroups': case_groups, 'MaximumSingleCaseSeconds': max_seconds, 'Batch15Seconds': batch_times, 'FocusedElapsedSeconds': run['ElapsedSeconds'], 'NativeCADMacros': sorted(names), 'NativeCADOwnPIDs': native_pids, 'IndependentIntegrals': 563, 'ReviewedNumFailStates': 7, 'NumFailReview': 'All seven independently proven impossible by necessary force bounds; production statuses unchanged', 'SupplementExecutions': 14, 'OpeningDefaultExecutions': 6, 'SameWorkbookBytes': True, 'FirstFailedRun142FilesUnchanged': True, 'NativeNewDropdownCheck': 'Explicitly delegated to user; not claimed as native UI PASS', 'VerifiedBeforeOutputInstallation': True, 'MainMerged': False, 'VerifiedUTC': datetime.now(timezone.utc).isoformat()}
DEST.mkdir()
test_write(DEST / 'FinalAudit.json', proof)
shutil.copyfile(__file__, DEST / 'Test-FinalAcceptance.py')
copies = {'GoalAcceptance.json': 'GoalAcceptance.json', 'ReleaseAcceptance.json': 'ReleaseAcceptance.json', 'CompleteCurrentAcceptance.json': 'CompleteCurrentAcceptance.json', 'Focused/Acceptance.json': 'FocusedAcceptance.json', 'Focused/NativeCAD/Stage.json': 'NativeCADStage.json', 'Supplement/Acceptance.json': 'SupplementAcceptance.json', 'OpeningReleaseGate/Acceptance.json': 'OpeningGateAcceptance.json'}
for src, dst in copies.items():
    shutil.copyfile(PRIMARY / src, DEST / dst)
archive = DEST / 'FullRun02Primary.zip'
files, excluded = [], []
with zipfile.ZipFile(archive, 'x', zipfile.ZIP_DEFLATED, compresslevel=9) as output:
    for path in sorted(PRIMARY.rglob('*')):
        if not path.is_file():
            continue
        record = {'Path': path.relative_to(ROOT).as_posix(), 'Bytes': path.stat().st_size, 'SHA256': test_sha(path)}
        if path.suffix.lower() == '.xlsm':
            excluded.append(record)
            continue
        output.write(path, record['Path'])
        files.append(record)
test_write(DEST / 'ArchiveManifest.json', {'SourceSHA256': SOURCE, 'ArchiveSHA256': test_sha(archive), 'Files': files, 'UnmodifiedWorkbookCopiesRetainedLocally': excluded})
test_write(OPS / 'FinalAcceptanceAudit.json', proof)
print(json.dumps({'Status': proof['Status'], 'Core': 202, 'Focused': 122, 'MaxCaseSeconds': max_seconds, 'BatchSeconds': batch_times, 'ArchiveFiles': len(files), 'ArchiveMiB': round(archive.stat().st_size / 1048576, 2)}, ensure_ascii=False))
