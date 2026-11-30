"""Exercise real PowerShell update functions with independent Word-shaped test doubles."""
import json
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

ROOT=Path(__file__).resolve().parents[1]
PWSH=shutil.which('pwsh.exe') or shutil.which('pwsh')

FAKES=r'''
function New-TestRange([int]$Story,[int[]]$Results,$Next=$null) {
    $fields=[pscustomobject]@{Results=$Results;Calls=0}
    $fields|Add-Member -MemberType ScriptMethod -Name Update -Value {
        $index=[Math]::Min($this.Calls,$this.Results.Count-1)
        $this.Calls++
        return $this.Results[$index]
    }
    return [pscustomobject]@{StoryType=$Story;Fields=$fields;NextStoryRange=$Next}
}
'''


@unittest.skipUnless(PWSH,'PowerShell 7 unavailable')
class WordFieldUpdateTests(unittest.TestCase):
    def run_script(self,body,*,invoke=False):
        bridge=str(ROOT/'scripts/mathtype-word.ps1').replace("'","''")
        with tempfile.TemporaryDirectory() as directory:
            source=Path(directory)/'source.docx';source.write_bytes(b'test fixture; fake Word never opens it')
            output=Path(directory)/'output.docx'
            args=f" -InputPath '{str(source).replace(chr(39),chr(39)*2)}' -OutputPath '{str(output).replace(chr(39),chr(39)*2)}'" if invoke else ''
            script=f". '{bridge}' -Action probe -LoadOnly{args}\n"+FAKES+body
            completed=subprocess.run([PWSH,'-NoLogo','-NoProfile','-NonInteractive','-Command',script],
                                     capture_output=True,text=True,encoding='utf-8',timeout=30)
            self.assertTrue(completed.stdout.strip(),completed.stderr)
            result=json.loads(completed.stdout.splitlines()[-1])
            self.assertEqual(source.read_bytes(),b'test fixture; fake Word never opens it')
            if invoke:
                self.assertEqual(output.read_text(),'diagnostic test copy')
            return completed.returncode,result

    def test_two_passes_visit_main_and_linked_header_ranges_and_emit_no_pipeline_output(self):
        code,result=self.run_script(r'''
$last=New-TestRange 7 @(0,0)
$header=New-TestRange 7 @(0,0) $last
$body=New-TestRange 1 @(0,0)
$script:Document=[pscustomobject]@{StoryRanges=@($body,$header)}
$emitted=@(Update-WordNativeFields)
@{report=$script:WordFieldUpdateReport;output_count=$emitted.Count;calls=@($body.Fields.Calls,$header.Fields.Calls,$last.Fields.Calls)}|ConvertTo-Json -Depth 12 -Compress
''')
        self.assertEqual(code,0)
        self.assertTrue(result['report']['ok']);self.assertEqual(result['report']['result'],0)
        self.assertEqual(result['output_count'],0);self.assertEqual(result['calls'],[2,2,2])
        self.assertEqual([(r['pass'],r['story_type'],r['range_index']) for r in result['report']['updates']],
                         [(1,1,1),(1,7,1),(1,7,2),(2,1,1),(2,7,1),(2,7,2)])

    def test_forward_error_resolved_on_second_pass_preserves_trace_without_false_failure(self):
        code,result=self.run_script(r'''
$script:Document=[pscustomobject]@{StoryRanges=@((New-TestRange 1 @(3,0)))}
Update-WordNativeFields
$script:WordFieldUpdateReport|ConvertTo-Json -Depth 12 -Compress
''')
        self.assertEqual(code,0);self.assertTrue(result['ok']);self.assertEqual(result['result'],0)
        self.assertEqual([r['result'] for r in result['updates']],[3,0]);self.assertEqual(result['errors'],[])

    def test_unresolved_header_errors_report_actual_local_indices(self):
        code,result=self.run_script(r'''
$last=New-TestRange 7 @(0,6)
$script:Document=[pscustomobject]@{StoryRanges=@((New-TestRange 1 @(0,0)),(New-TestRange 7 @(4,4) $last))}
Update-WordNativeFields
$script:WordFieldUpdateReport|ConvertTo-Json -Depth 12 -Compress
''')
        self.assertEqual(code,0);self.assertFalse(result['ok']);self.assertEqual(result['result'],4)
        self.assertEqual([(r['story_type'],r['range_index'],r['result']) for r in result['errors']],[(7,1,4),(7,2,6)])

    def test_com_exception_is_propagated_and_current_range_is_released(self):
        code,result=self.run_script(r'''
$body=New-TestRange 1 @(0)
$body.Fields|Add-Member -MemberType ScriptMethod -Name Update -Value {throw 'simulated COM update failure'} -Force
$script:Document=[pscustomobject]@{StoryRanges=@($body)}
$script:Released=0
function Release-ComObject($Object){$script:Released++}
try{Update-WordNativeFields;throw 'exception was swallowed'}
catch{@{error=$_.Exception.Message;released=$script:Released}|ConvertTo-Json -Compress}
''')
        self.assertEqual(code,0);self.assertIn('simulated COM update failure',result['error'])
        self.assertEqual(result['released'],1)

    def invoke_update(self,before,after):
        return self.run_script(f'''
function Start-Word {{param($DocumentPath,[switch]$ReadOnly)
    $script:Document=[pscustomobject]@{{StoryRanges=@((New-TestRange 1 @({before},{before})))}}
}}
function Stop-Word {{}}
function Save-DocumentAtomically {{param($Destination,$Manifest)
    $script:Document=[pscustomobject]@{{StoryRanges=@((New-TestRange 7 @({after},{after})))}}
    Update-WordNativeFields
    [IO.File]::WriteAllText($Destination,'diagnostic test copy')
    return @{{ok=$true}}
}}
Invoke-Update
''',invoke=True)

    def test_update_uses_reopened_status_and_returns_failure_with_diagnostic_copy(self):
        code,result=self.invoke_update(0,5)
        self.assertEqual(code,3);self.assertFalse(result['ok']);self.assertEqual(result['fields_update_result'],5)
        self.assertEqual(result['output_purpose'],'diagnostic');self.assertTrue(result['validation']['ok'])
        self.assertEqual(result['fields_update']['errors'][0]['story_type'],7)

    def test_update_reports_success_if_final_reopened_refresh_resolves_prior_error(self):
        code,result=self.invoke_update(5,0)
        self.assertEqual(code,0);self.assertTrue(result['ok']);self.assertEqual(result['fields_update_result'],0)
        self.assertNotIn('output_purpose',result)
        self.assertEqual([r['result'] for r in result['fields_update']['updates']],[0,0])


if __name__=='__main__':unittest.main()
