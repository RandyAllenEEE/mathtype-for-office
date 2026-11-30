"""Real guarded Word/MCP regression for 1.8.1 status reporting and native numbering."""
import argparse
import json
import sys
import zipfile
from pathlib import Path
from unittest import mock

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts'))
import office_runtime as runtime
from office_visual import preview,sha256,_write_json
from visio_repair import native_info
from run_live_migration import McpClient


def native_hashes(path):
    with zipfile.ZipFile(path) as package:
        return sorted(native_info(package.read(n))['native_sha256'] for n in package.namelist()
                      if n.startswith('word/embeddings/') and n.endswith('.bin'))


def run(work,source):
    refusal=runtime._refuse_during_render_job('inspect-word-numbering')
    assert refusal is None,refusal
    work.mkdir(parents=True,exist_ok=True)
    source_sha=sha256(source);original_native=native_hashes(source)
    baseline={n:sorted(runtime._process_pids(n)) for n in ('WINWORD.EXE','POWERPNT.EXE','VISIO.EXE','MathType.exe')}
    helper=ROOT/'tests/exercise-field-update-host.ps1'
    def host(action,arguments):
        with mock.patch.object(runtime,'SCRIPT_PATH',helper):result=runtime._invoke_bridge(action,arguments)
        assert result['ok'],result
        return result
    client=McpClient(ROOT,work)
    results={}
    try:
        initial=client.request('initialize',{'protocolVersion':'2025-11-25','capabilities':{},'clientInfo':{'name':'field-update-regression','version':'1.8.1'}})
        assert initial['serverInfo']['version']=='1.8.1',initial
        assert len(client.request('tools/list',{})['tools'])==19
        client.tool('probe_mathtype_word',{},'probe-word')
        for mode in ('page','missing_reference'):
            manifest=work/(mode+'.json');_write_json(manifest,{'mode':mode})
            fixture=work/(mode+'-input.docx');output=work/(mode+'-updated.docx')
            made=host('field-fixture',{'input_path':str(source),'output_path':str(fixture),'manifest_path':str(manifest)})
            before=sha256(fixture)
            envelope=client.request('tools/call',{'name':'update_mathtype_word_fields','arguments':{'input_path':str(fixture),'output_path':str(output)}})
            updated=envelope['structuredContent']
            _write_json(work/(mode+'-update.json'),updated)
            assert updated==json.loads(envelope['content'][0]['text'])
            assert envelope['isError']==(not updated['ok'])
            assert updated['fields_update_result']==updated['fields_update']['result']
            assert updated['ok']==updated['fields_update']['ok']
            assert updated['validation']['ok'],updated
            assert output.is_file() and native_hashes(output)==original_native
            assert sha256(fixture)==before
            actual=host('field-report',{'input_path':str(output)})
            assert updated['fields_update_result']==actual['field_update']['result'],(updated,actual)
            if mode=='page':assert updated['ok'] and updated['fields_update_result']==0,updated
            if not updated['ok']:assert updated['output_purpose']=='diagnostic',updated
            inspected=client.tool('inspect_mathtype_word_numbering',{'document_path':str(output)},mode+'-numbering')
            assert [r['display'] for r in inspected['numbered_equations']]==['(2.1)','(2.2)','(3.1)']
            assert all(r['display']==r['target_display'] for r in inspected['references'])
            images=preview(str(output),str(work/(mode+'-preview')),runtime._invoke_bridge)
            assert images['ok'],images
            results[mode]={'fixture':made,'update':updated,'independent_word_report':actual,'numbering':inspected,'preview':images,
                           'api_reports_error':actual['field_update']['result']!=0}
            print(json.dumps({'phase':mode,'ok':True,'word_return':actual['field_update']['result'],'update_ok':updated['ok']}),flush=True)
        assert sha256(source)==source_sha
        after={n:sorted(runtime._process_pids(n)) for n in baseline}
        assert after==baseline,{'before':baseline,'after':after}
        _write_json(work/'field-update-results.json',{'ok':True,'server_version':'1.8.1','source_sha256':source_sha,
            'native_payloads_preserved':True,'office_processes_before_after':baseline,'cases':results,'visual_review':'pending',
            'word_api_limit':'Raw Word codes are preserved; a zero code is not a universal semantic field validator.'})
        print(json.dumps({'ok':True,'report':str(work/'field-update-results.json')}),flush=True)
    finally:client.close()


if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('--work',required=True);p.add_argument('--source',required=True)
    a=p.parse_args();run(Path(a.work).resolve(),Path(a.source).resolve())
