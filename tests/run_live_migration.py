"""Serial 1.8 MCP/CLI migration acceptance using existing Office regression helpers.

First create fixtures with create-office-task-fixtures.ps1 in the supplied work/fixtures.
No test edits or terminates a user's existing Office session.
"""
from __future__ import annotations

import argparse
import json
import subprocess
import sys
import threading
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


class McpClient:
    def __init__(self, runtime_root: Path, work: Path):
        self.work, self.sequence = work, 0
        self.stderr = (work/'mcp-stderr.log').open('a',encoding='utf-8')
        self.process = subprocess.Popen([sys.executable,str(runtime_root/'scripts/mcp_server.py')],
                                        stdin=subprocess.PIPE,stdout=subprocess.PIPE,stderr=subprocess.PIPE,
                                        text=True,encoding='utf-8',cwd=work)
        def drain():
            for line in self.process.stderr:
                self.stderr.write(line); self.stderr.flush()
        self.thread = threading.Thread(target=drain,daemon=True);self.thread.start()

    def request(self, method, params):
        self.sequence += 1
        self.process.stdin.write(json.dumps({'jsonrpc':'2.0','id':self.sequence,'method':method,'params':params})+'\n')
        self.process.stdin.flush()
        line=self.process.stdout.readline()
        if not line: raise RuntimeError('MCP closed stdout; inspect mcp-stderr.log')
        response=json.loads(line)
        if 'error' in response: raise RuntimeError(response['error'])
        return response['result']

    def tool(self, name, arguments, label):
        response=self.request('tools/call',{'name':name,'arguments':arguments})
        result=response['structuredContent']
        assert result==json.loads(response['content'][0]['text']),name
        (self.work/(label+'.json')).write_text(json.dumps(result,indent=2),encoding='utf-8')
        assert result.get('ok') and not response['isError'],result
        print(json.dumps({'phase':label,'ok':True}),flush=True)
        return result

    def close(self):
        self.process.stdin.close()
        try: self.process.wait(timeout=15)
        except subprocess.TimeoutExpired:
            self.process.terminate();self.process.wait(timeout=5)
        self.thread.join(timeout=5)
        self.stderr.close();self.process.stdout.close();self.process.stderr.close()


def run(work: Path, runtime_root: Path, continue_from_reports: bool = False):
    sys.path.insert(0,str(runtime_root/'scripts'))
    import mathtype_batch
    import office_runtime
    from mathtype_office import call
    from office_visual import _write_json,sha256
    from build_repair_fixtures import build
    from run_live_office_tasks import run as cold_regression
    from run_live_numbering_profiles import run as profile_regression

    work.mkdir(parents=True,exist_ok=True)
    fixture=work/'fixtures'; source=fixture/'word-input.docx'
    assert source.is_file() and (fixture/'visio-seed.vsdx').is_file(),'Create fixtures first'
    manifest=work/'word-manifest.json'
    manifest.write_bytes((runtime_root/'examples/word-chapter-manifest.json').read_bytes())
    output=work/'word-chapters.docx'
    client=McpClient(runtime_root,work)
    try:
        initialization=client.request('initialize',{'protocolVersion':'2025-11-25','capabilities':{},'clientInfo':{'name':'migration-acceptance','version':'1.8.0'}})
        assert initialization['serverInfo']['version']=='1.8.0',initialization
        tools=client.request('tools/list',{})['tools']
        assert len(tools)==19,len(tools)
        _write_json(work/'handshake.json',{'initialize':initialization,'tools':tools})
        for host in ('word','powerpoint','visio'):
            client.tool('probe_mathtype_'+host,{},'probe-'+host)

        if continue_from_reports and (work/'word-render.json').is_file():
            rendered=json.loads((work/'word-render.json').read_text(encoding='utf-8'))
            assert rendered['ok'] and rendered['source_sha256']==sha256(output),rendered
            state=json.loads((work/'interrupted-checkpoint.json').read_text(encoding='utf-8'))
            assert state['status']=='interrupted' and state['completed_chunks']==1,state
        else:
            # Commit a real first batch, interrupt only between completed guarded sessions,
            # then resume it through the unchanged MCP entry in another Python process.
            committed=0
            def interrupted(action, arguments, **options):
                nonlocal committed
                if action=='render' and committed: raise KeyboardInterrupt('migration checkpoint acceptance')
                result=office_runtime._invoke_bridge(action,arguments,**options)
                if action=='render' and result.get('ok'): committed+=1
                return result
            try:
                mathtype_batch.render(str(source),str(output),str(manifest),bridge=interrupted,batch_size=1)
            except KeyboardInterrupt: pass
            state=mathtype_batch.status(str(output))
            assert state['status']=='interrupted' and state['completed_chunks']==1,state
            _write_json(work/'interrupted-checkpoint.json',state)
            rendered=client.tool('render_mathtype_word_document',{'input_path':str(source),'output_path':str(output),
                                 'manifest_path':str(manifest),'batch_size':1,'resume':True},'word-render')
        assert rendered['chunks']==6,rendered  # three equations followed by three references, batch_size=1
        inspection=client.tool('inspect_mathtype_word_numbering',{'document_path':str(output)},'word-inspect')
        assert inspection==call('inspect-word-numbering',str(output)),'MCP and CLI inspection differ'
        assert [n['display'] for n in inspection['numbered_equations']]==['(2.1)','(2.2)','(3.1)'],inspection
        assert all(r['display']==r['target_display'] for r in inspection['references']),inspection
        assert len(inspection['boundaries'])==2,inspection

        repairs=[]
        for mode in ('blank','left','crop'):
            source_vsdx=fixture/('visio-'+mode+'.vsdx')
            damage=build(fixture/'visio-seed.vsdx',source_vsdx,mode)
            assert damage['annotation_removed'],damage
            inventory=client.tool('scan_mathtype_visio_equations',{'drawing_path':str(source_vsdx)},mode+'-scan')
            assert inventory==call('scan-visio',str(source_vsdx)),'MCP and CLI scan differ'
            target=next(i for i in inventory['equations'] if i['name']=='repair_target')
            assert target['shape_path']==[100,101,1],target
            result=client.tool('repair_mathtype_visio_drawing',{
                'input_path':str(source_vsdx),'output_path':str(work/('visio-'+mode+'-repaired.vsdx')),
                'source_sha256':inventory['source_sha256'],
                'targets':[{k:target[k] for k in ('page_id','shape_path','native_sha256')}]},mode+'-repair')
            assert result['backend_used']=='native_mtef_rebuild',result
            assert result['validation']['geometry_preserved'] and result['validation']['native_data_preserved'],result
            assert result['visual_review']=='pending',result
            repairs.append(work/(mode+'-repair.json'))
        live=cold_regression(work/'cold-regression',output,repairs)
        profiles=profile_regression(work/'numbering-profiles',source)
        result={'ok':True,'runtime_root':str(runtime_root),'server_info':initialization['serverInfo'],
                'tools':len(tools),'mcp_cli_inspection_equal':True,'mcp_cli_scan_equal':True,
                'real_batch_checkpoint_resumed':True,'word_output':str(output),'word_sha256':sha256(output),
                'repair_reports':[str(p) for p in repairs],'cold_regression':live,'numbering_profiles':profiles,
                'visual_review':'pending','real_user_fault_file':'not supplied'}
        _write_json(work/'migration-results.json',result)
        print(json.dumps({'ok':True,'report':str(work/'migration-results.json'),'visual_review':'pending'}),flush=True)
        return result
    finally: client.close()


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--work',required=True)
    parser.add_argument('--runtime-root',default=str(ROOT))
    parser.add_argument('--continue-from-reports',action='store_true',help='Reuse only the hash-verified completed Word render after an acceptance-harness interruption.')
    args=parser.parse_args()
    run(Path(args.work).resolve(),Path(args.runtime_root).resolve(),args.continue_from_reports)
