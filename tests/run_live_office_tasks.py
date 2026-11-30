"""1.7 live regression through shared guarded runtime; outputs remain in the supplied workspace."""
from __future__ import annotations
import argparse
import json
import sys
import zipfile
from pathlib import Path
from unittest import mock
from xml.etree import ElementTree as ET
from xml.parsers import expat

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts'))
import office_runtime as runtime
from mathtype_office import call
from office_visual import preview, _write_json
from visio_repair import scan
import mathtype_batch


def move_paragraph_before(data: bytes, moving: str, before: str) -> bytes:
    """Retain document namespace declarations/MC prefixes and every field byte."""
    parser = expat.ParserCreate(namespace_separator='}')
    stack, spans = [], []
    start_offset = None
    def start(name, attrs):
        nonlocal start_offset
        local = name.rsplit('}', 1)[-1]
        if local == 'p' and stack and stack[-1] == 'body': start_offset = parser.CurrentByteIndex
        stack.append(local)
    def end(name):
        if stack[-1] == 'p' and len(stack) > 1 and stack[-2] == 'body':
            spans.append((start_offset, data.index(b'>', parser.CurrentByteIndex) + 1))
        stack.pop()
    parser.StartElementHandler, parser.EndElementHandler = start, end
    parser.Parse(data, True)
    find = lambda key: next(span for span in spans if ('MathType equation: '+key).encode() in data[span[0]:span[1]])
    begin, finish = find(moving); target, _ = find(before)
    assert target < begin
    return data[:target] + data[begin:finish] + data[target:begin] + data[finish:]


def run(work: Path, chapter_source: Path, repair_reports: list[Path]):
    work.mkdir(parents=True,exist_ok=True)
    results={}
    helper=ROOT/'tests/exercise-office-host.ps1'
    def bridge(action, arguments, **kwargs):
        result=runtime._invoke_bridge(action,arguments,**kwargs)
        if not result.get('ok'):raise AssertionError(json.dumps(result,ensure_ascii=False))
        return result
    def host(action, source, output):
        with mock.patch.object(runtime,'SCRIPT_PATH',helper):
            return bridge(action,{'input_path':str(source) if source else None,'output_path':str(output)})
    for mode, repair_path in zip(('blank','left','crop'),repair_reports,strict=True):
        repair_result=json.loads(repair_path.read_text(encoding='utf-8-sig'))
        assert repair_result['ok'],repair_result
        source=Path(repair_result['output_path'])
        original=scan(str(source))
        for cycle in range(1,4):
            output=work/f'{mode}-cold-{cycle}.vsdx'
            host('render-vsdx',source,output)
            after=scan(str(output))
            baseline={i['id']:i for i in original['equations']}
            for item in after['equations']:
                old=baseline[item['id']]
                assert item['native_sha256']==old['native_sha256']
                for name, cell in old['geometry'].items():
                    assert abs(float(cell['V'])-float(item['geometry'][name]['V']))<1e-9,(mode,cycle,name)
                    assert cell.get('F')==item['geometry'][name].get('F')
            source=output
        results[mode]={'cold_save_reopens':3,'output':str(source)}
        diagnostics=Path(repair_result['diagnostics_dir'])
        rendering=json.loads((diagnostics/'render.json').read_text(encoding='utf-8-sig'))
        from office_visual import sha256
        rendering['source_sha256']=sha256(source)
        render_path=work/f'{mode}-render.json';_write_json(render_path,rendering)
        reopened=preview(str(source),str(work/f'{mode}-review'),runtime._invoke_bridge,manifest_path=str(diagnostics/'targets.json'),render_report_path=str(render_path))
        assert reopened['ok'],reopened
        assert all(not i['comparison'].get('suspected_difference') for i in reopened['equations']),reopened
        results[mode]['preview']=reopened
    appended=work/'native-appended.docx'
    host('native-append',chapter_source,appended)
    inspection=call('inspect-word-numbering',str(appended))
    assert inspection['ok'],inspection
    numbers=[n['display'] for n in inspection['numbered_equations']]
    assert numbers==['(2.1)','(2.2)','(3.1)','(3.2)'],numbers
    results['native_append']={'numbers':numbers,'output':str(appended)}
    # Move equation b before a without changing its bookmark/embedded resources; saved caches are stale.
    moved=work/'moved-stale.docx'
    with zipfile.ZipFile(chapter_source) as source:
        xml=move_paragraph_before(source.read('word/document.xml'),'b','a')
        with zipfile.ZipFile(moved,'w') as output:
            for info in source.infolist():output.writestr(info,xml if info.filename=='word/document.xml' else source.read(info.filename))
    stale=runtime._invoke_bridge('validate',{'input_path':str(moved)})
    assert not stale['ok'],'Stale saved counter caches went undetected'
    updated=work/'moved-updated.docx'
    bridge('update',{'input_path':str(moved),'output_path':str(updated)})
    inspection=call('inspect-word-numbering',str(updated));assert inspection['ok'],inspection
    assert all(r['display']==r['target_display'] for r in inspection['references'])
    results['move_update']={'detected_stale':True,'references':[r['display'] for r in inspection['references']],'output':str(updated)}
    table=work/'table-input.docx';host('table-fixture',None,table)
    manifest=work/'table.json'
    _write_json(manifest,{'schema_version':1,'equations':[{'id':'t','marker':'{{MATH:t}}','tex':r'x=\frac{a+b}{c+d}','layout':'display','numbered':True}],'word_options':{'number_font':{'name':'Times New Roman','size_points':12},'display_style':{'space_before_points':6,'space_after_points':6}}})
    table_output=work/'table.docx'
    results['table']=mathtype_batch.render(str(table),str(table_output),str(manifest),bridge=runtime._invoke_bridge)
    assert results['table']['ok'],results['table']
    ppt=work/'ppt-input.pptx';host('ppt-fixture',None,ppt)
    manifest=work/'ppt.json'
    _write_json(manifest,{'schema_version':1,'equations':[{'id':'smoke','marker':'{{MATH:smoke}}','tex':r'x=\frac{a}{b}','mathml':'<math><mrow><mi>x</mi><mo>=</mo><mfrac><mi>a</mi><mi>b</mi></mfrac></mrow></math>'}]})
    ppt_output=work/'ppt-smoke.pptx'
    results['ppt']=bridge('render-pptx',{'input_path':str(ppt),'output_path':str(ppt_output),'manifest_path':str(manifest),'backend':'native'})
    assert results['ppt']['backend_used']=='native'
    results['word_preview']=preview(str(chapter_source),str(work/'word-review'),runtime._invoke_bridge)
    results['table_preview']=preview(str(table_output),str(work/'table-review'),runtime._invoke_bridge)
    results['ppt_preview']=preview(str(ppt_output),str(work/'ppt-review'),runtime._invoke_bridge)
    _write_json(work/'live-results.json',results)
    return results


if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('--work',required=True);p.add_argument('--word',required=True)
    p.add_argument('--repair-results',nargs=3,required=True,metavar=('BLANK','LEFT','CROP'))
    a=p.parse_args()
    try:
        result=run(Path(a.work).resolve(),Path(a.word).resolve(),[Path(path).resolve() for path in a.repair_results])
        print(json.dumps({'ok':True,'report':str(Path(a.work).resolve()/'live-results.json')}))
    except Exception as exc:
        print(json.dumps({'ok':False,'error':str(exc)}));raise
