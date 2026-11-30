"""Explicit chapter/section/start and appendix counter regression in real hidden Word."""
from __future__ import annotations
import argparse
import json
import sys
from pathlib import Path

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts'))
import mathtype_batch
import office_runtime
from mathtype_office import call
from office_visual import _write_json,preview


def run(work:Path, source:Path):
    work.mkdir(parents=True,exist_ok=True)
    manifest=json.loads((ROOT/'examples/word-chapter-manifest.json').read_text())
    options=manifest['word_options']
    options['number_format']='(#CA.#S1.#EI)'
    options['boundaries']=[{'before_equation':'a','chapter':28,'section':2,'equation_start':5},
                           {'before_equation':'c','section':3,'equation_start':8}]
    manifest_path=work/'profile.json';_write_json(manifest_path,manifest)
    output=work/'appendix.docx'
    rendered=mathtype_batch.render(str(source),str(output),str(manifest_path),batch_size=2,bridge=office_runtime._invoke_bridge)
    _write_json(work/'render-result.json',rendered)
    assert rendered['ok'],rendered
    inspection=call('inspect-word-numbering',str(output));_write_json(work/'inspection.json',inspection)
    assert inspection['ok'],inspection
    assert all(r['display']==r['target_display'] for r in inspection['references']),inspection
    result={'render':rendered,'inspection':inspection,
            'preview':preview(str(output),str(work/'review'),office_runtime._invoke_bridge)}
    assert result['preview']['ok'],result['preview']
    _write_json(work/'results.json',result)
    return result


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--work',required=True);parser.add_argument('--input',required=True)
    args=parser.parse_args()
    run(Path(args.work).resolve(),Path(args.input).resolve())
    print(json.dumps({'ok':True,'report':str(Path(args.work).resolve()/'results.json')}))
