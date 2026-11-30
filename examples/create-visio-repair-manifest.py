"""Build a manifest from explicitly selected scan IDs; never select every formula implicitly."""
import argparse
import json
from pathlib import Path

p=argparse.ArgumentParser(description=__doc__)
p.add_argument('--scan',required=True)
p.add_argument('--output',required=True)
p.add_argument('--ids',nargs='+',required=True,help='Exact IDs confirmed from the scan/page review')
a=p.parse_args()
scan=json.loads(Path(a.scan).read_text(encoding='utf-8-sig'))
selected={i['id']:i for i in scan['equations'] if i['id'] in a.ids}
if len(set(a.ids))!=len(a.ids) or set(selected)!=set(a.ids):p.error('IDs must be unique and present in the scan')
if not all(i.get('native_data_valid') for i in selected.values()):p.error('A selected equation has no recoverable native data')
result={'schema_version':1,'source_sha256':scan['source_sha256'],'targets':[{k:i[k] for k in ('page_id','shape_path','native_sha256')} for i in selected.values()]}
output=Path(a.output)
with output.open('x',encoding='utf-8') as file:json.dump(result,file,ensure_ascii=False,indent=2)
