"""Local-task contracts: source binding, package identity and shared OLE isolation."""
import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import mathtype_office
import mcp_server
import office_runtime
from visio_repair import scan, native_info, compound_stream, replace_parts, verify_preserved_shapes, repair, V, R


def equation_storage():
    with zipfile.ZipFile(ROOT / "tests/fixtures/mtef-translation.docx") as package:
        for name in package.namelist():
            if name.startswith("word/embeddings/") and name.endswith(".bin"):
                data = package.read(name)
                try: native_info(data)
                except ValueError: continue
                return data
    raise AssertionError("No native equation fixture")


def drawing(path, data):
    # Two grouped shapes share the same OLE relationship. Only the first will be repaired.
    cells = '<Cell N="Width" V="1" F="GUARD(1)"/><Cell N="Height" V="1"/>'
    foreign = '<ForeignData ForeignType="Object" ObjectType="33280"><Rel r:id="rId1"/></ForeignData>'
    page = f'<PageContents xmlns="{V[1:-1]}" xmlns:r="{R[1:-1]}"><Shapes><Shape ID="7" Type="Group"><Shapes><Shape ID="8" Type="Foreign">{cells}{foreign}</Shape><Shape ID="9" Type="Foreign">{cells}{foreign}</Shape></Shapes></Shape><Shape ID="10" Type="Shape"/></Shapes><Connects><Connect FromSheet="10" ToSheet="8" FromCell="BeginX" ToCell="PinX"/></Connects></PageContents>'
    rel_ns = 'http://schemas.openxmlformats.org/package/2006/relationships'
    with zipfile.ZipFile(path, 'w') as z:
        z.writestr('visio/pages/pages.xml', f'<Pages xmlns="{V[1:-1]}" xmlns:r="{R[1:-1]}"><Page ID="3" NameU="Test"><Rel r:id="rId1"/></Page></Pages>')
        z.writestr('visio/pages/_rels/pages.xml.rels', f'<Relationships xmlns="{rel_ns}"><Relationship Id="rId1" Target="page1.xml"/></Relationships>')
        z.writestr('visio/pages/page1.xml', page)
        z.writestr('visio/pages/_rels/page1.xml.rels', f'<Relationships xmlns="{rel_ns}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/oleObject1.bin"/></Relationships>')
        z.writestr('visio/embeddings/oleObject1.bin', data)
        z.writestr('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/></Types>')


class LocalTasksTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.source = self.root / 'source.vsdx'
        self.storage = equation_storage()
        drawing(self.source, self.storage)

    def test_scan_reads_grouped_native_data_without_office(self):
        with mock.patch.object(office_runtime, '_invoke_bridge', side_effect=AssertionError('must remain offline')):
            report = mathtype_office.call('scan-visio', str(self.source))
        self.assertEqual([i['shape_path'] for i in report['equations']], [[7, 8], [7, 9]])
        self.assertTrue(all(i['native_data_valid'] for i in report['equations']))
        self.assertEqual(report['source_sha256'], hashlib.sha256(self.source.read_bytes()).hexdigest())

    def test_selected_shape_gets_own_resource_and_relationship(self):
        target = scan(str(self.source))['equations'][0]
        output = self.root / 'repaired.vsdx'
        replace_parts(self.source, output, [target], {target['id']: self.storage})
        verify_preserved_shapes(self.source, output, [target])
        before, after = scan(str(self.source)), scan(str(output))
        self.assertEqual([i['shape_path'] for i in before['equations']], [i['shape_path'] for i in after['equations']])
        self.assertNotEqual(after['equations'][0]['native_entry'], before['equations'][0]['native_entry'])
        self.assertEqual(after['equations'][1]['native_entry'], before['equations'][1]['native_entry'])
        with zipfile.ZipFile(output) as z:
            self.assertEqual(z.read('visio/embeddings/oleObject1.bin'), self.storage)
            self.assertIn(b'GUARD(1)', z.read('visio/pages/page1.xml'))
            self.assertIn(b'ToSheet="8"', z.read('visio/pages/page1.xml'))

    def test_presentation_is_copied_with_its_private_ole_resource(self):
        target = scan(str(self.source))['equations'][0]
        output = self.root/'private-cache.vsdx'
        cache = b'new native metafile cache'
        replace_parts(self.source, output, [target], {target['id']:self.storage}, {target['id']:cache})
        selected, untouched = scan(str(output))['equations']
        self.assertEqual(untouched['native_entry'], target['native_entry'])
        with zipfile.ZipFile(output) as package:
            entry=selected['native_entry']; relationship=entry.rsplit('/',1)[0]+'/_rels/'+entry.rsplit('/',1)[1]+'.rels'
            image_rel=ET.fromstring(package.read(relationship))[0]
            import posixpath
            image=posixpath.normpath(posixpath.join(posixpath.dirname(entry),image_rel.get('Target')))
            self.assertEqual(package.read(image),cache)
        verify_preserved_shapes(self.source,output,[target])

    def test_stale_or_empty_selection_fails_before_native_execution(self):
        inventory = scan(str(self.source)); target = inventory['equations'][0]
        good = {'schema_version': 1, 'source_sha256': inventory['source_sha256'], 'targets': [{k: target[k] for k in ('page_id', 'shape_path', 'native_sha256')}]}
        for changes in ({'source_sha256': '0' * 64}, {'targets': []}, {'targets': [{**good['targets'][0], 'native_sha256': '0' * 64}]}):
            manifest = self.root / 'targets.json'; manifest.write_text(json.dumps({**good, **changes}))
            bridge = mock.Mock(side_effect=AssertionError('stale manifest executed'))
            with self.assertRaises(ValueError): repair(str(self.source), str(self.root/'out.vsdx'), str(manifest), bridge)
            bridge.assert_not_called()

    def test_invalid_native_stream_is_reported_not_silently_recreated(self):
        drawing(self.source, b'invalid OLE')
        report = scan(str(self.source))
        self.assertTrue(all(not i['native_data_valid'] for i in report['equations']))

    def test_native_payload_hash_excludes_wrapper_bookkeeping(self):
        stream = compound_stream(self.storage, 'Equation Native')
        self.assertEqual(native_info(self.storage)['native_sha256'], hashlib.sha256(stream[28:28+int.from_bytes(stream[8:12], 'little')]).hexdigest())

    def test_mcp_surface_retains_public_local_task_adapters(self):
        names = {t['name'] for t in mcp_server.TOOLS}
        self.assertEqual(len(names), 22)
        self.assertTrue(all(n in names for n in ('repair_mathtype_visio_drawing','scan_mathtype_visio_equations','inspect_mathtype_word_numbering')))
        self.assertTrue({'scan_mathtype_equations', 'export_mathtype_equations', 'replace_mathtype_equations'} <= names)
        self.assertFalse(any(n in names for n in ('rebuild-vsdx', 'cleanup', 'repair-visio')))
        self.assertIs(mcp_server._invoke_bridge, office_runtime._invoke_bridge)

    @unittest.skipUnless(shutil.which('pwsh.exe') or shutil.which('pwsh'), 'PowerShell 7 unavailable')
    def test_native_counter_cases_and_format_tokens_match_saved_word_fields(self):
        bridge=str(ROOT/'scripts/mathtype-word.ps1').replace("'","''")
        script=f". '{bridge}' -Action probe -LoadOnly\n"+r'''
$codes=@(' SEQ MTChap \c \* Alphabetic ',' SEQ MTEqn \c \* Roman ',' SEQ MTEqn \c \* roman ')
$values=@((Format-WordNativeCounter 28 $codes[0]),(Format-WordNativeCounter 8 $codes[1]),(Format-WordNativeCounter 8 $codes[2]))
$code=' MACROBUTTON MTPlaceRef '+[char]19+' SEQ MTEqn \h '+[char]21+'('+[char]19+$codes[0]+[char]21+'.'+[char]19+$codes[1]+[char]21+')'
@{values=$values;format=(Get-NumberFormatFromCode $code)}|ConvertTo-Json -Compress
'''
        done=subprocess.run([shutil.which('pwsh.exe') or shutil.which('pwsh'),'-NoProfile','-NonInteractive','-Command',script],capture_output=True,text=True,timeout=30)
        self.assertEqual(done.returncode,0,done.stderr)
        result=json.loads(done.stdout)
        self.assertEqual(result['values'],['BB','VIII','viii'])
        self.assertEqual(result['format'],'(#CA.#EI)')


if __name__ == '__main__': unittest.main()
