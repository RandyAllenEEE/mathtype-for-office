"""Exercise new MCP adapters against the existing CLI implementation and real packages."""
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
import mathtype_office
import mcp_office_tasks
import mcp_server
import office_runtime
from test_office_tasks import drawing, equation_storage


class OfficeTaskAdapterTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.source = self.root / 'source.vsdx'
        drawing(self.source, equation_storage())
        self.inventory = mathtype_office.call('scan-visio', str(self.source))
        self.target = {k: self.inventory['equations'][0][k] for k in ('page_id', 'shape_path', 'native_sha256')}
        self.args = {'input_path':str(self.source), 'output_path':str(self.root/'out.vsdx'),
                     'source_sha256':self.inventory['source_sha256'], 'targets':[self.target]}

    def test_scan_envelope_equals_cli_without_powershell_or_office(self):
        with mock.patch.object(office_runtime, '_ensure_powershell', side_effect=AssertionError('offline scan installed PowerShell')), \
             mock.patch.object(mcp_server, '_ensure_powershell', side_effect=AssertionError('MCP scan requested PowerShell')), \
             mock.patch.object(office_runtime, '_invoke_bridge', side_effect=AssertionError('offline scan started Office')):
            result = mcp_server._call_tool('scan_mathtype_visio_equations', {'drawing_path':str(self.source)})
        self.assertFalse(result['isError'])
        self.assertEqual(result['structuredContent'], self.inventory)
        self.assertEqual(json.loads(result['content'][0]['text']), self.inventory)
        self.assertEqual(result['structuredContent']['equations'][0]['shape_path'], [7,8])

    def test_inspection_uses_shared_readonly_entry_without_transforming_result(self):
        expected = {'ok':True, 'source_sha256':'a'*64, 'needs_confirmation':True, 'references':[]}
        with mock.patch.object(office_runtime, '_refuse_during_render_job', return_value=None) as guard, \
             mock.patch.object(office_runtime, '_ensure_powershell', return_value=None), \
             mock.patch.object(office_runtime, '_invoke_bridge', return_value=expected) as bridge:
            path = str(self.root/'source.docx')
            via_mcp = mcp_office_tasks.call_tool('inspect_mathtype_word_numbering', {'document_path':path})
            via_cli = mathtype_office.call('inspect-word-numbering', path)
        self.assertEqual(via_mcp, via_cli)
        self.assertEqual(via_mcp, expected)
        guard.assert_called_with('inspect-word-numbering')
        bridge.assert_called_with('inspect-word-numbering', {'input_path':path, 'manifest_path':None})

    def test_repair_serializes_existing_manifest_and_cleans_private_temp(self):
        manifests = []
        expected = {'ok':False, 'error':'native test refusal', 'diagnostics_dir':'persisted-by-core'}
        def shared(command, source, output, manifest, overwrite):
            self.assertEqual((command, source, output, overwrite), ('repair-visio',self.args['input_path'],self.args['output_path'],False))
            manifests.append(Path(manifest))
            self.assertEqual(json.loads(Path(manifest).read_text()), {'schema_version':1,'source_sha256':self.args['source_sha256'],'targets':[self.target]})
            return expected
        with mock.patch.object(mathtype_office, 'call', side_effect=shared):
            result = mcp_office_tasks.call_tool('repair_mathtype_visio_drawing', self.args)
        self.assertEqual(result, expected)
        self.assertFalse(manifests[0].exists())
        self.assertFalse(manifests[0].parent.exists())

    def test_manifest_temp_is_cleaned_on_shared_exception(self):
        paths=[]
        def fail(*args):
            paths.append(Path(args[3])); raise RuntimeError('shared failure')
        with mock.patch.object(mathtype_office,'call',side_effect=fail):
            result=mcp_office_tasks.call_tool('repair_mathtype_visio_drawing',self.args)
        self.assertEqual(result,{'ok':False,'error':'shared failure'})
        self.assertFalse(paths[0].parent.exists())

    def test_stale_duplicate_unsupported_and_existing_output_refused_before_bridge(self):
        invalid = [
            ({**self.args,'source_sha256':'0'*64}, 'Source changed'),
            ({**self.args,'targets':[self.target,self.target]}, 'Duplicate'),
            ({**self.args,'targets':[{**self.target,'native_sha256':'0'*64}]}, 'Native target data changed'),
            ({**self.args,'targets':[{**self.target,'shape_path':[7,10]}]}, 'no recoverable MTEF'),
        ]
        with mock.patch.object(office_runtime,'_ensure_powershell',return_value=None), \
             mock.patch.object(office_runtime,'_refuse_during_render_job',return_value=None), \
             mock.patch.object(office_runtime,'_invoke_bridge',side_effect=AssertionError('invalid request reached Office')) as bridge:
            for args,message in invalid:
                with self.subTest(message=message):
                    result=mcp_office_tasks.call_tool('repair_mathtype_visio_drawing',args)
                    self.assertFalse(result['ok']); self.assertIn(message,result['error'])
                    self.assertFalse(Path(self.args['output_path']).exists())
            drawing(self.source,b'unsupported native storage')
            inventory=mathtype_office.call('scan-visio',str(self.source))
            result=mcp_office_tasks.call_tool('repair_mathtype_visio_drawing',{**self.args,'source_sha256':inventory['source_sha256']})
            self.assertIn('no recoverable MTEF',result['error'])
            output=Path(self.args['output_path']);output.write_bytes(b'preserve')
            result=mcp_office_tasks.call_tool('repair_mathtype_visio_drawing',self.args)
            self.assertFalse(result['ok']);self.assertEqual(output.read_bytes(),b'preserve')
        bridge.assert_not_called()

    def test_typed_input_errors_are_structured_and_never_call_shared_entry(self):
        bad = [
            {}, {**self.args,'overwrite':'false'}, {**self.args,'targets':[]},
            {**self.args,'targets':[self.target,self.target]}, {**self.args,'extra':1},
            {**self.args,'output_path':self.args['input_path']}, {**self.args,'source_sha256':42},
            {**self.args,'targets':[{**self.target,'page_id':True}]},
            {**self.args,'targets':[{**self.target,'shape_path':[True]}]},
            {**self.args,'targets':[{**self.target,'shape_path':[]}]},
            {**self.args,'targets':[{**self.target,'native_sha256':None}]},
            {**self.args,'targets':[{**self.target,'all':True}]},
        ]
        with mock.patch.object(mathtype_office,'call',side_effect=AssertionError('invalid adapter request called core')) as shared:
            for args in bad:
                with self.subTest(args=args):
                    self.assertFalse(mcp_server._call_tool('repair_mathtype_visio_drawing',args)['structuredContent']['ok'])
        shared.assert_not_called()

    def test_malformed_package_error_does_not_escape_mcp(self):
        self.source.write_bytes(b'invalid zip')
        result=mcp_server._call_tool('scan_mathtype_visio_equations',{'drawing_path':str(self.source)})
        self.assertTrue(result['isError']);self.assertIn('zip',result['structuredContent']['error'].lower())

    def test_repair_and_inspection_reuse_render_job_guard(self):
        refusal={'ok':False,'error':'render active','status':'running'}
        with mock.patch.object(office_runtime,'_refuse_during_render_job',return_value=refusal), \
             mock.patch.object(office_runtime,'_ensure_powershell',side_effect=AssertionError('guard bypassed')):
            for name,args in [('inspect_mathtype_word_numbering',{'document_path':str(self.root/'source.docx')}),
                              ('repair_mathtype_visio_drawing',self.args)]:
                self.assertEqual(mcp_office_tasks.call_tool(name,args),refusal)


if __name__ == '__main__': unittest.main()
