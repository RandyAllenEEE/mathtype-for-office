"""Verify lossless migration and extracted-package compatibility independently of Git."""
import hashlib
import json
import re
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts'))
import mcp_server

BASELINE=json.loads((ROOT/'tests/fixtures/skill-migration-1.7.0.json').read_text(encoding='utf-8'))
CORRECTIONS=json.loads((ROOT/'tests/fixtures/preservation-corrections-1.8.1.json').read_text(encoding='utf-8'))
NAMES={'mathtype-for-office','mathtype-word','mathtype-powerpoint','mathtype-visio'}


def normalized_digest(path):
    data=path.read_bytes().replace(b'\r\n',b'\n')
    relative=path.relative_to(ROOT).as_posix()
    if any(item['path']==relative for item in CORRECTIONS['replacements']):
        data=restore_authorized_corrections(relative,data.decode('utf-8')).encode('utf-8')
    return hashlib.sha256(data).hexdigest()


def restore_authorized_corrections(relative,text):
    # Reverse only the five explicitly reviewed corrections; preserve the original baseline hashes.
    for item in CORRECTIONS['replacements']:
        if item['path']!=relative: continue
        before,after=item['before'],item['after']
        if not isinstance(after,str) or not after or not before or before==after or not item['reason']:
            raise AssertionError('Invalid bounded correction: '+relative)
        if text.count(after)!=1:
            raise AssertionError('Correction no longer matches exactly once: '+relative)
        text=text.replace(after,before,1)
    if relative == 'skills/mathtype-for-office/references/academic-equation-style.md':
        scope_changes = (
            ('For new or explicitly approved notation, use the same mathematical role and style wherever that role '
             'recurs in display equations, inline math, prose, captions, tables, and definition paragraphs. '
             'In an existing document, report the exact occurrences, their meanings and the proposed changes. '
             "Obtain the user's approval before modifying existing formulas or their notation.",
             'Apply one notation standard across the entire document. The same symbol must retain the same mathematical '
             'role and style in display equations, inline math, prose, captions, tables, and definition paragraphs.'),
            ('For content in the approved authoring or revision scope:', 'For every document:'),
        )
        for scoped, original in scope_changes:
            if text.count(scoped) != 1:
                raise AssertionError('The authorized academic style scope change no longer matches exactly once')
            text = text.replace(scoped, original, 1)
    return text


def links(path):
    for match in re.finditer(r'\]\(([^)]+)\)',path.read_text(encoding='utf-8')):
        target=match.group(1).split('#',1)[0].strip('<>')
        if not target or re.match(r'\w+://',target): continue
        yield (path.parent/target).resolve()


class SkillMigrationTests(unittest.TestCase):
    def test_all_seventeen_original_sections_have_exact_accessible_destination(self):
        self.assertEqual(len(BASELINE['sections']),17)
        remaining=BASELINE['original_skill'].split('## ',1)[1]
        for item in BASELINE['sections']:
            with self.subTest(section=item['heading']):
                expected=item['original'].replace('](references/','](')+item['appendix']
                self.assertIn(expected,(ROOT/item['destination']).read_text(encoding='utf-8'))
                self.assertIn(item['original'].strip(), '## '+remaining)

    def test_original_references_are_complete_unchanged_prefixes(self):
        self.assertEqual(len(BASELINE['references']),10)
        for name,item in BASELINE['references'].items():
            current=restore_authorized_corrections(name,(ROOT/name).read_text(encoding='utf-8'))
            text=current[:item['characters']]
            self.assertEqual(hashlib.sha256(text.encode()).hexdigest(),item['sha256_lf'],name)

    def test_engines_outside_equation_conversion_and_upstream_evaluations_are_unchanged(self):
        conversion_engines = {'scripts/MathTypeNative.cs', 'scripts/mathtype-word.ps1', 'scripts/mathtype-preview.ps1',
                              'scripts/mathtype_batch.py', 'scripts/visio_repair.py'}
        for name,expected in {**BASELINE['protected_files'],**BASELINE['eval_files']}.items():
            if name not in conversion_engines:
                self.assertEqual(normalized_digest(ROOT/name),expected,name)

    def test_corrections_are_limited_to_the_authorized_functions_and_table_rows(self):
        self.assertEqual(CORRECTIONS['source_commit'],'bdbd1b5408e6ad96bbb70a689d09ad042a56d949')
        self.assertEqual(len(CORRECTIONS['replacements']),5)
        self.assertEqual(sorted(item['path'] for item in CORRECTIONS['replacements']),[
            'scripts/mathtype-numbering.ps1','scripts/mathtype-word.ps1',
            'skills/mathtype-for-office/references/advanced-ribbon-operations.md',
            'skills/mathtype-for-office/references/advanced-ribbon-operations.md',
            'skills/mathtype-for-office/references/troubleshooting.md'])

    def test_upstream_output_coordination_rules_are_restored_in_full(self):
        self.assertEqual(CORRECTIONS['upstream_output_source'],'a5b5abb69a6e181461118a83eb5030f0b8c02d0c')
        rules=CORRECTIONS['upstream_output_rules']
        self.assertEqual(len(rules),8)
        text=(ROOT/'skills/mathtype-for-office/references/common-workflow.md').read_text(encoding='utf-8')
        for rule in rules:
            self.assertIn(rule.replace('mathtype-for-word','mathtype-for-office'),text)

    def test_original_sixteen_tool_interfaces_are_backward_compatible(self):
        actual={t['name']:t for t in mcp_server.TOOLS}
        self.assertEqual(len(actual),23)
        optional = {'render_mathtype_word_document': 'preserve_existing_omml',
                    'validate_mathtype_word_document': 'omml_baseline_path'}
        for original in BASELINE['tools']:
            name=original['name']
            current=dict(actual[name])
            if name in optional:
                schema=dict(current['inputSchema'])
                props=dict(schema['properties'])
                self.assertIn(optional[name], props)
                self.assertNotIn(optional[name], schema['required'])
                props.pop(optional[name])
                current['inputSchema']={**schema, 'properties': props}
            self.assertEqual(current['inputSchema'],original['inputSchema'])
            self.assertEqual(current['annotations'],original['annotations'])
            if original['name']!='validate_mathtype_word_document':
                self.assertEqual(current,original)
            else:
                self.assertEqual(current['description'],original['description'].replace('simple MathType-native','simple or chapter/section-aware MathType-native'))

    def test_four_discoverable_skills_share_one_service(self):
        folders={p.parent.name for p in (ROOT/'skills').glob('*/SKILL.md')}
        self.assertEqual(folders,NAMES)
        for name in NAMES:
            text=(ROOT/'skills'/name/'agents/openai.yaml').read_text(encoding='utf-8')
            self.assertIn('allow_implicit_invocation: true',text)
            self.assertIn('value: "mathtype-for-office"',text)
            self.assertIn('transport: "stdio"',text)
            self.assertIn('$'+name,text)
            self.assertIn('Jia-Ming Zhou (Felimet)',(ROOT/'skills'/name/'LICENSE.txt').read_text())

    def test_extracted_plugin_and_standalone_references_close(self):
        for filename,subfolder,expected in [('mathtype-for-office-plugin.zip','mathtype-for-office/skills',NAMES),
                                           ('mathtype-for-office.skill','',{'mathtype-for-office'})]:
            with self.subTest(package=filename),tempfile.TemporaryDirectory() as directory:
                with zipfile.ZipFile(ROOT/'dist'/filename) as package: package.extractall(directory)
                skills=Path(directory)/subfolder
                self.assertEqual({p.parent.name for p in skills.glob('*/SKILL.md')},expected)
                for path in skills.rglob('*.md'):
                    for link in links(path):
                        self.assertTrue(link.is_relative_to(Path(directory).resolve()),str(link))
                        self.assertTrue(link.is_file(),f'{path}: {link}')
                if filename.endswith('.skill'):
                    root=skills/'mathtype-for-office'
                    reached=set();pending=[root/'SKILL.md']
                    while pending:
                        path=pending.pop().resolve()
                        if path in reached: continue
                        reached.add(path)
                        pending.extend(p for p in links(path) if p.suffix=='.md')
                    for item in BASELINE['sections']:
                        target=root/'references'/Path(item['destination']).name
                        self.assertIn(target.resolve(),reached)


if __name__=='__main__': unittest.main()
