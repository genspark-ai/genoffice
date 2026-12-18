import hashlib
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile


HERE = Path(__file__).resolve().parent
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
REL = '{http://schemas.openxmlformats.org/package/2006/relationships}'


class FixtureV1Test(unittest.TestCase):
    def test_frozen_bytes_reproduce_from_the_generator_alone(self):
        with tempfile.TemporaryDirectory() as directory:
            work = Path(directory)
            generator = work / 'generate_fixture.py'
            shutil.copyfile(HERE / generator.name, generator)
            subprocess.run([sys.executable, '-I', str(generator)], cwd=work, check=True)
            for name in ('fixture-v1.docx', 'fixture-v1.manifest.json'):
                self.assertEqual((work / name).read_bytes(), (HERE / name).read_bytes(), name)

    def test_package_has_only_expected_synthetic_parts_and_local_relationships(self):
        path = HERE / 'fixture-v1.docx'
        manifest = json.loads((HERE / 'fixture-v1.manifest.json').read_text('utf-8'))
        self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(), manifest['sha256'])
        allowed = {
            '[Content_Types].xml', '_rels/.rels', 'word/document.xml',
            'word/_rels/document.xml.rels', 'word/styles.xml', 'word/header1.xml',
            'word/header2.xml', 'word/footer1.xml',
            *(f'word/media/synthetic-{i:02d}.png' for i in range(9)),
        }
        with ZipFile(path) as doc:
            self.assertEqual(set(doc.namelist()), allowed)
            self.assertIsNone(doc.testzip())
            for part in ('_rels/.rels', 'word/_rels/document.xml.rels'):
                for relationship in ET.fromstring(doc.read(part)).iter(REL + 'Relationship'):
                    self.assertNotIn('TargetMode', relationship.attrib)
                    target = relationship.attrib['Target']
                    self.assertNotIn('..', target)
                    self.assertFalse(target.startswith('/'))
                    self.assertNotIn(':', target)
                    self.assertIn(('word/' if part.startswith('word/') else '') + target, allowed)
            for name in allowed:
                if name.endswith('.png'):
                    self.assertTrue(doc.read(name).startswith(b'\x89PNG\r\n\x1a\n'))

    def test_scenarios_reference_unique_anchors_in_the_docx_story(self):
        contract = json.loads((HERE / 'protocol-v1.json').read_text('utf-8'))
        manifest = json.loads((HERE / 'fixture-v1.manifest.json').read_text('utf-8'))
        with ZipFile(HERE / 'fixture-v1.docx') as doc:
            root = ET.fromstring(doc.read('word/document.xml'))
        text = ''.join(node.text or '' for node in root.iter(W + 't'))
        self.assertEqual(hashlib.sha256(text.encode('utf-8')).hexdigest(), manifest['bodyTextSha256'])
        self.assertEqual(set(contract['requiredAnchors']), set(manifest['anchors']))
        scenario_ids = [scenario['id'] for scenario in contract['scenarios']]
        self.assertEqual(len(scenario_ids), len(set(scenario_ids)))
        referenced = {anchor for scenario in contract['scenarios'] for anchor in scenario['anchors']}
        self.assertEqual(referenced, set(contract['requiredAnchors']))
        self.assertIn(contract['inputs']['farJump']['tailIdentityAnchor'], referenced)
        for anchor in contract['requiredAnchors']:
            with self.subTest(anchor=anchor):
                self.assertEqual(text.count(anchor), 1)
        bookmarks = {node.attrib[W + 'name'] for node in root.iter(W + 'bookmarkStart')}
        self.assertTrue({'FVP1_HOME', 'FVP1_MIDDLE', 'FVP1_TAIL'}.issubset(bookmarks))
        self.assertIn('FVP1-FIRST', next(root.iter(W + 't')).text)
        self.assertEqual(next(reversed(list(root.iter(W + 't')))).text, 'FVP1-FINAL')
        self.assertGreaterEqual(sum(1 for _ in root.iter(W + 'tbl')), 170)
        self.assertGreaterEqual(sum(1 for _ in root.iter(W + 'sectPr')), 20)
        self.assertGreaterEqual(sum(1 for _ in root.iter(W + 'drawing')), 80)
        self.assertIsNotNone(root.find('.//' + W + 'tblHeader'))
        self.assertIsNotNone(root.find('.//' + W + 'vMerge'))
        self.assertIsNotNone(root.find('.//' + W + 'gridSpan'))
        self.assertIsNone(root.find('.//' + W + 'footnoteReference'))
        self.assertIsNone(root.find('.//' + W + 'endnoteReference'))
        for section in root.iter(W + 'sectPr'):
            self.assertEqual(section.find(W + 'cols').get(W + 'num'), '1')


if __name__ == '__main__':
    unittest.main()
