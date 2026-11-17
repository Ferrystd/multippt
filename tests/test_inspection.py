import copy
import tempfile
import unittest
import zipfile
from pathlib import Path

from multippt.config import DataError, load_show, resolve_decks
from multippt.inspection import inspect_deck


class InspectionTests(unittest.TestCase):
    def test_native_ids_and_trigger_targets_are_not_indices(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / 'fixture.pptx'
            with zipfile.ZipFile(str(path), 'w') as z:
                z.writestr('ppt/presentation.xml', '''<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="900" r:id="rId7"/></p:sldIdLst></p:presentation>''')
                z.writestr('ppt/_rels/presentation.xml.rels', '''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/></Relationships>''')
                z.writestr('ppt/slides/slide3.xml', '''<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld name="Intro"><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="42" name="Trigger"/></p:nvSpPr><p:txBody><a:p><a:r><a:t>Hello</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:timing><p:tnLst><p:cond evt="onClick"><p:tgtEl><p:spTgt spid="42"/></p:tgtEl></p:cond></p:tnLst></p:timing></p:sld>''')
            slide = inspect_deck(path)['slides'][0]
            self.assertEqual((slide['index'], slide['slideId']), (1, 900))
            self.assertEqual(slide['shapes'][0]['shapeId'], 42)
            self.assertTrue(slide['shapes'][0]['isTrigger'])
            self.assertEqual(slide['text'], 'Hello')

    def test_invalid_package_has_readable_error(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / 'bad.pptx'
            path.write_text('not a zip', encoding='utf-8')
            with self.assertRaises(DataError):
                inspect_deck(path)

    def test_runtime_load_preserves_config_and_anchors_paths(self):
        path = Path(__file__).resolve().parents[1] / 'examples/00-minimal/show.yaml'
        show = load_show(path)
        before = copy.deepcopy(show)
        paths = resolve_decks(show, path)
        self.assertEqual(paths['A'], path.parent / 'slides/a.pptx')
        self.assertEqual(show, before)
        self.assertEqual(show['channels']['A']['engine'], 'powerpoint')


if __name__ == '__main__':
    unittest.main()
