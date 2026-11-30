"""Local regression tests; no desktop application or inference service required."""
from copy import deepcopy
from pathlib import Path
import tempfile
import unittest

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

import fidelity as f


class FidelityTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        im = Image.new('RGBA', (400, 200), '#EEF2FF')
        d = ImageDraw.Draw(im)
        d.rounded_rectangle((42, 32, 116, 108), radius=12, fill='white', outline='black', width=3)
        d.ellipse((57, 55, 65, 63), fill='black')
        d.ellipse((91, 55, 99, 63), fill='black')
        im.save(self.root / 'source.png')
        preview = im.copy()
        ImageDraw.Draw(preview).rectangle((42, 32, 116, 108), fill='cyan')
        preview.save(self.root / 'preview.png')
        self.manifest = {
            'schema_version': 1, 'source_image': 'source.png', 'vector_preview': 'preview.png',
            'view_box': [0, 0, 400, 200], 'slide_index': 1,
            'review': {'layout': 'pass', 'text': 'pass', 'connections': 'pass'},
            'icons': [{'id': 'robot', 'source_bbox': [40, 30, 80, 80],
                       'target_bbox': [40, 30, 80, 80], 'target_names': ['robot'],
                       'decision': 'replace_raster', 'comparison': 'mismatch',
                       'observation': 'Square native head differs from rounded source face.',
                       'background_reviewed': True, 'contains_diagram_text': False,
                       'allowed_icon_text': []}]}
        self.manifest_path = self.root / 'manifest.json'
        self.deck_path = self.root / 'vector.pptx'
        p = Presentation()
        p.slide_width, p.slide_height = Inches(8), Inches(4)
        s = p.slides.add_slide(p.slide_layouts[6])
        for name, kind, x, y, w, h in [
            ('background', MSO_SHAPE.RECTANGLE, 0, 0, 8, 4),
            ('robot', MSO_SHAPE.RECTANGLE, .8, .6, 1.6, 1.6),
            ('kept-icon', MSO_SHAPE.OVAL, 4, 1, 1, 1)]:
            shape = s.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
            shape.name = name
        text = s.shapes.add_textbox(Inches(2), Inches(3), Inches(5), Inches(.5))
        text.name, text.text = 'editable-label', 'Editable label / 可编辑文字'
        text.text_frame.paragraphs[0].runs[0].hyperlink.address = 'https://example.com/'
        following = p.slides.add_slide(p.slide_layouts[6])
        following.shapes.add_textbox(0, 0, Inches(4), Inches(1)).text = 'Unrelated following slide'
        p.save(self.deck_path)

    def tearDown(self):
        self.temp.cleanup()

    def prepare(self):
        f.write_json(self.manifest_path, self.manifest)
        return Path(f.prepare(self.manifest_path, self.root / 'review')['prepared'])

    def apply(self):
        return f.file_pair(self.prepare(), self.deck_path, self.root / 'paired.pptx')

    def test_exact_source_pixels_white_face_and_aspect_ratio(self):
        self.manifest['icons'][0]['target_bbox'] = [40, 30, 120, 80]
        p = f.verified_prepared(self.prepare())
        with Image.open(p['patches'][0]['asset']) as patch, Image.open(self.root / 'source.png') as original:
            self.assertEqual(patch.tobytes(), original.crop((40, 30, 120, 110)).tobytes())
            self.assertEqual(patch.getpixel((40, 40)), (255, 255, 255, 255))
        self.assertEqual(p['patches'][0]['placement'], [60, 30, 80, 80])

    def test_mask_changes_alpha_only_and_requires_exact_size(self):
        mask = Image.new('L', (80, 80), 255)
        ImageDraw.Draw(mask).rectangle((0, 0, 9, 79), fill=0)
        mask.save(self.root / 'mask.png')
        self.manifest['icons'][0]['alpha_mask'] = 'mask.png'
        p = f.verified_prepared(self.prepare())
        with Image.open(p['patches'][0]['asset']) as patch, Image.open(self.root / 'source.png') as original:
            self.assertEqual(patch.convert('RGB').tobytes(), original.crop((40, 30, 120, 110)).convert('RGB').tobytes())
            self.assertEqual(patch.getpixel((1, 1))[3], 0)
            self.assertEqual(patch.getpixel((40, 40))[3], 255)
        Image.new('L', (2, 2), 255).save(self.root / 'mask.png')
        with self.assertRaisesRegex(ValueError, 'exactly match'):
            self.prepare()

    def test_pending_visual_review_cannot_apply(self):
        self.manifest['icons'][0]['decision'] = 'pending'
        with self.assertRaisesRegex(ValueError, 'resolve all reviews'):
            f.verified_prepared(self.prepare())
        self.manifest['icons'][0]['decision'] = 'keep_vector'
        with self.assertRaises(ValueError):
            f.verified_prepared(self.prepare())

    def test_changed_reviewed_input_rejected(self):
        prepared = self.prepare()
        self.manifest_path.write_text('{}', encoding='utf-8')
        with self.assertRaisesRegex(ValueError, 'manifest changed'):
            f.verified_prepared(prepared)
        prepared = self.prepare()
        patch = f.read_json(prepared)['patches'][0]['asset']
        Image.new('RGBA', (80, 80), 'red').save(patch)
        with self.assertRaisesRegex(ValueError, 'Patch robot changed'):
            f.verified_prepared(prepared)

    def test_invalid_regions_and_duplicate_targets_rejected(self):
        icon = deepcopy(self.manifest['icons'][0])
        for bbox in ([390, 30, 80, 80], [0, 0, 400, 200], [40.5, 30, 80, 80]):
            with self.subTest(bbox=bbox):
                self.manifest['icons'][0]['source_bbox'] = bbox
                with self.assertRaises(ValueError):
                    self.prepare()
        self.manifest['icons'] = [icon, {**deepcopy(icon), 'id': 'robot-2'}]
        with self.assertRaisesRegex(ValueError, 'more than one'):
            self.prepare()

    def test_duplicate_preserves_source_text_relationships_and_z_order(self):
        before_bytes = self.deck_path.read_bytes()
        original = Presentation(self.deck_path)
        source_xml = original.slides[0]._element.xml
        following_xml = original.slides[1]._element.xml
        result = self.apply()
        self.assertEqual(result['status'], 'needs_final_visual_review')
        self.assertEqual(self.deck_path.read_bytes(), before_bytes)
        paired = Presentation(result['pptx'])
        self.assertEqual(len(paired.slides), 3)
        self.assertEqual(paired.slides[0]._element.xml, source_xml)
        self.assertEqual(paired.slides[2]._element.xml, following_xml)
        self.assertEqual(f.picture_count(paired.slides[0].shapes), 0)
        self.assertEqual(f.picture_count(paired.slides[1].shapes), 1)
        self.assertEqual([s.name for s in paired.slides[1].shapes],
                         ['background', 'FIDELITY_PATCH_robot', 'kept-icon', 'editable-label'])
        self.assertEqual(f.text_values(paired.slides[0].shapes), f.text_values(paired.slides[1].shapes))
        label = paired.slides[1].shapes[-1]
        self.assertEqual(label.text_frame.paragraphs[0].runs[0].hyperlink.address, 'https://example.com/')
        picture = paired.slides[1].shapes[1]
        self.assertEqual(picture.width, picture.height)

    def test_targets_protect_non_icon_text(self):
        self.manifest['icons'][0]['target_names'] = ['editable-label']
        with self.assertRaisesRegex(ValueError, 'unapproved text'):
            self.apply()
        self.assertFalse((self.root / 'paired.pptx').exists())

    def test_missing_and_interleaved_targets_rejected(self):
        for targets in (['missing-icon'], ['background', 'kept-icon']):
            with self.subTest(targets=targets):
                self.manifest['icons'][0]['target_names'] = targets
                with self.assertRaises(ValueError):
                    self.apply()

    def test_explicit_decorative_icon_text_is_allowed(self):
        p = Presentation(self.deck_path)
        p.slides[0].shapes[1].text = 'HOTEL'
        p.save(self.deck_path)
        self.manifest['icons'][0]['allowed_icon_text'] = ['HOTEL']
        result = self.apply()
        p = Presentation(result['pptx'])
        self.assertIn('HOTEL', f.text_values(p.slides[0].shapes))
        self.assertNotIn('HOTEL', f.text_values(p.slides[1].shapes))

    def test_zero_patches_still_duplicates_vector(self):
        self.manifest['icons'][0].update(decision='keep_vector', comparison='match')
        result = self.apply()
        self.assertEqual(result['patch_count'], 0)
        p = Presentation(result['pptx'])
        self.assertEqual(p.slides[0].shapes._spTree.xml, p.slides[1].shapes._spTree.xml)
        self.assertEqual(f.picture_count(p.slides[1].shapes), 0)

    def test_original_and_existing_output_never_overwritten(self):
        prepared = self.prepare()
        with self.assertRaisesRegex(ValueError, 'new output'):
            f.file_pair(prepared, self.deck_path, self.deck_path)
        self.apply()
        with self.assertRaisesRegex(ValueError, 'new output'):
            f.file_pair(prepared, self.deck_path, self.root / 'paired.pptx')

    def test_existing_fidelity_copy_rejected(self):
        result = self.apply()
        with self.assertRaisesRegex(ValueError, 'already exists'):
            f.file_pair(self.prepare(), result['pptx'], self.root / 'again.pptx')

    def test_picture_on_pure_vector_source_rejected(self):
        p = Presentation(self.deck_path)
        p.slides[0].shapes.add_picture(str(self.root / 'source.png'), 0, 0, Inches(1), Inches(.5))
        p.save(self.deck_path)
        with self.assertRaisesRegex(ValueError, 'contains pictures'):
            self.apply()


if __name__ == '__main__':
    unittest.main()
