import json
import re
import unittest
import zipfile
from pathlib import Path
from lxml import etree
from docx import Document

ROOT = Path(__file__).resolve().parents[2]
DIR = ROOT / 'RIGHTEL-رایتل'
PROPOSAL = DIR / 'Aron-Rightel-پروپوزال.docx'
DATA = ROOT / 'generator/data/RIGHTEL.json'
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}


class RightelDeliverables(unittest.TestCase):
    def test_structural_constraints(self):
        with zipfile.ZipFile(PROPOSAL) as z:
            for name in z.namelist():
                if name.endswith('.xml'):
                    self.assertNotIn('\u0654', z.read(name).decode('utf-8'))
            document = etree.fromstring(z.read('word/document.xml'))
            notes = etree.fromstring(z.read('word/footnotes.xml'))
            self.assertTrue(document.xpath('//w:footnoteReference', namespaces=NS))
            self.assertIn('عموم‌ها', ''.join(notes.xpath('//w:t/text()', namespaces=NS)))
        text = '\n'.join(p.text for p in Document(PROPOSAL).paragraphs)
        self.assertIn('پیشنهاد هم‌مسیری و ساخت اعتبار پایدار', text)
        self.assertIn('۲۱ اکتبر ۲۰۲۶ (۲۹ مهر ۱۴۰۵)', text)
        self.assertIn('آموخته این الگو:', text)
        self.assertNotIn('درس این الگو', text)
        self.assertNotIn('قیمت', text)
        self.assertNotIn('تعرفه', text)
        self.assertNotIn('Private 5G', text)
        self.assertIsNone(re.search(r'\[R\d{3}', text))
        self.assertNotIn('research/', text)
        self.assertNotIn('گزارش تحقیق', text)
        self.assertNotIn('تحقیقات بازار', text)
        self.assertLessEqual(len(re.findall(r'(?<![\u0600-\u06FF])ما(?![\u0600-\u06FF])', text)), 4)

    def test_data_shape_matches_playbook(self):
        d = json.loads(DATA.read_text(encoding='utf-8'))
        self.assertGreaterEqual(len(d['section1']['axes']), 4)
        self.assertGreaterEqual(len(d['section2']['layers']), 4)
        self.assertEqual(len(d['section2']['models']), 5)
        self.assertTrue(any('Huawei' in m['body'] for m in d['section2']['models']))
        for m in d['section2']['models']:
            self.assertIn('(', m['body'])
            self.assertTrue(m['lesson'])


if __name__ == '__main__':
    unittest.main()
