import unittest
import os
import sys

scripts_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'scripts'))
if scripts_dir not in sys.path:
    sys.path.insert(0, scripts_dir)

from parser import extract_text_from_file

class TestParser(unittest.TestCase):
    def test_txt_parsing(self):
        sample_path = os.path.join(os.path.dirname(__file__), 'sample_assignment.txt')
        with open(sample_path, 'w', encoding='utf-8') as f:
            f.write('Student: Hong Gildong\nassignment content')
        res = extract_text_from_file(sample_path)
        self.assertIn('Gildong', res['text'])
        self.assertEqual(res['mode'], 'text')
        if os.path.exists(sample_path):
            os.remove(sample_path)

    def test_image_path(self):
        sample_img = os.path.join(os.path.dirname(__file__), 'sample.png')
        with open(sample_img, 'w', encoding='utf-8') as f:
            f.write('fake image')
        res = extract_text_from_file(sample_img)
        self.assertEqual(res['mode'], 'vision')
        if os.path.exists(sample_img):
            os.remove(sample_img)

if __name__ == '__main__':
    unittest.main()
