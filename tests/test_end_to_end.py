import unittest
import os
import sys

scripts_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'scripts'))
if scripts_dir not in sys.path:
    sys.path.insert(0, scripts_dir)

from parser import extract_text_from_file
from reporter import generate_excel_summary, generate_student_pdf

class TestEndToEnd(unittest.TestCase):
    def test_full_flow(self):
        mock_file = os.path.join(os.path.dirname(__file__), 'sample_student.txt')
        with open(mock_file, 'w', encoding='utf-8') as f:
            f.write('Student: Lee Mongryong\nAssignment: Solar system research...')
            
        parsed = extract_text_from_file(mock_file)
        self.assertEqual(parsed['mode'], 'text')
        self.assertIn('Mongryong', parsed['text'])
        
        eval_record = {
            'student_name': 'Lee Mongryong',
            'file_name': 'sample_student.txt',
            'total_score': 90,
            'scores': {'completeness': 28, 'accuracy': 27, 'logic': 22, 'formatting': 13},
            'feedback': 'Excellent research document.',
            'strengths': 'Well organized facts',
            'improvements': 'Elaborate conclusion'
        }
        
        test_out_dir = os.path.join(os.path.dirname(__file__), 'out_e2e')
        out_excel = os.path.join(test_out_dir, 'output_e2e_test.xlsx')
        out_pdf = os.path.join(test_out_dir, 'output_e2e_test.pdf')
        
        generate_excel_summary([eval_record], out_excel)
        generate_student_pdf(eval_record, out_pdf)
        
        self.assertTrue(os.path.exists(out_excel))
        self.assertTrue(os.path.exists(out_pdf))
        
        if os.path.exists(mock_file): os.remove(mock_file)
        if os.path.exists(out_excel): os.remove(out_excel)
        if os.path.exists(out_pdf): os.remove(out_pdf)
        if os.path.exists(test_out_dir): os.rmdir(test_out_dir)

if __name__ == '__main__':
    unittest.main()
