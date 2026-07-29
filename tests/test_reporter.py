import unittest
import os
import sys

scripts_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'scripts'))
if scripts_dir not in sys.path:
    sys.path.insert(0, scripts_dir)

from reporter import generate_excel_summary, generate_student_pdf

class TestReporter(unittest.TestCase):
    def test_excel_and_pdf_generation(self):
        sample_evals = [
            {
                'student_name': 'Hong Gildong',
                'file_name': 'hong_gildong_science.pdf',
                'total_score': 95,
                'scores': {'completeness': 30, 'accuracy': 28, 'logic': 24, 'formatting': 13},
                'feedback': 'Excellent analysis and structure.',
                'strengths': 'High conceptual accuracy',
                'improvements': 'Format minor alignment'
            }
        ]
        test_out_dir = os.path.join(os.path.dirname(__file__), 'out_test')
        excel_path = os.path.join(test_out_dir, 'output_test.xlsx')
        pdf_path = os.path.join(test_out_dir, 'output_test.pdf')
        
        generate_excel_summary(sample_evals, excel_path)
        generate_student_pdf(sample_evals[0], pdf_path)
        
        self.assertTrue(os.path.exists(excel_path))
        self.assertTrue(os.path.exists(pdf_path))
        
        if os.path.exists(excel_path): os.remove(excel_path)
        if os.path.exists(pdf_path): os.remove(pdf_path)
        if os.path.exists(test_out_dir): os.rmdir(test_out_dir)

if __name__ == '__main__':
    unittest.main()
