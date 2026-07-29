import unittest
import json
import os

class TestRubric(unittest.TestCase):
    def test_rubric_file_structure(self):
        rubric_path = os.path.join(os.path.dirname(__file__), '..', 'scripts', 'rubric.json')
        self.assertTrue(os.path.exists(rubric_path), f"Rubric file missing at {rubric_path}")
        with open(rubric_path, 'r', encoding='utf-8') as f:
            rubric = json.load(f)
        self.assertIn('criteria', rubric)
        self.assertGreaterEqual(len(rubric['criteria']), 3)
        self.assertEqual(rubric['max_total_score'], 100)

if __name__ == '__main__':
    unittest.main()
