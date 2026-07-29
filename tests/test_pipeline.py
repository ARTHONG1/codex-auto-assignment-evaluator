import unittest
import os
import sys
import subprocess

class TestPipeline(unittest.TestCase):
    def test_pipeline_help_flag(self):
        py_path = sys.executable
        script_path = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'scripts', 'evaluate.py'))
        cmd = [py_path, script_path, "--help"]
        res = subprocess.run(cmd, capture_output=True, text=True)
        self.assertEqual(res.returncode, 0)
        self.assertIn("--drive-url", res.stdout)

if __name__ == '__main__':
    unittest.main()
