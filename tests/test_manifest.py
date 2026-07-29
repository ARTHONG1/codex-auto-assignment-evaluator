import unittest
import json
import os

class TestManifest(unittest.TestCase):
    def test_plugin_manifest_exists_and_valid(self):
        manifest_path = os.path.join(os.path.dirname(__file__), '..', '.codex-plugin', 'plugin.json')
        self.assertTrue(os.path.exists(manifest_path), f"Manifest file missing at {manifest_path}")
        with open(manifest_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        self.assertEqual(data.get("name"), "codex-assignment-evaluator")
        self.assertIn("version", data)
        self.assertIn("description", data)

if __name__ == '__main__':
    unittest.main()
