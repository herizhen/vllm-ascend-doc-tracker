import importlib.util
import unittest
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parents[1]
SCRIPT = SKILL_DIR / "scripts" / "gen_model_support_list.py"

spec = importlib.util.spec_from_file_location("gen_model_support_list", SCRIPT)
module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(module)


class SunsetParsingTest(unittest.TestCase):
    def test_discontinued_and_deployment_are_per_model(self):
        text = """
# Qwen3.5-27B & Qwen3.6-27B

Qwen3.5-27B model has been discontinued since vLLM Ascend v0.34.0 and will no longer receive support or fixes in subsequent versions. For deployment, please refer to the historical version documentation.

Qwen3.6-27B is still maintained.
"""
        self.assertEqual(module.parse_discontinued(text), {"Qwen3.5-27B": "v0.34.0"})
        self.assertEqual(module.parse_deployment_sunset(text), {"Qwen3.5-27B"})

    def test_release_note_deprecations(self):
        text = """
## v0.34.0 - 2026.12.03

### Deprecation and Configuration Changes

- **Upcoming model deprecations**: the following models will be removed in v0.34.0:
    - Qwen3-32B
    - GLM-5.1
    - Model Runner V1 has been removed.

## v0.33.0 - 2026.10.01

- **Upcoming model deprecations**:
    - OldModel-1B
"""
        self.assertEqual(
            module.parse_release_deprecations(text, "v0.34.0"),
            ["Qwen3-32B", "GLM-5.1"],
        )

    def test_parameter_suffix_alias(self):
        source = set(module.candidate_keys("GLM-5.1"))
        baseline = set(module.candidate_keys("GLM5.1-744B"))
        self.assertTrue(source & baseline)

    def test_release_note_prefers_supported_model(self):
        records = [
            {"name": "Direct-Model", "expanded": False},
            {"name": "Expanded-Model", "expanded": True},
        ]
        kept, removed = module.filter_release_sunset(records, ["Direct-Model", "Expanded-Model"])

        self.assertEqual(removed, ["Expanded-Model"])
        self.assertEqual([record["name"] for record in kept], ["Direct-Model"])
        self.assertTrue(kept[0]["notes_sunset"])

    def test_version_compare(self):
        self.assertTrue(module.version_at_least("v0.34.0", "v0.34.0"))
        self.assertTrue(module.version_at_least("v0.34.0", "v0.33.9"))
        self.assertFalse(module.version_at_least("v0.33.0", "v0.34.0"))


if __name__ == "__main__":
    unittest.main()
