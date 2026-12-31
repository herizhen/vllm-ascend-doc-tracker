import importlib.util
import tempfile
import unittest
from pathlib import Path

import openpyxl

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


class BaselineMatchingTest(unittest.TestCase):
    def _baseline(self, names):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        path = Path(directory.name) / "baseline.xlsx"
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "大语言模型列表"
        sheet.append(list(module.TEMPLATE_FIELDS))
        for name in names:
            row = ["" for _ in module.TEMPLATE_FIELDS]
            row[0] = name
            row[2] = f"{name} 的多卡能力"
            sheet.append(row)
        workbook.save(path)
        return module.load_baseline_workbook(path)

    def test_unique_parameter_is_the_same_model(self):
        hit = module.lookup_baseline("GLM-5.1", self._baseline(["GLM5.1-744B"]))
        self.assertEqual(hit.get("模型名称"), "GLM5.1-744B")

    def test_multiple_parameters_leave_fields_blank(self):
        baseline = self._baseline(["GLM5.1-744B", "GLM5.1-355B"])
        self.assertEqual(module.lookup_baseline("GLM-5.1", baseline), {})

    def test_conflicting_parameter_is_not_the_same_model(self):
        baseline = self._baseline(["GLM5.1-355B"])
        self.assertEqual(module.lookup_baseline("GLM5.1-744B", baseline), {})

    def test_activation_parameter_is_ignored(self):
        hit = module.lookup_baseline("Qwen3-30B", self._baseline(["Qwen3-30B-A3B"]))
        self.assertEqual(hit.get("模型名称"), "Qwen3-30B-A3B")

    def test_lookup_status(self):
        self.assertEqual(module.lookup_baseline_status("Unknown-1B", self._baseline(["GLM5.1-744B"]))[1], "new")
        self.assertEqual(
            module.lookup_baseline_status("GLM-5.1", self._baseline(["GLM5.1-744B", "GLM5.1-355B"]))[1],
            "ambiguous",
        )
        self.assertEqual(
            module.lookup_baseline_status("GLM5.1-744B", self._baseline(["GLM5.1-355B"]))[1],
            "conflict",
        )
        self.assertEqual(module.lookup_baseline_status("GLM-5.1", self._baseline(["GLM5.1-744B"]))[1], "hit")


class WorkbookMarkingTest(unittest.TestCase):
    @staticmethod
    def _cells(name, value="待人工确认"):
        cells = ["" for _ in module.TEMPLATE_FIELDS]
        cells[0] = name
        cells[2] = value
        return cells

    def test_changed_cells_and_new_rows(self):
        rows = [
            {"sheet": "大语言模型列表", "name": "New-Model", "cells": self._cells("New-Model"), "line": 1, "flag": "new"},
            {"sheet": "大语言模型列表", "name": "Old-Model", "cells": self._cells("Old-Model", "新值"), "line": 2, "flag": ""},
        ]
        module.mark_changes(rows, {("大语言模型列表", "Old-Model"): self._cells("Old-Model", "旧值")})
        self.assertEqual(rows[0]["changed"], set(range(len(module.TEMPLATE_FIELDS))))
        self.assertEqual(rows[1]["changed"], {2})

    def test_load_previous_cells_roundtrip(self):
        rows = [
            {
                "sheet": "大语言模型列表",
                "name": "New-Model",
                "cells": self._cells("New-Model", "原始值"),
                "line": 1,
                "flag": "",
            }
        ]
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        path = Path(directory.name) / "previous.xlsx"
        module.write_workbook(path, rows)

        previous = module.load_previous_cells(path)
        self.assertEqual(previous[("大语言模型列表", "New-Model")][2], "原始值")
        self.assertEqual(len(previous[("大语言模型列表", "New-Model")]), len(module.TEMPLATE_FIELDS))

    def test_font_colors(self):
        rows = [
            {"sheet": "大语言模型列表", "name": "New-Model", "cells": self._cells("New-Model"), "line": 1, "flag": "new"},
            {
                "sheet": "大语言模型列表",
                "name": "Alert-Model",
                "cells": self._cells("Alert-Model"),
                "line": 2,
                "flag": "alert",
                "alert_columns": {2},
            },
            {
                "sheet": "大语言模型列表",
                "name": "Changed-Model",
                "cells": self._cells("Changed-Model"),
                "line": 3,
                "flag": "",
                "changed": {2},
            },
        ]
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        path = Path(directory.name) / "out.xlsx"
        module.write_workbook(path, rows)

        worksheet = openpyxl.load_workbook(path)["大语言模型列表"]
        colors = [
            [cell.font.color.rgb if cell.font.color else None for cell in worksheet[index]]
            for index in (2, 3, 4)
        ]
        self.assertTrue(all(str(color).endswith(module.COLOR_NEW) for color in colors[0]))
        self.assertTrue(str(colors[1][2]).endswith(module.COLOR_ALERT))
        self.assertFalse(str(colors[1][0]).endswith(module.COLOR_ALERT))
        self.assertFalse(str(colors[1][4]).endswith(module.COLOR_ALERT))
        self.assertTrue(str(colors[2][2]).endswith(module.COLOR_NEW))
        self.assertFalse(str(colors[2][0]).endswith(module.COLOR_NEW))


class TutorialWeightLinkTest(unittest.TestCase):
    def test_extract_weight_links_by_model(self):
        text = """
# Qwen3-VL (Qwen3-VL-8B/32B)

## 3. Model Weight

### 3.1 Model Weight

| Weight Version | Download Links |
| `Qwen3-VL-8B` | [ModelScope](https://modelscope.cn/models/Qwen/Qwen3-VL-8B-Instruct) |
| `Qwen3-VL-32B` | [ModelScope](https://modelscope.cn/models/Qwen/Qwen3-VL-32B-Instruct)<br>[Hugging Face](https://huggingface.co/Qwen/Qwen3-VL-32B-Instruct) |
| Draft checkpoint | [ModelScope](https://example.com/draft) |

## 4. Next Steps

[GitHub](https://github.com/vllm-project/vllm-ascend)
"""
        models = module.parse_tutorial_models("Qwen3-VL (Qwen3-VL-8B/32B)")
        links = module.extract_weight_links(text, models)

        self.assertEqual(
            links["Qwen3-VL-8B"],
            ["ModelScope：`https://modelscope.cn/models/Qwen/Qwen3-VL-8B-Instruct`"],
        )
        self.assertEqual(
            links["Qwen3-VL-32B"],
            [
                "ModelScope：`https://modelscope.cn/models/Qwen/Qwen3-VL-32B-Instruct`",
                "Hugging Face：`https://huggingface.co/Qwen/Qwen3-VL-32B-Instruct`",
            ],
        )
        self.assertNotIn("draft", str(links).lower())
        self.assertNotIn("github.com", str(links))

    def test_weight_version_from_url(self):
        self.assertEqual(
            module.weight_version_from_url("https://www.modelscope.cn/models/Eco-Tech/Kimi-K3.1-Pro-w4a8"),
            "w4a8",
        )
        self.assertEqual(
            module.weight_version_from_url("https://www.modelscope.cn/models/Eco-Tech/Kimi-K3.1-Pro-w4a8-mxfp"),
            "w4a8-mxfp",
        )
        self.assertEqual(
            module.weight_version_from_url("https://huggingface.co/MiniMaxAI/MiniMax-M3.1-Flash"), ""
        )

    def test_extract_weight_links_with_version_label(self):
        text = """
### 3.1 Model Weight

| Weight Version | Download Links |
| `Kimi-K3.1-Pro-w4a8` | [ModelScope](https://www.modelscope.cn/models/Eco-Tech/Kimi-K3.1-Pro-w4a8) |
| `Kimi-K3.1-Pro-w4a8-mxfp` | [ModelScope](https://www.modelscope.cn/models/Eco-Tech/Kimi-K3.1-Pro-w4a8-mxfp) |
"""
        links = module.extract_weight_links(text, [])
        self.assertEqual(
            links[""],
            [
                "ModelScope（w4a8）：`https://www.modelscope.cn/models/Eco-Tech/Kimi-K3.1-Pro-w4a8`",
                "ModelScope（w4a8-mxfp）：`https://www.modelscope.cn/models/Eco-Tech/Kimi-K3.1-Pro-w4a8-mxfp`",
            ],
        )

    def test_normalize_weight_line(self):
        self.assertEqual(
            module.normalize_weight_line(
                "modelscope（A3）：https://www.modelscope.cn/models/Eco-Tech/DeepSeek-V4.1-Flash-w8a8"
            ),
            "ModelScope（A3）：`https://www.modelscope.cn/models/Eco-Tech/DeepSeek-V4.1-Flash-w8a8`",
        )
        self.assertEqual(
            module.normalize_weight_line("huggingface：https://huggingface.co/Qwen/Qwen3-8B"),
            "Hugging Face：`https://huggingface.co/Qwen/Qwen3-8B`",
        )
        self.assertEqual(
            module.normalize_weight_line("modelers：`https://modelers.cn/models/a`"),
            "Modelers：`https://modelers.cn/models/a`",
        )
        self.assertEqual(module.normalize_weight_line("未知格式"), "未知格式")

    def test_docs_section_url(self):
        base = "https://docs.vllm.ai/projects/ascend/en/v0.34.0rc/user_guide/support_matrix/supported_models.html"
        self.assertEqual(
            module.docs_section_url(base, module.SHEET_MULTIMODAL_UNDERSTANDING),
            f"{base}#multimodal-language-models",
        )
        self.assertEqual(
            module.docs_section_url(base, module.SHEET_LLM), f"{base}#text-only-language-models"
        )
        self.assertEqual(module.docs_section_url(base, module.SHEET_EMBEDDING), f"{base}#pooling-models")
        self.assertEqual(module.docs_section_url(base, module.SHEET_MULTIMODAL_GENERATION), "")

    def test_vendor_series_limited_categories(self):
        cases = {
            "Qwen3.8-Flash-Next": "Qwen",
            "DeepSeek-V4.1-Flash-1017": "DeepSeek",
            "GLM5.1-744B": "GLM",
            "Kimi-K3.1-Pro": "Kimi",
            "MiniMax-M3.1-Flash": "MiniMax",
            "Hunyuan-Video-1.0": "Hunyuan",
            "Step-5-Preview": "others",
            "SigLIP2": "others",
        }
        for name, expected in cases.items():
            self.assertEqual(module.vendor_series(name), expected, name)

    def test_extract_weight_links_without_section(self):
        self.assertEqual(module.extract_weight_links("# Model\n\nNo weights here.", []), {})


class TutorialReconcileTest(unittest.TestCase):
    def test_quant_formats_normalize(self):
        self.assertEqual(module.quant_formats("W8A8SC 稀疏量化"), {"稀疏量化"})
        self.assertEqual(module.quant_formats("W8A8 / W4A8 / W4A4"), {"W8A8", "W4A8", "W4A4"})
        self.assertEqual(module.quant_formats("MXFP8"), {"MXFP8"})
        self.assertEqual(module.format_quant({"W4A8", "W8A8"}), "W8A8量化：支持\nW4A8量化：支持")
        self.assertEqual(module.format_quant({"稀疏量化"}), "稀疏量化：支持")

    def test_hardware_set(self):
        text = (
            "Atlas 800I A2 推理服务器\n"
            "Atlas 800I A3 超节点服务器\n"
            "Ascend 950DT 系列产品\n"
            "Atlas 300I Duo 推理卡"
        )
        self.assertEqual(module.hardware_set(text), {"A2", "A3", "950DT", "300I Duo"})

    def test_extract_tutorial_quantization_by_model(self):
        text = """
### 3.1 Model Weight

| Model | Quantization | Hardware Requirement | Download |
| Qwen3-8B-W8A8SC | W8A8SC | Atlas 300I Duo (TP1) | [ModelScope](https://example.com/a) |
| Qwen3-14B-W8A8 | W8A8 | Atlas 800I A2 | [ModelScope](https://example.com/b) |
"""
        result = module.extract_tutorial_quantization(text, ["Qwen3-8B", "Qwen3-14B"])
        self.assertEqual(result["Qwen3-8B"], {"稀疏量化"})
        self.assertEqual(result["Qwen3-14B"], {"W8A8"})

    def test_reconcile_alerts_without_rewriting(self):
        fallback = {"多卡能力": "Atlas 800I A2 推理服务器", "量化": "W8A8量化：支持"}
        items = [
            {
                "tutorial_quant": {"W4A8"},
                "tutorial_hardware": {"A2"},
                "weight_hardware": {"A2", "950DT"},
            }
        ]
        notes = module.reconcile_with_tutorial("Test-Model", items, fallback)
        self.assertEqual(len(notes), 2)
        self.assertTrue(notes[0].startswith("Test-Model｜量化"))
        self.assertTrue(notes[1].startswith("Test-Model｜硬件规格"))

    def test_reconcile_keeps_flag_when_consistent(self):
        fallback = {"多卡能力": "Atlas 800I A2 推理服务器", "量化": "W8A8量化：支持"}
        items = [
            {
                "tutorial_quant": {"W8A8"},
                "tutorial_hardware": {"A2"},
                "weight_hardware": {"A2"},
            }
        ]
        self.assertEqual(module.reconcile_with_tutorial("Test-Model", items, fallback), [])


if __name__ == "__main__":
    unittest.main()
