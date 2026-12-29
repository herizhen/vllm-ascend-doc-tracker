# vLLM Ascend 模型支持列表 Skill

从 vLLM Ascend 目标版本分支的 `supported_models.md` 生成昇腾社区模型查询助手使用的 4-sheet 工作簿。

## 适用场景

- 目标版本的 `releases/vX.Y.Z` 分支已创建，需要在正式发布前准备好模型支持列表。
- 发布后分支有新提交，需要刷新列表。

## 规则摘要

- **唯一来源**：`releases/vX.Y.Z` 分支最新提交下的 `docs/source/user_guide/support_matrix/supported_models.md`；不固定 tag，不使用 main。
- **日落判断**：tutorial discontinued、`release_notes` 官方列表、supported_models 状态三者交叉校验；部署段是否按模型指向 historical version documentation 作为补充信号。口径不一致时以 supported_models 的 ✅ 为准写入，并打印 `[WARN]` 提示修改文档。
- **只收录 ✅**：`Support` 列为 🔵 / 🟡 / 🔴 / ❌ 的模型一律排除。
- **固定 4 个 sheet**：大语言模型列表、嵌入模型支持列表、多模态理解模型列表、多模态生成模型列表；多模态生成保持空表，嵌入表写入 Pooling Models 的 ✅ 模型。
- **固定 13 列**，一行一个模型，产品系列为逗号分隔的多值。
- **缺失字段回填**：源表没有的字段从 `assets/v0.30.0_baseline.xlsx` 同名模型复制；仍找不到则留空。
- 不写性能数据，不修改上游 `supported_models.md`。

## 目录结构

```text
vllm-ascend-model-support-list/
├── SKILL.md                          # agent 执行说明
├── README.md                         # 本文件
├── requirements.txt                  # Python 依赖
├── assets/
│   └── v0.30.0_baseline.xlsx         # v0.30.0 回填基线
├── scripts/
│   └── gen_model_support_list.py     # 生成脚本
└── tests/
    └── test_sunset.py                # 日落解析回归测试
```

## 依赖

- Python 3.9+
- `openpyxl`
- 可访问 GitHub；触发 API 限流时设置 `GITHUB_TOKEN`

```powershell
python -m pip install -r requirements.txt
```

## 使用方法

在仓库根目录执行：

```powershell
python skills/vllm-ascend-model-support-list/scripts/gen_model_support_list.py --version v0.34.0
```

| 参数 | 说明 |
| --- | --- |
| `--version` | 必填，目标版本，例如 `v0.34.0`，默认取 `releases/v0.34.0` 分支 |
| `--ref` | 指定来源分支或 commit，默认 `releases/<version>` |
| `--baseline-workbook` | 历史版本表格，默认 `assets/v0.30.0_baseline.xlsx` |
| `--source` | 本地 md，仅离线校验，产物不得上传 |
| `--commit` | 手工指定 commit，仅离线校验 |
| `--out` | 输出目录，默认 `./model-support-list/<version>/` |

输出：

```text
model-support-list/v0.34.0/
├── vllm_ascend_model_support_list_v0.34.0.xlsx
└── vllm_ascend_model_support_list_v0.34.0.md
```

## 工作簿说明

| sheet | 内容 |
| --- | --- |
| 大语言模型列表 | Text-Only / Generative 的 ✅ 模型 |
| 嵌入模型支持列表 | Pooling Models 的 ✅ 模型（SigLIP2），字段沿用 v0.30.0 |
| 多模态理解模型列表 | Multimodal Language Models 的 ✅ 模型 |
| 多模态生成模型列表 | 空表，仅 13 列表头 |

13 列：模型名称、系列、多卡能力、数据类型、量化、MTP、数据并行、负载均衡、服务化、长序列、prompts（提示词）最大长度、产品系列、模型权重链接。

空白表示源表和 v0.30.0 基线都没有对应数据，需要人工 review；空白不等于“不支持”。

## 字段口径

| 列 | 取值 |
| --- | --- |
| 模型名称 | 照抄源表显示名；教程标题括号列出多个具体规格的泛指型号按具体规格拆行，教程标注自目标版本起日落的型号与平台口径不写入的规格（`Qwen3-0.6B/1.7B/4B`）排除 |
| 系列 | 具体型号系列：Qwen3.6、Qwen3.5、Qwen3-VL、Qwen3.8、kimi 等（优先取 v0.30.0 基线，其次按名称推导） |
| 多卡能力 | 从 v0.30.0 基线复制原文，含产品名与卡数 |
| 数据类型 / 量化 / prompts 最大长度 / 模型权重链接 | 源表没有，从 v0.30.0 基线复制 |
| MTP / 数据并行 / 负载均衡 / 服务化 / 长序列 | 源表特性列按硬件聚合：该模型出现的全部硬件都支持写“支持”，仅部分硬件支持写“仅<硬件>支持”（如 `仅Atlas 800I A2 推理服务器和Atlas 800I A3 超节点服务器支持`）；数据并行维度不一致或仅部分硬件支持时按硬件分行（如 `Atlas 800I A2 推理服务器：TP、DP`） |
| 产品系列 | 合并所有产品页签，按 A2、A3、950、300I Duo 顺序逗号分隔 |

池化模型（如 SigLIP2）整行字段以 v0.30.0 基线为准，量化按旧表填“不支持”。

## 维护

- **扩展回填范围**：可将完整 v0.30.0 工作簿按模型名称去重合并进 `assets/v0.30.0_baseline.xlsx`（当前已合并 26 个模型，含 v0.30.0 的 Qwen3-8B/14B）；脚本按“模型名称”自动匹配，同名多条会留空并告警。
- **基线匹配**：参数量后缀仅在参数唯一时可忽略，`GLM5.1-744B` 与 `GLM-5.1` 视为同一模型；同一基础型号在基线有多个参数版本，或参数量与源表不一致时，字段留空并告警。
- **颜色标记**：工作簿中新增模型与相对上一版本变化的单元格为黄色字体；告警只标红涉及列（多卡能力、量化），无法定位列的告警整行标红；传 `--previous <上一版 xlsx>` 可标出字段级变化。
- **权重链接**：优先取 v0.30.0 基线；基线没有或缺少 ModelScope 时从该模型教程的 Model Weight 章节提取匹配该模型的 ModelScope / Hugging Face / Modelers 链接，输出 `来源（版本）：URL`（平台单元格不带 Markdown 反引号；版本取自链接末段，如 w4a8），跳过 draft 权重；ModelScope 为必须项，Hugging Face 缺失允许忽略。
- **教程校验**：对基线命中的模型，量化比对教程 Model Weight 表格的量化格式，多卡能力比对教程提及的硬件范围；不一致时 `[WARN]` 并写入 Markdown“教程校验提示”，表格保留基线原文、不标色。
- **日落模型**：交叉校验 tutorial discontinued、`release_notes` 和 supported_models；部署段按模型指向 historical version documentation 时作为补充信号。supported_models=✅ 时仍写入并 `[WARN]` 提示不一致；泛指型号拆分出的日落规格仍排除。
- **新增厂商**：在 `scripts/gen_model_support_list.py` 的 `VENDOR_PREFIXES` 中补充前缀。
- **新增硬件页签**：补充 `PRODUCT_SERIES`、`PRODUCT_SERIES_NAME` 映射。
- **上游表结构变化**：脚本会直接失败并提示缺失的列，不要绕过校验。

## 注意

- 上传前确认 `releases/vX.Y.Z` 的 HEAD 未变化；若已变化，重跑脚本后再上传。
- 不要手工修改生成的 xlsx；需要调整时改源表或基线，再重新生成。
- 池化模型中只有 ✅ 的模型写入嵌入模型支持列表，字段沿用 v0.30.0；🔴 模型不写入。
