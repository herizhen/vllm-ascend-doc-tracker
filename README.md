# vllm-ascend-doc-tracker

跟踪 vLLM Ascend 文档相关 issue，并维护可复用的 agent skill。

## 仓库结构

```text
.
├── docs-issues/                         # 文档 issue 统计脚本与生成物
│   ├── vllm-ascend-docs-issues.ps1
│   ├── vllm-ascend-docs-issues.csv
│   ├── vllm-ascend-docs-issues.xlsx
│   └── vllm-ascend-docs-issues.md
├── skills/
│   └── vllm-ascend-model-support-list/  # 模型支持列表 skill
│       ├── SKILL.md
│       ├── README.md
│       ├── assets/v0.30.0_baseline.xlsx
│       └── scripts/gen_model_support_list.py
└── .github/workflows/
    └── docs-issues-weekly.yml
```

## docs-issues

统计 `vllm-project/vllm-ascend` 中带 `documentation` label 的 issue，生成：

| 文件 | 用途 |
| --- | --- |
| `vllm-ascend-docs-issues.csv` | 增量数据源 |
| `vllm-ascend-docs-issues.xlsx` | Excel 查看，变更标红 |
| `vllm-ascend-docs-issues.md` | 仓库内阅读 |

本地运行：

```powershell
$env:GITHUB_TOKEN = "<token>"
pwsh ./docs-issues/vllm-ascend-docs-issues.ps1
```

全量刷新：

```powershell
pwsh ./docs-issues/vllm-ascend-docs-issues.ps1 -RefreshAll
```

依赖 ImportExcel 模块：

```powershell
Install-Module ImportExcel -Scope CurrentUser
```

CI 配置在 `.github/workflows/docs-issues-weekly.yml`，每周一 09:00（北京时间）自动更新并提交，生成物统一放在 `docs-issues/`。

## vllm-ascend-model-support-list

用于在版本正式发布前，生成昇腾社区“模型查询助手”的 vLLM Ascend 模型支持列表。详细规则见 [skill README](skills/vllm-ascend-model-support-list/README.md)。

### 数据来源

- 唯一来源：`docs/source/user_guide/support_matrix/supported_models.md`。
- 版本：`releases/vX.Y.Z` 分支执行时刻的最新提交，不固定 tag，不等正式发布。
- 只收录 `Support = ✅` 的模型，🔵/🟡/🔴/❌ 全部排除。
- 字段优先取源表；源表缺失时用 `assets/v0.30.0_baseline.xlsx` 回填；仍缺失则留空，交人工 review。
- 不写入任何性能数据。

### 输出

固定 4 个 sheet、13 列：

| sheet | 内容 |
| --- | --- |
| 大语言模型列表 | Text-Only / Generative 的 ✅ 模型 |
| 嵌入模型支持列表 | Pooling 的 ✅ 模型（当前为 SigLIP2） |
| 多模态理解模型列表 | Multimodal Language Models 的 ✅ 模型 |
| 多模态生成模型列表 | 保留空表 |

表头：模型名称、系列、多卡能力、数据类型、量化、MTP、数据并行、负载均衡、服务化、长序列、prompts（提示词）最大长度、产品系列、模型权重链接。

### 日落判断

交叉校验三个来源：

1. 模型 tutorial 的 discontinued 说明。
2. `release_notes` 的 `Upcoming model deprecations`。
3. `supported_models` 的状态。

部署段是否按模型指向 historical version documentation，作为补充信号。

- 三者一致：认定日落有效，不写入。
- 口径不一致：以 `supported_models` 为准；是 ✅ 时仍写入，并打印 `[WARN]` 提示修改 tutorial / release_notes / 部署文档。
- 泛指型号拆分出的具体规格，tutorial 或 `release_notes` 标注日落时仍排除。

### 使用

```powershell
python ./skills/vllm-ascend-model-support-list/scripts/gen_model_support_list.py --version v0.34.0
```

可选参数：

```powershell
# 固定到某个 commit 复现
python ./skills/vllm-ascend-model-support-list/scripts/gen_model_support_list.py --version v0.34.0 --ref <commit>

# 指定输出目录
python ./skills/vllm-ascend-model-support-list/scripts/gen_model_support_list.py --version v0.34.0 --out <dir>
```

依赖：Python 3.10+、openpyxl。

默认输出：

```text
model-support-list/v0.34.0/
├── vllm_ascend_model_support_list_v0.34.0.xlsx
└── vllm_ascend_model_support_list_v0.34.0.md
```

## 维护约定

- 提交使用 `-s` 添加 signoff。
- 生成物不要手工修改，规则变化后重跑脚本。
- 上传前确认目标分支 HEAD 未变化；变化后重新生成。
- 更新 v0.30.0 基线时，直接替换 `skills/vllm-ascend-model-support-list/assets/v0.30.0_baseline.xlsx`。
