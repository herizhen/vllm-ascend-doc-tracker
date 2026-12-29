# vllm-ascend-doc-tracker

跟踪 vLLM Ascend 文档相关 issue，并维护可复用的 agent skill。

## 目录结构

```text
.
├── automations/
│   └── docs-issues/                 # 文档 issue 统计
│       ├── README.md
│       ├── collect.ps1
│       └── reports/                 # CSV / XLSX / MD 生成物
├── skills/
│   └── vllm-ascend-model-support-list/
│       ├── SKILL.md
│       ├── README.md
│       ├── requirements.txt
│       ├── assets/
│       ├── scripts/
│       └── tests/
└── .github/workflows/
    ├── docs-issues-weekly.yml
    └── skill-check.yml
```

## 内容

### automations/docs-issues

统计 `vllm-project/vllm-ascend` 中带 `documentation` label 的 issue，每周自动更新并提交到 `reports/`。

使用方式、依赖和输出说明见 [automations/docs-issues/README.md](automations/docs-issues/README.md)。

### skills/vllm-ascend-model-support-list

在版本发布前，从 `releases/vX.Y.Z` 分支的 `supported_models.md` 生成昇腾社区“模型查询助手”的模型支持列表。

规则、4 个 sheet、13 列和日落判断见 [skills/vllm-ascend-model-support-list/README.md](skills/vllm-ascend-model-support-list/README.md)。

## 维护约定

- 提交使用 `-s` 添加 signoff。
- 生成物不要手工修改，规则变化后重跑脚本。
- `automations/docs-issues/reports/` 由 CI 维护；skill 产物默认不提交。
