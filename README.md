# vllm-ascend-doc-tracker

跟踪 vLLM Ascend 文档相关 issue，并维护可复用的 agent skill。

## 目录结构

| 目录 | 用途 |
| --- | --- |
| `docs-issues/` | 文档 issue 统计脚本与生成物（CSV / XLSX / MD） |
| `skills/` | 可复用 skill，每个 skill 一个子目录 |
| `.github/workflows/` | 定时更新任务 |

## docs-issues

`docs-issues/vllm-ascend-docs-issues.ps1` 通过 GitHub REST API 统计 `vllm-project/vllm-ascend` 中带 `documentation` label 的 issue，生成：

- `vllm-ascend-docs-issues.csv`：增量数据源
- `vllm-ascend-docs-issues.xlsx`：Excel 查看，变更标红
- `vllm-ascend-docs-issues.md`：仓库内阅读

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

## skills

| Skill | 用途 |
| --- | --- |
| `vllm-ascend-model-support-list` | 从 `releases/vX.Y.Z` 分支的 `supported_models.md` 生成昇腾社区模型助手支持列表 |

每个 skill 目录包含 `SKILL.md`，脚本放 `scripts/`，模板或基线放 `assets/`。
