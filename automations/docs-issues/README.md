# docs-issues

统计 `vllm-project/vllm-ascend` 中带 `documentation` label 的 issue，生成可跟踪的 CSV / XLSX / Markdown 表格。

## 输出

生成物统一放在 `reports/`：

| 文件 | 用途 |
| --- | --- |
| `reports/issues.csv` | 增量数据源 |
| `reports/issues.xlsx` | Excel 查看，变更标红 |
| `reports/issues.md` | 仓库内阅读 |

## 本地运行

```powershell
$env:GITHUB_TOKEN = "<token>"
pwsh ./automations/docs-issues/collect.ps1
```

全量刷新：

```powershell
pwsh ./automations/docs-issues/collect.ps1 -RefreshAll
```

默认输出到脚本同级的 `reports/`；需要改路径时使用 `-OutputDir`：

```powershell
pwsh ./automations/docs-issues/collect.ps1 -OutputDir <dir>
```

## 依赖

```powershell
Install-Module ImportExcel -Scope CurrentUser
```

公司代理且存在 TLS 中间人时，可加 `-SkipTlsCheck`。

## CI

`.github/workflows/docs-issues-weekly.yml` 每周一 09:00（北京时间）执行，提交 `reports/issues.csv`、`reports/issues.xlsx`、`reports/issues.md`。
