---
name: vllm-ascend-model-support-list
description: Build the Ascend model support list from the vLLM Ascend releases/vX.Y.Z branch supported_models, keeping only ✅ Supported rows. Use before or after release to prepare the 模型支持列表. Do not use for main branch or for editing the upstream doc.
---

# vLLM Ascend 模型支持列表（昇腾社区模型助手）

## 触发条件

在以下情况执行本流程：

- 目标版本的 `releases/vX.Y.Z` 分支已创建，需要在正式发布前准备好模型支持列表。
- 发布后分支有新提交，需要刷新列表。

以下情况不执行：修改上游 `supported_models.md`、评估模型性能、维护模型教程、整理 main 分支的模型状态。

## 硬性规则

1. **唯一来源**：目标版本分支 `releases/vX.Y.Z` 最新提交下的 `docs/source/user_guide/support_matrix/supported_models.md`（旧版本为 `docs/source/user_guide/supported_models.md`，脚本自动回退）。
2. **不依赖正式 tag**：不等 `vX.Y.Z` 正式发布，也不使用 tag 快照；默认以执行时刻的分支 HEAD 为准。
3. **禁止替代来源**：main 分支、readthedocs 渲染页、issue、上一版本列表、人工记忆均不得作为字段数据来源；模型 tutorial 仅用于识别泛指型号覆盖的具体规格、日落说明和部署段是否按模型指向 historical version documentation；`release_notes` 仅用于识别官方标注的日落模型；`supported_models` 的 ✅ 是最终收录依据。
4. **只收录 ✅**：仅保留 `Support` 列等于 ✅（Supported）的行。🔵 Experimental、🟡 Unverified、🔴 Unmaintained、❌ Unsupported 一律不收录，不降级、不推测、不合并。
5. **全量重生成**：每次以执行时刻的分支 HEAD 重新生成，禁止在上一版本列表上增删修补。上一版本有、本次不是 ✅ 的模型必须消失。
6. **不改写数据**：模型名照抄源表显示名（仅去掉 Markdown 链接和 `(Experimental)` 后缀），不中文化、不合并型号、不补充源中没有的模型；若源表条目为泛指型号且教程标题括号列出具体规格（如 Qwen3-Dense、Qwen3-VL、Qwen3.5-Dense），按教程列出的具体规格拆分为多行；落日判断以 `supported_models` 的 ✅ 为最终收录依据：直接 ✅ 模型若 tutorial、`release_notes` 或部署段标注日落，仍写入并打印 `[WARN]` 提示文档不一致；泛指型号拆分出的具体规格若 tutorial 或 `release_notes` 标注日落，则不写入；平台口径明确不写入的规格（`Qwen3-0.6B`、`Qwen3-1.7B`、`Qwen3-4B`）不写入。
7. **缺失字段回填**：源表没有的字段，从内置 v0.30.0 基线工作簿的同名模型行复制原文；基线也找不到（新增模型或名称无法唯一对应）时置空，不得用默认值、教程或其他页面补齐。唯一例外是"模型权重链接"：基线无匹配或基线链接缺少 ModelScope 时，从该模型教程的 Model Weight 章节提取链接（跳过 draft 权重）；ModelScope 为必须项，Hugging Face / Modelers 可选，教程没有 Hugging Face 链接时忽略。平台单元格不得出现 Markdown 反引号。空白不等于"不支持"。
8. **不写性能数据**：产物中不得出现吞吐、时延、加速比、精度数值或推荐配置。
9. **不修改上游**：不得编辑 vLLM Ascend 仓库中的 `supported_models.md`。
10. **失败即停**：任一校验不通过就中止，不产出"部分正确"的列表，不做手工绕过。
11. **颜色标记**：工作簿中新增模型（基线中无同名模型）以及相对上一版本有变化的单元格使用黄色字体；只有影响表格内容的告警才标红，且只标红涉及列（如基线无法唯一匹配时的基线来源列），日落口径不一致无法定位列时整行标红。教程校验差异不改变颜色，只在 Markdown“教程校验提示”中列出。
12. **教程校验**：多卡能力与量化两列必须与目标版本教程比对。量化以教程 Model Weight 表格的量化格式为准，多卡能力比对教程提及的硬件范围；不一致时打印 `[WARN]` 并写入 Markdown“教程校验提示”，表格仍保留基线原文，不标色、不改写。教程没有对应信息时保留基线，不得因此清空。

## 执行流程

### 第 1 步：确认分支

确认目标版本的 `releases/vX.Y.Z` 分支已创建（例如 `releases/v0.34.0`）。分支不存在时停止，不得改用 main 或 tag。

### 第 2 步：运行生成脚本

脚本是本流程唯一允许的生成方式，不要手工抄表。

```powershell
python .trae/skills/vllm-ascend-model-support-list/scripts/gen_model_support_list.py --version v0.34.0
```

若 `python` 不在 PATH，先定位解释器再执行：

```powershell
$py = (Get-Command python -ErrorAction SilentlyContinue).Source
if (-not $py) { $py = "C:\Users\$env:USERNAME\AppData\Local\Programs\Python\Python311\python.exe" }
& $py .trae/skills/vllm-ascend-model-support-list/scripts/gen_model_support_list.py --version v0.34.0
```

skill 安装在全局目录时改用 `~/.trae-cn/skills/vllm-ascend-model-support-list/scripts/gen_model_support_list.py`。在任意目录执行时使用脚本绝对路径。

| 参数 | 说明 |
| --- | --- |
| `--version` | 必填，目标发布版本，如 `v0.34.0`，默认取 `releases/v0.34.0` 分支 |
| `--ref` | 指定来源分支或 commit，默认 `releases/<version>`；仅在需要复现某次提交时使用 |
| `--out` | 输出目录，默认 `./model-support-list/<version>/` |
| `--source` | 本地 md 文件，仅用于离线校验，产物不得上传 |
| `--commit` | 手工指定 commit，仅用于离线校验 |
| `--baseline-workbook` | 历史版本表格，默认使用 skill 内置的 `assets/v0.30.0_baseline.xlsx`；可替换为完整 v0.30.0 工作簿 |
| `--previous` | 上一版本生成的 xlsx，用于标出相对上一版新增的模型与变化的单元格；不传时只标出基线里没有的新增模型 |

脚本会完成：解析分支 HEAD、按该 commit 固定下载源文件并复核 HEAD 未变化、下载 ✅ 模型对应教程并拆分泛指型号/排除已日落型号、下载 `release_notes` 并过滤官方日落清单、加载基线回填缺失字段（同名多条记录时留空并 `[WARN]`）、按硬件页签解析表格、过滤 ✅、校验产物无性能类词汇后生成 4-sheet 工作簿与 Markdown、执行强校验。GitHub API 触发限流时设置 `GITHUB_TOKEN` 后重试。

### 第 3 步：核对输出

读取脚本摘要，确认来源 ref、commit、各 sheet 条目数和 `[MISS]` 缺失字段数量与预期一致，并打开 Markdown 抽查至少 3 条 ✅ 模型能回到源文件对应行。

### 第 4 步：上传

上传 xlsx 工作簿到昇腾社区模型助手，产品系列按行内取值用于产品查询，版本号在平台侧选择 `vX.Y.Z`。发布前可先完成审核，正式发布时上传。不得改动工作表名称、顺序和表头。

## 产物

输出目录：`./model-support-list/<version>/`

| 文件 | 用途 | 要求 |
| --- | --- | --- |
| `vllm_ascend_model_support_list_<version>.xlsx` | 上传件 | 固定 4 个 sheet，每页 13 列固定顺序，不得增列、改列名 |
| `vllm_ascend_model_support_list_<version>.md` | 审核与展示件 | 头部记录目标版本、来源 ref、commit、sha256、生成时间 |

### 工作表结构

| 顺序 | sheet 名 | 内容 | 行数 |
| --- | --- | --- | --- |
| 1 | 大语言模型列表 | 源表 Text-Only Language Models / Generative Models 的 ✅ 模型 | 以脚本摘要为准 |
| 2 | 嵌入模型支持列表 | Pooling Models 的 ✅ 模型（SigLIP2），字段沿用 v0.30.0 | 1 |
| 3 | 多模态理解模型列表 | 源表 Multimodal Language Models 的 ✅ 模型 | 以脚本摘要为准 |
| 4 | 多模态生成模型列表 | 空表，仅保留 13 列表头 | 0 |

- 池化模型（Pooling Models）中 ✅ 的模型写入“嵌入模型支持列表”，整行字段以 v0.30.0 基线为准。
- 两个空表也必须存在：多模态生成模型列表保持空表；嵌入模型支持列表没有 ✅ 池化模型时保持空表。
- 13 列固定为：模型名称、系列、多卡能力、数据类型、量化、MTP、数据并行、负载均衡、服务化、长序列、prompts（提示词）最大长度、产品系列、模型权重链接。
- 字体颜色：新增模型（基线无同名模型）与相对上一版本变化的单元格为黄色；告警行整行为红色。Markdown 末尾的“标记说明”同步列出新增模型与告警模型。

## 字段映射口径

| 平台列 | 取值规则 |
| --- | --- |
| 模型名称 | 源表 Model 显示名；同一模型在不同产品页签合并为一行。泛指型号按教程标题括号列出的具体规格拆行：`Qwen3-Dense` → 仅保留 `Qwen3-8B`、`Qwen3-14B`（`Qwen3-32B` 自 v0.34.0 日落，`Qwen3-0.6B/1.7B/4B` 按平台口径不写入）；`Qwen3-VL` → `Qwen3-VL-8B/32B`；`Qwen3.5-Dense` → `Qwen3.5-2B/4B/9B` |
| 系列 | 具体型号系列：优先取 v0.30.0 基线同名行的系列；无匹配时按名称推导。Qwen 保留版本与子系列（如 `Qwen3.6`、`Qwen3.5`、`Qwen3-VL`、`Qwen3.8`、`Qwen3.5-Dense`），去掉参数量、日期及 Flash/Next/Pro/Preview 等尾缀；其他厂商取标识（`DeepSeek`、`GLM`、`MiniMax`、`kimi`、`Step` 等） |
| 多卡能力 | 源表无对应列，从 v0.30.0 基线同名行复制原文；无匹配或新增模型留空。基线命中时用教程全文的硬件提及校验：基线列出的产品教程完全未提及，或教程 Model Weight 章节出现基线未列的产品时打印 `[WARN]` 并写入 Markdown“教程校验提示”，表格保留基线原文 |
| 数据类型 | 源表无对应列，从 v0.30.0 基线同名行复制原文；无匹配留空 |
| 量化 | 源表无对应列，从 v0.30.0 基线同名行复制原文；基线命中时解析教程 Model Weight 表格的量化格式（W8A8、W4A8、W4A4、W8A8C8、MXFP8 等，`W8A8SC` 与“稀疏量化”等价），与基线不一致时打印 `[WARN]` 并写入 Markdown“教程校验提示”，表格保留基线原文 |
| MTP | 按硬件聚合该模型在源表出现的产品：全部硬件 ✅ 时写 `支持`；仅部分硬件 ✅ 时写 `仅<支持硬件>支持`（如 `仅Atlas 800I A2 推理服务器和Atlas 800I A3 超节点服务器支持`）；无硬件 ✅ 时按 🟡→未验证、🔵→实验性、❌→不支持降级；数字视为支持 |
| 数据并行 | 按硬件聚合并行维度：全部硬件维度一致时直接写维度（如 `TP、PP、EP、DP`，顺序固定 `TP、PP、EP、DP`）；维度不一致或仅部分硬件有时按硬件分行（如 `Atlas 800I A2 推理服务器：TP、DP`），仅列有并行维度的硬件；无硬件有并行维度时按未验证/不支持降级 |
| 负载均衡 | EPLB 状态，按硬件聚合规则同 MTP |
| 服务化 | 300I Duo 取 Prefill-decode Disaggregation；大表取 KVPP、Mooncake、Memcache、KV Cache Offloading，按硬件聚合规则同 MTP |
| 长序列 | CP（PCP/DCP）状态，按硬件聚合规则同 MTP |
| prompts（提示词）最大长度 | 源表无对应列，从 v0.30.0 基线同名行复制原文；无匹配留空 |
| 产品系列 | 合并该模型所有 ✅ 产品页签，按固定顺序去重后用逗号分隔：`Atlas A2系列产品,Atlas A3系列产品,Ascend 950PR&950DT系列产品,Atlas 300I Duo 推理卡` |
| 模型权重链接 | 优先从 v0.30.0 基线同名行复制原文（去掉 URL 反引号，格式如 `modelscope：https://...`）；基线无匹配或基线链接缺少 ModelScope 时，从该模型教程 Model Weight 章节提取匹配该模型的 ModelScope / Hugging Face / Modelers 链接，格式为 `来源（版本）：URL`（无 Markdown 反引号），版本从下载链接末段识别（如 `w4a8`、`w4a8-mxfp`），无版本时省略括号，跳过 draft 权重；ModelScope 为必须项，Hugging Face / Modelers 可选（教程没有 Hugging Face 链接时忽略）；仍缺少 ModelScope 时失败 |

说明：一行承载一个模型，产品系列是多值单元格，用于按产品查询时筛选。950/A2-A3 是特性矩阵大表，Atlas 300I Duo 是精简表，两者列不同，特性列按硬件维度聚合：该模型在源表出现的全部硬件都支持才写“支持”，仅部分硬件支持时写“仅<支持硬件>支持”；数据并行在维度不一致或仅部分硬件支持时按硬件分行。硬件名称固定为 `Atlas 800I A2 推理服务器`、`Atlas 800I A3 超节点服务器`、`Ascend 950DT 系列产品`、`Atlas 300I Duo 推理卡`。

基线匹配会忽略参数量后缀，但仅在参数唯一时才视为同一模型：同一基础型号在基线只有唯一参数版本时（如 `GLM5.1-744B` 与 `GLM-5.1`）可回填；基线存在多个参数版本，或源表与基线的首个参数量不一致时，相关字段留空并打印 `[WARN]`，不得凭猜测选择某一版本。

## 上传前校验清单

全部勾选后才允许上传：

- [ ] `releases/vX.Y.Z` 分支存在，且本次生成未使用 main、tag 或旧产物
- [ ] 脚本退出码为 0，无 `[ERROR]`
- [ ] 工作簿恰好 4 个 sheet，名称和顺序为 大语言模型列表、嵌入模型支持列表、多模态理解模型列表、多模态生成模型列表
- [ ] 每个 sheet 的表头与 13 列模板逐字一致，没有多列或少列
- [ ] 多模态生成模型列表为空表且未删除；嵌入模型支持列表已写入 Pooling ✅ 模型（如 SigLIP2）
- [ ] 大语言模型列表、多模态理解模型列表的条目数等于源文件中对应章节的 ✅ 行数，抽查 3 条与源文件一致
- [ ] 列表中 0 条 🔵 / 🟡 / 🔴 / ❌
- [ ] Markdown 头部的来源 ref 与版本匹配，commit 与生成时分支 HEAD 一致
- [ ] 生成之后分支 HEAD 未变化；若已变化，重跑脚本并重新审核
- [ ] 大语言模型列表、多模态理解模型列表每个模型一行，产品系列为逗号分隔的多值
- [ ] 泛指型号已按教程拆分为具体规格，教程标注自目标版本起日落的型号未出现（如 v0.34.0 的 `Qwen3-32B`），平台口径不写入的 `Qwen3-0.6B/1.7B/4B` 未出现
- [ ] `release_notes` 中 `Upcoming model deprecations` 列出的日落模型未出现
- [ ] 若 `supported_models` 为 ✅ 但 tutorial / `release_notes` / 部署段标注日落，已打印 `[WARN]` 并确认需要修改文档
- [ ] 已确认 `[MISS]` 列出的空白字段是源表确实没有，而不是解析遗漏
- [ ] 已核对黄色（新增/变化）与红色（告警）标记，红色行均已按告警原因人工确认
- [ ] 上一版本存在但本次已降级或删除的模型不再出现
- [ ] 产物中无任何性能数据、无推荐配置
- [ ] 未使用 `--source` 的产物

## 失败处理

| 现象 | 处理 |
| --- | --- |
| `releases/vX.Y.Z` 分支不存在 | 确认分支已创建，不得改用 main 或 tag |
| GitHub API 403 / 429 | 设置 `GITHUB_TOKEN`，或等限额重置后重跑 |
| 源文件路径变更 | 只更新脚本中的 `SOURCE_PATHS`，不改解析逻辑 |
| 表头缺 `Model` 或 `Support` 列 | 停止，人工确认新版格式后再适配 |
| 出现新增硬件页签 | 脚本按页签原名输出并告警，确认产品系列命名后补充 `PRODUCT_SERIES` 映射 |
| ✅ 行缺 tutorials 链接 | 停止，向上游仓库反馈补齐文档 |
| 教程下载失败 | 停止，确认教程路径或网络后重跑 |
| `release_notes` 下载失败 | 停止，确认 `docs/source/user_guide/release_notes.md` 路径；不得跳过日落过滤 |
| 教程标题括号列出多个规格 | 脚本按具体规格拆行并打印 `[EXPAND]`；教程日落说明中的型号自动排除并打印 `[SKIP]` |
| Support 取值无法识别 | 停止，确认是否新增状态后再适配 |
| 生成期间分支 HEAD 变化 | 脚本会失败退出，重新运行脚本并重新审核 |
| 基线同名模型参数版本不唯一，或与源表参数量不一致 | 脚本输出 `[WARN]` 并将相关字段留空，人工确认应使用哪条基线 |
| `--previous` 指定的表格不存在 | 确认上一版本产物路径后重跑；不得当作"无变化"跳过对比 |
| 模型权重链接缺少 ModelScope | 停止，先补充教程或基线的 ModelScope 链接；Hugging Face 缺失可忽略，Modelers 可选 |
| 量化与教程不一致 | 脚本打印 `[WARN]` 并写入 Markdown“教程校验提示”，表格保持基线原文不变；人工确认后更新基线或源表，再重跑 |
| 多卡能力与教程不一致 | 脚本打印 `[WARN]` 并写入 Markdown“教程校验提示”，表格保持基线原文；人工确认是教程未覆盖该产品，还是产品支持范围已变化 |
| 条目数为 0 或明显异常 | 停止，不得上传空列表或残缺列表 |
| 平台要求某列必填但源表为空 | 由人工 review 补齐后再上传；不得编造取值 |
| 池化模型缺少 v0.30.0 基线字段 | 停止，先补基线；不得用推测值填充 |

## 边界说明

- 默认来源是 release 分支最新提交，不是 tag。发布后若分支仍有新提交，需重新生成并重新上传。
- 日落口径不一致时，按 `supported_models` 的 ✅ 写入，并打印 `[WARN]`；不要手工删除该模型。
- 泛指型号拆分出的具体规格，tutorial 或 `release_notes` 标注日落时仍按日落排除。
- 池化模型中只有 ✅ 的模型写入嵌入模型支持列表，字段沿用 v0.30.0；🔴 的 Qwen3-Embedding/Reranker 不写入。
- 泛指型号按教程拆分后，具体规格优先从内置 v0.30.0 基线复制缺失字段；`Qwen3-0.6B/1.7B/4B` 按平台口径不写入，其余基线未覆盖的新增模型或基线中同名多条记录（跨 sheet 重名）保持空白并告警，待人工 review。模型权重链接例外：基线无匹配或缺少 ModelScope 时取教程 Model Weight 章节中匹配该模型的链接；ModelScope 为必须项，Hugging Face 缺失可忽略。
- 内置基线由 v0.30.0 实际上传表（15 个模型）、原基线独有模型以及 v0.30.0 的 Qwen3-8B/14B 合并去重而成，当前覆盖 26 个模型（13 列）；如需覆盖更多历史型号，可继续合并完整 v0.30.0 工作簿。
- 教程校验只覆盖“多卡能力”和“量化”，且只对基线命中的模型生效；新增模型的这两列仍留空。两列都只提示、不改写、不着色：量化按教程 Model Weight 表格出现的主量化格式比较，多卡能力按教程提及的硬件范围比较，差异写入 Markdown“教程校验提示”，由人工确认后更新基线。
- `structured_decisions_models.md` 等其他页面不属于本列表来源；社区若要求收录，先修改本 skill 的规则，再扩展脚本。
- 本 skill 只负责生成与校验，上传动作由执行人完成；上传后把目标版本、来源 ref、commit、条目数、上传时间登记到发布记录。
