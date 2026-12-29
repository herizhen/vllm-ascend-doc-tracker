#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从 vLLM Ascend 目标版本分支的 supported_models.md 生成昇腾社区模型助手支持列表。

固化规则：
1. 唯一来源是 releases/vX.Y.Z 分支最新提交下的 supported_models.md。
2. 仅保留 Support 列等于 ✅ 的模型行，其余状态一律丢弃。
3. 表头、状态值、文档链接任一不符合预期即失败退出，不产出部分结果。
4. 源表没有的字段置空，不做推断、不引用其他文档。

用法：
    python gen_model_support_list.py --version v0.34.0
    python gen_model_support_list.py --version v0.34.0 --ref 6728db383b02c7dc4736b71df522aab8945c5b62
    python gen_model_support_list.py --version v0.34.0 --source ./supported_models.md
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import posixpath
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    print("[ERROR] 缺少 openpyxl，请执行 python -m pip install openpyxl 后重试", file=sys.stderr)
    raise SystemExit(2)

REPO = "vllm-project/vllm-ascend"
API = f"https://api.github.com/repos/{REPO}"
RAW = f"https://raw.githubusercontent.com/{REPO}"
SOURCE_PATHS = [
    "docs/source/user_guide/support_matrix/supported_models.md",
    "docs/source/user_guide/supported_models.md",
]
RELEASE_NOTES_PATH = "docs/source/user_guide/release_notes.md"

SUPPORTED = "✅"
LEGEND = {"✅", "🔵", "🟡", "🔴", "❌"}
EMPTY = ""

MODEL_TYPE_ORDER = ["文本生成模型", "多模态模型", "池化模型"]

PRODUCT_SERIES = {
    "950pr&950dt products": "Ascend 950PR&950DT",
    "a2/a3": "Atlas A2/A3",
    "atlas 300i duo": "Atlas 300I Duo",
}
PRODUCT_ORDER = ["Ascend 950PR&950DT", "Atlas A2/A3", "Atlas 300I Duo"]

TEMPLATE_FIELDS = [
    "模型名称",
    "系列",
    "多卡能力",
    "数据类型",
    "量化",
    "MTP",
    "数据并行",
    "负载均衡",
    "服务化",
    "长序列",
    "prompts（提示词）最大长度",
    "产品系列",
    "模型权重链接",
]

SHEET_LLM = "大语言模型列表"
SHEET_EMBEDDING = "嵌入模型支持列表"
SHEET_MULTIMODAL_UNDERSTANDING = "多模态理解模型列表"
SHEET_MULTIMODAL_GENERATION = "多模态生成模型列表"
SHEET_ORDER = [SHEET_LLM, SHEET_EMBEDDING, SHEET_MULTIMODAL_UNDERSTANDING, SHEET_MULTIMODAL_GENERATION]
SHEET_BY_TYPE = {
    "文本生成模型": SHEET_LLM,
    "池化模型": SHEET_EMBEDDING,
    "多模态模型": SHEET_MULTIMODAL_UNDERSTANDING,
}
COLUMN_WIDTHS = [30, 22, 18, 12, 20, 10, 12, 12, 12, 12, 26, 24, 34]

FORBIDDEN_WORDS = ["吞吐", "时延", "加速比", "tokens/s", "throughput", "latency"]

VENDOR_PREFIXES = sorted(
    [
        "DeepSeek",
        "Qwen",
        "GLM",
        "Kimi",
        "MiniMax",
        "Gemma",
        "SigLIP",
        "Llama",
        "Mistral",
        "InternLM",
        "Baichuan",
        "ERNIE",
        "Hunyuan",
        "Granite",
        "Step",
        "Phi",
        "Hy",
    ],
    key=len,
    reverse=True,
)

_WARNED_TABS: set[str] = set()


def fail(message: str) -> "NoReturn":  # noqa: F821
    print(f"[ERROR] {message}", file=sys.stderr)
    sys.exit(2)


def warn(message: str) -> None:
    print(f"[WARN] {message}", file=sys.stderr)


def http_get(url: str) -> bytes:
    request = urllib.request.Request(
        url,
        headers={
            "User-Agent": "vllm-ascend-model-support-list/1.0",
            "Accept": "application/vnd.github+json",
        },
    )
    token = os.environ.get("GITHUB_TOKEN")
    if token:
        request.add_header("Authorization", f"Bearer {token}")
    try:
        with urllib.request.urlopen(request, timeout=60) as response:
            return response.read()
    except urllib.error.HTTPError:
        raise
    except (urllib.error.URLError, TimeoutError) as exc:
        reason = getattr(exc, "reason", exc)
        fail(f"网络请求失败：{url}（{reason}）。请检查代理或设置 GITHUB_TOKEN 后重试")


def describe_http_error(exc: urllib.error.HTTPError) -> str:
    if exc.code in (403, 429):
        reset = exc.headers.get("X-RateLimit-Reset") if exc.headers else None
        hint = ""
        if reset and reset.isdigit():
            moment = datetime.fromtimestamp(int(reset), timezone(timedelta(hours=8))).strftime("%H:%M:%S")
            hint = f"，限额将于 {moment} (UTC+8) 重置"
        return f"HTTP {exc.code}，可能触发 GitHub API 限流{hint}，请设置 GITHUB_TOKEN 后重试"
    return f"HTTP {exc.code}"


def normalize_version(version: str) -> str:
    target = version if version.startswith("v") else f"v{version}"
    if not re.fullmatch(r"v\d+\.\d+\.\d+", target):
        fail(f"版本号格式不合法：{version}，应形如 v0.34.0")
    return target


def resolve_source_ref(version: str, ref_override: str | None) -> tuple[str, str, str]:
    """返回 (目标版本, 来源 ref, ref 最新提交)。默认使用 releases/<version> 分支。"""
    target = normalize_version(version)
    ref = ref_override or f"releases/{target}"
    if re.fullmatch(r"[0-9a-f]{40}", ref):
        return target, ref, ref
    quoted = urllib.parse.quote(ref, safe="/")
    try:
        data = json.loads(http_get(f"{API}/commits/{quoted}"))
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            if ref_override:
                fail(f"指定的 ref 不存在：{ref}")
            fail(f"未找到目标版本分支 releases/{target}，请确认分支已创建；不得改用 main 或其他分支")
        fail(f"查询 ref {ref} 失败：{describe_http_error(exc)}")
    return target, ref, data["sha"]


def download_source(ref: str) -> tuple[str, str]:
    quoted = urllib.parse.quote(ref, safe="/")
    for path in SOURCE_PATHS:
        url = f"{RAW}/{quoted}/{path}"
        try:
            return path, http_get(url).decode("utf-8")
        except urllib.error.HTTPError as exc:
            if exc.code == 404:
                continue
            fail(f"下载 {url} 失败：{describe_http_error(exc)}")
    fail(f"ref {ref} 下未找到 supported_models.md（已尝试 {SOURCE_PATHS}）")
    raise AssertionError("unreachable")


def split_row(line: str) -> list[str]:
    text = line.strip()
    if text.startswith("|"):
        text = text[1:]
    if text.endswith("|"):
        text = text[:-1]
    return [cell.strip() for cell in text.split("|")]


def normalize_label(cell: str) -> str:
    text = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", cell)
    text = text.replace("`", "").replace("*", "")
    return re.sub(r"\s+", " ", text).strip().lower()


def strip_display(cell: str) -> str:
    text = cell.strip()
    match = re.fullmatch(r"\[([^\]]+)\]\([^)]*\)", text)
    if match:
        text = match.group(1)
    return text.replace("`", "").strip()


def is_separator(cells: list[str]) -> bool:
    filled = [cell for cell in cells if cell]
    return bool(filled) and all(re.fullmatch(r":?-{3,}:?", cell) for cell in filled)


def first_index(labels: list[str], names: set[str]) -> int | None:
    for index, label in enumerate(labels):
        if label in names:
            return index
    return None


def cell_at(cells: list[str], index: int | None) -> str:
    if index is None or index >= len(cells):
        return ""
    return cells[index]


def find_tutorial_link(cells: list[str]) -> str:
    for cell in cells:
        for _, link in re.findall(r"\[([^\]]*)\]\(([^)]+)\)", cell):
            if "tutorials/" in link:
                return link
    return ""


def model_type_of(section: str, subsection: str | None) -> str:
    if section == "Text-Only Language Models":
        sub = (subsection or "").lower()
        if "pooling" in sub:
            return "池化模型"
        if "generative" in sub:
            return "文本生成模型"
        fail(f"Text-Only Language Models 下出现未识别子章节：{subsection}")
    if section == "Multimodal Language Models":
        return "多模态模型"
    fail(f"章节 {section} 不在收录范围内（仅收录文本、多模态、池化三类）")


def product_series_of(tab: str) -> str:
    key = re.sub(r"\s+", " ", tab).strip().lower()
    if key in PRODUCT_SERIES:
        return PRODUCT_SERIES[key]
    if tab not in _WARNED_TABS:
        _WARNED_TABS.add(tab)
        warn(f"未映射的硬件页签 {tab}，按页签原名输出，请确认产品系列命名")
    return tab


def absolutize(link: str, source_path: str, ref: str) -> str:
    if link.startswith("http://") or link.startswith("https://"):
        return link
    target = posixpath.normpath(posixpath.join(posixpath.dirname(source_path), link))
    return f"https://github.com/{REPO}/blob/{ref}/{target}"


def version_at_least(version: str, since: str) -> bool:
    def parse(value: str) -> tuple[int, ...]:
        return tuple(int(part) for part in re.findall(r"\d+", value)[:3])
    return parse(version) >= parse(since)


def parse_tutorial_models(title: str) -> list[str]:
    """从教程标题括号中的规格列表解析具体型号，如 Qwen3-Dense (Qwen3-0.6B/1.7B/4B/8B/14B/32B)。"""
    match = re.search(r"[（(]([^()（）]+/[^()（）]+)[)）]", title)
    if not match:
        return []
    items = [item.strip() for item in match.group(1).split("/") if item.strip()]
    if len(items) < 2:
        return []
    param = re.match(r"^(.*?)([Aa]?\d+(?:\.\d+)?[BbMm])$", items[0])
    prefix = param.group(1) if param else ""
    models = [items[0]]
    for item in items[1:]:
        if re.fullmatch(r"[Aa]?\d+(?:\.\d+)?[BbMm]", item):
            if not prefix:
                return []
            models.append(prefix + item)
        else:
            models.append(item)
    return models


WEIGHT_SOURCE_PATTERNS = (
    (re.compile(r"^model\s*scope$", re.IGNORECASE), "modelscope"),
    (re.compile(r"^hugging\s*face$", re.IGNORECASE), "huggingface"),
    (re.compile(r"^modelers?$", re.IGNORECASE), "modelers"),
)


def weight_section(text: str) -> str:
    """截取教程中的 Model Weight(s) 章节，用于提取权重链接。"""
    lines = text.splitlines()
    start = None
    level = 0
    for index, line in enumerate(lines):
        if not line.startswith("#"):
            continue
        if "model weight" in line.lstrip("#").strip().lower():
            start = index + 1
            level = len(line) - len(line.lstrip("#"))
            break
    if start is None:
        return ""
    end = len(lines)
    for index in range(start, len(lines)):
        line = lines[index]
        if not line.startswith("#"):
            continue
        if len(line) - len(line.lstrip("#")) <= level:
            end = index
            break
    return "\n".join(lines[start:end])


QUANT_W_PATTERN = re.compile(r"W(\d+)A(\d+)(SC|C8)?(?![0-9A-Za-z])", re.IGNORECASE)
QUANT_MXFP_PATTERN = re.compile(r"MXFP(\d+)(?![0-9A-Za-z])", re.IGNORECASE)
QUANT_ORDER = ["W8A8", "W4A8", "W4A4", "W8A8C8", "MXFP8", "MXFP4", "稀疏量化"]

HARDWARE_MARKERS = (
    (re.compile(r"800I\s*A2|Atlas\s*A2\b|\bA2\s+(?:inference|series)", re.IGNORECASE), "A2"),
    (re.compile(r"800I\s*A3|Atlas\s*A3\b|\bA3\s+(?:inference|series)", re.IGNORECASE), "A3"),
    (re.compile(r"950DT", re.IGNORECASE), "950DT"),
    (re.compile(r"300I\s*Duo", re.IGNORECASE), "300I Duo"),
)


def quant_formats(text: str) -> set[str]:
    """提取量化格式标识，W8A8SC 与“稀疏量化”视为同一种。"""
    formats: set[str] = set()
    for match in QUANT_W_PATTERN.finditer(text):
        tail = (match.group(3) or "").upper()
        if tail == "SC":
            formats.add("稀疏量化")
        else:
            formats.add(f"W{match.group(1)}A{match.group(2)}{tail}")
    for match in QUANT_MXFP_PATTERN.finditer(text):
        formats.add(f"MXFP{match.group(1)}")
    if "稀疏量化" in text:
        formats.add("稀疏量化")
    return formats


def format_quant(formats: set[str]) -> str:
    ordered = [item for item in QUANT_ORDER if item in formats]
    ordered += sorted(formats - set(QUANT_ORDER))
    return "\n".join(f"{item}：支持" if item == "稀疏量化" else f"{item}量化：支持" for item in ordered)


def hardware_set(text: str) -> set[str]:
    return {name for pattern, name in HARDWARE_MARKERS if pattern.search(text)}


def extract_tutorial_quantization(text: str, models: list[str]) -> dict[str, set[str]]:
    """从 Model Weight 表格行提取量化格式，按行内出现的具体型号归属。"""
    result: dict[str, set[str]] = {}
    rows = [line for line in weight_section(text).splitlines() if line.strip().startswith("|")]
    for line in rows:
        if "draft" in line.lower():
            continue
        formats = quant_formats(line)
        if not formats:
            continue
        owner = ""
        best = -1
        for model in models:
            if len(model) > best and model.lower() in line.lower():
                owner, best = model, len(model)
        result.setdefault(owner, set()).update(formats)
    return result


def weight_version_from_url(url: str) -> str:
    """从下载链接末段识别权重版本后缀，如 w4a8、w8a8-mtp、w4a8c8-mxfp4。"""
    tail = url.rstrip("/").rsplit("/", 1)[-1]
    match = re.search(r"(w\d+a\d+(?:sc|c8)?(?:-[a-z0-9]+)*)$", tail, re.IGNORECASE)
    return match.group(1).lower() if match else ""


def extract_weight_links(text: str, models: list[str]) -> dict[str, list[str]]:
    """从 Model Weight 章节提取权重链接，按行内出现的具体型号归属，跳过草稿（draft）权重。"""
    links: dict[str, list[str]] = {}
    for line in weight_section(text).splitlines():
        if "draft" in line.lower():
            continue
        items: list[str] = []
        for label, url in re.findall(r"\[([^\]]+)\]\(([^)\s]+)\)", line):
            if not url.lower().startswith("http"):
                continue
            source = next(
                (name for pattern, name in WEIGHT_SOURCE_PATTERNS if pattern.match(label.strip())),
                None,
            )
            if not source:
                continue
            version = weight_version_from_url(url)
            label_text = f"{source}（{version}）" if version else source
            item = f"{label_text}：{url}"
            if item not in items:
                items.append(item)
        if not items:
            continue
        owner = ""
        best = -1
        for model in models:
            if len(model) > best and model.lower() in line.lower():
                owner, best = model, len(model)
        bucket = links.setdefault(owner, [])
        for item in items:
            if item not in bucket:
                bucket.append(item)
    return links


def parse_discontinued(text: str) -> dict[str, str]:
    """解析教程中的日落说明：`<Model> model has been discontinued since vLLM Ascend vX.Y.Z`。"""
    result: dict[str, str] = {}
    pattern = re.compile(
        r"([A-Za-z0-9][A-Za-z0-9.\-]*)\s+model(?:s)?\s+(?:has|have)\s+been\s+discontinued\s+since\s+vLLM[\s\-]?Ascend\s+`?(v\d+\.\d+\.\d+)`?",
        re.IGNORECASE,
    )
    for match in pattern.finditer(text):
        result[match.group(1)] = match.group(2)
    return result


def parse_deployment_sunset(text: str) -> set[str]:
    """解析日落说明中指向 historical version documentation 的模型，按模型而非整篇教程判定。"""
    result: set[str] = set()
    for paragraph in re.split(r"\n\s*\n", text):
        if "historical version document" not in paragraph.lower():
            continue
        for match in re.finditer(
            r"`?([A-Za-z0-9][A-Za-z0-9.\-]*)`?\s*(?:model(?:s)?)?\s+(?:has|have)\s+been\s+discontinued",
            paragraph,
            re.IGNORECASE,
        ):
            result.add(match.group(1))
    return result


def load_release_notes(ref: str) -> str:
    """下载目标版本的 release_notes，用于识别官方标注的日落模型。"""
    quoted = urllib.parse.quote(ref, safe="/")
    url = f"{RAW}/{quoted}/{RELEASE_NOTES_PATH}"
    try:
        return http_get(url).decode("utf-8")
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            warn(f"未找到 {RELEASE_NOTES_PATH}，跳过发布说明日落检查")
            return ""
        fail(f"下载 {url} 失败：{describe_http_error(exc)}")
    return ""


def parse_release_deprecations(text: str, version: str) -> list[str]:
    """解析 release_notes 中目标版本的 `Upcoming model deprecations` 列表。"""
    target = version if version.startswith("v") else f"v{version}"
    lines = text.splitlines()
    start = None
    for index, line in enumerate(lines):
        if line.startswith("## ") and target in line:
            start = index
            break
    if start is None:
        return []

    end = len(lines)
    for index in range(start + 1, len(lines)):
        if lines[index].startswith("## "):
            end = index
            break

    section = lines[start:end]
    for index, line in enumerate(section):
        if "upcoming model deprecations" not in line.lower():
            continue
        base_indent = len(line) - len(line.lstrip())
        models: list[str] = []
        for follow in section[index + 1:]:
            if not follow.strip():
                continue
            indent = len(follow) - len(follow.lstrip())
            if indent <= base_indent:
                break
            match = re.match(r"^\s*-\s+([A-Za-z0-9][A-Za-z0-9._/\-]*)\s*$", follow)
            if not match:
                break
            models.append(match.group(1))
        return models
    return []


def filter_release_sunset(records: list[dict], names: list[str]) -> tuple[list[dict], list[str]]:
    sunrise = {name_keys(name)[0] for name in names}
    kept: list[dict] = []
    removed: list[str] = []
    for record in records:
        if name_keys(record["name"])[0] in sunrise:
            if record.get("expanded"):
                removed.append(record["name"])
                continue
            record["notes_sunset"] = True
        kept.append(record)
    return kept, sorted(set(removed))


def load_tutorials(links: list[str], source_path: str, ref: str) -> dict[str, dict[str, object]]:
    """下载 ✅ 模型对应的教程文档，提取标题中的具体规格列表与日落说明。"""
    cache: dict[str, dict[str, object]] = {}
    for link in sorted(set(links)):
        path = posixpath.normpath(posixpath.join(posixpath.dirname(source_path), link))
        try:
            text = http_get(f"{RAW}/{ref}/{path}").decode("utf-8")
        except urllib.error.HTTPError as exc:
            fail(f"下载模型教程 {path} 失败：{describe_http_error(exc)}")
        title = next((line[2:].strip() for line in text.splitlines() if line.startswith("# ")), "")
        models = parse_tutorial_models(title)
        cache[link] = {
            "path": path,
            "title": title,
            "models": models,
            "discontinued": parse_discontinued(text),
            "deployment_sunset_models": parse_deployment_sunset(text),
            "weight_links": extract_weight_links(text, models),
            "quantization": extract_tutorial_quantization(text, models),
            "hardware": hardware_set(text),
            "weight_hardware": hardware_set(weight_section(text)),
        }
    return cache


# 平台口径明确不写入的具体规格（教程拆分后也排除）
EXCLUDED_MODELS = {
    "Qwen3-0.6B",
    "Qwen3-1.7B",
    "Qwen3-4B",
}


def expand_by_tutorial(
    records: list[dict],
    tutorials: dict[str, dict[str, object]],
    version: str,
) -> tuple[list[dict], dict[str, list[str]], list[str], list[str]]:
    """按教程标题拆分泛指型号，按教程日落说明与平台排除口径过滤型号。"""
    output: list[dict] = []
    expanded: dict[str, list[str]] = {}
    removed: set[str] = set()
    excluded: set[str] = set()
    for record in records:
        meta = tutorials.get(record.get("doc", ""), {})
        concrete = list(meta.get("models") or [])
        discontinued: dict[str, str] = dict(meta.get("discontinued") or {})
        prefix = ""
        if concrete:
            param = re.match(r"^(.*?)([Aa]?\d+(?:\.\d+)?[BbMm])$", concrete[0])
            prefix = param.group(1).rstrip("-") if param else ""
        if concrete and prefix and record["name"].startswith(prefix) and record["name"] not in concrete:
            kept: list[str] = []
            for model in concrete:
                if model in EXCLUDED_MODELS:
                    excluded.add(model)
                    continue
                since = discontinued.get(model)
                if since and version_at_least(version, since):
                    removed.add(model)
                    continue
                kept.append(model)
            if not kept:
                continue
            expanded[record["name"]] = kept
            for model in kept:
                item = dict(record)
                item["name"] = model
                item["expanded"] = True
                output.append(item)
        else:
            if record["name"] in EXCLUDED_MODELS:
                excluded.add(record["name"])
                continue
            item = dict(record)
            item["expanded"] = False
            since = discontinued.get(record["name"])
            if since and version_at_least(version, since):
                item["tutorial_sunset"] = True
            if record["name"] in meta.get("deployment_sunset_models", set()):
                item["deploy_sunset"] = True
            output.append(item)
    return output, expanded, sorted(removed), sorted(excluded)


def build_columns(header: list[str], second: list[str] | None) -> dict[str, int]:
    """把两行表头合并成 列名 -> 下标。第二行用 ^^ 表示继承上一行。"""
    labels: list[str] = []
    group = ""
    total = max(len(header), len(second or []))
    for index in range(total):
        first = normalize_label(header[index]) if index < len(header) else ""
        if first and first != "^^":
            group = first
        sub = normalize_label(second[index]) if second and index < len(second) else ""
        if sub == "^^":
            sub = ""
        labels.append(f"{group}/{sub}" if sub and sub != group else group)

    columns: dict[str, int] = {}
    for index, label in enumerate(labels):
        if label and label not in columns:
            columns[label] = index
    return columns


def extract_features(cells: list[str], columns: dict[str, int]) -> dict[str, object]:
    def value(label: str) -> str:
        index = columns.get(label)
        if index is None or index >= len(cells):
            return ""
        return cells[index].replace("\ufe0f", "").strip()

    return {
        "tp": value("tp"),
        "pp": value("pp"),
        "ep": value("ep"),
        "dp": value("dp"),
        "eplb": value("eplb"),
        "mtp": value("speculative decoding/mtp"),
        "kvpp": value("kvpp(only p node)"),
        "cp_pcp": value("cp/pcp"),
        "cp_dcp": value("cp/dcp"),
        "mooncake": [value(f"mooncake backend pool/{sub}") for sub in ("layerwise", "non-layerwise", "ssd")],
        "memcache": [value(f"memcache backend pool/{sub}") for sub in ("layerwise", "non-layerwise", "ssd")],
        "offload": [value(f"kv cache offloading/{sub}") for sub in ("layerwise", "non-layerwise", "ssd")],
        "tp_simple": value("tensor parallel"),
        "pp_simple": value("pipeline parallel"),
        "pd": value("prefill-decode disaggregation"),
    }

def parse_table(lines: list[str], start: int, context: dict) -> tuple[list[dict], int]:
    header = split_row(lines[start])
    checkpoint = start + 1
    second_header: list[str] | None = None
    if checkpoint < len(lines) and lines[checkpoint].strip().startswith("|"):
        candidate = split_row(lines[checkpoint])
        if any(cell == "^^" for cell in candidate):
            second_header = candidate
            checkpoint += 1

    columns = build_columns(header, second_header)
    index_model = columns.get("model")
    index_support = columns.get("support")
    index_hardware = columns.get("hardware", columns.get("supported hardware"))
    index_doc = columns.get("doc")

    if index_model is None or index_support is None:
        fail(f"第 {start + 1} 行表头缺少 Model 或 Support 列：{lines[start].strip()[:120]}")

    rows: list[dict] = []
    cursor = checkpoint
    while cursor < len(lines) and lines[cursor].strip().startswith("|"):
        cells = split_row(lines[cursor])
        if is_separator(cells) or all(cell in ("", "^^") for cell in cells):
            cursor += 1
            continue
        if cell_at(cells, index_model).strip() == "^^":
            cursor += 1
            continue

        support = cell_at(cells, index_support).replace("\ufe0f", "").strip()
        if support not in LEGEND:
            fail(f"第 {cursor + 1} 行 Support 取值无法识别：{support!r}")

        if support == SUPPORTED:
            name = strip_display(cell_at(cells, index_model))
            name = re.sub(r"\s*[（(]\s*(Experimental|实验性)\s*[)）]\s*$", "", name, flags=re.IGNORECASE)
            if not name:
                fail(f"第 {cursor + 1} 行 ✅ 模型名称为空")

            link = find_tutorial_link([cell_at(cells, index_doc)]) if index_doc is not None else ""
            if not link:
                link = find_tutorial_link(cells)
            if not link:
                fail(f"第 {cursor + 1} 行 ✅ 模型 {name} 缺少 tutorials 文档链接")

            rows.append(
                {
                    "name": name,
                    "type": context["type"],
                    "product": product_series_of(context["tab"]),
                    "hardware": strip_display(cell_at(cells, index_hardware)) or context["tab"],
                    "doc": link,
                    "features": extract_features(cells, columns),
                    "line": cursor + 1,
                }
            )
        cursor += 1
    return rows, cursor


def parse(text: str) -> list[dict]:
    if "|✅|Supported|" not in text.replace(" ", ""):
        fail("源文件图例中未找到 ✅ Supported 定义，格式可能已变更")

    lines = text.splitlines()
    records: list[dict] = []
    section: str | None = None
    subsection: str | None = None
    tab: str | None = None

    cursor = 0
    while cursor < len(lines):
        stripped = lines[cursor].strip()

        if stripped.startswith("### "):
            subsection = stripped[4:].strip()
            cursor += 1
            continue
        if stripped.startswith("## "):
            section = stripped[3:].strip()
            subsection = None
            tab = None
            cursor += 1
            continue
        if stripped.startswith('=== "'):
            tab = stripped[4:].strip().strip('"')
            cursor += 1
            continue
        if stripped.startswith("|"):
            labels = [normalize_label(cell) for cell in split_row(stripped)]
            if "model" in labels and "support" in labels:
                if section is None or tab is None:
                    fail(f"第 {cursor + 1} 行的表格没有归属章节或硬件页签")
                context = {"type": model_type_of(section, subsection), "tab": tab}
                rows, cursor = parse_table(lines, cursor, context)
                records.extend(rows)
                continue
        cursor += 1
    return records


def derive_series(name: str) -> str:
    """取具体型号系列：Qwen 保留版本与子系列（如 Qwen3.6、Qwen3-VL、Qwen3.5-Dense），其他厂商取厂商标识（如 DeepSeek、GLM、MiniMax、kimi）。"""
    families: list[str] = []
    for part in re.split(r"\s+/\s+", name):
        text = part.strip()
        lowered = text.lower()
        vendor = next((prefix for prefix in VENDOR_PREFIXES if lowered.startswith(prefix.lower())), "")
        if not vendor:
            match = re.match(r"[A-Za-z]+", text)
            vendor = match.group(0) if match else text.split("-")[0]
        if vendor.lower() == "kimi":
            vendor = "kimi"
        if vendor.lower() == "qwen":
            tokens = text.split("-")
            while len(tokens) > 1 and (
                PARAM_TOKEN.fullmatch(tokens[-1])
                or re.fullmatch(r"\d{4}", tokens[-1])
                or tokens[-1].lower() in {"flash", "next", "pro", "preview", "instruct", "thinking", "base"}
            ):
                tokens.pop()
            series = "-".join(tokens)
        else:
            series = vendor
        if series and series not in families:
            families.append(series)
    return " / ".join(families)


PRODUCT_CODE_ORDER = ["A2", "A3", "950", "300I"]
PRODUCT_SERIES_NAME = {
    "A2": "Atlas A2系列产品",
    "A3": "Atlas A3系列产品",
    "950": "Ascend 950PR&950DT系列产品",
    "300I": "Atlas 300I Duo 推理卡",
}
HARDWARE_NAME = {
    "A2": "Atlas 800I A2 推理服务器",
    "A3": "Atlas 800I A3 超节点服务器",
    "950": "Ascend 950DT 系列产品",
    "300I": "Atlas 300I Duo 推理卡",
}
PARAM_TOKEN = re.compile(r"^[Aa]?\d+(?:\.\d+)?[BbMm]$")
PARALLEL_DIMS = [
    ("TP", "tp", "tp_simple"),
    ("PP", "pp", "pp_simple"),
    ("EP", "ep", None),
    ("DP", "dp", None),
]


def normalize_status(value: str) -> str:
    text = str(value).strip()
    return "✅" if re.fullmatch(r"\d+", text) else text


def aggregate_status(values: list[str]) -> str:
    normalized = [normalize_status(value) for value in values if str(value).strip()]
    if not normalized:
        return EMPTY
    if "✅" in normalized:
        return "支持"
    if "🟡" in normalized:
        return "未验证"
    if "🔵" in normalized:
        return "实验性"
    if "❌" in normalized:
        return "不支持"
    return EMPTY


def service_status(features: dict[str, object]) -> str:
    pd = normalize_status(str(features.get("pd", "")))
    if pd:
        return pd if pd in LEGEND else ""
    candidates = [str(features.get("kvpp", ""))]
    for key in ("mooncake", "memcache", "offload"):
        candidates.extend(str(item) for item in features.get(key, []))
    values = [normalize_status(item) for item in candidates if str(item).strip()]
    values = [value for value in values if value in LEGEND]
    for status in ("✅", "🟡", "🔵", "❌"):
        if status in values:
            return status
    return ""


def long_seq_status(features: dict[str, object]) -> str:
    values = [str(features.get("cp_pcp", "")), str(features.get("cp_dcp", ""))]
    for status in ("✅", "🟡", "🔵", "❌"):
        if status in values:
            return status
    return ""


def product_codes(record: dict) -> list[str]:
    product = record["product"]
    hardware = record["hardware"]
    if product == "Ascend 950PR&950DT":
        return ["950"]
    if product == "Atlas 300I Duo":
        return ["300I"]
    if product == "Atlas A2/A3":
        if "A2" in hardware and "A3" in hardware:
            return ["A2", "A3"]
        if "A3" in hardware:
            return ["A3"]
        if "A2" in hardware:
            return ["A2"]
        return ["A2", "A3"]
    return [product]


def product_names(record: dict) -> list[str]:
    return [PRODUCT_SERIES_NAME.get(code, code) for code in product_codes(record)]


def name_keys(name: str) -> list[str]:
    base = re.sub(r"[^a-z0-9]", "", name.lower())
    keys = [base]
    trimmed = re.sub(r"\d{4}$", "", base)
    if trimmed and trimmed != base:
        keys.append(trimmed)
    return keys


def candidate_keys(name: str) -> list[str]:
    tokens = name.strip().split("-")
    candidates = ["-".join(tokens)]
    while len(tokens) > 1 and (PARAM_TOKEN.fullmatch(tokens[-1]) or re.fullmatch(r"\d{4}", tokens[-1])):
        tokens.pop()
        candidates.append("-".join(tokens))
    return [re.sub(r"[^a-z0-9]", "", candidate.lower()) for candidate in candidates]


def suffix_tokens(name: str) -> tuple[str, ...]:
    """提取模型名尾部的参数量/日期 token，如 744B、30B、A3B、1017。"""
    tokens = name.strip().split("-")
    suffixes: list[str] = []
    while len(tokens) > 1 and (PARAM_TOKEN.fullmatch(tokens[-1]) or re.fullmatch(r"\d{4}", tokens[-1])):
        suffixes.insert(0, re.sub(r"[^a-z0-9]", "", tokens.pop().lower()))
    return tuple(suffixes)


def params_match(query: str, candidate: str) -> bool:
    """一方未标注参数量，或首个参数量一致时，才允许视为同一模型。"""
    left = suffix_tokens(query)
    right = suffix_tokens(candidate)
    if not left or not right:
        return True
    return left[0] == right[0]


def load_baseline_workbook(path: Path) -> tuple[dict[str, list[dict[str, str]]], dict[str, set[str]]]:
    """读取历史版本工作簿，返回按模型名分组的行以及参数后缀别名索引。"""
    workbook = load_workbook(path, data_only=True)
    rows: dict[str, list[dict[str, str]]] = {}
    aliases: dict[str, set[str]] = {}
    for worksheet in workbook.worksheets:
        data = list(worksheet.iter_rows(values_only=True))
        header_index = None
        for index, row in enumerate(data[:10]):
            labels = [str(cell).strip() if cell is not None else "" for cell in row]
            if "模型名称" in labels:
                header_index = index
                break
        if header_index is None:
            continue
        header = [str(cell).strip() if cell is not None else "" for cell in data[header_index]]
        name_index = header.index("模型名称")
        for row in data[header_index + 1:]:
            if name_index >= len(row) or not row[name_index]:
                continue
            record: dict[str, str] = {"__sheet__": worksheet.title}
            for index, field in enumerate(header):
                if field in TEMPLATE_FIELDS and index < len(row):
                    value = row[index]
                    record[field] = str(value).strip() if value is not None else ""
            model_name = str(row[name_index])
            key = name_keys(model_name)[0]
            rows.setdefault(key, []).append(record)
            for alias in candidate_keys(model_name):
                aliases.setdefault(alias, set()).add(key)
    return rows, aliases


def lookup_baseline_status(
    name: str, baseline: tuple[dict[str, list[dict[str, str]]], dict[str, set[str]]]
) -> tuple[dict[str, str], str]:
    """返回 (基线行, 状态)，状态取值：hit、new、conflict、ambiguous。"""
    rows, aliases = baseline
    for key in candidate_keys(name):
        keys = aliases.get(key)
        if not keys:
            continue
        candidates = [hit for only in sorted(keys) for hit in rows.get(only, [])]
        hits = [hit for hit in candidates if params_match(name, hit.get("模型名称", ""))]
        if not hits:
            detail = "、".join(
                f"{hit.get('模型名称', '')}（{hit.get('__sheet__', '未知 sheet')}）" for hit in candidates
            )
            warn(f"基线名称 {name} 与候选参数量不一致（{detail}），相关字段已留空，待人工确认")
            return {}, "conflict"
        if len(hits) > 1:
            detail = "、".join(
                f"{hit.get('模型名称', '')}（{hit.get('__sheet__', '未知 sheet')}）" for hit in hits
            )
            warn(f"基线名称 {name} 无法唯一匹配（{detail}），相关字段已留空，待人工确认")
            return {}, "ambiguous"
        return hits[0], "hit"
    return {}, "new"


def lookup_baseline(
    name: str, baseline: tuple[dict[str, list[dict[str, str]]], dict[str, set[str]]]
) -> dict[str, str]:
    return lookup_baseline_status(name, baseline)[0]


def join_cn(names: list[str]) -> str:
    if len(names) <= 1:
        return "".join(names)
    if len(names) == 2:
        return f"{names[0]}和{names[1]}"
    return "、".join(names[:-1]) + "和" + names[-1]


def ordered_codes(records: list[dict]) -> list[str]:
    codes: list[str] = []
    for record in records:
        for code in product_codes(record):
            if code not in codes:
                codes.append(code)
    return sorted(codes, key=lambda code: PRODUCT_CODE_ORDER.index(code) if code in PRODUCT_CODE_ORDER else 99)


def aggregate_feature(records: list[dict], getter) -> str:
    """按硬件聚合特性状态：全部出现硬件支持写“支持”，部分支持仅列支持硬件。"""
    codes = ordered_codes(records)
    if not codes:
        return EMPTY
    per_code: dict[str, list[str]] = {code: [] for code in codes}
    for record in records:
        value = getter(record)
        for code in product_codes(record):
            per_code[code].append(value)
    status_by_code = {code: aggregate_status(values) for code, values in per_code.items()}
    supported = [code for code in codes if status_by_code[code] == "支持"]
    if not supported:
        return aggregate_status([value for values in per_code.values() for value in values])
    if len(supported) == len(codes):
        return "支持"
    return "仅" + join_cn([HARDWARE_NAME.get(code, code) for code in supported]) + "支持"


def parallel_dims_for_features(features: dict[str, object]) -> str:
    supported: list[str] = []
    has_unverified = False
    has_unsupported = False
    for name, key, simple_key in PARALLEL_DIMS:
        value = normalize_status(str(features.get(key, "")))
        if not value and simple_key:
            value = normalize_status(str(features.get(simple_key, "")))
        if value == "✅" and name not in supported:
            supported.append(name)
        elif value == "🟡":
            has_unverified = True
        elif value == "❌":
            has_unsupported = True
    if supported:
        ordered = [name for name, _, _ in PARALLEL_DIMS if name in supported]
        return "、".join(ordered)
    if has_unverified:
        return "未验证"
    if has_unsupported:
        return "不支持"
    return EMPTY


def resolve_parallel(values: list[str]) -> str:
    dims: list[str] = []
    for value in values:
        if value and value not in ("未验证", "不支持", "实验性"):
            for dim in value.split("、"):
                if dim and dim not in dims:
                    dims.append(dim)
    if dims:
        ordered = [name for name, _, _ in PARALLEL_DIMS if name in dims]
        return "、".join(ordered)
    if "未验证" in values:
        return "未验证"
    if "不支持" in values:
        return "不支持"
    if "实验性" in values:
        return "实验性"
    return EMPTY


def parallel_dims(records: list[dict]) -> str:
    """按硬件聚合数据并行：全部硬件并行维度一致写维度，否则按硬件分行（仅列支持硬件）。"""
    codes = ordered_codes(records)
    if not codes:
        return EMPTY
    per_code: dict[str, list[str]] = {code: [] for code in codes}
    for record in records:
        value = parallel_dims_for_features(record["features"])
        for code in product_codes(record):
            per_code[code].append(value)
    resolved = {code: resolve_parallel(values) for code, values in per_code.items()}
    with_dims = {
        code: value
        for code, value in resolved.items()
        if value and value not in ("未验证", "不支持", "实验性")
    }
    if not with_dims:
        if any(value == "未验证" for value in resolved.values()):
            return "未验证"
        if any(value == "不支持" for value in resolved.values()):
            return "不支持"
        if any(value == "实验性" for value in resolved.values()):
            return "实验性"
        return EMPTY
    if len(with_dims) == len(codes) and len(set(with_dims.values())) == 1:
        return next(iter(with_dims.values()))
    return "\n".join(f"{HARDWARE_NAME.get(code, code)}：{with_dims[code]}" for code in codes if code in with_dims)


def has_modelscope(text: str) -> bool:
    return "modelscope" in (text or "").lower()


def merge_weight_links(name: str, baseline_links: str, tutorial_links: list[str]) -> str:
    """基线含 ModelScope 时沿用基线；否则用教程中匹配该模型的链接；统一去掉反引号。"""
    baseline = (baseline_links or "").replace("`", "").strip()
    candidates = [link.replace("`", "").strip() for link in tutorial_links if link.strip()]
    if baseline and has_modelscope(baseline):
        return baseline
    if baseline:
        matched = [link for link in candidates if name.lower() in link.lower()]
        if any(has_modelscope(link) for link in matched):
            return "\n".join(matched)
        return baseline
    return "\n".join(candidates)


def validate_modelscope(rows: list[dict]) -> None:
    missing = [row["name"] for row in rows if not has_modelscope(str(row["cells"][12]))]
    if missing:
        fail("模型权重链接缺少 ModelScope 链接：" + "、".join(missing))


BASELINE_DERIVED_COLUMNS = {
    TEMPLATE_FIELDS.index("系列"),
    TEMPLATE_FIELDS.index("多卡能力"),
    TEMPLATE_FIELDS.index("数据类型"),
    TEMPLATE_FIELDS.index("量化"),
    TEMPLATE_FIELDS.index("prompts（提示词）最大长度"),
    TEMPLATE_FIELDS.index("模型权重链接"),
}


def reconcile_with_tutorial(name: str, items: list[dict], fallback: dict[str, str]) -> list[str]:
    """用教程校验多卡能力与量化：只输出提示，不改变表格内容与颜色。"""
    notes: list[str] = []
    if not fallback:
        return notes
    quant: set[str] = set()
    hardware: set[str] = set()
    weight_hardware: set[str] = set()
    for item in items:
        quant |= item.get("tutorial_quant") or set()
        hardware |= item.get("tutorial_hardware") or set()
        weight_hardware |= item.get("weight_hardware") or set()

    baseline_quant = quant_formats(fallback.get("量化", ""))
    if quant and baseline_quant and quant != baseline_quant:
        warn(
            f"量化与教程不一致：{name}（基线 {format_quant(baseline_quant)}；"
            f"教程 {format_quant(quant)}），保留基线原文，请人工确认"
        )
        notes.append(f"{name}｜量化：基线 {format_quant(baseline_quant)}；教程 {format_quant(quant)}")

    baseline_hardware = hardware_set(fallback.get("多卡能力", ""))
    if baseline_hardware and hardware:
        missing = baseline_hardware - hardware
        added = weight_hardware - baseline_hardware
        if missing or added:
            detail = []
            if missing:
                detail.append("教程未提及 " + "、".join(sorted(missing)))
            if added:
                detail.append("教程权重章节出现 " + "、".join(sorted(added)))
            warn(
                f"多卡能力与教程不一致：{name}（" + "；".join(detail) + "），保留基线原文，请人工确认"
            )
            notes.append(f"{name}｜多卡能力：" + "；".join(detail))
    return notes


def aggregate_records(
    records: list[dict],
    baseline: tuple[dict[str, list[dict[str, str]]], dict[str, set[str]]],
    alerts: set[str] | None = None,
) -> list[dict]:
    alerts = alerts or set()
    groups: dict[tuple[str, str], list[dict]] = {}
    for record in records:
        sheet = SHEET_BY_TYPE.get(record["type"])
        if not sheet:
            continue
        groups.setdefault((sheet, record["name"]), []).append(record)

    rows: list[dict] = []
    for (sheet, name), items in groups.items():
        items.sort(key=lambda item: item["line"])
        products: list[str] = []
        for item in items:
            for code in product_codes(item):
                if code not in products:
                    products.append(code)
        products.sort(key=lambda code: PRODUCT_CODE_ORDER.index(code) if code in PRODUCT_CODE_ORDER else 99)
        product_text = ",".join(PRODUCT_SERIES_NAME.get(code, code) for code in products)

        fallback, status = lookup_baseline_status(name, baseline)
        cells = [
            name,
            fallback.get("系列") or derive_series(name),
            EMPTY,
            EMPTY,
            EMPTY,
            aggregate_feature(items, lambda item: str(item["features"].get("mtp", ""))),
            parallel_dims(items),
            aggregate_feature(items, lambda item: str(item["features"].get("eplb", ""))),
            aggregate_feature(items, lambda item: service_status(item["features"])),
            aggregate_feature(items, lambda item: long_seq_status(item["features"])),
            EMPTY,
            product_text,
            EMPTY,
        ]
        for index, field in enumerate(TEMPLATE_FIELDS):
            if index < 2 or not fallback.get(field):
                continue
            if cells[index] == EMPTY or sheet == SHEET_EMBEDDING:
                value = fallback[field]
                if field == "模型权重链接":
                    value = value.replace("`", "")
                cells[index] = value
        weight_links: list[str] = []
        for item in items:
            for link in item.get("weight_links") or []:
                if link not in weight_links:
                    weight_links.append(link)
        cells[12] = merge_weight_links(name, str(cells[12]), weight_links)
        alert_columns: set[int] = set()
        if name in alerts:
            alert_columns |= set(range(len(TEMPLATE_FIELDS)))
        if status in {"conflict", "ambiguous"}:
            alert_columns |= BASELINE_DERIVED_COLUMNS
        tutorial_notes = reconcile_with_tutorial(name, items, fallback)
        if alert_columns:
            flag = "alert"
        elif status == "new":
            flag = "new"
        else:
            flag = ""
        rows.append(
            {
                "sheet": sheet,
                "name": name,
                "cells": cells,
                "line": items[0]["line"],
                "flag": flag,
                "alert_columns": alert_columns,
                "tutorial_notes": tutorial_notes,
            }
        )

    rows.sort(key=lambda row: (SHEET_ORDER.index(row["sheet"]), row["line"]))
    return rows


def validate(records: list[dict]) -> None:
    if not records:
        fail("没有任何 ✅ 模型，拒绝生成空列表")

    seen: dict[tuple, int] = {}
    for record in records:
        key = (record["product"], record["hardware"], record["type"], record["name"])
        if key in seen:
            fail(f"重复条目 {record['name']}（第 {seen[key]} 行与第 {record['line']} 行）")
        seen[key] = record["line"]


def sort_records(records: list[dict]) -> list[dict]:
    return sorted(
        records,
        key=lambda item: (
            MODEL_TYPE_ORDER.index(item["type"]) if item["type"] in MODEL_TYPE_ORDER else 99,
            PRODUCT_ORDER.index(item["product"]) if item["product"] in PRODUCT_ORDER else 99,
            item["line"],
        ),
    )


COLOR_NEW = "FFC000"
COLOR_ALERT = "FF0000"


def load_previous_cells(path: Path) -> dict[tuple[str, str], list[str]]:
    """读取上一版本生成表，返回 (sheet, 模型名称) -> 13 列文本。"""
    workbook = load_workbook(path, data_only=True)
    previous: dict[tuple[str, str], list[str]] = {}
    for worksheet in workbook.worksheets:
        data = list(worksheet.iter_rows(values_only=True))
        header_index = None
        for index, row in enumerate(data[:10]):
            labels = ["" if cell is None else str(cell).strip() for cell in row]
            if "模型名称" in labels:
                header_index = index
                break
        if header_index is None:
            continue
        for row in data[header_index + 1:]:
            if not row or not row[0]:
                continue
            values = ["" if cell is None else str(cell).strip() for cell in row[: len(TEMPLATE_FIELDS)]]
            values += [""] * (len(TEMPLATE_FIELDS) - len(values))
            previous[(worksheet.title, str(row[0]).strip())] = values
    return previous


def mark_changes(rows: list[dict], previous: dict[tuple[str, str], list[str]]) -> None:
    """标出相对上一版本新增的行与发生变化的单元格。"""
    for row in rows:
        before = previous.get((row["sheet"], row["name"]))
        if before is None:
            if row.get("flag") != "alert":
                row["flag"] = "new"
            row["changed"] = set(range(len(TEMPLATE_FIELDS)))
            continue
        row["changed"] = {index for index, value in enumerate(row["cells"]) if before[index] != value}


def write_workbook(path: Path, rows: list[dict]) -> None:
    workbook = Workbook()
    workbook.remove(workbook.active)
    for sheet in SHEET_ORDER:
        worksheet = workbook.create_sheet(title=sheet)
        worksheet.append(TEMPLATE_FIELDS)
        for row in rows:
            if row["sheet"] != sheet:
                continue
            worksheet.append([cell if cell != "" else None for cell in row["cells"]])
            current = worksheet.max_row
            changed = row.get("changed") or set()
            alert_columns = row.get("alert_columns") or set()
            for index, cell in enumerate(worksheet[current]):
                if index in alert_columns:
                    cell.font = Font(color=COLOR_ALERT)
                elif row.get("flag") == "new" or index in changed:
                    cell.font = Font(color=COLOR_NEW)
        for cell in worksheet[1]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="D9E1F2")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for index, width in enumerate(COLUMN_WIDTHS, start=1):
            worksheet.column_dimensions[get_column_letter(index)].width = width
        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        worksheet.freeze_panes = "A2"
    workbook.save(path)


def ensure_no_forbidden(text: str) -> None:
    for word in FORBIDDEN_WORDS:
        if word.lower() in text.lower():
            fail(f"产物中出现禁止的性能类词汇：{word}")


def write_markdown(
    path: Path,
    rows: list[dict],
    version: str,
    ref: str,
    source_url: str,
    commit: str,
    digest: str,
) -> None:
    stamp = datetime.now(timezone(timedelta(hours=8))).strftime("%Y-%m-%d %H:%M:%S (UTC+8)")
    lines = [
        f"# vLLM Ascend 模型支持列表（{version}）",
        "",
        f"- 目标版本：{version}",
        f"- 数据来源：{source_url}",
        f"- 来源 ref：{ref}",
        f"- 源文件提交：{commit or '未获取'}",
        f"- 源文件摘要：sha256:{digest}",
        f"- 生成时间：{stamp}",
        "- 收录规则：仅收录 Support 列 = ✅（Supported）的模型，其余状态不在本列表内",
        f"- 条目总数：{len(rows)}",
        "- 字段说明：空白表示源表该产品页签没有对应字段，未做推断，待人工 review 补齐",
        "",
    ]

    new_names = [row["name"] for row in rows if row.get("flag") == "new"]
    alert_names = [row["name"] for row in rows if row.get("flag") == "alert"]
    if new_names or alert_names:
        lines.extend(["## 标记说明", ""])
        lines.append("- 黄色字体（xlsx）：新增模型，或相对上一版本有变化的单元格")
        lines.append("- 红色字体（xlsx）：影响表格内容的告警涉及列（如基线无法唯一匹配）；日落口径告警整行标红")
        if new_names:
            lines.append("- 新增模型：" + "、".join(new_names))
        if alert_names:
            lines.append("- 告警模型：" + "、".join(alert_names))
        lines.append("")

    tutorial_notes = [note for row in rows for note in (row.get("tutorial_notes") or [])]
    if tutorial_notes:
        lines.extend(["## 教程校验提示", "", "以下差异只做提示，表格保留 v0.30.0 基线原文：", ""])
        lines.extend(f"- {note}" for note in tutorial_notes)
        lines.append("")

    for sheet in SHEET_ORDER:
        lines.extend([f"## {sheet}", ""])
        grouped = [row for row in rows if row["sheet"] == sheet]
        if not grouped:
            lines.extend(["（空表，仅保留 13 列表头）", ""])
            continue
        lines.append("| " + " | ".join(TEMPLATE_FIELDS) + " |")
        lines.append("| " + " | ".join(["---"] * len(TEMPLATE_FIELDS)) + " |")
        for row in grouped:
            lines.append("| " + " | ".join(cell.replace("|", "/").replace("\n", "<br>") for cell in row["cells"]) + " |")
        lines.append("")

    text = "\n".join(lines)
    ensure_no_forbidden(text)
    path.write_text(text, encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="生成昇腾社区模型助手 vLLM Ascend 模型支持列表")
    parser.add_argument("--version", required=True, help="目标发布版本，例如 v0.34.0（默认取 releases/v0.34.0 分支）")
    parser.add_argument("--ref", help="指定来源分支或 commit，默认 releases/<version>")
    parser.add_argument("--source", help="本地 supported_models.md（离线校验用，正式生成不要使用）")
    parser.add_argument("--commit", help="手工指定源文件 commit（仅离线校验用）")
    default_baseline = Path(__file__).resolve().parent.parent / "assets" / "v0.30.0_baseline.xlsx"
    parser.add_argument("--baseline-workbook", default=str(default_baseline), help="历史版本表格，默认 skill 内置 v0.30.0 基线")
    parser.add_argument("--out", help="输出目录，默认 ./model-support-list/<version>")
    parser.add_argument("--previous", help="上一版本生成表（xlsx），用于标出新增模型与变化单元格")
    args = parser.parse_args()

    if args.source:
        version = normalize_version(args.version)
        ref = args.ref or f"releases/{version}"
        text = Path(args.source).read_text(encoding="utf-8")
        source_path = SOURCE_PATHS[0]
        commit = args.commit or ""
        warn("使用本地源文件模式，产物仅供校验，不得上传")
    else:
        version, ref, commit = resolve_source_ref(args.version, args.ref)
        # 固定到解析出的 commit 下载，避免分支在解析与下载之间移动导致内容与记录的 commit 不一致
        source_path, text = download_source(commit)
        if not re.fullmatch(r"[0-9a-f]{40}", ref):
            _, _, latest = resolve_source_ref(args.version, args.ref)
            if latest != commit:
                fail(f"分支 {ref} 的 HEAD 在生成期间发生变化（{commit[:12]} -> {latest[:12]}），请重跑脚本")

    pin = commit or ref
    records = parse(text)
    tutorials = load_tutorials([record["doc"] for record in records if record.get("doc")], source_path, pin)
    records, expanded_map, tutorial_removed, platform_excluded = expand_by_tutorial(records, tutorials, version)
    for generic, concrete in expanded_map.items():
        print(f"[EXPAND] {generic} -> " + "、".join(concrete))
    if tutorial_removed:
        print("[SKIP] 教程标注已日落，未写入：" + "、".join(tutorial_removed))
    if platform_excluded:
        print("[SKIP] 平台口径不写入：" + "、".join(platform_excluded))
    notes_text = load_release_notes(pin)
    release_sunset = parse_release_deprecations(notes_text, version)
    if release_sunset:
        print(f"[NOTES] release_notes 标注 {version} 日落模型 {len(release_sunset)} 个")
    records, release_removed = filter_release_sunset(records, release_sunset)
    if release_removed:
        print("[SKIP] 发布说明标注日落，未写入：" + "、".join(release_removed))

    for record in records:
        meta: dict[str, object] = tutorials.get(record.get("doc", ""), {})
        weight_map: dict[str, list[str]] = meta.get("weight_links") or {}
        merged: list[str] = []
        for item in list(weight_map.get(record["name"], [])) + list(weight_map.get("", [])):
            if item not in merged:
                merged.append(item)
        record["weight_links"] = merged
        quant_map: dict[str, set[str]] = meta.get("quantization") or {}
        specific = quant_map.get(record["name"])
        record["tutorial_quant"] = set(specific) if specific else set(quant_map.get("", set()))
        record["tutorial_hardware"] = meta.get("hardware") or set()
        record["weight_hardware"] = meta.get("weight_hardware") or set()

    inconsistent: dict[str, dict[str, bool]] = {}
    for record in records:
        flags = {
            "tutorial": bool(record.get("tutorial_sunset")),
            "release_notes": bool(record.get("notes_sunset")),
            "deployment": bool(record.get("deploy_sunset")),
        }
        if any(flags.values()):
            inconsistent.setdefault(record["name"], flags)
    for model_name, flags in sorted(inconsistent.items()):
        detail = "，".join(f"{key}={'✓' if value else '✗'}" for key, value in flags.items())
        warn(
            f"日落口径不一致：{model_name}（supported_models=✅，{detail}），"
            "已按 supported_models 的 ✅ 写入，请修改 tutorial / release_notes / 部署文档"
        )
    for record in records:
        record["doc"] = absolutize(record["doc"], source_path, pin)
    records = sort_records(records)
    validate(records)

    baseline: tuple[dict[str, list[dict[str, str]]], dict[str, set[str]]] = ({}, {})
    baseline_path = Path(args.baseline_workbook) if args.baseline_workbook else None
    if baseline_path and baseline_path.exists():
        baseline = load_baseline_workbook(baseline_path)
        print(f"[BASE] 已加载基线 {baseline_path}，覆盖 {len(baseline[0])} 个模型")
    else:
        warn(f"未找到基线工作簿 {baseline_path}，缺失字段将留空")

    rows = aggregate_records(records, baseline, set(inconsistent))
    validate_modelscope(rows)
    if args.previous:
        previous_path = Path(args.previous)
        if not previous_path.exists():
            fail(f"上一版本表格不存在：{previous_path}")
        mark_changes(rows, load_previous_cells(previous_path))
        print(f"[DIFF] 已对比上一版本 {previous_path}")
    digest = hashlib.sha256(text.encode("utf-8")).hexdigest()
    source_url = f"https://github.com/{REPO}/blob/{pin}/{source_path}"

    out_dir = Path(args.out) if args.out else Path.cwd() / "model-support-list" / version
    out_dir.mkdir(parents=True, exist_ok=True)
    xlsx_path = out_dir / f"vllm_ascend_model_support_list_{version}.xlsx"
    md_path = out_dir / f"vllm_ascend_model_support_list_{version}.md"

    for row in rows:
        for cell in row["cells"]:
            ensure_no_forbidden(str(cell))
    write_workbook(xlsx_path, rows)
    write_markdown(md_path, rows, version, ref, source_url, commit, digest)

    print(
        f"[OK] 目标版本 {version}，来源 {ref} @ {commit[:12] or '本地文件'}，"
        f"解析 ✅ {len(records)} 条，合并为 {len(rows)} 条模型记录"
    )
    for sheet in SHEET_ORDER:
        count = sum(1 for row in rows if row["sheet"] == sheet)
        print(f"  - {sheet}: {count}")

    missing = []
    for index, field in enumerate(TEMPLATE_FIELDS):
        count = sum(1 for row in rows if row["cells"][index] == EMPTY)
        if count:
            missing.append(f"{field} {count}")
    if missing:
        print("[MISS] 源表缺失字段（已置空，待人工 review）：" + "，".join(missing))

    print(f"[OUT] {xlsx_path}")
    print(f"[OUT] {md_path}")


if __name__ == "__main__":
    main()
