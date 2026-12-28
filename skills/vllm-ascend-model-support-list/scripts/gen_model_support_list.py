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


def derive_family(name: str) -> str:
    """取厂商级模型族：模型名开头的厂商/系列标识，如 DeepSeek、GLM、Qwen。"""
    families: list[str] = []
    for part in re.split(r"\s+/\s+", name):
        text = part.strip()
        lowered = text.lower()
        family = next((prefix for prefix in VENDOR_PREFIXES if lowered.startswith(prefix.lower())), "")
        if not family:
            match = re.match(r"[A-Za-z]+", text)
            family = match.group(0) if match else text.split("-")[0]
        if family and family not in families:
            families.append(family)
    return " / ".join(families)


PRODUCT_CODE_ORDER = ["A2", "A3", "950", "300I"]
PRODUCT_SERIES_NAME = {
    "A2": "Atlas A2系列产品",
    "A3": "Atlas A3系列产品",
    "950": "Ascend 950PR&950DT系列产品",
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
    pd = str(features.get("pd", ""))
    if pd:
        return normalize_status(pd)
    candidates = [str(features.get("kvpp", ""))]
    for key in ("mooncake", "memcache", "offload"):
        candidates.extend(str(item) for item in features.get(key, []))
    values = [item for item in candidates if item]
    if not values:
        return ""
    if "✅" in values:
        return "✅"
    if "🟡" in values:
        return "🟡"
    if "🔵" in values:
        return "🔵"
    return "❌"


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


def load_baseline_workbook(path: Path) -> dict[str, dict[str, str]]:
    """读取历史版本工作簿，按模型名保存整行字段，用于缺失字段回填。"""
    workbook = load_workbook(path, data_only=True)
    rows: dict[str, dict[str, str]] = {}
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
            record: dict[str, str] = {}
            for index, field in enumerate(header):
                if field in TEMPLATE_FIELDS and index < len(row):
                    value = row[index]
                    record[field] = str(value).strip() if value is not None else ""
            rows[name_keys(str(row[name_index]))[0]] = record
    return rows


def lookup_baseline(name: str, baseline: dict[str, dict[str, str]]) -> dict[str, str]:
    for key in candidate_keys(name):
        if key in baseline:
            return baseline[key]
    return {}


def parallel_dims(records: list[dict]) -> str:
    supported: list[str] = []
    has_unverified = False
    has_unsupported = False
    for record in records:
        features = record["features"]
        for name, key, simple_key in PARALLEL_DIMS:
            value = str(features.get(key, ""))
            if not value and simple_key:
                value = str(features.get(simple_key, ""))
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


def aggregate_records(records: list[dict], baseline: dict[str, dict[str, str]]) -> list[dict]:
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

        cells = [
            name,
            derive_family(name),
            EMPTY,
            EMPTY,
            EMPTY,
            aggregate_status([str(item["features"].get("mtp", "")) for item in items]),
            parallel_dims(items),
            aggregate_status([str(item["features"].get("eplb", "")) for item in items]),
            aggregate_status([service_status(item["features"]) for item in items]),
            aggregate_status([long_seq_status(item["features"]) for item in items]),
            EMPTY,
            product_text,
            EMPTY,
        ]
        fallback = lookup_baseline(name, baseline)
        for index, field in enumerate(TEMPLATE_FIELDS):
            if index >= 2 and cells[index] == EMPTY and fallback.get(field):
                cells[index] = fallback[field]
        rows.append({"sheet": sheet, "name": name, "cells": cells, "line": items[0]["line"]})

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


def write_workbook(path: Path, rows: list[dict]) -> None:
    workbook = Workbook()
    workbook.remove(workbook.active)
    for sheet in SHEET_ORDER:
        worksheet = workbook.create_sheet(title=sheet)
        worksheet.append(TEMPLATE_FIELDS)
        for row in rows:
            if row["sheet"] == sheet:
                worksheet.append([cell if cell != "" else None for cell in row["cells"]])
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
    for word in FORBIDDEN_WORDS:
        if word.lower() in text.lower():
            fail(f"产物中出现禁止的性能类词汇：{word}")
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
        source_path, text = download_source(ref)

    records = parse(text)
    for record in records:
        record["doc"] = absolutize(record["doc"], source_path, ref)
    records = sort_records(records)
    validate(records)

    baseline: dict[str, dict[str, str]] = {}
    baseline_path = Path(args.baseline_workbook) if args.baseline_workbook else None
    if baseline_path and baseline_path.exists():
        baseline = load_baseline_workbook(baseline_path)
        print(f"[BASE] 已加载基线 {baseline_path}，覆盖 {len(baseline)} 个模型")
    else:
        warn(f"未找到基线工作簿 {baseline_path}，缺失字段将留空")

    rows = aggregate_records(records, baseline)
    skipped = sorted({record["name"] for record in records if record["type"] not in SHEET_BY_TYPE})
    digest = hashlib.sha256(text.encode("utf-8")).hexdigest()
    source_url = f"https://github.com/{REPO}/blob/{ref}/{source_path}"

    out_dir = Path(args.out) if args.out else Path.cwd() / "model-support-list" / version
    out_dir.mkdir(parents=True, exist_ok=True)
    xlsx_path = out_dir / f"vllm_ascend_model_support_list_{version}.xlsx"
    md_path = out_dir / f"vllm_ascend_model_support_list_{version}.md"

    write_workbook(xlsx_path, rows)
    write_markdown(md_path, rows, version, ref, source_url, commit, digest)

    print(
        f"[OK] 目标版本 {version}，来源 {ref} @ {commit[:12] or '本地文件'}，"
        f"解析 ✅ {len(records)} 条，合并为 {len(rows)} 条模型记录"
    )
    for sheet in SHEET_ORDER:
        count = sum(1 for row in rows if row["sheet"] == sheet)
        print(f"  - {sheet}: {count}")
    if skipped:
        print("[SKIP] 按模板要求嵌入模型支持列表保持空表，未写入池化模型：" + "、".join(skipped))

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
