#!/usr/bin/env python3
"""Classify cargo descriptions with HS-code rules and DeepSeek.

Usage:
    Set DEEPSEEK_API_KEY in your local shell before running; do not commit it.
    python3 classify_goods_deepseek.py --limit 100
    python3 classify_goods_deepseek.py

The script keeps the API key out of source code. It reads the key from the
DEEPSEEK_API_KEY environment variable only.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import random
import re
import sys
import time
import urllib.error
import urllib.request
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from copy import copy
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_INPUT = BASE_DIR / "货物描述信息2025.xlsx"
DEFAULT_SHCODE = BASE_DIR / "海关shcode表.xlsx"
DEFAULT_EXCLUDED = BASE_DIR / "保险除外标的表.xlsx"
DEFAULT_OUTPUT = BASE_DIR / "货物分类结果_deepseek.xlsx"
DEFAULT_CACHE = BASE_DIR / "deepseek_cache.jsonl"
DEFAULT_SUMMARY = BASE_DIR / "分类汇总.txt"

RESULT_COLUMNS = [
    "原始描述",
    "清洗后描述",
    "提取HSCode",
    "海关大类",
    "海关细类",
    "DeepSeek货品名称",
    "DeepSeek分类",
    "风险等级",
    "是否除外标的",
    "是否人工复核",
    "置信度",
    "分类理由",
    "分类来源",
]

FALLBACK_DEEPSEEK_RESULT = {
    "cargo_name": "",
    "category": "",
    "subcategory": "",
    "risk_level": "中",
    "excluded_flag": "否",
    "review_required": "是",
    "confidence": 0.35,
    "reason": "DeepSeek未返回有效结果，建议人工复核。",
}

LOGISTICS_LINE_PATTERN = re.compile(
    r"\b("
    r"CONTAINER|CNTR|SEAL|INVOICE|INV\.?|P\.?O\.?|PO#?|ORDER|BATCH|SERIAL|"
    r"COUNTRY OF ORIGIN|DELIVERY NOTE|LC NUMBER|L/C|MARKING|DIMS?|VOLUME|VOL|"
    r"GW|G\.W\.|NW|N\.W\.|NET WEIGHT|GROSS WEIGHT|CIF|FOB|ETA|ETD|"
    r"PALLETS?|PACKAGES?|CARTONS?|CTNS?|PCS|KGS?|CBM"
    r")\b",
    re.IGNORECASE,
)
CONTAINER_NO_PATTERN = re.compile(r"\b[A-Z]{4}\d{7}\b")
MEASURE_PATTERN = re.compile(
    r"\b\d+(?:[.,]\d+)?\s*(?:KGS?|KG|CBM|M3|CTNS?|CARTONS?|PACKAGES?|PKGS?|PCS|PALLETS?|PLTS?)\b",
    re.IGNORECASE,
)
HS_CONTEXT_PATTERNS = [
    re.compile(
        r"(?i)\bH\s*\.?\s*S\s*\.?\s*(?:CODE|NO|编码)?\s*[:#\-\.]*\s*([0-9][0-9.\s,\-/]{5,18}[0-9])"
    ),
    re.compile(r"(?i)\bHSCODE\s*[:#\-\.]*\s*([0-9][0-9.\s,\-/]{5,18}[0-9])"),
]
ANY_CODE_PATTERN = re.compile(r"(?<!\d)(\d{8,10})(?!\d)")


EXCLUSION_RULES = [
    (
        "活动物/动物产品/冷冻品/疫苗",
        ["LIVE ANIMAL", "ANIMAL PRODUCT", "BLOOD", "VACCINE", "FROZEN", "SEAFOOD", "FISH", "SHRIMP", "MEAT", "冷冻", "海鲜", "鲜活", "活动物", "动物产品", "疫苗", "血制品"],
        "拒保或人工复核",
    ),
    (
        "艺术品/珠宝/现金/有价证券",
        ["ARTWORK", "ART WORK", "ANTIQUE", "COLLECTION", "JEWEL", "JEWELLERY", "DIAMOND", "GOLD", "SILVER", "CASH", "SECURITIES", "艺术品", "收藏品", "古物", "珠宝", "钻石", "现金", "有价证券", "金银"],
        "拒保或人工复核",
    ),
    (
        "易腐农产品/海货",
        ["PERISHABLE", "PEANUT", "SOYBEAN", "SOYA", "BEAN MEAL", "GRAIN", "FISH MEAL", "NUT", "CASSAVA", "FRESH", "果仁", "花生", "大豆", "豆粕", "谷物", "农产品", "鱼粉", "鲜活货", "易腐"],
        "拒保或人工复核",
    ),
    (
        "易燃易爆品",
        ["FIREWORK", "FIRECRACKER", "EXPLOSIVE", "FLAMMABLE", "易燃", "易爆", "烟花", "爆竹"],
        "拒保或人工复核",
    ),
    (
        "精密/高值设备",
        ["SEMICONDUCTOR", "CHIP", "INTEGRATED CIRCUIT", "LCD", "PRECISION", "CNC", "LITHOGRAPHY", "精密", "芯片", "集成块", "液晶", "防震动", "防倾斜"],
        "高",
    ),
    (
        "车辆/航空器/船舶/运输设备",
        ["VEHICLE", "ELECTRIC CAR", "CAR ", "TRUCK", "MOTORCYCLE", "AIRCRAFT", "AIRPLANE", "SHIP", "BOAT", "YACHT", "车辆", "汽车", "航空器", "船舶", "运输设备"],
        "拒保或人工复核",
    ),
    (
        "超大超重件",
        ["OVERSIZE", "OVER SIZE", "OVERWEIGHT", "OVER WEIGHT", "HEAVY LIFT", "GANTRY", "CRANE", "PORT MACHINE", "超大", "超重", "港机", "滚装货", "龙门吊"],
        "高",
    ),
    (
        "玻璃/陶瓷/石材等易碎品",
        ["GLASS", "CERAMIC", "PORCELAIN", "STONE", "MARBLE", "QUARTZ", "SLATE", "GRANITE", "FRAGILE", "玻璃", "陶瓷", "石材", "石英", "大理石", "易碎"],
        "高",
    ),
    (
        "二手货物",
        ["USED", "SECOND HAND", "PRE-OWNED", "二手", "旧货", "旧设备"],
        "拒保或人工复核",
    ),
]

LOW_RISK_HINTS = [
    "TEXTILE",
    "FABRIC",
    "GARMENT",
    "CLOTH",
    "PLASTIC",
    "PAPER",
    "BAG",
    "BOX",
    "TOY",
    "DAILY",
    "HOUSEHOLD",
    "纺织",
    "服装",
    "塑料",
    "纸",
    "箱",
    "袋",
    "日用品",
]

HS_HIGH_RISK_CATEGORY_HINTS = [
    "活动物",
    "动物产品",
    "艺术品",
    "收藏品",
    "古物",
    "车辆",
    "航空器",
    "船舶",
    "陶瓷",
    "玻璃",
    "石料",
    "水泥",
    "矿产品",
    "精密仪器",
]


@dataclass
class HSLookup:
    code_to_big: dict[str, str]
    code_to_small: dict[str, str]
    known_codes: set[str]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Classify cargo descriptions with DeepSeek.")
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT, help="货物描述 Excel 路径")
    parser.add_argument("--shcode", type=Path, default=DEFAULT_SHCODE, help="海关 HSCODE 表路径")
    parser.add_argument("--excluded", type=Path, default=DEFAULT_EXCLUDED, help="保险除外标的表路径")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="输出 Excel 路径")
    parser.add_argument("--cache", type=Path, default=DEFAULT_CACHE, help="DeepSeek JSONL 缓存路径")
    parser.add_argument("--summary", type=Path, default=DEFAULT_SUMMARY, help="分类汇总文本路径")
    parser.add_argument("--model", default="deepseek-v4-flash", help="DeepSeek 模型名")
    parser.add_argument("--api-url", default="https://api.deepseek.com/chat/completions", help="DeepSeek chat completions URL")
    parser.add_argument("--limit", type=int, default=None, help="只处理前 N 条，便于小样本测试")
    parser.add_argument("--offset", type=int, default=0, help="从第 N 条开始处理")
    parser.add_argument("--api-batch-size", type=int, default=20, help="每次 DeepSeek 请求的描述条数")
    parser.add_argument("--max-tokens", type=int, default=3500, help="每次 DeepSeek 请求允许的最大输出 token 数")
    parser.add_argument("--max-retries", type=int, default=3, help="DeepSeek 请求重试次数")
    parser.add_argument("--timeout", type=int, default=90, help="API 请求超时秒数")
    parser.add_argument("--workers", type=int, default=1, help="并发 DeepSeek 批次数；1 表示顺序执行")
    parser.add_argument("--progress-every", type=int, default=1, help="每 N 批刷新一次进度")
    parser.add_argument("--checkpoint-summary-every", type=int, default=20, help="每 N 批打印一次阶段性统计")
    parser.add_argument("--skip-api", action="store_true", help="不调用 DeepSeek，只生成规则/HS 映射结果")
    parser.add_argument("--force-api", action="store_true", help="即使已有HS/规则结果，也调用 DeepSeek 补充说明")
    parser.add_argument("--retry-fallback-cache", action="store_true", help="忽略旧的 fallback 缓存并重新请求这些样本")
    parser.add_argument("--sample-unmatched", type=int, default=None, help="只抽样 N 条需要 DeepSeek 的样本，便于控费试跑")
    return parser.parse_args()


def normalize_hscode(value: Any) -> str:
    if pd.isna(value):
        return ""
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value)).zfill(8)
    text = str(value).strip()
    if not text:
        return ""
    if re.fullmatch(r"\d+\.0", text):
        text = text[:-2]
    digits = re.sub(r"\D", "", text)
    if not digits:
        return ""
    if len(digits) < 8:
        return digits.zfill(8)
    return digits[:8]


def build_hs_lookup(shcode_path: Path) -> HSLookup:
    shcode = pd.read_excel(shcode_path)
    required = {"HSCODE", "大类名称", "细类名称"}
    missing = required.difference(shcode.columns)
    if missing:
        raise ValueError(f"海关表缺少字段: {sorted(missing)}")
    shcode["code8"] = shcode["HSCODE"].map(normalize_hscode)
    shcode = shcode[shcode["code8"].ne("")]
    return HSLookup(
        code_to_big=dict(zip(shcode["code8"], shcode["大类名称"].astype(str))),
        code_to_small=dict(zip(shcode["code8"], shcode["细类名称"].astype(str))),
        known_codes=set(shcode["code8"]),
    )


def load_excluded_catalog(excluded_path: Path) -> list[str]:
    excluded = pd.read_excel(excluded_path)
    if excluded.empty:
        return []
    col = excluded.columns[0]
    return [str(value).strip() for value in excluded[col].dropna().tolist() if str(value).strip()]


def extract_hs_codes(text: str, known_codes: set[str]) -> list[str]:
    codes: list[str] = []
    for pattern in HS_CONTEXT_PATTERNS:
        for match in pattern.finditer(text):
            digits = re.sub(r"\D", "", match.group(1))
            if len(digits) >= 8:
                codes.append(digits[:8])

    # Conservative fallback: only accept free-standing digits if they exist in
    # the customs table, so container/weight numbers do not become HS codes.
    for match in ANY_CODE_PATTERN.finditer(text):
        code = match.group(1)[:8]
        if code in known_codes:
            codes.append(code)

    deduped: list[str] = []
    for code in codes:
        if code not in deduped:
            deduped.append(code)
    return deduped


def clean_description(text: str) -> str:
    text = str(text or "").replace("\\r", "\n").replace("\\n", "\n").replace("\r", "\n")
    text = CONTAINER_NO_PATTERN.sub(" ", text)
    text = re.sub(r"\b[A-Z]{3,}\d{4,}\b", " ", text)
    text = MEASURE_PATTERN.sub(" ", text)
    text = re.sub(r"(?i)\b(?:20GP|40GP|40HC|45HC|REEFER|DRY)\b", " ", text)
    text = re.sub(r"(?i)\bH\s*\.?\s*S\s*\.?\s*(?:CODE|NO)?\s*[:#\-\.]*\s*[0-9][0-9.\s,\-/]{5,18}[0-9]\b", " ", text)

    kept: list[str] = []
    for raw_line in re.split(r"[\n;]+", text):
        line = re.sub(r"\s+", " ", raw_line).strip(" -*,，。:：/#")
        if not line:
            continue
        alpha_or_cjk = len(re.findall(r"[A-Za-z\u4e00-\u9fff]", line))
        if alpha_or_cjk < 3:
            continue
        if LOGISTICS_LINE_PATTERN.search(line) and alpha_or_cjk < 18:
            continue
        digit_ratio = sum(ch.isdigit() for ch in line) / max(len(line), 1)
        if digit_ratio > 0.55:
            continue
        kept.append(line)

    cleaned = " | ".join(kept)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" |")
    return cleaned[:500] if cleaned else str(text).strip()[:500]


def rule_risk(cleaned_text: str, hs_big: str, hs_small: str) -> tuple[list[str], str, bool, str]:
    search = f"{cleaned_text} {hs_big} {hs_small}".upper()
    hits: list[str] = []
    risk = "中"
    excluded = False

    for label, keywords, rule_risk_level in EXCLUSION_RULES:
        if any(keyword.upper() in search for keyword in keywords):
            hits.append(label)
            if rule_risk_level == "拒保或人工复核":
                excluded = True
                risk = "拒保或人工复核"
            elif risk != "拒保或人工复核":
                risk = "高"

    if not hits and any(hint in f"{hs_big}{hs_small}" for hint in HS_HIGH_RISK_CATEGORY_HINTS):
        risk = "高"
        hits.append("海关类别风险提示")

    if not hits and any(hint in search for hint in LOW_RISK_HINTS):
        risk = "低"

    reason = "；".join(hits) if hits else "未命中保险除外标的规则"
    return hits, risk, excluded, reason


def record_key(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def is_fallback_result(result: dict[str, Any]) -> bool:
    reason = str(result.get("reason", ""))
    return "DeepSeek未返回有效结果" in reason


def load_cache(cache_path: Path, retry_fallback_cache: bool = False) -> dict[str, dict[str, Any]]:
    if not cache_path.exists():
        return {}
    cache: dict[str, dict[str, Any]] = {}
    with cache_path.open("r", encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if not line:
                continue
            try:
                item = json.loads(line)
            except json.JSONDecodeError:
                continue
            key = item.get("key")
            result = item.get("result")
            if key and isinstance(result, dict):
                if retry_fallback_cache and is_fallback_result(result):
                    continue
                cache[key] = result
    return cache


def append_cache(cache_path: Path, key: str, text: str, result: dict[str, Any]) -> None:
    cache_path.parent.mkdir(parents=True, exist_ok=True)
    with cache_path.open("a", encoding="utf-8") as fh:
        fh.write(json.dumps({"key": key, "text": text, "result": result}, ensure_ascii=False) + "\n")


def clamp_confidence(value: Any) -> float:
    try:
        confidence = float(value)
    except (TypeError, ValueError):
        return 0.35
    if confidence > 1:
        confidence = confidence / 100
    return round(max(0.0, min(1.0, confidence)), 2)


def normalize_yes_no(value: Any, default: str = "否") -> str:
    text = str(value).strip().lower()
    if text in {"yes", "true", "1", "y", "是", "需要", "高"}:
        return "是"
    if text in {"no", "false", "0", "n", "否", "不需要"}:
        return "否"
    return default


def normalize_deepseek_result(raw: dict[str, Any]) -> dict[str, Any]:
    risk = str(raw.get("risk_level", "中")).strip()
    if risk not in {"低", "中", "高", "拒保或人工复核"}:
        risk = "中"
    return {
        "cargo_name": str(raw.get("cargo_name", "")).strip()[:80],
        "category": str(raw.get("category", "")).strip()[:80],
        "subcategory": str(raw.get("subcategory", "")).strip()[:80],
        "risk_level": risk,
        "excluded_flag": normalize_yes_no(raw.get("excluded_flag"), "否"),
        "review_required": normalize_yes_no(raw.get("review_required"), "是" if risk in {"高", "拒保或人工复核"} else "否"),
        "confidence": clamp_confidence(raw.get("confidence")),
        "reason": str(raw.get("reason", "")).replace("\n", " ").strip()[:220],
    }


def make_deepseek_prompt(items: list[dict[str, str]]) -> list[dict[str, str]]:
    system = (
        "你是航运保险货物分类与承保风控助手。请根据货物描述判断货物名称、类别、风险等级和是否需要人工复核。"
        "风险等级只能是：低、中、高、拒保或人工复核。"
        "如描述命中保险除外标的、危险品、易碎、冷冻鲜活、车辆船舶、超大超重、二手货或高值精密设备，应提高风险等级并建议复核。"
        "只能输出严格 JSON，不要输出 Markdown。"
    )
    user = {
        "task": "请批量分类以下货物描述。",
        "output_schema": {
            "results": [
                {
                    "id": "输入id",
                    "cargo_name": "简洁货品名称",
                    "category": "货物大类",
                    "subcategory": "货物细类",
                    "risk_level": "低/中/高/拒保或人工复核",
                    "excluded_flag": "是/否",
                    "review_required": "是/否",
                    "confidence": "0到1之间的小数",
                    "reason": "一句话理由",
                }
            ]
        },
        "items": items,
    }
    return [
        {"role": "system", "content": system},
        {"role": "user", "content": json.dumps(user, ensure_ascii=False)},
    ]


def parse_json_object(content: str) -> dict[str, Any]:
    content = content.strip()
    try:
        return json.loads(content)
    except json.JSONDecodeError:
        start = content.find("{")
        end = content.rfind("}")
        if start >= 0 and end > start:
            return json.loads(content[start : end + 1])
        raise


def call_deepseek_batch(
    api_key: str,
    api_url: str,
    model: str,
    items: list[dict[str, str]],
    timeout: int,
    max_retries: int,
    max_tokens: int,
) -> dict[str, dict[str, Any]]:
    payload = {
        "model": model,
        "messages": make_deepseek_prompt(items),
        "temperature": 0.1,
        "max_tokens": max_tokens,
        "response_format": {"type": "json_object"},
    }
    data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
    }

    last_error = ""
    for attempt in range(1, max_retries + 1):
        req = urllib.request.Request(api_url, data=data, headers=headers, method="POST")
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                body = resp.read().decode("utf-8")
            response = json.loads(body)
            content = response["choices"][0]["message"]["content"]
            parsed = parse_json_object(content)
            results = parsed if isinstance(parsed, list) else parsed.get("results", [])
            out: dict[str, dict[str, Any]] = {}
            if not isinstance(results, list):
                raise ValueError("DeepSeek JSON missing list field: results")
            for item in results:
                if isinstance(item, dict) and item.get("id") is not None:
                    out[str(item["id"])] = normalize_deepseek_result(item)
            return out
        except (urllib.error.HTTPError, urllib.error.URLError, TimeoutError, AttributeError, KeyError, ValueError, json.JSONDecodeError) as exc:
            if isinstance(exc, urllib.error.HTTPError):
                try:
                    detail = exc.read().decode("utf-8", errors="replace")[:500]
                except Exception:
                    detail = ""
                last_error = f"HTTP {exc.code}: {detail}"
            else:
                last_error = repr(exc)
            wait = min(30, 2**attempt + random.random())
            print(f"DeepSeek batch failed (attempt {attempt}/{max_retries}): {last_error}", file=sys.stderr, flush=True)
            if attempt < max_retries:
                time.sleep(wait)

    raise RuntimeError(f"DeepSeek request failed after {max_retries} attempts: {last_error}")


def choose_final_risk(rule_risk_level: str, deepseek_risk: str) -> str:
    order = {"低": 1, "中": 2, "高": 3, "拒保或人工复核": 4}
    return rule_risk_level if order.get(rule_risk_level, 2) >= order.get(deepseek_risk, 2) else deepseek_risk


def format_duration(seconds: float | None) -> str:
    if seconds is None or seconds < 0:
        return "--:--"
    seconds = int(seconds)
    hours, remainder = divmod(seconds, 3600)
    minutes, secs = divmod(remainder, 60)
    if hours:
        return f"{hours:02d}:{minutes:02d}:{secs:02d}"
    return f"{minutes:02d}:{secs:02d}"


def progress_bar(done: int, total: int, width: int = 30) -> str:
    if total <= 0:
        return "[" + "=" * width + "]"
    filled = int(width * min(done, total) / total)
    return "[" + "=" * filled + "." * (width - filled) + "]"


def print_progress(
    *,
    done: int,
    total: int,
    batch_done: int,
    batch_total: int,
    started_at: float,
    cached_count: int,
    new_called: int,
    prefix: str = "Progress",
) -> None:
    elapsed = time.time() - started_at
    pct = (done / total * 100) if total else 100.0
    rate = done / elapsed if elapsed > 0 else 0
    eta = (total - done) / rate if rate > 0 else None
    print(
        f"{prefix} {progress_bar(done, total)} "
        f"{done}/{total} ({pct:5.1f}%) "
        f"batch {batch_done}/{batch_total} "
        f"elapsed {format_duration(elapsed)} eta {format_duration(eta)} "
        f"cached {cached_count} new {new_called}",
        flush=True,
    )


def build_base_rows(desc: pd.Series, hs_lookup: HSLookup) -> tuple[list[dict[str, Any]], list[int]]:
    rows: list[dict[str, Any]] = []
    needs_api: list[int] = []
    for idx, original in enumerate(desc.astype(str).tolist()):
        cleaned = clean_description(original)
        hs_codes = extract_hs_codes(original, hs_lookup.known_codes)
        first_code = hs_codes[0] if hs_codes else ""
        hs_big = hs_lookup.code_to_big.get(first_code, "")
        hs_small = hs_lookup.code_to_small.get(first_code, "")
        hits, rule_risk_level, excluded, rule_reason = rule_risk(cleaned, hs_big, hs_small)
        has_strong_rule = bool(hits) or bool(hs_big)
        source = "HS映射+规则" if hs_big and hits else "HS映射" if hs_big else "规则" if hits else "待DeepSeek"
        confidence = 0.78 if hs_big else 0.68 if hits else 0.45
        review_required = "是" if rule_risk_level in {"高", "拒保或人工复核"} or confidence < 0.6 else "否"
        row = {
            "原始描述": original,
            "清洗后描述": cleaned,
            "提取HSCode": ";".join(hs_codes),
            "海关大类": hs_big,
            "海关细类": hs_small,
            "DeepSeek货品名称": "",
            "DeepSeek分类": hs_big or "",
            "风险等级": rule_risk_level,
            "是否除外标的": "是" if excluded else "否",
            "是否人工复核": review_required,
            "置信度": confidence,
            "分类理由": rule_reason,
            "分类来源": source,
            "_rule_risk": rule_risk_level,
            "_rule_excluded": excluded,
            "_needs_api": not has_strong_rule,
        }
        rows.append(row)
        if row["_needs_api"]:
            needs_api.append(idx)
    return rows, needs_api


def apply_deepseek_results(
    rows: list[dict[str, Any]],
    indices: list[int],
    cache: dict[str, dict[str, Any]],
    args: argparse.Namespace,
) -> None:
    api_key = os.environ.get("DEEPSEEK_API_KEY", "").strip()
    pending = indices
    if args.force_api:
        pending = list(range(len(rows)))
    if args.sample_unmatched is not None and len(pending) > args.sample_unmatched:
        pending = pending[: args.sample_unmatched]

    uncached: list[int] = []
    for row_index in pending:
        row = rows[row_index]
        key = record_key(row["清洗后描述"] or row["原始描述"])
        cached = cache.get(key)
        if cached:
            merge_deepseek_result(row, cached, cached_result=True)
        else:
            uncached.append(row_index)

    rows_by_key: dict[str, list[int]] = {}
    unique_uncached: list[int] = []
    for row_index in uncached:
        row = rows[row_index]
        key = record_key(row["清洗后描述"] or row["原始描述"])
        if key not in rows_by_key:
            rows_by_key[key] = []
            unique_uncached.append(row_index)
        rows_by_key[key].append(row_index)
    duplicate_uncached = len(uncached) - len(unique_uncached)

    print(
        f"DeepSeek candidates: {len(pending)}; cached: {len(pending) - len(uncached)}; "
        f"duplicate pending: {duplicate_uncached}; unique to call: {len(unique_uncached)}",
        flush=True,
    )
    candidate_count = len(pending)
    cached_count = candidate_count - len(uncached) + duplicate_uncached
    if args.skip_api:
        print("Skipping new DeepSeek API calls because --skip-api was set.", flush=True)
        return
    if not api_key:
        print(
            "DEEPSEEK_API_KEY is not set; used cache plus rules only. Set the env var to call DeepSeek.",
            file=sys.stderr,
            flush=True,
        )
        return

    pending = unique_uncached
    total_to_process = len(pending)
    total_batches = (total_to_process + args.api_batch_size - 1) // args.api_batch_size if total_to_process else 0
    started_at = time.time()
    completed_items = 0
    new_called = 0

    if total_to_process == 0:
        print_progress(
            done=0,
            total=0,
            batch_done=0,
            batch_total=0,
            started_at=started_at,
            cached_count=max(cached_count, 0),
            new_called=0,
            prefix="DeepSeek",
        )
        return

    if args.workers > 1:
        work_batches: list[tuple[int, list[int], list[dict[str, str]], dict[str, str]]] = []
        for start in range(0, len(pending), args.api_batch_size):
            batch_number = start // args.api_batch_size + 1
            chunk_indices = pending[start : start + args.api_batch_size]
            request_items: list[dict[str, str]] = []
            key_by_item_id: dict[str, str] = {}

            for row_index in chunk_indices:
                row = rows[row_index]
                key = record_key(row["清洗后描述"] or row["原始描述"])
                cached = cache.get(key)
                if cached:
                    merge_deepseek_result(row, cached, cached_result=True)
                    continue
                item_id = str(row_index)
                key_by_item_id[item_id] = key
                request_items.append(
                    {
                        "id": item_id,
                        "description": row["清洗后描述"] or row["原始描述"],
                        "hs_code": row["提取HSCode"],
                        "customs_category": row["海关大类"],
                        "customs_subcategory": row["海关细类"],
                    }
                )

            newly_cached_in_batch = len(chunk_indices) - len(request_items)
            if newly_cached_in_batch:
                cached_count += newly_cached_in_batch
                completed_items += newly_cached_in_batch
            if request_items:
                work_batches.append((batch_number, chunk_indices, request_items, key_by_item_id))

        print(
            f"Submitting {len(work_batches)} DeepSeek batches with {args.workers} workers.",
            flush=True,
        )
        completed_batches = 0
        next_batch_index = 0
        futures: dict[Any, tuple[int, list[int], list[dict[str, str]], dict[str, str]]] = {}

        def submit_next_batch(executor: ThreadPoolExecutor) -> None:
            nonlocal next_batch_index
            if next_batch_index >= len(work_batches):
                return
            batch_number, chunk_indices, request_items, key_by_item_id = work_batches[next_batch_index]
            next_batch_index += 1
            future = executor.submit(
                call_deepseek_batch,
                api_key=api_key,
                api_url=args.api_url,
                model=args.model,
                items=request_items,
                timeout=args.timeout,
                max_retries=args.max_retries,
                max_tokens=args.max_tokens,
            )
            futures[future] = (batch_number, chunk_indices, request_items, key_by_item_id)
            print(f"Started DeepSeek batch {batch_number}/{total_batches}", flush=True)

        with ThreadPoolExecutor(max_workers=max(args.workers, 1)) as executor:
            for _ in range(min(max(args.workers, 1), len(work_batches))):
                submit_next_batch(executor)

            while futures:
                done, _ = wait(futures.keys(), return_when=FIRST_COMPLETED)
                for future in done:
                    batch_number, chunk_indices, request_items, key_by_item_id = futures.pop(future)
                    try:
                        results = future.result()
                    except Exception as exc:
                        print(
                            f"DeepSeek batch {batch_number}/{total_batches} failed after retries; "
                            f"using fallback for this batch: {exc}",
                            file=sys.stderr,
                            flush=True,
                        )
                        results = {item["id"]: FALLBACK_DEEPSEEK_RESULT for item in request_items}

                    print(f"Finished DeepSeek batch {batch_number}/{total_batches}", flush=True)
                    for item in request_items:
                        row_index = int(item["id"])
                        key = key_by_item_id[item["id"]]
                        result = results.get(item["id"], FALLBACK_DEEPSEEK_RESULT)
                        cache[key] = result
                        append_cache(args.cache, key, rows[row_index]["清洗后描述"] or rows[row_index]["原始描述"], result)
                        for target_row_index in rows_by_key.get(key, [row_index]):
                            merge_deepseek_result(rows[target_row_index], result, cached_result=False)

                    completed_batches += 1
                    completed_items += len(request_items)
                    new_called += len(request_items)
                    should_print_progress = (
                        completed_batches % max(args.progress_every, 1) == 0
                        or completed_items >= total_to_process
                    )
                    if should_print_progress:
                        print_progress(
                            done=completed_items,
                            total=total_to_process,
                            batch_done=completed_batches,
                            batch_total=total_batches,
                            started_at=started_at,
                            cached_count=max(cached_count, 0),
                            new_called=new_called,
                            prefix="DeepSeek",
                        )
                    if args.checkpoint_summary_every > 0 and completed_batches % args.checkpoint_summary_every == 0:
                        print(
                            f"Checkpoint: processed {completed_items} rows; called {new_called} new API rows; "
                            f"cache file updated at {args.cache}",
                            flush=True,
                        )
                    submit_next_batch(executor)
        return

    for start in range(0, len(pending), args.api_batch_size):
        batch_number = start // args.api_batch_size + 1
        chunk_indices = pending[start : start + args.api_batch_size]
        request_items: list[dict[str, str]] = []
        key_by_item_id: dict[str, str] = {}

        for row_index in chunk_indices:
            row = rows[row_index]
            key = record_key(row["清洗后描述"] or row["原始描述"])
            cached = cache.get(key)
            if cached:
                merge_deepseek_result(row, cached, cached_result=True)
                continue
            item_id = str(row_index)
            key_by_item_id[item_id] = key
            request_items.append(
                {
                    "id": item_id,
                    "description": row["清洗后描述"] or row["原始描述"],
                    "hs_code": row["提取HSCode"],
                    "customs_category": row["海关大类"],
                    "customs_subcategory": row["海关细类"],
                }
            )

        newly_cached_in_batch = len(chunk_indices) - len(request_items)
        if newly_cached_in_batch:
            cached_count += newly_cached_in_batch

        if not request_items:
            completed_items += len(chunk_indices)
            if batch_number % max(args.progress_every, 1) == 0 or completed_items >= total_to_process:
                print_progress(
                    done=completed_items,
                    total=total_to_process,
                    batch_done=batch_number,
                    batch_total=total_batches,
                    started_at=started_at,
                    cached_count=max(cached_count, 0),
                    new_called=new_called,
                    prefix="DeepSeek",
                )
            continue

        print(
            f"Calling DeepSeek batch {batch_number}/{total_batches}: "
            f"rows {start + 1}-{start + len(chunk_indices)} / {total_to_process}",
            flush=True,
        )
        results = call_deepseek_batch(
            api_key=api_key,
            api_url=args.api_url,
            model=args.model,
            items=request_items,
            timeout=args.timeout,
            max_retries=args.max_retries,
            max_tokens=args.max_tokens,
        )
        for item in request_items:
            row_index = int(item["id"])
            key = key_by_item_id[item["id"]]
            result = results.get(item["id"], FALLBACK_DEEPSEEK_RESULT)
            cache[key] = result
            append_cache(args.cache, key, rows[row_index]["清洗后描述"] or rows[row_index]["原始描述"], result)
            for target_row_index in rows_by_key.get(key, [row_index]):
                merge_deepseek_result(rows[target_row_index], result, cached_result=False)
        completed_items += len(chunk_indices)
        new_called += len(request_items)

        should_print_progress = (
            batch_number % max(args.progress_every, 1) == 0
            or completed_items >= total_to_process
        )
        if should_print_progress:
            print_progress(
                done=completed_items,
                total=total_to_process,
                batch_done=batch_number,
                batch_total=total_batches,
                started_at=started_at,
                cached_count=max(cached_count, 0),
                new_called=new_called,
                prefix="DeepSeek",
            )
        if args.checkpoint_summary_every > 0 and batch_number % args.checkpoint_summary_every == 0:
            print(
                f"Checkpoint: processed {completed_items} rows; called {new_called} new API rows; "
                f"cache file updated at {args.cache}",
                flush=True,
            )


def merge_deepseek_result(row: dict[str, Any], deepseek: dict[str, Any], cached_result: bool) -> None:
    result = normalize_deepseek_result(deepseek)
    final_risk = choose_final_risk(row["_rule_risk"], result["risk_level"])
    final_excluded = row["_rule_excluded"] or result["excluded_flag"] == "是" or final_risk == "拒保或人工复核"
    review_required = result["review_required"] == "是" or final_risk in {"高", "拒保或人工复核"} or result["confidence"] < 0.6

    row["DeepSeek货品名称"] = result["cargo_name"]
    row["DeepSeek分类"] = result["category"] or row["DeepSeek分类"]
    row["风险等级"] = final_risk
    row["是否除外标的"] = "是" if final_excluded else "否"
    row["是否人工复核"] = "是" if review_required else "否"
    row["置信度"] = max(float(row["置信度"]), result["confidence"])
    row["分类理由"] = result["reason"] or row["分类理由"]
    source = row["分类来源"]
    api_source = "DeepSeek缓存" if cached_result else "DeepSeek"
    row["分类来源"] = f"{source}+{api_source}" if source and source != "待DeepSeek" else api_source


def finalize_rows(rows: list[dict[str, Any]]) -> pd.DataFrame:
    clean_rows = []
    for row in rows:
        item = {col: row.get(col, "") for col in RESULT_COLUMNS}
        if not item["DeepSeek分类"]:
            item["DeepSeek分类"] = item["海关大类"] or "未明确分类"
        clean_rows.append(item)
    return pd.DataFrame(clean_rows, columns=RESULT_COLUMNS)


def write_excel(df: pd.DataFrame, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="分类结果", index=False)
        workbook = writer.book
        sheet = writer.sheets["分类结果"]
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        widths = {
            "A": 42,
            "B": 42,
            "C": 15,
            "D": 32,
            "E": 32,
            "F": 24,
            "G": 24,
            "H": 16,
            "I": 14,
            "J": 14,
            "K": 10,
            "L": 48,
            "M": 18,
        }
        for col, width in widths.items():
            sheet.column_dimensions[col].width = width
        for cell in sheet[1]:
            font = copy(cell.font)
            font.bold = True
            cell.font = font
            alignment = copy(cell.alignment)
            alignment.wrap_text = True
            alignment.vertical = "center"
            cell.alignment = alignment
        for row in sheet.iter_rows(min_row=2, max_row=min(sheet.max_row, 2000)):
            for cell in row:
                alignment = copy(cell.alignment)
                alignment.wrap_text = True
                alignment.vertical = "top"
                cell.alignment = alignment

        summary = workbook.create_sheet("汇总")
        summary_rows = build_summary_rows(df)
        for row_idx, row_values in enumerate(summary_rows, 1):
            for col_idx, value in enumerate(row_values, 1):
                summary.cell(row=row_idx, column=col_idx, value=value)
        summary.column_dimensions["A"].width = 28
        summary.column_dimensions["B"].width = 18
        summary.column_dimensions["C"].width = 18
        for cell in summary[1]:
            font = copy(cell.font)
            font.bold = True
            cell.font = font


def build_summary_rows(df: pd.DataFrame) -> list[list[Any]]:
    rows: list[list[Any]] = [
        ["指标", "数值", "说明"],
        ["总行数", len(df), "应与原始货物描述行数一致"],
        ["提取到HSCode行数", int(df["提取HSCode"].astype(str).ne("").sum()), ""],
        ["海关表成功匹配行数", int(df["海关大类"].astype(str).ne("").sum()), ""],
        ["除外标的/疑似除外行数", int(df["是否除外标的"].eq("是").sum()), ""],
        ["人工复核行数", int(df["是否人工复核"].eq("是").sum()), ""],
        ["平均置信度", round(pd.to_numeric(df["置信度"], errors="coerce").mean(), 3), ""],
        [],
        ["风险等级分布", "数量", "占比"],
    ]
    for risk, count in df["风险等级"].value_counts(dropna=False).items():
        rows.append([risk, int(count), round(count / len(df), 4) if len(df) else 0])
    rows.extend([[], ["分类来源分布", "数量", "占比"]])
    for source, count in df["分类来源"].value_counts(dropna=False).head(20).items():
        rows.append([source, int(count), round(count / len(df), 4) if len(df) else 0])
    return rows


def write_summary_text(df: pd.DataFrame, summary_path: Path, source_rows: int) -> None:
    lines = [
        "货物分类汇总",
        "=" * 40,
        f"原始数据行数: {source_rows}",
        f"输出结果行数: {len(df)}",
        f"提取到HSCode行数: {int(df['提取HSCode'].astype(str).ne('').sum())}",
        f"海关表成功匹配行数: {int(df['海关大类'].astype(str).ne('').sum())}",
        f"除外标的/疑似除外行数: {int(df['是否除外标的'].eq('是').sum())}",
        f"人工复核行数: {int(df['是否人工复核'].eq('是').sum())}",
        f"平均置信度: {round(pd.to_numeric(df['置信度'], errors='coerce').mean(), 3)}",
        "",
        "风险等级分布:",
        df["风险等级"].value_counts(dropna=False).to_string(),
        "",
        "分类来源分布:",
        df["分类来源"].value_counts(dropna=False).head(30).to_string(),
    ]
    summary_path.write_text("\n".join(lines), encoding="utf-8")


def main() -> int:
    args = parse_args()
    for path in [args.input, args.shcode, args.excluded]:
        if not path.exists():
            raise FileNotFoundError(path)

    desc_df = pd.read_excel(args.input)
    if desc_df.empty:
        raise ValueError("货物描述表为空")
    desc_col = desc_df.columns[0]
    desc_series = desc_df[desc_col].dropna().astype(str)
    source_rows = len(desc_series)
    if args.offset:
        desc_series = desc_series.iloc[args.offset :]
    if args.limit is not None:
        desc_series = desc_series.iloc[: args.limit]

    print(f"Loaded {len(desc_series)} descriptions from {source_rows} source rows.")
    hs_lookup = build_hs_lookup(args.shcode)
    excluded_catalog = load_excluded_catalog(args.excluded)
    print(f"Loaded {len(excluded_catalog)} excluded-catalog lines.")
    rows, needs_api = build_base_rows(desc_series, hs_lookup)
    print(f"HS/rule pass complete. Need DeepSeek: {len(needs_api)}")

    cache = load_cache(args.cache, retry_fallback_cache=args.retry_fallback_cache)
    print(f"Loaded DeepSeek cache entries: {len(cache)}")
    apply_deepseek_results(rows, needs_api, cache, args)

    df = finalize_rows(rows)
    write_excel(df, args.output)
    write_summary_text(df, args.summary, source_rows if args.limit is None and args.offset == 0 else len(desc_series))

    print(f"Wrote Excel: {args.output}")
    print(f"Wrote summary: {args.summary}")
    print(f"Rows: {len(df)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
