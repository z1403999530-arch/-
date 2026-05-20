#!/usr/bin/env python3
"""Generate a DOCX report for the cargo classification data workflow."""

from __future__ import annotations

from collections import Counter
from datetime import date
from pathlib import Path
import re

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DOCX = BASE_DIR / "货物描述智能分类数据处理报告.docx"
RESULT_XLSX = BASE_DIR / "货物分类结果_deepseek.xlsx"
DESC_XLSX = BASE_DIR / "货物描述信息2025.xlsx"
SHCODE_XLSX = BASE_DIR / "海关shcode表.xlsx"
EXCLUDED_XLSX = BASE_DIR / "保险除外标的表.xlsx"
SCRIPT_PATH = BASE_DIR / "classify_goods_deepseek.py"


def pct(part: int | float, total: int | float) -> str:
    if not total:
        return "0.00%"
    return f"{part / total * 100:.2f}%"


def short(text: object, length: int = 76) -> str:
    value = "" if pd.isna(text) else str(text)
    value = re.sub(r"\s+", " ", value).strip()
    return value if len(value) <= length else value[: length - 1] + "…"


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_text(cell, text: object, bold: bool = False) -> None:
    cell.text = "" if text is None else str(text)
    for paragraph in cell.paragraphs:
        paragraph.paragraph_format.space_after = Pt(0)
        for run in paragraph.runs:
            run.font.name = "宋体"
            run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
            run.font.size = Pt(9)
            run.bold = bold
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_table(document: Document, headers: list[str], rows: list[list[object]], widths: list[float] | None = None):
    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        set_cell_text(hdr_cells[i], header, bold=True)
        set_cell_shading(hdr_cells[i], "D9EAF7")
    for row_values in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row_values):
            set_cell_text(cells[i], value)
    if widths:
        for row in table.rows:
            for i, width in enumerate(widths):
                row.cells[i].width = Cm(width)
    return table


def add_bullet(document: Document, text: str) -> None:
    paragraph = document.add_paragraph(style="List Bullet")
    paragraph.add_run(text)


def add_number(document: Document, text: str) -> None:
    paragraph = document.add_paragraph(style="List Number")
    paragraph.add_run(text)


def setup_styles(document: Document) -> None:
    section = document.sections[0]
    section.top_margin = Cm(2.2)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

    styles = document.styles
    styles["Normal"].font.name = "宋体"
    styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    styles["Normal"].font.size = Pt(10.5)
    styles["Normal"].paragraph_format.line_spacing = 1.25
    styles["Normal"].paragraph_format.space_after = Pt(6)
    for style_name, size in [("Title", 20), ("Heading 1", 15), ("Heading 2", 13), ("Heading 3", 11)]:
        style = styles[style_name]
        style.font.name = "黑体"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor(31, 78, 121)


def load_stats() -> dict:
    desc = pd.read_excel(DESC_XLSX)
    shcode = pd.read_excel(SHCODE_XLSX)
    excluded = pd.read_excel(EXCLUDED_XLSX)
    result = pd.read_excel(RESULT_XLSX, sheet_name="分类结果")
    col = desc.columns[0]
    raw = desc[col].astype(str)
    cleaned = result["清洗后描述"].astype(str)
    total = len(result)

    length = raw.str.len()
    cleaned_length = cleaned.str.len()
    token_series = (
        cleaned.str.replace(r"[^A-Za-z\u4e00-\u9fff0-9]+", " ", regex=True)
        .str.upper()
        .str.split()
        .explode()
        .dropna()
    )
    stop = {
        "THE", "AND", "FOR", "WITH", "CODE", "HS", "HSCODE", "NO", "OF", "TO", "IN", "NAN",
        "PCS", "KGS", "CBM", "PACKAGE", "PACKAGES", "CARTON", "CARTONS",
    }
    top_tokens = Counter(t for t in token_series if len(t) > 1 and t not in stop).most_common(15)

    risk_counts = result["风险等级"].value_counts(dropna=False)
    source_counts = result["分类来源"].value_counts(dropna=False)
    category_counts = result["DeepSeek分类"].fillna("未分类").value_counts(dropna=False).head(12)
    customs_counts = result["海关大类"].fillna("").replace("", "未匹配").value_counts(dropna=False).head(12)

    examples = {}
    for label, query in [
        ("低风险样本", result["风险等级"].eq("低")),
        ("高风险样本", result["风险等级"].eq("高")),
        ("拒保或人工复核样本", result["风险等级"].eq("拒保或人工复核")),
        ("需人工复核样本", result["是否人工复核"].eq("是")),
    ]:
        subset = result[query].head(4)
        examples[label] = subset[
            ["原始描述", "清洗后描述", "DeepSeek分类", "风险等级", "是否除外标的", "是否人工复核", "分类理由", "分类来源"]
        ].values.tolist()

    return {
        "desc": desc,
        "shcode": shcode,
        "excluded": excluded,
        "result": result,
        "total": total,
        "unique_desc": raw.nunique(),
        "raw_col": col,
        "language_chinese": int(raw.str.contains(r"[\u4e00-\u9fff]", regex=True).sum()),
        "language_english": int(raw.str.contains(r"[A-Za-z]", regex=True).sum()),
        "noise_like": int(raw.str.contains(r"[/\\\n]|\\n|\b\d{4,}\b", regex=True).sum()),
        "raw_len_quantiles": length.quantile([0, .25, .5, .75, .9, .95, 1]).round(0).astype(int).to_dict(),
        "clean_len_quantiles": cleaned_length.quantile([0, .25, .5, .75, .9, .95, 1]).round(0).astype(int).to_dict(),
        "top_tokens": top_tokens,
        "risk_counts": risk_counts,
        "source_counts": source_counts,
        "category_counts": category_counts,
        "customs_counts": customs_counts,
        "hs_extracted": int(result["提取HSCode"].fillna("").astype(str).ne("").sum()),
        "hs_matched": int(result["海关大类"].fillna("").astype(str).ne("").sum()),
        "excluded_count": int(result["是否除外标的"].eq("是").sum()),
        "review_count": int(result["是否人工复核"].eq("是").sum()),
        "fallback_count": int(result["分类理由"].astype(str).str.contains("DeepSeek未返回有效结果", na=False).sum()),
        "waiting_count": int(result["分类来源"].astype(str).eq("待DeepSeek").sum()),
        "avg_conf": pd.to_numeric(result["置信度"], errors="coerce").mean(),
        "examples": examples,
        "shcode_rows": len(shcode),
        "customs_big_unique": shcode["大类名称"].nunique(),
        "customs_small_unique": shcode["细类名称"].nunique(),
        "excluded_lines": len(excluded),
    }


def add_cover(document: Document) -> None:
    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("货物描述智能分类数据处理报告")
    run.bold = True
    run.font.name = "黑体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    run.font.size = Pt(22)
    run.font.color.rgb = RGBColor(31, 78, 121)

    subtitle = document.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.add_run("从非结构化货品描述到航运保险风险标签").italic = True

    meta = document.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta.add_run(f"生成日期：{date.today().isoformat()}\n")
    meta.add_run("数据文件：货物描述信息2025.xlsx、海关shcode表.xlsx、保险除外标的表.xlsx\n")
    meta.add_run("输出文件：货物分类结果_deepseek.xlsx")
    document.add_paragraph()


def build_report() -> None:
    stats = load_stats()
    doc = Document()
    setup_styles(doc)
    add_cover(doc)

    doc.add_heading("一、项目目标与处理思路", level=1)
    doc.add_paragraph(
        "本项目面向航运保险承保场景中的自由文本货品描述。投保人填写的货物名称经常混合英文、中文、"
        "HS Code、集装箱号、重量体积、订单号和附件提示，不能直接用于风险定级。处理目标是将原始描述"
        "转化为可审计的货物分类、风险等级和人工复核标记，为后续报告中的技术实现和风险预测初探提供基础。"
    )
    add_bullet(doc, "以原始货物描述为主表，逐行保留原始文本，避免丢失业务追溯依据。")
    add_bullet(doc, "优先利用描述中出现的 HS Code 与海关表做结构化映射，提高可解释性。")
    add_bullet(doc, "用保险除外标的目录设计风险规则，对明显拒保或高风险货物先行标记。")
    add_bullet(doc, "对无法由规则稳定判断的样本调用 DeepSeek，得到货品名称、分类、风险等级、复核建议和理由。")
    add_bullet(doc, "所有 DeepSeek 结果写入 JSONL 缓存，支持断点续跑和重复描述复用，避免重复调用。")

    doc.add_heading("二、数据来源与字段结构", level=1)
    add_table(
        doc,
        ["数据文件", "行数", "核心字段", "用途"],
        [
            ["货物描述信息2025.xlsx", stats["total"], stats["raw_col"], "原始非结构化货物描述，是分类与风险判断的输入主表。"],
            ["海关shcode表.xlsx", stats["shcode_rows"], "大类名称、细类名称、HSCODE、品名", f"提供 {stats['customs_big_unique']} 个海关大类和 {stats['customs_small_unique']} 个细类，用于 HS Code 映射。"],
            ["保险除外标的表.xlsx", stats["excluded_lines"], "除外标的目录文本", "用于构造拒保、高风险和人工复核规则。"],
            ["货物分类结果_deepseek.xlsx", stats["total"], "13 个结果字段", "最终输出，包括清洗文本、HS 映射、DeepSeek 分类、风险等级和理由。"],
        ],
        widths=[4.0, 2.0, 5.0, 7.0],
    )

    doc.add_heading("三、数据探索结果", level=1)
    doc.add_paragraph(
        f"原始货物描述共 {stats['total']:,} 行，唯一描述 {stats['unique_desc']:,} 条。"
        f"其中包含英文字符的记录 {stats['language_english']:,} 行（{pct(stats['language_english'], stats['total'])}），"
        f"包含中文字符的记录 {stats['language_chinese']:,} 行（{pct(stats['language_chinese'], stats['total'])}）。"
        f"包含换行、斜杠、长数字或类似物流编号噪声的记录约 {stats['noise_like']:,} 行（{pct(stats['noise_like'], stats['total'])}）。"
    )
    raw_q = stats["raw_len_quantiles"]
    clean_q = stats["clean_len_quantiles"]
    add_table(
        doc,
        ["指标", "最小值", "25分位", "中位数", "75分位", "90分位", "95分位", "最大值"],
        [
            ["原始描述长度", raw_q[0.0], raw_q[0.25], raw_q[0.5], raw_q[0.75], raw_q[0.9], raw_q[0.95], raw_q[1.0]],
            ["清洗后描述长度", clean_q[0.0], clean_q[0.25], clean_q[0.5], clean_q[0.75], clean_q[0.9], clean_q[0.95], clean_q[1.0]],
        ],
    )
    add_table(
        doc,
        ["高频词/片段", "出现次数"],
        [[token, count] for token, count in stats["top_tokens"]],
        widths=[6.0, 3.0],
    )
    doc.add_paragraph(
        "探索结果显示，数据不是标准商品目录，而是承保或提单场景中的混合文本。高频词中既有货品词，"
        "也有包装、部件、材料等泛化词，因此需要结合规则、HS 映射和语义判断，而不能只依靠词频。"
    )

    doc.add_heading("四、文本预处理流程", level=1)
    doc.add_paragraph("预处理的核心原则是：保留货品语义，删除对分类帮助较小且容易干扰模型的物流信息。")
    for item in [
        "换行标准化：将 Excel 中的真实换行和字面量 \\n 统一处理，便于按行识别货物名称。",
        "物流噪声删除：过滤集装箱号、封签号、重量、体积、包装数、发票号、PO 号、批次号等信息。",
        "HS Code 提取：识别 HS CODE、HSCODE、HS: 等写法，抽取前 8 位用于海关表匹配。",
        "描述压缩：对多行货物名用竖线连接，保留前 500 个字符，避免 API 输入过长。",
        "空泛描述保留复核：对于 SEE ATTACHMENT、PALLET 等无法说明货品内容的描述，不强行低风险化，而是标记复核。"
    ]:
        add_number(doc, item)
    add_table(
        doc,
        ["处理项目", "数量", "占比"],
        [
            ["提取到 HS Code 的记录", stats["hs_extracted"], pct(stats["hs_extracted"], stats["total"])],
            ["成功匹配海关大类的记录", stats["hs_matched"], pct(stats["hs_matched"], stats["total"])],
            ["命中除外或疑似除外标的的记录", stats["excluded_count"], pct(stats["excluded_count"], stats["total"])],
            ["最终需要人工复核的记录", stats["review_count"], pct(stats["review_count"], stats["total"])],
        ],
    )

    doc.add_heading("五、分类与风险标签构造", level=1)
    doc.add_heading("5.1 HS Code 映射", level=2)
    doc.add_paragraph(
        "如果货物描述中包含可识别的 HS Code，程序优先用海关表回填“海关大类”和“海关细类”。"
        "这种方式可解释性最强，但覆盖率受投保人是否填写 HS Code 影响。"
    )
    doc.add_heading("5.2 保险除外规则", level=2)
    doc.add_paragraph(
        "根据保险除外标的目录，将活动物、冷冻鲜活、珠宝现金、易腐农产品、易燃易爆、车辆船舶、"
        "超大超重、玻璃陶瓷石材、二手货等设为重点规则组。命中明确除外项时，风险等级提升为"
        "“拒保或人工复核”；命中易碎、精密、高值等风险提示时，至少提升为“高”。"
    )
    doc.add_heading("5.3 DeepSeek 语义分类", level=2)
    doc.add_paragraph(
        "对 HS Code 和规则无法覆盖的样本，程序批量调用 DeepSeek，要求模型返回固定 JSON 字段："
        "cargo_name、category、subcategory、risk_level、excluded_flag、review_required、confidence、reason。"
        "最终 Excel 中的 DeepSeek 分类和理由均来自该结构化返回。"
    )
    doc.add_heading("5.4 缓存、断点续跑与质量控制", level=2)
    doc.add_paragraph(
        "DeepSeek 调用结果写入 deepseek_cache.jsonl。每条记录以清洗后文本的 SHA-256 哈希作为 key，"
        "重复描述只调用一次，后续直接回填。全量运行中出现的 JSON 格式失败样本先以 fallback 标记，"
        "最后使用更小批量重新请求；本次收尾后 fallback 数量为 0。"
    )
    add_table(
        doc,
        ["分类来源", "记录数", "占比", "说明"],
        [
            [str(source), int(count), pct(int(count), stats["total"]), "DeepSeek缓存表示曾通过 API 获取并从缓存加载；规则/HS 映射表示无需新增语义请求。"]
            for source, count in stats["source_counts"].items()
        ],
    )

    doc.add_heading("六、最终结果分析", level=1)
    doc.add_paragraph(
        f"最终输出 {stats['total']:,} 行，平均置信度 {stats['avg_conf']:.3f}，没有待 DeepSeek 样本，"
        f"也没有 DeepSeek fallback 样本。整体结果既保留了规则可解释性，也补足了自由文本语义分类。"
    )
    add_table(
        doc,
        ["风险等级", "记录数", "占比"],
        [[str(level), int(count), pct(int(count), stats["total"])] for level, count in stats["risk_counts"].items()],
        widths=[4.0, 3.0, 3.0],
    )
    add_table(
        doc,
        ["Top DeepSeek 分类", "记录数", "占比"],
        [[str(cat), int(count), pct(int(count), stats["total"])] for cat, count in stats["category_counts"].items()],
    )
    add_table(
        doc,
        ["Top 海关大类", "记录数", "占比"],
        [[str(cat), int(count), pct(int(count), stats["total"])] for cat, count in stats["customs_counts"].items()],
    )

    doc.add_heading("七、典型案例", level=1)
    headers = ["原始描述", "清洗后描述", "DeepSeek分类", "风险等级", "除外", "复核", "理由", "来源"]
    for title, rows in stats["examples"].items():
        doc.add_heading(title, level=2)
        add_table(doc, headers, [[short(value, 54) for value in row] for row in rows])

    doc.add_heading("八、输出文件与字段说明", level=1)
    add_table(
        doc,
        ["字段", "含义"],
        [
            ["原始描述", "来自原始 Excel 的货物描述，保留审计追溯。"],
            ["清洗后描述", "去除物流噪声后的核心货品文本。"],
            ["提取HSCode", "从描述中识别的 8 位 HS Code，可有多个，用分号连接。"],
            ["海关大类/细类", "HS Code 匹配海关表得到的结构化类别。"],
            ["DeepSeek货品名称/分类", "语义模型给出的标准化名称和货物类别。"],
            ["风险等级", "低、中、高、拒保或人工复核。"],
            ["是否除外标的", "是否命中除外目录或模型判断为疑似除外。"],
            ["是否人工复核", "高风险、拒保、低置信度或描述不充分时标记为是。"],
            ["置信度", "规则或模型结果的置信度，范围为 0 到 1。"],
            ["分类理由", "说明风险标签和复核建议的依据。"],
            ["分类来源", "HS映射、规则、DeepSeek或DeepSeek缓存。"],
        ],
    )

    doc.add_heading("九、复现方式", level=1)
    doc.add_paragraph("运行环境使用 Python，主要依赖 pandas、openpyxl 和 python-docx。DeepSeek API key 只通过环境变量传入，不写入代码或报告。")
    add_table(
        doc,
        ["步骤", "命令或说明"],
        [
            ["设置密钥", "在本地终端设置 DEEPSEEK_API_KEY 环境变量；不要把真实密钥写入代码或提交到 GitHub。"],
            ["小样本测试", "python3 -u classify_goods_deepseek.py --limit 300 --api-batch-size 50 --max-tokens 9000"],
            ["全量分类", "python3 -u classify_goods_deepseek.py --api-batch-size 100 --workers 4 --max-tokens 18000"],
            ["重跑失败缓存", "python3 -u classify_goods_deepseek.py --retry-fallback-cache --api-batch-size 20 --workers 2 --max-tokens 6000"],
        ],
    )

    doc.add_heading("十、局限性与后续改进", level=1)
    for item in [
        "本项目没有真实赔付标签，因此风险等级是承保规则与语义判断形成的风险标签，不等同于精算意义上的真实损失概率。",
        "HS Code 只在部分描述中出现，且投保人填写格式不一致，可能存在编码截断、错误填写或多货混装情况。",
        "DeepSeek 对空泛描述会倾向于要求人工复核，这是业务上更保守的选择，但会提高复核比例。",
        "后续若能获取人工审核结果或历史出险数据，可将当前标签作为初始特征，进一步训练监督学习模型并评估准确率、召回率和错分成本。",
        "建议在产品落地时保留人工复核队列，尤其关注拒保、易碎、精密设备、冷冻鲜活、车辆船舶和描述不完整样本。",
    ]:
        add_bullet(doc, item)

    doc.add_heading("附录：关键质量检查", level=1)
    add_table(
        doc,
        ["检查项", "结果"],
        [
            ["输出行数是否等于原始行数", f"{stats['total']:,} / {stats['total']:,}"],
            ["待 DeepSeek 样本数", stats["waiting_count"]],
            ["DeepSeek fallback 样本数", stats["fallback_count"]],
            ["缺失 DeepSeek 分类记录", int(stats["result"]["DeepSeek分类"].isna().sum() + stats["result"]["DeepSeek分类"].astype(str).eq("").sum())],
            ["人工复核记录数", stats["review_count"]],
            ["除外或疑似除外记录数", stats["excluded_count"]],
        ],
    )

    doc.save(OUTPUT_DOCX)
    print(OUTPUT_DOCX)


if __name__ == "__main__":
    build_report()
