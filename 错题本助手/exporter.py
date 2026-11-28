# -*- coding: utf-8 -*-
"""把当天的错题整理成一份 Word 文档（图片直接嵌在文档里，拖进飞书就能看）。"""

from datetime import date, datetime
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

import store

FONT = "微软雅黑"
GRAY = RGBColor(0x7A, 0x7A, 0x7A)
DARK = RGBColor(0x1F, 0x2A, 0x37)
ACCENT = RGBColor(0x2B, 0x6C, 0xB0)

MAX_W_CM = 14.0     # 图片最大宽度
MAX_H_CM = 12.0     # 图片最大高度：一页放得下两道题


# ------------------------------------------------------------------ 排版小工具
def _font(run, size=10.5, bold=False, color=None, name=FONT):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), name)
    rfonts.set(qn("w:ascii"), name)
    rfonts.set(qn("w:hAnsi"), name)


def _para(doc, space_before=0, space_after=4, align=None, line=1.25):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line
    if align is not None:
        p.alignment = align
    return p


def _text(doc, text, size=10.5, bold=False, color=None, align=None,
          before=0, after=4, keep=False):
    p = _para(doc, before, after, align)
    run = p.add_run(text)
    _font(run, size, bold, color)
    if keep:
        p.paragraph_format.keep_with_next = True   # 标题不跟图片分家
    return p


def _hline(doc, color="D9D9D9", size=6, before=6, after=6, keep=False):
    """一条浅灰分隔线。"""
    p = _para(doc, before, after)
    if keep:
        p.paragraph_format.keep_with_next = True
    ppr = p._p.get_or_add_pPr()
    pdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    pdr.append(bottom)
    ppr.append(pdr)


def _write_line(doc, count=1, before=1, after=6):
    """给学生留的空白手写横线。"""
    for _ in range(count):
        p = _para(doc, before, after)
        r = p.add_run(" ")
        r.font.size = Pt(6)          # 空白行本身压扁，只留书写高度
        ppr = p._p.get_or_add_pPr()
        pdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "4")
        bottom.set(qn("w:space"), "1")
        bottom.set(qn("w:color"), "BFBFBF")
        pdr.append(bottom)
        ppr.append(pdr)


def _add_picture(doc, img_path: Path, max_w_cm=None, max_h_cm=None):
    from PIL import Image

    try:
        with Image.open(img_path) as im:
            w_px, h_px = im.size
        ratio = w_px / h_px if h_px else 1.0
        w_cm = max_w_cm or MAX_W_CM
        h_cm = max_h_cm or MAX_H_CM
        if w_cm / ratio <= h_cm:
            h_cm = w_cm / ratio
        else:
            w_cm = h_cm * ratio
        p = _para(doc, 2, 6, WD_ALIGN_PARAGRAPH.CENTER, 1.0)
        p.add_run().add_picture(str(img_path), width=Cm(w_cm))
    except Exception as exc:
        _text(doc, f"[图片读取失败：{img_path.name} —— {exc}]",
              9, color=RGBColor(0xC0, 0x00, 0x00))


def _table(doc, rows, header=None):
    ncol = len(rows[0])
    table = doc.add_table(rows=0, cols=ncol)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    if header:
        cell = table.add_row().cells[0]
        cell.text = ""
        p = cell.paragraphs[0]
        run = p.add_run(header)
        _font(run, 10, True, DARK)
        shade(cell, "EAF1F8")
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            p = cells[i].paragraphs[0]
            run = p.add_run(str(val))
            _font(run, 10, i == 0, DARK if i == 0 else GRAY)
    return table


def shade(cell, hex_color: str):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hex_color)
    tcpr.append(shd)


ROUND_HINT = {
    1: "当天回忆：遮住答案，从头再做一遍。",
    3: "短期巩固：重点看第一次卡住的那一步。",
    7: "中期巩固：限时重做，检查思路是否还会断。",
    15: "长期记忆：能口述完整解法就算通过，不必全写。",
}


# ------------------------------------------------------------------ 主流程
def build_doc(today: date, data: dict, out_path: Path, intervals) -> Path:
    doc = Document()

    # 页面：A4，上下 1.9cm，左右 2.0cm
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.top_margin = Cm(1.9)
    sec.bottom_margin = Cm(1.8)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    style = doc.styles["Normal"]
    style.font.name = FONT
    style.font.size = Pt(10.5)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

    new_qs = data["new_questions"]
    due = data["due_items"]
    total = len(new_qs) + len(due)

    # 标题（以当天日期为标题）
    _text(doc, f"{today.year}年{today.month}月{today.day}日", 24, True, DARK,
          WD_ALIGN_PARAGRAPH.CENTER, before=0, after=2)
    _text(doc, "错 题 复 习 清 单", 13, False, ACCENT,
          WD_ALIGN_PARAGRAPH.CENTER, after=4)
    _text(doc, f"今日新增 {len(new_qs)} 题 · 待复习 {len(due)} 题 · "
               f"复习节奏 {'/'.join(str(i) for i in intervals)} 天",
          9.5, False, GRAY, WD_ALIGN_PARAGRAPH.CENTER, after=2)
    _hline(doc)

    # 概览
    subj_txt = "、".join(f"{k} {v}" for k, v in data["new_subjects"].items()) or "无"
    round_txt = " · ".join(f"第{k}次 {v}" for k, v in sorted(data["due_rounds"].items())) or "无"
    rows = [["今日新增", subj_txt], ["今日待复习", round_txt],
            ["复习轮次", "录入当天算第 0 天，第 " +
             "/".join(str(i) for i in intervals) + " 天各复习一次"]]
    _table(doc, rows)
    _text(doc, "", 8, after=2)

    if total == 0:
        _text(doc, "今天没有新增错题，也没有到期的复习任务。休息一下，保持节奏。",
              11.5, True, DARK, before=10)
        _text(doc, "（如果今天确实做了错题，记得在程序里补录入。）", 9.5, False, GRAY)

    # ---------------------------------------------------------- 一、今日新增
    if new_qs:
        _text(doc, f"一、今日新增错题（{len(new_qs)} 题）", 14, True, DARK, before=8, after=2)
        _text(doc, "先按原题重做一遍，再把错因写清楚；三天后翻回来只看错因。", 9, False, GRAY)
        _hline(doc, before=4, after=8)

        for i, q in enumerate(new_qs, start=1):
            title = q["subject"] or "未分类"
            if q["tags"]:
                title += f" ｜ {q['tags']}"
            _text(doc, f"{i:02d}.  {title}", 12, True, DARK, before=6, after=2, keep=True)
            _text(doc, f"录入时间 {q['created_at']} · 编号 #{q['id']}", 8.5, False, GRAY,
                  after=2, keep=True)
            img = store.photo_abs(q["image"])
            _add_picture(doc, img, 12.5, 10.0)
            if q["note"]:
                _text(doc, f"备注：{q['note']}", 9, False, GRAY, after=2)
            _text(doc, "错因分析", 9, True, ACCENT, before=2, after=0)
            _write_line(doc, 1, before=0, after=8)
            _text(doc, "正确解法 / 关键步骤", 9, True, ACCENT, before=0, after=0)
            _write_line(doc, 2, before=0, after=6)
            if i < len(new_qs):
                _para(doc, 10, 2)             # 题目之间只留呼吸感，不画线

    # ---------------------------------------------------------- 二、待复习
    if due:
        if new_qs:
            doc.add_page_break()          # 复习从新的一页开始，打印时好分开
        _text(doc, f"二、今日待复习（{len(due)} 题）", 14, True, DARK, before=0, after=2)
        _text(doc, "复习只看图，不翻答案；做完在后面勾选，明天再整理新的错题。",
              9, False, GRAY)
        _hline(doc, before=4, after=8)

        rounds = sorted({it["round"] for it in due})
        n = 0
        for r in rounds:
            group = [it for it in due if it["round"] == r]
            gap = intervals[r - 1] if r - 1 < len(intervals) else ""
            _text(doc, f"第 {r} 次复习（录入后第 {gap} 天）· 共 {len(group)} 题",
                  12, True, ACCENT, before=8, after=1, keep=True)
            _text(doc, ROUND_HINT.get(gap, "按要求重做一遍，确认还记得。"), 9, False, GRAY,
                  after=4, keep=True)

            for it in group:
                n += 1
                q = it["question"]
                subj = q["subject"] or "未分类"
                late = ""
                if it["late_days"] > 0:
                    late = f" · 逾期 {it['late_days']} 天"
                _text(doc, f"{n:02d}.  {subj} ｜ 录入 {q['created_date'][5:]}（原计划 {it['plan_date'][5:]}{late}）",
                      10.5, True, DARK, before=6, after=2, keep=True)
                _add_picture(doc, store.photo_abs(q["image"]), 11.0, 9.0)
                _text(doc, "□ 一次做对    □ 思路卡住    □ 完全不会    □ 需再练",
                      9.5, False, DARK, after=2)
                _write_line(doc, 1, before=0, after=8)

    # 页脚
    _hline(doc, before=14)
    _text(doc, f"错题本助手 · 生成于 {datetime.now():%Y-%m-%d %H:%M} · "
               f"共 {total} 题", 8.5, False, GRAY)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path


def doc_name(today: date) -> str:
    return f"{today.isoformat()}_错题复习.docx"


def export_today(today: date = None, out_dir: Path = None) -> dict:
    """生成当天文档并登记复习进度。返回 {path, new, due, skipped}。"""
    today = today or date.today()
    cfg = store.load_config()
    intervals = cfg["intervals"]
    data = store.summary(today, cfg)
    out_dir = out_dir or store.output_dir(cfg)
    path = out_dir / doc_name(today)

    if data["new_count"] == 0 and data["due_count"] == 0:
        return {"path": None, "new": 0, "due": 0, "skipped": True}

    build_doc(today, data, path, intervals)
    store.mark_exported(data["due_items"], today.isoformat())

    cfg["last_export_date"] = today.isoformat()
    store.save_config(cfg)
    return {"path": path, "new": data["new_count"], "due": data["due_count"], "skipped": False}
