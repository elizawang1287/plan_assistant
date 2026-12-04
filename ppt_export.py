# -*- coding: utf-8 -*-
"""把解析结果生成为 .pptx（仿保诚参考PPT版式：A4竖版、红表头、表格铺满、双行分组表头）。
支持单份与多提取方案组合：基础表(投入/正常/乐观/保证)只出一次，每个提取方案各出一页。

版式规范（依据用户提供的参考PPT）：
- 主色 C00000（红）：表头底、产品名、本币(人民币/港币)列、关键金额数字
- 正文 222222，说明 888888，缴费描述普通部分 333333，标签 0D0D0D
- 表头字号：正常/乐观表 24pt、保证vs非保证 18+14pt、提取表 18pt
- 数据字号：正常/乐观表 18pt、保证/提取表 14pt
- 隔行填充 FAFAFA；保证vs非保证表不隔行
"""

# 产品组：集中管理产品分支
# 重疾险产品（走add_cim3_slides）
CRITICAL_PRODUCTS = {"CIM3", "CIE3", "CIP2"}
# 医疗险产品（走add_encash_slides）
MEDICAL_PRODUCTS = {"ENCASH"}
# 定期险产品（走定期险模板）
TERM_PRODUCTS = {"PLT1", "PLT5", "PLT10", "PLT20", "CIT2"}

import io
import math
import re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

RED = RGBColor(0xC0, 0x00, 0x00)      # 主红（表头/产品名/本币列/关键数字）
DARK = RGBColor(0x22, 0x22, 0x22)      # 正文
GRAY = RGBColor(0x88, 0x88, 0x88)      # 说明 / 汇率
SUB = RGBColor(0x33, 0x33, 0x33)       # 缴费描述普通文字
INK0 = RGBColor(0x0D, 0x0D, 0x0D)      # 提取页标题
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT = RGBColor(0xFA, 0xFA, 0xFA)     # 隔行填充
BE_FILL = RGBColor(0xE6, 0xF6, 0xEC)   # 预期回本行底色（浅绿）
BE_TEXT = RGBColor(0x0F, 0x7A, 0x3D)   # 预期回本行文字（深绿）


# 各产品在「每5年」基准之外额外展示的年份：信守明天加第8年、世誉财富加第4年与第1年、骏誉财富补前四年
EXTRA_ROWS_YEARS = {"TRST": {8}, "PRMESP": {4, 1}, "PACE": {1, 2, 3, 4}, "EGC": {1, 2, 3, 4, 8}, "CIM3": {1}, "CIE3": {1}, "CIP2": {1}}
# 悲观情景页开关（当前暂不输出，改 True 即可恢复）
SHOW_PESSIMISTIC = True
# 预期回本年份（该年度退保价值达到已缴保费）：表格中整行绿色高亮 + 年度后标 ★
BREAKEVEN_YEARS = {"TRST": 8, "PRMESP": 4, "PACE": 5, "EGC": 8}


def pick_rows(data_rows, extra_years=None, all_years=False):
    if not data_rows:
        return []
    if all_years:
        seen = set(); res = []
        # 同一年份若既有普通行又有「年龄标记行」，优先取普通数据行
        for r in sorted(data_rows, key=lambda x: (x["year"], 1 if x.get("is_age_marker") else 0)):
            if r["year"] in seen:
                continue
            seen.add(r["year"]); res.append(r)
        return res
    extra = set(extra_years or ())
    last_year = data_rows[-1]["year"] if data_rows else None
    has_gap = any(r.get("is_age_marker") and r["year"] != last_year for r in data_rows)
    if has_gap:
        out = [r for r in data_rows if (r.get("is_age_marker") and r["year"] > 30)
               or (not r.get("is_age_marker") and r["year"] <= 30
                   and (r["year"] % 5 == 0 or r["year"] in extra))]
    else:
        out = [r for r in data_rows if r["year"] % 5 == 0 or r["year"] in extra]
    last = data_rows[-1] if data_rows else None
    if last and not any(r["year"] == last["year"] for r in out):
        out.append(last)
    seen = set(); res = []
    for r in sorted(out, key=lambda x: x["year"]):
        if r["year"] in seen: continue
        seen.add(r["year"]); res.append(r)
    return res


def _wan(v):
    """美元金额缩写：小于1万显示具体数字，否则万/亿；整亿/整万去小数，其余保留1位小数。"""
    if v is None:
        return "-"
    if v == 0:
        return "0"
    if v < 10000:
        return f"{int(round(v)):,}"
    if v >= 1e8:
        t = int(v // 1e7 + 1e-9) / 10
        return f"{int(t)} 亿" if t == int(t) else f"{t:.1f} 亿"
    t = int(v // 1000 + 1e-9) / 10
    return f"{int(t)} 万" if t == int(t) else f"{t:.1f} 万"


def _rmb(v, rate):
    """人民币/港币换算，显示规则与美元一致。"""
    total = v * rate
    return _wan(total)


def _wan0(v):
    """表格金额：0 表示当年无退保价值，显示「—」而不是 0。"""
    if v is None or v == 0:
        return "—"
    return _wan(v)


def _rmb0(v, rate):
    if v is None or v == 0:
        return "—"
    return _rmb(v, rate)


def _cl(data):
    return data.get("curLabel", "人民币")


def _cur_code(cn_name):
    """把中文货币名转换成英文缩写：美元→USD，港币→HKD，人民币→RMB"""
    if "美元" in cn_name: return "USD"
    if "港币" in cn_name: return "HKD"
    if "人民币" in cn_name: return "RMB"
    return cn_name


def _style_cell(cell, text, bold=False, color=DARK, size=14, align=PP_ALIGN.CENTER, fill=None):
    cell.text = ""
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = cell.text_frame.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = "微软雅黑"
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill


def _style_cell_lines(cell, segs, align=PP_ALIGN.CENTER, fill=None):
    """多行单元格，segs = [(text, bold, color, size), ...]，每段一个段落。"""
    cell.vertical_anchor = MSO_ANCHOR.TOP
    tf = cell.text_frame
    tf.word_wrap = True
    for i, (text, bold, color, size) in enumerate(segs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = text
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
        r.font.name = "微软雅黑"
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill


def _box(slide, text, l, t, w, size=14, color=DARK, bold=False, align=PP_ALIGN.LEFT, h=0.5, line_spacing=None):
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    p = box.text_frame.paragraphs[0]
    p.alignment = align
    if line_spacing:
        p.line_spacing = line_spacing
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = "微软雅黑"
    return box


def _richbox(slide, l, t, w, size, segs, align=PP_ALIGN.LEFT, h=0.5):
    """多 run 文本框，segs = [(text, color, bold), ...]。用于同一句内部分红/加粗。"""
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    p = box.text_frame.paragraphs[0]
    p.alignment = align
    for txt, color, bold in segs:
        run = p.add_run()
        run.text = txt
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color
        run.font.name = "微软雅黑"
    return box


_NUMRE = re.compile(r"\d[\d,]*(?:\.\d+)?%?")


def _richbox_red(slide, l, t, w, size, segs, align=PP_ALIGN.LEFT, h=0.5):
    """segs=[(text,color,bold)]；内部把每段中的数字/百分比/带千分位金额标红加粗。"""
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    p = box.text_frame.paragraphs[0]
    p.alignment = align
    for txt, color, bold in segs:
        pos = 0
        for mm in _NUMRE.finditer(txt):
            if mm.start() > pos:
                r = p.add_run(); r.text = txt[pos:mm.start()]
                r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = color; r.font.name = "微软雅黑"
            r = p.add_run(); r.text = mm.group()
            r.font.size = Pt(size); r.font.bold = True; r.font.color.rgb = RED; r.font.name = "微软雅黑"
            pos = mm.end()
        if pos < len(txt):
            r = p.add_run(); r.text = txt[pos:]
            r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = color; r.font.name = "微软雅黑"
    return box


def _add_line(slide, l, t, w, h=0.02, color=RED):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()


def _footer(slide, rate=6.8, cl="人民币", note=None):
    _box(slide, f"美元汇率：{rate}（仅供参考）", 5.1, 11.35, 2.8, size=9, color=GRAY, align=PP_ALIGN.RIGHT)
    if note:
        _box(slide, note, 0.52, 11.35, 4.5, size=9, color=BE_TEXT)


def _build_table(slide, top_in, headers, data_rows, col_w, row_h=0.44,
                 two_row_header=False, hdr_size=11, hdr2_size=None,
                 data_size=10, zebra=True, red_cols=(), be_index=None):
    """通用表格。red_cols 指定本币列索引（数据用红色），zebra 控制隔行填充；
    be_index 为预期回本行的 data_rows 下标，该行整行浅绿底 + 深绿加粗。"""
    n_cols = len(headers[0])
    n_rows = len(data_rows) + (2 if two_row_header else 1)
    height = row_h * n_rows
    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(0.52), Inches(top_in),
                                       Inches(7.22), Inches(height))
    tbl = tbl_shape.table
    for i, w in enumerate(col_w):
        tbl.columns[i].width = Inches(w)
    for r in range(n_rows):
        tbl.rows[r].height = Inches(row_h)

    if two_row_header:
        for j, h in enumerate(headers[0]):
            _style_cell(tbl.cell(0, j), h or "", bold=True, color=WHITE, size=hdr_size, fill=RED)
        tbl.cell(0, 0).merge(tbl.cell(1, 0))
        tbl.cell(0, 1).merge(tbl.cell(0, 2))
        tbl.cell(0, 3).merge(tbl.cell(0, 4))
        for j, h in enumerate(headers[1]):
            _style_cell(tbl.cell(1, j), h, bold=True, color=WHITE, size=hdr2_size or hdr_size, fill=RED)
        start = 2
    else:
        for j, h in enumerate(headers[0]):
            _style_cell(tbl.cell(0, j), h, bold=True, color=WHITE, size=hdr_size, fill=RED)
        start = 1

    for i, row in enumerate(data_rows):
        is_be = (be_index is not None and i == be_index)
        fill = BE_FILL if is_be else (LIGHT if (zebra and i % 2 == 0) else None)
        for j, val in enumerate(row):
            color = BE_TEXT if is_be else (RED if j in red_cols else DARK)
            _style_cell(tbl.cell(start + i, j), val, size=data_size, color=color,
                        bold=is_be, fill=fill)
    return tbl_shape


def _paginate(rows, per_page):
    if not rows:
        return [[]]
    return [rows[i:i + per_page] for i in range(0, len(rows), per_page)]


def _build_table_paged(prs, blank, first_slide, first_top, headers, data_rows, col_w,
                       per_page=18, cont_top=1.0, cont_title=None, cont_title_top=0.2,
                       footer_fn=None, be_index=None, **kw):
    """数据行超过一页时自动续页：续页新建一张 slide，重复标题与表头。
    返回所有页的 slide 列表（第一页就是传入的 first_slide）。"""
    pages = _paginate(data_rows, per_page)
    out = []
    for pi, page in enumerate(pages):
        s = first_slide if pi == 0 else prs.slides.add_slide(blank)
        top = first_top if pi == 0 else cont_top
        if pi > 0 and cont_title:
            _box(s, cont_title, 0.0, cont_title_top, 8.26, size=22, bold=True,
                 color=DARK, align=PP_ALIGN.CENTER)
        local_be = None
        if be_index is not None and pi * per_page <= be_index < pi * per_page + len(page):
            local_be = be_index - pi * per_page
        _build_table(s, top, headers, page, col_w=col_w, be_index=local_be, **kw)
        if pi > 0 and footer_fn:
            footer_fn(s, pi)
        out.append(s)
    return out


def _new_prs():
    prs = Presentation()
    prs.slide_width = Inches(8.26)
    prs.slide_height = Inches(11.69)
    return prs, prs.slide_layouts[6]


def _use_year_label(data_rows):
    """前25年里非年龄标记行>=10个 → 按年份显示，否则按岁数显示"""
    yr_set = {r["year"] for r in data_rows if not r.get("is_age_marker")}
    return sum(1 for y in range(1, 26) if y in yr_set) >= 10


def _ylab(r, last, use_year=True):
    if r.get("is_age_marker"):
        # 年龄标记行：同时给出年份与年龄，与网页长图完全一致
        if r.get("year") and r.get("age"):
            return f"第 {r['year']} 年（{r['age']} 岁）"
        if r.get("year"):
            return f"第 {r['year']} 年"
        return f"{r['age']}岁"
    return f"第 {r['year']} 年"


def _premium_desc(b, cur):
    """Slide1 缴费描述富文本段：普通部分 SUB，金额/年数部分红加粗。"""
    pt = b.get("premium_type") or ""
    annual = b.get("annual_premium") or 0
    total = b.get("total_premium") or annual
    years = b.get("pay_years") or 0
    if ("趸" in pt) or (years and years <= 1):
        return [("趸缴 ", SUB, False), (_wan(annual), RED, True), (" " + cur, SUB, False)]
    return [("年缴 ", SUB, False), (_wan(annual), RED, True), (f" {cur}，缴 ", SUB, False),
            (str(years), RED, True), (" 年，合共 ", SUB, False),
            (_wan(total), RED, True), (" " + cur, SUB, False)]


def add_base_slides(prs, blank, data, rate=6.8):
    """投入方案 + 正常/乐观/保证 三张基础表。"""
    b = data["basic"]
    cl = _cl(data)
    cur = b.get("currency", "美元")
    rows = pick_rows(data["rows"], EXTRA_ROWS_YEARS.get(data.get("product_code")),
                     all_years=bool(data.get("allYears")))
    last = rows[-1] if rows else None
    uy = _use_year_label(data["rows"])
    be_year = BREAKEVEN_YEARS.get(data.get("product_code"))
    be_index = None
    if be_year:
        be_index = next((i for i, r in enumerate(rows)
                         if not r.get("is_age_marker") and r.get("year") == be_year), None)
    def ylab(r):
        s = _ylab(r, last, uy)
        if be_year and not r.get("is_age_marker") and r.get("year") == be_year:
            s += " ★"
        return s
    be_note = "★ 绿色行：预期回本年度（退保价值已达已缴保费）" if be_index is not None else None
    age = b.get("anb_age", "")

    # === Slide 1：投入方案 + 正常预期退保价值 ===
    slide = prs.slides.add_slide(blank)
    _box(slide, data["product_name"], 0.71, 0.15, 6.85, size=24, bold=True, color=RED, align=PP_ALIGN.CENTER)
    _richbox(slide, 0.71, 0.69, 6.85, 16, _premium_desc(b, cur), align=PP_ALIGN.CENTER)
    _box(slide, f"{age}岁 {b.get('gender','')}".strip() + (f"（{b.get('smoker')}）" if b.get('smoker') else "") + f"｜保单货币：{cur}", 0.71, 1.14, 6.85, size=12, color=GRAY, align=PP_ALIGN.CENTER)
    _add_line(slide, 0.52, 1.54, 7.08)
    _box(slide, "退保价值", 0.52, 1.60, 7.22, size=20, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    normal_rows = []
    for r in rows:
        s = f"{float(r['simple_pct']):.2f}%" if (r.get("simple_pct") is not None and r["simple_pct"] > 0) else "/"
        c = f"{float(r['compound_pct']):.2f}%" if (r.get("compound_pct") is not None and r["compound_pct"] > 0) else "/"
        normal_rows.append([ylab(r), _wan0(r["surrender"]), _rmb0(r["surrender"], rate), s, c])
    _build_table_paged(prs, blank, slide, 2.05,
                 [["保单年度", f"退保价值（{_cur_code(cur)}）", f"退保价值（{_cur_code(cl)}）", "单利%/年", "复利%/年"]],
                 normal_rows, col_w=[1.95, 1.68, 1.52, 1.03, 1.04], per_page=18, cont_top=1.05,
                 cont_title="退保价值（续）", row_h=0.42, hdr_size=18, data_size=14, red_cols=[2],
                 be_index=be_index, footer_fn=lambda s, pi: _footer(s, rate, cl, be_note))
    _box(slide, "剩余资金可一次性取出，或传承给下一代", 0.52, 10.95, 7.22, size=16, color=RED, align=PP_ALIGN.CENTER)
    _footer(slide, rate, cl, be_note)

    # === Slide 2：乐观预期 ===
    has_opt = bool(data.get("optimistic"))
    def opt_of(r):
        o = data["optimistic"].get(r["year"]) or data["optimistic"].get(str(r["year"])) or {}
        return o.get("optimistic", r["surrender"])
    if has_opt:
        slide = prs.slides.add_slide(blank)
        _box(slide, "退保价值", 3.43, 0.20, 1.44, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
        _box(slide, "（投资回报比现时预期每年上升约 1.4%）", 0.52, 0.72, 7.22, size=16, color=DARK, align=PP_ALIGN.CENTER)
        opt_rows = []
        for r in rows:
            os_ = r.get("opt_simple_pct")
            oc = r.get("opt_compound_pct")
            s = f"{float(os_):.2f}%" if (os_ is not None and os_ > 0) else "/"
            c = f"{float(oc):.2f}%" if (oc is not None and oc > 0) else "/"
            opt_rows.append([ylab(r), _wan0(opt_of(r)), _rmb0(opt_of(r), rate), s, c])
        _build_table_paged(prs, blank, slide, 1.14,
                     [["保单年度", f"退保价值（{_cur_code(cur)}）", f"退保价值（{_cur_code(cl)}）", "单利%/年", "复利%/年"]],
                     opt_rows, col_w=[1.95, 1.68, 1.52, 1.03, 1.04], per_page=20, cont_top=1.05,
                     cont_title="退保价值（乐观预期·续）", row_h=0.45, hdr_size=18, data_size=14,
                     red_cols=[2], be_index=be_index,
                     footer_fn=lambda s, pi: _footer(s, rate, cl, be_note))
        _box(slide, "长远受每年 6.5% 客户总内部回报率规限，乐观与正常情景趋于一致",
             0.52, 11.0, 7.22, size=16, color=RED, align=PP_ALIGN.CENTER)
        _box(slide, "乐观预期", 6.93, 10.76, 0.97, size=12, color=INK0, align=PP_ALIGN.LEFT)
        _footer(slide, rate, cl, be_note)

    # === Slide：悲观预期（紧跟乐观预期之后） ===
    def pes_of(r):
        o = data["optimistic"].get(r["year"]) or data["optimistic"].get(str(r["year"])) or {}
        return o.get("pessimistic") if isinstance(o, dict) else None
    has_pes = has_opt and any(isinstance(v, dict) and v.get("pessimistic")
                              for v in data["optimistic"].values())
    if has_pes and SHOW_PESSIMISTIC:
        # 悲观情景下「预期回本」只在真实达标时标注，避免数值与标记矛盾
        be_pes_ok = None
        pes_be_index = None
        if be_index is not None:
            be_row = rows[be_index]
            pv_be = pes_of(be_row)
            if pv_be is not None and be_row.get("paid") and pv_be >= be_row["paid"]:
                be_pes_ok = be_row["year"]
                pes_be_index = be_index

        def ylab_pes(r):
            s = _ylab(r, last, uy)
            if be_pes_ok and not r.get("is_age_marker") and r.get("year") == be_pes_ok:
                s += " ★"
            return s

        slide = prs.slides.add_slide(blank)
        _box(slide, "退保价值", 3.43, 0.20, 1.44, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
        _box(slide, "（计划书悲观情景：非保证部分按较低投资回报推算）", 0.52, 0.72, 7.22, size=16, color=DARK, align=PP_ALIGN.CENTER)
        pes_rows = []
        for r in rows:
            pv = pes_of(r)
            if pv is None:
                pes_rows.append([ylab_pes(r), "—", "—", "/", "/"])
                continue
            ps_ = r.get("pes_simple_pct")
            pc = r.get("pes_compound_pct")
            s = f"{float(ps_):.2f}%" if (ps_ is not None and ps_ > 0) else "/"
            c = f"{float(pc):.2f}%" if (pc is not None and pc > 0) else "/"
            pes_rows.append([ylab_pes(r), _wan0(pv), _rmb0(pv, rate), s, c])
        _build_table_paged(prs, blank, slide, 1.14,
                     [["保单年度", f"退保价值（{_cur_code(cur)}）", f"退保价值（{_cur_code(cl)}）", "单利%/年", "复利%/年"]],
                     pes_rows, col_w=[1.95, 1.68, 1.52, 1.03, 1.04], per_page=20, cont_top=1.05,
                     cont_title="退保价值（悲观预期·续）", row_h=0.45, hdr_size=18, data_size=14,
                     red_cols=[2], be_index=pes_be_index,
                     footer_fn=lambda s, pi: _footer(s, rate, cl, be_note if pes_be_index is not None else None))
        _box(slide, "悲观情景仅作参考，非保证利益可能随投资回报调整",
             0.52, 11.0, 7.22, size=16, color=RED, align=PP_ALIGN.CENTER)
        _box(slide, "悲观预期", 6.93, 10.76, 0.97, size=12, color=INK0, align=PP_ALIGN.LEFT)
        _footer(slide, rate, cl, be_note if pes_be_index is not None else None)

    # === Slide 3：保证 vs 非保证 ===
    if has_opt:
        slide = prs.slides.add_slide(blank)
        _box(slide, "保证收益 vs 非保证收益", 0.0, 0.20, 8.26, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
        _box(slide, "保证现金价值（无论市场表现如何，这部分金额确定可获得）",
             0.52, 0.85, 7.22, size=16, color=GRAY, align=PP_ALIGN.CENTER)
        g_rows = [[ylab(r), _wan0(r["guaranteed"]), _rmb0(r["guaranteed"], rate),
                   _wan0(r["bonus"]), _rmb0(r["bonus"], rate)] for r in rows]
        _build_table_paged(prs, blank, slide, 1.25,
                     [["保单年度", "保证收益", "", "非保证收益", ""],
                      ["", cur, f"{cl}（约）", cur, f"{cl}（约）"]],
                     g_rows, col_w=[1.92, 1.24, 1.12, 1.42, 1.52], per_page=19, cont_top=1.05,
                     cont_title="保证收益 vs 非保证收益（续）", row_h=0.44,
                     two_row_header=True, hdr_size=18, hdr2_size=14, data_size=13,
                     zebra=False, red_cols=[2, 4], be_index=be_index,
                     footer_fn=lambda s, pi: _footer(s, rate, cl, be_note))
        _box(slide, "保证收益为保险公司承诺的最低现金价值，不包含非保证红利与终期分红",
             0.43, 11.0, 7.38, size=16, color=GRAY, align=PP_ALIGN.CENTER)
        _footer(slide, rate, cl, be_note)


def _para_box(slide, l, t, w, lines, size=12, color=DARK, align=PP_ALIGN.LEFT, h=0.5):
    """多行文本框。"""
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.color.rgb = color
        run.font.name = "微软雅黑"
    return box


def _est_lines(s, per_line=34):
    """估算一段中文文本在 7 英寸文本框内的换行行数，用于纵向排版递进。"""
    if not s:
        return 1
    return max(1, (len(s) + per_line - 1) // per_line)


def add_cim3_slides(prs, blank, data, rate=6.8):
    """CIM3（诚保一生危疾保险计划）：基础信息 + 基本保障 + 退保价值(单利复利+币种换算) + 产品优势。"""
    b = data["basic"]
    cl = _cl(data)
    cur = b.get("currency", "美元")
    all_rows = data["rows"]
    rows = pick_rows(all_rows, EXTRA_ROWS_YEARS.get(data.get("product_code")),
                     all_years=bool(data.get("allYears")))
    last_y = rows[-1]["year"] if rows else None
    has_gap = any(r.get("is_age_marker") and r["year"] != last_y for r in rows)
    age = b.get("anb_age", "")
    if has_gap:
        ylab = lambda r: (f"第 {r['year']} 年（{r['age']} 岁）" if (r.get("year") and r.get("age")) else f"{r['age']}岁") if r.get("is_age_marker") else f"第 {r['year']} 年"
    else:
        ylab = lambda r: f"第 {r['year']} 年"

    # === Slide 1：基础信息 ===
    slide = prs.slides.add_slide(blank)
    _box(slide, data["product_name"], 0.71, 0.55, 6.85, size=24, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    _richbox(slide, 0.52, 1.18, 7.2, 16, _premium_desc(b, cur), align=PP_ALIGN.CENTER)
    _box(slide, f"{age}岁 {b.get('gender','')}".strip() + (f"（{b.get('smoker')}）" if b.get('smoker') else "") + f"｜保单货币：{cur}", 0.71, 1.68, 6.85, size=12, color=GRAY, align=PP_ALIGN.CENTER)
    _add_line(slide, 0.52, 2.12, 7.08)
    _box(slide, "基础信息", 0.52, 2.18, 7.22, size=20, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    _info_rows = [
        ["受保人", f"{b.get('anb_age')}岁 {b.get('gender','')}".strip() + (f"（{b.get('smoker')}）" if b.get('smoker') else "")],
        ["保单货币", cur],
        ["保障期", b.get("coverage") or "终身"],
        ["供款期", f"{b.get('pay_years')} 年" if b.get("pay_years") else "-"],
    ]
    _build_table(slide, 2.68, [["项目", "内容"]], _info_rows,
                 col_w=[3.2, 4.02], row_h=0.42, hdr_size=14, data_size=14, red_cols=[])
    base_rows = [
        ["基本保额", _wan(b.get("basic_amount") or 0), _rmb(b.get("basic_amount") or 0, rate)],
        ["首10年赠送保障（升级保障）", _wan(b.get("gift10") or 0), _rmb(b.get("gift10") or 0, rate)],
        ["总保障额", _wan(b.get("total_amount") or 0), _rmb(b.get("total_amount") or 0, rate)],
        ["年保费", f"{int(b.get('annual_premium') or 0):,}", f"{int((b.get('annual_premium') or 0) * rate):,}"],
        ["总保费", f"{int(b.get('total_premium') or 0):,}", f"{int((b.get('total_premium') or 0) * rate):,}"],
    ]
    _build_table(slide, 5.03, [["项目", cur, f"{cl}（约）"]], base_rows,
                 col_w=[3.2, 2.0, 2.0], row_h=0.42, hdr_size=14, data_size=14, red_cols=[2])
    _box(slide, "基本保障 · 退保价值 · 产品优势 详见后页", 0.52, 10.90, 7.22, size=16, color=RED, align=PP_ALIGN.CENTER)
    _footer(slide, rate, cl)

    gift_text = f"{_wan(b.get('basic_amount') or 0)}×9次"
    ann_text = f"{int((b.get('basic_amount') or 0) * 0.06):,}/年"
    life_text = f"{_wan(b.get('basic_amount') or 0)}美元"

    # === Slide 2：基本保障 ===
    slide = prs.slides.add_slide(blank)
    _box(slide, "基本保障", 3.11, 0.20, 2.0, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    if data.get("product_code") in ("CIE3", "CIP2"):
        _box(slide, "严重疾病延伸保障：癌症额外2次、心脏病/中风额外2次每次100%保额；癌症治疗保障60%；首10年含额外危疾加护保III",
             0.51, 0.99, 7.24, size=12, color=GRAY, align=PP_ALIGN.CENTER)
        prot_rows = [[ylab(r), _wan(r["paid"]), _wan(r["death_total"]), _wan(r["surrender"])] for r in rows]
        _build_table_paged(prs, blank, slide, 1.82,
                     [["保单年度", "已缴保费", "身故或严重疾病保障", "退保价值"]],
                     prot_rows, col_w=[1.7, 1.7, 2.6, 1.8], per_page=18, cont_top=1.25,
                     cont_title="基本保障（续）", row_h=0.42, hdr_size=14, data_size=13,
                     red_cols=[3], footer_fn=lambda s, pi: _footer(s, rate, cl))
    else:
        _box(slide, f"再次重疾每次100%基本保额、最多9次；年金每年{int((b.get('basic_amount') or 0) * 0.06):,}美元；人寿延伸保障{_wan(b.get('basic_amount') or 0)}美元（86岁前身故）",
             0.52, 0.72, 7.22, size=12, color=GRAY, align=PP_ALIGN.CENTER)
        prot_rows = [[ylab(r), _wan(r["paid"]), _wan(r["death_total"]),
                      gift_text, ann_text, life_text, _wan(r["surrender"])] for r in rows]
        _build_table_paged(prs, blank, slide, 1.25,
                     [["保单年度", "已缴保费", "首次重疾或身故", "再次重疾(×9)", "严重脑退化及帕金森年金", "人寿延伸保障", "退保价值"]],
                     prot_rows, col_w=[1.05, 1.0, 1.12, 1.02, 1.1, 1.02, 0.93], per_page=18,
                     cont_top=1.05, cont_title="基本保障（续）", row_h=0.42,
                     hdr_size=13, data_size=12, red_cols=[6],
                     footer_fn=lambda s, pi: _footer(s, rate, cl))
    _footer(slide, rate, cl)

    # === Slide 3：退保价值与回报率 ===
    slide = prs.slides.add_slide(blank)
    _box(slide, "退保价值与回报率", 2.35, 0.20, 3.6, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    _box(slide, "单利/复利为基于总保费的估算年化回报；保单前期退保价值低于已缴保费，故回报率以 / 显示",
         0.52, 0.72, 7.22, size=12, color=GRAY, align=PP_ALIGN.CENTER)
    sr_rows = []
    for r in rows:
        s = f"{float(r['simple_pct']):.2f}%" if (r.get("simple_pct") is not None and r["simple_pct"] > 0) else "/"
        c = f"{float(r['compound_pct']):.2f}%" if (r.get("compound_pct") is not None and r["compound_pct"] > 0) else "/"
        sr_rows.append([ylab(r), _wan(r["paid"]), _wan(r["death_total"]),
                        _wan(r["surrender"]), _rmb(r["surrender"], rate), s, c])
    _build_table_paged(prs, blank, slide, 1.25,
                 [["保单年度", "已缴保费", "首次重疾或身故", f"退保价值（{_cur_code(cur)}）", f"退保价值（{_cur_code(cl)}）", "单利%/年", "复利%/年"]],
                 sr_rows, col_w=[1.05, 1.0, 1.12, 1.1, 1.05, 0.95, 0.95], per_page=18,
                 cont_top=1.05, cont_title="退保价值与回报率（续）", row_h=0.42,
                 hdr_size=13, data_size=12, red_cols=[4],
                 footer_fn=lambda s, pi: _footer(s, rate, cl))
    _footer(slide, rate, cl)

    # === Slide 4：产品优势（保障明细表）===
    slide = prs.slides.add_slide(blank)
    is_cie3_pa = data.get("product_code") == "CIE3"
    if is_cie3_pa:
        _box(slide, "产品优势", 3.24, 0.06, 1.77, size=28, bold=True, color=DARK, align=PP_ALIGN.CENTER)
        # 亮点数字行（阿源风格：4 个胶囊）
        highlights = [("117", "种病况"), ("860%", "最高赔付"), ("150%", "首10年保障"), ("50%", "家人同行")]
        for i, (num, lbl) in enumerate(highlights):
            x = 0.55 + i * 1.82
            _box(slide, num, x, 0.55, 1.7, size=22, bold=True, color=RED, align=PP_ALIGN.CENTER)
            _box(slide, lbl, x + 0.15, 0.92, 1.55, size=14, color=GRAY, align=PP_ALIGN.CENTER)
        table_top = 1.38
    else:
        _box(slide, "产品优势", 3.2, 0.15, 1.9, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
        _box(slide, f"美元汇率：{rate}（仅供参考）", 0.55, 0.60, 7.2, size=10, color=GRAY)
        table_top = 0.98
    G = b.get("basic_amount") or 0
    gift = b.get("gift10") or 0
    if data.get("product_code") in ("CIE3", "CIP2"):
        groups = [
            ("危疾保障", [
                ("第一次严重疾病理赔", "覆盖56种严重疾病；首10年含额外危疾加护保III，总保障150%", G + gift),
                ("严重疾病延伸保障", "癌症额外2次、心脏病/中风额外2次，每次100%保额", G * 2),
                ("癌症治疗额外保障", "持续治疗期间按当时保额60%赔付", G * 0.6),
            ]),
            ("早期与深切治疗", [
                ("早期严重疾病保障", "61种早期严重疾病，按保额20%~25%赔付，最多3次", G * 0.25),
                ("深切治疗ICU保障", "连续入住ICU三日或以上，赔当时保额20%（境外10%）", G * 0.2),
            ]),
            ("家庭与服务", [
                ("家人同行额外保障", "两位家庭成员一同投保，首10年赠50%额外人寿保障", G * 0.5),
                ("安心医国际二次诊疗", "国际医疗专家意见及海外医疗礼宾服务", None),
            ]),
            ("保费与退保", [
                ("保费豁免", "确诊重疾后豁免日后所有保费", None),
                ("退保提取", "连本带利取回保单现金价值", None),
            ]),
        ]
    else:
        groups = [
            ("危疾保障", [
                ("第一次重疾理赔", "覆盖127种病况；首10年升级保障总额150%", G + gift),
                ("重症多次理赔", "延伸保障最高累计900%保额、每笔100%（最多9次）", G * 9),
            ]),
            ("特殊关怀", [
                ("深切治疗ICU保障", "连续入住ICU三日或以上，赔基本保额10%", G * 0.1),
                ("脑退化/帕金森病终身年金", "确诊后每年支付基本保额6%，直至身故", f"{int(G * 0.06):,}/年"),
                ("儿童专属保障", "严重湿疹、荨麻疹、肺炎住院津贴等", None),
            ]),
            ("人寿与身故", [
                ("人寿延伸保障", "严重疾病理赔后、86岁前身故，额外赔付", G),
            ]),
            ("保费与退保", [
                ("保费豁免", "确诊严重疾病后，豁免日后所有保费", None),
                ("退保提取", "连本带利取回保单现金价值", None),
            ]),
        ]
    n_rows = 1 + sum(1 + len(rows) for _, rows in groups)
    LIGHT_RED = RGBColor(0xFC, 0xE4, 0xE4)
    row_h = 0.55
    tbl = slide.shapes.add_table(n_rows, 3, Inches(0.52), Inches(table_top), Inches(7.22), Inches(0.32 + row_h * (n_rows - 1))).table
    for i, w in enumerate([4.28, 1.34, 1.6]):
        tbl.columns[i].width = Inches(w)
    tbl.rows[0].height = Inches(0.32)
    for j, h in enumerate(["保障内容", "美元", "人民币（约）"]):
        _style_cell(tbl.cell(0, j), h, bold=True, color=WHITE, size=12, fill=RED)
    r = 1
    for gi, (g, rows) in enumerate(groups):
        _style_cell_lines(tbl.cell(r, 0), [(g, True, RED, 12)], align=PP_ALIGN.LEFT, fill=LIGHT_RED)
        _style_cell(tbl.cell(r, 1), "", fill=LIGHT_RED)
        _style_cell(tbl.cell(r, 2), "", fill=LIGHT_RED)
        tbl.rows[r].height = Inches(0.38)
        r += 1
        for name, note, v in rows:
            _style_cell_lines(tbl.cell(r, 0),
                              [(name, True, DARK, 12), (note, False, GRAY, 9)],
                              align=PP_ALIGN.LEFT, fill=None)
            usd = v if isinstance(v, str) else (_wan(v) if v is not None else "—")
            cny = "—" if (v is None or isinstance(v, str)) else _wan(v * rate)
            _style_cell(tbl.cell(r, 1), usd, size=12, color=RED, align=PP_ALIGN.RIGHT)
            _style_cell(tbl.cell(r, 2), cny, size=12, align=PP_ALIGN.RIGHT)
            tbl.rows[r].height = Inches(row_h)
            r += 1
    _footer(slide, rate, cl)

    # === Slide 5：产品优势（文字版）===
    advs = data.get("product_advantage") or []
    slide = prs.slides.add_slide(blank)
    _box(slide, "产品优势", 3.2, 0.15, 1.9, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    top = 0.65
    if data.get("product_code") in ("CIE3", "CIP2"):
        # CIE3：三组卖点一页，红色竖线标题 + 黑点列表（对齐网页 .adv 样式）
        # 1.5 倍行距，size=16pt 每行高 = 16*1.5/72 = 0.333 寸
        line_h = 16 * 1.5 / 72
        top = 0.80
        for a in advs:
            _box(slide, "▎ " + a["title"], 0.65, top, 6.8, size=15, bold=True, color=RED, align=PP_ALIGN.LEFT, h=0.4)
            top += 0.45
            for it in a["items"]:
                est = max(1, len(it) // 36 + it.count("，") // 2)
                h = line_h * est + 0.08
                _box(slide, "• " + it, 0.85, top, 6.8, size=16, color=DARK, align=PP_ALIGN.LEFT, h=h, line_spacing=1.5)
                top += h + 0.08
            top += 0.18
        _footer(slide, rate, cl)
        return
    _box(slide, "产品优势", 3.2, 0.18, 1.9, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    top = 0.70
    if advs:
        a0 = advs[0]
        _box(slide, "■ " + a0["title"], 0.55, top, 7.2, size=15, color=RED, bold=True)
        top += 0.40
        for it in a0["items"]:
            parts = it.split("·", 1)
            tag = parts[0]
            body = parts[1] if len(parts) > 1 else ""
            _richbox_red(slide, 0.55, top, 7.15, 12, [(f"{tag}  ", RED, True), (body, DARK, False)], h=0.9)
            top += 0.04 + 0.26 * _est_lines(body)
    _footer(slide, rate, cl)

    # === Slide 6：产品优势（文字版 2/2）—— 优势 2/3 ===
    slide = prs.slides.add_slide(blank)
    _box(slide, "产品优势", 3.2, 0.18, 1.9, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    top = 0.70
    for a in advs[1:]:
        _box(slide, "■ " + a["title"], 0.55, top, 7.2, size=15, color=RED, bold=True)
        top += 0.40
        for it in a["items"]:
            _richbox_red(slide, 0.78, top, 7.0, 12, [(it, DARK, False)], h=0.3 * _est_lines(it) + 0.1)
            top += 0.10 + 0.26 * _est_lines(it)
        top += 0.14
    _footer(slide, rate, cl)


def add_encash_slides(prs, blank, data, rate=6.8):
    """ENCASH（加护一生住院现金储蓄保险）：基础信息 + 保障与退保价值 + 退保价值(单利复利) + 住院现金保障 + 产品优势。"""
    b = data["basic"]
    cl = _cl(data)
    cur = b.get("currency", "美元")
    all_rows = data["rows"]
    rows = pick_rows(all_rows, all_years=bool(data.get("allYears")))
    last_y = rows[-1]["year"] if rows else None
    has_gap = any(r.get("is_age_marker") and r["year"] != last_y for r in rows)
    age = b.get("anb_age", "")
    if has_gap:
        ylab = lambda r: (f"第 {r['year']} 年（{r['age']} 岁）" if (r.get("year") and r.get("age")) else f"{r['age']}岁") if r.get("is_age_marker") else f"第 {r['year']} 年"
    else:
        ylab = lambda r: f"第 {r['year']} 年"

    # === Slide 1：基础信息 ===
    slide = prs.slides.add_slide(blank)
    _box(slide, data["product_name"], 0.71, 0.15, 6.85, size=24, bold=True, color=RED, align=PP_ALIGN.CENTER)
    _richbox(slide, 0.71, 0.69, 6.85, 16, _premium_desc(b, cur), align=PP_ALIGN.CENTER)
    _box(slide, f"{age}岁 {b.get('gender','')}".strip() + (f"（{b.get('smoker')}）" if b.get('smoker') else "") + f"｜保单货币：{cur}", 0.71, 1.14, 6.85, size=12, color=GRAY, align=PP_ALIGN.CENTER)
    _add_line(slide, 0.52, 1.54, 7.08)
    _box(slide, "基础信息", 0.52, 1.60, 7.22, size=20, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    _info_rows = [
        ["受保人", f"{b.get('anb_age')}岁 {b.get('gender','')}".strip() + (f"（{b.get('smoker')}）" if b.get('smoker') else "")],
        ["保单货币", cur],
        ["保障期", b.get("coverage") or "终身"],
        ["供款期", f"{b.get('pay_years')} 年" if b.get("pay_years") else "-"],
    ]
    _build_table(slide, 2.10, [["项目", "内容"]], _info_rows,
                 col_w=[3.2, 4.02], row_h=0.42, hdr_size=14, data_size=14, red_cols=[])
    base_rows = [
        ["基本保额", _wan(b.get("basic_amount") or 0), _rmb(b.get("basic_amount") or 0, rate)],
        ["年保费", f"{int(b.get('annual_premium') or 0):,}", f"{int((b.get('annual_premium') or 0) * rate):,}"],
        ["总保费", f"{int(b.get('total_premium') or 0):,}", f"{int((b.get('total_premium') or 0) * rate):,}"],
    ]
    _build_table(slide, 4.45, [["项目", cur, f"{cl}（约）"]], base_rows,
                 col_w=[3.2, 2.0, 2.0], row_h=0.42, hdr_size=14, data_size=14, red_cols=[2])
    _box(slide, "保障 · 退保价值 · 产品优势 详见后页", 0.52, 10.9, 7.22, size=16, color=RED, align=PP_ALIGN.CENTER)
    _footer(slide, rate, cl)

    # === Slide 2：保障与退保价值 ===
    slide = prs.slides.add_slide(blank)
    _box(slide, "保障与退保价值（正常预期）", 1.9, 0.20, 4.4, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    _box(slide, "人寿保障 = 保证身故保障 + 累计终期红利；健康退保领取 = 退保现金价值",
         0.52, 0.72, 7.22, size=12, color=GRAY, align=PP_ALIGN.CENTER)
    val_rows = [[ylab(r), _wan(r["paid"]), _wan(r["death_total"]), _wan(r["surrender"]), _rmb(r["surrender"], rate)]
                for r in rows]
    _build_table_paged(prs, blank, slide, 1.25,
                 [["保单年度", "已缴保费", "人寿保障", "健康退保领取", f"{cl}（约）"]],
                 val_rows, col_w=[1.35, 1.4, 1.45, 1.5, 1.52], per_page=18, cont_top=1.05,
                 cont_title="保障与退保价值（续）", row_h=0.42, hdr_size=13, data_size=12,
                 red_cols=[3], footer_fn=lambda s, pi: _footer(s, rate, cl))
    _footer(slide, rate, cl)

    # === Slide 3：退保价值与回报率 ===
    slide = prs.slides.add_slide(blank)
    _box(slide, "退保价值与回报率", 2.35, 0.20, 3.6, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    _box(slide, "单利/复利为基于总保费的估算年化回报；保单前期退保价值低于已缴保费，故回报率以 / 显示",
         0.52, 0.72, 7.22, size=12, color=GRAY, align=PP_ALIGN.CENTER)
    sr_rows = []
    for r in rows:
        s = f"{float(r['simple_pct']):.2f}%" if (r.get("simple_pct") is not None and r["simple_pct"] > 0) else "/"
        c = f"{float(r['compound_pct']):.2f}%" if (r.get("compound_pct") is not None and r["compound_pct"] > 0) else "/"
        sr_rows.append([ylab(r), _wan(r["paid"]), _wan(r["death_total"]),
                        _wan(r["surrender"]), _rmb(r["surrender"], rate), s, c])
    _build_table_paged(prs, blank, slide, 1.25,
                 [["保单年度", "已缴保费", "人寿保障", f"退保价值（{_cur_code(cur)}）", f"退保价值（{_cur_code(cl)}）", "单利%/年", "复利%/年"]],
                 sr_rows, col_w=[1.05, 1.0, 1.1, 1.1, 1.05, 0.95, 0.95], per_page=18,
                 cont_top=1.05, cont_title="退保价值与回报率（续）", row_h=0.42,
                 hdr_size=13, data_size=12, red_cols=[4],
                 footer_fn=lambda s, pi: _footer(s, rate, cl))
    _footer(slide, rate, cl)

    # === Slide 4：住院现金与长期病况保障 ===
    slide = prs.slides.add_slide(blank)
    _box(slide, "住院现金与长期病况保障", 2.0, 0.18, 4.2, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    _box(slide, f"美元汇率：{rate}（仅供参考）", 0.55, 0.60, 7.2, size=10, color=GRAY)
    G = b.get("basic_amount") or 0
    daily = int(G * 0.001)
    lc = int(G * 0.05)
    lc_max = int(G * 0.15)
    groups = [
        ("住院现金保障", [
            ("每日住院现金", "每日赔偿当时保额0.1%（每日250美元），每次住院最多90日", daily),
            ("深切治疗住院现金", "每日额外赔偿当时保额0.1%（额外250美元/日），双倍保障，最多90日", daily),
        ]),
        ("长期病况保障", [
            ("严重脑退化症/帕金森病", "一次性赔偿当时保额5%，每项最多赔偿一次", lc),
            ("严重糖尿病", "一次性赔偿当时保额5%，每项最多赔偿一次", lc),
            ("长期住院（超过90日）", "一次性赔偿当时保额5%（上限12,500美元）", lc),
            ("长期病况合计", "以上病况合共最高保额15%", lc_max),
        ]),
        ("人寿保障", [
            ("身故赔偿", "保证赔付100%保额+累计终期红利面值，须扣除已索偿总额", int(G)),
        ]),
        ("退保与储蓄", [
            ("退保领取", "保证现金价值+终期红利现金价值，连本带利取出", None),
        ]),
    ]
    n_rows = 1 + sum(1 + len(rows) for _, rows in groups)
    tbl = slide.shapes.add_table(n_rows, 3, Inches(0.52), Inches(0.98), Inches(7.22), Inches(0.5 * n_rows)).table
    for i, w in enumerate([3.9, 1.77, 1.55]):
        tbl.columns[i].width = Inches(w)
    tbl.rows[0].height = Inches(0.32)
    for j, h in enumerate(["保障内容", "美元", "人民币（约）"]):
        _style_cell(tbl.cell(0, j), h, bold=True, color=WHITE, size=11, fill=RED)
    r = 1
    for gi, (g, rows) in enumerate(groups):
        _style_cell_lines(tbl.cell(r, 0), [(g, True, RED, 11)], align=PP_ALIGN.LEFT, fill=LIGHT)
        r += 1
        for name, note, v in rows:
            _style_cell_lines(tbl.cell(r, 0),
                              [(name, True, DARK, 10), (note, False, GRAY, 8)],
                              align=PP_ALIGN.LEFT, fill=None)
            usd = v if isinstance(v, str) else (f"{int(v):,}" if v is not None else "—")
            cny = "—" if (v is None or isinstance(v, str)) else f"{int(v * rate):,}"
            _style_cell(tbl.cell(r, 1), usd, size=10, color=RED)
            _style_cell(tbl.cell(r, 2), cny, size=10)
            tbl.rows[r].height = Inches(0.5)
            r += 1
    _footer(slide, rate, cl)

    # === Slide 5：产品优势（文字版 1/2）===
    advs = data.get("product_advantage") or []
    slide = prs.slides.add_slide(blank)
    _box(slide, "产品优势", 3.2, 0.18, 1.9, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    top = 0.70
    if advs:
        a0 = advs[0]
        _box(slide, "■ " + a0["title"], 0.55, top, 7.2, size=15, color=RED, bold=True)
        top += 0.40
        for it in a0["items"]:
            parts = it.split("·", 1)
            tag = parts[0]
            body = parts[1] if len(parts) > 1 else ""
            _richbox_red(slide, 0.55, top, 7.15, 12, [(f"{tag}  ", RED, True), (body, DARK, False)], h=0.9)
            top += 0.04 + 0.26 * _est_lines(body)
    _footer(slide, rate, cl)

    # === Slide 6：产品优势（文字版 2/2）===
    slide = prs.slides.add_slide(blank)
    _box(slide, "产品优势", 3.2, 0.18, 1.9, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    top = 0.70
    for a in advs[1:]:
        _box(slide, "■ " + a["title"], 0.55, top, 7.2, size=15, color=RED, bold=True)
        top += 0.40
        for it in a["items"]:
            _richbox_red(slide, 0.78, top, 7.0, 12, [(it, DARK, False)], h=0.3 * _est_lines(it) + 0.1)
            top += 0.10 + 0.26 * _est_lines(it)
        top += 0.14
    _footer(slide, rate, cl)


def add_plt_slides(prs, blank, data, rate=6.8):
    """定期寿险/定期重疾：基本信息 + 保障与保费 + 续保保费明细。（无退保价值表）"""
    b = data["basic"]
    cl = _cl(data)
    cur = b.get("currency", "美元")
    age = b.get("anb_age", "")
    is_cit2 = data.get("product_code") == "CIT2"

    # 金额格式化：定期险金额不大，直接显示具体数字（带货币符号）
    def _fmt(v):
        if v is None: return "-"
        sym = "$" if cur == "美元" else "HK$"
        return sym + str(int(round(v))).replace(",", "") if False else sym + f"{int(round(v)):,}"
    def _rmb_local(v):
        if v is None: return "-"
        return f"约{int(round(v * rate)):,}"

    # === Slide 1：基本信息 + 保障与保费 ===
    slide = prs.slides.add_slide(blank)
    _box(slide, data["product_name"], 0.71, 0.15, 6.85, size=24, bold=True, color=RED, align=PP_ALIGN.CENTER)
    _box(slide, f"{age}岁 {b.get('gender','')}".strip() + (f"（{b.get('smoker')}）" if b.get('smoker') else "") + f"｜保单货币：{cur}", 0.71, 0.69, 6.85, size=12, color=GRAY, align=PP_ALIGN.CENTER)
    _add_line(slide, 0.52, 1.14, 7.08)

    # 基本信息表
    _box(slide, "基本信息", 0.52, 1.20, 7.22, size=20, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    renew_cycle = b.get("renew_cycle")
    renew_text = f"每{renew_cycle}年" if renew_cycle else "-"
    info_rows = [
        ["受保人", f"{b.get('anb_age')}岁 {b.get('gender','')}".strip() + (f"（{b.get('smoker')}）" if b.get('smoker') else "")],
        ["保单货币", cur],
        ["保障年期", f"{b.get('pay_years')}年" if b.get("pay_years") else "-"],
        ["续保周期", renew_text],
    ]
    _build_table(slide, 1.68, [["项目", "内容"]], info_rows,
                 col_w=[3.2, 4.02], row_h=0.42, hdr_size=14, data_size=14, red_cols=[])

    # 保障与保费表
    _box(slide, "保障与保费", 0.52, 4.03, 7.22, size=20, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    sa = b.get("basic_amount") or 0
    ap = b.get("annual_premium") or 0
    tp = b.get("total_premium") or 0
    prot_rows = [
        ["基本保额", _fmt(sa), _rmb_local(sa)],
        ["首期年缴保费", _fmt(ap), _rmb_local(ap)],
        ["总保费（总投入）", _fmt(tp), _rmb_local(tp)],
    ]
    _build_table(slide, 4.52, [["项目", cur, f"{cl}（约）"]], prot_rows,
                 col_w=[3.2, 2.0, 2.0], row_h=0.42, hdr_size=14, data_size=14, red_cols=[2])

    # 说明文字
    note = "※ 定期重疾险为消费型保险，无现金价值/退保价值。保费随年龄增长每5年续保上调。" if is_cit2 \
        else "※ 定期寿险为消费型保险，无现金价值/退保价值。保费随年龄增长逐年上调。"
    _box(slide, note, 0.52, 6.50, 7.22, size=14, color=GRAY, align=PP_ALIGN.CENTER)
    _footer(slide, rate, cl)

    # === Slide 2：续保保费明细表（如果有premium_schedule）===
    schedule = b.get("premium_schedule") or []
    if schedule:
        slide2 = prs.slides.add_slide(blank)
        _box(slide2, "续保保费明细", 0.52, 0.15, 7.22, size=22, bold=True, color=DARK, align=PP_ALIGN.CENTER)
        _box(slide2, f"（{len(schedule)}个保费节点）", 0.52, 0.55, 7.22, size=14, color=GRAY, align=PP_ALIGN.CENTER)

        entry_age = b.get("anb_age") or schedule[0].get("age")
        sched_rows = []
        for node in schedule:
            node_age = node.get("age")
            policy_year = (node_age - entry_age) + 1 if entry_age else "-"
            sched_rows.append([
                f"{node_age}岁",
                f"第{policy_year}年" if isinstance(policy_year, int) else policy_year,
                _fmt(node.get("annual_premium"))
            ])

        _build_table(slide2, 1.05,
                     [["投保/续保期初年龄(ANB)", "保单年度起点", "该续保期每年保费"]],
                     sched_rows,
                     col_w=[2.4, 2.4, 2.42], row_h=0.40, hdr_size=12, data_size=12, red_cols=[])

        # 底部说明
        note2 = f"※ 本计划书的保障及供款期为{b.get('pay_years') or '-'}年，续保周期为{renew_text}。以下采用原件精确金额，不推算未列年份。"
        _box(slide2, note2, 0.52, 10.50, 7.22, size=12, color=GRAY, align=PP_ALIGN.CENTER)
        _footer(slide2, rate, cl)


def add_withdrawal_slide(prs, blank, data, rate=6.8, label=None):
    """提取方案页。label 用于多方案序号（一/二/三…）。"""
    w = data.get("withdrawal")
    if not w or not w.get("start_year"):
        return
    cl = _cl(data)
    cur = data["basic"].get("currency", "美元")
    slide = prs.slides.add_slide(blank)
    wrows = [x for x in w["rows"] if x["withdrawal"] > 0]
    n_years = len(wrows)
    wlast = wrows[-1]
    all_rows = w["rows"]                  # 剩余价值表：用全量行（含停止提取后的滚存行到101岁）
    wall = all_rows[-1]
    annual = w["annual_withdrawal"]
    total = wlast["accumulated"]
    # 分阶段：连续年份且金额相同合并为一段
    segs = []
    for x in wrows:
        s = segs[-1] if segs else None
        if s and x["year"] == s["end"] + 1 and x["withdrawal"] == s["amt"]:
            s["end"] = x["year"]
        else:
            segs.append({"start": x["year"], "end": x["year"], "amt": x["withdrawal"]})

    _box(slide, "建议提取方案" + (label or ""), 3.05, 0.30, 2.17, size=20, bold=True, color=INK0, align=PP_ALIGN.CENTER)
    if len(segs) == 1:
        _box(slide, f"从第 {w['start_year']} 年开始提取，共提取 {n_years} 年", 2.72, 0.80, 2.81, size=12, color=DARK, align=PP_ALIGN.CENTER)
        _richbox(slide, 2.54, 1.15, 3.18, 20,
                 [("每年领取 ", RED, True), (f"{annual:,.0f} ", RED, True), (cur, RED, True)],
                 align=PP_ALIGN.CENTER)
        _box(slide, f"（每年约 {_rmb(annual, rate)}{cl}，每月约 {_rmb(annual/12, rate)}{cl}）",
             1.92, 1.55, 4.13, size=12, color=DARK, align=PP_ALIGN.CENTER)
        _richbox(slide, 1.32, 1.9, 5.63, 16,
                 [(f"{n_years} 年总共领取 {_wan(total)}{cur}（约 {_rmb(total, rate)}{cl}）", DARK, True)],
                 align=PP_ALIGN.CENTER)
        _box(slide, "提取后账户剩余的总现金价值", 2.21, 2.40, 3.85, size=20, bold=True, color=DARK, align=PP_ALIGN.CENTER)
        _add_line(slide, 0.59, 2.33, 7.08)
        table_y = 2.85
    else:
        _box(slide, f"从第 {w['start_year']} 年开始提取，共提取 {n_years} 年", 2.72, 0.68, 2.81, size=12, color=DARK, align=PP_ALIGN.CENTER)
        _richbox(slide, 2.10, 1.00, 5.2, 13,
                 [(f"提取安排（共 {n_years} 年）：", DARK, True)], align=PP_ALIGN.CENTER)
        show_segs = segs[:3]
        y = 1.34
        for s in show_segs:
            t = (f"第 {s['start']}-{s['end']} 年 · 每年提取 {s['amt']:,.0f}" if s['start'] != s['end']
                 else f"第 {s['start']} 年 · 提取 {s['amt']:,.0f}")
            _richbox(slide, 2.1, y, 5.0, 13, [(t, DARK, False)], align=PP_ALIGN.CENTER)
            y += 0.36
        if len(segs) > 3:
            _richbox(slide, 2.1, y, 5.0, 12, [("后续年份提取金额不同，详见下方退保价值表", DARK, False)], align=PP_ALIGN.CENTER)
            y += 0.36
        _richbox(slide, 1.32, y, 5.63, 16,
                 [(f"{n_years} 年总共领取 {_wan(total)}{cur}（约 {_rmb(total, rate)}{cl}）", DARK, True)],
                 align=PP_ALIGN.CENTER)
        y2 = y + 0.52
        _box(slide, "提取后账户剩余的总现金价值", 2.21, y2, 3.85, size=20, bold=True, color=DARK, align=PP_ALIGN.CENTER)
        _add_line(slide, 0.59, y2 - 0.07, 7.08)
        table_y = y2 + 0.45
    # 剩余价值关键年份：首、尾（101岁）、每5年、每段边界（开启「全部年份」时逐年列示）
    bd = {s["start"] for s in segs} | {s["end"] for s in segs}
    if data.get("allYears"):
        key = list(all_rows)
    else:
        key = [x for x in all_rows if x["year"] == w["start_year"] or x["year"] % 5 == 0
               or x is all_rows[-1] or x["year"] in bd]
    def _wlabel(x):
        if x is all_rows[-1] and x.get("age"):
            return f"第 {x['year']} 年（{x['age']} 岁）"
        return f"第 {x['year']} 年"
    rem_rows = [[_wlabel(x),
                 _wan(x["accumulated"]) if x.get("accumulated") else "—",
                 _rmb(x["accumulated"], rate) if x.get("accumulated") else "—",
                 _wan(x["surrender"]), _rmb(x["surrender"], rate)] for x in key]
    c_usd = "USD" if cur == "美元" else ("HKD" if "港" in cur else cur)
    c_local = "HKD" if "港" in cl else "RMB"
    _build_table_paged(prs, blank, slide, table_y,
                 [["保单年度", f"累计提取({c_usd})", f"累计提取({c_local})",
                   f"剩余价值({c_usd})", f"剩余价值({c_local})"]], rem_rows,
                 col_w=[1.96, 1.20, 1.20, 1.36, 1.36], per_page=17, cont_top=1.05,
                 cont_title="提取后剩余价值（续）", row_h=0.40, hdr_size=13, data_size=13,
                 red_cols=[2, 4], footer_fn=lambda s, pi: _footer(s, rate, cl))
    if wall["year"] > wlast["year"]:
        narr = [(f"提取至{wlast['age']}岁（第{wlast['year']}年）后不再领取，账户继续滚存，"
                 f"至{wall['age']}岁账户还剩近 ", DARK, False),
                (_wan(wall["surrender"]) + " ", RED, True),
                ("继续传承给下一代", DARK, False)]
    else:
        narr = [("领完一辈子，账户还剩近 ", DARK, False),
                (_wan(wall["surrender"]) + " ", RED, True),
                ("继续传承给下一代", DARK, False)]
    _richbox(slide, 0.59, 11.0, 7.15, 16, narr, align=PP_ALIGN.CENTER)
    _footer(slide, rate, cl)


def _save(prs):
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf


# ---------- 单利/复利：与 junrong-team calculators/compound.html 同口径 ----------
def _irr_cf(cf):
    """年末现金流求 IRR（二分法，区间 -99%~100%，无解扩到 500%）。"""
    def npv(x):
        s = 0.0
        for t, c in enumerate(cf):
            s += c / ((1.0 + x) ** t)
        return s
    low, high = -0.99, 1.0
    nl, nh = npv(low), npv(high)
    if nl * nh > 0:
        high = 5.0
        nh = npv(high)
        if nl * nh > 0:
            return None
    for _ in range(120):
        mid = (low + high) / 2.0
        nm = npv(mid)
        if abs(nm) < 1e-7:
            return mid
        if nm * nl < 0:
            high = mid
            nh = nm
        else:
            low = mid
            nl = nm
    return (low + high) / 2.0


def _round2(x):
    """与 JS Math.round(x*10000)/100 一致（两位小数，.5 向正无穷）。"""
    return math.floor(x * 100 + 0.5) / 100


# 兼容旧名
_round1 = _round2


def apply_discount(data, discount):
    """按「保费折扣/保费回赠」重算单利/复利（口径同单复利计算器；正常与乐观情景都重算）。
    折扣：每年保费 ×（1-r）；回赠：一次性回赠额＝年缴×r，抵扣第2年保费。
    单利＝(退保−实际总保费)/实际总保费/加权平均年限；复利＝IRR。
    """
    if not data:
        return data
    mode = ((discount or {}).get("mode") or "none").strip()
    try:
        pct = float((discount or {}).get("rate") or 0)
    except (TypeError, ValueError):
        pct = 0.0
    if mode not in ("discount", "rebate") or pct <= 0:
        return recalc_pcts(data, None)
    return recalc_pcts(data, {"mode": mode, "rate": pct})


def _prem_list(basic, discount=None):
    """按缴费期生成每年实际保费（含折扣/回赠）。"""
    annual = basic.get("annual_premium")
    try:
        pay = int(basic.get("pay_years") or 1)
    except (TypeError, ValueError):
        pay = 1
    if not annual or pay <= 0 or pay > 100:
        return None
    prem = [float(annual)] * pay
    if discount:
        r = float(discount.get("rate") or 0) / 100.0
        if discount.get("mode") == "discount":
            prem = [float(annual) * (1 - r)] * pay
        elif pay >= 2:
            prem[1] = max(0.0, float(annual) - float(annual) * r)
        else:
            # 趸缴/1年期：回赠只能抵扣唯一一期，效果同折扣
            prem[0] = max(0.0, float(annual) - float(annual) * r)
    return prem


def _pct_pair(s, prem, yr):
    """单利/复利（同一 S、同一套实际保费）。"""
    total = sum(prem)
    if total <= 0 or not yr:
        return None, None
    weighted = sum(p * (yr - k) for k, p in enumerate(prem))
    avg = weighted / total
    simple = _round2((s - total) / total / avg * 100) if avg > 0 else None
    cf = [0.0] * (max(yr, len(prem) - 1) + 1)
    for k, p in enumerate(prem):
        cf[k] -= p
    cf[yr] += s
    irr = _irr_cf(cf)
    return simple, (None if irr is None else _round2(irr * 100))


def recalc_pcts(data, discount=None):
    """按正常/乐观两种情景各自的退保价值，逐行重算单利/复利。"""
    b = (data or {}).get("basic") or {}
    prem = _prem_list(b, discount)
    if not prem:
        return data
    opt = data.get("optimistic") or {}
    for row in (data.get("rows") or []):
        s = row.get("surrender")
        yr = row.get("year") or 1
        if not s or not yr:
            continue
        simple, comp = _pct_pair(float(s), prem, yr)
        row["simple_pct"], row["compound_pct"] = simple, comp
        ov = opt.get(yr) or opt.get(str(yr)) or {}
        v = ov.get("optimistic") if isinstance(ov, dict) else None
        if v:
            os_, oc = _pct_pair(float(v), prem, yr)
            row["opt_simple_pct"], row["opt_compound_pct"] = os_, oc
        pv = ov.get("pessimistic") if isinstance(ov, dict) else None
        if pv:
            ps, pc = _pct_pair(float(pv), prem, yr)
            row["pes_simple_pct"], row["pes_compound_pct"] = ps, pc
    return data


def build_pptx(data, rate=6.8, discount=None):
    """单份：基础表 + 提取页（CIM3/CIE3 / ENCASH 走专属页）。"""
    data = apply_discount(data, discount)
    prs, blank = _new_prs()
    if data.get("product_code") in CRITICAL_PRODUCTS:
        add_cim3_slides(prs, blank, data, rate)
    elif data.get("product_code") in MEDICAL_PRODUCTS:
        add_encash_slides(prs, blank, data, rate)
    elif data.get("product_code") in TERM_PRODUCTS:
        add_plt_slides(prs, blank, data, rate)
    else:
        add_base_slides(prs, blank, data, rate)
        add_withdrawal_slide(prs, blank, data, rate)
    return _save(prs)


def build_combined_pptx(base, variants, rate=6.8, discount=None):
    """同一投入方案多提取方案：基础表一次，每个提取方案各一页。"""
    cn = "一二三四五六七八九十"
    prs, blank = _new_prs()
    base = apply_discount(base, discount)
    add_base_slides(prs, blank, base, rate)
    for i, v in enumerate(variants):
        label = cn[i] if i < len(cn) else str(i + 1)
        add_withdrawal_slide(prs, blank, apply_discount(v, discount), rate, label=label)
    return _save(prs)
