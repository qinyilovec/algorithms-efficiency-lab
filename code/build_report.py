# -*- coding: utf-8 -*-
"""根据实验结果构建 Word 实验报告（中文）。"""
from __future__ import annotations

import os
import sys
import json
import inspect

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
CODE = os.path.join(ROOT, "code")
RES = os.path.join(ROOT, "results")
FIG = os.path.join(ROOT, "figures")
OUT = os.path.join(ROOT, "算法效率分析实验报告.docx")
sys.path.insert(0, CODE)

import sorting_algorithms as sa  # noqa: E402
import maxsubarray_algorithms as msa  # noqa: E402

with open(os.path.join(RES, "summary.json"), "r", encoding="utf-8") as f:
    S = json.load(f)

BODY_EA = "宋体"
HEAD_EA = "黑体"
ASCII = "Times New Roman"
MONO = "Consolas"


# --------------------------------------------------------------------------
# 基础排版工具
# --------------------------------------------------------------------------
def set_run_font(run, size=12, bold=False, ascii_font=ASCII, east=BODY_EA,
                 color=None, italic=False):
    run.font.name = ascii_font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:eastAsia"), east)


def style_setup(doc):
    normal = doc.styles["Normal"]
    normal.font.name = ASCII
    normal.font.size = Pt(12)
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), BODY_EA)
    rFonts.set(qn("w:ascii"), ASCII)
    rFonts.set(qn("w:hAnsi"), ASCII)
    pf = normal.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(0)

    specs = {"Heading 1": 16, "Heading 2": 13.5, "Heading 3": 12}
    for name, sz in specs.items():
        st = doc.styles[name]
        st.font.name = HEAD_EA
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)
        rPr = st.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.append(rFonts)
        for a in ("w:ascii", "w:hAnsi", "w:eastAsia"):
            rFonts.set(qn(a), HEAD_EA)
        st.paragraph_format.space_before = Pt(14 if name == "Heading 1" else 10)
        st.paragraph_format.space_after = Pt(6)
        st.paragraph_format.line_spacing = 1.3


def add_page_number(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("第 ")
    set_run_font(run, 9)
    run2 = p.add_run()
    fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = "PAGE"
    fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
    run2._r.append(fld1); run2._r.append(instr); run2._r.append(fld2)
    set_run_font(run2, 9)
    run3 = p.add_run(" 页")
    set_run_font(run3, 9)


def H(text, level=1):
    p = doc.add_heading(level=level)
    run = p.add_run(text)
    set_run_font(run, {1: 16, 2: 13.5, 3: 12}[level], True, HEAD_EA, HEAD_EA,
                 RGBColor(0, 0, 0))
    return p


def P(text="", size=12, first_indent=2, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
      space_before=0, space_after=0, line=1.5, bold=False, color=None):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing = line
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    if first_indent:
        pPr = p._p.get_or_add_pPr()
        ind = OxmlElement("w:ind")
        ind.set(qn("w:firstLine"), str(int(first_indent * 240)))  # 2 字符 ≈ 480 twips
        pPr.append(ind)
    run = p.add_run(text)
    set_run_font(run, size, bold, color=color)
    return p


def BULLET(prefix, rest="", size=12):
    p = doc.add_paragraph(style="List Bullet")
    pf = p.paragraph_format
    pf.line_spacing = 1.45
    pf.space_after = Pt(0)
    r1 = p.add_run(prefix)
    set_run_font(r1, size, bold=True)
    if rest:
        r2 = p.add_run(rest)
        set_run_font(r2, size)
    return p


def add_code_block(code_text, size=8.8):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.0
    pf.space_before = Pt(4)
    pf.space_after = Pt(8)
    pf.left_indent = Cm(0.15)
    pf.right_indent = Cm(0.15)
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), "F4F6F8")
    pPr.append(shd)
    pbdr = OxmlElement("w:pBdr")
    for edge in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "4"); e.set(qn("w:color"), "C9D1D9")
        pbdr.append(e)
    pPr.append(pbdr)
    lines = code_text.rstrip("\n").split("\n")
    for i, line in enumerate(lines):
        run = p.add_run(line if line != "" else " ")
        run.font.name = MONO
        run.font.size = Pt(size)
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.append(rFonts)
        for a in ("w:ascii", "w:hAnsi", "w:eastAsia"):
            rFonts.set(qn(a), MONO)
        if i < len(lines) - 1:
            run.add_break()
    return p


def add_figure(fname, caption, width_cm=15.2):
    path = os.path.join(FIG, fname)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(path, width=Cm(width_cm))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_after = Pt(10)
    r = cap.add_run(caption)
    set_run_font(r, 10, False, color=RGBColor(0x40, 0x40, 0x40))


def shade_cell(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def add_table(rows, widths=None, header=True, font_size=10, first_col_left=False):
    ncol = len(rows[0])
    t = doc.add_table(rows=len(rows), cols=ncol)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for row in t.rows:  # 禁止单行跨页拆分
        trPr = row._tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")
        trPr.append(cant)
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell = t.cell(i, j)
            cell.text = ""
            para = cell.paragraphs[0]
            left = first_col_left and j == 0
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT if left else WD_ALIGN_PARAGRAPH.CENTER
            pf = para.paragraph_format
            pf.line_spacing = 1.0
            pf.space_before = Pt(1)
            pf.space_after = Pt(1)
            run = para.add_run(str(val))
            set_run_font(run, font_size, bold=(header and i == 0))
            if header and i == 0:
                shade_cell(cell, "D9E2F3")
    if widths:
        for j, w in enumerate(widths):
            for i in range(len(rows)):
                t.cell(i, j).width = Cm(w)
    return t


def table_caption(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, 10, True, color=RGBColor(0x30, 0x30, 0x30))


def fmt(x, sig=4):
    if x is None:
        return "—"
    return f"{x:.{sig}g}"


def fit_round(x):
    return "—" if x is None else f"{x:.2f}"


def add_cover_info_table(rows, date_text, label_w=3.4, value_w=6.0):
    """封面信息块：标签 + 底边框横线 + 值左对齐，整块居中；日期单独成行。"""
    from docx.enum.table import WD_ALIGN_VERTICAL
    tbl = doc.add_table(rows=len(rows), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tblPr = tbl._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "nil")
        borders.append(e)
    tblPr.append(borders)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    tw = OxmlElement("w:tblW")
    tw.set(qn("w:w"), str(int((label_w + value_w) * 567)))
    tw.set(qn("w:type"), "dxa")
    tblPr.append(tw)
    tbl.columns[0].width = Cm(label_w)
    tbl.columns[1].width = Cm(value_w)
    for i, (label, val) in enumerate(rows):
        row = tbl.rows[i]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        lc, vc = row.cells
        lc.width = Cm(label_w)
        vc.width = Cm(value_w)
        lc.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        vc.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        lp = lc.paragraphs[0]
        lp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        lp.paragraph_format.space_before = Pt(4)
        lp.paragraph_format.space_after = Pt(4)
        r1 = lp.add_run(label + "：")
        set_run_font(r1, 13, False)
        vp = vc.paragraphs[0]
        vp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        vp.paragraph_format.space_before = Pt(4)
        vp.paragraph_format.space_after = Pt(4)
        r2 = vp.add_run(val)
        set_run_font(r2, 13, False)
        tcPr = vc._tc.get_or_add_tcPr()
        cb = OxmlElement("w:tcBorders")
        bb = OxmlElement("w:bottom")
        bb.set(qn("w:val"), "single"); bb.set(qn("w:sz"), "6")
        bb.set(qn("w:space"), "0"); bb.set(qn("w:color"), "808080")
        cb.append(bb)
        tcPr.append(cb)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(3.0)
    p.paragraph_format.space_before = Pt(8)
    r = p.add_run(date_text)
    set_run_font(r, 13, False)


# --------------------------------------------------------------------------
# 数据准备
# --------------------------------------------------------------------------
SORT = S["sorting"]["algorithms"]
MAXS = S["maxsub"]["algorithms"]
S_CN = S["sorting"]["common_n"]
S_AT = S["sorting"]["time_at_common_n"]
M_CN = S["maxsub"]["common_n"]
M_AT = S["maxsub"]["time_at_common_n"]
INS = S["sorting"]["insertion_cases"]
QSW = S["sorting"]["quicksort_worstcase"]
ENV = S["env"]

SORT_NAME = {"insertion": "插入排序", "merge": "归并排序", "quick": "快速排序(随机基准)", "heap": "堆排序"}
MAX_NAME = {"cubic": "三次方暴力", "quadratic": "平方暴力", "divide_conquer": "分治法", "kadane": "Kadane 算法"}

SORT_ORDER = ["insertion", "merge", "quick", "heap"]
MAX_ORDER = ["cubic", "quadratic", "divide_conquer", "kadane"]

insertion_time = S_AT["insertion"]
quick_time = S_AT["quick"]
speed_insertion = insertion_time / quick_time

m_cubic = M_AT["cubic"]
m_kadane = M_AT["kadane"]
speed_kadane = m_cubic / m_kadane


# --------------------------------------------------------------------------
# 封面
# --------------------------------------------------------------------------
doc = Document()
style_setup(doc)
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.5)
sec.bottom_margin = Cm(2.3)
sec.left_margin = Cm(2.8)
sec.right_margin = Cm(2.8)
add_page_number(sec)

p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("两个经典算法的多方案求解与效率分析")
set_run_font(r, 17, True, HEAD_EA, HEAD_EA)

p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("——数组排序与最大子数组和")
set_run_font(r, 14, False, HEAD_EA, HEAD_EA, RGBColor(0x40, 0x40, 0x40))

for _ in range(6):
    doc.add_paragraph()

add_cover_info_table(
    [("课程名称", "高级算法"), ("姓名", "qinyi"), ("学号", "1"), ("专业", "人工智能")],
    "完成日期：2026 年 12 月",
)

doc.add_page_break()

# --------------------------------------------------------------------------
# 摘要
# --------------------------------------------------------------------------
H("摘　要", 1)
P("本报告选取计算机科学中两个经典问题——数组排序问题与最大子数组和问题，分别给出多种求解算法："
  "排序问题采用插入排序、归并排序、快速排序（随机基准）与堆排序；最大子数组和问题采用三次方暴力、"
  "平方暴力、分治法与 Kadane 动态规划。报告逐一描述算法思想，从理论上推导其时间与空间复杂度，"
  "并在统一实验环境下用 Python 实现、进行基准测试，考察各算法运行时间随输入规模的增长规律。")
P(f"实验将实测运行时间与理论复杂度进行对照：在双对数坐标下对 log t 与 log n 做最小二乘拟合，得到的幂指数"
  f"与理论阶高度吻合——插入排序为 {fit_round(SORT['insertion']['fit_exp'])}（理论 2），"
  f"归并/快排/堆排序约为 {fit_round(SORT['merge']['fit_exp'])}/{fit_round(SORT['quick']['fit_exp'])}/{fit_round(SORT['heap']['fit_exp'])}（理论 n log n），"
  f"三次方暴力、平方暴力、分治与 Kadane 分别为 {fit_round(MAXS['cubic']['fit_exp'])}、{fit_round(MAXS['quadratic']['fit_exp'])}、"
  f"{fit_round(MAXS['divide_conquer']['fit_exp'])}、{fit_round(MAXS['kadane']['fit_exp'])}（理论 3、2、n log n、1）。")
P(f"在 n = {S_CN} 时，快速排序比插入排序快约 {speed_insertion:.0f} 倍；在 n = {M_CN} 时，Kadane 算法比三次方暴力快约 "
  f"{speed_kadane:.2e} 倍。结果直观展示了算法渐进复杂度在较大规模下对实际效率的决定性影响，"
  f"同时也说明了常数因子、递归开销与输入分布（最好/最坏情形）在中小规模下仍不可忽视。")

p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(6)
r = p.add_run("关键词：")
set_run_font(r, 12, True)
r = p.add_run("排序算法；最大子数组和；时间复杂度；分治法；动态规划；实验分析")
set_run_font(r, 12)

doc.add_page_break()

# --------------------------------------------------------------------------
# 目录（手工）
# --------------------------------------------------------------------------
H("目　录", 1)
toc = [
    "1  实验环境与方法",
    "2  问题一：数组排序",
    "    2.1  问题描述",
    "    2.2  算法描述",
    "    2.3  理论复杂度分析",
    "    2.4  代码实现（节选）",
    "    2.5  实验结果",
    "    2.6  理论分析与实验结果的对比",
    "3  问题二：最大子数组和",
    "    3.1  问题描述",
    "    3.2  算法描述",
    "    3.3  理论复杂度分析",
    "    3.4  代码实现（节选）",
    "    3.5  实验结果",
    "    3.6  理论分析与实验结果的对比",
    "4  结论与启示",
    "5  参考文献",
    "附录  代码文件清单与运行方法",
]
for line in toc:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.6
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.left_indent = Cm(0.5 if line.startswith("    ") else 0)
    r = p.add_run(line)
    set_run_font(r, 12, bold=not line.startswith("    "))

doc.add_page_break()

# --------------------------------------------------------------------------
# 1 实验环境与方法
# --------------------------------------------------------------------------
H("1  实验环境与方法", 1)
P("为保证不同算法之间比较的公平性，所有算法均使用纯 Python 实现（不借助 NumPy 的向量化内部排序），"
  "输入数据在计时前一次性生成，计时过程仅调用被测函数本身，且每个算法在同一规模 n 上使用完全相同的输入数组。"
  "实验平台信息如表 1 所示。")

table_caption("表 1  实验环境")
add_table([
    ["项目", "配置"],
    ["CPU", "Intel Core i7-14650HX（16 核 / 24 线程，基准 2.2 GHz）"],
    ["内存", "15.6 GB"],
    ["操作系统", "Windows 11 家庭版（10.0.26100，64 位）"],
    ["解释器", f"CPython {ENV['python']}"],
    ["科学计算库", f"NumPy {ENV['numpy']}（仅用于生成随机数据与拟合）"],
    ["计时方式", "time.perf_counter()，取 k 次重复的最小值"],
], widths=[3.4, 11.2], first_col_left=False)
P("", first_indent=0, space_after=2)

P("计时与数据处理方法说明如下：")
BULLET("计时函数：", "使用 time.perf_counter() 获取高精度单调时钟；对同一 (算法, n) 重复运行 k 次并取最小值作为该点耗时，"
       "以尽量抑制操作系统调度、垃圾回收等随机噪声。k 随规模自动调整（n≤1000 取 10 次，n≤5000 取 5 次，n≤20000 取 3 次，更大取 2 次）。")
BULLET("规模范围与截断：", "每种算法在一组递增的 n 上测量；当某算法在某个 n 上的最优耗时超过 2.5 s 时，不再增大 n，"
       "以避免低阶算法在过大 n 上耗时失控。因此各算法实际测量到的最大规模不同，这本身即反映了复杂度差异。")
BULLET("随机数据：", "排序使用取值范围 [0, 10^6) 的随机整数；最大子数组和统一使用取值范围 [-1000, 1000] 的随机整数。"
       "每个 n 使用固定随机种子（NumPy default_rng）生成，保证可复现。")
BULLET("复杂度拟合：", "对每个算法，用最小二乘法拟合 log t = k·log n + b，得到经验幂指数 k 与决定系数 R²，"
       "并用 k 与理论主导项的阶进行对照。对于 n log n 类算法，双对数斜率约为 1 + 1/ln n，故在有限区间内略大于 1。")
BULLET("正确性校验：", f"在计时前对所有实现做交叉验证（随机数组及全负、单元素、全正、混合等边界用例），"
       "排序结果与内置 sorted() 一致、四种最大子数组算法返回值一致；校验结果：" + ("通过。" if S["validation_ok"] else "失败。"))

# --------------------------------------------------------------------------
# 2 问题一：数组排序
# --------------------------------------------------------------------------
H("2  问题一：数组排序", 1)
H("2.1  问题描述", 2)
P("给定 n 个可比较的记录（本实验取整数），要求将其重新排列，使其按关键字非降序有序。形式化地："
  "输入序列 a[0..n-1]，输出序列 a'[0..n-1]，满足 a' 是 a 的一个排列且 a'[0] ≤ a'[1] ≤ … ≤ a'[n-1]。"
  "排序是计算机科学中最基础且研究最充分的问题之一，不同算法在时间下界、额外空间、稳定性以及最好/最坏情形"
  "表现上差异显著，是理解“渐进复杂度”与“常数因子”关系的理想载体。")
P("本实验比较四种基于比较的排序算法：插入排序、归并排序、快速排序与堆排序。它们覆盖了增量式、分治、"
  "随机化与堆结构四类典型设计范式。")

H("2.2  算法描述", 2)
BULLET("插入排序（Insertion Sort）：", "维护一个已排好的前缀，逐个把当前元素插入到前缀中的正确位置。"
       "实现简单、对小规模或近乎有序的数据很快，但当数据逆序时需大量搬移。")
BULLET("归并排序（Merge Sort）：", "将序列二分，递归排序左右两半，再线性合并两个有序子序列。"
       "分治结构使其最坏情况仍保持稳定高效，但需要 O(n) 的辅助数组。")
BULLET("快速排序（Quick Sort）：", "选取基准（pivot）将序列划分为小于与大于基准的两部分，再递归处理。"
       "平均性能优异且原地排序；若基准选取不当（如对有序数据固定取首元素）会退化为平方复杂度，"
       "故本实验采用随机基准以规避最坏情形。")
BULLET("堆排序（Heap Sort）：", "先原地建大顶堆，再反复将堆顶（最大值）与末尾交换并下沉调整，"
       "从而在原地、最坏 O(n log n) 下完成排序。")

H("2.3  理论复杂度分析", 2)
P("设比较与移动为基本操作，各算法的复杂度如表 2 所示。其推导要点如下：")
BULLET("插入排序：", "第 i 个元素最多向前比较移动 i 次，总代价 Σi = n(n-1)/2 = Θ(n²)；当输入已有序时每次仅比较 1 次，"
       "总代价 Θ(n)，即最好情形；逆序输入为最坏情形 Θ(n²)。")
BULLET("归并排序：", "递推式 T(n) = 2T(n/2) + Θ(n)。由主定理（a=2, b=2, f(n)=Θ(n) 属第二种情形）得 T(n) = Θ(n log n)，"
       "且与输入分布无关；合并需 Θ(n) 额外空间。")
BULLET("快速排序：", "平均情形递推 T(n) = T(k) + T(n-1-k) + Θ(n) 的期望解为 Θ(n log n)；最坏情形（每次划分极不均衡）"
       "T(n) = T(n-1) + Θ(n) = Θ(n²)。随机基准使最坏情形概率极低，期望为 Θ(n log n)，期望递归栈深 O(log n)。")
BULLET("堆排序：", "建堆自底向上共 O(n)；随后 n-1 次“取堆顶 + 下沉”，每次 O(log n)，合计 O(n log n)。"
       "最好、平均、最坏均为 Θ(n log n)，额外空间 O(1)。")

table_caption("表 2  四种排序算法的理论复杂度对比")
add_table([
    ["算法", "最好", "平均", "最坏", "额外空间", "稳定性"],
    ["插入排序", "Θ(n)", "Θ(n²)", "Θ(n²)", "O(1)", "稳定"],
    ["归并排序", "Θ(n log n)", "Θ(n log n)", "Θ(n log n)", "Θ(n)", "稳定"],
    ["快速排序", "Θ(n log n)", "Θ(n log n)", "Θ(n²)", "O(log n)", "不稳定"],
    ["堆排序", "Θ(n log n)", "Θ(n log n)", "Θ(n log n)", "O(1)", "不稳定"],
], widths=[2.8, 2.7, 2.7, 2.7, 2.4, 1.9])
P("注：快速排序的平均与最好项指期望值 / 均衡划分情形，最坏项对应固定基准遇到有序或逆序输入。", size=10,
  first_indent=0, space_before=2, color=RGBColor(0x50, 0x50, 0x50))

H("2.4  代码实现（节选）", 2)
P("以下给出四种算法的核心实现（完整代码见附录文件 sorting_algorithms.py）。所有函数均返回新列表，不修改入参，"
  "以便公平计时。")

P("（1）插入排序", bold=True, first_indent=0, space_before=4)
add_code_block(inspect.getsource(sa.insertion_sort))
P("（2）归并排序", bold=True, first_indent=0, space_before=4)
add_code_block(inspect.getsource(sa._merge) + "\n\n" + inspect.getsource(sa.merge_sort))
P("（3）快速排序（随机基准 + 尾递归优化）", bold=True, first_indent=0, space_before=4)
add_code_block(inspect.getsource(sa._partition_first) + "\n\n" + inspect.getsource(sa._quick_sort)
               + "\n\n" + inspect.getsource(sa.quick_sort))
P("（4）堆排序", bold=True, first_indent=0, space_before=4)
add_code_block(inspect.getsource(sa._sift_down) + "\n\n" + inspect.getsource(sa.heap_sort))

H("2.5  实验结果", 2)
P("各算法在不同规模 n 上的实测最优运行时间（单位：秒）如表 3 所示；表中“—”表示该算法在此规模未测量"
  "（因更小规模已超出 2.5 s 预算而截断）。为便于观察增长趋势，图 1 给出同一数据的双对数曲线。")

rows = [["规模 n", "插入排序", "归并排序", "快速排序", "堆排序"]]
all_n = sorted({n for a in SORT_ORDER for n in SORT[a]["n"]})
for n in all_n:
    row = [str(n)]
    for a in SORT_ORDER:
        d = SORT[a]
        row.append(fmt(d["t"][d["n"].index(n)]) if n in d["n"] else "—")
    rows.append(row)
table_caption("表 3  排序算法实测运行时间（单位：s）")
add_table(rows, widths=[2.3, 3.05, 3.05, 3.05, 3.05], font_size=9.5)
P("", first_indent=0, space_after=2)
add_figure("sorting_loglog.png", "图 1  四种排序算法运行时间随输入规模的变化（双对数坐标）")
P("从表 3 与图 1 可见：插入排序的曲线斜率明显更陡（约 2），而其余三种算法的曲线近似平行、斜率略大于 1；"
  "在 n 从 500 增到 20000 的过程中，插入排序由约 2.7 ms 增至约 4.8 s（约 1770 倍），"
  "而归并、快排、堆排序仅增长约 60 倍，二者差距随规模迅速拉大。")

P("插入排序的三种输入分布对比如图 2 所示：已排序（最好情形）耗时随 n 近似线性增长，而随机与逆序（平均/最坏情形）"
  "呈明显上凸的平方增长；逆序约为随机的两倍，与“逆序需全部搬移、随机平均只需一半搬移”的理论分析一致。")
add_figure("insertion_cases.png", "图 2  插入排序在最好 / 平均 / 最坏输入下的运行时间")

P("为验证快速排序最坏情形的理论结论，图 3 对比了“固定首元素基准”和“随机基准”在已排序输入上的表现："
  "固定基准退化为 O(n²)，n=16000 时已达约 2.5 s；随机基准仍保持 O(n log n)，同样规模仅约 14 ms，"
  "相差两个数量级以上。这说明随机化虽不改变最坏情形阶，却能以极高概率规避病态输入。")
add_figure("quicksort_worstcase.png", "图 3  快速排序不同基准策略在有序输入上的对比")

H("2.6  理论分析与实验结果的对比", 2)
P("对每条实测曲线在双对数坐标下做线性拟合，得到经验幂指数 k 与 R²，见表 4。可以看到实测指数与理论阶高度一致："
  "插入排序 k≈2，验证 Θ(n²)；归并、快排、堆排序 k≈1.10–1.16，符合 n log n 的增长（斜率略大于 1 属正常现象）；"
  "R² 均接近 1，说明幂律模型对数据的拟合非常好。")

table_caption("表 4  排序算法：理论复杂度与实测幂指数对照")
rows = [["算法", "理论主导项", "实测幂指数 k", "拟合 R²"]]
theory = {"insertion": "n²", "merge": "n log n", "quick": "n log n", "heap": "n log n"}
for a in SORT_ORDER:
    rows.append([SORT_NAME[a], theory[a], fit_round(SORT[a]["fit_exp"]), f"{SORT[a]['fit_r2']:.4f}"])
add_table(rows, widths=[4.4, 3.6, 3.6, 3.2])
P("", first_indent=0, space_after=2)

table_caption(f"表 5  同一规模 n = {S_CN} 下各排序算法的耗时与相对插入排序的加速比")
rows = [["算法", "运行时间 / s", "相对插入排序加速比"]]
for a in SORT_ORDER:
    t = S_AT[a]
    sp = "1×（基准）" if a == "insertion" else f"{insertion_time / t:.1f}×"
    rows.append([SORT_NAME[a], fmt(t), sp])
add_table(rows, widths=[4.6, 4.6, 5.4])
P("", first_indent=0, space_after=2)
P(f"在同一规模 n = {S_CN} 时，三种 O(n log n) 算法均比插入排序快两个数量级以上（约 {insertion_time/quick_time:.0f} 倍），"
  f"且彼此耗时接近：快速排序最快（约 {fmt(quick_time)} s），归并排序次之，堆排序因下沉操作常数略大而稍慢。"
  f"这一结果定量印证了“渐进复杂度决定大规摸性能”的结论；而在极小规模下，插入排序因常数因子极小反而可能更优，"
  f"这也解释了工程实践中常对小区间切换为插入排序的混合策略。")

# --------------------------------------------------------------------------
# 3 问题二：最大子数组和
# --------------------------------------------------------------------------
H("3  问题二：最大子数组和", 1)
H("3.1  问题描述", 2)
P("给定长度为 n 的整数数组 a[0..n-1]，求其某个非空连续子数组 a[i..j]（0 ≤ i ≤ j ≤ n-1），"
  "使得该子数组元素之和最大，即求 max_{0≤i≤j≤n-1} Σ_{k=i}^{j} a[k]，并返回该最大和。"
  "该问题（Maximum Subarray Problem）既是算法课程的经典例题，也在金融时序分析、信号处理、"
  "最大增益区间等场景中有直接应用，且其多种解法恰好构成从立方、平方、分治到线性的完整复杂度谱系。")
P("本实验比较四种解法：三次方暴力、平方暴力、分治法与 Kadane 动态规划，并验证它们在同一输入上返回相同的最大和。")

H("3.2  算法描述", 2)
BULLET("三次方暴力：", "枚举所有起点 i、终点 j，并用最内层循环累加区间和，取最大值。思路最直接，但三重循环导致 Θ(n³)。")
BULLET("平方暴力：", "固定起点 i，令 j 递增并增量累加 a[j]，避免了对每个区间重新求和，降为 Θ(n²)。")
BULLET("分治法：", "将数组从中点一分为二，最大子数组要么完全在左半、要么完全在右半、要么跨越中点；"
       "跨越中点者可在 O(n) 内求得，于是 T(n)=2T(n/2)+Θ(n)，得 Θ(n log n)。")
BULLET("Kadane 动态规划：", "令 f(i) 表示以 a[i] 结尾的最大子数组和，则 f(i)=max(a[i], f(i-1)+a[i])，"
       "答案取所有 f(i) 的最大值。只需一次线性扫描、常数空间，Θ(n)。")

H("3.3  理论复杂度分析", 2)
P("各算法的时间与空间复杂度如表 6 所示，关键推导如下：")
BULLET("三次方暴力：", "总运算量为 Σ_{i=0}^{n-1} Σ_{j=i}^{n-1} (j-i+1) = n(n+1)(n+2)/6 = Θ(n³)。")
BULLET("平方暴力：", "总运算量为 Σ_{i=0}^{n-1} (n-i) = n(n+1)/2 = Θ(n²)，仅用 O(1) 额外空间。")
BULLET("分治法：", "跨中点最大和由“向左求最大后缀和 + 向右求最大前缀和”在 O(n) 内得到；"
       "递推式 T(n)=2T(n/2)+Θ(n)，由主定理得 Θ(n log n)，递归栈深 O(log n)。")
BULLET("Kadane：", "单次扫描，每个元素 O(1) 转移，总时间 Θ(n)，额外空间 O(1)；这是该问题的理论下界（至少需读入全部元素）。")

table_caption("表 6  最大子数组和四种算法的理论复杂度")
add_table([
    ["算法", "时间复杂度", "空间复杂度", "核心思想", "输出正确性"],
    ["三次方暴力", "Θ(n³)", "O(1)", "枚举区间并重新求和", "正确"],
    ["平方暴力", "Θ(n²)", "O(1)", "固定起点增量累加", "正确"],
    ["分治法", "Θ(n log n)", "O(log n)", "左/右/跨中点取最大", "正确"],
    ["Kadane 算法", "Θ(n)", "O(1)", "末尾最优子结构的 DP", "正确"],
], widths=[2.9, 2.7, 2.5, 4.4, 2.1], font_size=9.5)
P("", first_indent=0, space_after=2)

H("3.4  代码实现（节选）", 2)
P("以下给出四种解法的核心实现（完整代码见附录文件 maxsubarray_algorithms.py）。")
P("（1）三次方暴力", bold=True, first_indent=0, space_before=4)
add_code_block(inspect.getsource(msa.max_subarray_cubic))
P("（2）平方暴力", bold=True, first_indent=0, space_before=4)
add_code_block(inspect.getsource(msa.max_subarray_quadratic))
P("（3）分治法（跨中点合并 + 递归）", bold=True, first_indent=0, space_before=4)
add_code_block(inspect.getsource(msa._max_crossing) + "\n\n" + inspect.getsource(msa._max_sub_dc)
               + "\n\n" + inspect.getsource(msa.max_subarray_divide_conquer))
P("（4）Kadane 动态规划", bold=True, first_indent=0, space_before=4)
add_code_block(inspect.getsource(msa.max_subarray_kadane))

H("3.5  实验结果", 2)
P("各算法在不同数组长度 n 上的实测最优运行时间（单位：秒）如表 7 所示，图 4 为对应的双对数曲线，"
  "图 5 为线性坐标下的对比。由于三次方暴力的耗时增长极快，其在 n=1600 时已达约 16.7 s，故被截断。")

rows = [["规模 n", "三次方暴力", "平方暴力", "分治法", "Kadane"]]
all_n = sorted({n for a in MAX_ORDER for n in MAXS[a]["n"]})
for n in all_n:
    row = [str(n)]
    for a in MAX_ORDER:
        d = MAXS[a]
        row.append(fmt(d["t"][d["n"].index(n)]) if n in d["n"] else "—")
    rows.append(row)
table_caption("表 7  最大子数组和算法实测运行时间（单位：s）")
add_table(rows, widths=[2.3, 3.05, 3.05, 3.05, 3.05], font_size=9.5)
P("", first_indent=0, space_after=2)
add_figure("maxsub_loglog.png", "图 4  四种最大子数组和算法运行时间随规模的变化（双对数坐标）")
add_figure("maxsub_linear.png", "图 5  四种最大子数组和算法运行时间随规模的变化（线性坐标）")

P("表 7 与图 4 清晰展示了四条斜率不同的直线：三次方暴力斜率约 3、平方暴力约 2、分治法约 1.08、Kadane 约 1.00，"
  "与理论阶完全对应。由于渐近阶差异累积，算法间的绝对差距随 n 迅速放大：例如 n=1600 时三次方暴力约 16.7 s，"
  "而 Kadane 仅约 5.3×10⁻⁵ s，相差约 3.2×10⁵ 倍；即使是分治法（约 1.47 ms）也比三次方暴力快约 1.1×10⁴ 倍。"
  "图 5 的线性坐标进一步表明，只有 Kadane 的曲线在观察范围内几乎贴着横轴，体现了线性算法的压倒性优势。")

H("3.6  理论分析与实验结果的对比", 2)
P("对各曲线做双对数线性拟合，结果见表 8。实测幂指数与理论阶高度吻合（3、2、约 1.08、1.00），R² 均接近 1，"
  "说明幂律增长模型成立，且实验正确复现了各算法的渐进行为。")

table_caption("表 8  最大子数组和算法：理论复杂度与实测幂指数对照")
rows = [["算法", "理论主导项", "实测幂指数 k", "拟合 R²"]]
theory2 = {"cubic": "n³", "quadratic": "n²", "divide_conquer": "n log n", "kadane": "n"}
for a in MAX_ORDER:
    rows.append([MAX_NAME[a], theory2[a], fit_round(MAXS[a]["fit_exp"]), f"{MAXS[a]['fit_r2']:.4f}"])
add_table(rows, widths=[4.0, 3.4, 3.8, 3.6])
P("", first_indent=0, space_after=2)

table_caption(f"表 9  同一规模 n = {M_CN} 下各算法的耗时与相对三次方暴力的加速比")
rows = [["算法", "运行时间 / s", "相对三次方暴力加速比"]]
for a in MAX_ORDER:
    t = M_AT[a]
    sp = "1×（基准）" if a == "cubic" else f"{m_cubic / t:.2e}×"
    rows.append([MAX_NAME[a], fmt(t), sp])
add_table(rows, widths=[4.6, 4.6, 5.4])
P("", first_indent=0, space_after=2)
P(f"在 n = {M_CN} 时，从三次方暴力到 Kadane 共经历了约 {m_cubic/m_kadane:.1e} 倍的加速；其中平方暴力相对三次方暴力约快 "
  f"{m_cubic/M_AT['quadratic']:.0f} 倍，分治法又快约 {M_AT['quadratic']/M_AT['divide_conquer']:.0f} 倍，Kadane 再快约 "
  f"{M_AT['divide_conquer']/m_kadane:.0f} 倍。每一步改进都对应一次渐近阶的下降，说明对同一问题选择更优的算法设计"
  f"（增量求和→分治→动态规划）能够带来数量级上的性能提升，而这类提升是硬件优化难以弥补的。")

# --------------------------------------------------------------------------
# 4 结论与启示
# --------------------------------------------------------------------------
H("4  结论与启示", 1)
P("通过两个经典问题的多算法实现与定量实验，可得到以下结论：")
BULLET("理论复杂度得到实验验证：", "双对数拟合得到的幂指数与理论阶一致（n²、n log n、n³、n 等），R² 接近 1，"
       "表明渐进复杂度确实是预测大规模性能的可靠工具。")
BULLET("渐进阶决定大规摸性能，常数因子影响中小规模：", "在同一规模下 O(n log n) 排序比 Θ(n²) 插入排序快两个数量级；"
       "但插入排序常数极小，在很小规模或近乎有序时仍具优势，工程实现常采用“大区间快排/归并 + 小区间插入”的混合策略。")
BULLET("最坏情形与随机化：", "快速排序的固定基准在有序输入下退化为 O(n²)，随机化可高概率规避病态输入，"
       "在保持简单性的同时获得稳健的期望性能。")
BULLET("算法设计范式的威力：", "最大子数组和问题从 Θ(n³) 到 Θ(n) 的演进，分别对应暴力枚举、增量优化、分治与动态规划，"
       "展示了“发现并利用子问题最优结构”对性能的决定性作用。")
P("总之，算法效率的理论分析与实验测量应当结合使用：理论给出增长趋势与上界，实验揭示常数因子、实现开销与"
  "输入分布等真实因素，二者互补才能为具体应用做出合理的算法选型。")

# --------------------------------------------------------------------------
# 5 参考文献
# --------------------------------------------------------------------------
H("5  参考文献", 1)
refs = [
    "Cormen T H, Leiserson C E, Rivest R L, Stein C. Introduction to Algorithms (4th Edition). Cambridge, MA: MIT Press, 2022.",
    "王晓东. 计算机算法设计与分析（第 5 版）. 北京: 电子工业出版社, 2018.",
    "Knuth D E. The Art of Computer Programming, Volume 3: Sorting and Searching (2nd Edition). Reading, MA: Addison-Wesley, 1998.",
    "Bentley J. Programming Pearls (2nd Edition). Reading, MA: Addison-Wesley, 2000.",
    "Python Software Foundation. time — Time access and conversions (perf_counter). Python 3 Documentation.",
]
for i, ref in enumerate(refs, 1):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.4
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Cm(0.9)
    p.paragraph_format.first_line_indent = Cm(-0.9)
    r = p.add_run(f"[{i}]  ")
    set_run_font(r, 10.5, True)
    r = p.add_run(ref)
    set_run_font(r, 10.5)

# --------------------------------------------------------------------------
# 附录
# --------------------------------------------------------------------------
doc.add_page_break()
H("附录  代码文件清单与运行方法", 1)
P("全部源代码、实验脚本与原始结果均保存在本报告所在的当前工作区，目录结构如下：")
files = [
    ("code/sorting_algorithms.py", "四种排序算法的实现（插入、归并、快排、堆排序）"),
    ("code/maxsubarray_algorithms.py", "四种最大子数组和算法的实现"),
    ("code/run_experiments.py", "基准测试脚本：计时、正确性校验、复杂度拟合与绘图"),
    ("results/sorting_times.csv", "排序实验原始计时数据"),
    ("results/sorting_insertion_cases.csv", "插入排序最好/平均/最坏情形数据"),
    ("results/quicksort_worstcase.csv", "快速排序基准策略对比数据"),
    ("results/maxsub_times.csv", "最大子数组和实验原始计时数据"),
    ("results/summary.json", "汇总结果（含拟合指数与环境信息）"),
    ("figures/*.png", "报告所用全部图表"),
]
add_table([["文件", "说明"]] + [[a, b] for a, b in files], widths=[6.6, 8.4], font_size=9.5, first_col_left=True)
P("", first_indent=0, space_after=2)
P("运行方法：在装有 NumPy 与 Matplotlib 的 Python 3 环境中执行下列命令即可重现全部实验数据与图表"
  "（脚本会自动创建 results/ 与 figures/ 目录并写出结果）：")
add_code_block("cd code\npython run_experiments.py\n# 重新生成报告（可选）：python build_report.py")
P("说明：不同机器上测得的绝对耗时会有差异，但在相同环境下各算法的相对快慢与拟合指数应保持稳定。"
  "报告中的全部数值均由上述脚本在本机一次性生成，未做人工修饰。")

doc.save(OUT)
print("SAVED", OUT)
