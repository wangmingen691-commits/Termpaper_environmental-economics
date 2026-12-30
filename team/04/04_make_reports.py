#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""04号数据组：由最终 v2 面板、回查 CSV 与审计 JSON 生成字段字典和中文 Word 定稿。

用法（在仓库根目录）：
    python team/04/delivery/04_make_reports.py

依赖：pandas、openpyxl、python-docx。只读取既有输出，不改动 04_panel_v2.csv。
税额只来自2号成员 v1.0 的七市场税额表，I列价格方向取反；数值回填与证据限制同时呈现。
"""
from __future__ import annotations

import hashlib
import json
import re
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


DELIVERY = Path(__file__).resolve().parent
ROOT = DELIVERY.parents[2]
XLSX = DELIVERY / "04_字典与缺失.xlsx"
DOCX = DELIVERY / "04_数据与样本.docx"

FONT = "Microsoft YaHei"
NAVY = "173F4F"
TEAL = "0B6E75"
TEAL_2 = "2D8990"
TEAL_PALE = "D9EEF0"
ICE = "EFF6F8"
ZEBRA = "F4F8FA"
GOLD = "B7791F"
AMBER = "FFF3D6"
GREEN = "E7F3EA"
GREEN_DARK = "1E6B3A"
RED = "9C2F2F"
INK = "1F2933"
MUTED = "56636E"
LINE = "C9D6DD"
WHITE = "FFFFFF"

THIN = Side(style="thin", color=LINE)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
ALIGN_WRAP = Alignment(horizontal="left", vertical="top", wrap_text=True)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


AUDIT = json.loads((DELIVERY / "04_audit_summary.json").read_text(encoding="utf-8"))
PANEL = pd.read_csv(DELIVERY / "04_panel_v2.csv", encoding="utf-8-sig", dtype=str, keep_default_na=False)
taxmeta = AUDIT["tax_integration"]
TODAY_CN = "2026-12-30"


# ---------------------------------------------------------------------------
# Excel helpers
# ---------------------------------------------------------------------------
def paint_range(ws, row: int, c1: int, c2: int, fill: str) -> None:
    for c in range(c1, c2 + 1):
        ws.cell(row=row, column=c).fill = PatternFill("solid", fgColor=fill)


def title_bar(ws, row: int, ncols: int, text: str, subtitle: str | None = None, height: int = 34) -> int:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    paint_range(ws, row, 1, ncols, NAVY)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name=FONT, size=17, bold=True, color=WHITE)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False, indent=1)
    ws.row_dimensions[row].height = height
    row += 1
    if subtitle is not None:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
        paint_range(ws, row, 1, ncols, TEAL_PALE)
        c = ws.cell(row=row, column=1, value=subtitle)
        c.font = Font(name=FONT, size=10, color=INK)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws.row_dimensions[row].height = 25
        row += 1
    return row


def section_bar(ws, row: int, ncols: int, text: str) -> int:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    paint_range(ws, row, 1, ncols, TEAL_2)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name=FONT, size=11, bold=True, color=WHITE)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 23
    return row + 1


def header_row(ws, row: int, headers: list[str], fill: str = TEAL, height: int = 30) -> int:
    for j, text in enumerate(headers, 1):
        c = ws.cell(row=row, column=j, value=text)
        c.font = Font(name=FONT, size=10, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = ALIGN_CENTER
        c.border = BORDER
    ws.row_dimensions[row].height = height
    return row + 1


def data_rows(ws, start_row: int, rows: list, fmts: dict[int, str] | None = None,
              zebra: bool = True, height: float | None = None, bold_first_col: bool = False) -> int:
    fmts = fmts or {}
    r = start_row
    for i, values in enumerate(rows):
        for j, value in enumerate(values, 1):
            c = ws.cell(row=r, column=j, value=value)
            c.font = Font(name=FONT, size=10, color=INK, bold=(bold_first_col and j == 1))
            # openpyxl writes Python bool as an Excel boolean; centre it along with numbers.
            is_plain_number = isinstance(value, (int, float)) and not isinstance(value, bool)
            c.alignment = ALIGN_CENTER if is_plain_number or isinstance(value, bool) else ALIGN_WRAP
            c.border = BORDER
            if i % 2 == 1 and zebra:
                c.fill = PatternFill("solid", fgColor=ZEBRA)
            if j in fmts and isinstance(value, (int, float)) and not isinstance(value, bool):
                c.number_format = fmts[j]
        if height:
            ws.row_dimensions[r].height = height
        r += 1
    return r


def note_block(ws, row: int, ncols: int, text: str, *, fill: str = ICE, color: str = INK,
               bold: bool = False, size: float = 10, total_width: float | None = None) -> int:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    paint_range(ws, row, 1, ncols, fill)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name=FONT, size=size, bold=bold, color=color)
    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    # Approximate wrapped-line count for row height.
    width = total_width or sum((ws.column_dimensions[get_column_letter(j)].width or 10) for j in range(1, ncols + 1))
    # Slightly conservative: mixed CJK / Latin punctuation wraps earlier in
    # LibreOffice than a pure character count suggests.
    chars_per_line = max(20.0, width / 2.05)
    lines = 0
    for part in str(text).split("\n"):
        w = sum(1 if ord(ch) > 127 else 0.55 for ch in part)
        lines += max(1, int(w / chars_per_line) + (1 if w % chars_per_line else 0))
    ws.row_dimensions[row].height = max(21, lines * 15 + 7)
    return row + 1


def widths(ws, values: list[float]) -> None:
    for i, v in enumerate(values, 1):
        ws.column_dimensions[get_column_letter(i)].width = v


def finish_sheet(ws, *, freeze: str | None = None, auto_filter: str | None = None,
                 tab_color: str = TEAL) -> None:
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = tab_color
    if freeze:
        ws.freeze_panes = freeze
    if auto_filter:
        ws.auto_filter.ref = auto_filter


wb = Workbook()
ws = wb.active
ws.title = "00_封面"
widths(ws, [19, 34, 46, 25])

# ===========================================================================
# 00 封面
# ===========================================================================
r = 1
ws.merge_cells("A1:D1")
paint_range(ws, 1, 1, 4, NAVY)
ws["A1"] = "04号数据组｜数据与样本：魁北克汽油周度面板 v2（最终）"
ws["A1"].font = Font(name=FONT, size=21, bold=True, color=WHITE)
ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[1].height = 46
ws.merge_cells("A2:D2")
paint_range(ws, 2, 1, 4, TEAL)
ws["A2"] = "字段字典 · 样本构造 · 缺失与合并审计 · PDF 逐格核验"
ws["A2"].font = Font(name=FONT, size=13, bold=True, color=WHITE)
ws["A2"].alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[2].height = 29

cover_rows = [
    ("版本", "04-panel-v2，本地最终交付版（2026-12-30，Asia/Shanghai）；v1 原样归档在 team/04/archive_v1/。"),
    ("当前状态", "本地最终版已生成并复跑通过（2026-12-30）。已按 2 号成员 v1.0 税额表回填；同步状态以用户上传后的仓库回读为准。"),
    ("主数据", "04_panel_v2.csv｜364 行 × 12 列｜UTF-8 with BOM｜逗号分隔｜LF｜价格 1 位小数，税额 2 位小数，缺失为空字段"),
    ("主键与结构", "(market_code, week_label)；7 个市场 × 52 个周标签 = 364 行的平衡面板。"),
    ("数值单位", "四个价格列均为每升加分（¢/L，加元 cents per litre）；不是元/升，也不是百分比。"),
    ("价格口径", "gas、premium、diesel 为官方周表展示均价；pme 为另一概念的最低估算价。均保留公布价格水平，未去税、未作通胀调整。"),
    ("上游快照", "数据版本 v1 快照短提交 bb1b733；v2 合并时远端 main 为 eddd012，读取 2 号成员 team/02 的 v1.0 税额表与交接材料。pilot 哈希见工作表 10。"),
    ("核验摘要", "pilot 重跑 84,377 个来源—地区—日期价格格，提取文件哈希与原快照一致；2015 四张周表七市场 1,456 个目标格逐格回读全部一致；2 号表源 SHA-256、七行金额与取反符号均已自动核对。"),
    ("税额回填", "tax_change_cpl 非缺失 364/364：NEAR +3.45、OUTER +1.15、其余五市场 0.00 ¢/L。正=减税力度、全额传导基准；数值取自 2 号表 I 列取反，权重/指定区等待核项保留在 tax_evidence_status，不表示本组独立确认了税负。"),
    ("阅读顺序", "本页 → 01 字段字典 → 02 样本构造 → 03 缺失与审计 → 04 汽油主窗 7×8 → 05 六核心覆盖。09 为外部方法摘录，10 为版本/哈希，11 为口径提醒。"),
]
r = 4
r = section_bar(ws, r, 4, "交付速览 / READ ME FIRST")
for label, value in cover_rows:
    ws.cell(row=r, column=1, value=label)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    ws.cell(row=r, column=2, value=value)
    for c in range(1, 5):
        cell = ws.cell(row=r, column=c)
        cell.fill = PatternFill("solid", fgColor=ICE if r % 2 == 0 else WHITE)
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        cell.font = Font(name=FONT, size=10, color=INK, bold=(c == 1))
    # merged B:D width = 34+46+25 = 105
    w = sum(1 if ord(ch) > 127 else 0.55 for ch in value)
    lines = max(1, int(w / 55) + (1 if w % 55 else 0))
    ws.row_dimensions[r].height = max(24, lines * 15 + 7)
    r += 1
r += 1
r = note_block(
    ws, r, 4,
    "使用边界：① 价格列与税额列在 v2 均无空缺；零税额是 2 号表映射结果（分为中等/中高证据档、部分标待核），不是本组实测的零。"
    "② tax_change_cpl 是含税全额传导的基准力度，不是已识别的因果效应，也不自动等于近组减对照差；正式使用前按证据状态核对 2 号交接限制。"
    "③ week_label 是 PDF 日期列头（2015 年均为星期一），官方指南称当时为星期三调查，不能直接宣称列头就是调查日。"
    "④ 本工作簿不改动任何价格；v2 为当前交付，v1 仅留作审计对照。",
    fill=AMBER, color="6B4700", bold=True, size=10,
)
r += 1
r = note_block(
    ws, r, 4,
    "生成方式：python team/04/delivery/04_make_reports.py（由 04_audit_summary.json、04_panel_v2.csv 及回查/覆盖 CSV 自动排版）。"
    "源数据审计时间（UTC）：" + str(AUDIT.get("built_at_utc", "")),
    fill=ICE, color=MUTED, size=9,
)
ts = ws.cell(row=r + 1, column=1, value="04号数据组｜v2 最终交付版｜生成日期：2026-12-30｜本地已生成；上传状态以仓库回读为准")
ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=4)
ts.font = Font(name=FONT, size=9, italic=True, color=MUTED)
finish_sheet(ws, tab_color=NAVY)

# ===========================================================================
# 01 字段字典
# ===========================================================================
ws = wb.create_sheet("01_字段字典")
dw = [6, 23, 30, 17, 12, 36, 30, 39, 34]
widths(ws, dw)
r = title_bar(
    ws, 1, len(dw), "01｜字段字典",
    "04_panel_v2.csv 的 12 列（按文件列序）。单位为每升加分 ¢/L；主键 (market_code, week_label)。最终版含 2 号税额映射与证据状态。",
)
r += 1
headers = ["列序", "字段", "中文含义", "类型 / 格式", "单位", "允许值 / 编码", "缺失 / 空值规则", "构造 / 原文来源", "示例（NEAR, 2015-02-23）"]
r = header_row(ws, r, headers)
dict_rows = [
    (1, "region", "官方周表地区全名，市场匹配键之一", "文本；UTF-8", "—",
     "markets.csv 的 7 个完整名称之一；含括号、&、连字符、重音，按 NFC 后精确匹配，不做模糊更正。",
     "无空值；v2 七市场均匹配成功。", "pilot_output/extracted_prices.csv 的 region；markets.csv 定义市场名单。",
     "Gatineau (00-15 km de l'Ontario)"),
    (2, "market_code", "七市场简称，市场匹配键之一", "文本（分类）", "—",
     "NEAR / OUTER / COLLINES / NORTH / JOLIETTE / ROUYN / MONTREAL",
     "无空值；每个 region 恰对应一个代码。", "markets.csv 的 market_code；来源地区名逐字符一致。", "NEAR"),
    (3, "market_role", "研究设计里的市场角色标签", "文本（分类）", "—",
     "near=NEAR；outer=OUTER；candidate_control=COLLINES、NORTH、JOLIETTE、ROUYN、MONTREAL",
     "无空值。", "任务名单给定的设计标签；并未在此检验平行趋势或因果识别。", "near"),
    (4, "in_core6", "是否属于六核心地区", "整数 0/1", "标志", "1 = NEAR + 五个 candidate_control；0 = OUTER。",
     "无空值。", "由 market_role 派生；用于子样本筛选（312 行），不删除面板中的 OUTER 52 行。", 1),
    (5, "week_label", "官方周表列头的日期标签，不是自行推算的日期", "日期文本 YYYY-MM-DD", "周标签（周一）",
     "2015-01-05 至 2015-12-28 的 52 个星期一；四张 2015 周表使用同一组列头。",
     "无空值。", "sources/*_weekly_2015.pdf 的日期列表头（如 gas 页 2–16）。与调查日的映射见工作簿 11：【待核实】。", "2015-02-23"),
    (6, "window", "相对 2015 年政策时点的窗口标记", "文本（分类）", "—",
     "pre = 02-23、03-02、03-09、03-16；transition = 03-23、03-30；post = 04-06、04-13、04-20、04-27；outside = 其余 42 个周标签。",
     "无空值；所有 52 周均保留。", "按任务给定日期标记；不是按市场或价格调整日期推断。3/23、3/30 不纳入 pre 或 post。", "pre"),
    (7, "gas_cpl", "普通汽油（essence ordinaire）周度展示均价", "浮点数，1 位小数", "¢/L（每升加分）",
     "正的连续数值；最终版七市场 52 周范围 88.5–148.0。", "无空值 364/364；若源缺失则留空、不填 0。",
     "gas_weekly_2015（sources/gas_weekly_2015.pdf）逐市场×周回查。", 100.4),
    (8, "premium_cpl", "优质汽油（essence super）周度展示均价", "浮点数，1 位小数", "¢/L（每升加分）",
     "正的连续数值；最终版范围 102.1–157.4。", "无空值 364/364；不以其他油品代填。",
     "premium_weekly_2015（sources/premium_weekly_2015.pdf）逐格回查。", 113.9),
    (9, "diesel_cpl", "柴油（carburant diesel）周度展示均价", "浮点数，1 位小数", "¢/L（每升加分）",
     "正的连续数值；最终版七市场 52 周范围 101.2–155.2。", "无空值 364/364；不以其他油品代填。",
     "diesel_weekly_2015（sources/diesel_weekly_2015.pdf）逐格回查。", 130.1),
    (10, "pme_cpl", "最低估算价（Prix minimum estimé，PME）周度值", "浮点数，1 位小数", "¢/L（每升加分）",
     "正的连续数值；最终版范围 88.1–125.9。PME 是成本参考指标，不是站级成交价。", "无空值 364/364；无值时不补 0。",
     "pme_weekly_2015（sources/pme_weekly_2015.pdf）。指南 p12 §4.2：PME 是 IQCA 的周度等价指标（发布至 2021-09-03）。税基不可与展示价默认相同，见 09、11。", 98.1),
    (11, "tax_change_cpl", "本市场汽油含税有效税额变化的基准力度（由 2 号表回填）", "浮点数，2 位小数；无空白", "¢/L（每升加分）",
     "最终版取值：NEAR=+3.45；OUTER=+1.15；COLLINES、NORTH、JOLIETTE、ROUYN、MONTREAL=+0.00。正=减税力度、负=增税；是全额传导基准，不是近组减对照的价差，也不是已识别的因果效应。",
     "非缺失 364/364；同市场 52 周为同一映射值。不得把 0.00 解释为本站实测无税负变化或政策效应为零；不得擅自改符号或除以1.14975。", "2 号成员 team/02/02_税额.xlsx『七市场税额表』I 列（价格方向，含税全额传导基准）取反后映射：I=−3.45→本列+3.45；I=−1.15→+1.15；I≈0→0.00。只用于汽油基准，其他油品需另证。", "+3.45"),
    (12, "tax_evidence_status", "税额映射的证据档位与 2 号交接限制标记（不是税额估计）", "文本（分类）", "—",
     "四类：NEAR/OUTER=member02_derived_medium_weights_pending；COLLINES/NORTH/JOLIETTE=member02_zero_mediumhigh_designated_pending；ROUYN=member02_reference_zero_exposure_pending；MONTREAL=member02_zero_mediumhigh_artm_constant。",
     "非缺失 364/364，与税额列逐行配对；pending 表示仍有待核事项，不是缺数值。", "按 2 号 v1.0 税额表证据档与交接说明映射；数值来自同一表。公式、原始金额、权重/指定区限制见审计 tax_integration / tax_assignments 及工作表 12。", "member02_derived_medium_weights_pending"),
]
for row_vals in dict_rows:
    r = data_rows(ws, r, [list(row_vals)], height=None)
    # 手工估算行长，便于中文自动换行
    line_counts = []
    for j, v in enumerate(row_vals, 1):
        text = str(v)
        w = sum(1 if ord(ch) > 127 else 0.55 for ch in text)
        cap = max(4, dw[j - 1] / 1.75)
        line_counts.append(max(1, int(w / cap) + (1 if w % cap > cap * 0.12 else 0)))
    ws.row_dimensions[r - 1].height = max(28, max(line_counts) * 15 + 6)

r += 1
r = note_block(ws, r, len(dw),
               "主键与行数：(market_code, week_label) 唯一，应有 7×52=364 行；region 与 market_code 一一对应。v2 的 12 列均无空值；若将来源缺失，CSV 空字段才是缺失（pandas 读为 NaN），0.00 是 2 号映射基准、不是缺失也不是本组实测。",
               fill=AMBER, color="6B4700", bold=True)
r = note_block(ws, r, len(dw),
               "tax_change_cpl 的含税口径（v2 最终回填）：取 2 号成员 v1.0『七市场税额表』I 列的含税全额传导价格方向并取反，量纲 ¢/L；I=−3.45/−1.15→本列 +3.45/+1.15，五个零档写 0.00。"
               "反推口径：NEAR 的 IQCA 反推不含税站点增量 3.00，加销售税 14.975% 并舍入得 +3.45；OUTER 由 1.00 得 +1.15，近−外含税基准差 +2.30。2 号原表提示税前档位为 1–4/2–8、最近档法定增量4等，故 3.00 等是中等证据档的样本估计，不可宣称为每站法定增税。"
               "按全额传导是后续的基准假设；本组只做数值映射与一致性核对，不是独立确认了税负或税收归宿。其他油品不自动沿用。")
r = note_block(ws, r, len(dw),
               "价格均为公布水平（展示均价，或 PME 成本指标），未去税、未平减；不能把价格水平直接当税额或因果效应。PME 的税基与是否含税不可仅由列名判断，见工作表 09 指南 p36 注 5。原始证据、2 号限定与逐市场映射见工作表 12 及审计。")
finish_sheet(ws, freeze="C5", auto_filter=None, tab_color=TEAL)

# ===========================================================================
# 02 样本构造
# ===========================================================================
ws = wb.create_sheet("02_样本构造")
sw = [7, 35, 60, 13, 13, 13, 15, 60]
widths(ws, sw)
r = title_bar(
    ws, 1, len(sw), "02｜样本构造与保留 / 剔除记录",
    "来源：04_audit_summary.json → sample_construction。一行一个处理步骤；早期是价格单元格，步骤 3 起是市场×周观测，单位不同不可直接比流失率。",
)
r += 1
r = header_row(ws, r, ["步骤", "阶段 / 操作", "规则", "处理前", "剔除", "处理后", "单位", "说明 / 证据"])
construct_rows = []
for s in AUDIT["sample_construction"]:
    construct_rows.append([
        str(s["step"]), s["stage"], s["rule"], s["rows_before"], s["rows_removed"],
        s["rows_after"], s["unit"], s["note"],
    ])
r = data_rows(ws, r, construct_rows, fmts={4: "#,##0", 5: "#,##0", 6: "#,##0"}, height=None)
for rr in range(r - len(construct_rows), r):
    ws.row_dimensions[rr].height = 45
r += 1
r = note_block(ws, r, len(sw),
               "读法：剔除数 = 处理前 − 处理后，在每步自洽；剔除 0 表示该步只重排、连接或加标记，不删观测。"
               "步骤 1 从全库 84,377 个价格格取主结果来源；premium、diesel、PME 的 364 格不是此时剔除为缺失，而是在步骤 4–6 作为新列左连接进来。"
               "步骤 8 的 312 是六核心子样本行数，不是从面板中删除 OUTER；04_panel_v2.csv 仍为 364 行。",
               fill=ICE)
r = note_block(ws, r, len(sw),
               "最终 v2：364 行 × 12 列。四个价格列与 tax_change_cpl 各 364 个非空、0 缺失，tax_evidence_status 也无空值；"
               "税额映射不增删观测。全七市场主窗（pre+post）汽油 = 7×8 = 56 格；六核心主窗 = 6×8 = 48 格。",
               fill=GREEN, color="174C2B", bold=True)
r = note_block(ws, r, len(sw),
               "复跑：在仓库根目录执行 python team/04/delivery/04_build_panel.py；步骤 0 的 pilot 命令见根目录 RUN.md，本文的 04_build_panel.py 也会实际执行 pdftotext 回查。"
               "固定上游：pilot_output/extracted_prices.csv（84,377 行，SHA-256 见工作表 10）。",
               fill=ICE, color=MUTED, size=9)
finish_sheet(ws, freeze="C5", tab_color=TEAL_2)

# ===========================================================================
# 03 缺失与合并审计
# ===========================================================================
ws = wb.create_sheet("03_缺失与合并审计")
aw = [22, 24, 13, 13, 56, 23]
widths(ws, aw)
r = title_bar(
    ws, 1, len(aw), "03｜缺失、合并与窗口审计",
    "分母为 364 个市场×周观测。缺失是空单元格，不是零。来源：04_audit_summary.json → missing_counts / merge_audit / window_market_counts / tax_boundary。",
)
r += 1
r = section_bar(ws, r, len(aw), "A. 字段缺失计数")
r = header_row(ws, r, ["字段", "非缺失", "缺失", "缺失率", "含义 / 解释", "v2 判断"])
missing_labels = {
    "region": "官方地区全名", "market_code": "市场代码", "market_role": "市场角色", "in_core6": "六核心标志",
    "week_label": "周标签（PDF 列头）", "window": "窗口标记", "gas_cpl": "普通汽油周价，¢/L",
    "premium_cpl": "优质汽油周价，¢/L", "diesel_cpl": "柴油周价，¢/L", "pme_cpl": "最低估算价 PME，¢/L",
    "tax_change_cpl": "含税汽油有效税额变化（2号表I列取反），¢/L", "tax_evidence_status": "2号映射的证据档与待核标记",
}
judgements = {k: "完整" for k in missing_labels}
judgements["tax_change_cpl"] = "完整（2号映射）"
judgements["tax_evidence_status"] = "完整；四类证据档"
mrows = []
for k in ["region", "market_code", "market_role", "in_core6", "week_label", "window", "gas_cpl", "premium_cpl",
          "diesel_cpl", "pme_cpl", "tax_change_cpl", "tax_evidence_status"]:
    miss = int(AUDIT["missing_counts"][k])
    mrows.append([k, 364 - miss, miss, miss / 364, missing_labels[k], judgements[k]])
r = data_rows(ws, r, mrows, fmts={2: "#,##0", 3: "#,##0", 4: "0.0%"}, height=24)
# Highlight tax missing row amber.
for rr in range(r - len(mrows), r):
    if ws.cell(rr, 1).value in {"tax_change_cpl", "tax_evidence_status"}:
        for cc in range(1, len(aw) + 1):
            ws.cell(rr, cc).fill = PatternFill("solid", fgColor=AMBER)
        ws.cell(rr, 5).font = Font(name=FONT, size=10, bold=True, color="6B4700")
        ws.row_dimensions[rr].height = 30
r += 1
r = note_block(ws, r, len(aw),
               "关键结论：最终 v2 的 12 个字段均 0 缺失。tax_change_cpl 非缺失 364/364：NEAR +3.45、OUTER +1.15、其余五市场 0.00。"
               "零是 2 号表的映射/基准结果，不等于本组实测无税负变化，不等于政策效应为零；证据档位与待核限制见 tax_evidence_status 与工作表 12。",
               fill=GREEN, color="174C2B", bold=True)
r = note_block(ws, r, len(aw), "tax_boundary 原文（JSON）：" + AUDIT["tax_boundary"], fill=ICE)
r += 1
r = section_bar(ws, r, len(aw), "B. 左连接审计（主表种子 = gas_weekly_2015 的七市场网格；键 = region × week_label）")
r = header_row(ws, r, ["价格字段", "右表来源", "连接前左表", "右表筛七市场", "两侧匹配 / 左未匹配 / 右未匹配", "连接后行 / 新增 / 非缺失"])
merge_rows = []
for m in AUDIT["merge_audit"]:
    merge_rows.append([
        m["price_field"], m["right_source"], m["left_rows_before"], m["right_rows_after_seven_market_filter"],
        f'{m["matched_both"]} / {m["left_unmatched"]} / {m["right_unmatched"]}',
        f'{m["rows_after"]} / {m["rows_added"]} / {m["value_nonmissing_after"]}',
    ])
r = data_rows(ws, r, merge_rows, height=32)
r = note_block(ws, r, len(aw),
               "解读：右表先筛七市场再连接；右未匹配 0 只表示筛后的 364 行全部匹配，不表示该来源全国所有 93/94/98 区都已用于主面板。"
               "gas 为左表种子，premium、diesel、pme 依次多对一左连接；右表键无重复，故没有行膨胀（连接后始终 364、新增 0）。",
               fill=ICE)
r += 1
r = section_bar(ws, r, len(aw), "C. 窗口 × 市场计数（单位：面板行）")
r = header_row(ws, r, ["window", "周数", "市场数", "面板行数", "窗口内周标签（2015）", "是否主窗"])
win_detail = [
    ("pre", "2015-02-23、03-02、03-09、03-16", "是（公告前）"),
    ("transition", "2015-03-23、03-30", "否，仅保留并标记"),
    ("post", "2015-04-06、04-13、04-20、04-27", "是（生效后）"),
    ("outside", "其余 42 个周标签（01-05 起至 12-28，除去上述 10 周）", "否，仅保留并标记"),
]
for w in ["pre", "transition", "post", "outside"]:
    cnt = AUDIT["window_market_counts"][w]
    detail = next(x for x in win_detail if x[0] == w)
    r = data_rows(ws, r, [[w, cnt["weeks"], cnt["markets"], cnt["rows"], detail[1], detail[2]]],
                  fmts={2: "0", 3: "0", 4: "0"}, height=24)
r = note_block(ws, r, len(aw),
               "主窗 = pre ∪ post = 28 + 28 = 56 个市场×周观测（仅汽油时也称 56 格）；六核心主窗 = 48 行（× 四个价格序列另有值）。"
               "transition 两周不在主窗但未删除；outside 包含年初、5–12 月等其余周，不能把 outside 全当政策后。"
               "如只筛 pre/post，必须明确写出；若要做事件研究其他时段，请先与主计量约定口径。",
               fill=AMBER, color="6B4700", bold=True)
finish_sheet(ws, tab_color=GOLD)

# ===========================================================================
# 04 主窗汽油 7×8
# ===========================================================================
ws = wb.create_sheet("04_主窗汽油_7x8")
wide = pd.read_csv(DELIVERY / "04_mainwindow_gas_7x8.csv", encoding="utf-8-sig", dtype=str)
dates_cols = list(wide.columns[2:])
mw = [12, 61] + [11.5] * 8
widths(ws, mw)
r = title_bar(
    ws, 1, len(mw), "04｜主窗口普通汽油展示均价：7 市场 × 8 周",
    "单位 ¢/L（每升加分）｜来源 gas_weekly_2015.pdf｜仅 pre（2015-02-23 至 03-16，4 周）与 post（2015-04-06 至 04-27，4 周）｜7×8 = 56 格，无缺失。",
)
ws.cell(row=3, column=1, value="")
ws.cell(row=3, column=2, value="市场 / 官方地区全名")
ws.merge_cells(start_row=3, start_column=1, end_row=4, end_column=1)
ws.merge_cells(start_row=3, start_column=2, end_row=4, end_column=2)
for rr, cc in [(3, 1), (3, 2), (4, 1), (4, 2)]:
    cell = ws.cell(rr, cc)
    cell.fill = PatternFill("solid", fgColor=TEAL)
    cell.font = Font(name=FONT, size=10, bold=True, color=WHITE)
    cell.alignment = ALIGN_CENTER
    cell.border = BORDER
# group header
ws.merge_cells(start_row=3, start_column=3, end_row=3, end_column=6)
ws.cell(row=3, column=3, value="pre（公告前，4 周）")
ws.merge_cells(start_row=3, start_column=7, end_row=3, end_column=10)
ws.cell(row=3, column=7, value="post（生效后，4 周）")
for cc in range(3, 11):
    cell = ws.cell(row=3, column=cc)
    cell.fill = PatternFill("solid", fgColor=TEAL if cc <= 6 else NAVY)
    cell.font = Font(name=FONT, size=10, bold=True, color=WHITE)
    cell.alignment = ALIGN_CENTER
    cell.border = BORDER
for j, d in enumerate(dates_cols, 3):
    cell = ws.cell(row=4, column=j, value=d)
    cell.fill = PatternFill("solid", fgColor=TEAL_PALE if j <= 6 else ICE)
    cell.font = Font(name=FONT, size=10, bold=True, color=INK)
    cell.alignment = ALIGN_CENTER
    cell.border = BORDER
ws.row_dimensions[3].height = 22
ws.row_dimensions[4].height = 23
rr = 5
for i, rec in wide.iterrows():
    ws.cell(rr, 1, rec["market_code"]).alignment = ALIGN_CENTER
    ws.cell(rr, 2, rec["region"]).alignment = ALIGN_WRAP
    for j, d in enumerate(dates_cols, 3):
        cell = ws.cell(rr, j, float(rec[d]))
        cell.number_format = "0.0"
        cell.alignment = Alignment(horizontal="right", vertical="center")
    for cc in range(1, 11):
        cell = ws.cell(rr, cc)
        cell.border = BORDER
        if rec["market_code"] == "NEAR":
            cell.fill = PatternFill("solid", fgColor=AMBER)
            f = Font(name=FONT, size=10, color=INK, bold=True)
        else:
            cell.fill = PatternFill("solid", fgColor=WHITE if i % 2 == 0 else ZEBRA)
            f = Font(name=FONT, size=10, color=INK, bold=(cc == 1))
        if cc not in (1, 2) or rec["market_code"] != "NEAR":
            cell.font = f
        else:
            cell.font = f
    ws.row_dimensions[rr].height = 24
    rr += 1
r = rr + 1
r = note_block(ws, r, 10,
               "定位示例（也是验收锚点）：NEAR 的 2015-02-23 = 100.4，在 gas_weekly_2015.pdf 印刷页 3，行标签 “7. Gatineau (00-15 km de l'Ontario)”，第 8 个日期列，原始格 “100,4”；"
               "NEAR 的 2015-04-06 = 104.7，在印刷页 6，同一行，第 3 个日期列，原始格 “104,7”。两处均与 PDF 文字层一致。",
               fill=AMBER, color="6B4700", bold=True)
r = note_block(ws, r, 10,
                "2015-03-23、2015-03-30 为 transition，故意不在这张 7×8 主窗表里，但仍完整保留在 04_panel_v2.csv 的 364 行中。"
               "黄色 NEAR 为低剂量处理市场，其余六行按任务为 OUTER（低剂量比较）及五个候选对照；角色不代表本数据已检验平行趋势。"
                "长表（整洁数据）请用 04_panel_v2.csv；本表只是 56 格可视化子集。")
r = note_block(ws, r, 10,
               "数值来源：04_mainwindow_gas_7x8.csv；按 (market_code, week_label) 与长表逐格相等。行顺序同 markets.csv：NEAR、OUTER、COLLINES、NORTH、JOLIETTE、ROUYN、MONTREAL。"
               "四序列的主窗全量 PDF 回查（1,456 = 4×7×52 格）见 04_pdf_cell_check_weekly2015.csv；本工作簿 06 展示其中汽油主窗 56 格。",
               fill=ICE, color=MUTED, size=9)
finish_sheet(ws, freeze="C5", tab_color=TEAL)

# ===========================================================================
# 05 六核心覆盖
# ===========================================================================
ws = wb.create_sheet("05_六核心覆盖")
cw = [12, 62, 12, 17, 12, 13, 14, 16]
widths(ws, cw)
r = title_bar(
    ws, 1, len(cw), "05｜六核心市场 × 四序列的共同覆盖",
    "六核心 = NEAR + COLLINES、NORTH、JOLIETTE、ROUYN、MONTREAL（不含 OUTER）。任务要求的 gas / diesel / PME 各 52 周；premium 也全 52 周。来源：04_core6_coverage.csv。",
)
r += 1
r = header_row(ws, r, ["market_code", "官方地区全名", "series", "price_field", "应有周数", "非缺失周数", "覆盖率", "PDF 回查匹配格数"])
cov = pd.read_csv(DELIVERY / "04_core6_coverage.csv", encoding="utf-8-sig")
for i, rec in cov.iterrows():
    r = data_rows(ws, r, [[rec["market_code"], rec["region"], rec["series"], rec["price_field"],
                           int(rec["weeks_expected"]), int(rec["weeks_nonmissing"]), float(rec["coverage_ratio"]),
                           int(rec["pdf_cells_matched"])]], fmts={5: "0", 6: "0", 7: "0.0000", 8: "0"}, height=22)
cov_last_data = r - 1
r += 1
r = note_block(ws, r, len(cw),
               "全部 24 行（6 市场×4 序列）覆盖率均为 1.0000，各 52/52 周；四序列 × 七市场全 1,456 格 PDF 回查全部匹配。"
               "六核心全年 panel 子样本 =6×52=312 行；六核心主窗（pre+post）=6×8=48 行。"
               "对主计量（5号）：共同可用样本为六核心 × 52 周 × 四序列，共 312×4=1,248 个不缺失价格格；不含 OUTER 的 208 个已回查价格格。",
               fill=GREEN, color="174C2B", bold=True)
finish_sheet(ws, freeze="C5", auto_filter=f"A4:H{cov_last_data}", tab_color=TEAL_2)

# ===========================================================================
# 06 PDF 汽油主窗回查
# ===========================================================================
ws = wb.create_sheet("06_PDF汽油主窗回查")
pw = [11, 50, 11.5, 11, 11, 11, 10, 9, 28, 9, 9, 52, 10, 11.5, 10, 10, 13, 14]
widths(ws, pw)
r = title_bar(
    ws, 1, len(pw), "06｜PDF 逐格回查（展示：汽油主窗 56 格）",
    "核验对象：长表面板的 gas_cpl 与 gas_weekly_2015.pdf 原表格逐格对照。完整 1,456 格（gas / premium / diesel / pme × 七市场 × 52 周）见同目录 04_pdf_cell_check_weekly2015.csv。",
)
r += 1
r = header_row(ws, r, ["市场", "地区（面板全名）", "周标签", "窗口", "面板值", "PDF 值", "PDF 原格", "一致",
                        "PDF 来源（仓库相对路径）", "印刷页", "总页数", "PDF 行标签原文", "日期列序号", "日期列对应",
                        "页首行号", "地区行行号", "页脚修订日", "PDF 元数据创建日"], height=38)
chk = pd.read_csv(DELIVERY / "04_pdf_cell_check_weekly2015.csv", encoding="utf-8-sig")
gas_main = chk[(chk["series"] == "gas") & (chk["window"].isin(["pre", "post"]))].copy()
order = {m: i for i, m in enumerate(AUDIT["market_roles"].keys())}
gas_main["_o"] = gas_main["market_code"].map(order)
gas_main = gas_main.sort_values(["_o", "week_label"])
pdf_rows = []
for i, rec in gas_main.iterrows():
    pdf_rows.append([
        rec["market_code"], rec["region"], rec["week_label"], rec["window"], float(rec["panel_value_cpl"]),
        float(rec["pdf_value_cpl"]), rec["pdf_cell_raw"], "TRUE" if bool(rec["match"]) else "FALSE", rec["source_pdf"],
        int(rec["pdf_printed_page"]), int(rec["pdf_total_pages"]), rec["pdf_row_label_raw"],
        int(rec["pdf_col_index_1based"]), rec["pdf_col_date"], int(rec["pdf_header_line_1based"]),
        int(rec["pdf_row_line_1based"]), rec["page_revision_date"] if pd.notna(rec["page_revision_date"]) else "",
        rec["pdf_metadata_creation_date"],
    ])
r = data_rows(ws, r, pdf_rows, fmts={5: "0.0", 6: "0.0", 10: "0", 11: "0", 13: "0", 15: "0", 16: "0"}, height=36)
pdf_last_data = r - 1
# Mixing numbers (centred) with strings (wrapped) is easier to scan when all
# cells in this wide evidence matrix share one vertical alignment.
for rr in range(pdf_last_data - len(pdf_rows) + 1, pdf_last_data + 1):
    for cc in range(1, len(pw) + 1):
        a = ws.cell(rr, cc).alignment
        ws.cell(rr, cc).alignment = Alignment(
            horizontal=a.horizontal or "center", vertical="center", wrap_text=bool(a.wrap_text)
        )
# highlight anchor rows
for rr in range(r - len(pdf_rows), r):
    if ws.cell(rr, 1).value == "NEAR" and ws.cell(rr, 3).value in ("2015-02-23", "2015-04-06"):
        for cc in range(1, len(pw) + 1):
            ws.cell(rr, cc).fill = PatternFill("solid", fgColor=AMBER)
        for cc in (1, 3, 5, 10, 13):
            cell = ws.cell(rr, cc)
            cell.font = Font(name=FONT, size=10, bold=True, color="6B4700")
r += 1
r = note_block(ws, r, len(pw),
               "读表：黄色两行是要求重点抽查的 NEAR 2015-02-23 与 2015-04-06。可比对 PDF 的印刷页码、原行标签、原始小数逗号格、日期列号。"
               "整张 2015 四序列的汇总均为 target=located=matched=364，mismatched=0；本展示表 56 行也全部一致。",
               fill=GREEN, color="174C2B", bold=True)
r = note_block(ws, r, len(pw),
               "版本说明：gas、premium 的页脚有 “Données révisées le 2016-03-07”，PDF 元数据创建日也均为 2016-03-07；diesel 页脚未见修订日期（元数据创建日 2016-01-08），PME 页脚未见修订日期（元数据创建日 2019-04-03）。"
               "元数据日期不等于官方纸面修订日，工作表区分两列。页首行号 / 地区行行号指该印刷页经 pdftotext -layout -enc UTF-8 提取文本的 1-based 行号，不是 PDF 物理坐标。")
r = note_block(ws, r, len(pw),
               "定位锚点：2015-02-23 NEAR → gas_weekly_2015.pdf 印刷页 3，日期列 2015-01-05…2015-03-16 的第 8 列，地区行 “7. Gatineau (00-15 km de l'Ontario)”；"
               "2015-04-06 NEAR → 印刷页 6，日期列 2015-03-23…2015-06-01 的第 3 列，同一地区行。完整定位字段与所有 1,456 行均在回查 CSV 中。",
               fill=ICE, size=9)
finish_sheet(ws, freeze="D5", auto_filter=f"A4:R{pdf_last_data}", tab_color=GOLD)

# ===========================================================================
# 07 日度另存概览
# ===========================================================================
ws = wb.create_sheet("07_日度另存概览")
rw = [22, 16, 16, 16, 19, 19, 27, 60, 17, 20]
widths(ws, rw)
r = title_bar(
    ws, 1, len(rw), "07｜日度来源另存：覆盖概览（不并入主面板）",
    "日度价按日另存于 04_daily_prices.csv（55,049 行，含来源与地区），本表仅概览。来源：04_audit_summary.json → daily_coverage。",
)
r += 1
r = header_row(ws, r, ["source", "行数", "地区数", "日期数", "最早日期", "最晚日期", "与市场全名精确相同的行数", "精确匹配到的 market_code（仅名称审计）", "是否进入主面板", "粒度"])
daily_total = 0
for d in AUDIT["daily_coverage"]:
    daily_total += d["rows"]
    r = data_rows(ws, r, [[d["source"], d["rows"], d["n_regions"], d["n_dates"], d["date_min"], d["date_max"],
                           d["n_rows_with_exact_market_name"], d["matched_market_codes"],
                           "否（0）" if d["used_in_main_panel"] == 0 else d["used_in_main_panel"], "daily"]],
                  fmts={2: "#,##0", 3: "#,##0", 4: "#,##0", 7: "#,##0"}, height=32)
r = note_block(ws, r, len(rw),
               f"合计日度另存 {daily_total:,} 行 = 13,800 + 17,043 + 24,206。仅表示另存价格记录数，不是主面板样本量，不与周度364相加。"
               "gas_daily_2014/2015 的地区分类为 69 个更细的地名，七市场中仅 Rouyn-Noranda 与周表的名称完全相同；"
               "IQCA 日度表虽有七市场同名，但按日发布而非周表的周三调查，不能未经预先口径直接替换或混入。",
               fill=AMBER, color="6B4700", bold=True)
r = note_block(ws, r, len(rw),
    "gas_daily_2015 的 247 个日度日期从 2015-01-05 到 2015-12-29。该区间内缺失的工作日（周一至周五）共 10 个："
    + "、".join(AUDIT["daily_gas_2015_weekdays_absent_inside_range"])
    + "。复活节期间缺 2015-04-03（Good Friday）与 2015-04-06（Easter Monday），2015-04-07 恢复。"
    "这些是日度来源的缺失，不表示周度表缺失；不要用日度缺口推断周度缺口。主窗口内周度 pre/post 四周仍各有完整价格。", fill=ICE)
r = note_block(ws, r, len(rw),
               "字段：04_daily_prices.csv = source, source_description, region, date, cents_per_litre, granularity（daily）, matched_qc_market_code_exact, used_in_main_panel（0）。"
               "该文件的 exact 匹配仅是名称审计，不构成周度映射。若要建日度子研究，须自行处理地区对应、工作日/节假日与口径，先与主计量约定。", fill=ICE, size=9)
finish_sheet(ws, freeze="B5", tab_color=TEAL_2)

# ===========================================================================
# 08 Ontario 辅助
# ===========================================================================
ws = wb.create_sheet("08_渥太华辅助摘要")
ow = [25, 100]
widths(ws, ow)
r = title_bar(ws, 1, 2, "08｜安大略省渥太华普通汽油：仅外部辅助",
               "来源 sources/ontario_weekly.csv 的 Ottawa 列；提取为 04_aux_ontario_regular_2015_2016.csv（104 行）；不进 04_panel_v2.csv。")
r += 1
ont = AUDIT["ontario_aux_summary"]
pairs = [
    ("筛选条件", ont["filter"]),
    ("样本行数", f'{ont["rows"]} 行（2015 年 {ont["rows_2015"]} 行；2016 年 {ont["rows_2016"]} 行）'),
    ("日期星期分布", str(ont["weekday_counts"]) + "（原始 Date 的星期；并不是所有都周一）"),
    ("与魁北克 2015 周标签字面相同", f'{ont["exact_matches_to_quebec_week_label_2015"]} / 52 个日期；仅是日期字符串相同数，不代表官方对齐规则。'),
    ("是否入主面板", "否（used_in_main_panel = false）"),
    ("数值范围（Ottawa，¢/L）", "76.9–121.1；104 行非缺失。均为普通汽油 “Regular Unleaded Gasoline” 行。"),
    ("解读与限制", str(ont["note"]) + " 不把 Ottawa 并入魁北克任一 market_code，不擅自把周二/周三日期平移成周一。若未来要做边界对照，应另行预注册对齐规则与来源口径。"),
    ("文件", "04_aux_ontario_regular_2015_2016.csv；列为 date, weekday, study_year, ottawa_regular_cpl, fuel_type_en, fuel_type_fr, source_file, exact_match_quebec_week_label_same_year。"),
]
for label, val in pairs:
    ws.cell(row=r, column=1, value=label)
    ws.cell(row=r, column=2, value=val)
    for cc in (1, 2):
        cell = ws.cell(r, cc)
        cell.fill = PatternFill("solid", fgColor=ICE if r % 2 == 0 else WHITE)
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        cell.font = Font(name=FONT, size=10, color=INK, bold=(cc == 1))
    ww = sum(1 if ord(ch) > 127 else 0.55 for ch in val)
    ws.row_dimensions[r].height = max(24, (int(ww / 66) + (1 if ww % 66 else 0)) * 15 + 7)
    r += 1
r += 1
r = note_block(ws, r, 2,
               "为什么不入面板：04号任务的主表是魁北克监管局七个市场；Ontario 原始序列是另一辖区、另一采集频率/日期星期，只适合作为辅助核对的待议材料。"
               "本版没有把它用于任何回归或对齐推断。", fill=AMBER, color="6B4700", bold=True)
finish_sheet(ws, tab_color=GOLD)

# ===========================================================================
# 09 指南方法摘录
# ===========================================================================
ws = wb.create_sheet("09_指南方法摘录")
gw = [10, 22, 76, 62, 26]
widths(ws, gw)
GUIDE_SHA = "（未找到本地副本）"
guide_copy = DELIVERY / "reference" / "Guide_methodologique_Partie1_2026.pdf"
if guide_copy.exists():
    GUIDE_SHA = sha256(guide_copy)
r = title_bar(
    ws, 1, len(gw), "09｜官方方法指南摘录：读数字前先看口径",
    "外部方法资料，不是仓库原始 sources 中的价格数据。Régie de l’énergie du Québec《GUIDE MÉTHODOLOGIQUE… Partie 1》，2026 版，Dernière mise à jour : 7 mai 2026，37 页。本地原样快照：reference/Guide_methodologique_Partie1_2026.pdf。",
)
r += 1
r = header_row(ws, r, ["印刷页", "小节 / 主题", "原文摘录（法语；省略号表示缩略）", "对 04 数据的含义（解读，不是原文）", "证据定位"])
quotes = [
    ("12", "§4.2 PME 与 IQCA",
     "« Jusqu’au 3 septembre 2021, la Régie publiait aussi la donnée équivalente à l’IQCA sur une base hebdomadaire, désignée comme le Prix minimum estimé (PME). … la Régie a cessé de publier le PME qui était affiché sur son site internet tous les vendredis, puisque l’IQCA présente les mêmes informations quotidiennement. »",
     "确认 2015 的 pme_weekly 属于 PME 的历史周度序列：它是与 IQCA 等价的成本/最低价参考指标，不是站级成交价，也不是普通汽油展示均价的同义词。pme_cpl 保留原值，不当作 gas_cpl 的替代或缺口填充。",
     "PDF 印刷页 12；guide1.txt 约 491–494 行"),
    ("13", "§4.3 普通汽油日度 RQE",
     "« Depuis juin 2007, la Régie publie aussi un Relevé quotidien des prix de l’essence ordinaire (RQE) … Les prix sont envoyés … tous les jours ouvrables, généralement avant 9h … Les résultats du RQE sont publiés chaque jour vers 10 h sous forme de moyenne par sous-régions. »",
     "解释为何日度汽油来源是 RQE 的次区域日均价；它按日发布、地区划分更细，与七市场周度展示均价不是同一表格。只能另存；同名 Rouyn-Noranda 的存在也不构成自动合并规则。",
     "PDF 印刷页 13；guide1.txt 约 537–543 行"),
    ("18", "§5.2 2015 所处周度制度",
     "« Depuis décembre 1997 et jusqu’au 31 décembre 2022, la Régie relevait, tous les mercredis, les prix de l’essence ordinaire, de l’essence super et du carburant diesel. Les résultats de ce relevé étaient publiés généralement le vendredi … Ces résultats reflétaient la situation du marché le mercredi matin. »",
     "2015 年的普通、优质、柴油周度价是星期三上午市场状况的抽样调查结果，通常星期五发布。可是仓库 PDF 的日期列头都是星期一。指南这一页没有解释列头与星期三的换算；故 week_label 只照录列头，和实际调查日的映射【待核实】，不要宣称它本身就是调查日。",
     "PDF 印刷页 18；guide1.txt 约 698–701 行"),
    ("18", "§5.2 周度样本规模",
     "« À partir du 7 juillet 2014 et jusqu’au 31 décembre 2022, le relevé portait sur les données d’environ 860 essenceries réparties dans près de 370 localités et arrondissements des 17 régions administratives du Québec. »",
     "2015 周度价对应约 860 个站、近 370 个地方/区的抽样调查，价格是地区级均值而非全部加油站的普查，也不是站级微观观测。样本标准误/抽样设计不应被忽略。",
     "PDF 印刷页 18；guide1.txt 约 706–708 行"),
    ("20", "§5.4 公告中的展示均价",
     "« Auparavant, les prix moyens à la pompe correspondaient à ceux du mercredi précédant, collectés à partir du relevé hebdomadaire des prix de l’essence et du carburant diesel. »",
     "再次支持 2023 年以前的周度展示均价来自星期三调查。它仍不解释 PDF 的星期一列头；不得据此自行把 week_label 加两天或减两天。",
     "PDF 印刷页 20；guide1.txt 约 798–801 行"),
    ("29", "§10.4 GST / QST 的税基",
     "« La TPS est calculée sur le prix de vente. Le taux actuel … [est] de 5 %. Depuis le 1er janvier 2013, la TVQ est calculée sur le prix de vente excluant la TPS. Le taux en vigueur depuis cette date est de 9,975 %. »",
     "仅是联邦销售税 + 魁省销售税级联结构的一般线索：GST 5% 打在售价上，QST 9.975% 打在不含 GST 的售价上，不能把两者百分点直接加到燃油税上。它不是 2015 年逐市场有效汽油税额表；2号税额表按相加口径 1+5%+9.975% 计算，本组仅作数值核对，具体税负、减免与原始法规仍按2号证据档位保留待核，不宣称本组已独立核法。",
     "PDF 印刷页 29；guide1.txt 约 1173–1176 行"),
    ("36", "Note 5：展示价与 PME 的税前差",
     "« … les écarts hors taxes (différence entre le prix moyen affiché et le PME, le tout hors taxe). »",
     "监管局某些比较会把展示均价和 PME 都放到不含税口径再作差，说明两者不能默认含税口径相同。v1/v2 的价格列只保留公开表原始水平，未做去税；不要把 PME 与 gas 的差直接解释为税前价差，更不要用 PME 推税额。",
     "PDF 印刷页 36；guide1.txt 约 1471–1473 行"),
]
for page, topic, quote, meaning, loc in quotes:
    r = data_rows(ws, r, [[page, topic, quote, meaning, loc]], height=None)
    # tall text rows
    ws.row_dimensions[r - 1].height = 118
    ws.cell(r - 1, 1).alignment = ALIGN_CENTER
r += 1
r = note_block(ws, r, len(gw),
               "证据与版本：本地 PDF SHA-256 = " + GUIDE_SHA + "。以上摘录由该 PDF 的文本层核对；行号是参考提取文本 guide1.txt（可能随抽取工具改变），页码按 PDF 印刷页。"
               "此指南版本日期为 2026-05-07，并非 2015 年当时生效的法规版本；它用于解释方法的一般制度，不能代替 2015 年税率/法规原文。"
               "因此本组对指南本身的调查日映射、PME含税处理等仍留【待核实】，不用今天的一般描述硬填历史数值；tax_change_cpl 已另据2号成员表映射回填，其证据档位与待核限制见工作表12–14，不由本指南直接推得。",
               fill=AMBER, color="6B4700", bold=True)
r = note_block(ws, r, len(gw),
               "抓取/核对日期：2026-12-30。该指南不在仓库原始 sources 的九个 PDF 中，是数据组另取的外部方法证据；放在 reference/ 只为可追溯，不参与 pilot.py 提取或哈希清单的九源原始数字。"
               "如需复核，可搜索标题 “GUIDE MÉTHODOLOGIQUE POUR L’ÉTABLISSEMENT DES DIFFÉRENTS RELEVÉS SUR LES PRODUITS PÉTROLIERS Partie 1 Procédures et définitions” 的 2026 版并比对上述 SHA-256。",
               fill=ICE, color=MUTED, size=9)
finish_sheet(ws, tab_color=GOLD)

# ===========================================================================
# 10 版本与哈希
# ===========================================================================
ws = wb.create_sheet("10_版本与哈希")
hw = [24, 62, 16, 68, 26]
widths(ws, hw)
r = title_bar(
    ws, 1, len(hw), "10｜数据版本、上游校验与交付文件哈希",
    "快照读取日 2026-12-30；价格数据短提交 bb1b733，2号税额表来自 main eddd012。哈希为 SHA-256。最终全套（含本工作簿、Word、报告）的清单见同目录 04_SHA256SUMS.txt。",
)
r += 1
r = section_bar(ws, r, len(hw), "A. 上游输入（仓库根目录相对路径）")
r = header_row(ws, r, ["类型", "路径", "字节数", "SHA-256", "核验 / 备注"])
inp = AUDIT["inputs"]
up_rows = []
for key, label in [("extracted_prices", "pilot 提取 CSV（种子）"), ("source_manifest", "九源清单 CSV"), ("markets", "七市场定义 CSV")]:
    p = ROOT / inp[key + "_path"]
    actual = sha256(p) if p.exists() else "文件缺失"
    ok = "与审计记录一致" if actual == inp[key + "_sha256"] else "与审计记录不一致"
    up_rows.append([label, inp[key + "_path"], p.stat().st_size if p.exists() else None, inp[key + "_sha256"], ok])
for s in inp["sources_hash_check"]:
    p = ROOT / s["file"]
    up_rows.append(["源 PDF", s["file"], p.stat().st_size if p.exists() else None, s["sha256"],
                    "与 source_manifest 一致" if s["matches_manifest"] else "不一致"])
for sf in taxmeta["snapshot_files"]:
    p = ROOT / sf["path"]
    actual = sha256(p) if p.exists() else "文件缺失"
    up_rows.append(["2号成员冻结副本", sf["path"], p.stat().st_size if p.exists() else None, sf["sha256"],
                    "与2号快照记录一致" if actual == sf["sha256"] else "与快照记录不一致"])
r = data_rows(ws, r, up_rows, fmts={3: "#,##0"}, height=28)
r += 1
r = section_bar(ws, r, len(hw), "B. 04号数据组本轮数据 / 脚本产物（生成时哈希）")
r = header_row(ws, r, ["类型", "team/04/delivery/ 相对路径", "字节数", "SHA-256", "说明"])
data_files = [
    ("主数据面板（最终）", "04_panel_v2.csv"), ("主窗汽油7×8", "04_mainwindow_gas_7x8.csv"),
    ("日度另存长表", "04_daily_prices.csv"), ("日度覆盖概览", "04_daily_coverage.csv"),
    ("安省辅助摘录", "04_aux_ontario_regular_2015_2016.csv"), ("PDF逐格回查", "04_pdf_cell_check_weekly2015.csv"),
    ("六核心覆盖", "04_core6_coverage.csv"), ("审计汇总JSON", "04_audit_summary.json"),
    ("构建脚本", "04_build_panel.py"),
]
deliv_rows = []
for typ, fn in data_files:
    p = DELIVERY / fn
    if p.exists():
        deliv_rows.append([typ, fn, p.stat().st_size, sha256(p), "生成时实际计算"])
if guide_copy.exists():
    deliv_rows.append(["外部方法参考", "reference/Guide_methodologique_Partie1_2026.pdf", guide_copy.stat().st_size,
                       GUIDE_SHA, "官方指南原样快照；非九源原始价格"])
r = data_rows(ws, r, deliv_rows, fmts={3: "#,##0"}, height=28)
r = note_block(ws, r, len(hw),
               "版本辨识：04-panel-v2 是最终数据/审计版本；本工作簿封面日期与 JSON built_at_utc 不同时，以 JSON 的 UTC 审计时间为生成依据。"
               "哈希用于核对字节是否被改动；它不证明税额或因果结论正确。"
               "本表写入时 04_字典与缺失.xlsx、04_数据与样本.docx、运行说明、验证报告及本脚本后续的哈希由 04_SHA256SUMS.txt 统一列出；避免自引用哈希循环。", fill=ICE)
finish_sheet(ws, tab_color=GOLD)

# ===========================================================================
# 11 口径提醒
# ===========================================================================
ws = wb.create_sheet("11_口径与使用提醒")
rw = [7, 25, 104, 55]
widths(ws, rw)
r = title_bar(ws, 1, len(rw), "11｜口径提醒与使用边界（提交前请读）",
              "这些是数据组v2的使用说明；【待核实】项不得在未取得相应原始凭证时自行填值。")
r += 1
r = header_row(ws, r, ["编号", "主题", "说明", "建议动作 / 影响的队友"])
notes = [
    ("N01", "周标签不等于已证实调查日", "PDF 四张2015周表的列头日期都是星期一；指南 p18§5.2、p20§5.4 说明 2015 所处制度是星期三上午调查、通常星期五发布。指南没有给出把星期一列头映射到星期三调查日的方法。", "week_label 仅作周标识，合并/事件窗口按任务给定。调查日映射标【待核实】；不要擅自±2天。主计量/稳健性若需按调查日，先核对历史原表或监管局说明。"),
    ("N02", "税额 v2 已回填；零是2号映射基准，不是本组实测", "tax_change_cpl 非缺失364/364：NEAR +3.45、OUTER +1.15、其余五市场 0.00 ¢/L；正=减税力度、负=增税，含税全额传导基准。数值是2号表 I 列取反；tax_evidence_status 显示：近/外两档为中等证据且权重待核，三个指定区为零的中高证据待核，ROUYN为参考零暴露且待核，MONTREAL为中高证据/ARTM恒定。", "5/6号可用作含税基准力度，但须保留证据档位：不可把0.00称为实测无税负、更不可把映射值当因果效应；不得擅自改符号/除税。正式估计若需税负精确结论，先与2号核原始税额表、法定档、指定区、ARTM权重与生效日；本组只做数据映射与一致性核对。"),
    ("N03", "主窗口定义是任务规则", "pre=2015-02-23、03-02、03-09、03-16；post=04-06、04-13、04-20、04-27；03-23与03-30是transition，不纳入主窗；outside是其余42周。主窗 seven markets =56格；六核心=48行。", "筛样本请用 window ∈ {pre,post} 或 in_core6 等明确条件。transition和outside只是标记，没有从364行中删掉。任何窗口变化（例如把过渡周计入post）须报告对样本量和结果的影响。"),
    ("N04", "市场角色不是已验证的因果对照", "NEAR=near，OUTER=outer，另外五个为 candidate_control；OUTER保留在七市场平衡面板但 in_core6=0。候选对照的平行趋势/构成/政策暴露未在本数据任务中检验。", "主计量负责识别假设检验；数据组只交结构标签。不得把 candidate_control 说成已证实有效对照，也不要把OUTER当处理核心样本。"),
     ("N05", "四个价格列的单位和概念", "均为正的每升加分（¢/L）公布价格水平：gas/premium/diesel为周度展示均价，pme为最低估算价成本指标（指南p12§4.2、p36注5）。一位小数保留原表精度。", "不要当百分比、税率或实际税额；不要同比不同概念（gas与PME不可互换）。比较前取差要明确基准；价格按名义公布值保留，v1/v2均未平减。"),
    ("N06", "日度与周度不能直接混用", "04_daily_prices.csv 的55,049行是另存：gas_daily_2014（69地区/200日）、gas_daily_2015（69/247日）按细地区发布，仅ROUYN名称与周表七市场相同；iqca_daily_2015（98地区/247日）有七市场同名但为日度IQCA。", "不要把日度按周一抽取或平均后冒充 gas_weekly_2015。日度仅另存；若要做日度研究需另立数据版本、地区对应、假日处理与预注册。2015-04-03与04-06日度汽油缺失，周度主窗不受影响。"),
    ("N07", "Ontario Ottawa只是辅助", "04_aux_ontario_regular_2015_2016.csv 104行是安省普通汽油，Ottawa日期主要是周一/周二（2015-2016 weekday分布见JSON），仅46个2015日期与魁北克周标签字面相同，不代表同一调查日。", "不入魁北克主面板、不擅自平移日期、不当作外生对照。若做边界稳健性须单独约定并报告。"),
    ("N08", "编码与缺失的机器读取", "面板CSV为utf-8-sig、逗号分隔、LF，数值小数点；v2十二个字段均非缺失。价格1位小数、tax_change_cpl两位定长（3.45/1.15/0.00），pandas读为数值；若将来重跑发现源缺失，空字段才是NaN。", "读入时不要无故 fillna(0)，保留类型与精度。JSON的missing_counts为机器可读凭证；源缺失时先停下查源，不擅自插值或借邻区。0.00是2号映射基准而非缺失。"),
    ("N09", "2016周表存在但未进最终面板", "仓库有 gas_weekly_2016、diesel_weekly_2016 各52周/93区；本版按2015年主窗口及任务以 gas_weekly_2015 为种子，仅纳入2015，不使用2016；premium/pme无2016文件。", "本稿样本=2015七市场；v2指含税回填后的最终数据版本，不是跨年度版本。跨年度扩展不是本任务默认；若以后要做须另立版本并考虑税制/口径差异。"),
    ("N10", "版本与修订日期要区分", "2015四张周表均已逐格回查1456/1456一致。gas/premium页脚与元数据创建日均为2016-03-07；diesel元数据创建日2016-01-08（页脚未见修订日）；PME元数据创建日2019-04-03（页脚未见修订日）。官方指南是2026-05-07版，仅作方法参考，不是2015年法规原文。", "引用数据写仓库快照/pilot提取哈希与04-panel-v2；不要把PDF元数据创建日伪称纸面修订日，也不要把2026指南现行税率当2015有效税负。调查日与原始税负细节仍可能有待核项。"),
    ("N11", "本轮只做数据，不报告因果或价格变化结论", "v2最终交付可追溯的平衡面板、字典、回查与2号税额映射。政策试算价差、正式因果估计、传导率等由主计量/稳健性按各自任务完成；税额列是按2号基准回填，不是本组的政策效应估计。", "5/6号可用价格列与window，并在涉税分析保留tax_evidence_status档位与原始限制。引用时注明04-panel-v2和生成脚本；改窗口、市场名单或税额须另出版本并记录影响。"),
]
for no, topic, desc, action in notes:
    r = data_rows(ws, r, [[no, topic, desc, action]], height=None)
    w1 = sum(1 if ord(ch) > 127 else 0.55 for ch in desc)
    w2 = sum(1 if ord(ch) > 127 else 0.55 for ch in action)
    lines = max(int(w1 / 56) + 1, int(w2 / 29) + 1, 2)
    ws.row_dimensions[r - 1].height = max(36, lines * 15 + 8)
    ws.cell(r - 1, 1).alignment = ALIGN_CENTER
    ws.cell(r - 1, 2).font = Font(name=FONT, size=10, bold=True, color=INK)
r = note_block(ws, r, len(rw),
               "以上提醒链接到可核查位置：字段定义见01；步骤/剔除见02；缺失/合并见03；PDF逐格见06与04_pdf_cell_check_weekly2015.csv；原文指南见09及reference/中的原样PDF；版本哈希见10；复现见运行说明与04_validate_deliverables.py。",
               fill=ICE, color=MUTED, size=9)
finish_sheet(ws, tab_color=RED)

# ===========================================================================
# 12 税额回填与证据（v2 新增）
# ===========================================================================
taxrows = AUDIT["tax_assignments"]
ws = wb.create_sheet("12_税额回填与证据")
tw = [15, 44, 15, 50, 16, 17, 17, 17, 31, 31, 32, 40, 56, 35]
widths(ws, tw)
r = title_bar(
    ws, 1, len(tw), "12｜2号税额回填、取反符号与证据边界（v2 最终）",
    "唯一来源：team/02/02_税额.xlsx（2号成员 v1.0，main eddd012；冻结副本在 reference/member02_v1_0/）。本表只回填与核对2号映射，不把其待核事项升级为本组已核实。",
)
r += 1
r = section_bar(ws, r, len(tw), "A. 逐市场回填（7 行源自2号『七市场税额表』；同一值复制到该市场 52 个周观测）")
r = header_row(ws, r, ["market_code", "官方地区全名", "本面板 tax_change_cpl（¢/L）", "tax_evidence_status（原样）", "2号 I 列：含税价格方向（¢/L）", "2号采用的不含税增量（¢/L）", "2号 IQCA 反推不含税增量（¢/L）", "2号 J 列：相对Rouyn跳变（¢/L）", "2号 D：改革前税前档位（原文）", "2号 E：改革后税前档位（原文）", "2号 F：法定增量（原文）", "2号 G：样本有效增量（原文）", "2号证据档位原文", "2号价格生效日（原文）"], height=45)
tax_table = []
for a in taxrows:
    tax_table.append([
        a["market_code"], a["region"], a["tax_change_cpl"], a["status"],
        a["member02_I_signed_price_direction_cpl"], a["member02_effective_untaxed_increment_cpl_used"],
        a["member02_iqca_inferred_untaxed_cpl"], a["member02_J_iqca_relative_jump_cpl"],
        a["member02_D_before_untaxed_raw"], a["member02_E_after_untaxed_raw"],
        a["member02_F_statutory_increment_raw"], a["member02_G_sample_effective_increment_raw"],
        a["member02_evidence_raw"], a["member02_price_effective_date_raw"],
    ])
r = data_rows(ws, r, tax_table, fmts={3: "0.00;-0.00;0.00", 5: "0.00;-0.00;0.00", 6: "0.00", 7: "0.00", 8: "0.00;-0.00;0.00"}, height=46)
# 回填列 mild highlight: tax_change is our deliverable value.
for rr in range(r - len(tax_table), r):
    ws.cell(rr, 3).font = Font(name=FONT, size=10, bold=True, color="174C2B")
    ws.cell(rr, 3).fill = PatternFill("solid", fgColor=GREEN)
r += 1
r = section_bar(ws, r, len(tw), "B. 口径、计算与不能越过的证据边界（来自2号表/交接与审计 JSON）")
r = note_block(ws, r, len(tw),
               "读法与符号：本面板第3列 = −（2号 I 列）。I 是含税全额传导的价格方向（负=减税）；本列正=减税力度。"
               "NEAR：I=−3.45→+3.45；OUTER：−1.15→+1.15；其余五市场 I≈0→0.00。"
               "定义：" + taxmeta["definition"] + " 差额：近−外=3.45−1.15=2.30；近−零对照=3.45；不是回归估计或处理效应。",
               fill=GREEN, color="174C2B", bold=True)
r = note_block(ws, r, len(tw),
               "反推与乘数：NEAR 的 IQCA 差分反推不含税站点增量约3.00，OUTER约0.96≈1.00；2号采用名义3.00/1.00，再乘相加口径 1 + GST 5% + QST 9.975% = 1.149750，得 I=−3.45/−1.15（按0.01 ¢/L四舍五入）。"
               "复合口径 (1+5%)×(1+9.975%)≈1.154737，对应约3.46/1.15，差0.01留作稳健性说明。"
               "本脚本不重新按未取整增量覆盖2号 I 值；不除税、不改符号。公式原表见13，IQCA原表见14。",
               fill=ICE)
r = note_block(ws, r, len(tw),
               "2号交接的限定（原文要点，必须随数值保留）：\n" + "\n".join("• " + x for x in taxmeta["member02_qualifications"]),
               fill=AMBER, color="6B4700", bold=True)
r = note_block(ws, r, len(tw),
               "冻结来源与哈希：team/04/delivery/reference/member02_v1_0/ 四文件为2号 main eddd012 版本的原样副本；源表 02_税额.xlsx SHA-256=" + taxmeta["source_sha256"] + "。"
               "审计 JSON → tax_integration（来源/公式/限定/快照哈希）与 tax_assignments（逐市场映射）；源工作簿只读，不写回、不改上游。"
               "若5/6号、稳健性或试算需要改税额/窗口/市场名单，应另出版本并记录影响，不改本v2。",
               fill=ICE, color=MUTED, size=9)
finish_sheet(ws, freeze="C6", tab_color=GREEN_DARK)

# ===========================================================================
# 13 2号公式与计算口径摘录
# ===========================================================================
ws = wb.create_sheet("13_2号公式摘录")
fw = [28, 42, 65, 48]
widths(ws, fw)
r = title_bar(
    ws, 1, len(fw), "13｜2号成员税额计算口径摘录（仅追溯，不代替法规原文）",
    "以下15行来自2号工作簿的计算口径表（审计 JSON → tax_integration.formula_rows_from_member02）；金额和来源均为2号所载，4号未独立联网复核法规页。",
)
r += 1
r = header_row(ws, r, ["项目", "2号取值 / 依据", "2号说明", "2号所引来源"])
formula_rows = taxmeta["formula_rows_from_member02"]
for x in formula_rows:
    r = data_rows(ws, r, [[x["item"], x["value_or_basis"], x["note"], x["source"]]], height=None)
    # Wrap estimate for wide CJK cells.
    counts = []
    for j, key in enumerate(["item", "value_or_basis", "note", "source"]):
        w = sum(1 if ord(ch) > 127 else 0.55 for ch in str(x[key]))
        cap = fw[j] / 2.0
        counts.append(max(1, int(w / cap) + 1))
    ws.row_dimensions[r - 1].height = max(26, max(counts) * 15 + 7)
r = note_block(ws, r, len(fw),
               "怎样用：这些行解释 2 号 I 列的来源（法定档位、GST/QST、IQCA差分反推、相加/复合乘数等），不是本组估计，也不是税法原文。"
               "标注【待核实】的距离断点、站点销量权重、指定区覆盖与访问受限原文，须由取得原始预算文件/法规者复核后再升级证据档位。"
               "本组只确认：从2号冻结表读到的数值、公式乘法与取反映射在脚本中一致。", fill=AMBER, color="6B4700", bold=True)
finish_sheet(ws, tab_color=GREEN_DARK)

# ===========================================================================
# 14 2号 IQCA 交叉验证摘录
# ===========================================================================
ws = wb.create_sheet("14_2号IQCA交叉验证")
iw = [13, 25, 25, 21, 27, 33]
widths(ws, iw)
r = title_bar(
    ws, 1, len(iw), "14｜2号 IQCA 日度价格差分交叉验证（原样摘录，不是本组回归）",
    "来源：审计 JSON → tax_integration.iqca_crosscheck_rows_from_member02。均值单位为 ¢/L；2号用日度IQCA的03-30/03-31与04-01/04-02均值做描述性核对。",
)
r += 1
r = header_row(ws, r, ["market_code", "改革前两日均价 03-30/31（¢/L）", "改革后两日均价 04-01/02（¢/L）", "原始变化（¢/L）", "相对 Rouyn 的变化（¢/L）", "反推不含税增量（¢/L）"], height=42)
iq_rows = []
for x in taxmeta["iqca_crosscheck_rows_from_member02"]:
    iq_rows.append([x["market_code"], x["pre_mean_0330_0331_cpl"], x["post_mean_0401_0402_cpl"], x["raw_change_cpl"], x["relative_to_rouyn_change_cpl"], x["inferred_untaxed_increment_cpl"]])
r = data_rows(ws, r, iq_rows, fmts={2: "0.00", 3: "0.00", 4: "0.00;-0.00;0.00", 5: "0.00;-0.00;0.00", 6: "0.00"}, height=25)
r = note_block(ws, r, len(iw),
               "读法：这是2号用于推断近/外组有效减额的描述性交叉验证；IQCA 日度与主面板周度来源/地区口径不同，不能把它当作本面板的日度观测或正式因果估计。"
               "NEAR 相对 Rouyn 约−3.45→税前增量3.00；OUTER约−1.10→0.96≈1.00；NORTH 的−0.05视为噪声。"
               "2号表最终近/外用名义3.00/1.00写入I列；不把反推值0.96等替换回本面板税额。IQCA中税项构成仍待独立原文核对。", fill=AMBER, color="6B4700", bold=True)
finish_sheet(ws, tab_color=GREEN_DARK)

# Make active tab the cover and save.
wb.active = 0
wb.properties.title = "04号数据组：数据字典、缺失审计与2号税额回填（v2 最终）"
wb.properties.subject = "环境经济学小组作业：魁北克汽油周度面板"
wb.properties.creator = "环境经济学小组作业 04号数据组"
wb.save(XLSX)
print(f"[xlsx] {XLSX.name}: {len(wb.worksheets)} sheets; {XLSX.stat().st_size:,} bytes")


# ---------------------------------------------------------------------------
# Word 定稿（v2 最终）
# ---------------------------------------------------------------------------
BODY = [
    "本文整理魁北克能源监管局公布的2015年周度油价，覆盖普通汽油、优质汽油、柴油和最低估算价PME四个序列，统一以每升加分计价[1][2]。官方指南称，2022年底前的周度常规、优质和柴油价格采集自星期三调查；但原表列头都是星期一，故week_label只照录列头，不直接宣称为调查日[2]。",
    "主面板以2015年普通汽油周表为骨架，按完整地区名精确匹配七个市场，每市场保留全部52个周标签，共364行。六个核心市场为NEAR及COLLINES、NORTH、JOLIETTE、ROUYN、MONTREAL五个候选对照，不含OUTER；OUTER留作低剂量比较，不进入核心六市场子样本。",
    "在七市场上，汽油、优质汽油、柴油和PME各364个地区—周价格均非缺失；汽油主窗口为七市场乘八周，共56格。三个日度来源与周表的地区划分不同，仅另存，不与周度混用；安大略省渥太华普通汽油是外部辅助序列，不入面板。",
    "二号成员已交付v1.0税额表，最终v2据其七市场税额表I列回填tax_change_cpl：NEAR为+3.45、OUTER为+1.15、其余五市场为0.00加分/升。该列是I列含税全额传导价格方向取反，正为减税力度，单位为每升加分，并非已估计的近组减对照价差或因果效应；0.00是2号映射基准，不是本组实测无税负。证据状态仍分类保留：近、外的平均增额由IQCA反推、站点权重待核；三个指定区零档为中高证据但覆盖待核；ROUYN为参考基准、绝对暴露待核；MONTREAL的交通附加恒定。",
    "重跑提取脚本得到84,377个来源—地区—日期价格格，哈希与原快照一致。四张2015年周表的七市场共1,456格已逐格回读，全部一致。例如汽油近区2015-02-23为100.4、2015-04-06为104.7加分，分别见汽油周表印刷页3第八个日期列、页6第三个日期列[1]。本稿仅报告数据与核验，不含因果估计。",
]


def set_run_font(run, *, east="宋体", size=12, bold=False, color: RGBColor | None = None):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:eastAsia"), east)
    rfonts.set(qn("w:cs"), "Times New Roman")


def shade_cell(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)


def set_cell_margins(cell, top=55, start=65, bottom=55, end=65):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = tcPr.first_child_found_in("w:tcMar")
    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        el = tcMar.find(qn(f"w:{m}"))
        if el is None:
            el = OxmlElement(f"w:{m}")
            tcMar.append(el)
        el.set(qn("w:w"), str(v))
        el.set(qn("w:type"), "dxa")


def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:cantSplit")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def set_table_borders(table, color=LINE, sz="4"):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    # Keep OOXML child order: tblBorders precedes tblLayout.
    layout = tblPr.find(qn("w:tblLayout"))
    if layout is not None:
        layout.addprevious(borders)
    else:
        tblPr.append(borders)


def set_fixed_table_widths(table, widths_cm: list[float]):
    """Write tblW, tblGrid/gridCol and every tcW explicitly (twips, dxa).

    Setting python-docx ``cell.width`` alone leaves LibreOffice free to recompute
    the grid; writing all three layers keeps the intended column widths stable.
    """
    twips = [int(round(cm / 2.54 * 1440)) for cm in widths_cm]
    tbl = table._tbl
    tblPr = tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        anchor = None
        for tag in ("w:jc", "w:tblBorders", "w:tblLayout"):
            anchor = tblPr.find(qn(tag))
            if anchor is not None:
                break
        if anchor is not None:
            anchor.addprevious(tblW)
        else:
            tblPr.append(tblW)
    tblW.set(qn("w:w"), str(sum(twips)))
    tblW.set(qn("w:type"), "dxa")
    grid_cols = tbl.tblGrid.findall(qn("w:gridCol"))
    if len(grid_cols) != len(twips):
        raise ValueError(f"gridCol count {len(grid_cols)} != width count {len(twips)}")
    for col, w in zip(grid_cols, twips):
        col.set(qn("w:w"), str(w))
    for row in table.rows:
        for cell, w in zip(row.cells, twips):
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.insert(0, tcW)
            tcW.set(qn("w:w"), str(w))
            tcW.set(qn("w:type"), "dxa")


def add_bottom_border(paragraph, color=TEAL, sz="8"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def add_page_number(paragraph):
    run = paragraph.add_run("第 ")
    set_run_font(run, size=9, color=RGBColor(0x66, 0x66, 0x66))
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    txt = OxmlElement("w:t")
    txt.text = "1"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r = paragraph.add_run()
    r._r.append(fld_begin)
    r._r.append(instr)
    r._r.append(fld_sep)
    r._r.append(txt)
    r._r.append(fld_end)
    set_run_font(r, size=9, color=RGBColor(0x66, 0x66, 0x66))
    run2 = paragraph.add_run(" 页")
    set_run_font(run2, size=9, color=RGBColor(0x66, 0x66, 0x66))


doc = Document()
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.0)
sec.bottom_margin = Cm(1.9)
sec.left_margin = Cm(2.2)
sec.right_margin = Cm(2.2)
sec.header_distance = Cm(0.9)
sec.footer_distance = Cm(0.9)

normal = doc.styles["Normal"]
normal.font.name = "Times New Roman"
normal.font.size = Pt(12)
normal.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
normal.paragraph_format.line_spacing = 1.5
normal.paragraph_format.space_before = Pt(0)
normal.paragraph_format.space_after = Pt(0)

# Header / footer: small grey.
hp = sec.header.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
hr = hp.add_run("环境经济学小组作业 · 04号数据组 · v2 最终版")
set_run_font(hr, size=8.5, color=RGBColor(0x6B, 0x77, 0x80))
fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fr = fp.add_run("04_数据与样本.docx　|　04号数据组 v2 · 2026-12-30　|　")
set_run_font(fr, size=9, color=RGBColor(0x66, 0x66, 0x66))
add_page_number(fp)

# Title.
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(2)
p.paragraph_format.space_after = Pt(3)
run = p.add_run("数据与样本")
set_run_font(run, east="黑体", size=22, bold=True, color=RGBColor(0x17, 0x3F, 0x4F))
p2 = doc.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
p2.paragraph_format.space_after = Pt(8)
run = p2.add_run("环境经济学小组作业 · 04号数据组 · 最终版 v2（2026-12-30）")
set_run_font(run, east="宋体", size=10, color=RGBColor(0x56, 0x63, 0x6E))
add_bottom_border(p2, color=TEAL, sz="10")

# Body: five paragraphs, first-line two Chinese characters.
for text in BODY:
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Pt(24)
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = p.add_run(text)
    set_run_font(run, east="宋体", size=12, color=RGBColor(0x1F, 0x29, 0x33))


def small_heading(text: str, *, size=11, space_before=10, space_after=3):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.1
    run = p.add_run(text)
    set_run_font(run, east="黑体", size=size, bold=True, color=RGBColor(0x17, 0x3F, 0x4F))
    return p


def small_para(text: str, *, size=9.0, color=RGBColor(0x3F, 0x4A, 0x54), left_indent=None, first_indent=None,
               hanging=None, space_after=2.0, line=1.15):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = line
    pf.space_before = Pt(0)
    pf.space_after = Pt(space_after)
    if left_indent is not None:
        pf.left_indent = Pt(left_indent)
    if first_indent is not None:
        pf.first_line_indent = Pt(first_indent)
    if hanging is not None:
        pf.left_indent = Pt(hanging)
        pf.first_line_indent = Pt(-hanging)
    run = p.add_run(text)
    set_run_font(run, east="宋体", size=size, color=color)
    return p


heading_table = small_heading("表1　样本构造与保留／剔除记录", size=10.5, space_before=10, space_after=3)
heading_table.paragraph_format.page_break_before = True

table_rows = [
    ["步骤", "处理规则", "处理前", "剔除", "处理后", "单位｜说明"],
    ["0", "九份 PDF 经 pilot 提取为来源—地区—日期价格", "84,377", "0", "84,377", "价格格｜无空值、无重复键"],
    ["1", "只取 gas_weekly_2015 作普通汽油主结果变量", "84,377", "79,541", "4,836", "价格格｜其余八来源不充当汽油主变量"],
    ["2", "按完整官方地区名精确匹配七个市场", "4,836", "4,472", "364", "价格格｜7市场×52周；其余86地区不入面板"],
    ["3", "长表转宽表并重建平衡网格", "364", "0", "364", "市场×周｜单位自此改为观测；集合未变"],
    ["4", "按（region，week_label）左连接 premium", "364", "0", "364", "观测｜matched 364；未匹配0；非缺失364"],
    ["5", "同键左连接 diesel", "364", "0", "364", "观测｜matched 364；未匹配0；非缺失364"],
    ["6", "同键左连接 pme", "364", "0", "364", "观测｜matched 364；未匹配0；非缺失364"],
    ["7", "标记 pre、post、transition、outside；保留全年", "364", "0", "364", "观测｜主窗56格；六核心主窗48；其余标记留行"],
    ["8", "筛六核心子样本 in_core6=1（不含 OUTER）", "364", "52", "312", "观测｜子样本指标；面板364行不删；OUTER 52行"],
    ["9", "按2号v1.0税额表回填tax_change_cpl及证据状态", "364", "0", "364", "观测｜映射非缺失364/364；NEAR +3.45、OUTER +1.15、其余0.00；不增删行"],
]
tbl_colwidth_cm = [1.05, 5.05, 1.45, 1.30, 1.45, 6.30]  # sum 16.60 = printable width
table = doc.add_table(rows=len(table_rows), cols=len(table_rows[0]))
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.autofit = False
tblPr = table._tbl.tblPr
set_table_borders(table, color=LINE, sz="4")
set_fixed_table_widths(table, tbl_colwidth_cm)
for ri, row_vals in enumerate(table_rows):
    row = table.rows[ri]
    prevent_row_split(row)
    if ri == 0:
        set_repeat_table_header(row)
    for ci, val in enumerate(row_vals):
        cell = row.cells[ci]
        cell.width = Cm(tbl_colwidth_cm[ci])
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER if ri == 0 else WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_margins(cell, top=45, start=55, bottom=45, end=55)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.05
        if ci in (0, 2, 3, 4):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = p.add_run(val)
        if ri == 0:
            set_run_font(run, east="黑体", size=8.6, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
            shade_cell(cell, TEAL)
        else:
            set_run_font(run, east="宋体", size=8.4, color=RGBColor(0x1F, 0x29, 0x33),
                         bold=(ci == 0))
            if ri % 2 == 0:
                shade_cell(cell, "F4F8FA")
            if ri == 9:
                shade_cell(cell, "E7F3EA")

# A few explanatory lines below the table.
small_para(
    "注：步骤0是建库基线（长表提出后的全部价格格，处理前/后均记84,377，并非筛选）；步骤0–2以价格格计，步骤3起以市场×周观测计；单位切换后不可把各步行数当成同口径流失率。"
    "步骤1的4,836是2015汽油周表七市场外的全部来源格，步骤2只留七市场364格；premium、diesel、PME在步骤4–6作为列加入，不是被删后补回。",
    size=8.8, color=RGBColor(0x3F, 0x4A, 0x54), space_after=2.0,
)
small_para(
    "最终 v2：04_panel_v2.csv 为 364行×12列；四个价格列各非缺失364，tax_change_cpl 亦非缺失364/364（NEAR +3.45、OUTER +1.15、其余五市场0.00，状态逐市场保留待核标记），tax_evidence_status无空值。"
    "取 pre与post即主窗汽油56格；六核心主窗48行。凭证：04_audit_summary.json → sample_construction / merge_audit / missing_counts / tax_integration / tax_assignments；字段与证据详见《04_字典与缺失.xlsx》01、03、12–14。",
    size=8.8, color=RGBColor(0x3F, 0x4A, 0x54), space_after=4.0,
)

# References and version.
small_heading("资料与版本（不计入正文）", size=10.5, space_before=8, space_after=2)
refs = [
    "[1] Régie de l’énergie du Québec：《Essence ordinaire — PRIX MOYEN AFFICHÉ, par municipalité ou MRC, 2015》，sources/gas_weekly_2015.pdf，印刷页3与页6。"
    "页3列头2015-01-05～2015-03-16，第8列2015-02-23；页6列头2015-03-23～2015-06-01，第3列2015-04-06；同一行标签 “7. Gatineau (00-15 km de l'Ontario)”，原格分别为100,4、104,7。"
    "页脚修订日2016-03-07，PDF元数据创建日2016-03-07，单位每升加分（表内为加元分值、逗号小数）。",
    "[2] Régie de l’énergie du Québec：《GUIDE MÉTHODOLOGIQUE POUR L’ÉTABLISSEMENT DES DIFFÉRENTS RELEVÉS SUR LES PRODUITS PÉTROLIERS — Partie 1 : Procédures et définitions》，2026版， dernière mise à jour 7 mai 2026，37页。"
    "本稿用印刷页12 §4.2、页13 §4.3、页18 §5.2、页20 §5.4、页29 §10.4与页36 Note 5；原样本地快照 reference/Guide_methodologique_Partie1_2026.pdf，关键原文与中文解读见《04_字典与缺失.xlsx》工作表09。该指南是方法参考，不是2015年税法原文。",
    "[3] 其余三张主面板价格原表（均由04号数据组逐格回查）：sources/premium_weekly_2015.pdf（364/364格；页2–16；页脚修订与元数据创建2016-03-07）；"
    "sources/diesel_weekly_2015.pdf（364/364；页2–15；页脚未见修订日，元数据创建2016-01-08）；sources/pme_weekly_2015.pdf（364/364；页1–12；页脚未见修订日，元数据创建2019-04-03）。"
    "四序列七市场共1,456个目标格全部一致；逐格页码、列号、原值及日期见 04_pdf_cell_check_weekly2015.csv。",
    "[4] 数据版本：仓库公开快照读取于2026-12-30（短提交bb1b733）；pilot_output/extracted_prices.csv 重跑哈希与快照一致，SHA-256 5308917e42cad61102b60996c9db27296a59a34b453ba6ae5900f6f2ab4821e0。"
    "最终面板 team/04/delivery/04_panel_v2.csv（SHA-256见04_SHA256SUMS.txt），由04_build_panel.py和04_make_reports.py生成；命令与依赖见《运行说明.md》，独立复核见《04_验证报告.md》。",
    "[5] 2号成员税额来源：team/02/02_税额.xlsx（2号 v1.0，读取时main短提交eddd012），冻结副本在 team/04/delivery/reference/member02_v1_0/，源表SHA-256 8d1396ed3f4e3a9dade8524236b629857f241ef92fa746a9ef674b68f70b9ce4。"
    "04号据其『七市场税额表』I列取反回填，计算口径、四类证据档及待核限制见《04_字典与缺失.xlsx》12–14。该表由2号成员制作，本组只核对源哈希、数值乘法与映射；证据档位不等于本组独立确认了税额或因果效应。",
]
for ref in refs:
    small_para(ref, size=8.4, color=RGBColor(0x3F, 0x4A, 0x54), hanging=18.0, space_after=1.5, line=1.12)

doc.core_properties.title = "数据与样本（04号数据组 v2 最终）"
doc.core_properties.subject = "环境经济学小组作业：魁北克汽油周度面板数据与样本"
doc.core_properties.author = "环境经济学小组作业 04号数据组"
doc.save(DOCX)

# Character counts (body excluding title, table, notes and references).
cjk = sum(len(re.findall(r"[\u4e00-\u9fff]", p)) for p in BODY)
tokens = sum(len(re.findall(r"[A-Za-z0-9]+(?:[_\-,./:][A-Za-z0-9]+)*", p)) for p in BODY)
nonspace = sum(len(re.sub(r"\s", "", p)) for p in BODY)
print(f"[docx] {DOCX.name}: {DOCX.stat().st_size:,} bytes; body CJK={cjk}, word-like={cjk + tokens}, nonspace={nonspace}")
print("[counts]", json.dumps({"body_cjk_chars": cjk, "body_alnum_tokens": tokens, "body_word_like": cjk + tokens,
                              "body_nonspace_chars": nonspace}, ensure_ascii=False))
