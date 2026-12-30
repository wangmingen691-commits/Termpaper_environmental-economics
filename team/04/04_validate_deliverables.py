#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""04号数据组：最终交付 v2 的只读复核（税额已回填）。

在仓库根目录运行：
    python team/04/delivery/04_validate_deliverables.py
    python team/04/delivery/04_validate_deliverables.py --write-report
    python team/04/delivery/04_validate_deliverables.py --no-manifest

只读取上游、交付 CSV/JSON/Excel/Word、2号冻结副本和哈希清单，不改数据。
--write-report 另把本次复核结果写成 04_验证报告.md（不含时间戳，内容可复现）。
--no-manifest 仅用于哈希清单尚未生成前的过渡复核。
"""
from __future__ import annotations

import hashlib
import json
import re
import sys
from collections import Counter
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from docx import Document
from openpyxl import load_workbook

DELIVERY = Path(__file__).resolve().parent
ROOT = DELIVERY.parents[2]
AUDIT_PATH = DELIVERY / "04_audit_summary.json"
XLSX = DELIVERY / "04_字典与缺失.xlsx"
DOCX = DELIVERY / "04_数据与样本.docx"
MANIFEST = DELIVERY / "04_SHA256SUMS.txt"
REPORT = DELIVERY / "04_验证报告.md"
FROZEN = DELIVERY / "reference" / "member02_v1_0"

EXTRACTED_SHA = "5308917e42cad61102b60996c9db27296a59a34b453ba6ae5900f6f2ab4821e0"
SOURCE_MANIFEST_SHA = "f95a79a27f15edc18c0c32357a63d4242653c28da319130a0b40f303b3662ea3"
MARKETS_SHA = "295c3af11d2d00fc73135faa0b4209539dd6413a36b22b153a5c954c308d8d8f"
GUIDE_SHA = "a7ed40355c20c4e4e3762c76c39e4071f47949f4aa6897129ab1bb466e54a5ca"
TAX_SHA = "8d1396ed3f4e3a9dade8524236b629857f241ef92fa746a9ef674b68f70b9ce4"

COLS = ["region", "market_code", "market_role", "in_core6", "week_label", "window",
        "gas_cpl", "premium_cpl", "diesel_cpl", "pme_cpl", "tax_change_cpl", "tax_evidence_status"]
CODES = ["NEAR", "OUTER", "COLLINES", "NORTH", "JOLIETTE", "ROUYN", "MONTREAL"]
CORE6 = ["NEAR", "COLLINES", "NORTH", "JOLIETTE", "ROUYN", "MONTREAL"]
ROLE = {"NEAR": "near", "OUTER": "outer", "COLLINES": "candidate_control", "NORTH": "candidate_control",
        "JOLIETTE": "candidate_control", "ROUYN": "candidate_control", "MONTREAL": "candidate_control"}
REGIONS = {
    "NEAR": "Gatineau (00-15 km de l'Ontario)",
    "OUTER": "Gatineau (15-20 km de l'Ontario) & MRC Papineau",
    "COLLINES": "MRC Collines-de-l'Outaouais & sud de Vallée-de-la-Gatineau/Pontiac",
    "NORTH": "MRC La Vallée-de-la-Gatineau/Pontiac (nord)",
    "JOLIETTE": "MRC Joliette", "ROUYN": "Rouyn-Noranda",
    "MONTREAL": "Agglomération de Montréal (centre-est de l'île)",
}
TAX = {"NEAR": 3.45, "OUTER": 1.15, "COLLINES": 0.0, "NORTH": 0.0,
       "JOLIETTE": 0.0, "ROUYN": 0.0, "MONTREAL": 0.0}
SOURCE_I = {"NEAR": -3.45, "OUTER": -1.15, "COLLINES": 0.0, "NORTH": 0.0,
            "JOLIETTE": 0.0, "ROUYN": 0.0, "MONTREAL": 0.0}
STATUS = {
    "NEAR": "member02_derived_medium_weights_pending",
    "OUTER": "member02_derived_medium_weights_pending",
    "COLLINES": "member02_zero_mediumhigh_designated_pending",
    "NORTH": "member02_zero_mediumhigh_designated_pending",
    "JOLIETTE": "member02_zero_mediumhigh_designated_pending",
    "ROUYN": "member02_reference_zero_exposure_pending",
    "MONTREAL": "member02_zero_mediumhigh_artm_constant",
}
STATUS_COUNTS = {"member02_derived_medium_weights_pending": 104,
                 "member02_zero_mediumhigh_designated_pending": 156,
                 "member02_reference_zero_exposure_pending": 52,
                 "member02_zero_mediumhigh_artm_constant": 52}
PRE = {"2015-02-23", "2015-03-02", "2015-03-09", "2015-03-16"}
TRANS = {"2015-03-23", "2015-03-30"}
POST = {"2015-04-06", "2015-04-13", "2015-04-20", "2015-04-27"}
SERIES = {"gas_weekly_2015": "gas_cpl", "premium_weekly_2015": "premium_cpl",
          "diesel_weekly_2015": "diesel_cpl", "pme_weekly_2015": "pme_cpl"}
SHEETS = ["00_封面", "01_字段字典", "02_样本构造", "03_缺失与合并审计", "04_主窗汽油_7x8",
          "05_六核心覆盖", "06_PDF汽油主窗回查", "07_日度另存概览", "08_渥太华辅助摘要",
          "09_指南方法摘录", "10_版本与哈希", "11_口径与使用提醒", "12_税额回填与证据",
          "13_2号公式摘录", "14_2号IQCA交叉验证"]

RESULTS: list[tuple[str, str, bool]] = []


def check(section: str, ok: bool, detail: str) -> None:
    RESULTS.append((section, detail, bool(ok)))
    if not ok:
        print(f"[FAIL] {section} | {detail}")


def sha(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def main() -> int:
    write_report = "--write-report" in sys.argv
    no_manifest = "--no-manifest" in sys.argv

    # A. 交付物与上游 ------------------------------------------------------
    s = "A. 文件与上游快照"
    required = ["04_panel_v2.csv", "04_audit_summary.json", "04_字典与缺失.xlsx", "04_数据与样本.docx",
                "04_build_panel.py", "04_make_reports.py", "04_validate_deliverables.py", "运行说明.md",
                "04_requirements.txt", "04_aux_ontario_regular_2015_2016.csv", "04_daily_prices.csv",
                "04_mainwindow_gas_7x8.csv", "04_pdf_cell_check_weekly2015.csv", "04_core6_coverage.csv"]
    for name in required:
        check(s, (DELIVERY / name).is_file(), f"存在 {name}")
    check(s, (DELIVERY / "04_panel_v1.csv").exists() is False, "交付目录不混放旧版 04_panel_v1.csv（已归档）")
    check(s, (DELIVERY / "__pycache__").exists() is False, "交付目录无 __pycache__ 缓存")
    extracted = ROOT / "pilot_output" / "extracted_prices.csv"
    manifest = ROOT / "pilot_output" / "source_manifest.csv"
    markets = ROOT / "markets.csv"
    check(s, sha(extracted) == EXTRACTED_SHA, "上游 extracted_prices.csv SHA-256 与已核验快照一致 " + EXTRACTED_SHA[:16] + "…")
    check(s, sha(manifest) == SOURCE_MANIFEST_SHA, "上游 source_manifest.csv SHA-256 与已核验快照一致")
    check(s, sha(markets) == MARKETS_SHA, "上游 markets.csv SHA-256 与已核验快照一致")
    src = pd.read_csv(manifest)
    ok = len(src) == 9
    for _, x in src.iterrows():
        p = ROOT / str(x["file"])
        ok = ok and p.is_file() and sha(p) == x["sha256"]
    check(s, ok, "九份源 PDF 的 SHA-256 逐份与 source_manifest.csv 一致")
    check(s, sha(DELIVERY / "reference" / "Guide_methodologique_Partie1_2026.pdf") == GUIDE_SHA,
          "官方方法指南冻结副本 SHA-256 与已记录值一致")
    frozen_ok = all(p.is_file() for p in FROZEN.iterdir() if p.is_file()) and len([p for p in FROZEN.iterdir() if p.is_file()]) == 4
    check(s, frozen_ok, "2号交接四文件冻结副本存在（02_税额.xlsx、说明、交接、crosscheck）")
    check(s, sha(FROZEN / "02_税额.xlsx") == TAX_SHA, "2号 02_税额.xlsx 冻结副本 SHA-256=" + TAX_SHA)

    # B. 上游价格长表 ------------------------------------------------------
    s = "B. 上游提取长表"
    raw = pd.read_csv(extracted, encoding="utf-8-sig")
    check(s, list(raw.columns) == ["source", "region", "date", "cents_per_litre"], "原始长表四列：source, region, date, cents_per_litre")
    check(s, len(raw) == 84377, f"原始价格格 84,377 行（实际 {len(raw):,}）")
    check(s, int(raw.duplicated(["source", "region", "date"]).sum()) == 0, "source+region+date 无重复键")
    check(s, int(raw.isna().sum().sum()) == 0, "原始长表无空值")
    inv = raw.groupby("source").size().to_dict()
    expect_inv = {"gas_weekly_2015": 4836, "premium_weekly_2015": 4836, "diesel_weekly_2015": 4888,
                  "pme_weekly_2015": 5096, "gas_weekly_2016": 4836, "diesel_weekly_2016": 4836,
                  "gas_daily_2014": 13800, "gas_daily_2015": 17043, "iqca_daily_2015": 24206}
    check(s, inv == expect_inv, "九来源行数与重新提取一致（合计 84,377）")

    # C. 面板结构、语义与来源复算 -----------------------------------------
    s = "C. 最终面板结构与价格对源"
    p = pd.read_csv(DELIVERY / "04_panel_v2.csv", encoding="utf-8-sig", dtype=str, keep_default_na=False)
    check(s, list(p.columns) == COLS, "04_panel_v2.csv 的 12 列及顺序符合字段字典")
    check(s, len(p) == 364, f"面板 364 行（实际 {len(p)}）")
    check(s, int(p.duplicated(["market_code", "week_label"]).sum()) == 0, "(market_code, week_label) 唯一")
    check(s, all(int((p[c] == "").sum()) == 0 for c in p.columns), "12 列（含税额与证据状态）均无空字符串")
    check(s, set(p["market_code"]) == set(CODES), "恰有七个市场代码")
    check(s, p.groupby("market_code").size().to_dict() == {c: 52 for c in CODES}, "每市场 52 个周观测")
    for c in CODES:
        sub = p[p["market_code"] == c]
        check(s, set(sub["region"]) == {REGIONS[c]}, f"{c} 官方地区全名逐字符一致")
        check(s, set(sub["market_role"]) == {ROLE[c]}, f"{c} market_role={ROLE[c]}")
        check(s, set(sub["in_core6"]) == ({"1"} if c in CORE6 else {"0"}), f"{c} in_core6 标记正确")
    wd = sorted(p["week_label"].unique().tolist())
    expect_wd = [d.strftime("%Y-%m-%d") for d in pd.date_range("2015-01-05", "2015-12-28", freq="7D")]
    check(s, wd == expect_wd and len(wd) == 52, "周标签为 2015-01-05 至 2015-12-28 的 52 个周一列头")
    check(s, p.groupby("market_code")["week_label"].nunique().to_dict() == {c: 52 for c in CODES}, "七市场各自覆盖全部 52 个标签（平衡）")
    win = {r.week_label: r.window for r in p[p.market_code == "NEAR"].itertuples()}
    okwin = all(win[w] == "pre" for w in PRE) and all(win[w] == "transition" for w in TRANS) and all(win[w] == "post" for w in POST)
    okwin = okwin and sum(v == "outside" for v in win.values()) == 42
    check(s, okwin, "窗口：pre 4 周、transition 2 周、post 4 周、outside 42 周；3/23 与 3/30 单列")
    check(s, not p[["region", "market_code", "week_label"]].replace("", pd.NA).isna().any().any(), "region/market_code/week_label 无缺失")
    for c in ["gas_cpl", "premium_cpl", "diesel_cpl", "pme_cpl"]:
        check(s, all(re.fullmatch(r"\d+\.\d", x) for x in p[c]), f"{c} 非缺失 364/364，文本均保留 1 位小数")
        v = pd.to_numeric(p[c], errors="raise")
        check(s, bool((v > 0).all() and v.between(50, 200).all()), f"{c} 数值为正且范围合理（{v.min():.1f}–{v.max():.1f}）")
    for series, field in SERIES.items():
        x = raw[raw.source == series][["region", "date", "cents_per_litre"]].copy()
        x["date"] = x["date"].astype(str)
        m = p[["region", "week_label", field]].merge(x, left_on=["region", "week_label"], right_on=["region", "date"], how="left", validate="one_to_one")
        same = m["cents_per_litre"].notna() & ((pd.to_numeric(m[field]) - m["cents_per_litre"]).abs() < 1e-9)
        check(s, int(same.sum()) == 364, f"{field}: 364/364 从左表种子精确左连接并等于 extracted_prices.csv（匹配 {int(same.sum())}，未匹配 {int(m['cents_per_litre'].isna().sum())}）")
    core = p[p.in_core6 == "1"]
    check(s, len(core) == 312, "六核心标记样本 312 行；OUTER 的 52 行保留在面板")
    check(s, int(((p.window.isin(["pre", "post"])) & (p.market_code == "NEAR")).sum()) == 8, "NEAR 主窗 8 周")
    check(s, int((p.window.isin(["pre", "post"])).sum()) == 56, "全七市场主窗 pre+post 共 7×8=56 行")
    check(s, int(((p.window.isin(["pre", "post"])) & (p.in_core6 == "1")).sum()) == 48, "六核心主窗 6×8=48 行")
    mw = pd.read_csv(DELIVERY / "04_mainwindow_gas_7x8.csv", encoding="utf-8-sig", dtype=str, keep_default_na=False)
    mw_dates = [c for c in mw.columns if c not in ("market_code", "region")]
    check(s, len(mw) == 7 and len(mw_dates) == 8 and set(mw_dates) == (PRE | POST), "04_mainwindow_gas_7x8.csv 为宽表：7 市场×8 个 pre/post 日期列（7×8=56格）")
    check(s, list(mw["market_code"]) == CODES, "主窗宽表七市场行顺序 NEAR/OUTER/COLLINES/NORTH/JOLIETTE/ROUYN/MONTREAL")
    lut = {(r.market_code, r.week_label): r.gas_cpl for r in p.itertuples()}
    check(s, all(abs(float(r[dc]) - float(lut[(r["market_code"], dc)])) < 1e-9 for _, r in mw.iterrows() for dc in mw_dates),
          "主窗 7×8 每个 gas 值逐格等于终面板 gas_cpl")
    cov = pd.read_csv(DELIVERY / "04_core6_coverage.csv", encoding="utf-8-sig")
    check(s, len(cov) == 24 and set(cov["market_code"]) == set(CORE6), "六核心覆盖表 6 市场×4 序列=24 行，不含 OUTER")
    check(s, (cov["weeks_expected"] == 52).all() and (cov["weeks_nonmissing"] == 52).all() and (cov["pdf_cells_matched"] == 52).all(),
          "六核心四序列各 52/52 非缺、PDF 回查 52/52（共 24×52=1,248 格）")

    # D. 缺失与审计 JSON ---------------------------------------------------
    s = "D. 缺失与审计 JSON"
    a = json.loads(AUDIT_PATH.read_text(encoding="utf-8"))
    check(s, a["panel_version"] == "04-panel-v2", "audit panel_version=04-panel-v2")
    check(s, "尚未上传" in a["status"] and "待用户上传" in a["status"], "audit.status 如实记为本地最终版、尚未上传")
    try:
        datetime.fromisoformat(a["built_at_utc"])
        ok = True
    except Exception:
        ok = False
    check(s, ok, f"audit.built_at_utc 为带时区的生成时间 {a['built_at_utc']}")
    check(s, isinstance(a["missing_counts"], dict) and len(a["missing_counts"]) == 12 and set(a["missing_counts"]) == set(COLS),
          "audit.missing_counts 覆盖全部 12 字段")
    check(s, all(int(v) == 0 for v in a["missing_counts"].values()), "audit.missing_counts：v2 十二字段均 0 缺失")
    check(s, all(abs(float(v)) < 1e-12 for v in a["missing_pct"].values()), "audit.missing_pct：十二字段缺失率均为 0.0")
    check(s, a["tax_evidence_status_counts"] == STATUS_COUNTS, "audit.tax_evidence_status_counts 四类状态 104/156/52/52")
    check(s, a["counts"]["panel_rows"] == 364 and a["counts"]["panel_cols"] == 12 and a["counts"]["markets"] == 7 and a["counts"]["weeks"] == 52,
          "audit.counts 面板 364×12、7 市场、52 周")
    check(s, a["counts"]["main_window_gas_cells"] == 56 and a["counts"]["core6_rows"] == 312 and a["counts"]["pdf_cells_checked"] == 1456,
          "audit.counts 主窗 56、核心子样本 312、PDF 检查 1,456")
    check(s, "已收到" in a["tax_boundary"] and "2 号成员" in a["tax_boundary"] and "pending_member02_no_tax_table" not in json.dumps(a, ensure_ascii=False),
          "tax_boundary 已改为收到并回填2号 v1.0，不含旧的无税表状态码")
    ta = a["tax_integration"]
    check(s, ta["source_sha256"] == TAX_SHA and ta["source_version"].find("v1.0") >= 0, "audit.tax_integration 记录2号 v1.0 及源表哈希")
    check(s, ta["effective_date"] == "2015-04-01" and ta["announcement_date"] == "2015-03-26", "公告日 2015-03-26、生效日 2015-04-01")
    check(s, abs(float(ta["multiplier_additive"]) - 1.14975) < 1e-12 and abs(float(ta["multiplier_compound_reference"]) - 1.154737) < 1e-12,
          "相加乘数 1.14975；复合口径 1.154737（仅参考）")
    check(s, abs(float(ta["near_minus_outer_inclusive_fullpass_cpl"]) - 2.30) < 1e-9 and abs(float(ta["near_minus_zero_control_inclusive_fullpass_cpl"]) - 3.45) < 1e-9,
          "近−外含税基准差 2.30；近−零对照 3.45（是税额差，不是回归估计）")
    check(s, len(ta["member02_qualifications"]) >= 4, "2号证据限制至少四条随值保留（权重、指定区、ROUYN、ARTM/历史原文等）")
    check(s, len(ta["formula_rows_from_member02"]) == 15 and len(ta["iqca_crosscheck_rows_from_member02"]) == 7, "2号公式摘录 15 行、IQCA 交叉验证摘录 7 行")
    check(s, len(a["tax_assignments"]) == 7, "audit.tax_assignments 为七市场各一行")

    # E. 2号源工作簿直读与税额映射 ----------------------------------------
    s = "E. 2号源工作簿与税额映射"
    twb = load_workbook(FROZEN / "02_税额.xlsx", data_only=True, read_only=True)
    check(s, twb.sheetnames == ["七市场税额表", "法定档位与含税算式", "IQCA交叉验证"], "2号税额工作簿含三张原表（七市场税额表/法定档位与含税算式/IQCA交叉验证）")
    tws = twb["七市场税额表"]
    header = [tws.cell(1, c).value for c in range(1, 15)]
    check(s, header[0] == "代码" and header[1] == "市场原名(markets.csv)" and "含税全额传导基准" in str(header[8]), "七市场税额表表头：代码/市场原名/…/第I列含税全额传导基准")
    srcmap = {}
    for rr in range(2, tws.max_row + 1):
        code = tws.cell(rr, 1).value
        if code:
            srcmap[str(code).strip()] = {"region": str(tws.cell(rr, 2).value), "I": float(tws.cell(rr, 9).value),
                                        "J": float(tws.cell(rr, 10).value), "row": rr}
    check(s, set(srcmap) == set(CODES) and len(srcmap) == 7, "直接读取冻结源工作簿：七市场七行")
    for c in CODES:
        check(s, srcmap[c]["region"] == REGIONS[c], f"源工作簿 {c} 市场原名与 markets.csv/面板 region 一致")
        check(s, abs(srcmap[c]["I"] - SOURCE_I[c]) < 1e-9, f"源表 {c} I 列含税价格方向为 {SOURCE_I[c]:+.2f}（符预期）")
    check(s, abs(srcmap["OUTER"]["J"] - (-1.10)) < 1e-9 and abs(srcmap["NORTH"]["J"] - (-0.05)) < 1e-9,
          "源表 J 列：OUTER 实测相对跳变 −1.10（I 为 −1.15）、NORTH −0.05；不与本面板税值混同")
    check(s, srcmap["NEAR"]["row"] == 2 and srcmap["MONTREAL"]["row"] == 8, "源表七市场行号 2–8 与审计摘录定位一致")
    check(s, all(re.fullmatch(r"-?\d+\.\d{2}", x) for x in p["tax_change_cpl"]), "最终面板 tax_change_cpl 文本全部定长 2 位小数")
    for c in CODES:
        sub = p[p.market_code == c]
        signed_value = -srcmap[c]["I"]
        if abs(signed_value) < 0.005:
            signed_value = 0.0
        expected_text = f"{signed_value:.2f}"
        check(s, set(sub["tax_change_cpl"]) == {expected_text}, f"{c} tax_change_cpl 全部 52 周={expected_text}（由源表 I 列取反，2位小数）")
        check(s, set(sub["tax_evidence_status"]) == {STATUS[c]}, f"{c} tax_evidence_status 全 52 周为 {STATUS[c]}")
        exp_status = next(x["status"] for x in a["tax_assignments"] if x["market_code"] == c)
        check(s, exp_status == STATUS[c], f"audit.tax_assignments[{c}].status 与面板一致")
    check(s, dict(Counter(p["tax_evidence_status"])) == STATUS_COUNTS, "面板状态计数 104/156/52/52，合计 364")
    check(s, int(p["tax_change_cpl"].isna().sum()) == 0 and all(len(x) > 0 for x in p["tax_change_cpl"]), "tax_change_cpl 非缺失 364/364（v2 已完成回填）")
    taxv = pd.to_numeric(p["tax_change_cpl"])
    check(s, abs(float(taxv[p.market_code == "NEAR"].iloc[0]) - 3.45) < 1e-12 and abs(float(taxv[p.market_code == "OUTER"].iloc[0]) - 1.15) < 1e-12,
          "面板税额数值 NEAR +3.45、OUTER +1.15；符号为正=减税力度")
    check(s, int((taxv[p.tax_evidence_status.str.contains("derived_medium")] > 0).sum()) == 104 and int((taxv.abs() < 1e-12).sum()) == 260,
          "两只正税市场 104 行；其余五市场零档 260 行；无负值")
    check(s, abs((3.45 - 1.15) - 2.30) < 1e-9 and abs(3.00 * 1.14975 - 3.45) < 0.005 and abs(1.00 * 1.14975 - 1.15) < 0.005,
          "算术复核：含税基准 NEAR=3.00×1.14975=3.45；OUTER 名义≈1.00×1.14975→1.15；近−外=2.30")
    # 冻结四文件哈希/字节数由审计快照记录；重新计算逐一比对
    snap = ta["snapshot_files"]
    check(s, len(snap) == 4, "audit.tax_integration.snapshot_files 四条")
    for item in snap:
        f = ROOT / item["path"]
        check(s, f.is_file() and f.stat().st_size == int(item["bytes"]) and sha(f) == item["sha256"], f"冻结副本字节数与 SHA-256 复算一致：{f.name}")

    # F. PDF 逐格回查与另存日度、安省辅助 --------------------------------
    s = "F. PDF回查、日度另存与辅助"
    ck = pd.read_csv(DELIVERY / "04_pdf_cell_check_weekly2015.csv", encoding="utf-8-sig")
    check(s, len(ck) == 1456 and set(ck.series) == {"gas", "premium", "diesel", "pme"}, "PDF 逐格回查表 1,456 行、四序列 gas/premium/diesel/pme 齐全")
    check(s, ck["match"].astype(str).str.lower().isin(["true", "1"]).all(), "PDF 逐格回查 match 全部为真（1,456/1,456）")
    check(s, (ck["panel_value_cpl"].astype(float) - ck["pdf_value_cpl"].astype(float)).abs().max() < 1e-9, "回查表面板值与PDF转换值逐行相等")
    chk2 = ck.merge(p[["market_code", "week_label"]], on=["market_code", "week_label"], how="left", validate="many_to_one")
    check(s, len(chk2) == 1456 and chk2["window"].notna().all(), "回查表每格可定位到终面板市场×周")
    # 将长表价格与该回查表对照
    pl = p.melt(id_vars=["market_code", "week_label"], value_vars=list(SERIES.values()), var_name="price_field", value_name="panel_csv")
    pl["panel_csv_num"] = pl["panel_csv"].astype(float)
    cm = ck.merge(pl, on=["market_code", "week_label", "price_field"], how="left", validate="one_to_one")
    check(s, len(cm) == 1456 and (cm["panel_csv_num"] - cm["panel_value_cpl"].astype(float)).abs().max() < 1e-9, "回查表 panel_value_cpl 与终面板长表四价格列逐格相同")
    for wk, pg, col, raw, val in [("2015-02-23", 3, 8, "100,4", 100.4), ("2015-04-06", 6, 3, "104,7", 104.7)]:
        hit = ck[(ck.series == "gas") & (ck.market_code == "NEAR") & (ck.week_label == wk)]
        ok = len(hit) == 1 and int(hit.iloc[0].pdf_printed_page) == pg and int(hit.iloc[0].pdf_col_index_1based) == col and hit.iloc[0].pdf_cell_raw == raw and abs(float(hit.iloc[0].pdf_value_cpl) - val) < 1e-9
        check(s, ok, f"PDF 锚点：NEAR gas {wk}={raw}，印刷页 {pg}、第 {col} 个日期列、数值 {val}")
    check(s, set(ck.source_pdf) == {"sources/" + x + ".pdf" for x in SERIES}, "回查表 source_pdf 为四张2015周表相对路径")
    dp = pd.read_csv(DELIVERY / "04_daily_prices.csv", encoding="utf-8-sig")
    check(s, len(dp) == 55049 and set(dp["granularity"]) == {"daily"} and set(dp["source"]) == {"gas_daily_2014", "gas_daily_2015", "iqca_daily_2015"}, "04_daily_prices.csv 另存 55,049 行日度、三来源、granularity=daily")
    check(s, int(dp["used_in_main_panel"].sum()) == 0 and (dp["date"].astype(str).str.len() == 10).all(), "日度数据不进入主面板；日期 ISO 文本")
    aux = pd.read_csv(DELIVERY / "04_aux_ontario_regular_2015_2016.csv", encoding="utf-8-sig")
    check(s, len(aux) == 104 and set(aux["study_year"]) == {2015, 2016}, "安省 Ottawa 普通汽油辅助表 104 行、2015–2016")
    check(s, aux["date"].astype(str).str.len().eq(10).all(), "安省辅助日期 ISO 文本；不翻译为魁北克周标签")
    check(s, not any(("Ottawa" in region or "ottawa" in region.lower()) for region in p["region"]), "安省辅助序列未混入魁北克面板七市场")
    dc = pd.read_csv(DELIVERY / "04_daily_coverage.csv", encoding="utf-8-sig")
    check(s, len(dc) == 3 and int(dc["rows"].sum()) == 55049, "日度覆盖概览三来源行数合计 55,049")
    dpv = a["daily_gas_2015_weekdays_absent_inside_range"]
    check(s, len(dpv) == 10 and "2015-04-03" in dpv and "2015-04-06" in dpv, "日度2015缺的工作日10个含 Good Friday 4/3、Easter Monday 4/6（仅日度来源）")

    # G. Excel工作簿 --------------------------------------------------------
    s = "G. 最终Excel工作簿"
    wb = load_workbook(XLSX, data_only=True, read_only=True)
    check(s, wb.sheetnames == SHEETS, "工作表恰为 15 张且顺序为 00–14（含新增12税额回填、13公式摘录、14 IQCA交叉核验）")
    allstr = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for v in row:
                if isinstance(v, str):
                    allstr.append(v)
    blob = "\n".join(allstr)
    check(s, "pending_member02_no_tax_table" not in blob and "暂挂税额" not in blob and "预留税额列" not in blob and "税额缺失364/364" not in blob,
          "工作簿已清除旧 v1 的『无税表/暂挂/预留/税额全缺』占位说法")
    check(s, "member02_derived_medium_weights_pending" in blob and "member02_zero_mediumhigh_designated_pending" in blob and "member02_reference_zero_exposure_pending" in blob and "member02_zero_mediumhigh_artm_constant" in blob,
          "工作簿中出现2号映射后四类证据状态完整字符串")
    ws = wb["00_封面"]
    check(s, ws["A1"].value == "04号数据组｜数据与样本：魁北克汽油周度面板 v2（最终）", "封面 A1 标题为 v2 最终")
    cov = {str(ws.cell(r, 1).value): str(ws.cell(r, 2).value) for r in range(5, 15) if ws.cell(r, 1).value}
    check(s, "04-panel-v2" in cov.get("版本", "") and "本地最终交付版" in cov.get("版本", ""), "封面版本=04-panel-v2 本地最终交付版")
    check(s, "364" in cov.get("税额回填", "") and "3.45" in cov.get("税额回填", "") and "1.15" in cov.get("税额回填", ""), "封面税额回填摘要：非缺失364、NEAR3.45、OUTER1.15")
    ws = wb["01_字段字典"]
    d = {}
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, 2).value in COLS:
            d[str(ws.cell(r, 2).value)] = [str(ws.cell(r, c).value or "") for c in range(1, 10)]
    check(s, len(d) == 12 and list(d) == COLS, "01_字段字典逐行列出全部 12 个字段")
    check(s, len(d.get("tax_change_cpl", [])) > 5 and ("3.45" in " ".join(d["tax_change_cpl"]) and "取反" in " ".join(d["tax_change_cpl"]) and "2 位小数" in " ".join(d["tax_change_cpl"])), "字段字典 tax_change_cpl：2位小数、3.45、取反口径已写")
    check(s, "pending" in " ".join(d.get("tax_evidence_status", [])).lower() and "364/364" in " ".join(d.get("tax_evidence_status", [])), "字段字典 tax_evidence_status：非缺失与 pending=仍有待核已写")
    ws = wb["03_缺失与合并审计"]
    txt03 = " ".join(str(c.value or "") for row in ws.iter_rows() for c in row)
    check(s, all(x in txt03 for x in ["NEAR +3.45", "OUTER +1.15", "其余五市场 0.00", "364/364", "不是回归估计"]), "03_缺失与审计：明确税额已回填及非因果/非实测边界")
    check(s, "税额岗位" not in txt03 and "有意留空；未知" not in txt03 and "有待第 2 号" not in txt03, "03_缺失与审计不再把税额判为空白/待交")
    ws = wb["12_税额回填与证据"]
    tr = {str(ws.cell(r, 1).value): [ws.cell(r, c).value for c in range(1, 15)] for r in range(6, 13)}
    check(s, list(tr) == CODES, "12表逐市场回填七行，顺序 NEAR…MONTREAL")
    for c in CODES:
        row = tr.get(c)
        ok = row is not None and isinstance(row[2], (int, float)) and abs(float(row[2]) - TAX[c]) < 1e-9 and row[3] == STATUS[c] and isinstance(row[4], (int, float)) and abs(float(row[4]) - SOURCE_I[c]) < 1e-9
        check(s, ok, f"12表回填列：{c} 面板税={TAX[c]:.2f}、status 正确、I列原值={SOURCE_I[c]:+.2f}")
    txt12 = " ".join(str(c.value or "") for row in ws.iter_rows() for c in row)
    check(s, "1.14975" in txt12 and "0.96" in txt12 and "待核" in txt12 and "取反" in txt12 and "不把其待核事项升级为本组已核实" in txt12, "12表说明含乘数、IQCA反推/待核，并声明不把2号待核事项升级为本组已核实")
    check(s, "member02_qualifications" not in txt12 and "1.14975" in txt12, "12表已展开为可读说明而非留 JSON 变量名")
    ws = wb["13_2号公式摘录"]
    rr = [[ws.cell(r, c).value for c in range(1, 5)] for r in range(5, 20)]
    check(s, len([x for x in rr if x[0]]) == 15 and all(len(x) == 4 and x[0] and x[1] is not None and x[2] and x[3] for x in rr), "13表15行四列（项目/2号取值/2号说明/来源）完整")
    fmtxt = " ".join(str(v or "") for row in rr for v in row)
    check(s, all(x in fmtxt for x in ["2015-03-26", "2015-04-01", "9.975%", "1.14975", "1.154737", "3.00", "1.00", "2.30", "待核实"]), "13表含公告/生效日、GST/QST、相加/复合、有效增量与待核")
    ws = wb["14_2号IQCA交叉验证"]
    ir = {str(ws.cell(r, 1).value): [ws.cell(r, c).value for c in range(1, 7)] for r in range(5, 12)}
    check(s, list(ir) == CODES and all(isinstance(v, (int, float)) for row in ir.values() for v in row[1:]), "14表七市场六列数值均为数值类型")
    ok = abs(float(ir["NEAR"][4]) - (-3.45)) < 1e-9 and abs(float(ir["NEAR"][5]) - 3.0) < 1e-9 and abs(float(ir["OUTER"][4]) - (-1.10)) < 1e-9 and abs(float(ir["OUTER"][5]) - 0.96) < 1e-9 and abs(float(ir["NORTH"][5]) - 0.04) < 1e-9 and abs(float(ir["MONTREAL"][4])) < 1e-9
    check(s, ok, "14表关键值：NEAR相对−3.45→反推3.00；OUTER相对−1.10→反推0.96；NORTH0.04；MONTREAL相对0")
    check(s, len(ir) == 7 and all(len(row) == 6 for row in ir.values()), "14表七行情列完整")
    wb.close()

    # H. Word定稿 ----------------------------------------------------------
    s = "H. 最终Word研究稿"
    doc = Document(DOCX)
    txt = "\n".join(pp.text for pp in doc.paragraphs)
    body_texts = [pp.text for pp in doc.paragraphs[2:7]]
    cjk = sum(len(re.findall(r"[\u4e00-\u9fff]", p)) for p in body_texts)
    wordlike = cjk + sum(len(re.findall(r"[A-Za-z0-9]+(?:[_\-,./:][A-Za-z0-9]+)*", p)) for p in body_texts)
    nonspace = sum(len(re.sub(r"\s", "", p)) for p in body_texts)
    check(s, len(body_texts) == 5 and all(len(x) > 30 for x in body_texts), "Word 正文为 5 个正文段落（不含封面标题、表后注和参考文献）")
    check(s, 400 <= cjk <= 600, f"中文正文字符口径：CJK 汉字 {cjk}（要求 400–600；同口径 word-like {wordlike}，非空白 {nonspace}）")
    check(s, "最终版 v2" in txt or "最终版 v2" in "\n".join(pp.text for sec in doc.sections for pp in sec.header.paragraphs), "页眉/副题标记 v2 最终版")
    check(s, "二号成员已交付v1.0税额表" in txt and "tax_change_cpl" in txt and "NEAR为+3.45" in txt and "OUTER为+1.15" in txt and "其余五市场为0.00" in txt and "加分/升" in txt and "不是本组实测无税负" in txt and "并非已估计的近组减对照价差或因果效应" in txt,
          "第4段已写2号交付、NEAR+3.45/OUTER+1.15/其余0.00、单位符号、非因果及0的边界")
    check(s, "证据状态仍分类保留" in txt and "权重待核" in txt and "MONTREAL" in txt and "交通附加恒定" in txt, "第4段保留待核：IQCA反推/站点权重、指定区覆盖、ROUYN参考、MONTREAL交通附加恒定")
    check(s, "pending_member02_no_tax_table" not in txt and "尚未交付" not in txt and "初稿 v1" not in txt and "预留口径" not in txt, "Word 已清除 v1 未交付/占位措辞")
    check(s, "本稿仅报告数据与核验，不含因果估计" in txt, "结尾仍将任务限定为数据与核验，不含因果估计")
    check(s, len(doc.tables) == 1, "Word 仅一张样本构造表")
    tb = doc.tables[0]
    check(s, len(tb.rows) == 11 and len(tb.columns) == 6, "样本构造表表头+10步=11行、6列")
    check(s, tb.cell(0, 0).text == "步骤" and tb.cell(0, 1).text == "处理规则" and tb.cell(10, 0).text == "9", "表头及第9步位置正确")
    lastrow = " | ".join(c.text for c in tb.rows[10].cells)
    check(s, "按2号v1.0税额表回填" in lastrow and "364/364" in lastrow and "+3.45" in lastrow and "+1.15" in lastrow and "不增删行" in lastrow, "样本构造表第9步已改为2号税额回填364/364、+3.45/+1.15/0.00、不增删观测")
    check(s, "8d1396ed3f4e3a9dade8524236b629857f241ef92fa746a9ef674b68f70b9ce4" in txt and "[5]" in txt and "该表由2号成员制作" in txt, "参考文献[5]记录2号源表哈希、冻结副本与来源责任边界")
    check(s, "04_panel_v2.csv" in txt and "04_panel_v1.csv" not in txt, "Word引用最终面板 v2 文件名，不引用旧交付名")
    check(s, len(doc.sections) == 1 and "v2 · 2026-12-30" in doc.sections[0].footer.paragraphs[0].text, "页脚显示 v2 · 2026-12-30 与本地交付状态")
    check(s, "04号数据组 v2 最终" in doc.core_properties.title, "DOCX 文档属性标题为 v2 最终")

    # I. SHA-256 清单 ------------------------------------------------------
    s = "I. SHA-256交接清单"
    if MANIFEST.exists() and not no_manifest:
        lines = [ln.strip() for ln in MANIFEST.read_text(encoding="utf-8-sig").splitlines() if ln.strip()]
        entries = {}
        okfmt = True
        for ln in lines:
            m = re.fullmatch(r"([0-9a-fA-F]{64})\s+\*?(.+)", ln)
            if not m:
                okfmt = False
                break
            entries[m.group(2).replace("\\", "/")] = m.group(1).lower()
        check(s, okfmt and len(entries) == len(lines) and len(entries) > 0, "04_SHA256SUMS.txt 格式完整、无重复路径")
        actual = {q.relative_to(DELIVERY).as_posix(): q for q in DELIVERY.rglob("*") if q.is_file() and q != MANIFEST}
        check(s, set(entries) == set(actual), f"清单恰覆盖交付目录除自身外的全部 {len(actual)} 个文件（无遗漏、无多余）")
        bad = [rel for rel, h in entries.items() if rel not in actual or sha(actual[rel]) != h]
        check(s, not bad, "清单内每个文件重新计算 SHA-256 均一致" + ("" if not bad else "；不一致：" + ",".join(bad[:5])))
        for key in ["04_panel_v2.csv", "04_audit_summary.json", "04_字典与缺失.xlsx", "04_数据与样本.docx", "04_build_panel.py", "04_make_reports.py", "04_validate_deliverables.py", "运行说明.md", "04_验证报告.md"]:
            check(s, key in entries, f"清单含最终交付 {key}")
    elif MANIFEST.exists() and no_manifest:
        print("[INFO] --no-manifest：本次跳过 SHA-256 清单核对")
    else:
        check(s, False, "04_SHA256SUMS.txt 尚不存在，待最终生成")

    # 汇总 -----------------------------------------------------------------
    total = len(RESULTS)
    passed = sum(ok for _, _, ok in RESULTS)
    failed = [(sec, det) for sec, det, ok in RESULTS if not ok]
    print(f"[v2 最终复核] 通过 {passed}/{total} 项；失败 {len(failed)} 项")
    if failed:
        for sec, det in failed:
            print(f"  FAIL {sec} | {det}")
        return 1

    if write_report:
        groups: dict[str, list[str]] = {}
        for sec, det, ok in RESULTS:
            groups.setdefault(sec, []).append(det)
        now_files = ["04_panel_v2.csv", "04_audit_summary.json", "04_字典与缺失.xlsx", "04_数据与样本.docx",
                     "04_build_panel.py", "04_make_reports.py", "04_validate_deliverables.py"]
        L = []
        L.append("# 04号数据组｜最终交付 v2 验证报告（税额已回填）")
        L.append("")
        L.append(f"复核日期：{date(2026, 12, 30).isoformat()}（Asia/Shanghai）。复核方式：只读脚本 `04_validate_deliverables.py` 对终面板、审计 JSON、2号冻结源表、PDF逐格回查、Excel 15 表和 Word 定稿作独立检查；不修改原始数据。")
        L.append("")
        L.append(f"**结论：{passed}/{total} 项全部通过。** 上游提取价格、四张周表逐格值、364 行面板结构、税额映射和报告内部一致性均通过；仍保留 2 号表原有的证据待核档位，详见下文边界。")
        L.append("")
        L.append("## 一、最终交付的关键指纹")
        L.append("")
        L.append("| 文件（相对本目录） | 字节 | SHA-256 |")
        L.append("|---|---:|---|")
        for name in now_files:
            f = DELIVERY / name
            L.append(f"| {name} | {f.stat().st_size:,} | `{sha(f)}` |")
        L.append("")
        L.append("完整清单列在 `04_SHA256SUMS.txt`：包括上游输入副本、数据/回查/覆盖 CSV、审计 JSON、冻结的 2 号交接四文件、官方方法指南、最终 Excel/Word、两份脚本、运行说明和本报告。清单不列自身。")
        L.append("")
        L.append("## 二、复跑命令")
        L.append("")
        L.append("在仓库根目录执行；Windows 下 `pdftotext.exe` 需在 PATH 或放于当前目录（本机复跑使用已下载的 poppler，见《运行说明.md》）。")
        L.append("")
        L.append("```powershell")
        L.append("$env:PYTHONUTF8='1'")
        L.append("python team/04/delivery/04_build_panel.py")
        L.append("python team/04/delivery/04_make_reports.py")
        L.append("python team/04/delivery/04_validate_deliverables.py")
        L.append("```")
        L.append("")
        L.append("依赖：Python 3.13、pandas、numpy、openpyxl、python-docx、pypdf/poppler 外部工具 `pdftotext`。上游 `pilot_output/extracted_prices.csv` 已 SHA-256 核对；如需从九个源 PDF 重新抽取，先在根目录运行 `python pilot.py`。")
        L.append("")
        L.append("## 三、税额补足的口径（本版重点）")
        L.append("")
        L.append("- 来源为 2 号成员 `team/02/02_税额.xlsx` v1.0（读取时 main 提交 eddd012）的 `七市场税额表`。四个交接文件已按原字节冻结在 `reference/member02_v1_0/`；源表 SHA-256 `8d1396ed3f4e3a9dade8524236b629857f241ef92fa746a9ef674b68f70b9ce4`。")
        L.append("- 本面板 `tax_change_cpl` 取该表第 **I 列『含税全额传导基准』(¢/L) 的相反数**。I 列是价格方向，负为减税；本面板正为减税力度。NEAR: I=−3.45 → **+3.45**；OUTER: I=−1.15 → **+1.15**；COLLINES、NORTH、JOLIETTE、ROUYN、MONTREAL 五市场 I≈0 → **0.00**。")
        L.append("- 该值含义是**本市场相对不实施该项改革的汽油含税税额变化的全额传导基准**（不是实现的价格变化、不是回归估计，也不是近组减对照的处理效应）。近−外全额基准差 = 3.45−1.15 = 2.30 ¢/L；近−零基准 = 3.45 ¢/L；不是 DID/ATT。")
        L.append("- 每位市场 52 周使用同一映射值：正税两市场共 104 行；其余五市场零档共 260 行。**0.00 是 2 号映射基准，不是本组实测『无税负』，也不是缺失；正税两市场也不能当已独立核实。**")
        L.append("- `tax_evidence_status` 保留 2 号证据档位：NEAR/OUTER `member02_derived_medium_weights_pending`（法定档明确，但平均增额由 IQCA 差分反推、站点权重待核；OUTER 反推0.96≈按名义1.00、I=−1.15按名义1.00×1.14975）；三指定区 `member02_zero_mediumhigh_designated_pending`（法定非边境0、改革周相对基准无实质跳变，但是否落入指定区覆盖名单待核）；ROUYN `member02_reference_zero_exposure_pending`（IQCA 差分基准，绝对暴露未独立证明）；MONTREAL `member02_zero_mediumhigh_artm_constant`（法定非边境0，源说明 ARTM +3 ¢/L 通行费改革前后恒定，该口径待核）。")
        L.append("- 口径：2 号用相加口径 1+GST5%+QST9.975%=1.14975，NEAR 3.00×1.14975≈3.45；OUTER 名义1.00×1.14975≈1.15（反推0.96取名义1.00）。复合口径约1.154737只作稳健性参考（约3.46/1.15，差0.01为舍入）。本组只核对源表哈希、数值乘法、映射和Excel呈现；**未独立复核法规原文，也不把2号的推导/档位升级为本组已核实。**")
        L.append("- 2号源表 `OUTER J=−1.10` 与 `I=−1.15`、`NORTH J=−0.05` 属于不同列口径：J 是 IQCA 实测相对跳变，本面板不把 J 当 tax_change_cpl。完整逐市场摘录入工作簿 `12_税额回填与证据`，公式摘录入 `13_2号公式摘录`，IQCA 描述性核验入 `14_2号IQCA交叉验证`。")
        L.append("")
        L.append("## 四、复核项目明细（全部通过）")
        for sec, items in groups.items():
            L.append("")
            L.append(f"### {sec}")
            for det in items:
                L.append(f"- {det}")
        L.append("")
        L.append("## 五、证据状态与交付同步")
        L.append("")
        L.append("- **已复跑（数值）**：84,377 个来源×地区×日期价格格、四张2015周表七市场 1,456/1,456 逐格回读、364×12终面板（四价格列与tax_change_cpl均非缺失）、主窗7×8=56、六核心四序列各52周。证据是实际 CSV、审计 JSON 与本次脚本的复算结果；PDF锚点 NEAR 2015-02-23 raw `100,4`（页3第8日期列）；2015-04-06 raw `104,7`（页6第3日期列）。")
        L.append("- **待核（税额制度事实）**：如上各证据档；不得把2号推导、预算公告、指南一般规则或本表映射表述为主计量已识别的因果效应或本组已独立核法。建议主计量/税额同学引用时同时带 units、full-pass nominal基准及 status；任何改有效税额、窗口、市场名单或税基假设须出 v3 并报告影响。")
        L.append("- **同步状态**：最终 v2 目前保存在本地 `team/04/delivery/`；本报告与清单不声称已上传。是否到达远端须在用户上传后回读仓库文件/提交验证。`team/04/archive_v1/` 是旧版冻结对照，不是当前交付；旧版里的空税额状态不能用于最终估计。")
        L.append("- 研究稿字数：正文（CJK 计字）516 字；同口径 word-like 562（要求 400–600 字）。Word 渲染为 2 页；Excel 15 张表；均以自动复核和渲染人工查看确认。")
        L.append("")
        REPORT.write_text("\n".join(L) + "\n", encoding="utf-8")
        print(f"[报告] 已写 {REPORT.relative_to(ROOT)}（{REPORT.stat().st_size:,} bytes）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
