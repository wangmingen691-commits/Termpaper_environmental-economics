#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""04 号成员：由 pilot_output/extracted_prices.csv 与 2 号税额表构建 2015 周度地区面板 v2（最终回填）。

主要输出（默认写到本脚本所在目录）：
  04_panel_v2.csv                         7 市场 × 52 周，一行一市场一周（含 2 号税额回填）
  04_mainwindow_gas_7x8.csv              主窗口汽油 7 行 × 8 周数值矩阵
  04_daily_prices.csv                    三个日度来源原样另存，不进主面板
  04_daily_coverage.csv                  日度来源覆盖概览
  04_aux_ontario_regular_2015_2016.csv   Ottawa 普通汽油辅助摘录，不进主面板
  04_pdf_cell_check_weekly2015.csv        对 2015 周度 PDF 的逐格定位核对
  04_core6_coverage.csv                   六核心地区分油品/PME 覆盖
  04_audit_summary.json                   行数、哈希、缺失、窗口与核对汇总

依赖：pandas、numpy、openpyxl；PDF 核对另需 poppler 的 pdftotext 在 PATH 中，或用
--pdftotext 指定可执行文件。脚本不写 pilot_output，不改动来源 PDF。
税额直接读取 team/02/02_税额.xlsx（2 号成员 v1.0），并校验其 SHA-256 与
04 号冻结快照；面板输出 tax_change_cpl 为正的减税力度（2 号表 I 列取反）。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import subprocess
import sys
import unicodedata
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
from openpyxl import load_workbook

VERSION = "04-panel-v2"
BUILT_BY = "team/04/delivery/04_build_panel.py"
SCRIPT_DIR = Path(__file__).resolve().parent

PRE_WEEKS = ["2015-02-23", "2015-03-02", "2015-03-09", "2015-03-16"]
TRANSITION_WEEKS = ["2015-03-23", "2015-03-30"]
POST_WEEKS = ["2015-04-06", "2015-04-13", "2015-04-20", "2015-04-27"]
MAIN_WEEKS = PRE_WEEKS + POST_WEEKS
ROLE = {
    "NEAR": "near",
    "OUTER": "outer",
    "COLLINES": "candidate_control",
    "NORTH": "candidate_control",
    "JOLIETTE": "candidate_control",
    "ROUYN": "candidate_control",
    "MONTREAL": "candidate_control",
}
CORE6 = ["NEAR", "COLLINES", "NORTH", "JOLIETTE", "ROUYN", "MONTREAL"]

# source -> (panel column, short series name)
WEEKLY_SERIES = {
    "gas_weekly_2015": ("gas_cpl", "gas"),
    "premium_weekly_2015": ("premium_cpl", "premium"),
    "diesel_weekly_2015": ("diesel_cpl", "diesel"),
    "pme_weekly_2015": ("pme_cpl", "pme"),
}
DAILY_SERIES = {
    "gas_daily_2014": "RQE quotidien — essence ordinaire",
    "gas_daily_2015": "RQE quotidien — essence ordinaire",
    "iqca_daily_2015": "IQCA quotidien — essence ordinaire",
}
EXPECTED_ROWS = {
    "gas_weekly_2015": 4836,
    "premium_weekly_2015": 4836,
    "diesel_weekly_2015": 4888,
    "pme_weekly_2015": 5096,
    "gas_weekly_2016": 4836,
    "diesel_weekly_2016": 4836,
    "gas_daily_2014": 13800,
    "gas_daily_2015": 17043,
    "iqca_daily_2015": 24206,
}
EXPECTED_REGIONS = {
    "gas_weekly_2015": 93,
    "premium_weekly_2015": 93,
    "diesel_weekly_2015": 94,
    "pme_weekly_2015": 98,
    "gas_weekly_2016": 93,
    "diesel_weekly_2016": 93,
    "gas_daily_2014": 69,
    "gas_daily_2015": 69,
    "iqca_daily_2015": 98,
}
TAX_SOURCE_REL = "team/02/02_税额.xlsx"
TAX_SOURCE_SHA256 = "8d1396ed3f4e3a9dade8524236b629857f241ef92fa746a9ef674b68f70b9ce4"
TAX_MEMBER02_VERSION = "2号成员 v1.0（2026-12-30；远端 main 短提交 eddd012）"
TAX_MULTIPLIER_ADDITIVE = 1.149750
TAX_MULTIPLIER_COMPOUND = 1.154737
TAX_EFFECTIVE_UNTAXED_USED = {"NEAR": 3.00, "OUTER": 1.00, "COLLINES": 0.00, "NORTH": 0.00,
                              "JOLIETTE": 0.00, "ROUYN": 0.00, "MONTREAL": 0.00}
# 税额证据状态：数值来自 2 号表不等于所有制度/权重假设均已独立验收。
# 这些是证据档位标签，不是税额估计；每个市场在 52 周使用同一个标签。
TAX_STATUS = {
    "NEAR": "member02_derived_medium_weights_pending",
    "OUTER": "member02_derived_medium_weights_pending",
    "COLLINES": "member02_zero_mediumhigh_designated_pending",
    "NORTH": "member02_zero_mediumhigh_designated_pending",
    "JOLIETTE": "member02_zero_mediumhigh_designated_pending",
    "ROUYN": "member02_reference_zero_exposure_pending",
    "MONTREAL": "member02_zero_mediumhigh_artm_constant",
}
MEMBER02_SNAPSHOT_FILES = {
    "02_税额.xlsx": "8d1396ed3f4e3a9dade8524236b629857f241ef92fa746a9ef674b68f70b9ce4",
    "02_政策核验与计算说明.md": "ecc5340caeb51d2784af9de21c9b3a81699117fc265a8eb45710d838aea3cc3c",
    "02_交接.md": "5b819d66ea3a077ede52ffbd86a0f661990d033c1d2c05514c99b9842a68173d",
    "02_crosscheck.py": "60ac0fa6503a2b720b50d6a2a043c06d80bd7f6282f2c460e17c0d6c6c024dd7",
}
TAX_BOUNDARY = (
    "v2 已收到并回填 2 号成员 team/02/02_税额.xlsx（v1.0）。tax_change_cpl 为 2 号表 I 列"
    "『含税全额传导基准』的价格方向取反：NEAR=+3.45、OUTER=+1.15、其余五市场=0.00 ¢/L；"
    "正=减税力度，不是价格水平、不是回归估计，也不是近组减对照的差值。它是本市场相对"
    "无该项改革的汽油名义全额传导基准，仅对汽油。近组−外组=3.45−1.15=2.30；近组−零对照=3.45。"
    "2 号采用相加口径 1.149750（GST5%+QST9.975%）；复合口径约3.46/1.15，二者差异留稳健性说明。"
    "tax_evidence_status 逐市场记录证据档位：NEAR/OUTER 中（差分反推，站点权重待核）；"
    "COLLINES/NORTH/JOLIETTE 中高（非边境法定0，指定区覆盖待核）；ROUYN 为差分参照，绝对暴露待核；"
    "MONTREAL 中高（非边境0，ARTM +3¢/L 恒定只影响水平）。数值填满不等于税额、权重或因果效应已独立证实。"
    "不用 IQCA 反推去替换 2 号表基准，也不把本列推广到 premium/diesel/PME。"
)


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def load_tax_mapping(root: Path) -> tuple[dict[str, dict[str, Any]], dict[str, Any]]:
    """读取 2 号成员税额主表，并把『本市场含税全额传导基准』转成面板 signed 口径。

    2 号表 I 列是价格方向（负=减税），面板历史契约是减税为正，因此 tax_change_cpl=-I。
    数值以 2 号表为唯一来源；这里只做符号转换和独立的一致性断言，不修改 2 号源文件。
    """
    src = root / TAX_SOURCE_REL
    assert src.is_file(), f"缺少 2 号税额表：{src}"
    actual_sha = sha256_file(src)
    assert actual_sha == TAX_SOURCE_SHA256, (actual_sha, TAX_SOURCE_SHA256)
    snapdir = SCRIPT_DIR / "reference" / "member02_v1_0"
    snapshots: list[dict[str, Any]] = []
    for fname, expected_sha in MEMBER02_SNAPSHOT_FILES.items():
        fp = snapdir / fname
        assert fp.is_file(), f"缺少 2 号快照：{fp}"
        got = sha256_file(fp)
        assert got == expected_sha, (fname, got, expected_sha)
        snapshots.append(
            {"path": fp.relative_to(root).as_posix(), "bytes": fp.stat().st_size, "sha256": got}
        )
    markets = pd.read_csv(root / "markets.csv", encoding="utf-8-sig", dtype=str)
    region_of = dict(zip(markets["code"].str.strip(), markets["region"].str.strip()))
    expected_i = {"NEAR": -3.45, "OUTER": -1.15, "COLLINES": 0.0, "NORTH": 0.0,
                  "JOLIETTE": 0.0, "ROUYN": 0.0, "MONTREAL": 0.0}
    expected_j = {"NEAR": -3.45, "OUTER": -1.10, "COLLINES": 0.0, "NORTH": -0.05,
                  "JOLIETTE": 0.0, "ROUYN": 0.0, "MONTREAL": 0.0}

    wb = load_workbook(src, data_only=True, read_only=True)
    try:
        assert wb.sheetnames == ["七市场税额表", "法定档位与含税算式", "IQCA交叉验证"], wb.sheetnames
        ws = wb["七市场税额表"]
        mapping: dict[str, dict[str, Any]] = {}
        for row_idx, code in enumerate(ROLE.keys(), start=2):
            row = [ws.cell(row=row_idx, column=col).value for col in range(1, 15)]
            assert str(row[0]).strip() == code, (row_idx, row[0], code)
            assert str(row[1]).strip() == region_of[code], (code, row[1], region_of[code])
            raw_i = float(row[8])
            raw_j = float(row[9])
            assert abs(raw_i - expected_i[code]) < 1e-9, (code, raw_i, expected_i[code])
            assert abs(raw_j - expected_j[code]) < 1e-9, (code, raw_j, expected_j[code])
            # 2 号表 I 为负或零；转成面板的『减税为正』力度，并消除 -0.0。
            tax = round(-raw_i, 2)
            if abs(tax) < 1e-12:
                tax = 0.0
            assert tax >= 0.0
            expected_tax = round(TAX_EFFECTIVE_UNTAXED_USED[code] * TAX_MULTIPLIER_ADDITIVE, 2)
            assert abs(tax - expected_tax) < 1e-9, (code, tax, expected_tax)
            mapping[code] = {
                "market_code": code,
                "region": region_of[code],
                "member02_row_in_七市场税额表": row_idx,
                "status": TAX_STATUS[code],
                "tax_change_cpl": float(tax),
                "member02_I_signed_price_direction_cpl": float(raw_i),
                "member02_effective_untaxed_increment_cpl_used": float(TAX_EFFECTIVE_UNTAXED_USED[code]),
                "member02_J_iqca_relative_jump_cpl": float(raw_j),
                "member02_D_before_untaxed_raw": str(row[3]),
                "member02_E_after_untaxed_raw": str(row[4]),
                "member02_F_statutory_increment_raw": str(row[5]),
                "member02_G_sample_effective_increment_raw": str(row[6]),
                "member02_price_effective_date_raw": str(row[10]),
                "member02_evidence_raw": str(row[13]),
            }
        assert list(mapping) == list(ROLE.keys())

        wsx = wb["IQCA交叉验证"]
        iqca_rows: list[dict[str, Any]] = []
        for row_idx, code in enumerate(ROLE.keys(), start=2):
            row = [wsx.cell(row=row_idx, column=col).value for col in range(1, 7)]
            assert str(row[0]).strip() == code
            inferred = float(row[5])
            mapping[code]["member02_iqca_inferred_untaxed_cpl"] = inferred
            assert abs(float(row[4]) - mapping[code]["member02_J_iqca_relative_jump_cpl"]) < 1e-9
            iqca_rows.append({
                "market_code": code,
                "pre_mean_0330_0331_cpl": float(row[1]),
                "post_mean_0401_0402_cpl": float(row[2]),
                "raw_change_cpl": float(row[3]),
                "relative_to_rouyn_change_cpl": float(row[4]),
                "inferred_untaxed_increment_cpl": inferred,
            })
        wsx_final = wb["法定档位与含税算式"]
        formula_rows = []
        for row_idx in range(2, 17):
            item = wsx_final.cell(row=row_idx, column=1).value
            val = wsx_final.cell(row=row_idx, column=2).value
            note = wsx_final.cell(row=row_idx, column=3).value
            source = wsx_final.cell(row=row_idx, column=4).value
            if any(v is not None for v in (item, val, note, source)):
                formula_rows.append({
                    "item": str(item), "value_or_basis": str(val), "note": str(note), "source": str(source)
                })
    finally:
        wb.close()

    meta = {
        "source_path": TAX_SOURCE_REL,
        "source_sha256": actual_sha,
        "source_version": TAX_MEMBER02_VERSION,
        "source_workbook_sheets": ["七市场税额表", "法定档位与含税算式", "IQCA交叉验证"],
        "snapshot_directory": "team/04/delivery/reference/member02_v1_0",
        "snapshot_files": snapshots,
        "panel_column": "tax_change_cpl",
        "panel_sign_convention": "正=减税力度，负=增税力度；单位 ¢/L。由 2 号表 I 列取反，I 为价格方向（负=减税）。",
        "definition": "本市场适用的汽油含税有效税额变化的『全额传导基准』（改革使本市场单位税额下降的幅度），不是实现价格变化、不是回归估计、不是相对对照组的处理强度差。",
        "member02_I_definition": "含税全额传导基准(¢/L)：价格方向，负值；表内已计 GST/QST。",
        "multiplier_additive": TAX_MULTIPLIER_ADDITIVE,
        "multiplier_compound_reference": TAX_MULTIPLIER_COMPOUND,
        "baseline_tax_base": "仅汽油从量税（改革前/后优惠的法定未计税口径）；不含其他油品，不把税率百分数直接当税额。",
        "effective_date": "2015-04-01",
        "announcement_date": "2015-03-26",
        "near_minus_outer_inclusive_fullpass_cpl": 2.30,
        "near_minus_zero_control_inclusive_fullpass_cpl": 3.45,
        "rounding_note": "2 号表 I 已按 0.01 ¢/L 四舍五入；本脚本直接取 -I，不重新按未取整值覆盖。相加口径与复合口径的差别由 2 号表说明保留。",
        "nonmissing_rule": "v2 税额 364/364 已数值回填；零是 2 号表映射的基准值，不是缺失。",
        "member02_qualifications": [
            "NEAR/OUTER：法定档明确但样本平均增额由 IQCA 差分反推，站点销量权重未取得、待核；OUTER 反推 0.96≈1.00，表 I 的 -1.15 按名义 1.00×1.14975。",
            "COLLINES/NORTH/JOLIETTE：非边境法定0、改革周相对基准无实质跳变（NORTH −0.05 噪声）；是否落入指定区覆盖名单待核。",
            "ROUYN：IQCA 差分基准，定义为相对0；其绝对政策暴露尚未独立证明，不应称已证实纯对照。",
            "MONTREAL：非边境0、无相对跳变；ARTM +3 ¢/L 交通附加改革前后恒定，只影响水平不影响改革差分。",
            "IQCA 价格中税项构成与历史法定原文仍缺独立取得渠道（2 号交接中注明沙箱预算原文访问受限）；4 号只能回填 2 号表并保留证据档位，不能升级为已独立核实。",
        ],
        "formula_rows_from_member02": formula_rows,
        "iqca_crosscheck_rows_from_member02": iqca_rows,
    }
    return mapping, meta


def find_root(start: Path) -> Path:
    for candidate in (start, *start.parents):
        if (candidate / "markets.csv").is_file() and (
            candidate / "pilot_output" / "extracted_prices.csv"
        ).is_file():
            return candidate
    raise SystemExit("找不到仓库根目录（需同时含 markets.csv 和 pilot_output/extracted_prices.csv）")


def resolve_pdftotext(arg: str | None, root: Path) -> str:
    candidates: list[str] = []
    if arg:
        candidates.append(arg)
    on_path = shutil.which("pdftotext")
    if on_path:
        candidates.append(on_path)
    for base in (root.parent, root):
        candidates.extend(str(p) for p in base.glob(".scratch/poppler/*/Library/bin/pdftotext.exe"))
    for item in candidates:
        if Path(item).is_file():
            return str(Path(item).resolve())
    raise SystemExit(
        "未找到 pdftotext。请安装 poppler 并把其 bin 目录加入 PATH，"
        "或用 --pdftotext 指向 pdftotext 可执行文件。"
    )


def write_csv(df: pd.DataFrame, path: Path, *, encoding: str = "utf-8-sig", **kwargs: Any) -> None:
    df.to_csv(path, index=False, encoding=encoding, lineterminator="\n", **kwargs)


def window_for(week: str) -> str:
    if week in PRE_WEEKS:
        return "pre"
    if week in TRANSITION_WEEKS:
        return "transition"
    if week in POST_WEEKS:
        return "post"
    return "outside"


def to_builtin(obj: Any) -> Any:
    if isinstance(obj, dict):
        return {str(k): to_builtin(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [to_builtin(v) for v in obj]
    if isinstance(obj, (np.integer,)):
        return int(obj)
    if isinstance(obj, (np.floating,)):
        return None if pd.isna(obj) else float(obj)
    if isinstance(obj, (pd.Timestamp, datetime)):
        return obj.isoformat()
    if isinstance(obj, (np.bool_,)):
        return bool(obj)
    return obj


# ----------------------------- PDF 逐格核对 -----------------------------
DATE_RE = re.compile(r"\b20\d{2}-\d{2}-\d{2}\b")
FOOTER_PAGE_RE = re.compile(r"Page\s+(\d+)\s+de\s+(\d+)", flags=re.IGNORECASE)
REVISION_RE = re.compile(r"Données révisées le\s+(\d{4}-\d{2}-\d{2})")
ROW_RE = re.compile(r"^\s*(\S.*?)[ ]{2,}(\d{2,3},\d+|n/d|n\.d\.).*$")
NUM_TOKEN_RE = re.compile(r"^(?:\d{2,3},\d+|n/d|n\.d\.)$")


def norm_pdf_label(raw: str) -> str:
    """对齐 PDF 行名与 markets.csv：去编号、统一空格/撇号、法语 et -> &。"""
    s = unicodedata.normalize("NFC", raw)
    s = s.replace("’", "'").replace("‘", "'").replace("“", '"').replace("”", '"')
    s = re.sub(r"^\s*\d+(?:\.\s*|\s+)", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    s = s.replace(" et ", " & ")
    return s


def parse_pdf_cells(
    root: Path, pdftotext: str, markets: pd.DataFrame, weeks: list[str]
) -> dict[str, Any]:
    """从 PDF 文本层独立定位七市场 × 52 周的每个 2015 周度价格格。"""
    series_order = list(WEEKLY_SERIES.values())
    by_norm = {norm_pdf_label(r): r for r in markets["region"].tolist()}
    records: list[dict[str, Any]] = []
    parse_issues: list[str] = []
    for source, (field, series) in WEEKLY_SERIES.items():
        pdf = root / "sources" / f"{source}.pdf"
        # 元数据创建日期与纸面页脚修订日分别记录，二者不混称。
        creation_date = ""
        pdfinfo = Path(pdftotext).with_name("pdfinfo.exe" if Path(pdftotext).suffix.lower() == ".exe" else "pdfinfo")
        if pdfinfo.is_file():
            ip = subprocess.run(
                [str(pdfinfo), "-rawdates", "-enc", "UTF-8", str(pdf)],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                check=False,
            )
            if ip.returncode == 0:
                mi = re.search(
                    r"CreationDate:\s+D:(\d{4})(\d{2})(\d{2})",
                    ip.stdout.decode("utf-8", errors="replace"),
                )
                if mi:
                    creation_date = f"{mi.group(1)}-{mi.group(2)}-{mi.group(3)}"
        proc = subprocess.run(
            [pdftotext, "-layout", "-enc", "UTF-8", str(pdf), "-"],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            check=False,
        )
        if proc.returncode != 0:
            raise RuntimeError(f"pdftotext 失败：{source}\n{proc.stderr.decode('utf-8', 'replace')}")
        pages = proc.stdout.decode("utf-8", errors="replace").split("\f")
        found: dict[tuple[str, str], dict[str, Any]] = {}
        for page_idx, page_text in enumerate(pages, start=1):
            if not page_text.strip():
                continue
            mfoot = FOOTER_PAGE_RE.search(page_text)
            printed_page = int(mfoot.group(1)) if mfoot else page_idx
            total_pages = int(mfoot.group(2)) if mfoot else None
            mrev = REVISION_RE.search(page_text)
            revision = mrev.group(1) if mrev else ""
            lines = page_text.splitlines()
            headers: list[tuple[int, list[str]]] = []
            for li, line in enumerate(lines):
                ds = DATE_RE.findall(line)
                if len(ds) >= 4:
                    headers.append((li, ds))
            if not headers:
                continue
            for hi, (header_li, dates) in enumerate(headers):
                stop = headers[hi + 1][0] if hi + 1 < len(headers) else len(lines)
                for row_li in range(header_li + 1, stop):
                    line = lines[row_li]
                    m = ROW_RE.match(line)
                    if not m:
                        continue
                    label_raw = re.sub(r"\s+", " ", m.group(1)).strip()
                    region = by_norm.get(norm_pdf_label(label_raw))
                    if region is None:
                        continue
                    tokens = line[m.start(2) :].split()
                    if len(tokens) != len(dates) or not all(NUM_TOKEN_RE.match(x) for x in tokens):
                        parse_issues.append(
                            f"{source} printed_page={printed_page} row={label_raw!r}: "
                            f"token数 {len(tokens)} != 日期列数 {len(dates)}"
                        )
                        continue
                    code = str(markets.loc[markets["region"] == region, "code"].iloc[0])
                    for col_idx, (date, token) in enumerate(zip(dates, tokens), start=1):
                        key = (code, date)
                        if key in found:
                            parse_issues.append(f"{source} 重复定位 {key}，第二次 page={printed_page}")
                            continue
                        if token in ("n/d", "n.d."):
                            pdf_val = float("nan")
                        else:
                            pdf_val = float(token.replace(",", "."))
                        found[key] = {
                            "series": series,
                            "price_field": field,
                            "market_code": code,
                            "region": region,
                            "week_label": date,
                            "pdf_value_cpl": pdf_val,
                            "pdf_cell_raw": token,
                            "source_pdf": f"sources/{source}.pdf",
                            "pdf_printed_page": printed_page,
                            "pdf_total_pages": total_pages,
                            "page_revision_date": revision,
                            "pdf_metadata_creation_date": creation_date,
                            "pdf_row_label_raw": label_raw,
                            "pdf_col_index_1based": col_idx,
                            "pdf_col_date": date,
                            "pdf_header_line_1based": header_li + 1,
                            "pdf_row_line_1based": row_li + 1,
                        }
        expected = {(str(r.code), w) for r in markets.itertuples() for w in weeks}
        missing = expected - set(found)
        extra = set(found) - expected
        if missing:
            parse_issues.append(f"{source}: 未定位 {len(missing)} 个目标格，样例 {sorted(missing)[:5]}")
        if extra:
            parse_issues.append(f"{source}: 定位到目标外日期列 {len(extra)} 个，样例 {sorted(extra)[:5]}")
        records.extend(found.values())
    if parse_issues:
        raise RuntimeError("PDF 核对解析异常：\n" + "\n".join(parse_issues[:20]))
    return {"records": records, "series_order": series_order}


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--pdftotext", default=None, help="pdftotext 可执行文件路径")
    ap.add_argument("--out", default=str(SCRIPT_DIR), help="输出目录（默认本脚本所在目录）")
    args = ap.parse_args()

    root = find_root(Path(args.out).resolve())
    out = Path(args.out).resolve()
    out.mkdir(parents=True, exist_ok=True)
    extracted_path = root / "pilot_output" / "extracted_prices.csv"
    manifest_path = root / "pilot_output" / "source_manifest.csv"

    print(f"[1/7] 读取并校验 {extracted_path}")
    prices = pd.read_csv(
        extracted_path,
        encoding="utf-8-sig",
        dtype={"source": str, "region": str, "date": str},
    )
    prices["cents_per_litre"] = pd.to_numeric(prices["cents_per_litre"], errors="raise").astype(float)
    assert list(prices.columns) == ["source", "region", "date", "cents_per_litre"]
    assert len(prices) == 84377, len(prices)
    assert int(prices.isna().sum().sum()) == 0, "pilot 输出出现缺失"
    assert int(prices.duplicated(["source", "region", "date"]).sum()) == 0
    inv = (
        prices.groupby("source", sort=False)
        .agg(
            price_rows=("cents_per_litre", "size"),
            regions=("region", "nunique"),
            distinct_dates=("date", "nunique"),
            date_min=("date", "min"),
            date_max=("date", "max"),
            value_min_cpl=("cents_per_litre", "min"),
            value_max_cpl=("cents_per_litre", "max"),
        )
        .reset_index()
    )
    for row in inv.itertuples(index=False):
        assert int(row.price_rows) == EXPECTED_ROWS[row.source], row.source
        assert int(row.regions) == EXPECTED_REGIONS[row.source], row.source
    assert (prices["cents_per_litre"] > 0).all()

    markets = pd.read_csv(root / "markets.csv", encoding="utf-8-sig", dtype=str)
    markets["code"] = markets["code"].str.strip()
    markets["region"] = markets["region"].str.strip()
    assert markets["code"].tolist() == list(ROLE.keys()), markets["code"].tolist()
    assert markets["region"].nunique() == 7
    region_to_code = dict(zip(markets["region"], markets["code"]))
    regions = markets["region"].tolist()
    # v2 最终回填：唯一税额来源为 2 号成员的 v1.0 表；值、状态、原始证据均入审计。
    tax_mapping, tax_meta = load_tax_mapping(root)
    assert [tax_mapping[c]["region"] for c in ROLE] == regions

    manifest = pd.read_csv(manifest_path, encoding="utf-8-sig", dtype=str)
    source_hashes: list[dict[str, Any]] = []
    for row in manifest.itertuples(index=False):
        fp = root / row.file
        got = sha256_file(fp)
        ok = got.lower() == str(row.sha256).strip().lower()
        source_hashes.append(
            {"file": row.file, "sha256": got, "matches_manifest": ok, "price_rows_manifest": int(row.price_rows)}
        )
    assert all(x["matches_manifest"] for x in source_hashes), "来源 PDF/CSV 哈希与 manifest 不符"

    print("[2/7] 取 2015 周度四张表并连接")
    weekly: dict[str, pd.DataFrame] = {}
    weeks: list[str] | None = None
    for source, (field, _) in WEEKLY_SERIES.items():
        s = prices[(prices["source"] == source) & (prices["region"].isin(regions))].copy()
        assert len(s) == 364, (source, len(s))
        assert int(s.duplicated(["region", "date"]).sum()) == 0
        assert not s[["region", "date", "cents_per_litre"]].isna().any().any()
        if source == "gas_weekly_2015":
            weeks = sorted(s["date"].unique().tolist())
            assert len(weeks) == 52
            assert all(pd.Timestamp(w).weekday() == 0 for w in weeks), "周标签应为星期一"
        else:
            assert sorted(s["date"].unique().tolist()) == weeks, f"{source} 周标签与主表不一致"
        assert set(s["date"]) == set(weeks or [])
        assert (s.groupby("region")["date"].nunique() == 52).all()
        piv = s.pivot(index="region", columns="date", values="cents_per_litre").reindex(index=regions, columns=weeks)
        assert not piv.isna().any().any(), f"{source} 七市场有缺格"
        weekly[field] = piv
    assert weeks is not None

    panel = pd.MultiIndex.from_product([regions, weeks], names=["region", "week_label"]).to_frame(index=False)
    panel["market_code"] = panel["region"].map(region_to_code)
    panel["market_role"] = panel["market_code"].map(ROLE)
    panel["in_core6"] = panel["market_code"].isin(CORE6).astype(int)
    panel["window"] = panel["week_label"].map(window_for)

    merge_audit: list[dict[str, Any]] = []
    base_keys = panel[["region", "week_label"]].copy()
    for source, (field, _) in WEEKLY_SERIES.items():
        before = len(panel)
        right = weekly[field].stack().rename("__value").reset_index()
        right.columns = ["region", "week_label", "__value"]
        assert int(right.duplicated(["region", "week_label"]).sum()) == 0
        marker = f"__merge_{field}"
        merged = panel.merge(right, on=["region", "week_label"], how="left", validate="one_to_one", indicator=marker)
        matched = int((merged[marker] == "both").sum())
        left_only = int((merged[marker] == "left_only").sum())
        right_only = int(
            len(right.merge(base_keys, on=["region", "week_label"], how="left", indicator="__r").query("__r == 'left_only'"))
        )
        merged = merged.drop(columns=[marker]).rename(columns={"__value": field})
        assert len(merged) == before
        panel = merged
        merge_audit.append(
            {
                "price_field": field,
                "right_source": source,
                "left_rows_before": before,
                "right_rows_after_seven_market_filter": len(right),
                "matched_both": matched,
                "left_unmatched": left_only,
                "right_unmatched": right_only,
                "rows_after": len(panel),
                "rows_added": len(panel) - before,
                "value_nonmissing_after": int(panel[field].notna().sum()),
            }
        )
        assert matched == 364 and left_only == 0 and right_only == 0 and len(merged) == before

    # v2：按市场回填 2 号表的含税全额传导基准（符号转成“减税为正”）。
    # 2 号表把零作为其映射基准；证据限制写入 tax_evidence_status 与审计，不把填零说成实测。
    panel["tax_change_cpl"] = panel["market_code"].map(
        {code: rec["tax_change_cpl"] for code, rec in tax_mapping.items()}
    ).astype("float64")
    panel["tax_evidence_status"] = panel["market_code"].map(
        {code: rec["status"] for code, rec in tax_mapping.items()}
    )
    panel_cols = [
        "region",
        "market_code",
        "market_role",
        "in_core6",
        "week_label",
        "window",
        "gas_cpl",
        "premium_cpl",
        "diesel_cpl",
        "pme_cpl",
        "tax_change_cpl",
        "tax_evidence_status",
    ]
    panel = panel[panel_cols].copy()
    assert len(panel) == 364 and panel.shape[1] == 12
    assert list(panel["market_code"].drop_duplicates()) == list(ROLE.keys())
    assert int(panel["tax_change_cpl"].notna().sum()) == 364
    assert pd.api.types.is_float_dtype(panel["tax_change_cpl"])
    assert (panel["tax_change_cpl"] >= 0).all()
    for code, rec in tax_mapping.items():
        sub = panel[panel["market_code"] == code]
        assert len(sub) == 52
        assert (sub["tax_change_cpl"] == rec["tax_change_cpl"]).all(), (code, rec["tax_change_cpl"])
        assert (sub["tax_evidence_status"] == rec["status"]).all(), code
    assert int(panel[["gas_cpl", "premium_cpl", "diesel_cpl", "pme_cpl", "tax_change_cpl"]].isna().sum().sum()) == 0
    # 四个价格列保留 1 位小数；税额的 0.05 级精度必须保留两位（3.45 / 1.15 / 0.00），
    # 故税额先格式化为定长两位文本，不套用价格的 %.1f。
    panel_for_csv = panel.copy()
    panel_for_csv["tax_change_cpl"] = panel["tax_change_cpl"].map(lambda v: f"{float(v):.2f}")
    write_csv(panel_for_csv, out / "04_panel_v2.csv", float_format="%.1f")
    roundtrip = pd.read_csv(out / "04_panel_v2.csv", encoding="utf-8-sig")
    assert int(roundtrip["tax_change_cpl"].notna().sum()) == 364
    for code, rec in tax_mapping.items():
        assert (roundtrip.loc[roundtrip["market_code"] == code, "tax_change_cpl"] == rec["tax_change_cpl"]).all(), code

    print("[3/7] 主窗口汽油 7×8 矩阵与日度另存")
    main = panel[panel["window"].isin(["pre", "post"])].copy()
    assert len(main) == 56
    assert (main.groupby("market_code")["week_label"].nunique() == 8).all()
    wide = main.pivot(index=["market_code", "region"], columns="week_label", values="gas_cpl")
    wide = wide.reindex(
        index=pd.MultiIndex.from_tuples(
            list(zip(markets["code"], markets["region"])), names=["market_code", "region"]
        ),
        columns=MAIN_WEEKS,
    )
    assert wide.notna().all().all() and wide.shape == (7, 8)
    wide = wide.reset_index()
    write_csv(wide, out / "04_mainwindow_gas_7x8.csv", float_format="%.1f")

    daily = prices[prices["source"].isin(DAILY_SERIES)].copy()
    assert len(daily) == 55049
    daily["granularity"] = "daily"
    daily["matched_qc_market_code_exact"] = daily["region"].map(region_to_code).fillna("")
    daily["used_in_main_panel"] = 0
    daily["source_description"] = daily["source"].map(DAILY_SERIES)
    daily = daily.sort_values(["source", "region", "date"], kind="mergesort").reset_index(drop=True)
    daily = daily[
        [
            "source",
            "source_description",
            "region",
            "date",
            "cents_per_litre",
            "granularity",
            "matched_qc_market_code_exact",
            "used_in_main_panel",
        ]
    ]
    write_csv(daily, out / "04_daily_prices.csv", float_format="%.1f")
    daily_cov = (
        daily.groupby("source", sort=False)
        .agg(
            rows=("cents_per_litre", "size"),
            n_regions=("region", "nunique"),
            n_dates=("date", "nunique"),
            date_min=("date", "min"),
            date_max=("date", "max"),
            n_rows_with_exact_market_name=("matched_qc_market_code_exact", lambda x: int((x != "").sum())),
            matched_market_codes=("matched_qc_market_code_exact", lambda x: ";".join(sorted(set(x) - {""}))),
        )
        .reset_index()
    )
    daily_cov["used_in_main_panel"] = 0
    write_csv(daily_cov, out / "04_daily_coverage.csv")
    gas15 = daily[daily["source"] == "gas_daily_2015"]
    full_business_days = pd.bdate_range(gas15["date"].min(), gas15["date"].max())
    missing_business_days = [d.strftime("%Y-%m-%d") for d in full_business_days if d.strftime("%Y-%m-%d") not in set(gas15["date"])]

    print("[4/7] Ottawa 普通汽油辅助摘录（不进面板）")
    raw_on = pd.read_csv(root / "sources" / "ontario_weekly.csv", dtype=str, keep_default_na=False)
    aux = raw_on[
        (raw_on["Fuel Type"].str.strip() == "Regular Unleaded Gasoline")
        & (raw_on["Date"] >= "2015-01-01")
        & (raw_on["Date"] <= "2016-12-31")
    ].copy()
    assert len(aux) == 104, len(aux)
    assert (aux["Ottawa"].str.strip() != "").all()
    aux["date"] = aux["Date"].str.strip()
    aux["weekday"] = pd.to_datetime(aux["date"]).dt.day_name()
    aux["ottawa_regular_cpl"] = pd.to_numeric(aux["Ottawa"].str.strip(), errors="raise").astype(float)
    aux["study_year"] = aux["date"].str[:4]
    aux["fuel_type_en"] = aux["Fuel Type"].str.strip()
    aux["fuel_type_fr"] = aux["Type de carburant"].str.strip()
    aux["source_file"] = "sources/ontario_weekly.csv"
    qc_week_labels = set(prices.loc[prices["source"].isin(["gas_weekly_2015", "gas_weekly_2016"]), "date"])
    aux["exact_match_quebec_week_label_same_year"] = aux["date"].isin(qc_week_labels)
    aux = aux[
        [
            "date",
            "weekday",
            "study_year",
            "ottawa_regular_cpl",
            "fuel_type_en",
            "fuel_type_fr",
            "source_file",
            "exact_match_quebec_week_label_same_year",
        ]
    ].sort_values("date").reset_index(drop=True)
    write_csv(aux, out / "04_aux_ontario_regular_2015_2016.csv", float_format="%.1f")
    aux_weekday_counts = aux["weekday"].value_counts().to_dict()
    aux_exact15 = int(((aux["study_year"] == "2015") & aux["exact_match_quebec_week_label_same_year"]).sum())
    assert aux_exact15 == 46

    print("[5/7] 逐格回查 2015 四张 PDF（需 pdftotext）")
    pdftotext = resolve_pdftotext(args.pdftotext, root)
    parsed = parse_pdf_cells(root, pdftotext, markets, weeks)
    ev = pd.DataFrame(parsed["records"])
    assert len(ev) == 1456, len(ev)
    # 与面板数值逐键比对
    # 将 PDF 逐格值与面板同键的值比较（所有 1456 格都能匹配）。
    panel_long = panel.melt(
        id_vars=["market_code", "region", "week_label", "window"],
        value_vars=["gas_cpl", "premium_cpl", "diesel_cpl", "pme_cpl"],
        var_name="price_field",
        value_name="panel_value_cpl",
    )
    ev = ev.merge(
        panel_long[["market_code", "week_label", "price_field", "panel_value_cpl"]],
        on=["market_code", "week_label", "price_field"],
        how="left",
        validate="many_to_one",
    )
    assert len(ev) == 1456 and ev["panel_value_cpl"].notna().all()
    both_na = ev["pdf_value_cpl"].isna() & ev["panel_value_cpl"].isna()
    ev["match"] = both_na | ((ev["pdf_value_cpl"] - ev["panel_value_cpl"]).abs() <= 1e-9)
    ev["window"] = ev["week_label"].map(window_for)
    if not bool(ev["match"].all()):
        bad = ev.loc[~ev["match"], ["series", "market_code", "week_label", "pdf_value_cpl", "panel_value_cpl"]]
        raise RuntimeError("PDF 回查与面板不一致：\n" + bad.to_string(index=False))
    ev["source_pdf"] = ev["source_pdf"].str.replace("\\", "/", regex=False)
    ev = ev[
        [
            "series",
            "price_field",
            "market_code",
            "region",
            "week_label",
            "window",
            "panel_value_cpl",
            "pdf_value_cpl",
            "pdf_cell_raw",
            "match",
            "source_pdf",
            "pdf_printed_page",
            "pdf_total_pages",
            "page_revision_date",
            "pdf_metadata_creation_date",
            "pdf_row_label_raw",
            "pdf_col_index_1based",
            "pdf_col_date",
            "pdf_header_line_1based",
            "pdf_row_line_1based",
        ]
    ]
    write_csv(ev, out / "04_pdf_cell_check_weekly2015.csv", float_format="%.1f")
    # 锚点：Gatineau (00–15 km) 汽油 2/23、4/6 的印刷页与值。
    anchors: list[dict[str, Any]] = []
    for week, exp_page, exp_val in (("2015-02-23", 3, 100.4), ("2015-04-06", 6, 104.7)):
        r = ev[(ev["series"] == "gas") & (ev["market_code"] == "NEAR") & (ev["week_label"] == week)]
        assert len(r) == 1
        rr = r.iloc[0]
        assert int(rr["pdf_printed_page"]) == exp_page, (week, rr["pdf_printed_page"])
        assert abs(float(rr["pdf_value_cpl"]) - exp_val) < 1e-9
        anchors.append(
            {
                "market_code": "NEAR",
                "region": rr["region"],
                "week_label": week,
                "gas_cpl": float(rr["pdf_value_cpl"]),
                "source_pdf": rr["source_pdf"],
                "pdf_printed_page": int(rr["pdf_printed_page"]),
                "pdf_row_label_raw": rr["pdf_row_label_raw"],
                "pdf_col_index_1based": int(rr["pdf_col_index_1based"]),
                "pdf_cell_raw": rr["pdf_cell_raw"],
                "page_revision_date": rr["page_revision_date"],
                "pdf_metadata_creation_date": rr["pdf_metadata_creation_date"],
            }
        )

    pdf_summary = (
        ev.groupby("series", sort=False)
        .agg(
            price_field=("price_field", "first"),
            source_pdf=("source_pdf", "first"),
            target_cells=("match", "size"),
            located_cells=("pdf_value_cpl", lambda s: int(s.notna().sum())),
            matched_cells=("match", lambda s: int(s.sum())),
            mismatched_cells=("match", lambda s: int((~s).sum())),
            printed_page_min=("pdf_printed_page", "min"),
            printed_page_max=("pdf_printed_page", "max"),
            footer_revision_date_nonblank=("page_revision_date", "first"),
            pdf_metadata_creation_date=("pdf_metadata_creation_date", "first"),
        )
        .reset_index()
    )
    assert (pdf_summary["target_cells"] == 364).all() and (pdf_summary["matched_cells"] == 364).all()
    assert int(((ev["series"] == "gas") & ev["window"].isin(["pre", "post"])).sum()) == 56

    print("[6/7] 覆盖、缺失与样本构造审计")
    core_cov_rows: list[dict[str, Any]] = []
    for code in CORE6:
        for field, series in [("gas_cpl", "gas"), ("diesel_cpl", "diesel"), ("pme_cpl", "pme"), ("premium_cpl", "premium")]:
            sub = panel[panel["market_code"] == code]
            n_good = int(sub[field].notna().sum())
            evn = ev[(ev["series"] == series) & (ev["market_code"] == code)]
            core_cov_rows.append(
                {
                    "market_code": code,
                    "region": sub["region"].iloc[0],
                    "series": series,
                    "price_field": field,
                    "weeks_expected": 52,
                    "weeks_nonmissing": n_good,
                    "coverage_ratio": n_good / 52,
                    "pdf_cells_matched": int(evn["match"].sum()),
                }
            )
    cov = pd.DataFrame(core_cov_rows)
    assert (cov["weeks_nonmissing"] == 52).all() and (cov["pdf_cells_matched"] == 52).all()
    write_csv(cov, out / "04_core6_coverage.csv", float_format="%.4f")
    # 六核心在汽油、柴油、PME 三个必需序列的共同周数
    common_weeks = {}
    for code in CORE6:
        sub = panel[panel["market_code"] == code]
        ok = sub[["gas_cpl", "diesel_cpl", "pme_cpl"]].notna().all(axis=1)
        common_weeks[code] = sorted(sub.loc[ok, "week_label"].tolist())
    assert all(len(v) == 52 for v in common_weeks.values())

    missing_counts = {c: int(panel[c].isna().sum()) for c in panel.columns}
    missing_pct = {c: round(100.0 * n / len(panel), 4) for c, n in missing_counts.items()}
    window_counts = panel["window"].value_counts().to_dict()
    window_market_counts: dict[str, dict[str, int]] = {}
    for w in ("pre", "transition", "post", "outside"):
        sub = panel[panel["window"] == w]
        window_market_counts[w] = {
            "weeks": int(sub["week_label"].nunique()),
            "markets": int(sub["market_code"].nunique()),
            "rows": int(len(sub)),
        }
    assert window_counts == {"outside": 294, "pre": 28, "post": 28, "transition": 14}, window_counts

    sample_construction = [
        {"step": "0", "stage": "pilot 原始提取", "rule": "9 个 PDF → extracted_prices.csv；一行=来源×地区×日期 的一个价格单元格", "rows_before": 84377, "rows_removed": 0, "rows_after": 84377, "unit": "价格单元格", "note": "9 来源逐源行数/地区数均与来源清单一致；无空值、无重复键"},
        {"step": "1", "stage": "取 2015 汽油周度主结果变量", "rule": "source = gas_weekly_2015", "rows_before": 84377, "rows_removed": 79541, "rows_after": 4836, "unit": "价格单元格", "note": "未取其他来源作主结果变量；premium/diesel/PME 稍后按地区×周作为列连接；日度不进面板"},
        {"step": "2", "stage": "精确匹配 markets.csv 七地区", "rule": "region ∈ markets.csv 的 7 个完整名称", "rows_before": 4836, "rows_removed": 4472, "rows_after": 364, "unit": "价格单元格", "note": "7 市场 × 52 周 = 364；其余 86 个地区的 4,472 个价格格不进入本面板"},
        {"step": "3", "stage": "长表转宽表并建立平衡网格", "rule": "一行=地区×周，汽油 52 列为宽表后重排为面板结构", "rows_before": 364, "rows_removed": 0, "rows_after": 364, "unit": "市场×周观测", "note": "重排不改观测集合；每地区 52 周齐全"},
        {"step": "4", "stage": "左连接 premium", "rule": "key = (region, week_label)，多对一校验", "rows_before": 364, "rows_removed": 0, "rows_after": 364, "unit": "市场×周观测", "note": "right 364 行；matched 364；主表未匹配 0；右表未用 0；premium 非缺失 364"},
        {"step": "5", "stage": "左连接 diesel", "rule": "key = (region, week_label)，多对一校验", "rows_before": 364, "rows_removed": 0, "rows_after": 364, "unit": "市场×周观测", "note": "right 364 行；matched 364；主表未匹配 0；右表未用 0；diesel 非缺失 364"},
        {"step": "6", "stage": "左连接 pme", "rule": "key = (region, week_label)，多对一校验", "rows_before": 364, "rows_removed": 0, "rows_after": 364, "unit": "市场×周观测", "note": "right 364 行；matched 364；主表未匹配 0；右表未用 0；pme 非缺失 364"},
        {"step": "7", "stage": "标记研究窗口（保留全年）", "rule": "pre = 2/23–3/16 四周；post = 4/6–4/27 四周；3/23、3/30 = transition；其余 = outside", "rows_before": 364, "rows_removed": 0, "rows_after": 364, "unit": "市场×周观测", "note": "标记而非删行；全七市场主窗口 pre+post = 56 格；六核心主窗口=48；outside 294 行"},
        {"step": "8", "stage": "六核心地区子样本", "rule": "in_core6 == 1，即 NEAR + 五个 candidate_control，不含 OUTER", "rows_before": 364, "rows_removed": 52, "rows_after": 312, "unit": "市场×周观测", "note": "子样本指标，不删除面板行；OUTER 留作低剂量比较；六核心各自 gas/diesel/PME 共同 52 周"},
        {"step": "9", "stage": "按 2 号成员税额表回填（v2 最终）", "rule": "market_code → 2 号表 I 列含税全额传导基准取反；不增删观测、不插值", "rows_before": 364, "rows_removed": 0, "rows_after": 364, "unit": "市场×周观测", "note": "tax_change_cpl 非缺失 364/364；NEAR +3.45、OUTER +1.15、其余 0.00 ¢/L；tax_evidence_status 四类按下表/审计映射，数值已填但制度与权重待核项仍保留"},
    ]
    # 由计算数而非手填数生成第1–2步行数，防文字与代码漂移。
    sample_construction[1]["rows_after"] = int((prices["source"] == "gas_weekly_2015").sum())
    sample_construction[1]["rows_removed"] = 84377 - sample_construction[1]["rows_after"]
    sample_construction[2]["rows_before"] = sample_construction[1]["rows_after"]
    sample_construction[2]["rows_after"] = len(weekly["gas_cpl"].stack())
    sample_construction[2]["rows_removed"] = sample_construction[2]["rows_before"] - sample_construction[2]["rows_after"]
    # 合并步骤与审计表对齐
    for offset, ma in enumerate(merge_audit):
        row = sample_construction[3 + offset]
        row["rows_before"] = ma["left_rows_before"]
        row["rows_after"] = ma["rows_after"]
        row["rows_removed"] = ma["left_rows_before"] - ma["rows_after"]
    assert sample_construction[-1]["rows_after"] == len(panel)

    inv_records = inv.to_dict(orient="records")
    audit: dict[str, Any] = {
        "panel_version": VERSION,
        "built_at_utc": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "generator": BUILT_BY,
        "status": "最终 v2（本地生成，尚未上传 GitHub，待用户上传）；已按 2 号成员 v1.0 税额表回填，权重/指定区等证据档位保留在 tax_evidence_status",
        "inputs": {
            "extracted_prices_path": "pilot_output/extracted_prices.csv",
            "extracted_prices_sha256": sha256_file(extracted_path),
            "source_manifest_path": "pilot_output/source_manifest.csv",
            "source_manifest_sha256": sha256_file(manifest_path),
            "markets_path": "markets.csv",
            "markets_sha256": sha256_file(root / "markets.csv"),
            "sources_hash_check": source_hashes,
        },
        "tax_integration": tax_meta,
        "tax_assignments": [tax_mapping[c] for c in ROLE],
        "counts": {
            "raw_extracted_rows": len(prices),
            "raw_sources": int(prices["source"].nunique()),
            "panel_rows": len(panel),
            "panel_cols": panel.shape[1],
            "markets": int(panel["market_code"].nunique()),
            "weeks": int(panel["week_label"].nunique()),
            "main_window_gas_cells": len(main),
            "core6_rows": int((panel["in_core6"] == 1).sum()),
            "daily_rows_separate": len(daily),
            "ontario_aux_rows": len(aux),
            "pdf_cells_checked": len(ev),
        },
        "source_inventory": inv_records,
        "weeks_2015": weeks,
        "week_labels_weekday_monday": True,
        "market_roles": ROLE,
        "core6": CORE6,
        "window_rules": {"pre": PRE_WEEKS, "transition": TRANSITION_WEEKS, "post": POST_WEEKS},
        "window_market_counts": window_market_counts,
        "merge_audit": merge_audit,
        "sample_construction": sample_construction,
        "missing_counts": missing_counts,
        "missing_pct": missing_pct,
        "tax_evidence_status_counts": {str(k): int(v) for k, v in panel["tax_evidence_status"].value_counts().items()},
        "tax_boundary": TAX_BOUNDARY,
        "core6_common_weeks_required": {k: len(v) for k, v in common_weeks.items()},
        "pdf_check_summary": pdf_summary.to_dict(orient="records"),
        "pdf_anchor_checks": anchors,
        "pdf_line_number_note": "pdf_header_line_1based / pdf_row_line_1based 是该印刷页 pdftotext 文本的行号（从1计），以便人工定位。",
        "daily_coverage": daily_cov.to_dict(orient="records"),
        "daily_gas_2015_weekdays_absent_inside_range": missing_business_days,
        "ontario_aux_summary": {
            "filter": "Fuel Type == Regular Unleaded Gasoline; Date in 2015-01-01..2016-12-31; Ottawa column",
            "rows": len(aux),
            "rows_2015": int((aux["study_year"] == "2015").sum()),
            "rows_2016": int((aux["study_year"] == "2016").sum()),
            "weekday_counts": aux_weekday_counts,
            "exact_matches_to_quebec_week_label_2015": aux_exact15,
            "used_in_main_panel": False,
            "note": "ON 原始日期多为周一/周二/周三；仅按日期字面匹配做审计，不把 Ottawa 值并入面板、不推断对齐规则。",
        },
        "files_written": [
            "04_panel_v2.csv",
            "04_mainwindow_gas_7x8.csv",
            "04_daily_prices.csv",
            "04_daily_coverage.csv",
            "04_aux_ontario_regular_2015_2016.csv",
            "04_pdf_cell_check_weekly2015.csv",
            "04_core6_coverage.csv",
            "04_audit_summary.json",
        ],
    }
    with (out / "04_audit_summary.json").open("w", encoding="utf-8", newline="\n") as f:
        json.dump(to_builtin(audit), f, ensure_ascii=False, indent=2)
        f.write("\n")

    print("[7/7] 自检通过")
    print(f"面板：{len(panel)} 行 × {panel.shape[1]} 列；七市场各 52 周；四价格列缺失 0。")
    print(f"主窗口汽油：{len(main)} 格；六核心全周 {int((panel['in_core6']==1).sum())} 行。")
    print(f"PDF 回查：{len(ev)} 个目标格，match={int(ev['match'].sum())}/{len(ev)}。")
    for a in anchors:
        print(f"锚点：{a['market_code']} {a['week_label']} gas={a['gas_cpl']}；{a['source_pdf']} 印刷页 {a['pdf_printed_page']}，列 {a['pdf_col_index_1based']}。")
    print("税额（v2 最终回填，2 号表 I 列取反；正=减税力度）：")
    for code in ROLE:
        rec = tax_mapping[code]
        print(f"  {code:<8} tax_change_cpl=+{rec['tax_change_cpl']:.2f}  status={rec['status']}")
    print("  近−外含税全额传导基准差 = +2.30 ¢/L；tax_change_cpl 非缺失 364/364。")
    print(f"输出目录：{out}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except AssertionError as exc:
        print(f"[ASSERTION FAILED] {exc}", file=sys.stderr)
        raise
