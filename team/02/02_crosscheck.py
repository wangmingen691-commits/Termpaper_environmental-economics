#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
张嘉任务2 v2.1：税额制度、消费者泵价、IQCA成本指标和控制组诊断。

运行：python team/02/02_crosscheck.py
输入：pilot_output/extracted_prices.csv
依赖：Python标准库。

严禁将IQCA解释为消费者泵价或独立的税收传导结果。IQCA包含燃油税、GST/QST等税费，
所以其政策周跳变主要是构造指标中税项变化的机械反映。消费者价格结果使用gas_weekly_2015。
"""
import csv
import os
from collections import defaultdict

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
DATA = os.path.join(ROOT, "pilot_output", "extracted_prices.csv")

MARKETS = {
    "NEAR": "Gatineau (00-15 km de l'Ontario)",
    "OUTER": "Gatineau (15-20 km de l'Ontario) & MRC Papineau",
    "COLLINES": "MRC Collines-de-l'Outaouais & sud de Vallée-de-la-Gatineau/Pontiac",
    "NORTH": "MRC La Vallée-de-la-Gatineau/Pontiac (nord)",
    "JOLIETTE": "MRC Joliette",
    "ROUYN": "Rouyn-Noranda",
    "MONTREAL": "Agglomération de Montréal (centre-est de l'île)",
}
# 依据2015预算：安省/新不伦瑞克边境增量4/3/2/1；指定区增量+1。
# NEAR/OUTER的样本平均约3/1来自2015 IQCA相对Rouyn反推，不是逐站名单或销量权重。
# COLLINES可能属于指定区：2026 IQCA样本税惠提示支持，但2015 IQCA短窗未显示跳变，暂不作为干净控制。
ZERO_EVENT_CONTROLS = ["NORTH", "JOLIETTE", "ROUYN", "MONTREAL"]

PRE_2015 = ["2015-02-23", "2015-03-02", "2015-03-09", "2015-03-16"]
POST_2015 = ["2015-04-06", "2015-04-13", "2015-04-20", "2015-04-27"]
TRANSITION = ["2015-03-23", "2015-03-30"]
PRETREND_2015 = [
    "2015-01-05","2015-01-12","2015-01-19","2015-01-26","2015-02-02",
    "2015-02-09","2015-02-16","2015-02-23","2015-03-02","2015-03-09","2015-03-16"
]
PRE_2016 = ["2016-02-22","2016-02-29","2016-03-07","2016-03-14"]
POST_2016 = ["2016-04-04","2016-04-11","2016-04-18","2016-04-25"]
PRETREND_2016 = [
    "2016-01-04","2016-01-11","2016-01-18","2016-01-25","2016-02-01",
    "2016-02-08","2016-02-15","2016-02-22","2016-02-29","2016-03-07","2016-03-14"
]
IQCA_PRE = ["2015-03-30","2015-03-31"]
IQCA_POST = ["2015-04-01","2015-04-02"]

GST, QST = 0.05, 0.09975
TAX_MULTIPLIER = 1 + GST + QST  # QST tax base excludes GST
EXPOSURE = {"NEAR": 3.00, "OUTER": 1.00, "COLLINES": None,
            "NORTH": 0.00, "JOLIETTE": 0.00, "ROUYN": 0.00, "MONTREAL": 0.00}


def mean(xs):
    if not xs:
        raise ValueError("窗口没有可用观测")
    return sum(xs) / len(xs)


def load_data():
    data = defaultdict(lambda: defaultdict(dict))
    with open(DATA, encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            data[row["source"]][row["region"]][row["date"]] = float(row["cents_per_litre"])
    return data


def values(data, source, code, dates):
    region = MARKETS[code]
    missing = [d for d in dates if d not in data[source][region]]
    if missing:
        raise ValueError(f"{source}/{code}缺少日期：{missing}")
    return [data[source][region][d] for d in dates]


def slope(y):
    n = len(y)
    xm = (n - 1) / 2
    ym = mean(y)
    return sum((i-xm)*(v-ym) for i,v in enumerate(y)) / sum((i-xm)**2 for i in range(n))


def print_retail_window(data):
    changes = {}
    print("\n一、消费者普通汽油周均泵价（gas_weekly_2015，¢/L）")
    print("政策前：2015-02-23至03-16四周；政策后：2015-04-06至04-27四周")
    print(f"{'市场':<10}{'前期均价':>10}{'后期均价':>10}{'变化':>10}")
    for code in MARKETS:
        pre = mean(values(data, "gas_weekly_2015", code, PRE_2015))
        post = mean(values(data, "gas_weekly_2015", code, POST_2015))
        changes[code] = post - pre
        print(f"{code:<10}{pre:>10.2f}{post:>10.2f}{changes[code]:>+10.2f}")
    controls = mean([changes[c] for c in ZERO_EVENT_CONTROLS])
    did = changes["NEAR"] - controls
    print(f"四个候选零增量控制市场等权平均变化：{controls:+.3f}")
    print(f"NEAR减四区平均变化（描述性DID差）：{did:+.3f}")
    print("注意：COLLINES未列入零增量控制，因指定区暴露可能存在，且历史样本证据相互矛盾。")


def print_pretrend(data):
    print("\n二、政策前趋势（2015-01-05至2015-03-16，11周OLS线性斜率，¢/周）")
    slopes = {}
    for code in MARKETS:
        y = values(data, "gas_weekly_2015", code, PRETREND_2015)
        slopes[code] = slope(y)
        print(f"{code:<10}{slopes[code]:+.3f}")
    c = mean([slopes[x] for x in ZERO_EVENT_CONTROLS])
    print(f"四个候选控制平均斜率：{c:+.3f}")
    print(f"NEAR相对控制组斜率差：{slopes['NEAR']-c:+.3f} ¢/周（不支持简单平行趋势假设）")


def print_leave_one_out(data):
    changes = {}
    for code in ["NEAR"] + ZERO_EVENT_CONTROLS:
        pre = mean(values(data, "gas_weekly_2015", code, PRE_2015))
        post = mean(values(data, "gas_weekly_2015", code, POST_2015))
        changes[code] = post - pre
    print("\n三、控制组逐一剔除敏感性（描述性DID差，¢/L）")
    for omit in ZERO_EVENT_CONTROLS:
        remaining = [changes[c] for c in ZERO_EVENT_CONTROLS if c != omit]
        did = changes["NEAR"] - mean(remaining)
        print(f"剔除{omit:<10}{did:+.3f}")


def print_placebo_2016(data):
    changes = {}
    print("\n四、2016年同日历窗口安慰剂（¢/L）")
    for code in ["NEAR"] + ZERO_EVENT_CONTROLS:
        pre = mean(values(data, "gas_weekly_2016", code, PRE_2016))
        post = mean(values(data, "gas_weekly_2016", code, POST_2016))
        changes[code] = post - pre
        print(f"{code:<10}{changes[code]:+.2f}")
    placebo = changes["NEAR"] - mean([changes[c] for c in ZERO_EVENT_CONTROLS])
    print(f"NEAR减四区控制平均变化：{placebo:+.3f}")
    print("该安慰剂不是因果估计；仅提示季节性/市场趋势会影响简单窗口差。")


def print_iqca_accounting(data):
    print("\n五、IQCA采购成本指标的税项核算诊断（¢/L；不是消费者泵价）")
    delta = {}
    for code in MARKETS:
        pre = mean(values(data, "iqca_daily_2015", code, IQCA_PRE))
        post = mean(values(data, "iqca_daily_2015", code, IQCA_POST))
        delta[code] = post - pre
    for code in MARKETS:
        rel = delta[code] - delta["ROUYN"]
        inferred = abs(rel) / TAX_MULTIPLIER
        print(f"{code:<10} raw={delta[code]:+6.2f} relative_to_Rouyn={rel:+6.2f} inferred_tax_equiv={inferred:5.2f}")
    print("IQCA=PMRC+运输+联邦/省级税费；税费包括TCP、GST、QST等。政策税项已经进入指标，故该跳变是机械税额核算诊断，不是独立传导证据。")


def main():
    data = load_data()
    print(f"GST={GST:.3%}, QST={QST:.3%}, 含税边际乘数={TAX_MULTIPLIER:.5f}")
    print_retail_window(data)
    print_pretrend(data)
    print_leave_one_out(data)
    print_placebo_2016(data)
    print_iqca_accounting(data)
    print("\n六、法定与样本暴露提醒")
    print("安省/新不伦瑞克边境2015增量：<5km=4¢；5-<10km=3¢；10-<15km=2¢；15-<20km=1¢。指定区1→2¢，增量+1¢。")
    print("NEAR/OUTER的3/1¢为地区样本平均推断，非逐站档位清单。COLLINES可能是指定区低剂量处理，历史2015 IQCA短窗未显示跳变，须申请2015样本站点资料核实。")
    print("站点销量数据受保密限制；请求站点坐标、匿名样本ID、各档站点数和样本平均算法即可，不应把销量权重编造出来。")
    print("不得将任何上述描述性差异表述为最终因果效应或消费者传导率。")


if __name__ == "__main__":
    main()
