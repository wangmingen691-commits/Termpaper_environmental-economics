#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
张嘉任务2：政策税额口径、挂牌价与IQCA成本指标的复核脚本。

输入：pilot_output/extracted_prices.csv
输出：终端打印七个市场的消费者挂牌价描述统计及IQCA成本端诊断。

运行：python team/02/02_crosscheck.py
仅依赖Python标准库。

注意：
- gas_weekly_2015 对应 Régie 的 ordinary gasoline weekly average price series，
  是地区平均泵价/挂牌零售价（消费者价格），不是IQCA。
- iqca_daily_2015 是 Indicateur quotidien des coûts d'acquisition，
  属于零售商采购成本指标，不是消费者支付价格。
- 所有窗口差异均为描述性统计，不自动构成DID或因果传导率。
"""
import csv
import os
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", ".."))
DATA = os.path.join(ROOT, "pilot_output", "extracted_prices.csv")

MARKETS = [
    ("NEAR", "Gatineau (00-15 km de l'Ontario)"),
    ("OUTER", "Gatineau (15-20 km de l'Ontario) & MRC Papineau"),
    ("COLLINES", "MRC Collines-de-l'Outaouais & sud de Vallée-de-la-Gatineau/Pontiac"),
    ("NORTH", "MRC La Vallée-de-la-Gatineau/Pontiac (nord)"),
    ("JOLIETTE", "MRC Joliette"),
    ("ROUYN", "Rouyn-Noranda"),
    ("MONTREAL", "Agglomération de Montréal (centre-est de l'île)"),
]

# 与组内统一的四周窗口一致；跳过3月23日、3月30日两个过渡/标签周。
PRE_WEEKS = ["2015-02-23", "2015-03-02", "2015-03-09", "2015-03-16"]
POST_WEEKS = ["2015-04-06", "2015-04-13", "2015-04-20", "2015-04-27"]
IQCA_PRE = ["2015-03-30", "2015-03-31"]
IQCA_POST = ["2015-04-01", "2015-04-02"]

GST = 0.05
QST = 0.09975
# QST税基包含GST；用于政策税额变化的复合税上税换算。
TAX_MULTIPLIER = (1 + GST) * (1 + QST)

def mean(values):
    if not values:
        raise ValueError("窗口内没有可用观测")
    return sum(values) / len(values)

def load_data():
    data = defaultdict(lambda: defaultdict(dict))
    with open(DATA, encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            data[row["source"]][row["region"]][row["date"]] = float(row["cents_per_litre"])
    return data

def get_window(series, region, dates):
    missing = [d for d in dates if d not in series.get(region, {})]
    if missing:
        raise ValueError(f"{region} 缺少日期：{missing}")
    return mean([series[region][d] for d in dates])

def print_retail(data):
    series = data["gas_weekly_2015"]
    changes = {}
    print("\n一、普通汽油每周平均泵价/挂牌零售价（消费者价格，¢/L）")
    print("窗口：政策前 2015-02-23 至 03-16 四周；政策后 2015-04-06 至 04-27 四周")
    print(f"{'市场':<10}{'前期均价':>11}{'后期均价':>11}{'前后变化':>11}")
    for code, region in MARKETS:
        pre = get_window(series, region, PRE_WEEKS)
        post = get_window(series, region, POST_WEEKS)
        changes[code] = post - pre
        print(f"{code:<10}{pre:>11.2f}{post:>11.2f}{changes[code]:>+11.2f}")
    controls = ["COLLINES", "NORTH", "JOLIETTE", "ROUYN", "MONTREAL"]
    control_change = mean([changes[c] for c in controls])
    print(f"五个候选对照市场的平均前后变化（市场等权）：{control_change:+.3f} ¢/L")
    print(f"NEAR减五区等权平均变化：{changes['NEAR'] - control_change:+.3f} ¢/L")
    print("解释边界：该数值是两个窗口均值之差，不是含固定效应、趋势或推断的正式DID估计。")

def print_iqca(data):
    series = data["iqca_daily_2015"]
    print("\n二、IQCA采购成本指标（成本端辅助诊断，不是消费者泵价，¢/L）")
    print("窗口：2015-03-30/31 对比 2015-04-01/02")
    print(f"{'市场':<10}{'前期均值':>11}{'后期均值':>11}{'变化':>11}")
    changes = {}
    for code, region in MARKETS:
        pre = get_window(series, region, IQCA_PRE)
        post = get_window(series, region, IQCA_POST)
        changes[code] = post - pre
        print(f"{code:<10}{pre:>11.2f}{post:>11.2f}{changes[code]:>+11.2f}")
    print("相对Rouyn-Noranda变化：")
    for code, _ in MARKETS:
        print(f"  {code:<10}{changes[code] - changes['ROUYN']:+.2f} ¢/L")
    print("注意：IQCA序列只能作为成本端/监管指标的辅助诊断，不可据此声称消费者价格实现全额传导。")

def main():
    data = load_data()
    print_retail(data)
    print_iqca(data)
    print("\n三、法定税额与销售税换算")
    print("2015年4月1日边境减税增额（安省/新不伦瑞克）：<5km=4¢/L；5–<10km=3¢/L；10–<15km=2¢/L；15–<20km=1¢/L。")
    print(f"GST={GST:.3%}；QST={QST:.3%}；复合税上税乘数={TAX_MULTIPLIER:.7f}")
    print(f"每减少1¢/L省燃油税，含GST/QST的理论价格变化约为{TAX_MULTIPLIER:.4f}¢/L。")
    print("NEAR为0–15km聚合区，不能将最近档4¢/L直接赋给整个NEAR；须取得站点档位及适当权重后再计算组均有效暴露。")
    print("在未核实控制区政策暴露、共同趋势、同期冲击和站点权重前，不计算或报告因果传导率。")

if __name__ == "__main__":
    main()
