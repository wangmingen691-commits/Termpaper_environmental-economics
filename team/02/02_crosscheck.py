#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
2 号（张嘉）政策税额核验 · IQCA 交叉验证可运行脚本
用途：从仓库抽取表复算 2015-04-01 生效前后各市场相对 Rouyn-Noranda 的
      IQCA 日均跳变，并与法定含税减税全额传导基准对照。

运行（在仓库根目录）：
    python team/02/02_crosscheck.py
依赖：仅标准库。数据输入：pilot_output/extracted_prices.csv
来源：sources/iqca_daily_2015.pdf（Régie de l'énergie, IQCA 日表，¢/L）
"""
import csv, os

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, '..', '..'))
DATA = os.path.join(ROOT, 'pilot_output', 'extracted_prices.csv')

# markets.csv 的七个市场（code -> 完整原名）
MARKETS = [
    ('NEAR',     "Gatineau (00-15 km de l'Ontario)"),
    ('OUTER',    "Gatineau (15-20 km de l'Ontario) & MRC Papineau"),
    ('COLLINES', "MRC Collines-de-l'Outaouais & sud de Vallée-de-la-Gatineau/Pontiac"),
    ('NORTH',    "MRC La Vallée-de-la-Gatineau/Pontiac (nord)"),
    ('JOLIETTE', "MRC Joliette"),
    ('ROUYN',    "Rouyn-Noranda"),
    ('MONTREAL', "Agglomération de Montréal (centre-est de l'île)"),
]

# 交叉验证窗口（IQCA 日表实际交易日，生效日 2015-04-01）
PRE  = ['2015-03-30', '2015-03-31']
POST = ['2015-04-01', '2015-04-02']

# 销售税：联邦 GST 5%，魁省 QST 9.975%
GST, QST = 0.05, 0.09975
MULT_ADD = 1 + GST + QST            # 简化相加口径：1.149750（组长验收口径）
MULT_COMP = (1 + GST) * (1 + QST)   # 复合口径（QST 税基含 GST）：1.1547375

# 由 IQCA 交叉验证反推的样本平均有效减额（未计销售税，¢/L）。
# 改革当周调查站点权重未取得，故用差分反推暂代，标【待核实】。
EFF_PRETIME = {'NEAR': 3.00, 'OUTER': 1.00, 'COLLINES': 0.00,
               'NORTH': 0.00, 'JOLIETTE': 0.00, 'ROUYN': 0.00, 'MONTREAL': 0.00}


def mean(xs):
    return sum(xs) / len(xs)


def load_iqca():
    out = {name: {} for _, name in MARKETS}
    with open(DATA, encoding='utf-8-sig', newline='') as f:
        for r in csv.DictReader(f):
            if r['source'] == 'iqca_daily_2015' and r['region'] in out:
                out[r['region']][r['date']] = float(r['cents_per_litre'])
    return out


def main():
    d = load_iqca()
    pre = {c: mean([d[n][x] for x in PRE if x in d[n]]) for c, n in MARKETS}
    post = {c: mean([d[n][x] for x in POST if x in d[n]]) for c, n in MARKETS}
    delta = {c: post[c] - pre[c] for c, _ in MARKETS}
    d_raw = {c: delta[c] - delta['ROUYN'] for c, _ in MARKETS}

    print('IQCA 交叉验证（¢/L）｜pre=03-30/31 均值，post=04-01/02 均值，基准=Rouyn-Noranda')
    print('GST=5%%, QST=9.975%%, 相加乘数=%.6f, 复合乘数=%.6f' % (MULT_ADD, MULT_COMP))
    print('%-9s %8s %8s %8s %12s %12s %12s' %
          ('code', 'pre', 'post', 'd_raw', 'd_rel_Rouyn', '有效减额(税前)', '含税基准'))
    for c, _ in MARKETS:
        eff = EFF_PRETIME[c]
        bench = -eff * MULT_ADD
        print('%-9s %8.2f %8.2f %+8.2f %+12.2f %12.2f %12.2f' %
              (c, pre[c], post[c], delta[c], d_raw[c], eff, bench))

    near = d_raw['NEAR']
    outer = d_raw['OUTER']
    print('\n近组 − 外组含税跳变差 = %.3f ¢/L' % (near - outer))
    print('法定口径 (3 − 1) ¢/L 税前：相加 %.3f ¢/L，复合 %.3f ¢/L' %
          (2 * MULT_ADD, 2 * MULT_COMP))
    print('近组反推税前有效减额 = %.3f ¢/L（相加口径）' % (abs(near) / MULT_ADD))
    print('外组反推税前有效减额 = %.3f ¢/L（相加口径）' % (abs(outer) / MULT_ADD))


if __name__ == '__main__':
    main()
