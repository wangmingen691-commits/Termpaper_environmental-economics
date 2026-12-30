# 魁北克边境汽油减税可行性核验

核验日期为 2026 年 12 月 5 日。研究对象是魁北克 2015 年 4 月 1 日自身的分地区汽油税减让增额，主要结果为当地普通汽油含税挂牌价的短期反应。政策属于汽油从量税，涉及环境经济学的价格激励与税负归宿。它与此前加拿大 2025 年联邦燃油碳费取消课题对应不同的事件和价格比较。

## 决策

本轮用公开原始资料研究边境汽油税变动和挂牌价。先完成数据核查和独立计算，再评估能否识别政策效应。

| 门槛 | 判断 | 依据 |
| --- | --- | --- |
| 环境经济学问题 | 通过 | 单位汽油税怎样改变消费者面对的价格，这是价格激励进入消费决策的第一环 |
| 证据可用 | 通过 | 9 个官方 PDF 的原始快照、抽取记录和可复跑脚本，核心汽油、柴油、成本系列共同 52 周 |
| 识别与主张 | 待检验 | 对照市场的政策暴露、共同趋势与跨区域竞争由组员独立检查。 |
| 课程交付 | 通过 | 可按一个主问题交付，配税档图、价格动态和敏感度结果，并说明精度 |
| 文献定位 | 通过 | 找到近邻财政评估和国际计量论文，本轮公开检索未定位到用 2015 年同一改革和相同分区设计估计动态传导的论文 |
| 投稿 | 需补关键证据 | 站点面板、历史税档精确匹配、跨市场外部验证与适配的推断 |

## 制度、日期和数据口径

- 2015-03-26 公布预算，2015-04-01 生效。安省和新不伦瑞克边境四档的增量为 4、3、2、1 加分/升，按常用可通行道路的最短距离计。指定区也从 1 调到 2 加分/升，不能直接将省界周边命名为零暴露。部分库存已预收税可以追补差额。魁省预计新增措施财政成本约 1,000 万加元/年，是预算测算。 [预算正文及档位](https://www.budget.finances.gouv.qc.ca/budget/2015-2016/en/documents/budgetplan.pdf#page=333) · [预算补充说明 A.129–A.131](https://www.budget.finances.gouv.qc.ca/budget/2015-2016/fr/documents/renseignementsadd.pdf#page=134) · [公路距离口径](https://www.legisquebec.gouv.qc.ca/en/pdf/cr/T-1%2C%20R.%201.pdf#page=5) · [Revenu Québec 历史适用税表](https://www.revenuquebec.ca/documents/en/formulaires/ca/ca-1-v%282017-06%29.pdf#page=2)
- 核对当期调查站点适用税额和实际站点权重。监管指标含政策税项，估算非税成本时先区分税项。 [监管周报第 2、4 页](https://collections.banq.qc.ca/ark%3A/52327/bs2480508#page=2) · [日度 IQCA](https://www.regie-energie.qc.ca/storage/app/media/consommateurs/informations-pratiques/prix-petrole/Tableaux/municipalite-ou-mrc/ordinaire/iqca/ordinaire_iqca_villes2015.pdf)
- 判断同期冲击时发现：新不伦瑞克于 3 月 31 日午夜同时将汽油税提高 1.9、柴油税提高 2.3 加分/升。因此魁省靠新不伦瑞克市场容易同时面对邻省价格冲击。美国边界和 Témiscamingue 仍可做外部压力测试，不与主样本无条件合并。魁省燃油供应商 2015 年 1 月加入碳交易制度，季初国际油价也很波动。省内时间效应用于吸收共同冲击，供应差异仍需另检。 [新不伦瑞克财政部年报](https://legnb.ca/content/house_business/58/3/tabled_documents/11/FINannualreport2015-16.pdf#page=26) · [魁省批发碳价研究](https://www.sciencedirect.com/science/article/pii/S0301421519303301) · [EIA 原油日价](https://www.eia.gov/dnav/pet/hist/RWTCD.htm)
- 目前可证价格是样本挂牌价。成交折扣、边境流量、加油数量、门店真实采购成本和排放量另有数据需求。跨省购物和零售竞争是有理论依据的机制。该论文可以讨论低燃油价格对用油激励的方向，销量和排放幅度须依赖额外证据。

## 数据与检验计划

[原始资料](sources/) · [来源与校验值](pilot_output/source_manifest.csv) · [挂牌价抽取表](pilot_output/extracted_prices.csv) · [提取方式](RUN.md)。

先核对日期定义和市场名称。比较市场逐一审查政策暴露、供应来源和竞争外溢。历史假事件使用与研究相同的窗口，并说明可比性。
第一阶段统一日期见 [PHASE1.md](PHASE1.md)。这些窗口在选题时已查看，正式研究须保留更换口径的理由及未用于选模型的验证样本。 [安省周价](https://data.ontario.ca/dataset/fuels-price-survey-information)

## 查重和与 SSCI 实证论文的距离

检索采用法语和英语组合，覆盖政策名、2015 年生效时间、Gatineau/Hull、Outaouais、燃油税传导、跨境价格、站点数据、财政审查和监管评估。具体组合包括 `Québec réduction taxe essence régions frontalières 2015 effets prix`、`Québec 2015 border gasoline tax cut pass-through Gatineau` 及 `bonification taxe frontalière 2015 transmission prix détaillant`。检查了开放网页、期刊文章、作者公开工作稿、政府文件和同期报道。结论以这次可访问文献为范围，无法证明不存在未收录或未公开的相同研究。

| 文献 | 重合与差异 | 对方案的约束 |
| --- | --- | --- |
| Robert-Angers 与 Godbout（2025），CFFP | 最接近。讨论同一边境减税和 2015 扩张，图 2 对照 Gatineau–Ottawa 从 2017 到 2024 的油价，并给出财政政策选项 | 不把政策背景、一般边境价差或财政权衡当作新增发现。拟增量是 2015 改革周的动态计量和实际不同剂量的比较 |
| Harju 等（2022），JEEM | 用站点级数据研究芬兰柴油碳税归宿和地区、消费者差异。跨油品比较已有直接先例 | 使用柴油检查时先明示其适用条件。地区聚合无法给出站点选择、家庭收入异质性 |
| Dovern 等（2023），Energy Economics；近期德国研究（2026），Regional Science and Urban Economics | 站点级油价和邻国对照，估计减税动态、竞争、异质性；德国样本有暂时减税终止节点 | 有效变异、可辩护的比较组和复现材料比模型复杂度重要。当前这里只有一次改革，周数据会混合其后的日内调价 |
| 跨境油税西葡研究（2019，Journal of Public Economics）与碳泄漏研究（2024，Environmental and Resource Economics） | 一个研究邻国零售价，另一个用地区销量研究购买转移和排放 | 本题主检验本地减税的价格归宿。有地区销量和出行证据才能提交购买转移或排放结论 |
| Erutku（2019），Energy Policy | 安省和魁省批发层面的碳价传导 | 可作为同地区上游背景。主结果仍是 2015 年 4 月本地汽油从量税变化的含税零售端反应 |

出处：[CFFP 原文](https://cffp.recherche.usherbrooke.ca/wp-content/uploads/2025/01/r2025-05_examen_reduction_taxe_carburant_vf.pdf#page=9) · [芬兰站点级研究](https://doi.org/10.1016/j.jeem.2021.102607) · [德国 2023](https://www.sciencedirect.com/science/article/abs/pii/S0140988323004462) · [德国 2026](https://www.sciencedirect.com/science/article/pii/S0166046225001000) · [西葡零售价](https://www.sciencedirect.com/science/article/pii/S0047272719300921) · [西葡销量与泄漏](https://link.springer.com/article/10.1007/s10640-024-00914-6) · [安魁批发研究](https://www.sciencedirect.com/science/article/pii/S0301421519303301)

SSCI 是索引归属，稿件质量用已发表近邻设计作比较。Springer 的 Environmental and Resource Economics 刊页列有 SSCI，Clarivate 的 JEEM ISSN 查询本次只返回动态入口，故 JEEM 在这里用来比较文章设计。期刊级的差距是：分区价格无法精确识别站点税档及竞品距离，独立市场不多，反事实有可观波动，当前可回答范围限于短期价格。优先补 2015 年站点挂牌价与历史地址，其次按法定道路范围匹配税档，并在第二个能独立验证的安省方向走廊上复测。邻站反应和税变联动需要同市场分组推断；历史和空间安慰剂提供诊断。仅当数据支持时扩至销量或福利。 [Springer 期刊索引](https://link.springer.com/journal/10640) · [Clarivate 查询入口](https://mjl.clarivate.com/home?hide_exact_match_fl=true&issn=0095-0696) · [少处理组推断](https://doi.org/10.1162/rest_a_00759) · [合成对照证据要求](https://www.aeaweb.org/articles?id=10.1257/jel.20191450)

## PPT 和授课老师关联

- Lecture 2 PDF 第 21–24 页，特别是第 23 页 Figure 2-9。用供需税楔解释零售端价格和生产者净价如何分离，随后把税楔缩小对应现实减税。第 46 页（页脚 37/42）定义外部性，说明汽油价格为何与交通环境政策相关。
- Lecture 4 PDF 第 29 页（页脚 27/69）说明价格工具与排放标准的差别。第 56–62 页（页脚从 46/69 起）解释固定成本和边际成本的区别及供给反应。用于解释为何不同成本变化在短期会对应不同的价格反应。
- 钱铁峰老师公开资料列有能源效率及政策下的厂商决策研究。可围绕跨边界竞争是否改变企业的传导问老师，具体论文仍是零售燃油定价。核查范围为已收到的上半学期 Lecture 1–4。 [钱铁峰老师主页](https://site.cufe.edu.cn/en/info/1022/1074.htm)
