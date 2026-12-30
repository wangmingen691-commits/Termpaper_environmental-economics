# 4 号 罗维笑｜数据与清洗 · 让所有人使用同一份数据

先下载下方资料。复制 [本岗位 Prompt](prompt.txt) 给 LLM，附上任务所需文件及你实际拿到的组内交付。

[RUN.md](../../RUN.md) · [pilot.py](../../pilot.py) · [markets.csv](../../markets.csv) · [sources](../../sources/) · [source_manifest.csv](../../pilot_output/source_manifest.csv) · [extracted_prices.csv](../../pilot_output/extracted_prices.csv)

**输入**　pilot.py、sources/ 下九份 PDF 及 ontario_weekly.csv、pilot_output/source_manifest.csv。主表是 gas_weekly_2015.pdf，辅助表为 premium_weekly_2015、diesel_weekly_2015、pme_weekly_2015。2016 周表与日度资料分开保存。

**做法**　① 在个人副本运行 python pilot.py，记下 Python、pdftotext、numpy、scipy 版本，核对清单哈希。② 从 extracted_prices.csv 读取 source、region、date、cents_per_litre，检查 source×region×date 是否唯一。③ 按市场与周标签把四类周度序列转成列，普通汽油主样本单独保留，记录合并前后行数和缺失。④ 细读监管表头，记录调查日期和复活节安排。⑤ 把第 2 人提供的税额按地区和有效期连接，未知税额留空并给原因。

**交付**　04_panel_v1.csv、04_字典与缺失.xlsx、清洗脚本、运行说明。字典至少列 region、week_label、gas_cpl、premium_cpl、diesel_cpl、pme_cpl、window、tax_change_cpl 和税额证据状态，写清 tax_change_cpl 的正负及含税口径。

## 中文初稿与交稿时间

开工后 **24 小时内**先把初版表格与口径说明发给相关组员。开工后 **48 小时内**交本岗位的证据材料，**72 小时内**交 `04_数据与样本.docx`（建议 400–600 字）。写清价格来源、调查日期、地区合并、缺失处理和样本筛选。附样本构造表，列出各步保留和剔除的观测数。

请将 Word 稿和证据一起交给组长。核对每处引用和计算，标明页码、表号、文件、数据版本与单位。未确认之处用【待核实】写明缺口。

**组长验收**　要求现场对应原 PDF 的两格价格。先查加蒂诺近组 2 月 23 日及 4 月 6 日。核对六个核心地区的普通汽油、柴油和 PME 是否共同覆盖 52 周。七个市场主窗普通汽油应逐格核对 7×8 个观察。重复键、缺失、日期差异都要有处理记录。

## 可复制的 Prompt

> 我负责魁北克 2015 汽油减税论文的数据。请检查我上传的 pilot.py、source_manifest.csv、markets.csv 和 extracted_prices.csv。用 Python 写可复跑脚本，按 source、region、date 检查重复、缺失、单位和周标签，精确匹配七个市场。以普通汽油为主，按地区和周连接高级汽油、柴油和 PME，保留未匹配原因，日度资料另存。请按 2 月 23 日及 3 月 2、9、16 日为前期，4 月 6、13、20、27 日为后期，标出 3 月 23、30 日过渡周。输出面板、字段字典、合并前后行数、原始 PDF 抽查位置和复跑命令。税额未知填缺失。若环境无法运行代码，明确写出尚未执行的步骤和本机运行方法。
>
> 请另写一份可合入中文论文的《数据与样本》初稿，建议 400–600 字。写清价格来源、调查日期、地区合并、缺失处理和样本筛选。附样本构造表，列出各步保留和剔除的观测数。政策或文献写明原文页码或表号，数值注明文件、表名、单位和版本。缺证据处标【待核实】并列明所缺材料。

[打开纯文本 Prompt](prompt.txt)
