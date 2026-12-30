# 原始价格抽取与核验

下载仓库 ZIP 并解压，在个人副本根目录运行以下命令。先安装 Python 3.10 或以上和 pdftotext。7 号只使用[独立包](team/07/independent.zip?raw=true)。

~~~sh
python -m pip install -r requirements.txt
pdftotext -v
python pilot.py
~~~

pilot.py 读取九份 PDF，只更新抽取表和来源清单。安省 CSV 供外溢分析单独使用。

## 文件对应

- [九份 PDF 的来源及 SHA-256](pilot_output/source_manifest.csv) 覆盖 2015 年普通汽油、高级汽油、柴油、PME 周表，2016 年普通汽油、柴油周表，2014 和 2015 年普通汽油日表与 2015 年 IQCA 日表。
- [安省周价](sources/ontario_weekly.csv) 来源为 [Ontario Fuels Price Survey](https://data.ontario.ca/dataset/fuels-price-survey-information)。脚本取 2015–2016 年 Ottawa 的 Regular Unleaded Gasoline。日期相同的标签匹配到 46 周。
- [抽取价格表](pilot_output/extracted_prices.csv) 按 source、region、date 区分观察，cents_per_litre 为加分/升。用 [markets.csv](markets.csv) 的 region 匹配。NEAR 为近组，OUTER 为外组，余下五区为候选对照。每个市场 2015 年普通汽油各 52 周。
核对 PDF 的 SHA-256、地区名称、周标签和记录数。第 4 人将面板与缺失记录交给 5、6 号。

## 独立交卷

5 号使用约定的市场与窗口独立编写估计脚本，7 号从原表手录。两人各自将首版私交组长，收齐后再交换工作簿和主表。
