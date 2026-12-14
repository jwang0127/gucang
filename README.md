# 月结

谷仓业务包含费用合并和库存核对；平台业务包含 Amazon 和 TikTok 月结。原始账单、订单和库存文件由使用者在本机选择。

- **费用合并**　可分次添加账单 Excel、发票 PDF，也可选择整月目录。多个账期的发票可在复核表指定对应账单，核实后下载 Excel。可导入库存月结的 data.json 或个人保存的已核资料 JSON。海外 A1 按实际商品 A2 归类。
- **总库存表与看板**　选择月份和五类原始导出，可补充上月末快照。生成 Excel 透视表、逐单报告及可供费用匹配的 data.json。

[打开月结工作台](https://jwang0127.github.io/gucang/)。也可以下载项目后，在 Edge 或 Chrome 中打开 `index.html` 离线使用。首次计算按需加载随站点分发的 Pyodide 0.27.7。业务数据在浏览器的工作线程内处理。

修改 Python 计算代码后，使用包含 openpyxl 3.1.5、et_xmlfile 2.0.0 和 pypdf 6.21.4 的 Python 环境运行 `python build.py`，更新浏览器计算包。页面样式和交互在 `app/browser/` 下维护。

## 页面构建

首页、谷仓月结和平台月结分别使用 `index.template.html`、`warehouse.template.html` 和 `platform/index.template.html`。旧的 `#fee` 和 `#stock` 链接会自动跳转到谷仓页。修改界面脚本或样式后运行 `python build_pages.py`，生成包含样式、脚本和内容安全策略哈希的三个页面。不要直接编辑生成页。修改平台计算逻辑请运行 `python platform/build.py`，修改谷仓计算逻辑请运行 `python build.py`，两者都会重新生成界面。在线平台页使用 `platform/platform.bin`，离线使用 `platform/app-data.js`。平台计算包按内容哈希缓存，旧的 `platform/startup.js` 仅供浏览器缓存中的历史页面使用。

## 平台月结

库存页的「飞书凭证核对」可导入样机申请统计、全平台退货管理两个视图的 Excel 或 UTF-8 CSV。逐单对照按完整订单号、参考号和运单查找登记，显示两张表各自的来源行。多行匹配保留全部候选。实收、上架和数量差仍由仓库凭证计算。自动核对通过本机已登录的飞书账号查证。

[Amazon 美国站](https://jwang0127.github.io/gucang/platform/index.html#amazon) 使用交易 CSV 和同月汇总 PDF，可添加销售订单、售后或历史交易。扫描版 PDF 未能识别的金额会列入处理说明，供人工核对。销售订单用于核对 Vine、退款、补发和组合拆件。

Amazon 加拿大站（`#amazon-ca`）使用 CAD 英文账单，墨西哥站（`#amazon-mx`）使用 MXN 西班牙文账单。直接打开本地 `platform/index.html` 即可切换站点。结算日期按 CSV 入账日期，销售订单按 sales-channel 筛选后沿用美国版太平洋时间归月。各站分别下载月结和维护表。美区折前价只计算组合权重，不换汇。本站无对应费用科目时沿用美国站规则。修改平台引擎后运行 `python platform/build.py`。

[TikTok 美国站](https://jwang0127.github.io/gucang/platform/index.html#tiktok) 使用 income 工作簿，可添加全部订单、退货退款及实收流水。没有实收流水时只核对平台付款。

两种模式均可导入本机保存的商品映射与已核实规则 JSON。新增的平台计算源码在 `platform/engine/`，修改平台计算源码、页面交互 client.js 或 Amazon Excel 布局后，运行 `python platform/build.py` 更新平台入口和计算包。

## 按业务单据拆分费用

在费用合并页选择原始账单与发票，添加订单、退货、入库以及仓租 SKU 明细。可同时选当期与历史导出。生成后，网页与 Excel 首页按原币列出账单大项、费项、入库 SKU、正逆向平台和 SKU、拦截渠道、仓租 SKU。各项以账单金额为准，缺明细的金额保留待补，底表保留业务单号、依据与原表行。

发布验收使用本地私有样本配置执行 `node release-check.cjs 配置.json`。配置的 evidence 是业务单据路径数组。使用 `--pivot-only --live=https://jwang0127.github.io/gucang` 可单独检查发布站上的发票识别、归属与费用工作簿下载。
