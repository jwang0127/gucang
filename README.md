# 月结

谷仓业务包含费用合并和库存核对；平台业务包含 Amazon 和 TikTok 月结。原始账单、订单和库存文件由使用者在本机选择。

- **费用合并**　可分次添加账单 Excel、发票 PDF，也可选择整月目录。多个账期的发票可在复核表指定对应账单，核实后下载 Excel。可导入库存月结的 data.json 或个人保存的已核资料 JSON。海外 A1 按实际商品 A2 归类。
- **总库存表与看板**　选择月份和五类原始导出，可补充上月末快照。生成 Excel 透视表、逐单报告及可供费用匹配的 data.json。

[打开月结工作台](https://jwang0127.github.io/gucang/)。也可以下载项目后，在 Edge 或 Chrome 中打开 `index.html` 离线使用。首次计算按需加载随站点分发的 Pyodide 0.27.7。业务数据在浏览器的工作线程内处理。

修改 Python 计算代码后，使用包含 openpyxl 3.1.5、et_xmlfile 2.0.0 和 pypdf 6.21.4 的 Python 环境运行 `python build.py`，更新浏览器计算包。页面样式和交互在 `app/browser/` 下维护。

## 平台月结

[Amazon 美国站](https://jwang0127.github.io/gucang/platform/index.html#amazon) 使用交易 CSV 和同月汇总 PDF，可添加销售订单、售后或历史交易。扫描版 PDF 未能识别的金额会列入处理说明，供人工核对。销售订单用于核对 Vine、退款、补发和组合拆件。

[TikTok 美国站](https://jwang0127.github.io/gucang/platform/index.html#tiktok) 使用 income 工作簿，可添加全部订单、退货退款及实收流水。没有实收流水时只核对平台付款。

两种模式均可导入本机保存的商品映射与已核实规则 JSON。新增的平台计算源码在 `platform/engine/`，更新后运行 `python platform/build.py` 重建平台计算包。

## 费用与 SKU

在「费用与 SKU」导入已生成的费用合并工作簿，可追加谷仓订单列表、退货明细或库存核对的 data.json。费用行保存账单号、单号、原表行及原币金额。多 SKU 整票可按凭证拆分或确认按件数拆分。未分摊余额保留在待分摊。网页和 Excel 的第一页「summary 汇总」并列各 SKU 的正向物流费（Order Fees）、逆向物流费（Return Fees），原币分列。多品物流明细默认按件数分摊，关闭后未确认的整票金额回到待分摊。人工补录优先。

发布前使用本地 Edge、Playwright 和私有样本配置执行 `node release-check.cjs 你的验收配置.json`。配置提供 stock 的月度文件路径（含 orders_extra）、feeFiles、prior、orderFiles、amazon 的 CSV/PDF、tiktok 的收入文件，以及 expected 的 shipment、fee、usd、amazon、tiktok、tkMonth。result 和 platformRules 可选。验收核对原币合计、快照提示、跨月出库覆盖和分摊保存。业务文件仅在本机使用。
