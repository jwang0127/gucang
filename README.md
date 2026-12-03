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
