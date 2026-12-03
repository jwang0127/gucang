# 谷仓月结

在浏览器里合并月度费用、复核发票并生成库存看板。原始账单、订单和库存文件由使用者在本机选择。

- **费用合并**　选择整月目录，复核各期发票后下载 Excel。可导入库存月结的 data.json 或个人保存的已核资料 JSON。海外 A1 按实际商品 A2 归类。
- **总库存表与看板**　选择月份和五类原始导出，可补充上月末快照。生成 Excel 透视表、逐单报告及可供费用匹配的 data.json。

网站入口为 `index.html`，可部署到 GitHub Pages。首次计算从 jsDelivr 加载固定版本的 Pyodide 0.27.7。业务数据在浏览器的工作线程内处理。

修改 Python 计算代码后，使用包含 openpyxl 3.1.5、et_xmlfile 2.0.0 和 pypdf 6.21.4 的 Python 环境运行 `python build.py`，更新浏览器计算包。页面样式和交互在 `app/browser/` 下维护。
