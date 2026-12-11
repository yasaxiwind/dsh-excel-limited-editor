# XLSX 受限编辑器 — 细节

## 定位

只改值，不改表。编辑器只修改工作表中**已经存在的文本/数字单元格**，其余部件原样保留。它不是 Excel 替代品，适合修改别人发来的报表、清洗几个脏值，然后交给 `dsh-data-console` 分析。

## 读

- 解析 `xl/workbook.xml`、`xl/_rels/workbook.xml.rels`、各 `xl/worksheets/sheetN.xml`、`xl/sharedStrings.xml`、`xl/styles.xml`；
- 返回工作表、单元格值、基础样式（加粗、斜体、颜色、填充、对齐、数字格式）、合并区域、列宽、隐藏行列；
- 单元格类型：共享字符串、内联字符串、数字、布尔、错误、日期（按样式识别）；
- 只读原因：`formula`、`shared-formula`、`rich-text`、`date-cell`、`unsupported-type`、`merged-cell`、`sheet-protected`、`empty-cell`；
- 网格最多显示 400 行 × 50 列（16,000 个单元格），超出部分截断并标记。

## 两种模式

- **受限（默认）**：只允许文本/数字；公式、日期、布尔、错误、富文本只读；保存请求带 `mode: "restricted"`。
- **无限制**：可编辑普通公式（`=B3*C3*2`）、日期（ISO）、布尔（TRUE/FALSE/1/0）、Excel 错误值和富文本（压平成纯文本）；保存请求带 `mode: "unrestricted"`。仍不能增删行列/工作表、改样式、改合并区域；共享/数组公式、保护工作表仍只读。
- 编辑公式时移除旧缓存值，并在 `xl/workbook.xml` 的 `calcPr` 上设置 `fullCalcOnLoad="1"`，让 Excel 下次打开时重算；数据台仍读取缓存值，因此保留重算提示。
- 显示层有一个只读公式求值器：有缓存值时显示缓存值；没有缓存值时计算常见算术、同表/跨表引用、SUM/AVERAGE/MIN/MAX/ROUND/IF/COUNTA/DATE；不支持函数回退显示公式文本。选中公式单元格时，公式栏显示公式原文（`editText`），网格显示计算值。

## 选区发送

- 第一版只支持一个连续矩形区域（拖拽、Shift 点选、行/列头选择）；Ctrl 多段留到后续。
- 发送面板可选“首行作为列名”，发送当前网格显示值（含未保存修改和公式计算值），不会修改原文件。
- 调数据台 `POST /api/data-console/selection`，把快照注册为数据集；数据台的 `multiSelectionMode` 设置决定独立数据集或纵向追加工作集。
- 追加要求列名/顺序完全一致，否则 409 `SCHEMA_MISMATCH`，不做静默合并。

## 写

- 只重写发生修改的 worksheet XML；zip 中其他条目逐字节复制；
- 文本写成 `t="inlineStr"`，**不修改 `xl/sharedStrings.xml`**，因此不会影响引用同一共享字符串的其他单元格；
- 数字写回 `<v>`，保留原 `s`（样式索引）；
- 清空文本时移除 `<v>/<is>/<f>`，保留样式；
- 拒绝：公式、富文本、日期、布尔/错误、合并区域非左上角、空单元格、保护工作表、越界单元格、未知工作表；
- 工作表保护（`sheetProtection sheet="1"`）时整张表只读，保存被拒绝；
- 保存前检查内容哈希；写入同目录临时文件并 `os.replace`，失败时区分 `file-locked` / `write-denied`；
- 另存为：把当前修改写到用户选择的 `.xlsx` 副本，原文件不变；Windows 原生对话框不可用时回退到路径输入；
- 工作簿含公式时显示重算提示：数据台读取的是缓存值。

## 与 dsh-data-console 联动

1. 保存成功后，编辑器调用数据台已存在的 `POST /api/data-console/open`（path、baseDir、sheet、sessionId）；
2. 拿到 `dataset.id` 后派发 `window` 事件 `dsh-data-console:open`，detail 为 `{ sessionId, datasetId, path }`；
3. 数据台客户端监听该事件，打开面板、刷新数据集列表并选中刚打开的数据集；
4. 数据台不存在时，编辑器提示安装，而不是静默失败；
5. 工作簿含公式时提示：数据台读取的是上次保存的公式缓存值，公式依赖本次修改时请先在 Excel 中重算。

## 边界

- `.xlsx` only；`.xls`、`.xlsm`、加密文件拒绝；
- 不支持增删行列/工作表、改样式、改公式、改图表/透视表/条件格式；
- 保存只写当前工作簿，另存为只写用户指定的副本；不创建、移动或删除其他文件。
