# 实际文档回归

从 test_echo_code 根目录递归收集实际文件，2026-11-28 共验证 96 份。DOCX 65 份，XLSX 3 份，PPTX 2 份，PDF 26 份。

每份文件都在独立临时目录的副本上打开、生成原生预览、编辑、撤销、重做、保存并重新打开。PDF 另外渲染首面并验证 PNG。OOXML 核对原有包部件与写回的 XML，PDF 核对原文件字节前缀。四种格式分别经过运行端重启和未保存内容恢复，所有原始文件保持原样。

复验通过的情况

- `test1/files/sample2.xlsx` 含同名样式。样式按 `xfId` 保留，工作表重新进入正常解析和编辑流程。
- `test1/pdf/RecordedFuture2025中美人工智能AI差距评估报告英文版44页_翻译版.pdf` 的增量写回替换了原压缩对象。解析按最新有效交叉引用展开对象流，保存后重新打开通过。
- 两份外部往返 DOCX 的 ZIP 含目录占位。回归核对实际部件、关系和内容，写回检查通过。

在项目目录运行 `npm run build` 和 `node scripts/check-documents.mjs` 可重做验证。逐文件结果写入 `dist/test-results/documents.json`，失败时记录步骤和原因。

## 2026-12-01 清单验收

逐项断言使用 `test1/__echoink_document_fixtures__`、既有 DOCX 兼容样本和 `test1/files` 样本。测试在副本上写入，保留原始文件。带清单编号的通过记录可直接对应 `design` 里的条目。

```sh
npm run build
mkdir -p dist/test-results
node --test-reporter=tap scripts/check-document-checklists.mjs ../../test_echo_code/test1 dist/test-results/checklist-saved > dist/test-results/checklist-native.tap
node scripts/check-documents.mjs ../../test_echo_code/test1 dist/test-results/test1-documents.json
MOKREW_DOCUMENT_CHECKLIST=1 MOKREW_CHECKLIST_SAVED=dist/test-results/checklist-saved node scripts/check-desktop.mjs 'release/mokrew.app'
```

桌面验证覆盖 DOCX 跨页表格、分节页码、脚注链接和 Dock 缩放后的阅读位置，XLSX 命名区域及跨表查找，PPTX 版式及母版继承和内嵌图表数据编辑，以及 PDF 书签、命名目标、页标签、缩略图、附件侧栏和离屏页面搜索。保存的副本通过 LibreOffice Writer、Calc、Impress，以及 openpyxl 和 pypdf 的独立重开检查。

本轮增加了 DOCX 标题、书签范围和脚注、尾注写回，XLSX 依赖重算及 ECMA-376 第 1 部分 §18.17.7 公式算例，PPTX 对象跳转、替代文字和放映顺序，以及 PDF 可选内容组、注释标记和打印预览。PDF 样本从 test1 的巡检报告副本扩充，加入指定颜色的屏幕及打印注释。桌面测试读取预览像素，核对两种输出各自的实际渲染结果。

### 分节设置、日期公式、放映和 PDF 页面组织

四种格式分别增加了 `09` 号样本。原生验收核对写回、撤销、重做和独立重开。桌面测试用文件副本操作装订线和光标书签，重算带节假日引用的 1904 工作簿，编辑放映范围和自定义顺序，并重排、复制、删除及旋转 PDF 页面。重排后的 PDF 按原页对象核对页标签、目录书签和跨页链接。

PDF 删除回归覆盖无外部引用的页。清单 `PDF-E111` 仍需完成带入站书签、链接和表单引用的页面删除。

ECMA-376 第 1 部分的部分日期算例与日历规则冲突。2006 年 1 月的周一至周五共有 22 天，按 ISO 8601 计算 1 月 1 日属于上一年的第 52 周。`NETWORKDAYS`、`NETWORKDAYS.INTL`、`WEEKNUM` 和 `WORKDAY.INTL` 的冲突样例保留待核对，功能回归按实际日历和 Excel 文档核验。 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) · [Excel 的 NETWORKDAYS.INTL](https://support.microsoft.com/en-us/excel/functions/networkdays-intl-function)

### 正文分栏、公式引用、幻灯片参考线与 PDF 对页

`test1/__echoink_document_fixtures__` 新增四份 `10` 号样本。DOCX 核对连续分节的同页分栏、奇偶分节的补页及页眉页脚，写回分页符、分栏符和分节编辑后用 LibreOffice 复验。XLSX 核对引用语法、工作表间追踪以及公式缓存，openpyxl 读取保存后的结果与样本 C 列逐一比对。外部工作簿链接与已有缓存一同保留。 [Word 分节](https://support.microsoft.com/en-us/word/insert-a-section-break) · [Microsoft 公式语法](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3d025add-118d-4413-9856-ab65712ec1b0)

PPTX 验证普通视图与浏览视图各自的比例和原点，以及保存后两条参考线的原生坐标。PDF 检查间接的 `ViewerPreferences`、从右向左的对页和独立封面，pypdf 重开后核对新布局、阅读方向、全部页面和目录。 [PresentationML 参考线](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/20fd0c14-3ea5-4e45-8a72-bf495a8fcb48) · [ISO 32000-2](https://pdfa.org/resource/iso-32000-2/)

### 光标分节、公式栏取址、幻灯片缩放、PDF 放映

四种格式各有一份 `11` 号样本。Word 校验同一加粗运行被光标切开后两侧格式、跨段书签、链接和原有分页符，另核对在首段开头、已有分节段和文末插入。XLSX 用鼠标跨页签取址，逐次检查 F4 的四种引用形式，并用 openpyxl 重开核对公式和结果缓存。 [Word 分节](https://support.microsoft.com/en-us/word/insert-a-section-break) · [Excel 引用切换](https://support.microsoft.com/en-us/excel/switch-between-relative-absolute-and-mixed-references)

PPTX 用 9 × 12 英寸的纸面核对适宽、适页及原始尺寸，同时测量缩放前后画布中心落在纸面上的位置。PDF 用第 2 页的间接 `/Dur` 和第 3 页的 `/Trans` 测试全屏播放，另用 pypdf 核验 `/OpenAction` 比例、`/PresSteps` 双向引用及增量写回。 [PDF 演示规范与勘误](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html#1244-presentations)

### 脚注续页、全文查找与整列计算

四种格式各增加一份 `12` 号样本。DOCX 的长脚注从一个超长段落开始，依次包含 108 个编号。检查续页的分隔线、固定纸张尺寸、脚注与正文和页眉页脚的边界，以及原稿和续页合并后的编号顺序。用 LibreOffice Writer 独立输出并检索全部编号及末段。PPTX 第 16、18 页的画布延迟创建。查找命中从原生对象树返回，点击后核对跨文字运行的选区、组合形状和隐藏页表格单元格的焦点。PDF 以全屏画布的颜色验证同页步骤、正反向切换、节点停留时间和 `PreserveRB`，用 pypdf 核对原稿动作定义。 [PowerPoint 查找文字](https://support.microsoft.com/en-us/powerpoint/find-and-replace-text) · [PDF 子页导航规范与勘误](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html#12442-sub-page-navigation)

XLSX 检查单范围条件公式从指定结果区域的左上角延伸、稀疏整列和数组尺寸、通配符转义，以及更改延伸区域的值后自动更新公式缓存。用 openpyxl 重开保存后的原生结果。标准例中 `COUNTIF(A1:D1,">5")` 的输入实际命中 3 个单元格，印刷结果为 30。另有 `AVERAGEIFS` 和 `SUMIFS` 使用不同尺寸区域的算例，按 Excel 的尺寸规则和 LibreOffice 实算返回 `#VALUE!`。这三条验证项的差异保留在样本中供复核。 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) · [Excel AVERAGEIFS](https://support.microsoft.com/en-us/excel/functions/averageifs-function) · [Excel SUMIF 与 SUMIFS 的尺寸规则](https://support.microsoft.com/en-gb/excel/how-to-correct-a-value-error-in-the-sumif-sumifs-function)

### 对页阅读、原位替换与 PDF 动作

`test1` 为四种格式各增加一份 `13` 号样本。Word 的验收逐节核对原始纸张尺寸和编号，实测适宽、适页、自定义倍率及模式切换前后的段落位置。对页分别验证成组页序和独立封面。Writer 的参考输出有四页，mokrew 当时的字体和排版使纵向日志多占一页。随后在 `14` 号样本验收时修正分页，回归已固定为四页。 [Word 缩放](https://support.microsoft.com/en-us/excel/zoom-in-or-out-of-a-document-presentation-or-worksheet)

演示文稿样本覆盖多次匹配、跨运行匹配、普通表格和隐藏页中的组合对象。替换后逐个对比 `a:rPr` 和超链接关系部件，同时保留锁定文本及页码字段。用 LibreOffice Impress 独立渲染写回后的普通幻灯片。 [DrawingML 文字运行属性](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.runproperties?view=openxml-3.0.1)

PDF 样本在目录、链接和屏幕批注上验证原生动作参数。共享的 `Next` 节点保留顺序和重复引用。批注使用间接矩形、颜色、标志及状态外观，桌面读取实际画布像素以验证选中状态，原生写回后复核动作图。 [PDF 2.0 交互动作勘误](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html#126-actions)

XLSX 的统计函数和成对数组使用数值、逻辑、文本、空白及整列末行样本验收。ECMA 算例中的 `SUMX2MY2` 有一处符号差异，原始数据求得 −55，印刷结果为 55。最小与最大值算例对数字零和逻辑值的处理也有差异，调和平均数的一个算例拼写了不同的函数名。这些对应的验证项保留待复核。数字文本直接传参、数组和引用的类型转换按 Excel 文档核验。 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) · [Excel SUMX2MY2](https://support.microsoft.com/en-us/excel/functions/sumx2my2-function) · [Excel HARMEAN](https://support.microsoft.com/en-us/excel/functions/harmean-function)

### 嵌入字体、分位数、演示文稿导航和表单域树

四种格式各增加一份 `14` 号样本。Word 按四个原始字体的 SHA-256 校验混淆解码，在桌面测量 13.5 磅文字的字宽、换行和纸面尺寸。三段连续设置同页属性时随组分页，取消第一段的属性后立即重排。段前 7.5 磅和段后 16.25 磅以原生 `w:spacing` 写回。 [Word 字体部件](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/1663dabc-5d98-463f-889e-bcd9b77c3d34) · [Word 段落](https://learn.microsoft.com/en-us/office/open-xml/word/working-with-paragraphs)

XLSX 从未缓存的原生公式开始重算，用 openpyxl 重开核对缓存与公式。六项 ECMA-376 算例覆盖排名、分位数、并列值和插值。`PERCENTRANK` 的第一个标准算例指定 0.066，Calc 对该输入返回 0.0667。三种超出函数定义域的输入在 Calc 显示为 `#VALUE!`。验收使用 ECMA-376 的算例和 Excel 的函数行为。 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) · [Excel PERCENTRANK](https://support.microsoft.com/en-us/excel/functions/percentrank-function)

PPTX 用两个原生分节检查缩略图定位与折叠，按标题占位符验证大纲跳转。桌面验收覆盖隐藏标记、翻页快捷键和随页变化的备注。保存后逐一复核目标备注部件、当前页主体与其它幻灯片的备注。 [PowerPoint 分节](https://support.microsoft.com/en-us/powerpoint/training/organize-your-powerpoint-slides-into-sections) · [PowerPoint 大纲视图](https://support.microsoft.com/en-us/powerpoint/create-and-print-a-presentation-in-outline-view)

PDF 校验父子域、继承属性、压缩的初值、显示和导出选项、签名锁定定义及计算顺序。桌面用真实表单控制编辑值并读取当前页的 Widget 像素，用 pypdf 核对保存的多行值。签名框留空时可填写该样本，含签名值的文档仍保留编辑保护。可见文本的外观生成仍受字体编码限制。 [PDF 2.0 表单勘误](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html#127-forms)

### 跨页段落、回归公式、分节组织与字段顺序

四种格式各增加一份 `15` 号样本。DOCX 用短纸面测试默认孤行控制、关闭后留下单行、页尾两行保留，以及段中不分页和超长段落。桌面以原始纸张尺寸测量 22.5 磅固定行高，再改为 14.25 磅的最小行高，核对 30 磅直接格式能撑高行。跨页后在续页输入的文字写进同一个原生段落。python-docx 重开可读取属性和字形大小，LibreOffice Writer 可渲染写回文件。 [Word 段落孤行控制](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.widowcontrol?view=openxml-3.0.1)

XLSX 用 32 个未缓存公式检验离差、峰度、偏度、众数、相关系数、回归和预测，另用缺值样本核对跨表整列引用按位置配对。解析同时检查最大行列的稀疏坐标、原始 `dimension`、缺失单元格、格式化空值与两种空字符串。保存后用 openpyxl 读取公式及数值和错误缓存。ECMA-376 的 `FISHERINV(-0.43)` 算例印为正值，按函数定义求得约 −0.405321309。对应 `XLSX-V151` 留待核对算例。 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) · [Excel FISHERINV](https://support.microsoft.com/en-us/excel/functions/fisherinv-function) · [Open XML 的单元格类型](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.cell)

PPTX 的桌面回归覆盖按版式插入和删除空白页、隐藏和恢复正常放映、拆分和重命名分节、移动与合并分节、拖动缩略图跨节。保存和重开时检查幻灯片 ID、自定义放映及无关扩展记录。用 python-pptx 读回原生页序，并用 LibreOffice Impress 渲染写回副本。 [PowerPoint 分节](https://support.microsoft.com/en-us/powerpoint/training/organize-your-powerpoint-slides-into-sections) · [MS-PPTX 的分节幻灯片列表](https://learn.microsoft.com/en-gb/openspecs/office_standards/ms-pptx/7bde1772-1da3-4311-b7f1-dcf5f7fe96c4)

PDF 逐页读取五种 `/Tabs` 模式、字段所在的 `/StructParent`、外观、背景色、边框和高亮模式。桌面切换行序再设置手动顺序，保存后用 pypdf 核对物理排列和同页链接所在的位置，并用 Poppler 渲染。 [ISO 32000-2](https://pdfa.org/resource/iso-32000-2/)

### 局部字符格式、工程函数、跨稿导入与 PDF 字段设计

四种格式各增加一份 `16` 号完整样本。DOCX 在带混合字形、链接和书签的同一选区分别应用各项格式。验证保留选区外的文字、运行和超链接，独立显示双下划线和单删除线。段落属性使用原生对齐和缩进，并核对保存重开。 [WordprocessingML 运行属性](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.runproperties)

XLSX 的 121 个未缓存算例覆盖有符号进制转换、前导零、复数后缀、分支和错误值。修改 `Signal inputs` 的源值后重算依赖公式，保存并用 openpyxl 核对缓存和格式。`XLSX-V178` 和 `XLSX-V185` 的印刷算例与函数定义不一致，相关验证仍待复核。 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) · [Excel IMAGINARY](https://support.microsoft.com/en-us/excel/functions/imaginary-function) · [Excel IMLOG10](https://support.microsoft.com/en-us/excel/functions/imlog10-function)

PPTX 导入两张幻灯片并在桌面分别验证保留源主题和采用目标主题。原生检查涵盖重新分配的幻灯片标识、备注、双向链接和未导入的目标。空分节现在可独立选择和管理。跨文件导入目前要求源和目标同属 Strict 或 Transitional。 [PowerPoint 主题选项](https://learn.microsoft.com/en-us/office/dev/add-ins/powerpoint/insert-slides-into-presentation) · [Open XML 的母版关系](https://learn.microsoft.com/en-us/office/open-xml/presentation/working-with-slide-masters)

PDF 可把文本域、下拉选择域、复选框、单选组、空白签名域和按钮写入 AcroForm 与页面批注数组。用 pypdf 检查两处引用、当前值与外观，也用 Poppler 渲染保存后的样本。修改现有字段时验证父域和字段引用、限定名的重置动作、Unicode 说明、默认值以及精确到小数点的页面尺寸。当前表单外观生成仍受拉丁字符字体编码限制。 [PDF 2.0 字段字典](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html#1274-field-dictionaries)

### 制表位、概率统计、母版设计与 PDF 外观展平

四种格式各增加一份 `17` 号样本。DOCX 检查小数点制表位、前导符和条形制表位，验证相邻段落的边框与底纹，并写回段落方向及段前、段后分栏。LibreOffice 重开样本后，可核对写回的两个分栏符把三段文字排到三栏。分栏编辑当前适用于关闭修订后的多栏正文。 [WordprocessingML 制表位](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstops)

XLSX 的 115 个未缓存公式覆盖概率分布、分位数、尾部、统计检验和跨表依赖。保存后的公式缓存和错误值用独立读取器核对。历史算例按打印精度比较，并使用 LibreOffice Calc 交叉核对近似值。`XLSX-V056` 的 `BETAINV` 印刷算例与解析结果存在差异，保留待复核。 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) · [Excel BETAINV](https://support.microsoft.com/en-us/excel/functions/betainv-function)

PPTX 桌面验收覆盖母版和版式的创建、复制、重命名、排序、保留和删除，核对原生占位符的类型、位置和重置，以及通过主题引用修改母版字体。样本含已引用和未引用的母版。原生回归还验证不含母版的文稿可创建首个母版，LibreOffice 可重开保存副本。 [Open XML 母版](https://learn.microsoft.com/en-us/office/open-xml/presentation/working-with-slide-masters) · [PowerPoint 占位符](https://support.microsoft.com/en-us/powerpoint/add-edit-or-remove-a-placeholder-on-a-slide-layout)

PDF 使用配套 XFDF 交换分层字段和多选值，通过页面上的原生按钮重置选定字段。展示和展平复用同一套外观矩阵计算，旋转外观展平后写入页面内容。pypdf 重开检查保留的字段、标签对象和父树，Poppler 对旋转外观验证了像素一致。对缺少可用正常外观且无法生成外观的对象，展平会提示失败。 [ISO 19444 XFDF](https://pdfa.org/resource/iso-19444-xfdf/) · [PDF 外观矩阵](https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf#page=396)

### 命名样式、财务公式、画布对象与 PDF 批注

四种格式各增加一份 `18` 号完整样本。DOCX 分别检查段落、字符、表格和编号样式的识别，默认样式、父样式和直接格式的优先顺序，以及链接、后续样式和循环继承。桌面操作覆盖新建、修改、应用、删除命名样式，以及取消选区内的直接字符格式。保存后用 LibreOffice 核对段落与文字外观。

XLSX 的四张工作表带有 127 个未缓存公式，覆盖贷款摊销、投资回报、资产折旧、债券票息、利率久期和分数报价。修改源数据后在桌面重算并保存，再校验公式及缓存。久期的两个算例按 ECMA-376 的现金流和基准天数独立计算。 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/)

PPTX 在两页样本上验证点击、框选、组内编辑、键盘移动、几何数值、图层顺序、锁定、隐藏、组合、对齐和分布。原生检查覆盖 DrawingML 属性、撤销和重开，LibreOffice 另行渲染组合编辑后的副本。旋转子形状叠加不等比缩放时，取消组合仍受 DrawingML 普通形状变换的剪切限制。

PDF 以两页审阅图纸验证跨行文字批注、区域高亮、形状、便签、图章、墨迹、箭头、插字符号和附件。分别核对批注的颜色、不透明度、边框和坐标，验证跨页查找、作者筛选，以及经 `/IRT` 关联的回复与审阅状态。测量样本使用 72 页面单位等于 9 cm 的等比标定，写回后用 pypdf 检查尺度和嵌入附件，用 Poppler 渲染并比较两页的像素。 [PDF 2.0 批注勘误](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html) · [PDF 测量字典](https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf#page=489)

### 多级编号、证券公式、原生对象剪贴板与 XFDF 批注

四种格式各新增一份 `19` 号样本。DOCX 用两页操作手册验证选择多段、切换项目符号和数字编号、升降级、续编、重启至 12、中文标记和嵌入图片项目符号。保存后检查 `abstractNum`、`num`、`lvlOverride`、图片关系和目标段落，使用 LibreOffice 重开并渲染。升降级使用已有的原生层级，多段操作在正文或同一表格单元格内执行。

XLSX 的四张表提供 64 个未缓存公式。债券价格、收益率、票息、贴现证券、首末期不规则和国库券用标准算例及独立现金流计算验收，同时检查跨表重算、1900 与 1904 日期系统、保存后的原公式和数值缓存。末期不规则的两个 ECMA-376 算例输入与印刷结果不一致，对应的 V271 和 V272 保留待复核。实现通过了微软现行的两份算例。 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) · [ODDLPRICE](https://support.microsoft.com/en-us/excel/functions/oddlprice-function) · [ODDLYIELD](https://support.microsoft.com/en-us/excel/functions/oddlyield-function)

PPTX 样本使用一个对象点击触发另一个对象的渐入，在桌面复制到同稿另一页和另一份文稿。保存后核对对象与连接线的新 ID、图片和链接关系，以及点击新对象能完成动画。补充测试复制了带嵌入工作簿的原生图表，并按字节核对工作簿。文稿间粘贴采用目标主题槽位，要求文件同属 Strict 或 Transitional。

PDF 的两页交接记录与配套 XFDF 验证同名更新、前置回复、弹窗、审阅状态、绘图几何和嵌入附件。按批注或页范围导出，其中回复附带父批注，保存后检查原生引用、附件字节和外观流。重复导入保留原有对象及外观引用。格式错误、页码越界和循环回复的输入会在整笔更改前被拒绝。自定义外观由应用生成，媒体类批注仍待支持。 [ISO 19444-1:2019](https://www.iso.org/standard/74272.html)

### 表格网格、数据库函数、对象刷与扫描识别

四种格式各新增一份 `20` 号样本。DOCX 用两页巡检表核对稀疏行、嵌套表格、自动与固定布局、行和单元格属性。桌面执行原生增删行列、矩形合并、拆分、底纹、边距和文字方向，验证合并保留原有段落和格式。另用 DOCX-03 核对跨页重复表头的关闭、恢复与重新打开。

XLSX 的五张工作表保存 48 个未缓存公式。验证 12 个数据库函数的标准算例、复合筛选、同名条件、字段省略，以及从条件表编辑联动的重新计算。Calc 复核了全部标准果园算例。保存后在 XML 中核对原公式和新数值缓存。 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/)

PPTX 桌面验证跨页使用格式刷和动画刷，保存后核对目标保留原文字与几何，效果顺序、时长及延迟写入原生时间轴。画布可拖出可编辑文本框、预设形状和直线连接线。动画刷当前覆盖独立效果及其已有时间参数。

PDF 通过 macOS Vision 识别整页、画布选区和页范围，显示逐页状态与低置信度，校正时定位回源图。样本含 90 度旋转、非零裁切原点和非默认 `UserUnit` 的中文扫描页。可搜索层以原生 PDF 内容流、空字形和 `ToUnicode` 写入，范围重识别保留范围外的文字层。用 pypdf 重开提取中文、英文及原生标题，并通过 Poppler 逐像素比较原件和写回后的三页。 [macOS Vision 文字识别](https://developer.apple.com/documentation/vision/vnrecognizetextrequest)

## 2026-12-02 清单验收

### 表格分页、查找引用、原生选区与扫描输出

四种格式各新增一份 `21` 号样本，test1 的专用样本目录共有 84 份，各格式 21 份。

本轮原生清单断言通过 725 项，项目回归通过 71 项。完整文档样本库的 180 份文件均通过打开、预览、编辑、保存与重开检查。

`docx-21-valve-handover-table-layout.docx` 用三页交接报告检验行内分页。桌面切换允许行跨页前后，核对同一行的 12 条记录、跨页重复表头和整行移页。另用样本副本核对单段长文本的跨页源偏移和完整拼接。验收还包括指定行拆表、平均分布所选行列、按内容或窗口自动调整，以及改外边框后保留内部和单元格的原始边框声明。LibreOffice 重开原稿和保存副本确认行内分页与整行移页。纵向合并组及含竖排单元格的行按整体分页，边框冲突的完整优先级留在 R052。

`xlsx-21-lookup-and-reference.xlsx` 的四张表包含 77 个未缓存公式。核对 `ADDRESS`、`INDIRECT`、`OFFSET`、`INDEX`、`LOOKUP`、`HLOOKUP`、`VLOOKUP`、`MATCH`、`XLOOKUP` 和 `XMATCH`，涵盖近似与反向查找、通配符、二分查找、跨表引用和错误值。修改动态目标及源值后重算，以 openpyxl 核对保存后完整的原公式及数值、字符串、布尔值和错误缓存。未打开的外部工作簿引用按样本返回 `#REF!`。

`pptx-21-text-ranges-symbols-and-fields.pptx` 用两页文稿验证跨文字运行和换行的选区。桌面调整局部字体、字号、粗斜体、下划线、删除线、上下标、字距、高亮和颜色，以原生 DrawingML 核对范围边界和原有格式。用 python-pptx 重开保存副本，核对 Unicode 符号写入位置和原生 `datetime1` 日期域。

`pdf-21-scan-adjustments-and-export.pdf` 用三页交接记录验证旋转、纠偏、锐化、按颜色去痕、所选页面的批量调整及 JPEG 压缩预览。保存后用 pypdf 和 Poppler 复核页面旋转为 90°、0°、90°，第 2 页仍保留共享的原始 JPEG 字节，原生文字与批注对象保持原样。第 1、3 页的 JPEG 分别从 191,328 和 159,631 字节减至 37,337 和 35,950 字节，核对蓝色笔迹去除及红色笔迹保留。导出核对包裹 DCT 流的原始 JPEG 字节、整页 PNG 及范围文件名。手动纠偏限于 ±15°，深色去痕使用单个框选。同页多次放置的共享图像使用整图滤镜。

### 页眉页脚、工作表视图、段落格式与 PDF 对比

这一轮 test1 专用目录累计 88 份编号主样本，各格式 22 份，另有一份 PDF 对比副本。

最终构建通过 755 项原生清单测试、71 项项目回归及 185 份文档回归。

`docx-22-relay-cabinet-stories.docx` 用两节四页交接记录验证双击进入页眉页脚，按节链接和断开继承，设置独立首页页眉与奇偶页脚，以及在原生 Story 中插入 PAGE 字段。保存后核对原节页脚和克隆关系的字节、既有外链和复杂 NUMPAGES 字段。LibreOffice 重开桌面与原生保存副本逐页确认首节内容、独立首页、奇数页脚和第 4 页的原生页码。文字输入覆盖顶层段落里的纯文本片段。空白首页页脚的回退显示在 mokrew 与 LibreOffice 中有差异。

`xlsx-22-sheet-views-and-panes.xlsx` 含四张表。解析从右向左标志、行列标题设置、10% 至 400% 缩放和普通／页面布局视图。桌面实测滚动中的冻结交点、每张表的网格线、切回时的滚动位置与活动选区。执行冻结多行或多列、取消冻结、行列标题切换，以及隐藏和恢复工作表。保存副本核对原生窗格和视图属性、另表公式及限制隐藏的工作表状态。

`pptx-22-paragraph-properties-and-lists.pptx` 用两页调度文稿验证文本框内距、垂直对齐、段落对齐、悬挂缩进、两种行距、列表编号、字符项目符号和局部清除格式。带链接和日期域的段落保留原生链接关系、手动换行、语言属性和继承样式。核对撤销、重做、保存重开、连续和单页预览，以及 LibreOffice 中的两页文稿和续编序列。

`pdf-22-berth-intake-original.pdf` 和 `comparison-22-berth-intake-revision.pdf` 分别为三页基线和四页修订。逐页比较原稿、修订与差异图，核对只有图形变化时生成像素差异，新增页单独列出。文字差异按源字形位置标注，覆盖旋转、非零裁切原点与 `UserUnit`。比较前后两份原件的字节一致。

原稿的嵌入 TrueType 子集使用符号字体字码和 format 6 cmap。验收读取了嵌入字体的原始字节，核对不同字码的字形轮廓，并直接检查原稿和修订图上标注区内的数字像素。 [OpenType cmap](https://learn.microsoft.com/en-us/typography/opentype/spec/cmap#format-6-trimmed-table-mapping) · [PDF 2.0 文字](https://pdf-issues.pdfa.org/32000-2-2020/clause09.html)

### 图片编辑、数字格式与 PDF 图像合成

test1 专用目录现有 92 份编号主样本，各格式 23 份，另有一份 PDF 对比副本和五张 PDF 合成用原图。

最终构建通过 792 项原生清单测试、71 项项目回归及 189 份文档回归。

`docx-23-valve-marker-pictures.docx` 含一张带 5 pt 基线偏移和不对称源裁剪的行内图片，以及一张共享同一媒体的浮动图片。桌面用屏幕像素确认裁剪后的绿色区域变为琥珀色，实测拖动缩放和撤销重做、旋转、替代文字，以及在混合格式文本的光标处插入图片。替换浮动图片只新建所选图片的媒体关系，原锚点和共享 PNG 原始字节都保留。LibreOffice 重开桌面保存副本逐页确认三张图，浮动图片与仅替换这张图的对照页像素一致。另用 `sample2.docx` 和 `sample2-picture-e2e.docx` 验证旧文件。mokrew 的浮动图片目前在段落中显示，锚点和图文环绕声明保存到文件。 [DrawingML 源裁剪定义](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.sourcerectangle)

`xlsx-23-number-formats-and-preview.xlsx` 验证分段、条件、区域代码、颜色、字面量、对齐占位、累计时长和未知格式标记。核对地区日期、时长、分数、货币、百分比、科学计数、负数和文字占位的真实网格显示。桌面在提交前实时预览格式和颜色，修改所选区域后以 Calc 和 openpyxl 重开，核对公式、缓存值和选区内各单元格原有样式。

冻结窗格与自定义数字格式在同一次界面事件中切换选区并打开，验收读取实际选中的单元格或区域，保存重开后复核原生窗格和样式。

`pptx-23-picture-editing-and-shared-assets.pptx` 用两页仪表检验记录验证嵌入插图、保留锚点的替换、单个和批量裁剪、边框和透明度。原稿包含锁定对象、同一关系和不同关系指向同一图片、跨页共享、原生超链接和替代文字。检查画布显示、撤销重做、锁定选择回滚及保存后其他编辑器的读取结果。

`pptx-24-picture-colour-and-luminance.pptx` 用两页检验色卡验证透明色匹配、亮度、对比度及共享图像隔离。核对同 RGB 不同透明度的像素、合并调整后的灰阶、导入裁剪和连续透明效果的顺序，以及已导入颜色效果的结构。在撤销重做、保存重开和 LibreOffice 渲染后确认原图和对照图保留。

`pdf-23-mixed-scan-image-reference.pdf` 配套 `scan-23-images/` 的灰度 JPEG、带透明度的 PNG、含 EXIF 方向的 JPEG 和 WebP。用四页 PDF 核对可排序的图像合成、原始图像尺寸和固定纸张、EXIF 方向、灰度 JPEG 字节直通及 PNG 透明蒙版。输出以独立 PDF 阅读工具重开检查。第五张 `05-profile-oriented.png` 用于独立的单页用例。它带 Display P3 ICC 配置和 EXIF 方向标记。合成时将颜色转换到预览所用的色彩空间，保留旋转后的朝向与 100 × 180 像素尺寸。测试逐点核对预览与成品像素。

同一份 PDF 的测试副本只损坏第 1 页内容流。阅读器仍打开文档并显示页数和纸张信息，第 2 至 4 页仍能渲染。全文搜索另用第 1 页内容流受损的带文字 PDF 验收，核对第 2 页命中及跳过第 1 页的提示。另在单页请求首次失败时点按重试，确认仅目标页发起新请求。暂缓第 3 页请求后跳到第 4 页，确认旧请求已取消，画布显示第 4 页。

### 浮动锚点、行列尺寸、图片色彩与 OCR 文字块

test1 本轮加入各格式的第 24 份编号主样本和一份 XLSX 字体对照副本。最终构建通过 816 项原生清单测试、71 项项目回归和 194 份文档回归。

`docx-24-gantry-clearance-anchors.docx` 用两页净空说明核对浮动图片的参考系、凹形环绕轮廓及前后关系。桌面执行七种环绕、相邻层级互换和原生锚点拖动。LibreOffice 重开桌面副本，核对穿越环绕的空区、层级及锚点所属段落，五份嵌入媒体与关系部分字节一致。本轮排版和编辑覆盖正文段落中的浮动 DrawingML 图片，缺少源轮廓时使用矩形。表格单元格及页眉页脚内的复杂浮动排版待验收。

`xlsx-24-axis-geometry-and-visibility.xlsx` 和 Arial 对照版各含三张表。用工作簿 Normal 字体的最大数字宽度换算列宽，核对自定义和默认行高、嵌套大纲及折叠状态。桌面测试以 125% 缩放拖动、取消、撤销、隐藏和恢复行列。openpyxl 重开副本，核对尺寸、原有边框、冻结窗格和跨表公式缓存。

`pptx-24-picture-colour-and-luminance.pptx` 用两页共享 PNG 核对有符号的导入裁剪、叠加透明度、原生颜色效果顺序及亮度对比度。渲染像素随原生 `lum` 参数变化，原始媒体和其他图形保持一致。HSL、色调和填充叠加已解析并保留，预览渲染待补。透明色在 mokrew 内通过精确 RGB 和 alpha 的验收，独立渲染器对实际色键像素仍有差异，PPTX-E192 留待互操作验收。 [Microsoft 对 DrawingML 色键的说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/bda9479c-a102-4807-9008-14549fb40e2d)

`pdf-24-editable-scan-register.pdf` 含英语扫描、带旋转、裁切和 `UserUnit` 的中文扫描，以及含原生标题的混合页。桌面识别选区、校正后写入可见原生文字，再选择文字块进行二次编辑。用 pypdf 提取中英文和重音字符，确认增量写入保留原始扫描图。Poppler 渲染的像素变化落在选区，未编辑的混合页保持原样。可编辑文字按行创建，验收覆盖本地字体的中英文字符。 [PDF 2.0 文字规范](https://pdf-issues.pdfa.org/32000-2-2020/clause09.html)

### 双作者修订、合并锚点、矢量资源及遮盖标记

test1 新增各格式第 25 份编号主样本及一份 SVG 替换素材。最终构建通过 842 项原生清单测试、71 项项目回归和 198 份文档回归。

`docx-25-relief-valve-review.docx` 用两页调压阀交接单核对原稿、最终稿和标记视图。样本含双作者正文插入与删除、段落标记导致的合并和拆分、表格行及格式修订，以及相邻批注。桌面逐条接受和拒绝原有文字修订，再跟踪新增文字。保存重开后核对负责作者及稳定的 UTC 时间，批注部件保留原始字节。原稿和最终稿用于预览，正文修改在标记视图进行。作者颜色和显示选项保存在本机。 [Microsoft 修订说明](https://learn.microsoft.com/en-us/office/open-xml/word/how-to-accept-all-revisions-in-a-word-processing-document)

`xlsx-25-merge-anchors-and-edit-policy.xlsx` 包含横向、纵向、跨冻结窗格和跨可见范围的合并区。网格、打印和工作台按原生地址定位左上锚点。桌面核对覆盖地址进入实际编辑格、选择保留规则、一次取消两个选中合并区，以及撤销重做。openpyxl 重开保存副本后核对单元格样式、公式缓存、冻结窗格和打印范围。涉及单元格元数据或富值的合并和取消合并仍走兼容路径，E133、E134 保持待验收。

`pptx-25-picture-sources-and-vector-graphics.pptx` 用两页文稿核对外链、内嵌缓存、原生 SVG 的 PNG 后备图和带 ICC 的源位图。桌面恢复原始物理尺寸，插入和替换 SVG，导出裁剪图片、透明角椭圆及文字对象的 PNG。保存副本用 LibreOffice 重开后保持页面和独立缓存图形，替换图形的同一位置像素按预期变化。外链地址保存在文档，显示使用可用的内嵌缓存或占位。 [Microsoft 绘图图片定义](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/7e1f1524-1569-4aa2-a6c9-aab2d855bd48)

`pdf-25-release-review-redaction-marks.pdf` 用三页审阅稿核对文字及区域遮盖标记、分离的多行四边形、原始 `RO` 矢量外观和重复叠印标签。桌面实际移动含旋转、裁切原点和 `UserUnit` 的页面标记，再撤回、撤销、重做及保存。pypdf 重开保存副本，核对批注树及完整原文。所有操作都作用于待应用标记或临时预览，页面内容仍可读。预览中的叠印文字可使用本机字体回退。 [Adobe 遮盖批注规范](https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf?from=20423&from_column=20423#page=421)

### 批量修订、元数据合并、SVG 外观及 PDF 完整重写

test1 新增各格式第 26 份主样本。最终构建通过 865 项原生清单测试、71 项项目回归和 202 份文档回归。

`docx-26-tide-gate-revision-batches.docx` 含两页闸门交接记录。按作者批量接受时精确区分大小写不同的署名，跨段选区批量拒绝时按真实边界定位。行内及跨页移动可从任一端进入成组定位和处理，整组写回记为一次可撤销历史。独立解析确认批注、书签和其他部件保留，LibreOffice 重开桌面保存副本后的两页与独立预期逐像素相同。

`xlsx-26-metadata-merge-and-split.xlsx` 用三张工作表核对带非顺序映射、共享别名和嵌套记录的单元格元数据和富值。合并及拆分按原生元数据规则更新绑定，原生 AST 同步更新公式依赖。桌面保存重开和 openpyxl 验证保留、传播、清空、未触及格式和缓存。按 Excel 与 ISO 的元数据索引约定解析时各有真实或规范样例。Strict 转 Transitional 的部分索引信号转换仍待补单独验收。 [Microsoft 富值元数据记录](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3dd44d53-847b-402f-a8c7-41a85024caf7)

`pptx-26-icon-paint-and-shared-vector-resources.pptx` 含同页和跨页共用内嵌 SVG 及 PNG 的图标。原生 AST 分别修改选中图标的填充或描边，同步生成后备图。桌面核对样式继承、渐变、仅描边、遮罩及裁剪的分界，并验证撤销、重做和保存重开。LibreOffice 和 Poppler 比对保存副本，未编辑页面像素相同，PNG 后备图的抽样颜色误差最多 3 个 RGB 色阶。本轮覆盖内嵌静态 SVG 的本地样式和引用。

`pdf-26-native-removal-and-revisions.pdf` 含两次修订、普通交叉引用和增量交叉引用流、嵌套页树、共享附件引用与 XMP。增量保存保留原字节、跳过已释放槽位、写回实际流长度和有序交叉引用，并链接到上一修订。清理副本可选文档 Info、XMP 和嵌入数据，共享附件及相关批注和动作一并清除，保留未选附件和动作。完整重写输出一个修订，重建页树并保留继承裁切框、结构元素和当前原生编辑。pypdf 严格重开及 Poppler 独立比对确认页面正文保持原样，像素差异只出现在被删除的附件批注。文字、路径、图像和 OCR 的内容脱敏另待验收。 [PDF 文件结构与交叉引用](https://pdf-issues.pdfa.org/32000-2-2020/clause07.html)

### 原生批注、单元格文字排版、辅助读序和 PDF 文字脱敏

test1 新增四种格式各一份编号主样本。最终签名构建通过 877 项原生清单测试、71 项项目回归、206 份实际文档回归，同一签名包的桌面回归分段通过。

`docx-27-spillway-relay-comment-threads.docx` 包含四条根批注、三条回复、交叠及跨段锚点和两种已解决布尔值。只读和编辑模式可切换单页及连续预览，从批注定位到原始选区。桌面新建、回复、解决、重开、逐条删除和删除整组经原生 AST 撤销、重做及保存重开。独立 XML 验证锚点、回复引用和未选批注，LibreOffice 重开后正文及分页保持，第二页像素相同。

`xlsx-27-text-layout-and-auto-fit.xlsx` 在读取网格、编辑网格和打印预览核对文字溢出、行内换行、缩小字体、正反旋转和竖排、富文本及注音位置。自动适应只写入目标行高和列宽，最终打印按适页比例同步缩放文字。原生撤销、重做和桌面重开保持未涉及的公式、格式和包部件。openpyxl 核对独立值与几何，LibreOffice 提供视觉对照。系统缺少样本字体时使用回退字体，文字度量会随字体变化。

`pptx-27-decorative-reading-order-and-group-layers.pptx` 用三页核对装饰对象、组内读序、链接和共享布局。装饰标记写入 DrawingML 原生扩展，读序编辑更新同级对象顺序。对象重叠时显示叠放预览及确认。Electron 验证键盘顺序和辅助技术树，LibreOffice 与 Poppler 比较了五种保存结果的十五页。实际桌面保存仅改变两张目标幻灯片，其他 38 个包部件逐字节相同。

`pdf-27-rotated-text-and-native-ocr-redaction.pdf` 和第 26 号样本核对字形删除、旋转裁切、带字距的引号及 `TJ` 文字操作符、已匹配的结构替代文本及完整可见和隐藏 OCR 行。导出副本的相邻文字维持原位置。pypdf 严格重开并检查活跃内容对象，Poppler 对比选区外像素完全一致。工作台阻止相交的图形、图像及局部 OCR 选区导出，路径和图像内容脱敏保持待验收。跨流操作数和几何不一致的 OCR 也会停止导出。 [PDF 2.0 文字规范](https://pdf-issues.pdfa.org/32000-2-2020/clause09.html) [PDF 2.0 标记结构规范](https://pdf-issues.pdfa.org/32000-2-2020/clause14.html)

### 选择性文档合并、RTL 拆分窗格、原生幻灯片表格和 PDF 路径脱敏

test1 新增四份主样本及三份对照。签名构建通过 890 项原生清单测试、71 项项目回归、213 份实际文档回归和桌面验收。

`docx-28-auxiliary-relay-original.docx` 和独立修订稿含七处可单选的正文、段落样式和表格单元格变化。按词或按字符比较可定位同一段内相隔的变化。原生 AST 支持选择性直接合并和修订模式合并。链接、页脚及更改表格结构等变化可审阅。独立 LibreOffice 渲染核对了三种实际保存结果，每种均与各自双页预期逐像素一致。

`xlsx-28-rtl-worksheet-and-split-view.xlsx` 及对照文件用希伯来语、阿拉伯语、英文、跨冻结或拆分区域的单元格、公式引用和原生拆分坐标核对读序、网格、打印和公式指向。RTL 的行标题位于右侧，逻辑地址保持不变。上下、左右拆分各有滚动位置，切换工作表后恢复。Calc 和 openpyxl 验证原始视图和打印布局。

`pptx-28-native-table-valve-handover.pptx` 用三页验证正式 DrawingML 表格 URI、行列标识、合并拓扑、尺寸和超链接。插入行列更新保留合并范围，移除合并起点时迁移有内容和样式的单元格。桌面验收覆盖可编辑表格、原生增删、撤销重做、边界保护和重开。独立 XML 验证五份实际保存文件，LibreOffice 与 Poppler 核对五种结果的十五页，页面与独立预期逐像素一致。

`pdf-28-native-path-difference.pdf` 用五页核对路径命中区实际从内容流消失。包括重叠标记、微小矩形、旋转裁切、带洞填充、三次曲线描边、斜四边形、跨流路径和裁剪。独立 pypdf 验证原生矩形精确保留面积和单修订历史。移除最终填色后，Poppler 144 和 300 DPI 比对确认命中区内部为空白，非边缘的保留区域一致。补充对照独立核对带相位的虚线圆端帽、复合填充与 CMYK 描边。边界相接、共享路径内容、无法可靠重写的笔划和图像命中仍受导出保护。 [PDF 图形规范](https://pdf-issues.pdfa.org/32000-2-2020/clause08.html)

### DOCX 无障碍读序、XLSX 原生筛选、PPTX 表格编辑和 PDF 图像脱敏

test1 新增四份编号主样本和六份对照。签名应用通过 904 项原生清单测试、71 项项目测试、223 份实际文档回归和完整桌面回归。

`docx-29-gate-signal-handoff-accessible-order.docx` 与独立改号对照覆盖标题顺序、跨页表格的表题和重复表头、正文和表内脚注，以及从脚注返回原始单元格。单页和连续模式用 Chromium 辅助技术树及实际 Tab 和 Enter 核对原生语义、可访问名称、读序和焦点。

`xlsx-29-pressure-register-filters.xlsx` 及三份对照覆盖范围相对列号、缺失单元格及空缓存匹配、包含边界的数字比较、多个列条件和仅清除一列。独立 openpyxl 和原始 XML 校验桌面保存的筛选条件、Excel 原生筛选区域、已知手动隐藏和行高。原文件若把同一行的手动隐藏与筛选隐藏记录为完全相同的 OOXML，导入无法还原重合来源。XLSX-P108 保持待验收。

`pptx-29-native-table-selection-and-margins.pptx` 覆盖矩形合并及拆分、按所选范围分布列宽与行高，以及单元格内距的显式零值。合并完整保留供体段落、同段混合文字格式和原生链接。桌面核对撤销、重做、保存重开及边界保护。独立 XML、LibreOffice 和 Poppler 核对 18 张页面，与各自预期逐像素一致。

`pdf-29-shared-image-and-soft-mask.pdf` 及两份对照涵盖共享 Flate/JPEG 图像、嵌套 Form XObject、软遮罩、反相模板、位深打包、16 位水平预测和旋转裁切。原生完整重写移除被选中的图像及透明度样本，一次改写同一物理图像，保留未命中的样本。pypdf 和 Poppler 独立检查实际桌面导出、复用关系、像素和旧修订清理。JPEG 用独立解码器比对的未选 RGB 值最多相差 3 个色阶。处理以像素为最小单位，其他页面仍可见同一像素或编码和可见性无法确认时会阻止导出。 [PDF 图形规范](https://pdf-issues.pdfa.org/32000-2-2020/clause08.html) [PDF 透明度规范](https://pdf-issues.pdfa.org/32000-2-2020/clause11.html)

### 多节打印、数据验证、幻灯片表格样式和 PDF 数字签名

test1 新增四份编号主样本及十二份文档或图片对照，另有一份仅供隔离验收的公开测试根证书。签名应用通过 917 项原生清单测试、71 项项目回归、237 份实际文档及完整桌面回归。

`docx-30-actuator-release-print-layout.docx` 包含横竖混排、三种页码起点、跨页重复表头、修订、批注和纸面背景。打印预览复用阅读区的分页，支持全部页、当前页和物理页范围。实际桌面导出的 `2,4-5` 在 PDF 导航和页脚保留 `iv、22、105`。pypdf 与 Poppler 核对了纸面尺寸、修订文字、批注范围及背景切换，表格原有填色保持。

`xlsx-30-validation-release-register.xlsx` 及两个对照覆盖字面和命名范围列表、跨表规则、相对公式、输入提示和停止、警告、信息三级错误处理。原生 AST 支持新增与修改、撤销重做、保存重开。Calc 独立读取了 mokrew 保存的文件，规则条件、提示和警告属性匹配对照。其他阅读器的专项兼容项保持待验收。

`pptx-30-native-table-borders-fills-and-style-presets.pptx` 验证合并区域的分段原生边框、RGB 和主题填充、显式无填充、表格样式预设和清除直接格式。清除只作用于所选表格，保留文字、合并结构、链接和内距。实际桌面保存重开，独立 OOXML 和 LibreOffice/Poppler 渲染核对。对照中的斜边清除由 OOXML 校验，因为 LibreOffice 未显示样本的斜边。

`pdf-30-signature-fields-and-appearances.pdf` 及对照涵盖两个未签名域、两次增量签名、CAdES、DocMDP 三级权限、FieldMDP 范围、签名后字节变动、CMS 有效但多留了一个未覆盖字节的错误字节范围，以及后续交叉引用重列或替换旧签名。应用分别显示修订字节校验、证书信任和权限声明。PKI.js 和独立 OpenSSL 核对签名。证书链以当前时间和本机或进程显式配置的根验证，吊销及长期验证仍待验收。外观 PNG 作为可替换的原生 Widget Form XObject 写入，保持未签名状态。独立 pypdf 和 Poppler 核对实际桌面保存文件的对象、像素与透明度，旁页像素不变。 [PDF 2.0 交互与数字签名](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html) [CMS](https://www.rfc-editor.org/rfc/rfc5652.html)

### 册页排版、条件格式、内嵌图表工作簿和 PDF 原生签署

test1 新增四份编号主样本及六份对照文档，另有两份加密的合成 PKCS #12 测试身份。最终签名应用通过 928 项原生清单测试、71 项项目测试、247 份样本文档及完整桌面回归。

`docx-31-yard-switchgear-booklet.docx` 验证左装订、右装订、所选页、多页一面及原生反向册页设置。打印预览、所选物理纸张和实际导出复用同一布局。独立 PDF 验证核对全部五种输出的槽位、空白面、横竖纸张和源页码。纸张缩略图支持三档大小和键盘定位。

`xlsx-31-cold-chain-rule-priorities.xlsx` 及四份对照涵盖差异样式、相对引用、优先级、停止规则、数据条、色阶和图标集。创建规则、调整顺序和范围、删除均写回原生 OOXML，并通过保存重开。范围预览能分别显示覆盖、命中和实际生效的单元格，关闭后无编辑记录。Calc 独立重开核对持久化条件规则和三种实际填充变化。跨范围优先级和组合样式通过 Excel 规则的逐格对照另行验证。经典图标集中仍有预设的外观与原规则不符，XLSX-R050 保持待验收。

`pptx-31-native-chart-workbooks-and-series-ranges.pptx` 覆盖真正内嵌 XLSX 的可编辑图表、兼容柱状图和折线图切换，以及单个数值系列的等长数据范围修改。保存会更新原生关系、引用与缓存。四份实际桌面保存结果与独立包结构、openpyxl 和 LibreOffice/Poppler 校验的版本逐字节相同。共享图表部件和超出已支持能力的图表结构受写入保护。

`pdf-31-control-room-signoff.pdf` 和字段锁对照含三个原生签名域、不同 Widget 结构和两种合成证书。导入支持匹配密钥的 RSA 与 EC 身份。证书元数据、重启恢复、重命名和移除均有验收。密码按次输入，持久化凭据保存在原有加密凭据库。实际桌面认证并使用另一身份批准，OpenSSL 独立核对两份文件的 CAdES 签名、字节范围和证书，pypdf 及 Poppler 确认旧修订、页面、表单外观和源文件完整保留。原生测试覆盖 P1、P2、P3、第三方续签、FieldMDP、证书密码、过期修订请求和目标已存在等情况。续签只允许已验证且符合政策的受支持签名历史。系统钥匙串和长期验证仍需单独验收。 [PKCS #12](https://www.rfc-editor.org/rfc/rfc7292.html) [PDF 2.0 数字签名与权限](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html)

### 长文档按页回收、分列与去重、图表外观和签名时间戳

- DOCX-R073–R075。`docx-32-river-gate-asset-register.docx` 有 123 页和 123 组独立嵌入字体及图片。桌面分别让第 62 页图片和第 101 页字体首次读取失败，独立重试不影响相邻页。页内绘制按当前页和前后各一页装载，滚到底部只保留第 122、123 页绘制节点和字体。首次原生分页仍会读取嵌入字体以测量断行。离屏后仍能通过全文搜索和书签跳转。独立解析实际导出的两页 PDF，核对原生页码 701 和 1241、两种纸型、图片和嵌入字形。
- XLSX-E201–E203、R050。`xlsx-32-manifest-and-deposit-ledger.xlsx` 核对带引号、换行、空字段和前导零的分列预览，类型转换以及覆盖拒绝。选定两列判重后保留公式、样式、类型和表外数据，检查重复可定位到匹配单元格。以独立表格解析检验重新打开的实际 AST 输出。`xlsx-32b-classic-conditional-icons.xlsx` 逐行覆盖 17 套经典图标、顺序反转、边界阈值、只显图标和打印。
- PPTX-E240–E244。`pptx-32-native-chart-layout-style-and-labels.pptx` 用两个带真实嵌入工作簿的图表检验布局、预设样式 10 和 26、坐标轴标题、图例以及整组和逐点数据标签。桌面保存的七个版本逐字节匹配原生与独立验收产物，只修改对应图表部件。独立栅格比对确认其他幻灯片画面一致。
- PDF-P074、P076、E241。`pdf-32-embedded-rfc3161-timestamp.pdf` 与对照文件验证内嵌签名时间戳和独立文档时间戳。DSS 读取证书、CRL、压缩的 OCSP 和 VRI 索引，单列损坏资料。HTTPS 签署验证回执证书链、摘要和防重放随机数，失败时保存位置没有文件。OpenSSL 独立验证实际桌面结果中的 CAdES 和 RFC 3161 回执，三页位图与签名域外观一致。材料的逐证书吊销检查和长期验证适用性仍需验收。

### 原生公式、录入记录单、图表系列和 PDF 长期验证资料

- DOCX-P264–P271、E195、E196、E199。`docx-33-reservoir-flow-equations.docx` 核对根式、左右上下标、矩阵、括号、重音、积分与求和、对齐组、字号和间距结构。实际桌面和原生 AST 均能插入原生分式、填写一个占位符并只修改指定分母。独立对照确认相邻公式、格式部件与正文保持一致，只有 `word/document.xml` 改变。线性与专业显示切换留待后续验收。
- XLSX-P142–P144、E207、E208。`xlsx-33-tide-transfer-record-form.xlsx` 一份工作簿覆盖普通区域录入和原生表格追加。验收类型控件、计算列、标题、汇总行、公式缓存和同步扩展的筛选区域。原生撤销重做通过，停止级规则保留录入草稿，目标单元格占用时拒绝整笔追加。独立解析实际桌面保存文件，确认前导零、数值、布尔值、日期、保留的公式和金额均符合对照。
- PPTX-E264–E268。`pptx-33-native-chart-series-axes-and-data-table.pptx` 覆盖受支持的单绘图区柱形图与折线图。桌面验收工作簿数据系列、折线标记、正值轴对数刻度、添加和去掉辅助网格线，以及显示图例键与边框的原生图表数据表。六个实际保存文件均通过独立 OOXML 和渲染验证，所属图表之外的幻灯片、关系和工作簿保持一致。
- PDF-E242。`pdf-33-offline-signature-validation.pdf` 与八份对照验证资料是否适用于可信时间和标明的签名修订。OpenSSL 核对 CAdES、签名及文档时间戳、完整 CRL、OCSP 回执及委托签发者。桌面区分可用、缺少可信时间、已吊销、时段不匹配和认证失败。受限范围的 CRL 和增量 CRL 仍保留为无法判定的资料。

### 第 34 批 · 线性公式、分类汇总、演示图片批处理与 PDF 密码保护

- **DOCX-E197、E198**。在公式工具内切换线性输入和专业排版。回归覆盖分式、上下标、根式、矩阵、取消零改动、保留无法无损转换的原生结构、无效输入保留草稿、切回专业排版后继续编辑，以及直接保存线性草稿。以独立编写的对照文档检查两种保存途径的 OMML 结构和 run 样式，只有 `word/document.xml` 发生改变。
- **XLSX-E204–E206**。用选区中的字段生成组汇总与总计，按标签或位置合并多个源范围。输出保留原生公式和缓存值。清理预览展示变化、可定位原单元格并保留公式。用带引号的工作表名、公式空格、占用的目标区域和数值文本作为对照，另用 Calc 独立重算五份输出。
- **PPTX-E248–E255**。选中嵌入的静态 PNG/JPEG 后，从图片工具批量旋转、手动校正倾斜、压入水印、拼接，或按原格式和指定的输出格式导出。多张用 ZIP，单张直接保存，支持自定义序号前缀。原生保存与实际桌面输出分别核验了 OOXML、图片轨迹、拼接及共享资源隔离，导出结果另外做了格式解码和原字节对照。
- **PDF-P056、P058–P062、P064、P065、E243、E244**。现有文件可按 Standard 密码解锁，区分用户和所有者，读取 RC4-128、AES-128 和 AES-256 样本及混合默认和显式加密过滤器。保护设置由当前所有者授权，另存 AES-256 副本并可控制开档密码、元数据和权限。两份输出都由 pypdf 和 Poppler 验证了页面、表单、XMP、附件及权限。当前受保护 PDF 的内容在只读模式下查看。
- `test1/__echoink_document_fixtures__` 新增 16 份主样本或对照文件。最终回归覆盖 test1 共 306 份文件、965 条原生检查和 71 条项目测试，本批 23 项在同一个已签名候选包上分段通过桌面验收。累积桌面脚本仍有旧 DOCX 用例的焦点和控件时序波动。

### 第 35 批 · 页边框与行号、透视表、图片特效、PDF 页树

- **DOCX-E130、E131、E133、E134**。`docx-35-intake-operation-ledger.docx` 有两节四页和纵横两种纸型。实际编辑、保存、关闭标签并从磁盘重开两次，分别验证页面背景、节首页边框、正文行号和按页／按节重启。两份原生输出各自与桌面保存逐字节一致，仅修改 `word/document.xml`。独立读取打印 PDF，核对页尺寸、背景、边框和四页行号。
- **XLSX-P218、P219、E209**。由 `Harbor readings!B4:E12` 生成原生透视表、缓存定义与带类型的缓存记录。核对布尔值、整数零、缺项、原始工作表和表外内容。应用保存重开后仍显示总计 102。Calc 对照包含共享值，Calc 和 openpyxl 也读回了两个实际保存产物。目标 D8 被占用时拒绝覆盖。
- **PPTX-E256–E259**。为共享图像资源上的独立图片应用阴影、软边、辉光和倒影。逐项保存到副本，关闭标签后重开，重新测量实际画布像素。独立 OOXML 对照验证已有特效、媒体关系、图片几何和其他部件保持一致。LibreOffice 复核阴影、软边与辉光，倒影由独立 DrawingML 和 mokrew 重开画面共同验收。
- **PDF-P078–P081、P089、P090、P102**。用三页 PDF 和四份损坏对照验证真实叶页顺序、继承页面框与字体资源、两个内容流的叠绘、Info 标题及作者、Parent 环和两个层级的 Count 不一致。修复间接 Contents 数组中追加文字或图片会丢失原有内容的问题。追加文字保存重开后，独立复核原有流的字节和顺序、两层图形像素及后两页画面。损坏对照均准确报错，原件保持不变。
- test1 共 322 份文件完成回归，其中四份故意损坏的 PDF 按预期拒绝。977 条原生清单测试、71 条项目回归及签名包内的 18 项桌面验收通过。桌面针对本批的可复验入口为 `MOKREW_DOCUMENT_CHECKLIST=35 node scripts/check-desktop.mjs 'release/mokrew.app'`。

### 第 36 批 · DOCX 源封装、字符排版与表单

- `docx-36` 和 `docx-37` 验证自定义正文路径、Strict 和 Transitional 命名空间、属性、关系及兼容分支。选中分支内的文字后保存并从磁盘重开，核对原始扩展、隐藏分支、未引用字节及关系。同值重复的默认内容类型保留原样，属性窗格显示诊断。冲突声明带位置拒绝。未修改的原稿保持 ZIP 字节一致。 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/)
- `docx-38` 以桌面布局核对字符边框、底纹、高亮、字距、符号、上下标、拼音、文字方向和段落断行。`docx-39` 核对日期、图片、组合框、复选框、分组、嵌套字段与有效缓存。实际插入三类控件并保存，重开后继续渲染 HTML 导入部分里的格式和表格。另在两份既有 test1 样本中验证邮件合并数据源与绑定 XML 更新。 [字符属性](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.runproperties?view=openxml-3.0.1) · [Symbol 字符映射](https://www.unicode.org/Public/MAPPINGS/VENDORS/ADOBE/symbol.txt) · [日期控件](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.sdtcontentdate?view=openxml-3.0.1)
- DOCX 新勾选 120 项，其中原生结构与解析 116 项、预览 1 项、编辑 3 项。120 个编号各有对应断言，另加 1 个共享段落 ID 的兼容分支回归。桌面在签名候选包上实际保存并重开 6 个测试文件。LibreOffice 重开并渲染 4 个新增样本的桌面保存副本。`docx-36` 的 LibreOffice 画面选中了另一兼容分支，本项按 mokrew 声明支持的命名空间和保留的源 XML 验收。
- test1 全集共 326 份，含 4 份按预期拒绝的 PDF 损坏对照。原生批次结果、截图、保存副本和文档全集结果位于 `dist/test-results/docx-source36`。

```sh
npm run build
mkdir -p dist/test-results/docx-source36/{native,desktop,screens}
node --test-reporter=tap scripts/check-docx-source.mjs ../../test_echo_code/test1 dist/test-results/docx-source36/native
MOKREW_DOCUMENT_CHECKLIST=36 MOKREW_CHECKLIST_SAVED=dist/test-results/docx-source36/desktop MOKREW_TEST_SCREENSHOTS=dist/test-results/docx-source36/screens node scripts/check-desktop.mjs 'release/mokrew.app'
```

### 第 37 批 · DOCX 字段、封装、阅读与原生对象编辑

- `docx-40-field-register.docx` 核对字段缓存、字段代码显示、文档范围重算、时间与数值格式、公式、目录、锁定字段和不能确定的旧字段。实际保存后重开保留更新后的字段及原始指令。LibreOffice 打开时会按本地时间、语言和版式重算部分统计字段，它的实时值用作独立显示对照。 [Word 字段代码](https://support.microsoft.com/en-gb/word/list-of-field-codes-in-word) · [Word 字段结果格式](https://support.microsoft.com/en-us/word/format-field-results)
- `docx-41` 系列核对模板和宏容器身份、包签名与部件完整性、关系 URI、交错部件、密码重试和另存加密副本。已编辑的 Standard 加密文档使用原密码以 Agile 封装保存。属性窗格分别显示签名完整性与证书信任状态。JPEG 通过实际选择器插入后保存，从磁盘重开并对照新增部件和原有 PNG。 [OPC 与 OOXML 标准](https://ecma-international.org/publications-and-standards/standards/ecma-376/) · [Office 加密](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offcrypto/)
- `docx-42-northbank-inspection-reader.docx` 核对阅读布局、标尺、显示选项、文字复制、无障碍标记和编辑会话。实际拖动标尺并保存，重开核对页面布局。跨格式桌面入口回归覆盖 DOCX、XLSX、PPTX 和 PDF。
- `docx-43-east-canal-shift-register.docx` 核对表格和段落排序、表格与文本互转、区域粘贴及控件插入和编辑。核对保存后的行序、表格样式、媒体和控件标记。以 `docx-44-gate-station-change-register.docx` 与已有 `docx-26`、`docx-27` 样本核对配对移动、批注范围及历史格式快照。LibreOffice 独立重开桌面保存副本，核对表格、控件与修订后的纸面。 [WordprocessingML 表格](https://learn.microsoft.com/en-us/office/open-xml/word/working-with-wordprocessingml-tables) · [WordprocessingML 修订](https://learn.microsoft.com/en-us/office/open-xml/word/how-to-accept-all-revisions-in-a-word-processing-document)
- 本批勾选 148 项，含解析 36 项、预览 13 项、编辑 46 项和验收 53 项。test1 全集 342 份，包含按预期拒绝的 2 份 Word 封装对照和 4 份 PDF 损坏对照。测试输出和编号对应关系位于 `dist/test-results/docx-source37`，阅读样本的截图和保存结果位于 `dist/test-results/docx-reader37`。

```sh
npm run build
node --test-reporter=tap scripts/check-docx-editing.mjs ../../test_echo_code/test1 dist/test-results/docx-source37/native
node --test-reporter=tap scripts/check-docx-fields.mjs ../../test_echo_code/test1 dist/test-results/docx-source37/native
node --test-reporter=tap scripts/check-docx-package.mjs ../../test_echo_code/test1 dist/test-results/docx-source37/native
for scenario in editing fields package reader; do
  MOKREW_DOCUMENT_CHECKLIST=37 MOKREW_DOCX_SCENARIO="$scenario" MOKREW_CHECKLIST_SAVED=dist/test-results/docx-source37/desktop MOKREW_TEST_SCREENSHOTS=dist/test-results/docx-source37/screens node scripts/check-desktop.mjs 'release/mokrew.app'
done
```

### 第 38 批 · DOCX 图表、目录、引用与文字编辑

- `docx-45` 在阅读和编辑器中渲染嵌入的图表。通过图表功能区重新选择范围、修改单元格数据、改名、柱形转折线并插入饼图。保存后解开图表和嵌入 XLSX，核对范围、数值缓存、工作表数据和未改的关系。LibreOffice 重开同一份 DOCX，核对新图的扇区颜色、折线和数值。 [Word 原生图表与嵌入工作簿](https://learn.microsoft.com/en-us/office/dev/add-ins/word/create-better-add-ins-for-word-with-office-open-xml) · [OOXML 图表缓存](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.charts.numberingcache?view=openxml-3.0.1)
- `docx-46` 以实际 Chromium 输入和剪贴板核对跨页选区、段落拆分与合并，以及纯文本、保留来源格式、合并目标格式、命名样式和图片粘贴。 `docx-50` 核对范围定位、格式筛选、控制标记和替换预览。保存后重开核对原生段落、媒体及样式。
- `docx-47` 核对 APA 和 MLA 的书籍及期刊引用、书目生成和锁定字段。 `docx-49` 核对隐藏的目录、索引、引证标记和重算结果。 `docx-51` 核对可点击的原生多级目录，分别验证仅更新页码与更新整个目录。 [Word 字段代码](https://support.microsoft.com/en-gb/word/list-of-field-codes-in-word)
- `docx-48` 系列核对主从文档、框架、嵌入和外链对象、兼容预处理后的 XSD 检查与导入损坏部件的保留。检查器使用本地标准模式，结果按来源部件定位。损坏的导入部件和引用它的原始包关系随其他编辑保留。 [ECMA-376 模式](https://ecma-international.org/publications-and-standards/standards/ecma-376/)
- 本批勾选 58 项，含解析 10 项、预览 1 项、编辑 34 项、验收 13 项。test1 全集 356 份，验收编号、原生测试、桌面记录、保存副本和独立渲染位于 `dist/test-results/docx-source38`。

```sh
npm run build
for scenario in chart auxiliary bibliography reference-entries heading-contents; do
  node --test-reporter=tap "scripts/check-docx-$scenario.mjs" ../../test_echo_code/test1 "dist/test-results/docx-source38/native/$scenario"
done
for scenario in chart input bibliography auxiliary references contents find; do
  MOKREW_DOCUMENT_CHECKLIST=38 MOKREW_DOCX_SCENARIO="$scenario" MOKREW_CHECKLIST_SAVED=dist/test-results/docx-source38/desktop MOKREW_TEST_SCREENSHOTS=dist/test-results/docx-source38/screens node scripts/check-desktop.mjs 'release/mokrew.app'
done
```

### 第 39 批 · DOCX SmartArt、东亚排版与审阅

- `docx-55` 打开原生 SmartArt 的布局、样式和上次成功生成的图形，按来源关联重写陈旧的后备文字。追加流程节点时，逻辑节点、过渡节点、呈现关系和后备图同步保存。核对主题色调和原生图形坐标，LibreOffice 独立重开核对第四个节点及背景箭头。追加节点已验收的布局为标准横向流程。 [SmartArt 数据模型与后备图](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/c36c1152-3aec-45e5-8f16-936da2678e5d) · [DrawingML 色调](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.tint?view=openxml-3.0.1)
- `docx-52` 核对图表、图片和表格的原生题注、题注引用及带链接的脚注转尾注。 `docx-56` 和 `docx-57` 核对文件大小、编号层级、语言、宏按钮显示文字和按明确用户资料计算的字段缓存。宏按钮的原生指令保留。
- `docx-53` 核对竖排网格、拼音、符号、首字下沉、输入法结束与取消、格式刷和缺失字体。 `docx-58` 核对全键盘打开、编辑和保存，并保留撤销前的选区与重做后的光标。
- `docx-54` 组核对隐含批注和修订、自定义属性、受保护文档的可编辑范围和选中的旧嵌入对象移除。保存后重开并检查原始 XML、命名空间、配对范围和共用部件。
- 本批勾选 32 项，含解析 2 项、预览 3 项、编辑 20 项、验收 7 项。test1 全集 365 份。验收编号、原生测试、保存副本和独立渲染位于 `dist/test-results/docx-source39`。

```sh
npm run build
for scenario in diagram caption-notes field-context field-profile; do
  node --test-reporter=tap "scripts/check-docx-$scenario.mjs" ../../test_echo_code/test1 "dist/test-results/docx-source39/native/$scenario"
done
node --test-reporter=tap scripts/check-docx-inspection.mjs ../../test_echo_code/test1/__echoink_document_fixtures__/docx dist/test-results/docx-source39/native/inspection
for scenario in diagram annotations typography inspection fieldcontext fieldprofile history; do
  MOKREW_DOCUMENT_CHECKLIST=39 MOKREW_DOCX_SCENARIO="$scenario" MOKREW_CHECKLIST_SAVED=dist/test-results/docx-source39/desktop MOKREW_TEST_SCREENSHOTS=dist/test-results/docx-source39/screens node scripts/check-desktop.mjs 'release/mokrew.app'
done
```

### 第 40 批 · DOCX 邮件合并、打印与版本恢复

- `docx-65` 使用明确选择的本地收件人文件，验收筛选、映射、跳记录字段、逐位预览、合并原生 DOCX、分别生成每位收件人的文件、打印、邮件摘要与信封。已在签名包实际重开合并副本、单封和信封，保护对照须拒绝写入。邮件摘要使用本地预览。 [Word 邮件合并](https://support.microsoft.com/en-us/word/use-mail-merge-for-bulk-email-letters-labels-and-envelopes)
- `docx-63` 在签名包内编辑正文并保存，从磁盘重开后实测选页、倒序、当页预览、多页拼版、批注与修订、原生背景图。实际导出的 PDF 具有 1、3、4 三个页标签和一纵两横三张纸，PNG 取样验证背景图和方向。当前测试主机暂无打印队列，已核对本机打印机设定和参数传递的代码路径，实体输出条目仍待验收。 [Electron 打印参数](https://www.electronjs.org/docs/latest/api/web-contents#contentsprintoptions-callback)
- `docx-61` 核对上一次保存恢复、实际文件与共享来源版本、同路径冲突对比、含原生批注的副本、写入失败和并发冲突后继续编辑。 `docx-60` 核对双视图、同名文件的独立草稿和阅读位置、延迟响应及切换时原生保存。
- `docx-59` 核对交互字段及原生结果缓存。 `docx-62` 核对字面位移后的实际坐标及 PRIVATE 字段源数据。 `docx-64` 核对系统拼写建议与独立语言的原生自动校正。 `docx-66` 通过真实中英阿混排 PDF 对照行数与双向顺序。
- 本批勾选 48 项，含解析 1 项、编辑 28 项、验收 19 项。test1 全集 377 份。签名应用、原生往返、桌面截图、打印产物和逐项编号位于 `dist/test-results/docx-source40`；当前发行应用位于 `release/mokrew.app`。

```sh
npm run build
for scenario in print interactive-fields field-directives mail-merge; do
  node --test-reporter=tap "scripts/check-docx-$scenario.mjs" ../../test_echo_code/test1 "dist/test-results/docx-source40/native/$scenario"
done
node --test-reporter=tap scripts/check-docx-versions.mjs ../../test_echo_code/test1/__echoink_document_fixtures__/docx dist/test-results/docx-source40/native/versions
for scenario in print versions paired proofing interactive directives trilingual mailmerge; do
  MOKREW_DOCUMENT_CHECKLIST=40 MOKREW_DOCX_SCENARIO="$scenario" MOKREW_CHECKLIST_SAVED=dist/test-results/docx-source40/desktop MOKREW_TEST_SCREENSHOTS=dist/test-results/docx-source40/screens node scripts/check-desktop.mjs 'release/mokrew.app'
done
```

### 第 41 批 · DOCX 文本框、图层、控件与兼容转换

- `docx-71` 核对横向原生文本框链、页内边距与原生竖排。通过实际功能区插入文本框，直接修改内容，然后把第二个空框链接为续排。核对保存的正文只有一份源文字，mokrew 重开显示续排，LibreOffice 单页独立渲染保留文字与方向。 [Word 文本框及续接模型](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/bddd410e-b5a3-4af0-b5ac-96074a6d25e8)
- `docx-67` 核对 Strict 与 Transitional 的实际转换，写出后重开验证几何和关系，并给不兼容旧式绘图定位。 `docx-69` 核对继承的首页与奇偶页页眉。 `docx-70`、`docx-75` 核对旧式后备、OLE、墨迹及绘图组的实际像素、子坐标、旋转翻转和原生字节保留。
- `docx-68`、`docx-73` 和 `docx-77` 核对三栏浮动表、稿纸网格、相邻表边、主题配色和字体、编辑与局部移除页眉水印。
- `docx-72`、`docx-74` 核对明确选取的本地字段来源和查询结果。 `docx-76` 验收映射面板、设计模式和受保护表单里的准许项。 `docx-78` 验收标准和旧版收件人选中记录。上述场景均实际写出并重开原生 DOCX。
- 本批勾选 32 项，含解析 10 项、预览 2 项、编辑 13 项、验收 7 项。test1 全集 396 份，包含原生编辑保护的预期拒绝场景。证据及编号位于 `dist/test-results/docx-source41`。

```sh
npm run build
for scenario in textboxes conformance headers legacyMedia geometry gridTable tableBorders themes watermark linkedFields database controls recipient; do
  MOKREW_DOCUMENT_CHECKLIST=41 MOKREW_DOCX_SCENARIO="$scenario" MOKREW_CHECKLIST_SAVED=dist/test-results/docx-source41/desktop MOKREW_TEST_SCREENSHOTS=dist/test-results/docx-source41/screens node scripts/check-desktop.mjs 'release/mokrew.app'
done
```

### 第 42 批 · DOCX 草稿恢复、新建文档、选择范围与旧版布局

- test1 的 `docx-61` 与 `docx-84` 核对保存报错如何保留草稿、磁盘更新后如何另存、源修订不匹配时如何恢复副本，以及关闭未保存文件时如何选择处理。重开每个原生副本验证其内容。非相邻正文复制核对每段格式和选区边界。
- `docx-79` 验证目录和正文从临时页序更新到最终页码，并从保存文件重开。`docx-80` 与 `docx-82` 核对旧版排版标记、VML 相对定位和环绕、旧距离词法及模板关系。`docx-54` 验证原生编辑区间及实际限制。
- `docx-81` 验证选区词数与批注锚点。`docx-83` 通过真实功能区插入、替换并重开原生封面，同时验证 Agent 命令与桌面使用同一原生修改入口。`docx-76` 验证受保护文档的命令面板。
- `docx-86` 从文件树新建，保存第一段后验证旧文件描述符仍读出完整旧包，磁盘路径读出完整新包。mokrew 和 LibreOffice 分别渲染重开结果。`docx-88` 以本地隔离的测试提供方验收选区校对、对照翻译和原生修订。
- `docx-40` 的外部重开结果保留了更新后的页码、引用、脚注和表单文本。旧式复选框和下拉字段的结果区为空，状态栏提示字体缺失。
- 本批新增勾选 26 项。独立签名桌面场景保存并重开，test1 407 份文件和 977 项原生回归全部通过。

### 第 43 批 · DOCX Story、形状变换、绘图、嵌入和系统打印

- `docx-85` 核对过渡格式的旧批注和修订、加密提示、字体度量、艺术页边框资源、字段缓存和旧编号。编辑正文并重开，保留隔离的原始来源部件。
- `docx-87` 核对 OLE 附件名、原始字节和可替换的后备图。`docx-90` 核对正文、页眉页脚、注释、批注与文本框各自的 Story，以及段落和运行的独立竖排。`docx-91` 保留审阅者和人员来源部件。
- `docx-92` 用 ECMA 预设形状和自定义几何核对可调节手柄与路径。比较 75%、100% 和 135% 时选区、线条、图形的位置，保存重开后核对原始形状 XML。
- `docx-93` 通过实际画笔绘制、撤销一笔，核对已保存的原生 InkML 与重开的笔划，另对照连续正文的演示页序。`docx-94` 提升和降低 SmartArt 子树，重开文档校对节点、连接线和编辑顺序。
- `docx-63` 发往临时 macOS IPP 测试队列的两份输出各有四页。驱动实际接收了 3 份逐份长边双面，以及 2 份非逐份单面。保存后的源文档、完整 PDF 假脱机输出及 IPP 属性随本批验收记录保存。测试完成后移除了临时打印机。
- 本批新增勾选 21 项。test1 414 份文件和 977 项原生回归全部通过。

### 第 44 批 · DOCX 组合、WordArt、矢量图标与艺术页边框

- `docx-95` 核对源视图模式、普通隐藏和网页隐藏文字。Strict 与 Transitional 的长度、百分比、十六进制和布尔值使用实际原生模型解析，错误词法带有原始来源诊断。
- `docx-96` 核对图标库和本地 SVG，原始矢量数据及独立 PNG 后备图随 DOCX 保存。`docx-97` 组合、拆分原生形状与裁剪图片，核对重开后的对象尺寸、坐标、方向和裁剪。`docx-98` 验收可二次编辑的原生 WordArt，LibreOffice 独立重开原生弯曲文字。
- `docx-99` 在 Strict 与 Transitional 中验证苹果、棕榈和波线边框。对照 ECMA 附录 F 的 165 种样式和每种八张原始 PNG，核对画面实际采用的资产哈希。`palmsColor` 和 `waveline` 分别映射归档中的 `palmsColo` 和 `waveLine`。写改正文保留源页边框 XML，关闭后重开仍显示。 [ECMA-376 第 1 部分附录 F](https://ecma-international.org/publications-and-standards/standards/ecma-376/)
- 本批新增勾选 7 项。test1 的 422 份文件和 977 项原生回归通过。

### 第 45 批 · DOCX `PRINT` 域与官方模式元素索引

- `docx-101` 比较带 `PRINT` 域与去掉该域的成对文档。正文显示、普通 PDF 的字串与像素完全一致。原生保存重开保留原指令、顺序和区域标识。软件仅展示留存指令。设备专用指令维持原文，常规打印不会执行这些指令。 [ECMA-376 第 1 部分 §17.16.5.46](https://ecma-international.org/publications-and-standards/standards/ecma-376/)
- [官方 XSD 声明索引](../../design/docx-xsd-coverage.md) 从 WordprocessingML、相关共享图形和 OPC 根遍历官方 Strict、Transitional 和 OPC 模式。逐条映射 4,888 个元素声明位置，重新生成的索引与提交内容逐字节一致。属性项的实际表现仍按观察证据扩充。
- 本批新增勾选 2 项。test1 的 424 份文件和 977 项原生回归通过。
- 本机 Microsoft Word 16.115.3 实际重开原生保存的表格和现代批注样本。核对三张表的行列及边框、已保存单元格内容、批注锚点、作者、回复与已解决状态。原件与 Word 读取副本的 SHA-256 一致。结果记录在 `dist/test-results/docx-source45/interop-word/DOCX-V011-V013-witness.md`。 [Microsoft Word for Mac 官方下载目录](https://learn.microsoft.com/en-gb/officeupdates/update-history-office-for-mac)

### 第 46 批 · DOCX 源 XML 属性检查

- `docx-102` 实际打开部件属性检查，读取限定名、重复元素位置、行列、解码值和原始词法。核对 UTF-16LE 和 UTF-16BE 的选择和长属性完整值。修改正文并原生保存，关闭后重开显示对应新版本，未修改关系部件与源样本逐字节一致。
- `docx-95` 的 Strict 错误词法样本展示所选部件的 XSD 错误位置。索引记录了 255 个具体功能观察点及 2,398 个源属性观察点。原生写回重写一份 XML 部件时可能规范化引号与实体拼写，源检查器展示当前保存版本的实际原文。 [DOCX 源属性索引](../../design/docx-xsd-coverage.md)
- `docx-29` 在本批正式签名应用中插入新段落、保存并从磁盘重开。用 macOS 旁白导航读出第二页标题、跨页表格及脚注，也实际遍历了禁用的校对语言按钮和可用的缺失字体按钮。保存的原生文件和四张系统字幕记录位于 `dist/test-results/docx-source46/interop-voiceover/`。验收结束后恢复临时旁白设置。 [Apple 旁白导航](https://support.apple.com/guide/voiceover/cpvokys08/mac)
- test1 的 425 份文件、977 项原生回归和 71 项项目测试通过。DOCX 清单 755 项已全部验收。

### 第 47 批 · XLSX 封装、工作簿样式与标准函数

- `xlsx-36` 在签名应用中打开 Strict、Transitional、模板及报表宏容器。实测部件、内容类型、关系目标和物理分片。打开损坏对照会显示对应的部件诊断。原样另存逐字节一致，原生编辑保存后重新打开显示更新的行列。
- `xlsx-40` 和 `xlsx-41` 含 156 个可见单元格算例，覆盖 49 个函数。桌面更改输入、重新计算、保存和从磁盘重开，并核对保存后的原生公式与缓存，包括双字节位置、全半角宽度及共享和内联注音。
- `xlsx-48` 核对命名样式、行列与单元格继承、填充图案与渐变、对角线、主题字体、色调和索引色。桌面修改选区字体、对齐、边框、自动换行、锁定、格式刷、规则样式及交替行色。原生保存后重开核对样式、规则和未涉及部件的字节。
- 本批新增验收 127 项。test1 的 430 份文件、977 项原生回归和 71 项项目测试通过。签名候选应用的桌面和原生证据位于 `dist/test-results/xlsx-batch47`。 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/)

### 第 48 批 · XLSX 加密与兼容、工作簿结构、公式和打印

- `xlsx-37` 验证 Standard 和 Agile 两种加密的错码重试、保存和从磁盘重开。签名台账区分完整性、证书信任和被修改的关系摘要。
- `xlsx-38` 在活动兼容分支中编辑单元格并保存重开，核对未选分支、换行和保留属性原始字节。`xlsx-39` 核对 Strict、Transitional 官方模式以及含错误工作表时的部件诊断和保护状态。 [ECMA-376 第 1、3、4 部分](https://ecma-international.org/publications-and-standards/standards/ecma-376/)
- `xlsx-42` 验证固定数组的多格结果和下游公式重算。`xlsx-43` 验证贝塞尔函数、单位转换和金融函数。`xlsx-44`、`xlsx-45` 验证普通和特殊工作表、自定义视图、日期值、富文本、链接及单元格图像。
- `xlsx-49` 核对非连续打印区、手动分页、重复行列、纸张、边距和三组原生页眉页脚。打印按当前表、整本或选区生成纸面，黑白 PDF 保留可搜索的表格文字。设置另存并重开后重新显示纸面，原打印机配置部件保持字节一致。
- 本批新增验收 111 项。test1 的 446 份文件、977 项原生回归和 71 项项目测试通过。签名候选应用的逐项证据位于 `dist/test-results/xlsx-batch48`。

### 第 49 批 · XLSX 工作台、预设样式、修订与分页

- `xlsx-46` 和 `xlsx-47` 验证工作台布局、完整的单元格格式对话框、网格选择、编辑流程与保存重开。另有未保存草稿和磁盘更新样本。
- `xlsx-49` 在桌面验证打印预览的工作表和选区范围、横向分段、原生分页符写回及重开。打印 PDF 的文字、页数和工作表标识在独立文档会话核对。
- `xlsx-50` 缩窄列后出现 `####`，扩大列宽并保存可恢复原数值显示。`xlsx-51` 验证 ECMA-376 的 63 种单元格样式与 144 种内置表格及透视表样式。桌面验证实际颜色、内置与自定义条纹、透视表标题及汇总，以及应用三种内置样式后重开的显示。
- `xlsx-52` 核对 `CELL`、`INFO` 和 `HYPERLINK` 返回值、缓存与本地链接确认。`xlsx-53` 核对保护中的允许编辑区域、撤销以及受保护文件保存重开。`xlsx-55` 验证共享修订的用户和工作表关系、历史筛选及原始修订日志随文件保存。
- 已签名桌面应用通过 66 个新增条目和已有打印回归。455 个 test1 样本、977 个原生回归与 71 个项目测试通过。逐项证据见 `dist/test-results/xlsx-batch49/verified-ids.json`。

### 第 50 批 · XLSX 剪贴板、批注、透视表与纸面导航

- `xlsx-46` 的并排阅读验证独立视图、工作表对照和原生分窗保存。`xlsx-57` 系列核对日期与数字录入、区域选择、原生剪贴板、粘贴选项与填充系列，保存重开后按单元格检查值、公式、格式与隐藏行。
- `xlsx-56` 核对传统备注和线程批注的渲染、回复、处理与保存。`xlsx-58` 使用实际透视报表计算 `GETPIVOTDATA`。`xlsx-61` 验证三种透视布局、筛选字段、分组、计算项及共享缓存依赖。
- `xlsx-54` 按官方模式逐属性查看原 XML。`xlsx-59` 解析原生对象和连接，并核对实际绘制的静态图像及源部件保存。`xlsx-62` 增加 24 类标准 SpreadsheetML 部件的实例索引。测试确认原生单元格编辑移除失效的计算链时，文件写入相应重算声明。
- `xlsx-60` 核对 VML 与 DrawingML 页眉页脚图片、纸面适宽和整页双模式、当前页与网格之间的定位，以及选区 PNG 的像素和保存重开。
- 已签名应用通过 56 个新增条目，466 份 test1 文件与 977 项原生回归通过。项目测试中 70 项首轮通过，Agent 中断重启的测试单独复验通过。逐项证据见 `dist/test-results/xlsx-batch50/verified-ids.json`。

### 第 51 批 · XLSX 分页线、跨工作簿粘贴与定义名称

- `xlsx-60` 同时显示手工和自动分页线。桌面用指针移动行、列分页线，原生 XML 保存后独立重开。
- `xlsx-63` 验证 PivotChart 报表来源、切片器缓存及时间线范围，包含画布像素和写回核对。`xlsx-64` 核对无引用资源清理预览和从检查点恢复独立副本。
- `xlsx-65` 双向复制 1900 与 1904 日期系统的单元格，核对时分秒、样式和两个独立文件。`xlsx-66` 核对计算链状态、循环迭代参数、局部与全局名称、共享字符串，以及插入行后跨表公式和重算缓存。
- `xlsx-67` 读取兼容函数、来源及保护、协作表单和无障碍描述，保存重新打开后核对源关联。
- 已签名应用通过 28 个新增条目，471 份 test1 样本和 977 项原生回归通过。项目测试中 70 项首轮通过，另一项 Agent 中断重启测试单独复验通过。逐项证据见 `dist/test-results/xlsx-batch51/verified-ids.json`。

### 第 52 批 · XLSX 数据批量编辑、数组公式与纸面校验

- `xlsx-68` 核对剪切移动后工作簿、名称和其他工作表的公式指向。`xlsx-69` 验证动态数组的生成、扩展、阻塞和错误定位。`xlsx-72` 验证查找替换的实际作用范围，`xlsx-75` 验证填充预览及写回。
- `xlsx-70` 核对外部数据和易变计算的缓存状态，`xlsx-71` 核对透视分组显示和原生图表关联，`xlsx-73` 检查分析来源及工作簿数据模型。
- `xlsx-60` 核对连续、单页和最终导出内容，导出的 PDF 逐页校验纵横纸张混排。
- 已签名应用通过 50 个新增条目，478 份 test1 样本、977 项原生回归和 71 项项目测试通过。逐项证据见 `dist/test-results/xlsx-batch52/verified-ids.json`。

### 第 53 批 · XLSX 图表创建、公式闭包和原生数据导入

- `xlsx-74` 实际创建并绘制七种原生图表，包含独立的数值散点轴和排除总计行的透视图。`xlsx-80` 核对图表进入视口才绘制、离开后停止排队，以及原始锚点保存。
- `xlsx-76` 核对 LET、LAMBDA、MAP、BYROW、BYCOL 的词法作用域和数组写回。`xlsx-77` 以 GB18030 CSV 验证分隔符、引号、列类型和导入位置，保留工作簿原有外部链接状态。
- `xlsx-78` 检查完整粘贴后的值、公式、格式、验证、传统备注、批注及合并状态。`xlsx-56` 在可见网格创建传统备注并重开验证。
- 已签名应用通过 24 个新增条目，483 份 test1 样本和 977 项原生回归通过。项目测试中 70 项首轮通过，Agent 中断重启测试单独复验通过。逐项证据见 `dist/test-results/xlsx-batch53/verified-ids.json`。

### 第 54 批 · XLSX 结构化表、图表、XML 和编辑恢复

- `xlsx-86` 从无表头区域创建表，调整数据边界、加入表头与汇总、重命名列并计算整列。另存重开确认表部件、结构化引用、过滤区和缓存，再转为普通区域，核对公式改为单元格引用并保留数值。
- `xlsx-79` 检查函数参数提示、不同引用颜色和 R1C1。`xlsx-81` 从带有类型限制的 XML 映射导入，确认原生格值和重新导出的 XML。
- `xlsx-84` 实际插入雷达、股价与组合图，转换图表类型，在分类轴与日期轴之间切换，创建趋势线并绘制方程。
- `xlsx-46` 检查宽窄 Dock 下工具与表格都能操作，以及深色模式下原生填充色。`xlsx-47` 用操作系统写入失败与并发冲突验证原件、可编辑草稿与重开。
- 已签名应用通过 27 个新增条目，487 份 test1 样本、977 项原生基线和 71 项项目测试通过。逐项证据见 `dist/test-results/xlsx-batch54/verified-ids.json`。

### 第 55 批 · XLSX 工作表操作、筛选、坐标轴和兼容性

- `xlsx-85` 核对新增、复制、删除、重命名、移动及染色工作表。表内行列结构、可展开分组、DrawingML 锚点及公式错误引用均在原生保存后重开。
- `xlsx-87` 核对更换、刷新本地外链及保留历史缓存，包含原生查询表范围。`xlsx-88` 核对次轴、范围、图例、数据标签、误差线和重开后的图表像素。
- `xlsx-89` 验证单列及多列排序写回，核对排序优先级、移动公式和格式，读取五种原生筛选条件，并清除按颜色施加的筛选而保留原有的手工隐藏。
- `xlsx-90` 用 Strict 与 Transitional 原生样本核对日期及旧式存储属性。`xlsx-79` 与 `xlsx-80` 分别从两个目录以同名打开，执行键盘打开、编辑和保存，核对选区、缩放、草稿和图表过期回调。
- 已签名应用通过 47 个新增条目，494 份 test1 样本、977 项原生基线和 71 项项目测试通过。修复公式栏覆盖弹出菜单后，用最终签名应用重验完整工作表流程及公式提示。逐项证据见 `dist/test-results/xlsx-batch55/verified-ids.json`。

### 第 56 批 · XLSX 绘图结构、名称管理和缓存诊断

- `xlsx-91` 核对三种绘图锚点、坐标和移动模式，嵌套图形、图层顺序、图表结构、裁切像素、替代文字和工作表内迷你图。保存重开后复核锚点及关联部件。
- `xlsx-92` 验证工作表背景、分组拆分以及从指定工作表汇整数据。`xlsx-94` 核对外链、网络函数和行情函数缓存，以及公式中未运行分支的状态。
- `xlsx-95` 用两个损坏的格级样式索引验证回退及可见标记，编辑相邻值后重开。`xlsx-98` 验证新建名称、移动及删除作用域、名称引用重算和对选定列执行自动求和。
- 已签名应用通过 32 个新增条目，499 份 test1 样本、977 项原生基线和 71 项项目测试通过。逐项证据见 `dist/test-results/xlsx-batch56/verified-ids.json`。

### 第 57 批 · XLSX 图片、范围操作和模拟分析

- `xlsx-93` 核对批量移动条件格式和数据验证后的原生规则。 `xlsx-103` 核对插入、删除时定向移动单元格，连带重写受影响的结构化引用。
- `xlsx-97` 验证格内及浮动图片、替代文字、换图及锚点。 `xlsx-102` 验证新建、换型迷你图和经典图表的稀疏系列缓存。
- `xlsx-100` 验证场景切换、单变量和双变量数据表、单变量求解预览与应用。 `xlsx-101` 验证本地授权表单导出及映射、查询设置、目标范围和可独立打开的选区工作簿。
- `xlsx-99` 核对 159 种扩展函数的原式保留及求值能力，其中 78 种用独立结果对照，81 种核对原缓存保留。
- 签名应用通过 25 个新增条目。507 份 test1 样本、977 项原生基线和 71 项项目测试通过。逐项证据见 `dist/test-results/xlsx-batch57/verified-ids.json`。

### 第 58 批 · XLSX 跨文件工作表、公式组和原生控件

- `xlsx-104` 用来源和目标两份文档验证跨文件复制后原生表格、公式、样式、图片和备注。 `xlsx-105` 核对公式逐步求值和循环计算参数。 `xlsx-109` 验证共享公式移位和固定数组源范围保存重开。
- `xlsx-106` 核对原生几何形状、文本框和 WordArt。 `xlsx-107` 核对复选框的原生控制及返回单元格。
- `xlsx-108` 核对工作表对照、按原精度固定公式结果、货币格式与数字录入。 外部阅读器已验证数据验证和备注。
- 签名应用通过 16 个新增条目。516 份 test1 样本、977 项原生基线和 71 项项目测试通过。逐项证据见 `dist/test-results/xlsx-batch58/verified-ids.json`。

### 第 59 批 · XLSX 数据透视、公式引用和实际旁白

- `xlsx-110` 核对 Strict 与 Transitional 元素的限定名称、上下文和源码位置。 `xlsx-112` 验证剪切后相对引用、合并跨度和图表等对象的恢复。 `xlsx-113` 验证复合修订标识，以及同文件的另一会话保存后的冲突状态。
- `xlsx-111` 验证外部与内部链接、嵌入附件及原始字节。 `xlsx-116` 验证跨表相机对象随源区域更新重绘。 `xlsx-120` 验证图表移入独立工作表，保留原图表源。
- `xlsx-117`、`xlsx-119` 和 `xlsx-121` 分别验证透视字段、共享缓存、日期分组及与透视表连接的原生切片器。 `xlsx-118` 核对两种财务扩展函数的参数错误和值。
- 签名应用通过 17 个新增条目。macOS 旁白读出重开后的 A4 文字和重新计算控件，见 `dist/test-results/xlsx-batch59/voiceover/verification.json`。526 份 test1 样本、977 项原生基线和 71 项项目测试全部通过。逐项证据见 `dist/test-results/xlsx-batch59/verified-ids.json`。

### 第 60 批 · XLSX 选区拼写、规划求解及工作簿互操作

- `xlsx-121` 验证透视筛选与原生时间线联动，保留未连接的报表。 `xlsx-122` 验证可刷新原生图表看板。 `xlsx-123` 用带整数约束的模型核对规划求解、候选预览、显式采用和原生保存。
- `xlsx-125` 使用真实本地工作表事实和层级核对七种 CUBE 函数。由于 ECMA 示例未附依赖的数据，本批使用独立事实对照。 `xlsx-127` 验证本地 RTD 数据变化、数组以及依赖公式重算。 `xlsx-128` 验证拼写范围和系统词典的编辑结果。
- Excel 16.115.3 重开了日期和精度、结构编辑、图表、打印标题四类样本。另一个阅读器与 Excel 重开同一份原生数据验证文件。六页打印重复标题经过 Excel 导出的本地 PDF 验证。
- 签名应用通过 20 个新增条目。536 份 test1 样本、977 项原生基线和 71 项项目测试通过。逐项证据见 `dist/test-results/xlsx-batch60/verified-ids.json`。

### 第 61 批 · XLSX 动态数组互操作与扩展函数版本

- `xlsx-129` 验证数组溢出受阻和依赖公式的错误传播。签名应用通过原生 AST 保存并重开，源公式和依赖公式均显示 `#SPILL!`，可定位占用单元格。Excel 16.115.3 直接打开 SHA-256 相同的文件，显示对应的 `#溢出!`。原生测试分别验证自动和手动计算、重开后无编辑保存，以及清空阻挡单元格后恢复溢出值。
- `xlsx-99` 验证 159 个扩展函数的公开版本资料和原生往返。用 50 份 Microsoft 规范档案核对六个未公布最低 Excel 版本的函数，扩展信息面板显示「未公开」，清册记录最早可查的规范版本。
- 签名应用通过最后两个清单条目，XLSX 清单共 1,129 项通过。537 份 test1 样本、977 项原生基线和 71 项项目测试通过。逐项证据见 `dist/test-results/xlsx-batch61/verified-ids.json`。

### 第 62 批 · PPTX 封装、母版、对象绘制与切换

- `pptx-36` 至 `pptx-39` 覆盖原生封装定位、Strict 与 Transitional、兼容分支、部件分片、签名覆盖和 Standard／Agile 加密。受保护文件分别验证输错密码重试、原生保存再解锁，以及创建受保护副本。
- `pptx-40` 验证占位符和母版继承、独立配色、渐变背景以及原生尺寸和背景编辑。 `pptx-43` 与 `pptx-44` 分别检查自定义路径、连接端点、线型、填充和层叠绘制，以及合并表格和相邻边框。
- `pptx-47` 验证原生切换时长、方向、嵌入声音关系及换页设置。桌面应用预览改后的切换，把切换写回指定页，保存重开后恢复计时、Morph 选项和兼容回退。
- 签名应用验收 156 个新增条目。Impress 打开同一批严格格式、母版、形状、切换四份保存文件。553 份 test1 样本、977 项原生基线和 71 项项目测试通过。逐项证据见 `dist/test-results/pptx-batch62/verified-ids.json`。

### 第 63 批 · PPTX 原生时间轴、文字排版、备注与文稿历史

- `pptx-48` 有 25 页，覆盖 ECMA-376 §19.5 的 97 个节点类型。逐页核对实际渲染，并用可搜索的时间轴检查器验证重名节点的结构上下文。保存改后的换页计时后重开，原时间轴、图表关系和媒体资源均保留。
- 用同一份文稿复现内嵌视频封面可见但播放失败。签名包使用原生媒体资源的 Blob URL，实测视频播放。配套 WAV 验证切换声音的原生写回、跨页循环和按指定页停止。
- `pptx-42` 验证备注与讲义母版、日期、页码和页脚占位符，以及讲义每张张数。 `pptx-45` 验证文字方向、分栏、自适应、裁切和原生写回。
- 用 `pptx-36`、`pptx-37` 和 `pptx-39` 验证未激活兼容分支原字节、原生自定义属性、编辑前历史副本、签名移除的待保存状态与撤销。Impress 重开了四份原生保存文件。
- 签名应用验收 137 个新增条目。558 份 test1 样本、977 项原生基线和 71 项项目测试通过。逐项证据见 `dist/test-results/pptx-batch63/verified-ids.json`。

### 第 64 批 · PPTX 包清册、打印、批注、字体、公式与媒体

- 用样本打开 Strict、Transitional 和 OPC 部件，检查原生关系及属性的来源位置，实际写回背景后保存重开。部件清册覆盖 13 个标准角色，关系清册收录 97 个 URI，并检查有效引用和无效引用。
- `pptx-41` 验证发布设置、同步及标签。`pptx-42` 验证讲义、备注、提纲、色彩模式及带隐藏页的范围打印。`pptx-54` 验证母版主题、配色和字体替换的画面与保存结果。
- `pptx-46` 和 `pptx-50` 用普通 SFNT、EOT、异或封装及真实 MTX 压缩样本核对字体度量与画面。`pptx-49` 验证原生 Office Math 渲染、插入及修改分式等子表达式。
- `pptx-52` 验证批注筛选、定位、增删、回复、解决及重开。在外部阅读器中复验合并表格和批注锚点。`pptx-55` 验证音视频插入、更换、封面、音量、剪裁、循环、字幕，并实测自动播放、暂停及继续播放。
- 签名应用验收 65 个新增条目。567 份 test1 样本、977 项原生基线和 71 项项目测试通过。逐项证据见 `dist/test-results/pptx-batch64/verified-ids.json`。

### 第 65 批 · PPTX 动画、编辑工作台及兼容对象

- `pptx-58` 整体检验动画窗格。新增和编辑进入、强调、退出、动作路径和按段构建，保存重开后实测触发、并行和顺序播放，并核对重复与加减速的原生属性。
- 用同名文件、竞争写入、写权限失败、焦点切换和输入法检查原生编辑事务。用 `pptx-61` 检查新文稿、另存、展宽和窄 Dock 控件、画布适配与全屏阅读。
- `pptx-56`、`pptx-57` 检查原生背景、动态页码、页脚、纸面和备注导出。`pptx-60`、`pptx-63` 检查图示模型、后备绘制和旧式 VML/控件保留。
- `pptx-51`、`pptx-59` 验证附件、兼容对象和媒体封面，区分不支持的文件类型、无法解码、媒体缺失和原生可播放。`pptx-43` 实测编辑调整手柄。
- 签名应用验收 92 个新增条目。575 份 test1 样本、977 项原生基线和 71 项项目测试通过。逐项证据见 `dist/test-results/pptx-batch65/verified-ids.json`。

### 第 66 批 · PPTX 放映、墨迹、图示和形状路径

- `pptx-57` 使用独立演讲者窗和实际选定的系统显示器验收当前页、下一页、演讲备注、计时和原生排练时间。 `pptx-68` 检查 InkML 原有笔色，以及保存重开后的笔、橡皮和放映临时墨迹取舍。
- `pptx-58` 实测从画布截取选区、叠加文字和图形、像素化、撤销、系统 OCR 及独立 PNG 导出。将同一张图片插入原生幻灯片，保存重开后比对 PNG 字节并重跑 OCR。
- `pptx-64` 至 `pptx-67`、`pptx-72` 检查自由曲线、形状布尔运算、可编辑 SmartArt 节点、布局调色、拆分及重建。 `pptx-43` 检查连接线端点和原生锚点。
- `pptx-05` 和 `pptx-52` 验证删除页后更新自定义放映与复制页后保留可解析的新关系。另验收独立查看窗、键盘流程、深色界面中的画布配色、纯图片演示和 160 页文档的实际异常定位。
- 签名应用验收 47 个新增条目。586 份冻结于本批的 test1 样本、977 项原生基线和 71 项项目测试通过。Impress 重开了墨迹、截图、形状和图示四份保存文件。逐项证据见 `dist/test-results/pptx-batch66/verified-ids.json`。

### 第 67 批 · PPTX 文字和图形效果、兼容对象及实际输出

- `pptx-71` 和 `pptx-79` 检查过渡放映属性、历史视图、关系别名、图表次轴与样式。扩展图表保留原生分支和数据，读取其类型并绘制文档自带的后备图表。
- `pptx-73` 至 `pptx-77` 校对实绘填充、发光、倒影、三维投影、文字溢出、母版切换和层叠顺序。 `pptx-82` 的 186 种预设核对了 ECMA-376 Annex H 及实际像素。 `pptx-84` 验证数值 VML 路径明确指定的两级组裁切，并比对普通 DrawingML 组中的越界子对象。
- `pptx-80` 检查逐页导图及选中图片的背景处理和压缩。 `pptx-81` 验证原生三维模型、源资源下载和保存后的静态后备图。 `pptx-83` 按实际授权和选择导出依赖压缩包，包含可分发字体的授权正文。
- `pptx-52` 检查阅读顺序、装饰标记、备注与批注分开显示、鼠标动作、拼写和所选文本翻译。翻译用回环测试服务，核对实际发送的选区。刻意中断缩略图资源与快速翻页的测试确认单页能重试、过期绘制会取消。
- `pptx-78` 实测旁白开始延迟、音频裁剪和自动换页，验证媒体替换后共享资源仍可打开。独立工具核对导出 WebM 的四帧、逐帧时长和总时长。 `pptx-25` 使用系统识别器解码保存重开后的二维码，并验证选中形状导出透明 PNG。
- `pptx-05` 核对常规放映略过隐藏页、明确选入的自定义放映按既定次序显示。 `pptx-42` 核对与预览对应的三张一页 PDF 及幻灯片坐标。 `pptx-57` 使用实体显示器和 macOS 临时扩展屏验证全屏播放和备注隔离。
- 签名应用验收 63 个新增条目。603 份 test1 样本、977 项原生基线和 71 项项目测试通过。逐项证据见 `dist/test-results/pptx-batch67/verified-ids.json`。四项 Microsoft PowerPoint 验收和一项实际屏幕阅读器验收仍待执行。

### 第 68 批 · PPTX 原生对象点击触发

- `pptx-19` 和 `pptx-58` 核对对象点击事件写入独立的原生 `interactiveSeq`，效果节点继续保存本身的延迟。桌面实测创建、移动、删除、保存重开和点击放映，也重新绘制了 `pptx-48` 的 25 页。
- 最新签名应用通过 124 份 test1 PowerPoint 格式样本、208 项 PPTX 回归、107 项原生时间轴和动画编辑检查。证据、包校验值和待重开的样本哈希见 `dist/test-results/pptx-batch68/release-verification.json`。

### 第 69 批 · PDF 对象、内容流与输出声明

- `pdf-36` 和 `pdf-37` 核对原始词法和对象区间、混合交叉引用优先级、对象释放与复用，以及过滤器和预测器解码。原生保存后逐个重开并核对可见文字与渲染结果。
- `pdf-39` 用实际画布和 Poppler 检查路径、裁切、兼容组、图形状态及对应的 PDF 内容流操作符。增量编辑保留原稿字节，重开后的图形和新增原生文字均可验证。
- `pdf-43` 核对 XMP、ICC 输出意图及实际配置声明，使用桌面功能区写入 XMP 和文档语言，再验证原有色块、独立对象元数据及已保存值。
- 签名应用新增验收 149 项。616 份 test1 样本、977 项文档基线及 71 项项目测试通过。逐项证据见 `dist/test-results/pdf-batch69/release-verification.json`。

### 第 71 批 · PDF 阅读坐标、页面原生编辑与颜色

- `pdf-38` 和对照文件核对真实线性化提示、增量编辑后作废的提示对象、局部页树修复、Brotli 解码与预定义字体编码。证书加密和完整性保护样本单独核对声明识别与可用状态。
- `pdf-40` 和 `pdf-41` 使用桌面画布与独立渲染器核对文字裁切、Type 3 字形、校准色空间、分色、图样与网格着色。重新确认原生 OCR 的不可见文字仍可提取，不会绘到纸面。
- `pdf-44` 至 `pdf-46`、`pdf-51` 和 `pdf-52` 检查关联附件、文档部分、标签引用、替代文字、表格标题关系、字段说明、Artifact 和 PDF/Raster 条带。保留五份原生重开文件。
- `pdf-47` 至 `pdf-49` 检查持续缩放、平移、Dock 调整、临时旋转、编辑选区、页眉页脚、页码、Bates、水印、背景和删除选中页。实际画布像素和重开文件作为独立证据。
- 签名应用新增验收 136 项，PDF 清单累计 562 项。629 份 test1 样本、977 项文档基线及 71 项项目测试通过。证据见 `dist/test-results/pdf-batch71/release-verification.json`。

### 第 74 批 · PDF 原生对象、印刷纸面和独立互操作

- `pdf-50` 使用实际画布选取原生字形，验证底层 Tj 修改、命中同一超链接、修改嵌套书签和保存重开后的导航。`pdf-57` 验证同页和跨页共享图片时只替换一个实例，以及移动、旋转、翻转、裁切、插入、删除。
- `pdf-59` 验证从三页中选印两页、实际大小和 Letter 的混合方向、批注开关以及打印版输出。`pdfinfo` 核对实际生成的纸张尺寸和总页数。
- `pdf-42`、`pdf-56`、`pdf-58` 验证原生图像过滤器和遮罩、透明组、校准色和渲染意图。测试包括实际 JBIG2 资源加载及源文件最新一版重开。另使用独立 OpenSSL/Poppler 和证书测试文档核验签名及历史版页内容。
- `pdf-53` 与 veraPDF 参考文档用于标签、PDF/A、PDF/UA、PDF/X 和专色校验。在外部阅读器中重开原生保存后的表单、批注和 OCR，验证字段值、批注锚点和搜索命中。
- 签名应用新增验收 80 项，PDF 清单累计 642 项。656 份 test1 样本、977 项文档基线及 71 项项目测试通过。证据见 `dist/test-results/pdf-batch74/release-verification.json`。

### 第 75 批 · PDF 复合字体和签名修订

- `pdf-60` 以 Electron 画布和 Poppler 核对多字节映射、横排和竖排度量、缺字编码保留、字体子集及嵌入 CFF。原生增量保存重开后比对绘制和字码。
- 签名详情显示覆盖版本，实际打开并渲染两张历史页。用独立签名验证核对历史字节和后续批注的边界。
- 签名应用新增验收 15 项，累计 657 项。660 份 test1 样本、977 项文档基线和 71 项项目测试通过。逐项证据见 `dist/test-results/pdf-batch75/release-verification.json`。

### 第 76 批 · PDF 读序、页面抽取、输出样本和脱敏核验

- `pdf-61` 以有标签和无标签的页面核对 ActualText、旋转跨行复制和推断读序。`pdf-63` 的历史 Type 1 FontFile 在 Electron、Poppler 和独立对象读取中核对字形轮廓及保存后字体流。
- `pdf-47` 从三页样本抽取原生旋转页，并按范围生成含两个独立 PDF 的 ZIP。再次编辑抽取件并保存重开，使用独立渲染器核对页面差异和原件哈希。
- Cal Poly 原生 PDF/VT-1 文件核对 130 页的回链和十组印刷记录，另用 `pdf-45` 修改边界后重开。认证签名样本分别核对允许的批注、禁止的页面内容及历史修订。
- 以 `pdf-26` 至 `pdf-29` 的实样执行独立文字提取、原始图像及遮罩解码、旧修订遍历和附件浏览，核对脱敏范围及保留资料。
- 签名应用新增验收 16 项，累计 673 项。662 份 test1 样本、977 项文档基线和 71 项项目测试通过。逐项证据见 `dist/test-results/pdf-batch76/release-verification.json`。

### 第 77 批 · PDF 创建、草稿、图片字形与印刷校样

- `pdf-47` 核对原子写入、无写权限、磁盘并发更改、恢复前比对源修订、恢复后另存重开及会话隔离。编辑器和 Agent 写入同一个文件的原生历史，过期版本命令被拒绝。另从文件树新建空白 A4 和由 `pdf-23` 的扫描图生成一页 PDF，保存后重开。
- `pdf-57` 在有裁切的共享图像实例上验证对齐书页边缘、设置透明度并保持另一页面的原始图像。`pdf-62` 和 `pdf-65` 核对缺字体时的定位，以及斜体变换和 Type 3 轮廓内外的实际命中。
- `pdf-64` 与历史对照保存重开后核对 22 个动作声明和原生触发位置。`pdf-66` 用实际 ICC 输出意图绘制矢量和图像，并与 LittleCMS 独立结果比对。
- 签名应用新增验收 18 项，累计 691 项。667 份 test1 样本、977 项文档基线和 71 项项目测试通过。逐项证据见 `dist/test-results/pdf-batch77/release-verification.json`。

### 第 79 批 · PDF 辅助阅读、媒体字典和大型页面

- `pdf-67` 构建浏览器可访问树，实际遍历标题、列表、表头、表格单元和命名表单控件。原生修改 `/TU` 后重新打开，检查关联结构与页面绘制。
- `pdf-68` 核对媒体及罕见批注的 PDF 字典、封面、控制、资产类型及实际静态后备外观。`pdf-69` 在 400% 下检查按视口位置绘制高分辨率瓦片、离开视口释放、图像移动后原生保存重开。独立渲染复核了原始和修改后的色块。
- 含签名的 PDF 可继续翻页查看，清理前展示签名影响。保护设置在输出前列出 AES-256、打开密码和权限策略，用密码重开并核对策略及已保存的原生页面文字。
- 快速 Web 查看采用固定版本 QPDF 对原生副本做物理线性化，独立验收 PDF 2.0 及 PDF 1.1 到 1.2 的输出。核对首屏范围、提示、逐页实际像素以及第二次增量编辑后的提示失效。macOS 可用的 QPDF 在环境管理中列出。
- 签名应用新增验收 29 项，累计 720 项。672 份 test1 样本、977 项文档基线和 71 项项目测试通过。逐项证据见 `dist/test-results/pdf-batch79/release-verification.json`。

### 第 80 批 · PDF 跨文件页面、媒体播放与资源清理

- 从外部文件按范围插页、替换指定页并合并两份 PDF，将内部链接重绑定到导入后的旋转页。保存重开验证页框、`UserUnit`、来源标注和页面次序，五个抽样页与来源的独立光栅输出一致。
- 在宽 Dock 同时操作原生功能区和页面，使用窄 Dock 溢出菜单修改文档属性。全文查找列出各页，选择结果后定位原生文本。文件保存后再次打开核对正文和属性。
- `pdf-70` 的原生音视频在 Electron 播放，另用 FFprobe 核对源媒体和保存副本的容器。`pdf-71` 实际点击带洞和裁切的自由路径，验证标签作用于命中的原生绘制操作。辅助阅读也核对嵌套元素的绘制高亮。
- `pdf-72` 清理前列出可移除的资源，保留共享及来源不透明的项目。完整重写后通过 Poppler 比较三页，复核删除的资源和保留的别名。
- 签名应用新增验收 13 项，累计 733 项。679 份 test1 样本、977 项文档基线和 71 项项目测试通过。证据见 `dist/test-results/pdf-batch80/release-verification.json`。

### 第 81 批 · PDF 区域拆页、文字翻译、表单与透明度

- `pdf-47` 把旋转纸页分成左右区域，保存重开后核对两个裁切框及其像素。`pdf-50` 仅将所选字符串发送给回环测试服务，由界面确认把返回文字写回原来的原生绘制操作。
- `pdf-73` 核对 FDF/XFDF、计算字段保存值和静态 XFA 后备纸页，重开后逐个核对 XDP 流。`pdf-45` 验证印刷作业页分类和分段范围变更。
- `pdf-74` 与 `pdf-68` 登记标准批注子类型及其可绘制状态，核对正常、悬停和按下外观、标志规则和保存后的像素。`pdf-75` 使用 12 页验证附录 Q 的透明度判定及实际绘制，并复查原生保存。
- 签名应用新增验收 11 项，累计 744 项。682 份 test1 样本、977 项文档基线和 71 项项目测试通过。证据见 `dist/test-results/pdf-batch81/release-verification.json`。

### 第 82 至 84 批 · PDF 原生文字和对象、打印及跨应用重开

- `pdf-50` 验证所选文字保留相邻字形的原生位置、剪贴板和拖选。`pdf-57` 验证图片的变换手柄和网格吸附。`pdf-03` 及 `pdf-18` 验证当前字段值、批注命中、写入和擦除墨迹。
- 在实际安装的 Acrobat Reader 打开 test1 原生保存副本，检查图片替换、全文搜索和重新定位后的书签。分别用 Poppler 核对三维样本的底图、打印队列导出的纸页及实际打印机的假脱机文件。系统打印机测试使用仅对测试进程生效的本地虚拟队列。
- `pdf-82` 核对真实 PPTX 转换预览的纸页图片、位置和原生图片对象。矢量路径层次和轮廓在 mokrew 画布及 Poppler 中均通过比较。
- 三批新增验收 41 项，累计 785 项。第 84 批通过 688 份 test1 样本、977 项文档基线和 71 项项目测试。各批证据见 `dist/test-results/pdf-batch82/release-verification.json` 至 `dist/test-results/pdf-batch84/release-verification.json`。

### 第 85 至 86 批 · PDF 字体、加密、页面与 Office 转换

- `pdf-87` 使用自制 TrueType 字体核对可编辑、仅预览打印、限制嵌入三种许可。可编辑版本的完整字体程序、CID 到字形的映射和 ToUnicode 随原生保存重开，Poppler 也绘制中文。
- `pdf-84` 两份样本分别核对共享图形的单实例资源、选择性删除，以及标签表格和有线表格转原生 XLSX。`pdf-88` 保留标签文字的读序和标题层级，生成可以实际打开并编辑的 DOCX。
- `pdf-85` 用两个合成收件人证书生成 AES-256 受保护副本，mokrew 拒绝不匹配的收件人，PDFBox 分别用两个正确身份恢复后与原 PDF 画面逐页一致。
- `pdf-89` 核对合并同名表单时不同分支、各自字体和独立操作。`pdf-53` 核对调页时标签角色及源 MCID。`pdf-91` 核对新生成目录的可搜索中文和实际内部跳转。
- 2008 年出版的 `comparison-92` 核对原始 PDF/E-1 声明、工程资源、原生保存和重开外观。单独测试跨对象选择，以及撤销、重做后恢复原生选区。
- 两批新增验收 20 项，累计 805 项。第 86 批通过 698 份 test1 样本、977 项文档基线和 71 项项目测试。证据见 `dist/test-results/pdf-batch85/release-verification.json` 和 `dist/test-results/pdf-batch86/release-verification.json`。

### 第 88 批 · PDF 原生排版和一致性副本

- `pdf-87` 用两套不同的字号和文字对象检查框内重排、溢出预览、行距、首行缩进及对齐。真实画布、原生内容流和另存重开均记录未改动页脚的位置。格式刷跨对象复制可用的字体、绘制颜色、透明度和装饰，清除直接式样后恢复目标原来的原生字体及位置。
- 真实 macOS 拼音的取消事件保留原输入框内容。签名应用中相同输入框代码的 Chromium 事件复验进一步核对取消前后的 AST 游标和重开文件字节。
- `comparison-96` 在本地 veraPDF 下通过 4、4e 和 4f 原生副本验收。实际桌面下载的 4 副本独立通过 109 条规则和 213 项检查。本地验证器按环境配置调用。缺少字体的输入保留原文件并显示失败规则。
- 应用交付时通过 709 份 test1 样本、977 项文档基线和 71 项项目测试。证据见 `dist/test-results/pdf-batch88/release-verification.json`。

### 第 89 批 · PDF 标准字典样本

- `pdf-97` 通过真实的目录、纸页、批注、图层及结构树路径引用标准字典。核对旧式内部目标、云线批注外观、纸页边界、图层的阅读与打印状态及标签的用户属性。原生元数据保存重开后，mokrew 的绘制指令和 Poppler 渲染像素一致。
- 17 份带来源的 PDF Association 与 veraPDF 样本分别重开并比较渲染，其中签名样本验证保留只读限制。其余样本均验证实际 AST 保存。
- 对 187 份冻结的 PDF 样本，登记了 275 种字典或流及 1,530 条具名键的原生路径。其余字典和键待补齐样本，部分已见键还有规则待验。使用 `scripts/check-pdf-arlington-coverage.mjs` 复查，结果见 `dist/test-results/pdf-batch89/verified/arlington-frozen-test1/`。
- 签名应用通过 717 份 test1 样本、977 项文档基线和 71 项项目测试。

### 第 90 批 · PDF 作品集附件

- `portfolio-collection-views.pdf` 使用两个可提取的原生附件及两个文件夹。原生 AST 重命名保留文件夹标识与初始打开项，删除初始附件清除失效引用。普通 PDF 中已有的独立名称树键在未指定重命名时保持原值。
- 4 项精确验收核对 mokrew 和 Poppler 的封面与内嵌 PDF 渲染，使用 QPDF 检查保存后的原生结构并提取附件。证据见 `dist/test-results/pdf-batch90/verified/portfolio-collection/native.tap`。
- 188 份冻结的 PDF 样本覆盖 280 种字典或流和 1,560 条具名键记录。仍有 140 种定义和 2,014 条具名键记录缺少样本，还有 317 条已有样本的具名键记录存在待验规则。证据见 `dist/test-results/pdf-batch90/verified/arlington-frozen-test1/summary.json`。
- macOS 简体拼音实际确认中文后只提交一次原生 PDF 编辑事务，取消则保留原文和修订游标。旁白实际朗读保存重开后的 PDF 标题、表格、字段和辅助阅读控件。两项使用独立应用标识的第 89 批签名副本，应用资源逐字节一致，原输入源及旁白设置均已恢复。
- 签名应用通过 718 份 test1 样本、977 项文档基线和 71 项项目测试。PDF 清单累计通过 816 项，两项标准样本覆盖仍待验收。证据见 `dist/test-results/pdf-batch90/release-verification.json`。

### 第 91 批 · PDF 字典、键和版本规则

- 固定 Arlington 提交 `cdc485e4238c55bbd6204f6fda31997245d54b71`。冻结的 260 份 PDF 登记了 371 种字典或流和 2,119 条具名键。209 份通过 mokrew 和 Poppler 的实际渲染、增量原生保存及重开。对线性化文档核对过期提示对象被明确退役，其余原生对象、文档版本及渲染按原件核对。负例、只读证据和许可上要求原件保持完整的样本保留各自状态。 [Arlington PDF Model](https://github.com/pdf-association/arlington-pdf-model)
- 逐键验收记录链接到原件及重开件的 SHA-256、对象路径、有效版本和命中的规则。第 90 批的缺口中新增通过 87 种字典或流、551 条具名键和 230 条原先带待验规则的具名键。V001 和 V002 保持待验。 `dist/test-results/pdf-batch91-delivery/verified/acceptance/` 收录逐项结果和未通过文件。
- 新样本包括经许可使用的 PDF 原件、测绘、CIP4 印刷产品及装配、印前图形、软蒙版、文档要求、媒体选择器和签名种子。CIP4 的 7 份样张覆盖 15 页及固定版 Arlington 登记的 26 种 CIP4 字典。验证了页面、产品意图、装配及原生引用的保留。实际印制和 CIP4 工艺字段的直接编辑仍需单独验证。 [ISO 21812-1](https://www.iso.org/standard/74407.html) · [CIP4 印刷产品元数据](https://www.cip4.org/print-automation/pdf-print-production-metadata)
- 产品修复包括 Adobe-Japan1 垂直字形回退、着色图案矩阵和透明度、软蒙版预混合底色，以及内嵌媒体条件选择和时间段播放。文件目录可查看文档要求。原生 AST 单独验证了 PDF 2.0 文档要求罚分的修改。 [PDF 2.0 已批准勘误](https://pdf-issues.pdfa.org/32000-2-2020/) · [PDF 2.0 扩展登记](https://pdfa.org/extensions/)
- 签名应用通过 790 份 test1 文件、977 项文档基线、71 项项目测试及 PDF 桌面回归。版本锁与验收记录见 `dist/test-results/pdf-batch91-delivery/release-verification.json`。

### 第 92 批 · PDF 标准样本和原生写回

- 对 272 份 PDF 进行逐对象审计，221 份完成实际渲染与原生 AST 保存重开，并与源文件和重开件的哈希配对。第 90 批的原始缺口累计通过 122 种字典或流、1,041 条具名键和 237 条原先带待验规则的具名键。V001 和 V002 继续待验。 `dist/test-results/pdf-batch92-final/verified/acceptance/` 保存逐项证据。
- 批注样张核对墨迹、折线和多边形的 PDF 2.0 曲线、实际着色、位置移动和原生保存。另验证审阅关系、图层、附件和无障碍标签。[ISO 32000-2 批注勘误](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html#1256-annotation-types)
- 播放验收记录了帧与章节定位、时长、窗口参数及实际播放画面。三维样本验证了剖切、尺寸标注和原生测量文字编辑。作品集附件遵循可用布局的声明顺序，并验证了树形附件导航和详情回退。[PDF 作品集规范说明](https://pdfa.org/pdf-ux-collections/)
- 使用所有者密码编辑受支持的 R6 AES-256-CBC PDF。评估了撤销、重做、应用重启、密文保留以及原有权限。用户密码只读，显式受限的图像导出操作被拒绝。GCM、MAC 和签名保护文件的原生写回仍需核验。
- 另核对网页归档原件、重定向记录和实际图像，ISO 19593-1 裁切和折线图层，以及 Adobe Extension Level 3 条码。条码样本经原生保存重开，在两个渲染器中均能离线扫码。 [ISO 19593-1:2026](https://www.iso.org/standard/90532.html) · [Adobe PDF 规范档案](https://pdfa.org/resource/pdf-specification-archive/)
- 签名应用通过 802 份 test1 文档、977 项文档基线、71 项项目测试，以及单独的 PDF 桌面回归。证据见 `dist/test-results/pdf-batch92-final/release-verification.json`。

### 第 93 批 · PDF 版本规则、受保护写回及图形兼容

- 冻结了 289 份 test1 PDF，235 份取得同一签名构建的实际渲染、原生 AST 保存与重开记录。按第 90 批初始缺口，累计通过 132/140 种字典或流、1,176/2,014 条具名键和 265/317 条带待验规则的具名键。逐项报告保留来源、对象路径、PDF 版本、规则结果和保存文件摘要。 [验收矩阵](../dist/test-results/pdf-batch93-final/verified/acceptance/summary.json)
- PDF 2.0 的 AES-CBC、AES-GCM 和独立 MAC 走所有者认证的增量保存。通过三种配置、两次连续保存重开、36 次实际栅格比较及 PyHanko 独立认证。DocMDP P=3 实签样本的原生批注修改保留原始签名修订字节并通过 OpenSSL 验证。 [ISO PDF 2.0 扩展](https://pdf-issues.pdfa.org/32000-2-2020/) · [加密与完整性记录](../dist/test-results/pdf-batch93-final/verified/authenticated-incremental/roundtrip.json) · [签名批注记录](../dist/test-results/pdf-batch93-final/verified/signed-annotations/roundtrip.json)
- 验证了嵌入 PDF 的命名与数字定位、返回父文档、网格渐变的嵌入流与边界裁剪、标签结构的辅助阅读、文件标识及标准字体字段。DPart 关联 CSV 的原生替换更新修改日期，经典 Mac 数据叉替换保留资源叉与关联附件。 [嵌入导航](../dist/test-results/pdf-batch93-final/verified/embedded-navigation/verified-navigation.json) · [网格渐变](../dist/test-results/pdf-batch93-final/verified/mesh-streams/verified-mesh-streams.json) · [DPart 关联文件](../dist/test-results/pdf-batch93-final/verified/dpart-attachment/roundtrip.json)
- macOS CoreGraphics 独立验证旧 Quartz 阴影的实际图形与原生重开。glTF 动画时间线和播放速度经过实际像素验证。PostScript 印刷扩展作为原始对象保留。CxF/X-4b 样本通过 ISO 的 XSD 验证，专色显示使用 PDF 自带的替代颜色。 [Quartz 验收](../dist/test-results/pdf-batch93-final/verified/quartz/roundtrip.json) · [已知字体及遮罩约束](../dist/test-results/pdf-batch93-final/verified/standards-review/font-image-conditions.json)
- 发布的 macOS 应用通过 819 份 test1 文档回归、977 项文档基线、71 项项目测试及独立桌面验收。`release` 只包含本次构建的 `mokrew.app`。 [发布验证](../dist/test-results/pdf-batch93-final/release-verification.json)

### 第 94 批 · PDF 印前批注、嵌入流、旧媒体与时间戳

- 冻结 308 份 test1 PDF，254 份完成同一签名应用的实际渲染、原生 AST 保存与重开。本批在初始缺口中新增通过 5 种字典或流、210 条具名键及 26 条带待验规则的具名键。测试目录新增 19 份 PDF。 [累计验收](../dist/test-results/pdf-batch94-final/verified/acceptance/summary.json) · [新增样本散列](../dist/test-results/pdf-batch94-final/verified/new-test1-files.json)
- 修复页内容裁剪和图形状态影响批注渲染的问题。两份印刷标记、陷印和固定印刷水印样张核对页旋转、裁剪、显隐和移动后的坐标。另一份样张验证了三维投影批注的移动、审阅关系及所属图层显隐。 [PDF 2.0 批注勘误](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html) · [印刷样张](../dist/test-results/pdf-batch94-final/verified/print-overlays/roundtrip.json) · [三维投影](../dist/test-results/pdf-batch94-final/verified/projection-review/roundtrip.json)
- 同一 PDF 内的文件说明可为图像、色彩配置、嵌入字体、CMap、缩略图和对象流提供数据。mokrew 验收原始间接引用，以及用原生操作改写外部内容流后的重开结果。Poppler 的对照使用像素等价的内联流。 [嵌入流验证](../dist/test-results/pdf-batch94-final/verified/stream-families/roundtrip.json)
- 旧音频样张用 Chromium 实际播放，FFmpeg 独立核对七种波形。RichMedia 样张核对发布时保存的外观、视图与原生修改结果。Flash 执行及其私有运行状态仍待验。 [音频](../dist/test-results/pdf-batch94-final/verified/legacy-sound/roundtrip.json) · [RichMedia](../dist/test-results/pdf-batch94-final/verified/rich-media-views/roundtrip.json)
- 验证 PDF 1.7 扩展和 PDF 2.0 的文档级 RFC 3161 时间戳，以及 DSS/VRI 时间证据。IRS Form 1040 的已签修订经 OpenSSL 验证，追加时间戳后保留原字节并完成两页实际渲染。该表单的其他结构问题单独留在规则报告中。历史 `SigQ` 仍缺实际检查器样本。 [原生签名验收](../dist/test-results/pdf-batch94-final/verified/archive-timestamps/roundtrip.json) · [SigQ 查证](../dist/test-results/pdf-batch94/standard-review/sigq-source-evidence.json)
- 签名应用通过 838 份 test1 文档、977 项文档基线、71 项项目测试及 PDF 桌面验收。发布目录只保留最新的 `mokrew.app`。 [发布验证](../dist/test-results/pdf-batch94-final/release-verification.json)

### 第 95 批 · PDF 表单动作、图形状态与数字签名

- 冻结 322 份 test1 PDF，268 份完成同一签名应用的实际渲染、原生 AST 保存与重开。test1 新增 14 份 PDF。原始缺口新增通过 54 条具名键和 14 条带待验规则的具名键。保存件的文件散列在合并验收时重新计算。 [验收矩阵](../dist/test-results/pdf-batch95-final/verified/acceptance/summary.json) · [新增样本散列](../dist/test-results/pdf-batch95-final/verified/new-test1-files.json)
- 修复直接存放在 Catalog 中的 AcroForm 提交。样张实际执行重置、跨页刷新控件外观，原生保存保留 AcroForm 的存储方式和其他字段。复核导航动作的顺序、按钮状态和所属图层。 [原生表单与导航](../dist/test-results/pdf-batch95-final/verified/review-actions)
- 按 PDF 1.5 与 2.0 的 JPEG 2000 透明数据分别验证三种模式以及原生图片透明度修改。间接 ExtGState 字体在原生文本替换时继承正确字体和字号。Poppler 核对图形状态虚线、平坦度和嵌入 OpenType 的实际字形。 [JPEG 2000 与图形状态](../dist/test-results/pdf-batch95-final/verified/jpx-graphics-state/roundtrip.json) · [CID 字体描述符](../dist/test-results/pdf-batch95-final/verified/cid-metrics/roundtrip.json)
- 验证 PDF 1.7 的老式 RSA 和内封摘要 PKCS#7 签名。原始签名的字节、信任链和实际图像经过核对，在追加原生 CAdES 审批后仍可重看旧修订。篡改签名范围中的内容会阻止续签。 [Adobe PDF 1.7 签名规范](https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.7old.pdf#page=738) · [签名验收](../dist/test-results/pdf-batch95-final/verified/legacy-signatures/roundtrip.json)
- PDF 1.7 AESV2 和 PDF 2.0 AESV3 证书加密样张的所有者可原生编辑正文、明文装饰流及加密附件。PyHanko 独立验证保存件，Poppler 核对实际画面。PDF 1.7 两种权限字节序有歧义时只保留共同权限。验证了改写版本声明也无法扩大受限收件人的权限。带独立 CMS 信封的具名 `Crypt` 筛选器仍待验。 [PDF 2.0 加密勘误](https://pdf-issues.pdfa.org/32000-2-2020/clause07.html) · [证书权限与保存](../dist/test-results/pdf-batch95-final/verified/public-key/roundtrip.json)
- 签名应用通过 852 份 test1 文档、977 项文档基线、71 项项目测试和 PDF 桌面验收。发布目录只保留本次验证的 `mokrew.app`。 [发布验证](../dist/test-results/pdf-batch95-final/release-verification.json)

### 第 96 批 · PDF 布局、图标按钮、图像解码与旧版加密

- 冻结 335 份 test1 PDF，282 份完成同一签名应用的实际渲染、原生 AST 保存与重开。test1 新增 13 份 PDF。原始缺口新增通过 42 条具名键和 8 条带待验规则的具名键。 [验收矩阵](../dist/test-results/pdf-batch96-final/verified/acceptance/summary.json) · [新增样本散列](../dist/test-results/pdf-batch96-final/verified/new-test1-files.json)
- 标签布局、阅读顺序、可选内容、页面旋转与视图参数通过实际渲染和原生写回。验证了无外观流的纯图标按钮所用的 `IconFit` 缩放、对齐、完整边框、控件旋转及悬停和按下图标。已写入的外观仍优先显示。 [布局和导航](../dist/test-results/pdf-batch96-final/verified/layout-navigation/roundtrip.json) · [图标按钮](../dist/test-results/pdf-batch96-final/verified/icon-fit/roundtrip.json)
- PDF 2.0 的 STEP RichMedia 在文档指定位置打开预览窗口。用 Chromium 核对实际模型及窗口尺寸，原生修改初始视角后验证重开、撤销与重做。经典 U3D 和 PRC 的窗口模式仍待验。 [STEP 窗口](../dist/test-results/pdf-batch96-final/verified/model-window/roundtrip.json)
- JPEG 的 `ColorTransform` 覆盖显式 0 和 1、默认值、Adobe 标记优先级及串联滤镜。移动和调整图片透明度后保留原 JPEG。图像涂黑可处理仅为自身外观设置透明度的批注，独立复核涂黑区数据、未选区域及原本存在的遮罩保护。 [JPEG 验收](../dist/test-results/pdf-batch96-final/verified/dct-color-transform/roundtrip.json) · [原生图像涂黑](../dist/test-results/pdf-batch96-final/verified/dct-redaction/redaction.json)
- PDF 1.7 Standard AES-128 的所有者可以原生修改正文和附件。加密附件和 `Identity` 明文附件均由 QPDF 和 pypdf 核对，Poppler 复核页面。旧 RC4 仍为只读。 [旧版加密验收](../dist/test-results/pdf-batch96-final/verified/standard-aes128/roundtrip.json)
- 另验证了签名字段标记、作品集日期、PDF 1.3 的压缩计算器色调函数，以及 PDF 2.0 Brotli 流的预测参数和交叉引用。Brotli 由独立工具解码，Poppler 使用相同预测数据的 Flate 对照渲染。 [签名字段](../dist/test-results/pdf-batch96-final/verified/signature-field-flags/roundtrip.json) · [作品集日期](../dist/test-results/pdf-batch96-final/verified/collection-dates/roundtrip.json) · [计算器色调](../dist/test-results/pdf-batch96-final/verified/calculator-tint/roundtrip.json) · [Brotli 验证](../dist/test-results/pdf-batch96-final/verified/brotli-parameters/roundtrip.json)
- 命名结构目标在第 96 批桌面应用中经过实际导航，页面重排保存后仍跳到同一结构，显式后备目标也指向相应的新页码。原文件和重开件均通过版本和链接规则校验。 [桌面验收](../dist/test-results/pdf-batch96-final/verified/desktop-structure-destinations)
- 签名应用通过 865 份 test1 文档、977 项文档基线、71 项项目测试及桌面验收。发布目录只保留本次验证的 `mokrew.app`。 [发布验证](../dist/test-results/pdf-batch96-final/release-verification.json)

### 第 97 批 · PDF 批注、图形传递曲线、幻灯片与签名策略

- test1 新增 10 份 PDF。冻结语料共 345 份 PDF，其中 292 份完成实际渲染和原生保存重开。按初始缺口新增通过 43 条具名键和 2 条待验规则。 [验收矩阵](../dist/test-results/pdf-batch97-final/verified/acceptance/summary.json) · [新增样本散列](../dist/test-results/pdf-batch97-final/verified/new-test1-files.json)
- 批注样本覆盖审阅状态与地理关联。移动 Popup 后保持可见位置与打开状态，生成的 AST 遵守 Popup 外观限制。另检查 CMYK JPEG 和本地文件规范引用的软遮罩流。 [批注](../dist/test-results/pdf-batch97-final/verified/geo-review/roundtrip.json) · [CMYK JPEG](../dist/test-results/pdf-batch97-final/verified/dct-cmyk/roundtrip.json) · [软遮罩](../dist/test-results/pdf-batch97-final/verified/soft-mask-attachments/roundtrip.json)
- 用 PDF.js 对照旧版 `TR` 和 `TR2` 的实际屏幕像素，涵盖采样、指数和计算器曲线，以及 RGB 纯色画笔和文字。原生文字替换后重开复验。 [传递函数](../dist/test-results/pdf-batch97-final/verified/legacy-transfer/roundtrip.json)
- 旧版幻灯片在显式点击后打开由 `StartResource` 指定的本地 SVG，按原始 UTF-8 字节解析名称，渲染像素与 Poppler 对照。原生保存重开后检验预览与原始嵌入资源。 [幻灯片](../dist/test-results/pdf-batch97-final/verified/alternate-presentation/roundtrip.json)
- 签名字段策略用独立证书校验和本地合成 RFC 3161 响应验收，覆盖必需证书、摘要、理由和时间戳要求。 [签名策略](../dist/test-results/pdf-batch97-final/verified/required-signing-seed/roundtrip.json)
- 签名应用通过 875 份 test1 文档、977 项文档基线、71 项项目测试及桌面验收。发布目录只保留一个 `mokrew.app`。 [发布验证](../dist/test-results/pdf-batch97-final/release-verification.json)

### 第 98 批 · 经典 U3D、传真扫描和印刷外观

- test1 新增 4 份 PDF。冻结语料共 349 份 PDF，其中 296 份完成实际渲染、原生保存和重开。按初始缺口新增通过 15 条具名键和 1 条待验规则。 [验收矩阵](../dist/test-results/pdf-batch98-final/verified/acceptance/summary.json) · [新增样本散列](../dist/test-results/pdf-batch98-final/verified/new-test1-files.json)
- PDF 1.7 Adobe 扩展及 PDF 2.0 均可在经典 U3D 批注的页面内嵌和浮窗之间切换。桌面点击封面后核对 `3DB` 区域、浮窗尺寸和真实几何像素，原生修改激活字典并保存重开后复验。几何限于无压缩静态网格，模型独立由 Intel IFX 解码并经 Blender 渲染。 [渲染和保存重开](../dist/test-results/pdf-batch98-final/verified/classic-3d/roundtrip.json) · [桌面证据](../dist/test-results/pdf-batch98-final/verified/desktop)
- CCITT 传真图像验证了行结束标记、字节对齐、块结束优先级和连续损坏行恢复。实际图像与 libtiff 和 Poppler 的独立参考比较，原生透明度修改保存后仍保有原始压缩数据。 [传真验收](../dist/test-results/pdf-batch98-final/verified/fax-rows/roundtrip.json)
- 印刷标记和陷印外观流从 PDF 内部的文件规范及指定预测参数读取画面。原生移动批注后重开，画面随位置移动且嵌入的原始数据一致。 [印刷验收](../dist/test-results/pdf-batch98-final/verified/press-stream-storage/roundtrip.json)
- 签名应用通过 879 份 test1 文档、977 项文档基线、71 项项目测试及桌面验收。发布目录只保留一个 `mokrew.app`。 [发布验证](../dist/test-results/pdf-batch98-final/release-verification.json)

### 第 99 批 · 历史签名、旧版加密和嵌入流

- test1 新增 16 份 PDF，含限制与签名行为的负例。冻结 365 份 PDF，其中 310 份完成实际渲染和原生保存重开。初始缺口新增通过 1 种字典、18 条具名键和 1 条规则。 [验收矩阵](../dist/test-results/pdf-batch99-final/verified/acceptance/summary.json) · [新增样本散列](../dist/test-results/pdf-batch99-final/verified/new-test1-files.json)
- PDF/SigQ 1-A 静态子集签署需要在批准签名时明确选择。签名详情读取经认证的检查器名称、版本和平台。OpenSSL 验证覆盖字节，mokrew 与 Poppler 均复核两页保存前后的画面，普通签名继续使用 CAdES。 [签署验收](../dist/test-results/pdf-batch99-final/verified/static-signature-quality/roundtrip.json) · [标准依据](../dist/test-results/pdf-batch99-final/verified/standard-review/pdf-sigq.md)
- PDF 1.4 的 56、96、128 位 RC4 所有者密码支持两种历史写入方式。原格式保存仅重排符合条件的未签名平面页树，不产生新的 RC4 密文。mokrew 与 Poppler 确认页序变化，原权限、加密字典和既有密文逐字节保留。 [原生保存重开](../dist/test-results/pdf-batch99-final/verified/legacy-rc4/roundtrip.json) · [桌面证据](../dist/test-results/pdf-batch99-final/verified/desktop)
- 主附件、关联附件及 U3D 与 Form XObject 流验证了 PDF 内嵌的文件规范、外部数据滤镜及预测参数。可读载荷与独立参考一致，保存重开后重新核对资源字节和结构。 [附件](../dist/test-results/pdf-batch99-final/verified/associated-file-storage/roundtrip.json) · [U3D](../dist/test-results/pdf-batch99-final/verified/classic-3d-storage/roundtrip.json) · [Form](../dist/test-results/pdf-batch99-final/verified/tagged-form-storage/roundtrip.json)
- 签名应用通过 895 份 test1 文档、977 项文档基线、71 项项目测试及桌面验收。发布目录只保留一个 `mokrew.app`。 [发布验证](../dist/test-results/pdf-batch99-final/release-verification.json)

### 第 100 批 · 三维节点、印版网屏、历史字体和字段锁

- test1 新增 6 份 PDF。冻结 371 份 PDF，其中 316 份完成实际渲染和原生 AST 保存重开。新增过验 6 种已观察字典和 3 条初始缺失的具名键。 [验收矩阵](../dist/test-results/pdf-batch100-final/verified/acceptance/summary.json) · [样本散列](../dist/test-results/pdf-batch100-final/verified/new-test1-files.json)
- 经典 U3D 的节点显隐、视图变换和 Headlamp 光照使用实际模型像素验证。通过正式编辑器切换节点显隐，保存重开后读取同一几何载荷及新视图。 [模型验收](../dist/test-results/pdf-batch100-final/verified/classic-3d-nodes/roundtrip.json) · [桌面证据](../dist/test-results/pdf-batch100-final/verified/desktop)
- Type 5 青色印版从 53 LPI 切换至 21 LPI 的默认网屏。mokrew 和 Ghostscript 验证平涂 CMYK 的圆点变化，相关黑色印版与共用资源的第三页保持相同画面。 [印版验收](../dist/test-results/pdf-batch100-final/verified/process-screen-proof/roundtrip.json)
- 两个 Multiple Master Type 1 字体实例由 FreeType 核对宽度及轮廓，mokrew 和 Poppler 核对实际画面及原生元数据编辑后的字体数据。FieldMDP 的两个签名样本由 PyHanko 核对受锁字段、独立签名和原始签名覆盖范围。 [字体](../dist/test-results/pdf-batch100-final/verified/multiple-master-font/roundtrip.json) · [字段锁](../dist/test-results/pdf-batch100-final/verified/field-mdp/roundtrip.json) · [结构父项复核](../dist/test-results/pdf-batch100-final/verified/page-structure-parent)
- 签名应用通过 901 份 test1 文档、977 项文档基线、71 项项目测试及桌面验收。发布目录只有 `mokrew.app`。 [发布验证](../dist/test-results/pdf-batch100-final/release-verification.json)

### 第 101 至 103 批 · V001 字典验收及 PDF 专项修复

- 第 103 批签名应用冻结 383 份 test1 PDF，328 份通过实际渲染和原生 AST 保存重开。418 种适用字典或流、3,161 条已通过的具名键在重开文件中也有证据。相较第 100 批，初始缺口新增通过 57 条具名键。 [累计矩阵](../dist/test-results/pdf-batch103-final/verified/acceptance/summary.json) · [原文件与重开版本复核](../dist/test-results/pdf-batch103-final/verified/reopened-grammar)
- PDF 1.7 经典 U3D 线性轨迹和 PDF 2.0 往复轨迹使用声明的循环数与速度。桌面通过鼠标播放、暂停和改速，保存重开后保持模型数据和封面。独立 Intel IFX 几何及位移光栅复核了各阶段的画面。 [原生动画证据](../dist/test-results/pdf-batch103-final/verified/classic-3d-animation/roundtrip.json) · [桌面画面](../dist/test-results/pdf-batch103-final/verified/desktop)
- 传统 Movie 批注的实际视频按设置的起止点、倍速、音量和浮窗播放。Screen 和 RichMedia 样本验证了命名外观状态、图层、混合、关联文件及原生批注移动。Popup 验证父批注内容优先、图层与初始开合状态，窗口表面及文字对比由实际桌面截图复核。 [Movie](../dist/test-results/pdf-batch103-final/verified/legacy-movie/roundtrip.json) · [Screen 与 RichMedia](../dist/test-results/pdf-batch103-final/verified/rich-screen-annotations/roundtrip.json) · [Popup](../dist/test-results/pdf-batch103-final/verified/popup/roundtrip.json)
- Time-stamp 的构建信息受原始 RFC 3161 字节范围认证。过程色网屏原点用精确像素位移验证，旧版黑版生成和底色去除曲线另用 Ghostscript 核对分色。 [时间戳](../dist/test-results/pdf-batch103-final/verified/timestamp-provenance/roundtrip.json) · [网屏和曲线](../dist/test-results/pdf-batch103-final/verified/process-screen-state/roundtrip.json)
- 附件的原生缩略图及文件包字段均可在应用中查看和编辑。保存后重新读取图像像素和字段，并检查共享对象及附件字节保持一致。PDF 1.5 内联与 PDF 2.0 内嵌文件存储的 XMP、计算函数均有独立画面参照。改写目录 XMP 后，页面保留其共用原始元数据。 [附件](../dist/test-results/pdf-batch103-final/verified/af-presentation/roundtrip.json) · [XMP 和计算函数](../dist/test-results/pdf-batch103-final/verified/xmp-storage/roundtrip.json)
- 签名应用通过 913 份 test1 文档、977 项文档基线、71 项项目测试及桌面验收。发布目录只有 `mokrew.app`。 [发布验证](../dist/test-results/pdf-batch103-final/release-verification.json)

### 第 104 批 · 媒体选择、集合文件夹和三维地理参照

- 媒体条件样本使用两段实际视频分别验证音频描述、字幕、配音、带宽门槛及兼容回退。无法满足指定软件身份或完整媒体规范版本时，按文档选择备用片段。原生移动批注并保存重开后再验证实际播放和画面。 [媒体条件验收](../dist/test-results/pdf-batch104-final/verified/media-criteria/roundtrip.json)
- 集合文件夹可显示其元数据和原生缩略图，普通附件的缩略图也有样本。mokrew 与 pikepdf 核对修改后的像素和字段，桌面通过保存重开。 [文件包证据](../dist/test-results/pdf-batch104-final/verified/collection-folder-presentation/roundtrip.json) · [桌面证据](../dist/test-results/pdf-batch104-final/verified/desktop)
- 经典 U3D 批注样本包含四组 EPSG:4326 控制点。桌面展开坐标表，原生切换浮窗与内嵌，保存重开后复核。逐项比较封面状态、可选图层、混合、关联文件和结构标签。 [三维验收](../dist/test-results/pdf-batch104-final/verified/classic-3d-georeference/roundtrip.json) · [逐项像素证据](../dist/test-results/pdf-batch104-final/verified/classic-3d-georeference/geospatial-review-evidence.json)
- 签名应用通过 916 份 test1 文档、977 项文档基线、71 项项目测试及桌面验收。发布目录只有 `mokrew.app`。 [发布验证](../dist/test-results/pdf-batch104-final/release-verification.json)

### 第 105 批 · 备选图像、三维尺寸、时间戳和历史打印流

- PDF 1.7 与 2.0 的备选图像按照可选内容状态和打印优先级选择。PDF 2.0 模板蒙版样本额外核对当前填色、反向解码和底板像素。由 pikepdf 展开标准选中的图像，交给 Poppler 独立验证。实际测试记录了其他阅读器直接打开样本时的差异。 [图像选择](../dist/test-results/pdf-batch105-final/verified/alternate-image-selection/roundtrip.json) · [模板蒙版](../dist/test-results/pdf-batch105-final/verified/stencil-alternates/roundtrip.json)
- 经典 U3D 线性尺寸核对两端部件的存在与显隐、标注颜色、字号、精度和投影批注。原生保存修改后的后缀并重开，三维模型与普通页面渲染各自核对。 [线性尺寸](../dist/test-results/pdf-batch105-final/verified/linear-model-measurement/roundtrip.json)
- 文档时间戳外层兼容字段按标准忽略。检查器展示来自 RFC 3161 令牌的已验证时间和机构，原 PDF 字节及有效签名保留。OpenSSL 独立验签，实际 Electron 核对呈现。 [签名和界面](../dist/test-results/pdf-batch105-final/verified/doctimestamp-compatibility/roundtrip.json)
- PDF 1.2 PostScript 对象和兼容 Form 均核对内联过滤、外部过滤及备用 LanguageLevel 1 数据。另验证合法的零行 PNG predictor 数据。mokrew 和 Poppler 分别复核原生保存重开前后的 PDF 页面。 [历史存储](../dist/test-results/pdf-batch105-final/verified/postscript-storage/roundtrip.json)
- 签名应用通过 922 份 test1 文档、977 项文档基线、71 项项目测试及桌面验收。发布目录只有 `mokrew.app`。 [发布验证](../dist/test-results/pdf-batch105-final/release-verification.json)


### V002 综合样本验收

- PDF 2.0 多媒体样本验证候选选择、浮窗尺寸、重复及暂停。本地媒体在 Electron 播放，嵌套跳转实际加载子文件，文件标识逐层核对。外部地址及文档脚本覆盖声明与原生保存保留。 [实际播放](../dist/test-results/pdf-v002-combined/verified/media-atlas/playback.json) · [导航和保存](../dist/test-results/pdf-v002-combined/verified/media-atlas/roundtrip.json)
- 图形样本对照函数着色、边界、背景、软蒙版、印刷标记和陷印外观。网屏参数和阈值在 mokrew 中验证保留，实际网点使用 Ghostscript 渲染。 [印刷和图形](../dist/test-results/pdf-v002-combined/verified/graphics-atlas/roundtrip.json)
- 字体样本验证嵌入的 OpenType、CID 垂直位置和比例字符度量。印刷样本验证间接纸张属性、发音词典和架构附件。两种遮盖标记分别核对自定义外观和右对齐标签预览。 [字体](../dist/test-results/pdf-v002-combined/verified/font-atlas/roundtrip.json) · [印刷、结构和遮盖](../dist/test-results/pdf-v002-combined/verified/prepress-atlas/roundtrip.json)
- 表单原生更新后保留旧式虚线和圆角边框。历史 PDF417 样本分别从 mokrew 与 Poppler 渲染的原件和重开件离线解码。 [表单](../dist/test-results/pdf-v002-combined/verified/form-atlas/roundtrip.json) · [PDF417](../dist/test-results/pdf-v002-combined/verified/paper-atlas/roundtrip.json)
- 八个 U3D 视图验证剖切、渲染模式、透明和正交叠加层。签名样本验证 PAdES 显式策略确认、摘要和承诺类型，历史文件用原生只读另存重开并独立验签。 [三维](../dist/test-results/pdf-v002-combined/verified/model-atlas/roundtrip.json) · [显式策略](../dist/test-results/pdf-v002-combined/verified/signature-policy-atlas/roundtrip.json) · [历史签名](../dist/test-results/pdf-v002-combined/verified/signature-history-atlas/roundtrip.json) · [SigQ](../dist/test-results/pdf-v002-combined/verified/signature-quality-atlas/roundtrip.json)
- 签名候选通过 938 份 test1 文档、977 项文档基线、71 项项目测试及桌面实测。已发布应用的树锁和验收记录一致，发布目录只有 `mokrew.app`。 [发布验证](../dist/test-results/pdf-v002-combined/release-verification.json)

### V002 最后 141 个键

- 在 test1 增加 32 份样本。103 个适用键通过版本、实际渲染及原生保存后重开检查。38 个按标准核定不适用。已对 418 种适用字典或流和 3,506 个具名键建立保存重开配对，317 条原待验规则均有正例。 [逐键矩阵](../dist/test-results/pdf-v002-closure/verified/acceptance/key-acceptance.json) · [配对](../dist/test-results/pdf-v002-closure/verified/reopened-grammar/key-pairs.json) · [适用性依据](../dist/test-results/pdf-v002-closure/verified/arlington-frozen-test1/standards-applicability.json)
- PDF 1.5–1.7 的外置交叉引用样本核对伴随文件选择、错名、取消、原生编辑、保存重开和重启恢复。另对照损坏或不匹配的伴随文件、不同目录另存及 PDF 2.0 的版本限制。独立画面对照采用等价内联内容。 [外置交叉引用](../dist/test-results/pdf-v002-closure/verified/external-xref/historical-xref.json) · [桌面日志](../dist/test-results/pdf-v002-closure/verified/desktop.log)
- 证书加密样本核对仅附件加密、旧版收件人和独立的 ISO/TS 32004 MAC。加密附件保存时仍受保护，旧版收件人样本重排页面沿用原始密文。独立 MAC 随增量保存重算，签名附带 MAC 以只读保存重开保留，PyHanko 独立核对完整性。 [仅附件](../dist/test-results/pdf-v002-closure/verified/attachment-certificate/roundtrip.json) · [旧版收件人](../dist/test-results/pdf-v002-closure/verified/legacy-recipients/roundtrip.json) · [两种 MAC](../dist/test-results/pdf-v002-closure/verified/mac-variants/roundtrip.json)
- 通过 970 份 test1 文档回归、977 项文档基线、71 项项目测试和桌面实测。已发布 `.app` 的树锁与所有验收记录一致。 [发布验证](../dist/test-results/pdf-v002-closure/release-verification.json)

### PPTX 最后 5 项验收

- 原生编辑母版后，PowerPoint 16.115.2 重开时把首张幻灯片的标题识别为标题占位符，应用了 Georgia 和继承的位置。mokrew 也应用继承的段落对齐，并保留直接设置的优先级。图表的六个标签数值与嵌入工作簿逐格一致。 [母版和图表原生记录](../dist/test-results/pptx-final-closure/verified/master-chart-final/prepare.json) · [PowerPoint 重开画面](../dist/test-results/pptx-final-closure/verified/master-chart-final/powerpoint-raster-evidence.json)
- 替换视频及封面后，PowerPoint 打开的原生保存件通过 7 个封面像素采样。修复对象点击时意外翻页及淡入目标保持隐藏的问题，保留原生 250 毫秒延迟和 420 毫秒淡入时长。PowerPoint 实际点击后在同一张幻灯片显示目标，mokrew 同时通过动画、媒体和放映测试。 [封面像素](../dist/test-results/pptx-final-closure/verified/media-timing-final/office/V015-exact-final-pixels.json) · [触发前后画面](../dist/test-results/pptx-final-closure/verified/media-timing-final/office/shape-click-pixels.json)
- macOS 旁白逐项读出原生保存重开后的标题、正文、讲者备注及审阅工具。验收结束后恢复了旁白和 AppleScript 控制设置。 [朗读短语](../dist/test-results/pptx-final-closure/verified/voiceOver-final/verification.json) · [设置复核](../dist/test-results/pptx-final-closure/verified/voiceOver-final/restoration.txt)
- test1 新增 5 份 PPTX 样本，全部作为原生保存重开的回归输入。已签名的发布包通过 975 份文档回归、977 项文档基线、71 项项目测试和桌面实测。 [发布验证](../dist/test-results/pptx-final-closure/release-verification.json)

### 2026-12-18 · 文档工具与内置 document 技能

基线为 main 的 `ca36154`，最终 macOS 构建的 Tree 锁摘要以 `4163d8f58d24` 开头。[本机验收数据](../dist/test-results/document-skill-20261218/verification.json) 包含构建标识、分组结果、请求量和桌面步骤。

- 构建与类型检查通过。39 个技能文件均可从入口经 `skill_read` 访问，四种格式的 102 个读取范围都有指南和参数参考。对照中英文默认提示词、完整和只读权限及两种窗口，同语言、同权限、同工作区内切换窗口或读取技能，系统提示词和工具定义保持一致。完整权限的另外 59 个工具及只读权限的另外 35 个工具的定义均与基线一致。
- 在 `MOKREW_TEST1_DIR` 指定的 test1 下取 D417、X417、P417、R417 样本副本。运行 `node scripts/check-document-skill.mjs`，用本机回环服务模拟模型发出工具调用。实际会话读取打包指南的 JSON 示例，用 AST 返回的身份和版本执行 DOCX 选区替换、XLSX 带定位条件写入及下游重算、PPTX 单处文字预检与替换、PDF 原生文字预演与替换。八组流程均检查提交后原文件尚未改变、活动稿已更新、保存后按路径独立读回。32K 直接查指南，128K 先查目录。短窗口的 PDF 示例限定首次查询条数，候选页图片单独按需获取。
- 分别以四种格式的 `session417` 桌面场景从文件树打开副本，检查 UI 和 Agent 编辑、撤销、重做、保存与关闭重开。DOCX 首段重开为 ALPHA 419，XLSX 的 A1 为 4172，PPTX 和 PDF 的标题为 ALPHA 4172。原样本摘要均未改变。
- 70 项契约、文档与技能测试、18 项架构测试和 11 项 Agent 专项测试通过。把临时目录放在仓库内运行整组架构测试时，曾出现工作台事件序号提前加一。新旧构建单测均通过，系统临时目录下串行复跑完整架构组通过。事件处理逻辑未改动。

**中文首轮输入对照**

使用默认提示词、全新会话和相同的“你好”。Mokrew 列取 `turn.estimate`。其余列用 `o200k_base` 分词，分别统计文档函数定义数组与整个请求的紧凑 JSON。工作区 ID 等运行时字段会造成少量变化。所有数字均为本地统计，不代表服务商计费量。

| 权限 | 上下文 | Mokrew 优化前 → 后 | 文档定义优化前 → 后 | 整个请求优化前 → 后 |
| --- | --- | ---: | ---: | ---: |
| 完整 | 32K | 18,970 → 14,747 | 3,732 → 827 | 14,679 → 11,457 |
| 完整 | 128K | 25,623 → 14,747 | 8,740 → 827 | 19,687 → 11,457 |
| 只读 | 32K | 14,022 → 10,348 | 2,909 → 464 | 10,960 → 8,198 |
| 只读 | 128K | 19,538 → 10,348 | 7,110 → 464 | 15,161 → 8,198 |

**128K 完整权限下的读写任务**

在旧构建和最终构建回放相同的文档操作。下表按 `o200k_base` 累加每次模型请求的完整输入，包含工具结果、已发送的历史和所有新增的技能读取往返，未扣除可能的缓存。直接查指南每个任务多一次请求，先查目录再读指南多两次。四个任务合计分别减少 22.5% 和 14.6%。

| 格式 | 基线 | 直接读指南 | 先读目录再读指南 |
| --- | ---: | ---: | ---: |
| DOCX | 193,310 | 146,602 | 164,631 |
| XLSX | 252,134 | 191,388 | 210,710 |
| PPTX | 229,685 | 182,757 | 199,886 |
| PDF | 223,245 | 175,614 | 192,053 |
| 合计 | 898,374 | 696,361 | 767,280 |
