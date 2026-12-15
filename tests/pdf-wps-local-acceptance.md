# PDF 本机交互实现与验收记录

对应 设计目录 `ui list2/PDF_WPS本机交互差距与补充清单.md`，当前构建 `7940ae6acfd2ce285a1507e9f4375d78357d38e1e8fb9f778e8542469f85431a`。共 140 项完整通过。其余条目保持未勾选，阶段读数供复测核对。

使用独立工作树 `chenjiandong/pdf-visual-interactions` 及隔离的 Electron 应用配置。从文件树打开 test1 样本副本。每个场景目录保存输入摘要、构建标识、日志、退出码和截图，写文件的场景另存实际副本。样本代号沿用原清单。

WPS 对照使用独占的 macOS 虚拟机 A 和本地副本。[操作记录](<../tmp/pdf-wps-20261215/wps/ops.log>) · [对照截图](<../tmp/pdf-wps-20261215/wps>)。仅用自研引擎读写文档，Agent 通过 AST 读取。外部解析器只用于独立复核。

|优先级|总项|本构建通过|待复跑|部分验证|待实测|
|---|---:|---:|---:|---:|---:|
|P0|49|49|0|0|0|
|P1|73|73|0|0|0|
|P2|18|18|0|0|0|

只有对应场景退出码为 0、输入校验通过、输入无变化和构建标识一致的完整条目才计入本构建。此前通过的项目在构建变化后自动回到待复跑。

## 同一构建的独立检查

- [构建完整性](<../tmp/pdf-wps-20261215/build46.json>)核对 3902 个文件，未检出缺失或摘要变化。工作树基线 `f5c20c6092a1`。
- [AST 读写跟踪](<../tmp/pdf-wps-20261215/ast46/core-ast/run.log>)使用 50 号样本，活动阶段 61 次 Agent 读取、12 次编辑调用，无重新解析源文件和整文编译。保存指定修订时编译一次。另见[10 组引擎回归](<../tmp/pdf-wps-20261215/ast46>)。
- 批注、打印、签署和脱敏均使用样本副本。打印检查本机打印预览和生成的文件，未发送到实体打印机。签署只使用测试证书。现有正文不能可靠保留底色，PDF-L-050 按清单验证限制提示与审阅高亮。PDF-L-136 核对定稿说明，未提供独立定稿。

## 虚拟机 A 的本地 WPS 对照

|检查内容|实际操作或结果|
|---|---|
|A 正文与图像|[混合字形](<../tmp/pdf-wps-20261215/wps/a-edit.png>) · [图片](<../tmp/pdf-wps-20261215/wps/a-image.png>) · [图上文字](<../tmp/pdf-wps-20261215/wps/a-on-image.png>) · [旋转字形](<../tmp/pdf-wps-20261215/wps/a-rotated.png>)|
|A 原生表格|[重开 2×3 表格](<../tmp/pdf-wps-20261215/wps/a-table-reopened.png>) · [文字和图形检查](<../tmp/pdf-wps-20261215/wps/a-check.txt>)|
|C 批注|[临时隐藏](<../tmp/pdf-wps-20261215/wps/c-hidden.png>) · [替换建议](<../tmp/pdf-wps-20261215/wps/c-suggest-saved.png>) · [引出线](<../tmp/pdf-wps-20261215/wps/c-callout.png>) · [引出线结构](<../tmp/pdf-wps-20261215/wps/callout-check.txt>)|
|E 查找与页面|[查找命中](<../tmp/pdf-wps-20261215/wps/e-hit3.png>) · [页面组织](<../tmp/pdf-wps-20261215/wps/e-grid.png>) · [拼版后重开](<../tmp/pdf-wps-20261215/wps/e-reopen.png>) · [C 和 E 输出检查](<../tmp/pdf-wps-20261215/wps/ce-check.txt>)|
|H 重叠命中|[填写](<../tmp/pdf-wps-20261215/wps/h-fill.png>) · [设计](<../tmp/pdf-wps-20261215/wps/h-design.png>)。WPS 在重叠区触发了链接。Mokrew 的填写与设计优先响应字段，阅读态允许跳转。|

## 证据索引

本轮按编号覆盖 140 项，123 个独立桌面场景复测通过，包含原有批注交换回归。[场景与产物 SHA-256 清单](<../tmp/pdf-wps-20261215/final/desktop-audit.json>)登记 466 份 PNG 和 143 份 PDF。文件统计包括测试副本。复跑使用最近一次同构建、输入核验通过的结果，保留[初跑日志](<../tmp/pdf-wps-20261215/final/events.log>)和[重测日志](<../tmp/pdf-wps-20261215/retest46.log>)。临时产物位于工作树 tmp 目录，不随源码分发。

每项下方列出场景和证据目录。[执行顺序](<../tmp/pdf-wps-20261215/final/order.json>)按 P0、P1、P2 排列，同一场景覆盖的多项共用实测产物。桌面入口为 `scripts/check-desktop.mjs`，新增场景集中在 `scripts/check-pdf-local-desktop.mjs`。测试目录来自 `MOKREW_TEST1_DIR` 指向的 `test_echo_code/test1`，运行时使用项目副本及独立配置。

首次复跑中，链接提示断言、连续排版场景的本地脚本状态、回复框聚焦、在样本 C 上放置图片和批注菜单打开分别需要重测。修正断言或等到页面与目标可见后，再从文件树打开副本完成全场景。各次运行记录保留在对应目录中。

## P0 · 49 项

- [x] **PDF-L-003　让标题显示正在编辑的对象**　本构建通过<br>
  A 从 BOLD 切到渐变图片，再返回 Italic。H 依次进入填写和设计。<br>
  样本 A、H。依次选 BOLD、图片和 Italic，核对 23 pt 红字、230 pt 宽图片与 17 pt 蓝字，旧控件同步撤出。H 从填写切设计后显示选中字段和模式。<br>
  [pdfLocalContext](<../tmp/pdf-wps-20261215/final/pdfLocalContext/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalContext>) · `7940ae6acfd2`　[pdfLocalForm](<../tmp/pdf-wps-20261215/final/pdfLocalForm/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalForm>) · `7940ae6acfd2`<br>

- [x] **PDF-L-004　为临时工具提供明确的退出位置**　本构建通过<br>
  从编辑进入改字、图片裁剪，再从填写进入字段设计。分别用鼠标退出。<br>
  样本 A、H。改字预览后鼠标放弃，进入图片裁剪再退出，纸面位置、页码和缩放相同。H 从填写进入设计，退出后回到原字段和填写模式。<br>
  [pdfLocalContext](<../tmp/pdf-wps-20261215/final/pdfLocalContext/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalContext>) · `7940ae6acfd2`　[pdfLocalForm](<../tmp/pdf-wps-20261215/final/pdfLocalForm/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalForm>) · `7940ae6acfd2`<br>

- [x] **PDF-L-007　窄栏保留当前对象的关键操作**　本构建通过<br>
  以 1280 × 900 打开 H，把右侧文档区收至约 416 px，保留两侧窗格，再进入文字与图片工具。<br>
  样本 A、H。1280 × 900 双侧窗格下实际拖至约 416 px。H 选正文、字段、设计，A 打开文字草稿及图片尺寸，检查标题、更多和确认按钮的实际命中，Esc 后回原输入并能退出裁剪。<br>
  [pdfLocalContext](<../tmp/pdf-wps-20261215/final/pdfLocalContext/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalContext>) · `7940ae6acfd2`　[pdfCompactDock](<../tmp/pdf-wps-20261215/final/pdfCompactDock/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfCompactDock>) · `7940ae6acfd2`<br>

- [x] **PDF-L-009　页标签与物理序号同时可读**　本构建通过<br>
  E 依次跳到 ii、DIVIDER、CAL-10，再用前后箭头移动。<br>
  样本 E。框内输入 2、3，末页、上一页、下一页和首页，再按标签选 DIVIDER。六次切换后页码框、标签、当前缩略图与底部状态始终对应。<br>
  [pdfLocalSearch](<../tmp/pdf-wps-20261215/final/pdfLocalSearch/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalSearch>) · `7940ae6acfd2`<br>

- [x] **PDF-L-018　固定查找结果，允许边改边查看**　本构建通过<br>
  在 E 第 3 页按 ⌘F，输入 page 并确认，随后点击正文和顶部编辑页。<br>
  样本 E。第 3 页按 ⌘F 查询 page，单击纸面不关三条结果。切到编辑页后以鼠标回到查询框和第 3 条。关闭面板后文档区宽度恢复。<br>
  [pdfLocalSearch](<../tmp/pdf-wps-20261215/final/pdfLocalSearch/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalSearch>) · `7940ae6acfd2`<br>

- [x] **PDF-L-019　用真实页标签核对结果跳转**　本构建通过<br>
  E 点最后一条，再回上一条。<br>
  样本 E。按 ⌘F 搜索 page，选第 3、2 行。CAL-10 的 independent page 和 DIVIDER 的 page label 分别对应 6、3 页，高亮、状态和当前行一致。<br>
  [pdfLocalSearch](<../tmp/pdf-wps-20261215/final/pdfLocalSearch/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalSearch>) · `7940ae6acfd2`<br>

- [x] **PDF-L-020　同一页多处命中分开显示**　本构建通过<br>
  B 查 RECORD，在结果中直接选择第 3 页第二处。<br>
  样本 B。检索 RECORD 得 10 条，物理第 3 页第 3、4 行分别有序号和摘要。直接点第 4 行，选区、高亮和 4 / 10 一致。<br>
  [pdfLocalHits](<../tmp/pdf-wps-20261215/final/pdfLocalHits/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalHits>) · `7940ae6acfd2`<br>

- [x] **PDF-L-022　从查找到替换时明确带入范围**　本构建通过<br>
  E 已选第 3 条时切换到替换并返回。<br>
  样本 E。从第 3 项进入替换预览，查询词和物理第 6 页当前行保留。默认未选，手动确认后重新预览勾选清零。返回时历史为 0，文件未变。<br>
  [pdfLocalSearch](<../tmp/pdf-wps-20261215/final/pdfLocalSearch/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalSearch>) · `7940ae6acfd2`<br>

- [x] **PDF-L-026　从开始页直接进入内容选择**　本构建通过<br>
  A 在阅读态选中 BOLD，尝试经开始页「编辑内容」进入原处。<br>
  样本 A。阅读态选中 BOLD，经「编辑内容」在原比例带入范围 [6,10)，Esc 退出查找后焦点返回正文。放弃输入后 AST 与原文件不变。<br>
  [pdfLocalDirect](<../tmp/pdf-wps-20261215/final/pdfLocalDirect/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalDirect>) · `7940ae6acfd2`<br>

- [x] **PDF-L-027　把选词、选框和插入点区分开**　本构建通过<br>
  A 在阅读、编辑命令页及文字输入中重复单击、双击和框内拖选。<br>
  样本 A。阅读时单击无框，双击选 BOLD，拖选进入编辑后核对原区间。编辑单击选中外框，框内拖选 BOLD 未挪动文字，四个边界的插入和撤销重做重开独立复测。<br>
  [pdfLocalDirect](<../tmp/pdf-wps-20261215/final/pdfLocalDirect/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalDirect>) · `7940ae6acfd2`　[pdfLocalBoundary](<../tmp/pdf-wps-20261215/final/pdfLocalBoundary/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalBoundary>) · `7940ae6acfd2`<br>

- [x] **PDF-L-030　让 H 的填写与设计优先于链接**　本构建通过<br>
  H 第一页从 Original 中部单击，依次测试阅读、填写和设计。<br>
  样本 H。同一坐标 (94,235) 实点，阅读跳到第 2 页，设计选中 overlap 并显示手柄，填写得到 Original 输入焦点，未误跳页。核对深浅主题下的焦点及保存重开。<br>
  [pdfModeRouting](<../tmp/pdf-wps-20261215/final/pdfModeRouting/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfModeRouting>) · `7940ae6acfd2`<br>

- [x] **PDF-L-031　切换选项卡时处理未提交的草稿**　本构建通过<br>
  H 在第 1 页的重叠区切到编辑内容、批注、链接编辑并分别单击原点，最后切回阅读。<br>
  样本 H。在 (94,235) 依次命中正文 Same place、批注 Overlapping review square 和链接。界面提示目标第 2 页，AST 链接说明为 To the second page，目标为 2。编辑态仍在第 1 页，回到阅读再点才跳到第 2 页。<br>
  [pdfLocalOverlap](<../tmp/pdf-wps-20261215/retest46/pdfLocalOverlap/run.log>) · [证据](<../tmp/pdf-wps-20261215/retest46/pdfLocalOverlap>) · `7940ae6acfd2`　[pdfModeRouting](<../tmp/pdf-wps-20261215/final/pdfModeRouting/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfModeRouting>) · `7940ae6acfd2`<br>

- [x] **PDF-L-032　切页签时处理在途草稿**　本构建通过<br>
  在 H 依次留下未确认文字、待放置的图形与字段输入，切到另一个工具再撤销。<br>
  样本 H。无效文字未离开原编辑器，切换工具取消未落下的矩形。正文、文本框及字段各产生一次历史，逐步撤销、重做及保存关闭重开核对三项。<br>
  [pdfModeDrafts](<../tmp/pdf-wps-20261215/final/pdfModeDrafts/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfModeDrafts>) · `7940ae6acfd2`<br>

- [x] **PDF-L-035　让用户预先知道哪些字会跟着移动**　本构建通过<br>
  在 A 依次停在 Plain、BOLD、Italic，再进输入态，暂不改字。<br>
  样本 A。在输入前通过光标停靠 Plain、BOLD、Italic。预先显示当前改字片段和将移动的尾部。BOLD 右侧为 Italic，停在最后一段不再提示下一片段。<br>
  [pdfLocalBoundary](<../tmp/pdf-wps-20261215/final/pdfLocalBoundary/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalBoundary>) · `7940ae6acfd2`　[pdfLocalClose](<../tmp/pdf-wps-20261215/final/pdfLocalClose/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalClose>) · `7940ae6acfd2`<br>

- [x] **PDF-L-036　固定版式改字时可保留邻字位置**　本构建通过<br>
  只选 BOLD 四个字母，不含空格，改成 RED。使用保位方式保存、重开、重新选取 Italic。<br>
  样本 A。页内选中 BOLD 四字改为 RED，字体保持红色粗体 23 pt。经一次撤销、重做、保存重开，Italic 的 x 为 171.573 pt，y 为 264 pt。重新双击蓝字，样式显示 Times 17 pt。<br>
  [pdfLocalKeep](<../tmp/pdf-wps-20261215/final/pdfLocalKeep/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalKeep>) · `7940ae6acfd2`<br>

- [x] **PDF-L-037　需要连排时仍能按原文连续输入**　本构建通过<br>
  同一副本改用整行续排，做相同短替换，按撤销、重做并重开。<br>
  样本 A。显式选择整行续排。改为 RED 后横坐标为 154.967 pt，基线 264 pt。撤销、重做及保存重开一致。<br>
  [pdfLocalFlow](<../tmp/pdf-wps-20261215/retest46/pdfLocalFlow/run.log>) · [证据](<../tmp/pdf-wps-20261215/retest46/pdfLocalFlow>) · `7940ae6acfd2`<br>

- [x] **PDF-L-038　长替换撞到下一框时先给可见处理方式**　本构建通过<br>
  A 在保位状态把 BOLD 改成 BOLD PLUS，观察与蓝字交界处，再取消。<br>
  样本 A。输入 BOLD PLUS 时报告需要 132.89 pt，可用 65.16 pt，超出 67.74 pt。此时历史游标仍为 0，点放弃后 AST 文字与原文一致。<br>
  [pdfLocalKeep](<../tmp/pdf-wps-20261215/final/pdfLocalKeep/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalKeep>) · `7940ae6acfd2`<br>

- [x] **PDF-L-039　字号交界处的空格由哪段接收**　本构建通过<br>
  分别点击 Plain 末尾、BOLD 左右与 Italic 起始位置，左右键移动后各插入一个字符。<br>
  样本 A。在两个空格左右依次点击并方向键移动到偏移 6、5、13、12，再插入 M、N、Q、R。接收样式依次为红色粗体 23 pt、黑色 20 pt、蓝色斜体 17 pt、红色粗体 23 pt。逐字比较字体、颜色、字号和原有两个空格，每步撤销重做并重开。<br>
  [pdfLocalBoundary](<../tmp/pdf-wps-20261215/final/pdfLocalBoundary/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalBoundary>) · `7940ae6acfd2`　[pdfLocalClose](<../tmp/pdf-wps-20261215/final/pdfLocalClose/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalClose>) · `7940ae6acfd2`<br>

- [x] **PDF-L-040　深色底白字的输入与取消**　本构建通过<br>
  在 White native text 的 n 后插入 X，切一次工作台主题并取消，再确认一次。<br>
  样本 A。在 n 后输入 X 后切浅色主题并取消，AST 原文字与历史保持。再次输入并确认，预览底层全透明，逐样点对照背景。撤销重做和重开后 White nXative text 仍白色 20 pt，无原文重影。<br>
  [pdfCoreInline](<../tmp/pdf-wps-20261215/final/pdfCoreInline/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfCoreInline>) · `7940ae6acfd2`<br>

- [x] **PDF-L-041　渐变图上编辑白字时避开图片变换**　本构建通过<br>
  在 Image base 的 g 后插入 x，再点渐变图内无字区域。<br>
  样本 A。白字 g 后追加 x，首击图内空白离开文字，随后有八个图片手柄。一次文本修改，重开确认 Imagxe base、白色、图像变换、图像内容哈希及背景不变。<br>
  [pdfCoreInline](<../tmp/pdf-wps-20261215/final/pdfCoreInline/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfCoreInline>) · `7940ae6acfd2`<br>

- [x] **PDF-L-042　旋转行以字形方向定位和续写**　本构建通过<br>
  在 Turn 和空格之间插入 X，拖选新字再撤销、重做。<br>
  样本 A。在 Turn 后插 X，测量首尾插入线的基线 30.9998°。沿字形拖选仅 X，提交、撤销、重做和重开，TurnX type 的方向和起点、Unchanged footer 均保持。<br>
  [pdfCoreInline](<../tmp/pdf-wps-20261215/final/pdfCoreInline/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfCoreInline>) · `7940ae6acfd2`<br>

- [x] **PDF-L-045　消除字体摘要与清除格式按钮的重叠**　本构建通过<br>
  在 1490 × 985 的 A 编辑页双击 BOLD，按零基索引删除 `[4,8)` 得 PlaiLD Italic，在 L 后提交 Z，选 D 粘贴 -X。核对 PlaiLZ-X Italic 上方两行控件。<br>
  样本 A。1490 × 985，输入 PlaiLZ-X Italic 后五处字形与清除格式的相交面积均为 0，五个命中点可达，摘要支持键盘焦点。通过撤销、重做与保存重开。<br>
  [pdfMixedStyleDraft](<../tmp/pdf-wps-20261215/final/pdfMixedStyleDraft/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfMixedStyleDraft>) · `7940ae6acfd2`<br>

- [x] **PDF-L-046　让字体、字号和字色在文字页直接可读**　本构建通过<br>
  在红字、蓝字、普通黑字之间连续点击，再用方向键移动插入点。<br>
  样本 A。光标键经过 Plain、BOLD 和 Italic，顶部跟随当前片段显示字体、颜色与 20、23、17 pt，保留空格。<br>
  [pdfLocalDirect](<../tmp/pdf-wps-20261215/final/pdfLocalDirect/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalDirect>) · `7940ae6acfd2`<br>

- [x] **PDF-L-047　混合选区只改用户点过的属性**　本构建通过<br>
  框选 Plain 末尾、BOLD 和 Italic 开头，单独调整字号，打开字色后取消。<br>
  样本 A。实拖 Plain 尾部、BOLD 和 Italic 开头。仅选区改 8 pt，逐字符核对未改变字体和颜色，混合状态保留。打开字色后取消，选区不丢，撤销和重做复核全部属性。随后验证独立加粗修改并保存重开。<br>
  [pdfTextStyleCombos](<../tmp/pdf-wps-20261215/final/pdfTextStyleCombos/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfTextStyleCombos>) · `7940ae6acfd2`<br>

- [x] **PDF-L-055　点一下直接输入，由文字自然撑开新框**　本构建通过<br>
  A 在红字右边空白处用插入文字点一次，输入 Local Pdf 27，再追加字符。<br>
  样本 A。空白点击后取消无历史。重新输入 Local Pdf 27 后追加 X，框宽约 30 → 131 → 146 px，新增行位于 (260,268)。撤销、重做、保存重开、继续编辑通过。<br>
  [pdfLocalPlace](<../tmp/pdf-wps-20261215/final/pdfLocalPlace/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalPlace>) · `7940ae6acfd2`<br>

- [x] **PDF-L-057　插入工具与点原字之间可预期地切换**　本构建通过<br>
  A 新增一框后点回 BOLD，再点空白，观察按钮按下态及光标。<br>
  样本 A。放置按钮按下后点击 BOLD，进入原文编辑，按钮解除。退出改字再点空白不放置对象，历史仅保留新增行。<br>
  [pdfLocalPlace](<../tmp/pdf-wps-20261215/final/pdfLocalPlace/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalPlace>) · `7940ae6acfd2`<br>

- [x] **PDF-L-062　图片旁有随选区出现的快捷条**　本构建通过<br>
  A 点图片空白区域，从右边直接找裁剪、替换与退出。再选白字。<br>
  样本 A、F。选中渐变图三次，裁剪、替换与退出均随图出现。工具条与八个手柄水平净距约 11 px。实点进入裁剪，取消、退出并双击白字后，图片条和尺寸输入均移除。整页适配时选中不改变页面坐标。<br>
  [pdfLocalPicture](<../tmp/pdf-wps-20261215/final/pdfLocalPicture/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalPicture>) · `7940ae6acfd2`　[pdfImageTransform](<../tmp/pdf-wps-20261215/final/pdfImageTransform/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfImageTransform>) · `7940ae6acfd2`<br>

- [x] **PDF-L-063　宽高和锁定比例在图片页可见**　本构建通过<br>
  A 选中渐变图，先核对 230 × 60 pt，再锁定比例把宽改成 115 pt。<br>
  样本 A、F。100% 及适应整页都显示 230 × 60 pt。锁定后输入 115 联动到 30，解锁单改高到 48。两步撤销和重做后保存重开，AST 复核 115 × 48 pt。<br>
  [pdfLocalPicture](<../tmp/pdf-wps-20261215/final/pdfLocalPicture/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalPicture>) · `7940ae6acfd2`　[pdfImageTransform](<../tmp/pdf-wps-20261215/final/pdfImageTransform/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfImageTransform>) · `7940ae6acfd2`<br>

- [x] **PDF-L-066　裁剪预览和实写目标都是当前实例**　本构建通过<br>
  F 在 PLATE-1 选择与第 2 页共用资源的图，只改一个实例的裁剪与图内偏移。<br>
  样本 F。在第 1 页第二个图像实例检查替换、取消、实写和裁剪。拖裁剪窗后 Esc 对照 AST，再固定可见范围移动图内位图。应用一次，撤销、重做和保存重开后偏移和裁剪一致。两页其他实例保留原变换、裁剪与透明度。<br>
  [pdfInPlacePictureEditing](<../tmp/pdf-wps-20261215/final/pdfInPlacePictureEditing/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfInPlacePictureEditing>) · `7940ae6acfd2`<br>

- [x] **PDF-L-071　分清插入文字、文字批注和文本框**　本构建通过<br>
  在 A 空白处依次放原生文字和两种可用的批注文字，并查看审阅列表。<br>
  样本 A。分别使用文字、便笺、文本框，检查放置光标。Local body 可重入、搜索，取消批注无残留。列表只见 Gate note 与 Box note，批注外观在 AST 带来源且无正文编辑目标。逐项撤销重做和保存关闭重开。<br>
  [pdfLocalObjects](<../tmp/pdf-wps-20261215/final/pdfLocalObjects/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalObjects>) · `7940ae6acfd2`<br>

- [x] **PDF-L-077　提供只影响查看的批注总开关**　本构建通过<br>
  C 先逐页查看黄色便笺、蓝框及审阅列表，再隐藏和显示。<br>
  样本 C。两页四条逐个检查纸面命中，隐藏后四个热区均退出，卡片仍可读，恢复后均在原处。验证便笺像素变化和恢复，查看过程无保存状态变化。<br>
  [pdfLocalHidden](<../tmp/pdf-wps-20261215/final/pdfLocalHidden/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalHidden>) · `7940ae6acfd2`　[pdfLocalReview](<../tmp/pdf-wps-20261215/final/pdfLocalReview/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReview>) · `7940ae6acfd2`<br>

- [x] **PDF-L-078　把临时显隐和保存隐藏属性区分开**　本构建通过<br>
  C 选择一条执行现有隐藏选中批注，再试视图开关、撤销与重开。<br>
  样本 C、26、H。保存隐藏只针对 Check gate clearance，确认有保存范围说明。视图开关不能恢复 noview，撤销重做与重开核验，另检查三条待遮盖标记及 H 中的真实字段不被隐藏。<br>
  [pdfLocalHidden](<../tmp/pdf-wps-20261215/final/pdfLocalHidden/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalHidden>) · `7940ae6acfd2`　[pdfLocalMarked](<../tmp/pdf-wps-20261215/final/pdfLocalMarked/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalMarked>) · `7940ae6acfd2`　[pdfLocalLayers](<../tmp/pdf-wps-20261215/final/pdfLocalLayers/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalLayers>) · `7940ae6acfd2`<br>

- [x] **PDF-L-079　高亮后列表立刻出现原文摘录**　本构建通过<br>
  C 第 2 页拖选 Check the lift clearance，松手后立即查看列表，再撤销。<br>
  样本 C。在第 2 页拖选 Check the lift clearance，卡片摘录与色块 #ffeb33 相符。计数 2→3→2，原有批注、作者不变。已重做并重开副本核对四边形。<br>
  [pdfLocalQuote](<../tmp/pdf-wps-20261215/final/pdfLocalQuote/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalQuote>) · `7940ae6acfd2`<br>

- [x] **PDF-L-087　从卡片单击定位并就地回复**　本构建通过<br>
  C 在第 1 页点第 2 页的 Review lift clearance，输入回复后取消，再提交一次。<br>
  样本 C。第 1 页单击第 2 页 Review lift clearance 卡片即出现回复入口，取消仍选中。确认产生一条子回复，父对象和作者不变。已撤销、重做、保存和重开核对。<br>
  [pdfLocalReview](<../tmp/pdf-wps-20261215/final/pdfLocalReview/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReview>) · `7940ae6acfd2`<br>

- [x] **PDF-L-093　让永久旋转的范围说明有独立底色**　本构建通过<br>
  在 1510 × 875 深色窗口选 E 第 1、2、5 页，打开左栏旋转菜单。对照缩略图白底和页外深色区再查看。<br>
  样本 E。深、浅主题分别实测说明文字完整落在背景框内，背景 alpha 都是 255。<br>
  [pdfLocalGrid](<../tmp/pdf-wps-20261215/final/pdfLocalGrid/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalGrid>) · `7940ae6acfd2`<br>

- [x] **PDF-L-094　给页面组织一个宽区多列视图**　本构建通过<br>
  E 点击页面工具并进入组织，展开和收起左右栏。<br>
  样本 E。两侧窗格收起和展开分别从页面页签进入。六卡片的纸面、标签与方向保留，横向多列可调大小。阅读缩略图单击导航至 ii，网格退出还原该页及窗格。<br>
  [pdfLocalGridRoute](<../tmp/pdf-wps-20261215/final/pdfLocalGridRoute/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalGridRoute>) · `7940ae6acfd2`　[pdfLocalGrid](<../tmp/pdf-wps-20261215/final/pdfLocalGrid/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalGrid>) · `7940ae6acfd2`<br>

- [x] **PDF-L-095　在顶部同时显示选中范围和总页数**　本构建通过<br>
  E 先选 1，Shift 到 2，⌘ 加上 5，再单独取消第 2 页。<br>
  样本 E。鼠标点选、Shift 和 ⌘ 增减选区，依次显示 1、1-2、1-2,5、1,5。总数为 6，选中框和物理页码一致。<br>
  [pdfLocalGrid](<../tmp/pdf-wps-20261215/final/pdfLocalGrid/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalGrid>) · `7940ae6acfd2`<br>

- [x] **PDF-L-097　区分当前页角度与所选页相对旋转**　本构建通过<br>
  E 当前页在 ii，组织区选 1、2、5，同时查看顶栏角度框、左栏旋转和阅读旋转。<br>
  样本 E。从 ii 阅读旋转时 AST 页角度不变。组织选 1-2,5，顶栏当前页角度和所有选中页左右旋分开标明，1、4 两页相对左旋由 0° 和 90° 变为 270° 和 0°，撤销及三页右旋另核。<br>
  [pdfLocalGridRoute](<../tmp/pdf-wps-20261215/final/pdfLocalGridRoute/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalGridRoute>) · `7940ae6acfd2`　[pdfLocalGrid](<../tmp/pdf-wps-20261215/final/pdfLocalGrid/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalGrid>) · `7940ae6acfd2`<br>

- [x] **PDF-L-098　三页一次旋转与一次撤销**　本构建通过<br>
  E 按上述范围右旋、撤销、重做、保存重开。<br>
  样本 E。三页相对旋转一次，历史游标 0→1→0→1。撤销、重做均保留选区，重开实际副本后读取 90/90/0/90/90/0。<br>
  [pdfLocalGrid](<../tmp/pdf-wps-20261215/final/pdfLocalGrid/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalGrid>) · `7940ae6acfd2`<br>

- [x] **PDF-L-111　把填写和设计的状态放在显眼位置**　本构建通过<br>
  H 从填写字段切到设计字段，再切回。观察右上工具、指针及当前字段。<br>
  样本 H。填写和设计按钮具有互斥按下态。顶部状态跟随字段，设计可见字段手柄，通过退出返回填写，完成填写后回到普通模式。<br>
  [pdfLocalForm](<../tmp/pdf-wps-20261215/final/pdfLocalForm/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalForm>) · `7940ae6acfd2`<br>

- [x] **PDF-L-112　填入后点击空白并退出**　本构建通过<br>
  H 第 2 页点击 Next value，全选粘贴 QA27，点空白再退出并重新进入。<br>
  样本 H。第 2 页真实系统剪贴板向字段粘贴 QA27，点击页内空白提交一次。退出仍保留当前值，磁盘原文件未变。再进入、撤销、重做、保存重开均核对。<br>
  [pdfLocalForm](<../tmp/pdf-wps-20261215/final/pdfLocalForm/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalForm>) · `7940ae6acfd2`<br>

- [x] **PDF-L-113　高亮、焦点和真实字段底色分层**　本构建通过<br>
  在 H 先开关高亮，再填写，切换深浅主题并预览打印，最后打开 A。<br>
  样本 H、A。关闭与打开提示未改变纸张像素。填写 Blue proof 后切换主题重新预览，两份两页打印文件经独立渲染全页一致。撤销重做、保存重开值仍为 Blue proof，打开 A 无可用高亮入口。<br>
  [pdfLocalLayers](<../tmp/pdf-wps-20261215/final/pdfLocalLayers/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalLayers>) · `7940ae6acfd2`<br>

- [x] **PDF-L-118　签名图样和证书签署分开**　本构建通过<br>
  在 30 试输入签名外观并拖动旋转，再查看数字签名入口。<br>
  样本 30、31。30 放置输入图样、调整尺寸及旋转、撤销重做、保存重开，图像一致且仍无证书签名。31 在数字签名入口用两枚测试证书逐次签署，重读实际副本显示第 2、3 次修订有效。另用 OpenSSL 核对 CMS 签名内容完整性，未以测试证书推断身份可信。<br>
  [pdfSignaturePlacement](<../tmp/pdf-wps-20261215/final/pdfSignaturePlacement/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfSignaturePlacement>) · `7940ae6acfd2`　[signing](<../tmp/pdf-wps-20261215/final/signing/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/signing>) · `7940ae6acfd2`　[CMS 独立核对](<../tmp/pdf-wps-20261215/final/cms-ok.txt>)<br>

- [x] **PDF-L-119　把字段名、说明、当前值和默认值分清**　本构建通过<br>
  H 将第 2 页改为 QA27，进入设计并选中 next。<br>
  样本 H。属性区同时核对 next、Second page field、QA27、Next value。关闭重开后 AST 的 name、alternateName、value、defaultValue 与四个值一一相符。<br>
  [pdfLocalForm](<../tmp/pdf-wps-20261215/final/pdfLocalForm/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalForm>) · `7940ae6acfd2`<br>

- [x] **PDF-L-128　混合页避免两层相同文字**　本构建通过<br>
  混合识别样本框选已有原字和相邻扫描行，写入文字层后搜索、选择并复制。<br>
  样本 混合识别样本。两次框选原字及扫描行，确认原字过滤和第二次替换重叠文字层的提示。各自写入、撤销、重做、保存、关闭重开。跨来源检索、选择与复制 ALPHA SCANNED BRAVO 一次，AST 逐行核验 NATIVE ALPHA 及 SCANNED BRAVO 各一。<br>
  [pdfLocalRegion](<../tmp/pdf-wps-20261215/final/pdfLocalRegion/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalRegion>) · `7940ae6acfd2`　[pdfMixedOcr](<../tmp/pdf-wps-20261215/final/pdfMixedOcr/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfMixedOcr>) · `7940ae6acfd2`<br>

- [x] **PDF-L-133　没有可应用标记时阻止空导出**　本构建通过<br>
  先在 A 打开保护，再在 26 里查看带标记状态，撤回一条后回到导出页。<br>
  样本 A、26。A 无标记时解释原因且下载禁用。26 的选择清单逐项核对物理页和坐标，显示 4 条。撤回首页第 1 条后只列原第 2 至第 4 条。撤销、重做、再次撤销核对标记计数。<br>
  [pdfLocalMarked](<../tmp/pdf-wps-20261215/final/pdfLocalMarked/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalMarked>) · `7940ae6acfd2`<br>

- [x] **PDF-L-134　预览与实际脱敏副本分开核对**　本构建通过<br>
  26 对照当前标记和预览，再按样本选定范围导出，关闭原件后打开新文件。<br>
  样本 A、26。第 1 页选择首个标记，对照两张不同的外观图、原文仍可读提示、可搜索内容和两种替代文字。导出 1、2、4 项，关闭原件，从文件树重开下载件并核验。搜索、解码和字节检查均未发现四项敏感内容，RIGHT SURVIVES 保留。仅一轮交叉引用，原件字节相同。原样本存在交叉引用流自身索引缺项，qpdf 读取时提示并正常解码。<br>
  [pdfLocalMarked](<../tmp/pdf-wps-20261215/final/pdfLocalMarked/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalMarked>) · `7940ae6acfd2`<br>

- [x] **PDF-L-139　打印独立决定批注和字段外观**　本构建通过<br>
  D 分别开关批注与表单，导出并重读打印版，与两种主题的页面图片对照。<br>
  样本 D、H。批注、字段四种组合分别导出并回读。检查两种主题及只开一项的像素变化。H 在设计手柄、搜索高亮、全部开启三种状态下两页渲染相同，四种打印开关组合像素结果互异。<br>
  [pdfOutputForms](<../tmp/pdf-wps-20261215/final/pdfOutputForms/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfOutputForms>) · `7940ae6acfd2`　[pdfLocalLayers](<../tmp/pdf-wps-20261215/final/pdfLocalLayers/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalLayers>) · `7940ae6acfd2`<br>

- [x] **PDF-L-140　关闭试改文件时明确保存对象**　本构建通过<br>
  A 改一词，分别走取消、放弃和保存副本。47 在磁盘原件发生变化时重复。<br>
  样本 A、47。A 关闭时显示文件名、未保存状态与四个选择。取消保留 RED，放弃重开仍是 BOLD。再次改词后「保存副本并关闭」，重开副本为 RED，原件字节未改。47 模拟独立磁盘变更，取消、恢复并另存草稿，单独重读副本和磁盘版。<br>
  [pdfDrafts](<../tmp/pdf-wps-20261215/final/pdfDrafts/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfDrafts>) · `7940ae6acfd2`　[pdfLocalClose](<../tmp/pdf-wps-20261215/final/pdfLocalClose/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalClose>) · `7940ae6acfd2`<br>


## P1 · 73 项

- [x] **PDF-L-001　让编辑态的打印预览容易找到**　本构建通过<br>
  在 H 的阅读态找到打印预览，再进入编辑、展开属性并查找同一命令。<br>
  样本 H、A。从阅读工具栏进入打印预览，再在展开属性的填写、设计和搜索中以固定打印预览按钮打开。只有点导出才产生文件，预览窗口另有独立打印动作。<br>
  [pdfLocalLayers](<../tmp/pdf-wps-20261215/final/pdfLocalLayers/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalLayers>) · `7940ae6acfd2`<br>

- [x] **PDF-L-002　把常用工具留在同一位置**　本构建通过<br>
  依次打开开始、编辑、批注、图片格式和字段设计，找手型与选择。<br>
  样本 A、H。开始、编辑、批注、图片格式、设计五种工具区实际点击手型和选择。按钮横坐标 56、93，切出便笺后绘制状态消失，未写入。<br>
  [pdfLocalTools](<../tmp/pdf-wps-20261215/final/pdfLocalTools/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalTools>) · `7940ae6acfd2`<br>

- [x] **PDF-L-005　区分主动作与下拉箭头**　本构建通过<br>
  在编辑页检查插图、超链接、形状，在批注页检查高亮。依次点图标、箭头并按 Esc。<br>
  样本 A。真实点击四个下拉箭头，对照菜单，再按 Esc 核对工具状态。分别触发图片选择、链接编辑、矢量表单、文字高亮，取消操作文件及历史未动。<br>
  [pdfLocalSplit](<../tmp/pdf-wps-20261215/final/pdfLocalSplit/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalSplit>) · `7940ae6acfd2`<br>

- [x] **PDF-L-006　固定命令也要跟随当前选区**　本构建通过<br>
  在 A 给图片替换固定入口，切到另一张图、文字框和 H 字段，再切回。<br>
  样本 A、H、F、加密权限副本。从 A 的编辑页用右键固定图片替换，取消预览后选 Italic，换 H 字段和禁止修改的副本，核对停用及权限提示。在 F 先取消第一处、确认第二处，核对原处及第二页，撤销重做、保存重开。回 A 后再次选中图片并解除固定。<br>
  [pdfLocalPin](<../tmp/pdf-wps-20261215/final/pdfLocalPin/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalPin>) · `7940ae6acfd2`<br>

- [x] **PDF-L-010　提供直达首页和末页的按钮**　本构建通过<br>
  在 B 第 5 页分别点到末页和首页，换到单页 A。<br>
  样本 A、B。从 B 第 5 页分别到末页和首页，边界翻页按钮停用。打开 A 逐个点击四个翻页动作，仍在第 1 页，历史为零，原件相同。<br>
  [pdfLocalPager](<../tmp/pdf-wps-20261215/final/pdfLocalPager/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalPager>) · `7940ae6acfd2`<br>

- [x] **PDF-L-011　把单双页与连续滚动拆成两个选择**　本构建通过<br>
  E 在 DIVIDER 先开连续，再单双页切换，在双页下单独关闭连续。<br>
  样本 E。DIVIDER 开连续后切对页，关独立封面，确认第 3、4 页同屏。单独关连续，再单双页互切，连续状态未被联动改变。<br>
  [pdfLocalReading](<../tmp/pdf-wps-20261215/final/pdfLocalReading/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReading>) · `7940ae6acfd2`<br>

- [x] **PDF-L-012　混合方向的对页保持阅读锚点**　本构建通过<br>
  E 让 DIVIDER 与 CAL-8 同屏，收放查找栏，改为适宽后回到适页。<br>
  样本 E。开合查找、适宽、适页前后检查纸面比例 612/792 和 540/726，左页标题仍在视口，双击右页 Calibration 原字选中原词。<br>
  [pdfLocalReading](<../tmp/pdf-wps-20261215/final/pdfLocalReading/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReading>) · `7940ae6acfd2`<br>

- [x] **PDF-L-013　底部就地调节比例**　本构建通过<br>
  在页面底部尝试减、拖动、加及切回 1∶1，然后在上方输入比例。<br>
  样本 E。从底部减小、拖动及放大，每步上下栏读数相等。按新比例实际双击精准选中 Divider，再恢复 100% 和手填 135%。<br>
  [pdfLocalReading](<../tmp/pdf-wps-20261215/final/pdfLocalReading/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReading>) · `7940ae6acfd2`<br>

- [x] **PDF-L-014　适应比例与手动比例可辨**　本构建通过<br>
  E 分别在适页及手填 135% 下开关侧栏，再改变窗口宽度。<br>
  样本 E。适应整页时窗口从 1536 × 958 变为 1282 × 750 后重算并还原，适宽时侧栏开合改变比例。手填 135% 后调整侧栏和窗口，顶部与底部始终同值。<br>
  [pdfLocalReading](<../tmp/pdf-wps-20261215/final/pdfLocalReading/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReading>) · `7940ae6acfd2`<br>

- [x] **PDF-L-015　区分旋转视图和写入页面**　本构建通过<br>
  先旋转 E 的阅读视图，再从页面工具旋转选中页，分别退出重开。<br>
  样本 E。阅读视图顺时针转 90°，临时角度与关闭复位说明可读，历史仍为零，重开视图恢复且原件字节未改。页面网格显示永久范围 1–2、5，取消及确认后逐页检查角度，整组撤销重做，保存重开确认只有选定页转向。<br>
  [pdfLocalView](<../tmp/pdf-wps-20261215/final/pdfLocalView/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalView>) · `7940ae6acfd2`　[pdfLocalGrid](<../tmp/pdf-wps-20261215/final/pdfLocalGrid/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalGrid>) · `7940ae6acfd2`<br>

- [x] **PDF-L-017　缩略图大小独立调节**　本构建通过<br>
  E 在左栏缩小、放大缩略图，然后选中 CAL-8，检查正文比例和活动框。<br>
  样本 E。左栏滑块缩至约 79 px 再放大至约 146 px，点击 CAL-8 活动框和页码同步，正文始终 135%。<br>
  [pdfLocalReading](<../tmp/pdf-wps-20261215/final/pdfLocalReading/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReading>) · `7940ae6acfd2`<br>

- [x] **PDF-L-021　搜索框有清空和选项反馈**　本构建通过<br>
  E 从空查询到 page，切换大小写或整词条件，再清空。<br>
  样本 E、混合识别样本。全词开关显示按下，清空后查询值、命中列表、页面标记和计数导航同时清除。<br>
  [pdfLocalReplace](<../tmp/pdf-wps-20261215/final/pdfLocalReplace/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReplace>) · `7940ae6acfd2`　[pdfMixedOcr](<../tmp/pdf-wps-20261215/final/pdfMixedOcr/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfMixedOcr>) · `7940ae6acfd2`<br>

- [x] **PDF-L-023　保留逐条确认和文字来源**　本构建通过<br>
  混合识别样本中同时找到原文与识别文字，再换 E 只确认第 2 与第 6 页。<br>
  样本 E、混合识别样本。混合页核实原文与识别文字来源及禁用说明。E 预览 page 改为 pace 的三处上下文，只确认第 1、3 项。撤销后命中 2、3、6，重做并保存重开后第 3 页原词未变。<br>
  [pdfLocalReplace](<../tmp/pdf-wps-20261215/final/pdfLocalReplace/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReplace>) · `7940ae6acfd2`　[pdfMixedOcr](<../tmp/pdf-wps-20261215/final/pdfMixedOcr/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfMixedOcr>) · `7940ae6acfd2`<br>

- [x] **PDF-L-024　查找不会接管未完成的输入**　本构建通过<br>
  A 编辑 BOLD 时按 ⌘F，再按 Esc 并输入，另试中文组字中的回车。<br>
  样本 A。双击 BOLD 发起查找，关闭后继续输入。另以未提交的本机文字预览输入查询 Turn 后退出，原稿能输入 R。Chromium 中文组字时回车未提交正文。<br>
  [pdfLocalKeys](<../tmp/pdf-wps-20261215/final/pdfLocalKeys/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalKeys>) · `7940ae6acfd2`　[pdfLocalDirect](<../tmp/pdf-wps-20261215/final/pdfLocalDirect/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalDirect>) · `7940ae6acfd2`<br>

- [x] **PDF-L-028　让直接键入成为可切换的行为**　本构建通过<br>
  在 A 选中文字块，分别开关键入触发编辑，输入一个可见字符，再用 F2。<br>
  样本 A、H。关闭后单键不覆盖，F2 仍打开原块。启用时在 Italic 内部键入一次变成 Itxalic。查找框、同一文档的字段和文本框分别接收输入，未生成原生文字草稿。<br>
  [pdfLocalTools](<../tmp/pdf-wps-20261215/final/pdfLocalTools/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalTools>) · `7940ae6acfd2`　[pdfLocalKeys](<../tmp/pdf-wps-20261215/final/pdfLocalKeys/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalKeys>) · `7940ae6acfd2`<br>

- [x] **PDF-L-029　让文字边界开关靠近编辑处**　本构建通过<br>
  A 关闭候选边界后点 Italic，又切回图片和文字。<br>
  样本 A。切文字边界确认 BOLD 虚线出现、消失，关闭时选 Italic 的活动框仍在，切图片后返回，F2 可进入，未保存。<br>
  [pdfLocalKeys](<../tmp/pdf-wps-20261215/final/pdfLocalKeys/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalKeys>) · `7940ae6acfd2`　[pdfLocalDirect](<../tmp/pdf-wps-20261215/final/pdfLocalDirect/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalDirect>) · `7940ae6acfd2`<br>

- [x] **PDF-L-033　切换时让鼠标和键盘给出同一提示**　本构建通过<br>
  H 停在同一点，依次切换上述工具，然后用 Tab 进入字段，旋转视图再试。<br>
  样本 H、F。在 H 相同重叠点检查批注、设计、填写及键盘命中，四个方向下检查指针轮廓、透明命中层与 Tab 后的第二页，再反向回第一字段。另验正文、阅读链接、字段变换落盘。<br>
  [pdfModeHover](<../tmp/pdf-wps-20261215/final/pdfModeHover/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfModeHover>) · `7940ae6acfd2`　[pdfModeRouting](<../tmp/pdf-wps-20261215/final/pdfModeRouting/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfModeRouting>) · `7940ae6acfd2`<br>

- [x] **PDF-L-034　剪贴板跟随真实输入焦点**　本构建通过<br>
  H 在字段中复制前四个字符并替换后四个，再以同样方式操作文本框批注。<br>
  样本 H。实际系统粘贴到字段得到 OrigOrig，Tab 写回一次。文本框原生粘贴成 witness witness。分开撤销、重做，保存关闭重开核对 Same place 与 Link 内容不变。<br>
  [pdfClipboardRouting](<../tmp/pdf-wps-20261215/final/pdfClipboardRouting/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfClipboardRouting>) · `7940ae6acfd2`<br>

- [x] **PDF-L-043　跨样式换行后核对真正的行归属**　本构建通过<br>
  A 在整行续排下跨 Plain 与 BOLD 删除、粘贴，再插入两行，检查蓝色尾段。<br>
  样本 A。原生剪贴板跨 Plain/BOLD 退格后粘贴 la，再插两处换行。预览指出字符 7–8 与图片冲突，上移 14 后可提交。基线 278、250.4、222.8，末段蓝色 17 pt 未变，手动换行 2、折行 0。撤销恢复各段，重做与保存重开一致。<br>
  [pdfLocalLines](<../tmp/pdf-wps-20261215/final/pdfLocalLines/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalLines>) · `7940ae6acfd2`<br>

- [x] **PDF-L-044　原字体不能覆盖新字符时保住草稿**　本构建通过<br>
  用 40 或 87 的受限字形输入原字库以外的字符，再试选择本地可嵌入字体。<br>
  样本 87、HarborFixture 字体。将原第 6–13 个字符换为中文，缺字错误保留草稿并给出原范围。禁嵌字体不可应用，可嵌字体预览后取消仍是原草稿和零历史，再确认一次，左右文字与页脚不变。撤销重做、保存重开均核验。<br>
  [pdfLocalFont](<../tmp/pdf-wps-20261215/final/pdfLocalFont/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalFont>) · `7940ae6acfd2`　[pdfEmbeddedFont](<../tmp/pdf-wps-20261215/final/pdfEmbeddedFont/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfEmbeddedFont>) · `7940ae6acfd2`<br>

- [x] **PDF-L-048　字号框同时支持常用中文字号和 pt**　本构建通过<br>
  用 H 的小四与 A 的 17、23 对照，键入数值并点击增减字号。<br>
  样本 A、H。A 选 Italic、BOLD 回显 17、23 pt，非法 0 恢复原值并提示范围。输入 17 pt，增减各 1 pt。H 选 Payment 输入小四及五号，分别读出 12、10.5 pt。逐步撤销、重做、保存重开，保留原文。<br>
  [pdfLocalSize](<../tmp/pdf-wps-20261215/final/pdfLocalSize/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalSize>) · `7940ae6acfd2`　[pdfLocalSizeH](<../tmp/pdf-wps-20261215/final/pdfLocalSizeH/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalSizeH>) · `7940ae6acfd2`　[pdfTextStyleCombos](<../tmp/pdf-wps-20261215/final/pdfTextStyleCombos/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfTextStyleCombos>) · `7940ae6acfd2`<br>

- [x] **PDF-L-049　把常用字形修饰提升为直接按钮**　本构建通过<br>
  A 部分选中 RED，分别试下划线、删除线、上标和下标，再清除。<br>
  样本 A。只选 RED 的 RE，打开正文下划线和删除线，切换上标和下标，再恢复正常基线并清除。逐步确认 D 无修饰、正文按下状态与批注数，七步撤销重做、保存重开核对原文与基线。<br>
  [pdfLocalDecoration](<../tmp/pdf-wps-20261215/final/pdfLocalDecoration/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalDecoration>) · `7940ae6acfd2`<br>

- [x] **PDF-L-050　区分文字底色和审阅高亮**　本构建通过<br>
  A 在改字时尝试文字底色，再在批注中高亮同一段。<br>
  样本 A。对 RE 试用文字底色，明确说明现有原生文字不能在改字、换行和移框时可靠保留底色，不生成填充或批注。本项按清单中的限制提示路径验证。批注高亮同段只生成一个 Highlight，验证撤销、重做、保存重开。<br>
  [pdfLocalDecoration](<../tmp/pdf-wps-20261215/final/pdfLocalDecoration/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalDecoration>) · `7940ae6acfd2`<br>

- [x] **PDF-L-051　把格式刷做成连续的取样与应用**　本构建通过<br>
  从 BOLD 吸取格式，在 Plain 的两个字母上刷入，然后按 Esc。<br>
  样本 A。从 BOLD 连续取样，先刷 P 再刷 l，逐字核对 23 pt、粗体、颜色、未选字符和原文。Esc 后切换 Italic 未新增写入，两步撤销与重做、保存重开一致。<br>
  [pdfLocalBrush](<../tmp/pdf-wps-20261215/final/pdfLocalBrush/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalBrush>) · `7940ae6acfd2`<br>

- [x] **PDF-L-052　让段落对齐和缩进有直接预览**　本构建通过<br>
  87 多行块分别选居中、右对齐、两端对齐，再改首行缩进。<br>
  样本 87、两段中文。原生排版面板依次切换居中、右对齐、两端对齐，测量行左缘、宽度、首行 17 pt 与续行 0 pt。应用后按行比对 AST 与预览，页脚独立，撤销重做、保存重开。<br>
  [pdfLocalLayout](<../tmp/pdf-wps-20261215/final/pdfLocalLayout/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalLayout>) · `7940ae6acfd2`　[pdfTextBlock](<../tmp/pdf-wps-20261215/final/pdfTextBlock/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfTextBlock>) · `7940ae6acfd2`　[pdfCoreParagraphs](<../tmp/pdf-wps-20261215/final/pdfCoreParagraphs/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfCoreParagraphs>) · `7940ae6acfd2`<br>

- [x] **PDF-L-053　行距、字距和首行缩进分开调**　本构建通过<br>
  87 先改行距再改字距，最后归零首行缩进，观察相邻行和超框提示。<br>
  样本 87、两段中文。先将基线间距从 30 改至 34 pt，再设字距 1.25 pt，缩块高到 29 验证超框禁用，扩大后首行缩进归零。应用、撤销重做及重开检查逐行落点、字距和未改页脚。<br>
  [pdfLocalLayout](<../tmp/pdf-wps-20261215/final/pdfLocalLayout/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalLayout>) · `7940ae6acfd2`　[pdfTextBlock](<../tmp/pdf-wps-20261215/final/pdfTextBlock/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfTextBlock>) · `7940ae6acfd2`　[pdfCoreParagraphs](<../tmp/pdf-wps-20261215/final/pdfCoreParagraphs/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfCoreParagraphs>) · `7940ae6acfd2`<br>

- [x] **PDF-L-056　保留拖框限定行宽的另一种插法**　本构建通过<br>
  B 拖出窄框，输入 Placed native text 和 Here is line two，调整框宽。<br>
  样本 B、A。B 拖出约 78 pt 宽窄框，输入 Placed native text 和 Here is line two，确认自动折行。将结束边加宽约 80 pt 后只剩手动换行，左锚、12 pt 字形、14.4 pt 基线间距不变，逐步撤销重做并保存重开。A 对照点放自增宽。<br>
  [pdfLocalBox](<../tmp/pdf-wps-20261215/final/pdfLocalBox/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalBox>) · `7940ae6acfd2`　[pdfLocalPlace](<../tmp/pdf-wps-20261215/final/pdfLocalPlace/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalPlace>) · `7940ae6acfd2`<br>

- [x] **PDF-L-058　用边缘移动，用框内拖选**　本构建通过<br>
  A 在框内、边线及短边手柄分别水平拖动，比较起点、选文和字形。<br>
  样本 A。同一行分别在框内水平拖选 BOLD、底边水平拖动、结束边手柄向右调宽。逐段检查原字号、字幅、位置，调整宽度时左锚不变，两步撤销重做、保存重开与预期一致。<br>
  [pdfLocalEdges](<../tmp/pdf-wps-20261215/final/pdfLocalEdges/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalEdges>) · `7940ae6acfd2`<br>

- [x] **PDF-L-059　为多文字框增加就近对齐**　本构建通过<br>
  B 多选三个不同行宽的文字块，尝试左、居中、底部对齐及等距分布。<br>
  样本 B。选 Operations report、Record NB-001、Verify 三块，只有两块时等距不可用。就地按选区外框左对齐、水平居中、底部对齐及垂直等距，逐次比对原生边界与间距，整步撤销重做，保存重开核验。<br>
  [pdfLocalArrange](<../tmp/pdf-wps-20261215/final/pdfLocalArrange/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalArrange>) · `7940ae6acfd2`<br>

- [x] **PDF-L-060　共同外框能看出各自原方向**　本构建通过<br>
  A 选中斜行和普通行，移动后改单块，再取消。<br>
  样本 A。共同选择 0°、31° 两行，核对独立轮廓和共同变换限制，拖移后两块位移相同、各自角度不变。改单块输入 Q 后取消。撤销、重做、保存重开核对坐标。<br>
  [pdfLocalAngles](<../tmp/pdf-wps-20261215/final/pdfLocalAngles/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalAngles>) · `7940ae6acfd2`<br>

- [x] **PDF-L-064　从图片工具一键回到叠加文字**　本构建通过<br>
  A 选图后点 Image base 或就近的文字工具，然后再点无字部分。<br>
  样本 A。点选图片后直接双击 Image base，进入原生白字时贴边条和图片手柄退出。退出后单击无字区恢复图片的八个手柄。<br>
  [pdfLocalPicture](<../tmp/pdf-wps-20261215/final/pdfLocalPicture/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalPicture>) · `7940ae6acfd2`<br>

- [x] **PDF-L-065　裁剪前后能看懂将留下的部分**　本构建通过<br>
  A 从贴边条或顶栏进裁剪，拖右上角，再按 Esc。<br>
  样本 A。贴边条进入裁剪，拖右上角，检查 8 个裁剪手柄和内外两区的半透明遮罩。Esc 退出后尺寸仍为 230 × 60 pt，核对白字外接框与游标未变。<br>
  [pdfLocalPicture](<../tmp/pdf-wps-20261215/final/pdfLocalPicture/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalPicture>) · `7940ae6acfd2`<br>

- [x] **PDF-L-067　图片旋转、翻转和透明度能连续比较**　本构建通过<br>
  F 旋转图后改变透明度，按水平翻转再撤销。<br>
  样本 F。同一处先转 90°，设为 58%，再水平翻转，逐步核对手柄和属性回显。撤销一层仍为 90°、58%，全撤销后逐步重做，保存重开，核对相邻图和第二页。<br>
  [pdfLocalRotate](<../tmp/pdf-wps-20261215/final/pdfLocalRotate/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalRotate>) · `7940ae6acfd2`<br>

- [x] **PDF-L-068　替换时保留版面和适配预览**　本构建通过<br>
  F 用本地 emerald-plum 和 clearwater 图片交替预览，切换完整适应和填满。<br>
  样本 F、emerald-plum、clearwater。交替预览本地两图。100×60 等比时三模式像素相同，80×50 完整适应与填满实际预览不同。取消两次后仅确认一次，撤销、重做、保存重开检查另一处及次页复用不变。<br>
  [pdfLocalSwap](<../tmp/pdf-wps-20261215/final/pdfLocalSwap/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalSwap>) · `7940ae6acfd2`<br>

- [x] **PDF-L-070　用一个插入入口找到各类对象**　本构建通过<br>
  从 A 的开始页查找插文字、图片、表格、图章、批注、页面及签名。<br>
  样本 A。从开始页对象索引逐一进入文字、图片、表格、形状、图章、批注、空白页、签名外观，核实正文、批注及页面结构标识和各真实入口，逐次退出，历史与文件字节不变。<br>
  [pdfLocalIndex](<../tmp/pdf-wps-20261215/final/pdfLocalIndex/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalIndex>) · `7940ae6acfd2`<br>

- [x] **PDF-L-072　先界定插入表格的本地能力**　本构建通过<br>
  在 A 空白区尝试建 2 行 3 列，输入三格内容，关闭再重开。<br>
  样本 A。虚拟机 A 的 WPS 实建 2×3、填写三格后保存重开。a-table-reopened、a-check.txt 显示正文文字和矩形线。Mokrew 取消一次，再在 (54,127) 建 2×3 写 SUN、SEA、SKY，单步撤销及重做，保存重开核对独立文字、7 条矢量线与原批注数。明确说明保存后不保留可重编的表格模型。<br>
  [pdfLocalTable](<../tmp/pdf-wps-20261215/final/pdfLocalTable/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalTable>) · `7940ae6acfd2`<br>

- [x] **PDF-L-073　明确实线形状与审阅形状的差别**　本构建通过<br>
  C 分别从编辑和批注插入矩形，改变边框并隐藏审阅标记。<br>
  样本 C。正文插入矩形并改为 5 pt 绿边，批注另加 4 pt 虚线 Square。列表找到新批注，隐藏后仍可选正文并调层次，核对批注记录不变。五步撤销、重做，保存重开核对。<br>
  [pdfLocalRectangle](<../tmp/pdf-wps-20261215/final/pdfLocalRectangle/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalRectangle>) · `7940ae6acfd2`<br>

- [x] **PDF-L-074　编辑链接时只选热区，阅读时才跳转**　本构建通过<br>
  H 进入链接编辑，改第一页热区范围，取消一次后再确认，返回阅读。<br>
  样本 H、原生链接样本。编辑态选热区并核对目标第 2 页，右沿拖动先取消再把 x2 从 229 缩至 159。撤销、重做、另存关闭重开后，原范围外点不跳，新范围内点跳至第 2 页，overlap 字段仍是 Original。<br>
  [pdfLocalLink](<../tmp/pdf-wps-20261215/final/pdfLocalLink/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalLink>) · `7940ae6acfd2`　[pdfLinkEdit](<../tmp/pdf-wps-20261215/final/pdfLinkEdit/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLinkEdit>) · `7940ae6acfd2`<br>

- [x] **PDF-L-080　区分选字高亮与矩形高亮**　本构建通过<br>
  A 对斜行及下方空白分别用文字高亮、区域高亮，再改变缩放。<br>
  样本 A、B。选 Turn type 检查 QuadPoints 为 31°，四角空白点击不选中。空白处文字高亮提示改用区域，拖框确认 8 个矩形坐标。两次分别撤销、重做，更改缩放，保存重开对比两处坐标。<br>
  [pdfTextMarkup](<../tmp/pdf-wps-20261215/final/pdfTextMarkup/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfTextMarkup>) · `7940ae6acfd2`<br>

- [x] **PDF-L-081　替换符同时指出原字和建议值**　本构建通过<br>
  在 C 中选中 gate，尝试标为建议替换 dock，再与单独的删除线比较。<br>
  样本 C。WPS 本机用 gate 建议替换 dock，保存重开确认 Caret /Replace 与 StrikeOut /Group、/IRT 配对。Mokrew 拖选 gate、填 dock，审阅卡片和四边形对应，删除后恢复原四条，单独删除线只有一条。撤销重做并重开核对关联，原文始终是 gate。<br>
  [pdfLocalSuggest](<../tmp/pdf-wps-20261215/final/pdfLocalSuggest/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalSuggest>) · `7940ae6acfd2`<br>

- [x] **PDF-L-082　插入符直接落在字缝**　本构建通过<br>
  在 A 红字左侧与斜行中段各插一条建议，另试取消。<br>
  样本 A。先取消一次，再在 BOLD 左侧和 31° 的 Turn type 中段插入两条建议，按原文矩阵校验字缝坐标与正文。逐步撤销、重做，从开始页旋转视图后依次点击两张卡片查看页上标记，保存重开核验。<br>
  [pdfLocalCaret](<../tmp/pdf-wps-20261215/final/pdfLocalCaret/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalCaret>) · `7940ae6acfd2`<br>

- [x] **PDF-L-083　指示批注的目标点和文字框分别可调**　本构建通过<br>
  C 将指示点放在蓝框边，文字说明放到旁边空白，移动说明并撤销。<br>
  样本 C。在蓝框边点 (400,395) 后拖出说明，移动说明框保持引线目标不变。双撤销、双重做和重开后核验。独立检查 /FreeTextCallout、/CL 六坐标、/RD、/LE /OpenArrow、AP 说明和引线，原页 Contents 解码字节一致。WPS 对照见 callout-check.txt。<br>
  [pdfLocalCallout](<../tmp/pdf-wps-20261215/final/pdfLocalCallout/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalCallout>) · `7940ae6acfd2`<br>

- [x] **PDF-L-084　让连续批注的开关可见**　本构建通过<br>
  C 依次试画笔、高亮和形状，在第二处继续操作，再按 Esc。<br>
  样本 C。开启连续批注，画笔、高亮、矩形各写两条，分别核对第二处仍保持工具及提示。第三个矩形拖到一半按 Esc，退出且前两条保留。六步撤销、重做和保存重开均与先前批注快照一致。<br>
  [pdfLocalContinuous](<../tmp/pdf-wps-20261215/final/pdfLocalContinuous/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalContinuous>) · `7940ae6acfd2`<br>

- [x] **PDF-L-086　按页折叠并显示计数**　本构建通过<br>
  C 切到按页查看，折叠第一页，再筛 Ada 并清除筛选。<br>
  样本 C。按页初始两组均为 2/2。折叠第一页筛 Ada，两组均为 1/2，清除后恢复 2/2 且第一页仍折叠。<br>
  [pdfLocalReviewScope](<../tmp/pdf-wps-20261215/final/pdfLocalReviewScope/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReviewScope>) · `7940ae6acfd2`<br>

- [x] **PDF-L-088　列表、对象和查找同时可用**　本构建通过<br>
  C 先筛 Ada，再找 lift，最后选中蓝色方框。<br>
  样本 C。筛 Ada 后给第一条留回复草稿，⌘F 查 lift，清正文查询后点蓝框。筛选排除提示可找回当前对象，清除后原回复仍可继续，取消不写入。<br>
  [pdfLocalReviewFocus](<../tmp/pdf-wps-20261215/retest46/pdfLocalReviewFocus/run.log>) · [证据](<../tmp/pdf-wps-20261215/retest46/pdfLocalReviewFocus>) · `7940ae6acfd2`<br>

- [x] **PDF-L-089　缺失时间时避免虚构日期**　本构建通过<br>
  C 核对没有修改时间的四条，再按时间排序，新增一条后重新查看。<br>
  样本 C。对四条无时间的原批注按时间排序，未知时间保持空白，新增一条有时间的便笺，撤销、重做、保存再开核对原四条未获新时间。<br>
  [pdfLocalReviewTime](<../tmp/pdf-wps-20261215/final/pdfLocalReviewTime/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReviewTime>) · `7940ae6acfd2`<br>

- [x] **PDF-L-090　空文档和无匹配使用不同提示**　本构建通过<br>
  A 查看空列表，C 查一个不存在的词并保留作者条件。<br>
  样本 A、C。A 空批注列表给出文档级提示，无法批量删除。C 限定 Ada 并输入不存在的关键词，未匹配有独立提示，清除后原四条均在。<br>
  [pdfLocalReviewScope](<../tmp/pdf-wps-20261215/final/pdfLocalReviewScope/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReviewScope>) · `7940ae6acfd2`　[pdfLocalReviewEmpty](<../tmp/pdf-wps-20261215/final/pdfLocalReviewEmpty/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReviewEmpty>) · `7940ae6acfd2`<br>

- [x] **PDF-L-091　批量操作先看清范围**　本构建通过<br>
  C 跨页选两条，再切筛选、预览删除和取消。<br>
  样本 C。跨页多选 Ada 和 Omar 两条，再筛 Ada 时列表 2 条、已选 2 条、删除 1 条，明确排除 1 条。删除预览仅列第一页，Esc 取消后原多选可辨，四条批注和文件不变。<br>
  [pdfLocalReviewScope](<../tmp/pdf-wps-20261215/final/pdfLocalReviewScope/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReviewScope>) · `7940ae6acfd2`<br>

- [x] **PDF-L-096　允许输入离散范围反选到网格**　本构建通过<br>
  E 从范围框输入 1-2,5，再输入越界页、重复页和倒序范围。<br>
  样本 E。从输入框选中 1-2,5，再试 7、1,1、3-1。均保留原选区、提示无效、阻止右旋。<br>
  [pdfLocalGrid](<../tmp/pdf-wps-20261215/final/pdfLocalGrid/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalGrid>) · `7940ae6acfd2`<br>

- [x] **PDF-L-099　双击缩略图明确返回阅读位置**　本构建通过<br>
  在多选时双击 DIVIDER，确认回到正文，再进入组织。<br>
  样本 E。选 1-2,5 后双击 DIVIDER，网格收起，正文定位物理 3，重新进入组织仅选中第 3 页。无历史或文件变化。<br>
  [pdfLocalGridRoute](<../tmp/pdf-wps-20261215/final/pdfLocalGridRoute/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalGridRoute>) · `7940ae6acfd2`<br>

- [x] **PDF-L-100　混合标签拖排后引用仍可用**　本构建通过<br>
  E 将 ii 和 CAL-8 一起拖到 CAL-9 后，再跟随 Open Calibration 链接。<br>
  样本 E。真实拖排 ii、CAL-8 至 CAL-9 之后，核对插入提示和顺序 i、DIVIDER、CAL-9、ii、CAL-8、CAL-10。撤销、重做及保存重开后跟随页内链接和书签，均到第 5 页 Calibration。<br>
  [pdfPageReorder](<../tmp/pdf-wps-20261215/final/pdfPageReorder/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfPageReorder>) · `7940ae6acfd2`<br>

- [x] **PDF-L-101　单页与多选的不可用原因**　本构建通过<br>
  A 只有一页时查看删除，E 多选时查看裁剪、替换、删除全部。<br>
  样本 A、E。A 的顶栏和侧栏都禁止删除最后一页，说明至少保留一页。E 全选禁删，删 3、4 前列出 DIVIDER、CAL-8 及 2 → 4 引用，取消不变，另验选定页裁剪。<br>
  [pdfLocalLast](<../tmp/pdf-wps-20261215/final/pdfLocalLast/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalLast>) · `7940ae6acfd2`　[pdfLocalRanges](<../tmp/pdf-wps-20261215/final/pdfLocalRanges/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalRanges>) · `7940ae6acfd2`　[pdfPageCrop](<../tmp/pdf-wps-20261215/final/pdfPageCrop/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfPageCrop>) · `7940ae6acfd2`<br>

- [x] **PDF-L-102　把已选页带到提取、替换和拆分**　本构建通过<br>
  E 选 1、2、5，分别打开提取页面、替换一页、拆分文件，核对是否使用侧栏选择。<br>
  样本 E、分页输出样本。选 1、2、5，抽取预填 1，2，5，拆分预填三个文件，逐组显示 i、ii、CAL-9。替换只列出所选三页，明确指定 5 后核对预览并取消。另核对实际抽取 PDF 和拆分 ZIP。<br>
  [pdfLocalRanges](<../tmp/pdf-wps-20261215/final/pdfLocalRanges/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalRanges>) · `7940ae6acfd2`　[pageCopies](<../tmp/pdf-wps-20261215/final/pageCopies/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pageCopies>) · `7940ae6acfd2`<br>

- [x] **PDF-L-103　导入前标出插入点，预览来源页和去向**　本构建通过<br>
  用 49 和含内部链接的导入样本预览，将旋转页放到两页之间，取消一次再确认。<br>
  样本 49、comparison-50、47、18、56。核对第 1 页之后、第 2 页之前的插入点，缩略图、90° 来源页和链接映射。来源未包含目标时禁止提交。整组预览取消仍为 3 页，确认变 5 页，撤销/重做与保存重开核对第 2 页链接指向第 3 页。<br>
  [pdfPageImport](<../tmp/pdf-wps-20261215/final/pdfPageImport/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfPageImport>) · `7940ae6acfd2`<br>

- [x] **PDF-L-104　在页面分割表单旁预览分割线**　本构建通过<br>
  E 第 4 页设 2 列 1 行，再改为 1 列 2 行。<br>
  样本 E、47。CAL-8 的旋转缩略图在 2×1 和 1×2 间切换，核对左右、上下顺序和页数，取消保留 6 页。另对 47 分割，撤销、重做和重开，核对 CropBox 和实际输出像素。<br>
  [pdfLocalCut](<../tmp/pdf-wps-20261215/final/pdfLocalCut/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalCut>) · `7940ae6acfd2`　[pdfRegionSplit](<../tmp/pdf-wps-20261215/final/pdfRegionSplit/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfRegionSplit>) · `7940ae6acfd2`<br>

- [x] **PDF-L-105　裁剪工具保留跨页范围与警示**　本构建通过<br>
  E 在 CAL-8 拖裁剪框，依次看当前、选定、奇数和全部，按 Esc。<br>
  样本 E。CAL-8 上拖裁剪框，切换当前、选中 2/4、奇数、全部，核对 1/2/3/6 页、90° 方向及边外保留警示。Esc 后逐页框不变。另实改所选、偶数、整本、奇数，撤销重做与保存重开复核。<br>
  [pdfPageCrop](<../tmp/pdf-wps-20261215/final/pdfPageCrop/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfPageCrop>) · `7940ae6acfd2`<br>

- [x] **PDF-L-108　页标签、纸面编号和目录入口分开**　本构建通过<br>
  E 在 DIVIDER 先预览插入可见页码，再看标签及链接目录设置。<br>
  样本 E、91。在 DIVIDER 预览并应用 FOOT-67，标签仍为 DIVIDER。逻辑标签候选显示 3 · DIVIDER → UNIT-23，确认后检查纸面文字坐标不变，两个步骤均撤销重做，重开再核对。目录另有标题和插入点，另验 91 的可跳转目录。<br>
  [pdfLocalLabels](<../tmp/pdf-wps-20261215/final/pdfLocalLabels/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalLabels>) · `7940ae6acfd2`　[pdfLinkedContents](<../tmp/pdf-wps-20261215/final/pdfLinkedContents/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLinkedContents>) · `7940ae6acfd2`<br>

- [x] **PDF-L-114　让日期能在填写流程中直接落位**　本构建通过<br>
  在 H 的已有字段和无字段空白处分别选择本地日期。<br>
  样本 H。点字段预览日期 12/15/2026，取消保持 Original，再提交只写字段。空白处预览可移动说明并取消，确认后新增单一 FreeText。撤销、重做、重开核对日期与批注。<br>
  [pdfLocalDate](<../tmp/pdf-wps-20261215/final/pdfLocalDate/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalDate>) · `7940ae6acfd2`<br>

- [x] **PDF-L-115　无字段表格可以按位置补字**　本构建通过<br>
  在 A 空白处和 D 已有字段上用同一入口填字。<br>
  样本 A、D、H。同一位置填写命令在 D 的 station 上只写 QA-017，原文字仅控件外观值变化，批注总数不变。A 在空白处显式选正文，H 选文字批注，分别核对撤销重做和重开结果。<br>
  [pdfLocalPlaceField](<../tmp/pdf-wps-20261215/final/pdfLocalPlaceField/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalPlaceField>) · `7940ae6acfd2`　[pdfLocalPlaceBody](<../tmp/pdf-wps-20261215/final/pdfLocalPlaceBody/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalPlaceBody>) · `7940ae6acfd2`　[pdfLocalDate](<../tmp/pdf-wps-20261215/final/pdfLocalDate/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalDate>) · `7940ae6acfd2`<br>

- [x] **PDF-L-116　跨页 Tab 不跳入浮动工具**　本构建通过<br>
  15 改变顺序后从末字段向前、向后移动。再在 17 打开下拉列表并按 Esc。<br>
  样本 15、17。顺序改为 p1_c、p1_a、p1_d、p1_b，撤销重做，进填写后正反跨页 Tab 逐项核对焦点和四边均在视口，保存重开重走。17 下拉列表 Esc 取消，原导出值未动。<br>
  [pdfFormTabOrder](<../tmp/pdf-wps-20261215/final/pdfFormTabOrder/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfFormTabOrder>) · `7940ae6acfd2`　[pdfFormInteraction](<../tmp/pdf-wps-20261215/final/pdfFormInteraction/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfFormInteraction>) · `7940ae6acfd2`<br>

- [x] **PDF-L-117　表单数据操作前处理当前输入**　本构建通过<br>
  D 未离开最后一格时导出，再预览导入含未知字段和非法值的数据。<br>
  样本 D、日期字段样本。焦点保留在 inspection.memo 的输入框中直接导出，下载的 XFDF 含 Final B7。导入预览显示 station 当前 NB-032、候选 TEST、非法值 UNLISTED 和未知 external。取消后全表未写入，最后一格可撤销、重做、保存重开。另验不合法输入可修正。<br>
  [pdfLocalData](<../tmp/pdf-wps-20261215/final/pdfLocalData/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalData>) · `7940ae6acfd2`　[pdfFormValidation](<../tmp/pdf-wps-20261215/final/pdfFormValidation/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfFormValidation>) · `7940ae6acfd2`<br>

- [x] **PDF-L-120　双击已选字段进入完整属性**　本构建通过<br>
  H 从第 2 页设计态双击字段，再比较右键属性、属性栏与顶栏入口。<br>
  样本 H、日期字段样本。先单选再双击 next，右键、属性栏、顶栏分别复核同一字段。关闭保留选框，填写态双击仅编辑输入值。<br>
  [pdfLocalField](<../tmp/pdf-wps-20261215/final/pdfLocalField/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalField>) · `7940ae6acfd2`　[pdfLocalLimits](<../tmp/pdf-wps-20261215/final/pdfLocalLimits/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalLimits>) · `7940ae6acfd2`　[pdfFieldGroup](<../tmp/pdf-wps-20261215/final/pdfFieldGroup/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfFieldGroup>) · `7940ae6acfd2`<br>

- [x] **PDF-L-121　字段外观按选择启用和回显**　本构建通过<br>
  在 next 上检查 Helvetica、小四、字色、填充、边框、实线和 1 pt。点击空白再选回。<br>
  样本 H。未选中时字段属性禁用。选中 next 读取 Helvetica 12 pt（小四）、#1a1a1a、白底、1 pt 实线。清空选区再选，改绿字、米色填充、蓝色 2 pt 虚线，撤销重做、保存重开回读原生 DA、MK、BS 及显示。<br>
  [pdfLocalField](<../tmp/pdf-wps-20261215/final/pdfLocalField/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalField>) · `7940ae6acfd2`<br>

- [x] **PDF-L-122　常规页区分只读、必填和可见范围**　本构建通过<br>
  H 查看名称、提示、方向、只读、必填和可见范围，在副本改其中一项并返回填写。<br>
  样本 H。名称冲突在提交前阻止，方向 0°。改提示，勾选只读必填和仅屏幕。当前、默认仍为 Next value，填写禁改。保存重开另导出两版打印 PDF，开启/关闭打印表单时第一页有差异，第二页仅屏幕字段均不出现。<br>
  [pdfLocalField](<../tmp/pdf-wps-20261215/final/pdfLocalField/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalField>) · `7940ae6acfd2`　[pdfLocalFieldPrint](<../tmp/pdf-wps-20261215/final/pdfLocalFieldPrint/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalFieldPrint>) · `7940ae6acfd2`<br>

- [x] **PDF-L-123　编辑长度、多行、对齐与默认显示**　本构建通过<br>
  H 核对 next 左对齐、单行和 40 字符限制，试填第 41 个字符，再重置。<br>
  样本 H、日期字段样本。next 默认左对齐、单行、40 字符。输满再输入第 41 个有定位提示，已提交 40 个字符，默认值不变。重置还原 Next value，两个步骤撤销重做、保存重开。日期样本核对共享值说明。<br>
  [pdfLocalField](<../tmp/pdf-wps-20261215/final/pdfLocalField/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalField>) · `7940ae6acfd2`　[pdfLocalLimits](<../tmp/pdf-wps-20261215/final/pdfLocalLimits/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalLimits>) · `7940ae6acfd2`　[pdfFieldGroup](<../tmp/pdf-wps-20261215/final/pdfFieldGroup/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfFieldGroup>) · `7940ae6acfd2`<br>

- [x] **PDF-L-125　格式与验证联动**　本构建通过<br>
  H 的 next 查看格式为无、默认不验证及不可用的数字范围，再在测试字段试数值格式。<br>
  样本 H、日期字段样本。next 默认为无格式且不验证，上下界禁用。units_a 设置数字 2 位小数时阻止 8–4，提交 1–4，去除格式前明确提示并取消。撤销重做及保存重开核对规则、默认值与当前值。<br>
  [pdfLocalField](<../tmp/pdf-wps-20261215/final/pdfLocalField/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalField>) · `7940ae6acfd2`　[pdfLocalValidation](<../tmp/pdf-wps-20261215/final/pdfLocalValidation/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalValidation>) · `7940ae6acfd2`　[pdfFormValidation](<../tmp/pdf-wps-20261215/final/pdfFormValidation/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfFormValidation>) · `7940ae6acfd2`<br>

- [x] **PDF-L-127　扫描页上能就近找到本地识别**　本构建通过<br>
  05 在图片页单击和双击纸面，再在 A 的真实白字上同样操作。<br>
  样本 05、A、混合识别样本。05 单击、双击图片页后可直接识别当前页或框选本机识别，实测本机语言和结果。A 的白字单击选中原生文字，双击进入正文，不显示扫描入口。<br>
  [pdfLocalOcr](<../tmp/pdf-wps-20261215/final/pdfLocalOcr/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalOcr>) · `7940ae6acfd2`　[pdfLocalRegion](<../tmp/pdf-wps-20261215/final/pdfLocalRegion/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalRegion>) · `7940ae6acfd2`　[pdfMixedOcr](<../tmp/pdf-wps-20261215/final/pdfMixedOcr/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfMixedOcr>) · `7940ae6acfd2`<br>

- [x] **PDF-L-129　选择写入可搜索层还是可见正文**　本构建通过<br>
  同一张扫描页分别预览两种写入，切换到识别结果更正再返回。<br>
  样本 05、A、混合识别样本。05 用本机识别后对同一页先渲染隐形可搜索层，再渲染可编辑正文，显示页号、纸面改变和可编辑性。返回更正后新预览随之更新，取消无文字层。另验混合页实写及保存重开。<br>
  [pdfLocalOcr](<../tmp/pdf-wps-20261215/final/pdfLocalOcr/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalOcr>) · `7940ae6acfd2`　[pdfLocalRegion](<../tmp/pdf-wps-20261215/final/pdfLocalRegion/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalRegion>) · `7940ae6acfd2`　[pdfMixedOcr](<../tmp/pdf-wps-20261215/final/pdfMixedOcr/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfMixedOcr>) · `7940ae6acfd2`<br>

- [x] **PDF-L-130　对失败页单独重试**　本构建通过<br>
  对多页本机识别制造一页语言不可用的情况，保留成功页并重试。<br>
  样本 21、混合识别样本。实机三页本机识别，模拟第 3 页语言不可用请求，Vision 回报 Unsupported recognition language，状态 2/3。修正保留，重试只请求第 3 页，再写入复核结果。<br>
  [pdfMixedOcr](<../tmp/pdf-wps-20261215/final/pdfMixedOcr/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfMixedOcr>) · `7940ae6acfd2`　[pdfCoreOcrRange](<../tmp/pdf-wps-20261215/final/pdfCoreOcrRange/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfCoreOcrRange>) · `7940ae6acfd2`<br>

- [x] **PDF-L-135　无法处理部分 OCR 行时返回原处**　本构建通过<br>
  27 选择不完整识别行的待遮盖标记，检查提示，改为完整且可处理的范围。<br>
  样本 27。部分覆盖 OCR 行被拒绝，显示第 2 页标记 3，未生成文件。返回后重新打开确认仍定位该标记，改选覆盖整行的四个标记。重开实际脱敏 PDF，内置核验通过，搜索四处秘密均为空且 PUBLIC OCR LINE RETAINED-27 仍可读取。<br>
  [redaction](<../tmp/pdf-wps-20261215/final/redaction/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/redaction>) · `7940ae6acfd2`<br>

- [x] **PDF-L-136　区分权限、定稿、脱敏和清理**　本构建通过<br>
  在一份有元数据及批注的副本打开保护工具，逐个检查任务说明和输出文件名。<br>
  样本 04、清理样本、26/27。04 逐一核对保护任务说明及 -protected、-redacted、-clean 三种文件名，分别关闭，历史和源文件不变。定稿未单独提供，权限与定稿分开说明。另验清理和脱敏实际副本。<br>
  [pdfLocalProtection](<../tmp/pdf-wps-20261215/final/pdfLocalProtection/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalProtection>) · `7940ae6acfd2`　[cleanup](<../tmp/pdf-wps-20261215/final/cleanup/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/cleanup>) · `7940ae6acfd2`　[redaction](<../tmp/pdf-wps-20261215/final/redaction/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/redaction>) · `7940ae6acfd2`<br>

- [x] **PDF-L-137　在工具页找到批量打印队列**　本构建通过<br>
  从 G 进入本地打印预览，添加第二份 PDF，调整顺序再移出。<br>
  样本 G、77。编辑态工具页进入批量打印，加入第二份文件，修改范围为各自第 2 页，前移再移出，核对 5、3、2、1 张预览和来源名。关闭不发送作业，G 页位、缩放、滚动和文件不变。独立回归另验导出打印版的尺寸、顺序和颜色。<br>
  [pdfLocalBatch](<../tmp/pdf-wps-20261215/final/pdfLocalBatch/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalBatch>) · `7940ae6acfd2`　[pdfBatchPrint](<../tmp/pdf-wps-20261215/final/pdfBatchPrint/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfBatchPrint>) · `7940ae6acfd2`<br>

- [x] **PDF-L-138　标签、方向、边距和缩放对应真实输出**　本构建通过<br>
  G 输入 SHEET-8，设 Letter 纵向、36 pt 边距、75%，导出打印版并重开。再试第 2 至 3 页、Letter 自动方向。<br>
  样本 G。SHEET-8 映射第 2 页，36 pt 边距与 75% 的 Letter 纵向打印文件 612 × 792 pt，2 至 3 页自动方向 792 × 612、612 × 792。倒序范围阻止输出，取消后检查视口，真实文件读回。<br>
  [pdfPrintLayout](<../tmp/pdf-wps-20261215/final/pdfPrintLayout/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfPrintLayout>) · `7940ae6acfd2`<br>


## P2 · 18 项

- [x] **PDF-L-008　在两个本地 PDF 间往返**　本构建通过<br>
  A 选中图片，E 停在第 3 页查找，反复切换文档标签并折叠、展开功能区。<br>
  样本 A、E。A 选原图并切图片格式，E 查找停在第 3 页，左栏缩略图，工具页折叠并展开。来回核 230→115 pt 尺寸、页签与各文件历史。E 快捷键不写 A，A 快捷撤销和重做后 ⌘S 仅保存 A，关闭重开仍为 115 pt。<br>
  [pdfLocalTabs](<../tmp/pdf-wps-20261215/final/pdfLocalTabs/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalTabs>) · `7940ae6acfd2`<br>

- [x] **PDF-L-016　区分阅读、自动滚动和放映**　本构建通过<br>
  B 从第 4 页分别进入专注阅读、自动滚动和全屏放映，逐一退出。<br>
  样本 B。从第 4 页 125% 分别进入专注、连续自动滚动、放映。核对入口说明，专注手动滚动、自动滚动实测位移、全屏第 4 页绘制后按 Esc，逐一复原页码、缩放及偏移，历史为零且文件未变。<br>
  [pdfLocalPlayback](<../tmp/pdf-wps-20261215/final/pdfLocalPlayback/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalPlayback>) · `7940ae6acfd2`<br>

- [x] **PDF-L-025　关闭和固定的作用域**　本构建通过<br>
  E 保留右栏，左边换到缩略图，切到 A 查找 Turn，再回 E。<br>
  样本 A、E。E 固定查找 page 第 2/3 处，A 查 Turn 第 1/1 处，取消固定后点纸面收栏。切回 E 保留查询、页码和高亮，切回 A 重开查找恢复命中，关闭 A 结果不影响 E。<br>
  [pdfLocalTabs](<../tmp/pdf-wps-20261215/final/pdfLocalTabs/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalTabs>) · `7940ae6acfd2`<br>

- [x] **PDF-L-054　在当前插入点插入符号**　本构建通过<br>
  在 A 的英文行中间选符号，尝试可用与缺字两类字符。<br>
  样本 A。在 Plain 第三个字符后选择 U+2603，原字体无法编码，不能插入。取消返回原光标，选择 U+00B0 后可插入，先进入页内草稿再提交。核对原生文字、撤销重做与保存重开。<br>
  [pdfLocalSymbols](<../tmp/pdf-wps-20261215/final/pdfLocalSymbols/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalSymbols>) · `7940ae6acfd2`<br>

- [x] **PDF-L-061　外框靠页边时浮条不挡字**　本构建通过<br>
  把新框放在上边、右边、下边，在 200% 与窄窗重复。<br>
  样本 A。1460 和 940 宽窗口、200% 下分别拖出上、右、下边框，核对浮条上下换边、真实插入点和滚出视区隐藏，Esc 与点击取消无残留。应用框后命中旋转柄，撤销、重做、保存重开核对 Box。<br>
  [pdfLocalBoxTools](<../tmp/pdf-wps-20261215/final/pdfLocalBoxTools/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalBoxTools>) · `7940ae6acfd2`　[pdfLocalPlace](<../tmp/pdf-wps-20261215/final/pdfLocalPlace/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalPlace>) · `7940ae6acfd2`<br>

- [x] **PDF-L-069　把提取当前图片与导出整页分开**　本构建通过<br>
  A 选中渐变图，检查提取命令和页面转图片的命名、预览与结果。<br>
  样本 A。点选渐变位图，切图片格式，预览并下载未裁剪原图 150×42 与整页 PNG 1020×760，逐字节对比预览，整页另核红字像素。<br>
  [pdfLocalExtract](<../tmp/pdf-wps-20261215/final/pdfLocalExtract/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalExtract>) · `7940ae6acfd2`<br>

- [x] **PDF-L-075　组合和排序说明作用边界**　本构建通过<br>
  F 插入两块原生矢量与一张图片。分别只选形状、混选图形和图片，再试对齐、置顶、组合。<br>
  样本 F、53。在 F 插两原生矩形和一张 PNG。只选形状时可置顶、组合，撤销重做核对分组。混选三对象，对齐可用、组合和置顶禁用并说明限制。实际左对齐，撤销重做，保存重开，核对其他同页图片和第 2 页共享实例未变。另验原生组保存重开、移动和解组。<br>
  [pdfLocalMixedArrange](<../tmp/pdf-wps-20261215/final/pdfLocalMixedArrange/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalMixedArrange>) · `7940ae6acfd2`　[pdfArrangeObjects](<../tmp/pdf-wps-20261215/final/pdfArrangeObjects/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfArrangeObjects>) · `7940ae6acfd2`<br>

- [x] **PDF-L-076　区分擦除墨迹、页面涂白与彻底移除**　本构建通过<br>
  C 在墨迹、原生文字与位图上分别查看可用的擦除入口，与保护页比较。<br>
  样本 A、C、26/27。在 C 副本插入位图，分别对字和图使用墨迹橡皮擦，提示未命中可擦墨迹且内容不变，另验 C 实际局部和整条擦除墨迹。A 涂白后底层原文和图片仍在，撤销、重做、保存重开核对白色批注和中文说明。再与保护的标记、预览和实际脱敏副本对比。<br>
  [pdfLocalErase](<../tmp/pdf-wps-20261215/retest46/pdfLocalErase/run.log>) · [证据](<../tmp/pdf-wps-20261215/retest46/pdfLocalErase>) · `7940ae6acfd2`　[pdfInkAndFields](<../tmp/pdf-wps-20261215/final/pdfInkAndFields/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfInkAndFields>) · `7940ae6acfd2`　[redaction](<../tmp/pdf-wps-20261215/final/redaction/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/redaction>) · `7940ae6acfd2`<br>

- [x] **PDF-L-085　测量时带出当前比例**　本构建通过<br>
  C 画线前设置比例，量一段距离，再切换面积并改变缩放。<br>
  样本 C、77。先设置 72 页面单位等于 7.2 cm，拖 100 pt 读 10 cm，闭合 100×80 pt 读 80 cm²，核对就近提示。缩放到 100% 并改为 12 cm，已有值不变，双步撤销重做、保存重开一致。<br>
  [pdfLocalScale](<../tmp/pdf-wps-20261215/final/pdfLocalScale/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalScale>) · `7940ae6acfd2`　[measurementCalibration](<../tmp/pdf-wps-20261215/final/measurementCalibration/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/measurementCalibration>) · `7940ae6acfd2`<br>

- [x] **PDF-L-092　导入导出明确范围和回复归属**　本构建通过<br>
  C 分别导出一条、当前页和全部，再在另一份本地副本导入。<br>
  样本 C 两份本地副本、19。C 第 2 页回复 Review lift clearance，核对单条 1、当前页 3、全部 5 条的页、作者、回复和三个实际 XFDF。另一副本导入时 4 更新、1 新增，重导 5 更新。撤销、重做、保存重开仍为 5 条，回复关联父批注。另验 19 无效页冲突、分范围导入和单独导出回复时带出其父批注。<br>
  [pdfLocalExchange](<../tmp/pdf-wps-20261215/retest46/pdfLocalExchange/run.log>) · [证据](<../tmp/pdf-wps-20261215/retest46/pdfLocalExchange>) · `7940ae6acfd2`　[review](<../tmp/pdf-wps-20261215/final/review/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/review>) · `7940ae6acfd2`<br>

- [x] **PDF-L-106　整本逆序先显示首尾和引用变化**　本构建通过<br>
  E 选择逆序，核对新首尾和 Open Calibration 落点。<br>
  样本 E。逆序前列出 CAL-10、i 及 2→4 改为 5→3。确认后校验标签、书签、旋转和链接，撤销重做，保存重开实际跟随 Open Calibration 到第 3 页 CAL-8。<br>
  [pdfLocalReverse](<../tmp/pdf-wps-20261215/final/pdfLocalReverse/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReverse>) · `7940ae6acfd2`<br>

- [x] **PDF-L-107　分清拼接、合并文档和调整大小**　本构建通过<br>
  E 选两张尺寸不同的页查看拼接入口，另选两个本地文件打开合并。<br>
  样本 E、47、49、18、56。虚拟机 WPS 实际拼接并重开，首张 1152 × 792 pt。Mokrew 选 E 的 1、2 显示相同尺寸并说明单纸、追加多页与改纸张尺寸。47 两半实际拼接并重开比对像素，49 追加 18 和 56 的连续 5 页。<br>
  [pdfLocalRanges](<../tmp/pdf-wps-20261215/final/pdfLocalRanges/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalRanges>) · `7940ae6acfd2`　[pdfRegionSplit](<../tmp/pdf-wps-20261215/final/pdfRegionSplit/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfRegionSplit>) · `7940ae6acfd2`　[pdfPageImport](<../tmp/pdf-wps-20261215/final/pdfPageImport/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfPageImport>) · `7940ae6acfd2`<br>

- [x] **PDF-L-109　水印、背景和页眉能比较前后页**　本构建通过<br>
  在 E 选择第 2 至第 4 页试加水印或页眉，切换预览目标页再取消。<br>
  样本 E。水印、页眉、背景色分别指定 2–4 页，实际渲染第 2、4、3 页，核对不同纸张尺寸、上下层和角度。水印 24° 在旋转页为 114°。切至页 5 提示越界，逐次取消后内容、历史和原文件不变。<br>
  [pdfLocalWater](<../tmp/pdf-wps-20261215/final/pdfLocalWater/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalWater>) · `7940ae6acfd2`<br>

- [x] **PDF-L-110　页面纠偏与普通旋转要能区分**　本构建通过<br>
  在纯扫描样本上检查小角度纠偏入口，再对含原文的 E 操作。<br>
  样本 21、E。21 以 1.5° 纠偏，预览原图与结果像素输出不同，取消无历史。E 原生文字页得到无可校正图像与整页旋转提示。另核对临时视图与永久转页。05 触发解码预算保护，保留限制。<br>
  [pdfLocalDeskew](<../tmp/pdf-wps-20261215/final/pdfLocalDeskew/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalDeskew>) · `7940ae6acfd2`　[pdfLocalReading](<../tmp/pdf-wps-20261215/final/pdfLocalReading/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalReading>) · `7940ae6acfd2`　[pdfLocalGrid](<../tmp/pdf-wps-20261215/final/pdfLocalGrid/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalGrid>) · `7940ae6acfd2`<br>

- [x] **PDF-L-124　动作页展示触发方式和执行次序**　本构建通过<br>
  H 查看空动作列表，另用带重置动作的表单，检查触发条件、目标字段与顺序。<br>
  样本 H、89、日期字段。H 空动作，ClearCode 显示激活后重置 Intake.Code，浏览未改变取值。查看 units_a 的 F/K/V 触发顺序与只读声明，改字色，撤销、重做、保存重开，逐项对比原动作及值。<br>
  [pdfLocalField](<../tmp/pdf-wps-20261215/final/pdfLocalField/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalField>) · `7940ae6acfd2`　[pdfLocalValidation](<../tmp/pdf-wps-20261215/final/pdfLocalValidation/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalValidation>) · `7940ae6acfd2`　[pdfLocalActions](<../tmp/pdf-wps-20261215/final/pdfLocalActions/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalActions>) · `7940ae6acfd2`<br>

- [x] **PDF-L-126　多选时分清主字段与共享副本**　本构建通过<br>
  在日期字段样本框选多个控件，改对齐和间距，再复制为独立字段。<br>
  样本 日期字段样本。Cmd 多选显示主字段 units_a 及混合属性，按主字段左对齐，框选三个控件后垂直等距分布。共享 dispatch 只调当前控件。独立复制为 dispatch_copy，填写 COPY01，原字段保留 A42，重开核对几何、值及默认值。<br>
  [pdfFieldGroup](<../tmp/pdf-wps-20261215/final/pdfFieldGroup/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfFieldGroup>) · `7940ae6acfd2`<br>

- [x] **PDF-L-131　区分全文、选文、图片和页面输出**　本构建通过<br>
  A 只选 Italic，再选渐变图片，分别查看复制、提取文字、导出全文和输出图片入口。<br>
  样本 A。右键选中 Italic，核对复制与提取入口，下载仅含 Italic 的 TXT。提取原图与整页后转到转换，全文 TXT 包括白字、旋转与页脚，原件及历史不变。<br>
  [pdfLocalExtract](<../tmp/pdf-wps-20261215/final/pdfLocalExtract/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalExtract>) · `7940ae6acfd2`<br>

- [x] **PDF-L-132　压缩前明确保留哪些内容**　本构建通过<br>
  在带图片、附件和表单的本地副本查看压缩、清理资源和输出副本。<br>
  样本 51、04、72。带图像、附件、表单的样本分别检查压缩、清理与副本说明。JPEG 质量 80、保留原尺寸与仅清理未引用资源分开说明，取消未覆盖原件。另核 72 输出仅移除无用资源。<br>
  [pdfLocalResources](<../tmp/pdf-wps-20261215/final/pdfLocalResources/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/pdfLocalResources>) · `7940ae6acfd2`　[resourceCleanup](<../tmp/pdf-wps-20261215/final/resourceCleanup/run.log>) · [证据](<../tmp/pdf-wps-20261215/final/resourceCleanup>) · `7940ae6acfd2`<br>
