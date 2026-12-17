# PDF 可视化交互验收记录

2026-12-12 在 macOS 的独立 worktree 验收。共 166 项，**165 项实测通过，1 项待设备实测**。PDF-UI-034 已通过多点触摸、掌触及压力事件注入。本机只识别内置触控板，需直接触屏和实体触笔复测同页输入，保留未完成状态。

| 优先级 | 清单项 | 实测通过 | 待实机 |
|---|---:|---:|---:|
| P0 | 65 | 65 | 0 |
| P1 | 88 | 88 | 0 |
| P2 | 13 | 12 | 1 |

## 验收环境和证据

- 分支 `chenjiandong/pdf-visual-interactions`，基线 `07a63af`。同一构建的 `tree-lock.sha256` 为 `adbfa8539da01f128e7818bf2871b458f03a1bc7f9f03671ed509512966494b5`。重新计算 [全部 3802 个锁定文件](../tmp/pdf-visual-acceptance/verify-adbfa8539d-runtime.json) 的摘要，未发现差异。
- 桌面回归从文件树打开真实样本副本。`MOKREW_TEST1_DIR` 为 `/Users/jiandong/Documents/__syncspace/test_echo_code/test1`。编辑、签名、清理、另存及导出均在隔离目录完成。使用测试证书，测试根只传给指定子进程。
- [编号索引](../tmp/pdf-visual-acceptance/index.json) 逐项列出实际运行、独立核验、日志、退出码和产物 SHA-256。[样本索引](../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/scenarios.json) 对照测试入口、样本相对路径及原文件摘要。表中 pdf-数字为样本文件名前缀。历史日志中的 PDF-E、PDF-R、PDF-V 为既有回归断言编号。
- 桌面覆盖 122 个不同场景，其中 121 个在普通配置下运行。5 个签名相关场景另用测试根运行，`signatureValidation` 只计实际执行 9 个校验样本的测试根场景。额外完成 [10 个 Chrome 场景](../tmp/pdf-visual-acceptance/verify-adbfa8539d-web/)、[前台性能测量](../tmp/pdf-visual-acceptance/verify-adbfa8539d-visible/pdfInteractionTiming/pdf-interaction-timing.json) 和 [4 个隔离复跑](../tmp/pdf-visual-acceptance/verify-adbfa8539d-repeat/)。共保存 523 个 PNG 文件和 162 份 PDF。失败尝试单独保留，未计入通过证据。
- 前台响应采样与并行无头采样分别记录。无头键入投影 p95 为 2028.1 ms，前台为 17.6 ms。两块真实屏幕均为 2×，另在 Electron 中用 1×、2×、1× 的顺序验证像素比变化。
- [六份脱敏副本与其他实际文件](../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/pdf-verification.json) 用独立解析器重新读取。CMS 签名完整性用 OpenSSL 按 ByteRange 校验，证书信任、时间戳和后续修订由桌面签名面板另验。归档副本见 [PDF/A-4](../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/verapdf-4.json)、[4e](../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/verapdf-4e.json)、[4f](../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/verapdf-4f.json)。
- 打印验收使用实际 PDF 文件。Chrome 取原生 `beforeprint` 时交给浏览器的文档，用同一配置的 Chromium 打印引擎输出。与桌面导出逐页比较[五组共九页的尺寸与像素](../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/chrome-desktop-print.json)。未向实体打印机发送任务。
- [类型检查](../tmp/pdf-visual-acceptance/verify-adbfa8539d-typecheck.log) 通过。[单元套件](../tmp/pdf-visual-acceptance/verify-adbfa8539d-units.log) 首轮 259 通过、9 跳过、1 个 CLI 启动超时。该项[单独重跑](../tmp/pdf-visual-acceptance/verify-adbfa8539d-units-cli-recheck.log)通过。

## 复测入口

在本 worktree 执行 `npm run build` 和 `npm run typecheck`。本轮使用 worktree 内的 QPDF 12.4.2、veraPDF 1.30.4 与本地测试证书。`scripts/check-desktop.mjs` 读取同一测试根，按 `MOKREW_PDF_SCENARIO_ONLY=1` 及 `MOKREW_PDF_SCENARIO` 选择指定场景。沿用的旧场景改由 `MOKREW_PDF_LEGACY_CHECKLIST` 选择。复测另设输出目录，避免覆盖本轮证据。

表内链接指向当前 worktree 的本地验收产物。每项的完整 Chrome、测试根、前台和重复运行对应关系见编号索引。

## P0

| 编号 | 条目 | 结果 | 样本 | 操作和实测结果 | 本轮证据 |
|---|---|---|---|---|---|
| PDF-UI-001 | 坐标映射与命中位置 | 实测通过 | pdf-47、pdf-65、重叠与负原点样本、pdf-87 | 实际尺寸及裁剪后测绘纸面和现场命中点。四向旋转中检查字段、文字、图像、手柄及批注，保留本地原生目标。旋转页实际右键菜单以投影字形为锚，偏差不超过 1 DIP。独立量测 2× 设备像素截图的真实拼音候选框与系统插入点。 | [macInlineIme][run33]、[pdfModeRouting][run93]、[pdfNativeQuarterTurns][run96]、[pdfPhysicalScreens][run108]、[viewport][run141]、[系统输入与屏幕][system-input-and-display] |
| PDF-UI-002 | 画布指针路由 | 实测通过 | pdf-ui-overlap-routing-20261210、pdf-57 | 在同一处实际命中阅读链接、原生正文、真实批注、表单设计和填写。对比各自光标与选中目标，字段内输入只改值，拖手柄只改几何。对象框、手柄和真实字形按各自命中区操作，撤销重做及保存重开核对。 | [pdfImageTransform][run77]、[pdfModeHover][run92]、[pdfModeRouting][run93]、[pdfTextGroup][run118]、[内容核验][independent-details] |
| PDF-UI-003 | 悬停反馈 | 实测通过 | pdf-01、pdf-57、重叠样本 | 实机移入正文候选，使虚线变为细实线。移入图像、真实批注和字段后显示对应细边与光标。在同一对象内来回移动复用原框，按住拖动时保持悬停归属，离开或切工具后清理。实际选区及事务保持。 | [pdfCanvasTools][run51]、[pdfModeHover][run92] |
| PDF-UI-004 | 选择、编辑与高亮清理 | 实测通过 | pdf-01、同名文件副本、重叠与原位背景样本 | 区分阅读选文、正文框、原位输入及表单焦点。真实范围选择后进入格式面板，画布使用失焦色保留同一范围，取消后恢复原焦点。切正文、批注、填写、裁页和文档时清理失效的框、浮钮及热点，核对独立草稿。 | [pdfIsolation][run82]、[pdfMixedStyleToolbar][run90]、[pdfModeDrafts][run91]、[pdfModeRouting][run93] |
| PDF-UI-005 | 画布与工具栏共用目标 | 实测通过 | pdf-01、pdf-87、原位背景样本 | 在当前页选中文字再打开属性、颜色和右键工具，核对实际选区。颜色面板正常选择已有数字，使用系统拼音组成中文，组字时 Esc 留在输入框，关闭面板恢复编辑焦点及原来范围。另验证合法颜色应用和取消、换文档与页后不再使用旧目标。 | [macToolbarIme][run34]、[pdfClipboard][run54]、[pdfIsolation][run82]、[pdfMixedStyleToolbar][run90]、[系统输入与屏幕][system-input-and-display] |
| PDF-UI-006 | 单击、双击与拖动 | 实测通过 | pdf-01、原位背景与重叠字段样本 | 正文单击选中、双击进入原位输入，校验一次写回。阅读双击按词选择、拖过阈值才延伸。实际右键保留选区，填写态单击焦点归 Widget。 | [pdfClipboard][run54]、[pdfCrossPageSelection][run60]、[pdfDirectEdit][run61]、[pdfModeRouting][run93] |
| PDF-UI-007 | 拖拽捕获与取消 | 实测通过 | pdf-01、pdf-05、pdf-09、pdf-25 | 真实鼠标跨页选文、出视口、Escape 停止。在旋转页用小位移确认阈值，捕获后意外释放回滚边距。保持拖动切到只读并松手，核对草稿和历史无残留，重新进入可继续裁剪。对已选文字框、图像及待遮盖拖动复测提交。 | [marks][run35]、[pdfCrossPageSelection][run60]、[pdfDirectEdit][run61]、[pdfPageCrop][run102] |
| PDF-UI-008 | 实时拖拽反馈 | 实测通过 | pdf-01、pdf-05、pdf-57 | 对照初始坐标、当前指针、拖动线框、正文位置提示及旋转角度。实际提交已到模型时延迟返回结果，松手后保留同一预览几何直至当前修订重绘。停止和取消时清理导线，另以可见桌面采样拖动帧。 | [pdfDirectEdit][run61]、[pdfImageTransform][run77]、[pdfInteractionTiming][run81]、[pdfInteractionTiming · 前台][run10] |
| PDF-UI-009 | 撤销事务 | 实测通过 | pdf-01、pdf-18、路径样本、pdf-87 | 文字草稿、一次拖动和一次真实拼音提交产生各自的历史项，取消不写入。撤销重做更换当前批注选择、恢复原生路径及其可见框和实际画布外观。 | [macInlineIme][run33]、[pdfDirectEdit][run61]、[selectionHistory][run134] |
| PDF-UI-010 | 滚动条及滚轮 | 实测通过 | pdf-47 | 245% 连续视图用 macOS 系统鼠标点击实际轨道，拖动真实滑块到后续页并核对页码。普通滚轮、横向滚轮与 Shift 映射各轴分离。打开图章图库后只滚动其列表，Esc 回原工具，画布位置及原生修订保持。 | [pdfNativeScrolling][run97]、[pdfPrintLayout][run111]、[viewport][run141] |
| PDF-UI-011 | 边缘自动滚动 | 实测通过 | pdf-01、pdf-09、pdf-57 | 反向跨页选文和缩略图重排都按滚动后的原生位置更新。200% 缩放实际拖动图片，在边缘保持鼠标不动时持续滚动并更新投影，反向拖动使画布反向滚动。Esc 后边线和引导清理，坐标与事务保持。 | [pdfCrossPageSelection][run60]、[pdfImageTransform][run77]、[pdfPageReorder][run105] |
| PDF-UI-012 | 缩放与视口锚点 | 实测通过 | pdf-47 | 测量实际尺寸、适合页宽、适合整页、手动百分比及视图旋转。用修饰键滚轮缩放和反向缩放，当前 PDF 指向点变化在 1 DIP 内。调整 Dock 后比较当前纸面锚点，确认纯查看未写入。用系统辅助功能将真实窗口从 Mi Monitor 移到内建 Retina 再移回，复核纸宽、焦点和文字命中。 | [pdfNativeQuarterTurns][run96]、[pdfPhysicalScreens][run108]、[viewport][run141]、[系统输入与屏幕][system-input-and-display] |
| PDF-UI-013 | 上下文工具栏刷新 | 实测通过 | pdf-01、pdf-03、pdf-57、重叠与原位背景样本 | 选正文、图片、批注、字段及页，分别检查可用工具及真实修订后的属性。跨三种样式选择，字号、字体、字色、粗体和斜体各显示混合状态。一次写回局部颜色，原字体及字号保留，重绘、撤销重做与保存重开后核对选区及原生内容。 | [pdfDirectEdit][run61]、[pdfImageTransform][run77]、[pdfMixedStyleToolbar][run90]、[pdfModeRouting][run93]、[pdfPageReorder][run105] |
| PDF-UI-014 | 功能区与窄 Dock | 实测通过 | 重叠模式样本、pdf-47 | 在 1280 DIP 窗口实机拖分隔条至约 416 DIP，核对适页、页码及缩放。点击实际可见的阅读选文、正文、批注和字段设计入口。使用更多选项及折叠功能区，再最大化，核对当前页、所选字段及填写焦点。 | [pdfCompactDock][run56]、[pdfNativeNavigation][run95] |
| PDF-UI-025 | 原位编辑与弹层边界 | 实测通过 | 原位背景与重叠样本、pdf-18、pdf-47、pdf-57、签名样本 | 页内编辑、填写、拖动和框选在原位置接管指针。颜色及属性按所选对象提供。实际打开文件、选择证书、确认裁页范围和打印设置。滚轮只移动打印预览，关闭确认期间 Delete 不修改页面，退出后恢复当前页和操作目标。 | [pdfDrafts][run62]、[pdfInlineAppearance][run80]、[pdfKeyboard][run83]、[pdfPageCrop][run102]、[pdfPrintLayout][run111]、[signing][run136]、[signing · 测试根][run8] |
| PDF-UI-026 | 快捷键按状态分发 | 实测通过 | pdf-01、pdf-09、pdf-47、pdf-87、重叠样本 | 键盘打开文件、确认并保存。缩略图接受 ⌘A 及 Delete，正文输入内删除字符，选中对象后删除整块，表单 Tab 各提交一次。阅读复制作用于原选文，系统拼音优先处理组字，关闭确认框优先接收 Delete，撤销回到对应事务。 | [macInlineIme][run33]、[pdfClipboard][run54]、[pdfDirectEdit][run61]、[pdfDrafts][run62]、[pdfKeyboard][run83]、[pdfPageReorder][run105] |
| PDF-UI-027 | 选文复制、原位粘贴与权限 | 实测通过 | pdf-01、pdf-34、pdf-50、pdf-57、重叠样本 | 验证阅读选文的顺序及原生正文局部复制、剪切和粘贴。用 macOS 系统剪贴板复制字段和文本框批注的局部内容，两个真实 paste 事件均为 text/plain，写回只作用对应范围。图片经明示插入才落为对象。限制复制的真实 PDF 显示权限原因并保留查看入口。 | [pdfClipboard][run54]、[pdfClipboardRouting][run55]、[pdfCrossPageSelection][run60]、[pictureEdit][run127]、[unlock][run139] |
| PDF-UI-028 | 权限与锁定反馈 | 实测通过 | pdf-34、certificate-85、认证与批注锁定样本 | 实测密码与证书权限，区分阅读复制、页面组装、批注、表单和签名可用动作。在锁定批注中尝试鼠标和直接原生编辑，均无写入。只锁内容时仍可移动，撤销重做均保留原文字。真实拖动期间写入锁定，松手保留原位置，关闭重开核对锁定位。 | [certificationScope][run25]、[legacyRc4PageOrder][run32]、[pdfAnnotationLocks][run43]、[pdfCertificate][run53]、[unlock][run139] |
| PDF-UI-029 | 模型提交、失败与恢复 | 实测通过 | pdf-01、同名独立文件 | 不支持字符保留在原位置和焦点，修正后凭原生目标及修订写回。另覆盖保存失败、外部源变更、重试重开和切换文档时迟到预览的归属。 | [pdfDirectEdit][run61]、[pdfDrafts][run62]、[pdfIsolation][run82] |
| PDF-UI-030 | 覆盖层清理与输出边界 | 实测通过 | pdf-20、pdf-22、pdf-25、pdf-59 与表单样本 | 换页清理 OCR 区域，关闭查找或切工具移除失效边框和草稿。比对关闭后两侧差异层移除，源视图保持页码、缩放及原文件。核对待遮盖预览、打印选项和页面输出，独立检验写入的原生内容、字段和批注。 | [marks][run35]、[ocr][run39]、[pdfModeDrafts][run91]、[pdfOutputForms][run100]、[pdfPrintLayout][run111]、[scan][run133]、[文件核验][pdf-verification]、[内容核验][independent-details]、[打印对照][chrome-desktop-print] |
| PDF-UI-035 | 性能/渲染调度 | 实测通过 | pdf-01、原位背景样本、图块样本 | 前台窗口选中响应、键入到原生投影、连续拖动帧间隔 p95 依次为 9、17.6、9.3 ms。检查旧投影丢弃、切页、隔离和松手后停止滚动。并行无头回归键入 p95 为 2028.1 ms，保留两组原始采样。 | [pdfCrossPageSelection][run60]、[pdfInteractionTiming][run81]、[pdfInteractionTiming · 前台][run10]、[pdfIsolation][run82]、[rasterTiles][run128] |
| PDF-UI-036 | 预览、写回和重开 | 实测通过 | 原位背景、共享对象、页组织、字段、识别、批注、签名及脱敏样本 | 在实际文件上对照正文与图片几何、路径、批注和字段的临时反馈与原生修订，进行撤销重做并关闭重开。页移动、裁剪和表单写回核对原生坐标。独立渲染 OCR、打印和已重开的脱敏副本，分别核对像素、文字层和文件结构。两次签署各验证修订，纯选择和浏览保持原字节。 | [ocr][run39]、[pdfDirectEdit][run61]、[pdfFormCalculations][run72]、[pdfImageTransform][run77]、[pdfInkAndFields][run79]、[pdfOutputForms][run100]、[pdfPageCrop][run102]、[pdfPageReorder][run105]、[pdfPrintLayout][run111]、[redaction][run130]、[signing][run136]、[signing · 测试根][run8]、[文件核验][pdf-verification]、[内容核验][independent-details] |
| PDF-UI-037 | 阅读与编辑入口 | 实测通过 | pdf-47、pdf-34、重叠模式样本 | 从文件树打开并对照权限入口。退出回原阅读页锚，再进编辑恢复适用工具。原生正文、字段和批注文本框的有效草稿各提交一次，无效字形保留输入。未完成矩形取消。保存重开核对原生内容和字段。另验图章及批注的恢复。 | [pdfModeDrafts][run91]、[pdfStampGallery][run116]、[unlock][run139]、[viewport][run141] |
| PDF-UI-038 | 两主题实时联动 | 实测通过 | 原位背景、视口、重叠样本、pdf-59 | 深浅主题间切换后核对当前页与缩略图、查找定位、原位草稿、批注窗格、真实字段焦点、待遮盖范围及各自线色。对照暗底白字、照片和原有批注，像素和原生坐标保持一致。保存重开，两主题各输出打印 PDF，逐页重渲染像素相同。 | [pdfInlineAppearance][run80]、[pdfModeRouting][run93]、[pdfOutputForms][run100]、[pdfPrintLayout][run111]、[内容核验][independent-details]、[打印对照][chrome-desktop-print] |
| PDF-UI-039 | 保存、草稿与冲突恢复 | 实测通过 | pdf-47 的工作副本 | 实际写入失败保留草稿，恢复目录权限后重试并重开。磁盘源文件另有修改时取消关闭，重新载入应用恢复本地草稿并另存到独立路径。只在副本上放弃新增草稿，核对重开的持久修订及源文件字节。 | [pdfDrafts][run62]、[pdfIsolation][run82]、[pdfModeDrafts][run91] |
| PDF-UI-041 | 文档与视图隔离 | 实测通过 | 不同目录同名 PDF、pdf-20、认证签名样本 | 核对独立选区、缩放和实际草稿。按住 Space 切标签，临时手形和选区保持所属视图。换标签或关窗后交付迟到的页渲染、真实 Vision、查找结果和签名验证。取消实际已生成的脱敏文件时，迟到结果不触发下载。 | [pdfIsolation][run82]、[redaction][run130] |
| PDF-106 | 打开、解锁与页面加载失败 | 实测通过 | pdf-23、pdf-34、pdf-69、部分损坏及 certificate-85 样本 | 文件树打开普通、损坏、加密和高分辨率 PDF。暂缓交付真实大图资源，核对页加载状态、可继续使用的阅读工具和随后渲染的位图。密码及证书测试重试与取消。单页失败时浏览其他页，重试指定页，快速导航取消旧投影。 | [pdfCertificate][run53]、[pdfIsolation][run82]、[rasterTiles][run128]、[scan][run133]、[unlock][run139] |
| PDF-001 | PDF 坐标投影 | 实测通过 | pdf-47、pdf-65、pdf-ui-negative-origin-quarter-turns-20261210 | 核对 MediaBox、CropBox、不同页尺寸和 UserUnit。实测文档原生 0／90／180／270°，加转视图后以独立坐标投影命中文本、图片、批注和字段，边界误差不超过 1 DIP。在两个负原点页拖动字段并核对原生坐标，撤销重做及保存重开保留 Rotate 和 QuadPoints。 | [glyphHit][run31]、[pdfNativeQuarterTurns][run96]、[viewport][run141] |
| PDF-002 | 页面视口、双页与跨页滚动 | 实测通过 | pdf-47、pdf-10、pdf-57 | 连续、实际尺寸、适配和旋转后保持页内锚。独页封面、连续对页、R2L 顺序及滚动到末页。保存目录为 L2R 后复查实体页位置。实机点双页间隙不改变目标，点相邻页使当前页与活动缩略图匹配。 | [native][run37]、[pdfImageTransform][run77]、[viewport][run141] |
| PDF-003 | 阅读、内容、批注与页面工具 | 实测通过 | 原位重叠样本、pdf-01、pdf-09 | 在同一重叠像素点击阅读链接、正文、批注、字段设计及填写。切裁页工具后从该点拖动，旧编辑框清理，Esc 取消并核对字段几何。另验手形、选文和区域缩放退出、缩略图页组织及换工具时逐类处理草稿。 | [pdfCanvasTools][run51]、[pdfModeDrafts][run91]、[pdfModeRouting][run93]、[pdfPageReorder][run105] |
| PDF-004 | 手形工具 | 实测通过 | pdf-47、pdf-01、pdf-87 | 实际抓取并双轴平移。按住 Space 临时切换，拖动时释放立即恢复原工具和视口控制，文件事务不变。正文输入接收空格，实机拼音候选按键由输入法处理。 | [macInlineIme][run33]、[pdfCanvasTools][run51]、[viewport][run141] |
| PDF-005 | 阅读文字选择光标 | 实测通过 | pdf-01、pdf-57、重叠样本 | 阅读中移入原生字形得到文字光标，图像保持常规光标。实际跨行选择和复制时没有编辑框，手形工具按需接收拖动。重叠位置优先命中可用链接，实际批注弹层和字段由各自独立控件接收焦点。 | [pdfClipboard][run54]、[pdfDragSelection][run63]、[pdfModeHover][run92]、[pdfModeRouting][run93] |
| PDF-006 | 编辑内容入口与退出 | 实测通过 | pdf-01、pdf-05、pdf-47、pdf-60、连字样本 | 从文件树进入编辑，打开原位文字和图片属性，回到阅读并核对同页锚。剪裁、竖排、连字和无 Unicode 映射的目标显示具体限制，支持的相邻文字仍能写回。实际保存并重开核对内容。 | [glyphHit][run31]、[pdfComplexText][run57]、[pdfDirectEdit][run61]、[viewport][run141] |
| PDF-007 | 文本边界显示开关 | 实测通过 | pdf-01 | 开启候选虚线，移入鼠标检查实线，关闭后继续选择原生文字，切回阅读核对编辑候选清理。 | [pdfCanvasTools][run51]、[pdfDirectEdit][run61] |
| PDF-008 | 权限和签名保护 | 实测通过 | pdf-34、certificate-85、认证签名及旧版加密样本 | 用用户凭据和所有者凭据核对打开、复制、字段、修改和页面组装权限。以限制认证文档实测允许的批注和被拒的正文修改。检查受限入口的原因及提交后的文件。 | [certificationScope][run25]、[legacyRc4PageOrder][run32]、[pdfCertificate][run53]、[unlock][run139] |
| PDF-009 | 扫描件、OCR 和可编辑文字 | 实测通过 | pdf-20、pdf-24、pdf-05 | 实际选中扫描图片并打开识别入口。识别空白边距得到无文字提示，换页清理临时框。写回识别层后确认可查找，但双击不会进入正文编辑。对照原生正文和可纠正的识别入口，实际保存并重开复查两种文字。 | [editableOcr][run27]、[ocr][run39]、[pdfDirectEdit][run61]、[内容核验][independent-details] |
| PDF-019 | 阅读字符命中 | 实测通过 | pdf-06、pdf-60、pdf-65、pdf-47 | 旋转纸面后实机双击倾斜字形并沿其基线扩选，点击包围盒空角时清除选择。按原生竖排度量命中相邻字形，选择覆盖两个独立四边形，原生坐标核对到 0.01 pt。另验负裁剪原点、Type 3 空腔及选文次序，阅读操作不写文件。 | [glyphHit][run31]、[pdfCrossPageSelection][run60]、[pdfNativeQuarterTurns][run96]、[pdfReaderGlyphs][run112] |
| PDF-020 | 跨行跨页选文 | 实测通过 | pdf-01 | 真实拖选跨行、跨页，边缘自动滚动、反向拖选、复制、松手和 Esc 停止。 | [pdfCrossPageSelection][run60]、[pdfDragSelection][run63] |
| PDF-021 | 双击选词与连续选择 | 实测通过 | pdf-01、pdf-06、pdf-60、pdf-20 | 阅读中双击原生中文词、带重音英文及组合字符，拖过后按词扩展。另在实际重开的旋转 OCR 页从中文词拖到英文，复制得到原始识别顺序。扫描空白区域保持无可读文字，连续阅读可正反向跨页选取。 | [ocr][run39]、[pdfCrossPageSelection][run60]、[pdfReaderGlyphs][run112]、[内容核验][independent-details] |
| PDF-023 | 可编辑文本候选范围 | 实测通过 | pdf-40、pdf-60、pdf-65、pdf-87、连字样本及两份 Arlington 原生 PDF | 实机检查重叠顺序、字形剪裁、竖排、Type 3 和连字命中。两处 Form XObject 文字分别命中，但禁止修改共享底稿。另一份双页公用内容流也有明确说明。两种文档均可继续编辑独立正文。实际写入相邻安全文本，撤销重做及保存重开核对受限字形和原始内容。 | [glyphHit][run31]、[pdfComplexText][run57]、[pdfTextStyle][run122] |
| PDF-024 | 文本块悬停与选择 | 实测通过 | pdf-01、原位背景及重叠样本 | 开关候选虚线并实测悬停细边、活动的 2 px 边线及可用手柄。文字内部进入原位输入，边缘和尺寸柄分开移动及调整。两主题下保留暗底原字外观，改变工具前的有效草稿提交，无法编码的草稿继续保留原焦点。 | [pdfCanvasTools][run51]、[pdfDirectEdit][run61]、[pdfInlineAppearance][run80]、[pdfModeDrafts][run91] |
| PDF-025 | 块内进入文字编辑 | 实测通过 | pdf-01、原位背景及嵌入字体样本 | 双击或 F2 原位输入，验证已存在的字符选区起止位置。输入内 Delete 删除字符，Esc 取消。对象态 Delete 删除整块，撤销重做，另作原位编辑保存重开。 | [macInlineIme][run33]、[pdfDirectEdit][run61]、[pdfInlineAppearance][run80] |
| PDF-026 | 原位输入布局与背景 | 实测通过 | 原位背景样本、pdf-40、pdf-87 | 实机核对纯纸、暗底白字、图片底、混合字体和 31 度字形的原生字距、基线、颜色及背景像素。复杂文字剪裁保留原投影并标记该段限制。转动纸面和改变插入点后测量真实系统拼音候选位置，实际保存并重开核对原生内容。 | [macInlineIme][run33]、[pdfComplexText][run57]、[pdfInlineAppearance][run80]、[pdfMixedStyleDraft][run89]、[文件核验][pdf-verification]、[系统输入与屏幕][system-input-and-display] |
| PDF-108 | 连续输入保留局部样式 | 实测通过 | pdf-ui-visual-native-backgrounds-20261210、pdf-87 | 跨段删除，在粗体中连续组字和插入，粘贴文本后核对其余三个字体段。再粘贴两行并触发局部自动换行，分别撤销、重做、保存重开。解析 Tj、Tf、rg、Tm，确认三条基线为 264、236.4、208.8 pt，斜体、页脚与图片保留。另用系统拼音核对中文提交与取消。 | [macInlineIme][run33]、[pdfClipboard][run54]、[pdfInlineAppearance][run80]、[pdfMixedStyleDraft][run89]、[pdfMixedStyleToolbar][run90]、[系统输入与屏幕][system-input-and-display]、[内容核验][independent-details] |
| PDF-027 | 文字 caret 和选区细节 | 实测通过 | pdf-01、pdf-ui-native-caret-mixed-direction-20261211 | 用 macOS 实体键事件横移、按词跳转、Shift 扩展、Home／End 和上下跨行，逐个对照插入偏移、保留的横向位置及换行 affinity。检查组合字符整簇选择、原生四边形和 RTL caret 贴合相邻字形边。写入同一嵌入字体已有的希伯来字符，撤销、重做，再关闭重开原生 PDF。 | [pdfCaretNavigation][run52]、[pdfDirectEdit][run61] |
| PDF-028 | 中文 IME 及字体回退 | 实测通过 | pdf-87 | 在 90° 页内输入中调用系统拼音。采集实际插入点和两张候选截图，候选位置随插入点移动 19 DIP。用测试字体核验缺字、字体回退、取消和确认，撤销重做后保存重开，核对文字及 ToUnicode。 | [macInlineIme][run33]、[macToolbarIme][run34]、[pdfEmbeddedFont][run64]、[系统输入与屏幕][system-input-and-display] |
| PDF-029 | 固定版式局部重排 | 实测通过 | pdf-01、pdf-87 | 在原有容器键入、删除及换行。按宽、高、基线行距和缩进预览原生排版，超出时禁止应用。拖小框高会显示错误及可用动作，恢复有效尺寸后核对原生矩阵、基线及行距，邻近页脚和页面归属保持。保存重开核对原文与新排版。 | [pdfClipboard][run54]、[pdfDirectEdit][run61]、[pdfTextBlock][run117]、[pdfTextResize][run120] |
| PDF-030 | 文本块边缘拖动 | 实测通过 | pdf-01 | 在远离手柄的下边缘外侧 2 DIP 命中移动光标，查看文字预览、边框、X/Y 数值及页边吸附导线。拖动不另起文字选择，取消清理导线并回滚。释放后检查原生位移和保存重开。 | [pdfDirectEdit][run61]、[pdfTextGroup][run118] |
| PDF-031 | 文本块宽度/高度控制点 | 实测通过 | pdf-01 | 实机分别拖宽度和高度手柄。增加框高保留原字形矩阵，收窄到无法容纳原文字时预览提示并拒绝写回。Ctrl 拖动单独缩放字形，框尺寸、字体矩阵和原文分别可核验。执行撤销重做、保存及关闭重开。 | [pdfDirectEdit][run61]、[pdfTextResize][run120] |
| PDF-040 | 提交、取消与可恢复的失败 | 实测通过 | pdf-01、原位背景样本、pdf-87 | 单行确认、Esc、保存提交和多行确认。遇到字体不支持的字符时保留当前输入和 caret，修正后一笔写回。系统拼音候选优先，并实测撤销重做及实际 PDF 重开。 | [macInlineIme][run33]、[pdfDirectEdit][run61]、[pdfInlineAppearance][run80]、[pdfMixedStyleDraft][run89] |
| PDF-042 | 图片/对象选择模式 | 实测通过 | pdf-05、pdf-86、原位背景样本 | 直接选中扫描图、矢量路径和 Form XObject，并实际框选组合。在正文工具下双击图像底上的原生文字，按真实字形进入编辑。关闭重开到阅读状态，检查对象编辑框清理。 | [objectPicks][run38]、[pdfDirectEdit][run61]、[pdfInlineAppearance][run80] |
| PDF-043 | 对象真实边界与裁剪 | 实测通过 | pdf-29、pdf-57、原生矢量样本 | 抛开不可见区，展示旋转页原始与剪裁边界。用真实变换手柄调整图片，在对象列表定位共用图片的第 2 个实例，改剪裁和尺寸后另一个实例及另一页保持不变。 | [formObjects][run30]、[pdfImageTransform][run77]、[pdfObjectClipping][run99] |
| PDF-044 | 重叠对象命中 | 实测通过 | pdf-86、pdf-29、pdf-57、pdf-65 | 将原生图片置于路径上，按原生绘制顺序命中。将图片透明度改为零后点击同一处命中底层路径，仍可从面板按同一实例定位并恢复图片。核对 Alt 循环、剪裁区外、共享图像和撤销及实际保存。 | [glyphHit][run31]、[objectPicks][run38]、[pdfObjectClipping][run99] |
| PDF-045 | 八向尺寸控制点 | 实测通过 | pdf-05、pdf-57 | 核对八个手柄的原生位置和实际热区，偏差小于 1 DIP，视觉边缘外可命中。拖边点仅改变对应轴，拖角支持等比，旋转 45° 后核对侧手柄的对角光标。实机拖拽、撤销与保存重开。 | [pdfImageTransform][run77]、[pdfModeRouting][run93] |
| PDF-046 | 对象移动 | 实测通过 | pdf-05、pdf-57 | 在非文字区拖动时维持抓取位置，预览轮廓和图像，吸附于当前纸边并核对原生写回。双页间隙和另一页显示禁止放置，松手无写入。滚动中用 Esc 回滚。保存并重开，两页的独立矩阵一致。 | [pdfDirectEdit][run61]、[pdfImageTransform][run77] |
| PDF-057 | 注释工具状态 | 实测通过 | pdf-18、重叠样本、pdf-01 | 实际切换高亮、下划线、删除线、墨迹、箭头、便笺、文本框和矩形。核对选中状态、文字及画布光标、单次放置说明，按 Esc 还原。绘制时原位正文保持关闭，换工具无意外提交。 | [pdfAnnotationPlacement][run44]、[pdfInkAndFields][run79]、[pdfModeDrafts][run91]、[pdfTextMarkup][run119] |
| PDF-058 | 高亮文字工具 | 实测通过 | pdf-01、原位背景样本 | 实机跨两行及 31° 字形拖选，校验预览、原生 QuadPoints 和重开显示。在无可读文字的边距拖动得到可见提示，事务保持。再次框选同一区域，通过区域高亮入口生成独立的真实批注并保存重开。 | [pdfTextMarkup][run119] |
| PDF-061 | 批注点击、选中与删除 | 实测通过 | pdf-18、原位背景及重叠样本、负原点样本 | 实机区分墨迹包围框的空角与实际笔迹，也区分斜高亮的空角与文字四边形。核对批注中的边线、可用手柄以及同一处的正文和字段优先级。删除特定笔迹，撤销重做并保存重开，其余原生批注保留。 | [pdfInkAndFields][run79]、[pdfModeRouting][run93]、[pdfNativeQuarterTurns][run96]、[pdfStampGallery][run116]、[pdfTextMarkup][run119] |
| PDF-093 | 原位表单填写 | 实测通过 | 重叠字段样本、pdf-ui-form-date-calculation-20261210 | 原位填正文式文本、日期和下拉项。切换字段高亮，检查只读和必填反馈，用 Tab 与 Shift+Tab 跨页并恢复实际焦点，保存重开核对值。 | [pdfFormValidation][run76]、[pdfModeRouting][run93]、[文件核验][pdf-verification] |
| PDF-115 | 字段校验、共享值和计算 | 实测通过 | 日期与计算样本、pdf-14、pdf-73 | 验证必填值、MaxLen、未知选项、错误日期及计算输入，点别处或按 Tab 时核对保留错误草稿的字段焦点。跨页 Widget 共用值与外观。SUM、AVG、PRD、MIN、MAX 随输入和重置同步，整笔撤销重做。实际重开新值及旧自定义计算的原缓存。 | [pdfFormCalculations][run72]、[pdfFormValidation][run76] |
| PDF-117 | 签名验证状态和后续修订 | 实测通过 | pdf-31、pdf-33、认证修订、签名字节篡改及离线证据样本 | 实际签署并重开两次修订。分别核对完整性、可信和不受信任根、时间戳、证据不足及证书吊销。打开认证后允许批注、签名字节遭篡改及权限不同的文档，定位修订和后续更改。测试根只载入隔离进程。 | [appearance][run23]、[appearance · 测试根][run5]、[certificationScope][run25]、[signatureValidation · 测试根][run6]、[signedRevision][run135]、[signedRevision · 测试根][run7]、[signing][run136]、[signing · 测试根][run8]、[timestamp][run138]、[timestamp · 测试根][run9]、[文件核验][pdf-verification] |
| PDF-102 | 待应用遮盖标记 | 实测通过 | pdf-25、pdf-20 | 文本与区域放置待遮盖标记，预览外观并检查其临时状态。移动、撤回、撤销重做后保存。在旋转扫描页画区域，重开核对原生标记几何与扫描资源，原正文仍可检索。 | [marks][run35]、[文件核验][pdf-verification] |
| PDF-103 | 确认导出脱敏副本 | 实测通过 | pdf-26 至 pdf-29、comparison-29、pdf-ui-118-hidden-visible-20261212-a9f3 | 确认标记、源修订和输出名。取消或不支持的 OCR 及共享范围未生成副本。改为可处理范围后导出六份实际副本，从文件树逐份重开并保留原文件。 | [redaction][run130]、[文件核验][pdf-verification] |
| PDF-104 | 脱敏副本的重开核验 | 实测通过 | 六份实际脱敏副本及不匹配对照 | 用新会话重开输出，核对实际像素、文字与 OCR 提取、搜索、复制、图像及路径，检查页数、待遮盖标记和单次重写。独立解码内容流，核验保留的公开内容。用错误摘要与错误目标像素检查不匹配报告，区分预览、已导出、待核验及部分失败。 | [redaction][run130]、[文件核验][pdf-verification] |
| PDF-118 | 历史修订、隐藏内容与清理副本 | 实测通过 | pdf-12、pdf-26 至 pdf-29、comparison-29、pdf-ui-118-hidden-visible-20261212-a9f3 | 重开检查旧修订、不可见 OCR、共享图像及隐藏层。独立内容流中的 VISIBLE-118、HIDDEN-118 和命中路径被移除，HIDDEN-KEEP-118 仍在。无法安全改写的共享范围限制导出。另验按选项清理附件、元数据及 XMP，取消后迟到结果未下载，源文件未写入。 | [cleanup][run26]、[redaction][run130]、[文件核验][pdf-verification] |

## P1

| 编号 | 条目 | 结果 | 样本 | 操作和实测结果 | 本轮证据 |
|---|---|---|---|---|---|
| PDF-UI-015 | 分裂按钮 | 实测通过 | 重叠批注样本、具真实权限限制的样本副本 | 独立悬停主键和箭头。按住主键时仅主键受压，松手启动上次矩形。箭头展开时显示上次项并且不启动绘制，Esc 回原键。用受限制的测试凭据重开真实加密副本，验证禁用状态及原因，批注命令不可调用。 | [pdfAnnotationPlacement][run44]、[pdfAnnotationSplitPermissions][run45] |
| PDF-UI-016 | 切换按钮/单选组 | 实测通过 | pdf-01、混合原生样本 | 实际切换区域工具、手形和选择工具，核对按下状态及 Esc。未选择内容时禁用粗体，选中混合范围时显示 mixed。用原生组合键切换为选中态，单次写回。撤销恢复混合值，重做和保存重开核对原生式样。 | [pdfCanvasTools][run51]、[pdfTextStyleCombos][run123] |
| PDF-UI-017 | 下拉列表与组合框 | 实测通过 | pdf-87、原位背景样本 | 筛选字体后悬停 Times，预览原纸面上的实际字形与图片底。移出恢复，Esc 还原原范围。真实滚动字号列表，用方向键及 Enter 选 8 pt，重开下拉核对当前勾选。撤销重做后关闭文件重开，核对原生选中文字。 | [pdfTextStyle][run122]、[pdfTextStyleCombos][run123] |
| PDF-UI-018 | 数字属性与微调按钮 | 实测通过 | pdf-09、原生重叠字段样本 | 在旋转页核对 pt 边距。原生 Widget 宽度用方向键步进，Esc 恢复，负宽度在输入旁提示。鼠标长按连续预览，松手只产生一个事务，焦点回到刷新后的同一属性。验证 Enter 与失焦各提交一次、撤销重做和重开后矩形。 | [pdfNumericProperties][run98]、[pdfPageCrop][run102] |
| PDF-UI-019 | 文档颜色及注释样式选择器 | 实测通过 | pdf-87、pdf-18、原位背景与重叠样本 | 读取实际对象颜色、混合样式及批注不透明度。取消字色后验证旧稿与选区，确认后仅修改所选字符。分别设置边框、字色和填充，检查无填充以及主题中的临时预览。比较关闭重开后的原生颜色和透明度。 | [pdfAnnotationPlacement][run44]、[pdfMixedStyleToolbar][run90]、[pdfTextStyle][run122] |
| PDF-UI-020 | 样式图库 | 实测通过 | 重叠模式样本、pdf-47 | 14 个图章缩略图等高。筛选后保留当前勾选，移到另一图案只有暂态预览，滚轮独立滚动图库，确认放置才生成一次事务，撤销重做并重开核对原生 Stamp。内置单选图案同步生成，混合已有样式和异步缩略图在此图库无对应状态。 | [pdfNativeScrolling][run97]、[pdfStampGallery][run116] |
| PDF-UI-021 | 右键菜单 | 实测通过 | pdf-01、pdf-34、pdf-57、负原点及重叠字段样本 | 阅读选区内右键保留原文，检查复制快捷键和批注分组，Esc 关闭。旋转页中核对菜单位置，受限副本显示复制禁用原因。真实图像与表单设计命中各自的菜单，在重叠内容处用字段属性入口核对原对象。 | [pdfCrossPageSelection][run60]、[pdfInPlacePictureEditing][run78]、[pdfNativeQuarterTurns][run96]、[pdfNumericProperties][run98]、[unlock][run139] |
| PDF-UI-022 | 浮动迷你工具栏 | 实测通过 | pdf-01 | 真实范围选择松手后显示。核对工具位于视口内并避开选区，移到工具时保留状态及文档焦点，移出后延迟收起但仍保留原选文。复制原范围，高亮时生成原生对象并清理工具。 | [pdfCrossPageSelection][run60] |
| PDF-UI-023 | 提示气泡与实时数值 | 实测通过 | pdf-57 | 核对图片手柄的动作说明和修饰键。实机移动、缩放及旋转时分别显示 X/Y、宽高和 45°，在视口底部翻转到指针上方。反馈不接收指针。松手与 Esc 立即移除提示，写回和重开核对原生坐标。 | [pdfImageTransform][run77] |
| PDF-UI-024 | 侧边栏与分隔条 | 实测通过 | pdf-03、pdf-47、pdf-91、字段重叠样本 | 实际拖动导航窗格及属性窗格，核对缩放与页面位置。属性输入焦点保留，画布仍显示同一 Widget。折叠书签分组或关闭两个窗格后，焦点回到原文档与选中目标。 | [pdfBookmarkPane][run50]、[pdfCompactDock][run56]、[pdfNumericProperties][run98]、[pdfWorkbench][run126] |
| PDF-UI-031 | 跨视口与窗口 | 实测通过 | pdf-47、同名独立文件、原位背景样本 | 逐次调整实际开发版窗口与 Dock，最大化后核对缩放、页码及位置，两个面板的原生选区与覆盖层互不串用。在 Electron 渲染进程把 DPI 从 1 调到 2 再恢复，检查纸面 CSS 尺寸、栅格像素倍增及恢复和页码输入焦点。另在两块实际 2× 屏幕之间往返移动窗口，100% 下纸宽保持 320 CSS px，页码焦点及正文命中保留。 | [pdfCompactDock][run56]、[pdfIsolation][run82]、[pdfNativeNavigation][run95]、[pdfPhysicalScreens][run108]、[viewport][run141]、[系统输入与屏幕][system-input-and-display] |
| PDF-UI-032 | 页码、状态与进度 | 实测通过 | pdf-09、pdf-20、pdf-31、pdf-47、pdf-59、PDF/A 样本 | 观察物理及逻辑页码、缩放、工具、标签脏状态和保存。分开核对指定页渲染失败、识别批次的占用与单页错误、签名修订报告，以及实际打印和合规副本预览的进度与归属。 | [pdfConformanceCopy][run58]、[pdfMixedOcr][run88]、[pdfPrintLayout][run111]、[signatureValidation · 测试根][run6]、[signing][run136]、[signing · 测试根][run8]、[viewport][run141] |
| PDF-UI-033 | 多语言及字体回退 | 实测通过 | pdf-09、pdf-87、复杂文字方向样本 | 在窄栏实机切换中英文，核对 DIVIDER 原生页标签及长按钮，强制 RTL 排版核对文字与图标尺寸。另以 RTL 文档实测字符选择、插入和保存重开，核对缺失 CJK 字体时的新字形。 | [macInlineIme][run33]、[pdfCaretNavigation][run52]、[pdfLocale][run87] |
| PDF-UI-040 | 键盘与辅助技术 | 实测通过 | pdf-61、pdf-87、pdf-91、pdf-18、字段重叠样本 | 使用 macOS 原生辅助功能接口核对标题、字段名和值及工具角色，系统复制键复制标记表格，关闭辅助阅读回原页。键盘依次进入工具、导航、书签和表单，Tab 跨页。强制高对比与减弱动画下焦点环保留，原 PDF 位图一致。 | [macInlineIme][run33]、[pdfBookmarkPane][run50]、[pdfModeRouting][run93]、[pdfNativeAccessibility][run94] |
| PDF-010 | 页面跳转框 | 实测通过 | pdf-02、pdf-47 | 查看物理页与逻辑标签、页总数和活动缩略图。首尾相应箭头禁用，实际 Enter 提交页码。空值、零、小数及越界恢复当前值及视口。返回和前进恢复原阅读位置。 | [pdfPageJumpHistory][run104]、[reader][run129] |
| PDF-011 | 缩略图导航窗格 | 实测通过 | pdf-01、pdf-09、pdf-47 | 核对活动页 2 px 标记和非活动页细悬停框。10 页文件的末页缩略图在首张画布就绪后仍保持待绘制，End 露出末页时渲染，Enter 定位实际末页。普通编辑拖动不重排。对页模式核对物理页码和逻辑标签。 | [pdfPageReorder][run105]、[pdfThumbnailNavigation][run124] |
| PDF-012 | 书签树 | 实测通过 | pdf-91、pdf-09 | 键盘折叠及展开原生多层目录，校验子节点缩进、焦点及展开状态。右键通过对应命令跳至正确页、位置和缩放，标记当前目的地。点击无效书签显示原因，保持当前页。关闭侧栏后焦点回到阅读位置。 | [pdfBookmarkPane][run50]、[pdfNativeNavigation][run95] |
| PDF-013 | 导航侧栏切换及拖分隔条 | 实测通过 | pdf-47、pdf-04、pdf-91、附件及重叠字段样本 | 实际切换缩略图、书签、附件、批注和图层，核对激活状态。表单设计中按住导航分隔条，在松手前确认适应宽度重新计算，保留同一字段、页码及纸面坐标。分隔条获得键盘焦点。 | [accessibleReading][run21]、[pdfAttachmentPresentation][run47]、[pdfCompactDock][run56]、[pdfNumericProperties][run98] |
| PDF-014 | 区域缩放/放大镜 | 实测通过 | pdf-01 | 手形转区域工具，拖框显示实时轮廓，Escape 恢复手形和缩放。再次拖动真实改变比例，无文件写入。 | [pdfCanvasTools][run51] |
| PDF-015 | 视图旋转及页面锚点 | 实测通过 | pdf-47、pdf-59、原位重叠与负原点样本 | 左右旋转保留页面及滚动锚。重新投影后核对字形、图片、字段、实际批注和查找覆盖层。90° 读者视图下另导出两页实际打印 PDF，逐页渲染与原方向的结果相同，源文件字节保持。 | [pdfModeRouting][run93]、[pdfNativeQuarterTurns][run96]、[pdfPrintLayout][run111]、[pdfSearch][run114]、[viewport][run141] |
| PDF-016 | 全文查找、定位和结果高亮 | 实测通过 | pdf-01、pdf-20、原位背景样本 | 全文计数、同页前后两处、远页定位、跨行查询、表格与旋转字形，区分 OCR 和原生，改变和清除查询回收覆盖层。 | [ocr][run39]、[pdfNativeNavigation][run95]、[pdfSearch][run114] |
| PDF-017 | OCR 文字与可选层提示 | 实测通过 | pdf-20、pdf-24、pdf-ui-mixed-native-ocr-line-20261211 | 用 Vision 识别同一行混排的原生与扫描字形，去掉原位重叠，保留另一行同名扫描文字。纠正识别结果并核对范围，实际保存后重开检索、复制跨来源词组并辨认各来源。Poppler 对保存前后逐像素比较，提取结果及不可见文字层读回一致。 | [editableOcr][run27]、[ocr][run39]、[pdfMixedOcr][run88]、[内容核验][independent-details] |
| PDF-109 | 扫描识别预览与纠正 | 实测通过 | pdf-20、pdf-21、pdf-24、同页混合样本 | 实际识别指定页和矩形区域，核对页状态、进度、图像与原生来源、低置信度及框选几何。停止时中止迟到的真实结果。故意发送有效格式但未安装的语言，验证 Vision 的实际错误及单页重试。已完成页纠正保留，写回后关闭重开检查各页及识别搜索。 | [editableOcr][run27]、[ocr][run39]、[pdfMixedOcr][run88]、[内容核验][independent-details] |
| PDF-107 | 无障碍阅读与复制来源 | 实测通过 | 原生标签阅读、pdf-61、pdf-20、混排 OCR 样本 | 核对文档标题、段落、列表、图形描述、表格标题和字段。macOS 辅助功能接口返回实际标题、字段名称和值，系统复制键从表格选区复制 940 kg。关闭面板回到所阅读的纸面和辅助阅读入口。无标签、不可用以及 OCR 来源均能辨识。 | [accessibleReading][run21]、[pdfMixedOcr][run88]、[pdfNativeAccessibility][run94] |
| PDF-124 | 阅读位置与历史跳转 | 实测通过 | pdf-01、pdf-09、pdf-47、pdf-91 | 分别从查找、书签、实际内部链接和物理页码跳转再后退或前进。复核原页和逻辑标签，在 175% 旋转页对比前后的两轴滚动、缩放和视图方向。删除选页时落在相邻有效页，无效书签保留当前页并给出原因。 | [pdfBookmarkPane][run50]、[pdfPageJumpHistory][run104]、[pdfPageReorder][run105]、[pdfSearch][run114] |
| PDF-022 | 阅读选文快捷工具 | 实测通过 | pdf-01、pdf-34 | 实机拖选期间没有工具栏，放手后在选区附近出现。保留焦点并复制原顺序的文字，分别创建高亮、下划线、删除线与波浪线。右击原选区保留同一范围，Esc 关闭。针对禁止复制的实际文件验证入口和权限提示，四种新批注关闭重开后均保有原生四边形。 | [pdfCrossPageSelection][run60]、[unlock][run139] |
| PDF-032 | 文字块旋转 | 实测通过 | pdf-01、pdf-40、pdf-60、pdf-87 | 将文字旋转至 30°，用原生 Tm 对照局部角度和预览。撤销重做后在实际旋转字形处进入页内输入，保存重开核对方向和字体。旋转剪裁和竖排源码显示具体限制，双击保持原生历史。 | [macInlineIme][run33]、[pdfComplexText][run57]、[pdfTextRotation][run121] |
| PDF-033 | 在页上新增正文文字 | 实测通过 | pdf-01 | 从编辑工具点击画布新建或拖框，空白撤销无事务。输入写为原生正文，核对位置、批注树、撤销重做及保存重开。 | [pdfCanvasTools][run51] |
| PDF-034 | 创建后调整文字框 | 实测通过 | pdf-01、pdf-87、双向文字样本 | 在纸面点击和拖框新增原生文字，键入两行并观察有效宽高、局部换行、选区与投影。切为 mm 后拖右柄，分别验证确认、取消、撤销重做。重开读出两行文字及新宽度。 | [pdfCanvasTools][run51]、[pdfCaretNavigation][run52]、[pdfDirectEdit][run61]、[内容核验][independent-details] |
| PDF-035 | 文字属性与字符范围 | 实测通过 | pdf-01、pdf-50、pdf-87、混合原生样本 | 核对混合字体、字号、字色及粗斜状态，取消后保留实际字符选区。对选中范围写入字体、字号、字色、字距、粗斜、装饰线和基线偏移，核对相邻字形。对整块原生正文验证行距、两端对齐、范围及超限处理。保存重开核对实际操作符与几何。 | [macInlineIme][run33]、[pdfMixedStyleToolbar][run90]、[pdfTextBlock][run117]、[pdfTextStyle][run122] |
| PDF-036 | 缺失或嵌入子集字体提示 | 实测通过 | pdf-87、许可测试字体 | 核对原字体、作用范围和可嵌入许可。替代字体缺少 U+2603 时显示真实字形错误，输入较长的中文后按原生字体度量显示超宽并阻止应用。改为合法文本后检查原生预览、相邻文字与实际重开的 CID、ToUnicode 和嵌入字体。 | [macInlineIme][run33]、[pdfEmbeddedFont][run64] |
| PDF-037 | 文字格式选择与浮动菜单 | 实测通过 | pdf-50 | 真实右键保留选区，使用浮栏只加粗命中文字。分别执行复制、剪切、删除和粘贴，两行粘贴留在同一原生文字流。撤销重做范围内的修改并保存重开。使用会话内隔离剪贴数据。 | [pdfClipboard][run54] |
| PDF-038 | 多文本块选择 | 实测通过 | pdf-01 | 使用 ⌘ 选两个文字块，区分主框与虚框。成组移动、统一设置字号和按数量确认删除，核对第三块及单事务撤销。双击其中一块只打开该块的页内输入，关闭重开核对原生位置。 | [pdfTextGroup][run118] |
| PDF-039 | 块间重叠反馈 | 实测通过 | pdf-01 | 向邻块拖动时提示重叠，在页边显示吸附线。Escape 清理两种临时反馈，随后移动已选块并核对未选块保持原位。 | [pdfTextGroup][run118] |
| PDF-110 | 查找与替换原生文字 | 实测通过 | pdf-50、pdf-40、已保存的原生及 OCR 混排样本 | 逐条核对位置、前后文、替换预览和勾选。故意提交原字体无法编码的字符，显示原因并保留两条勾选。修正后写回，整批撤销重做，关闭重开核对未勾选文字。另打开真实 Type 3 及 OCR 同名结果，显示禁止原因与对应入口。 | [pdfFindReplace][run70]、[pdfMixedOcr][run88] |
| PDF-047 | 旋转手柄与角度 | 实测通过 | pdf-57 | 从外侧手柄绕中心旋转，Shift 吸附到 45°，测量角度与原生矩阵，撤销重做并保存重开。90° 旋转入口另在图片回归验证。 | [pdfImageTransform][run77]、[pictureEdit][run127] |
| PDF-048 | 对象等比与中心调整 | 实测通过 | pdf-57 | 用手柄快捷键说明验证 Shift 网格、⌘ 或 Ctrl 等比、⌥ 从中心。保持指针不动时按下和释放修饰键，预览立即切换。用 Ctrl 和 ⌥ 组合实际提交，对照预览尺寸和中心，撤销恢复。边点越过对侧停在 1 pt，图像不翻转，其他实例位置保持。 | [pdfImageTransform][run77] |
| PDF-049 | 图片裁剪模式 | 实测通过 | pdf-57 | 在实机画布区分原图虚线、裁框、遮罩及八个手柄。拖真实边柄缩小范围，再拖内部令图片在裁框内移动。Esc 保留原裁剪。提交、撤销、重做及关闭重开后核对原生 CTM、剪裁路径与邻近共享实例。 | [pdfInPlacePictureEditing][run78] |
| PDF-050 | 图片替换 UI | 实测通过 | pdf-57、test1 的正方形图片及已有替换图 | 从实际图像右键打开替换，对比保留原尺寸、完整适应和填满的三张真实页面光栅预览。取消后原实例完全相同。提交填满模式及默认替换，保存重开核对当前图片及同页和第二页的其他共享实例。 | [pdfInPlacePictureEditing][run78]、[pictureEdit][run127] |
| PDF-111 | 添加图像及当前实例落点 | 实测通过 | pdf-57、现有新增及替换 PNG | 从文件和桌面测试会话的隔离 ClipboardItem 读取 PNG。在页上预览比例、位置和边界夹限，确认位置、取消及撤销重做，保存重开验证实际像素。替换当前实例后分别检查其他位置的图像、透明度和剪裁。 | [pdfObjectClipping][run99]、[pictureEdit][run127] |
| PDF-051 | 智能对齐线 | 实测通过 | pdf-57 | 调整解除吸附距离，拖图近页边、页中心、真实文字基线生成导线，保持在新增的 10 px 距离，移出后释放。松手写入原生边距，取消中心和基线预览不写入，撤销可恢复原图位置。 | [pdfImageTransform][run77] |
| PDF-052 | 精确坐标尺寸面板 | 实测通过 | pdf-57、pdf-09、字段设计样本 | 旋转阅读视图后用实际指针选同一图，面板显示原 PDF 坐标系的 X/Y、尺寸和图片角度。拒绝负宽度后输入 130 pt，观察重绘，依次撤销、重做及保存重开。另测原生字段和裁框。 | [pdfImageTransform][run77]、[pdfNumericProperties][run98]、[pdfPageCrop][run102] |
| PDF-053 | 对象排列和层级 | 实测通过 | pdf-57、pdf-80、pdf-83、原生重叠样本 | 置顶、置底后复核遮挡像素和点击命中。对可编辑图片及路径使用对齐工具。三条独立矢量路径对齐、等距分布、组合，重开核对同一组的三个引用，起点横坐标为 100、205、310 pt。受剪裁、共享或混合的不可组合对象显示限制。 | [objectPicks][run38]、[pdfArrangeObjects][run46]、[pdfImageTransform][run77]、[pictureEdit][run127]、[vectorAppearance][run140]、[内容核验][independent-details] |
| PDF-059 | 下划线与删除线 | 实测通过 | pdf-01 | 实际跨行拖动分别建立 Underline 和 StrikeOut。逐段核对底部及中线坐标、原生颜色和随字高的线宽，每段各一条。撤销一次操作并重做，保存重开读取两个不同类型的原生注释并对照单独选中框。 | [pdfCrossPageSelection][run60] |
| PDF-060 | 波浪下划线 | 实测通过 | pdf-01、原位旋转背景样本 | 波浪线沿原生文字四边形，以文档单位逐段绘制，核对预览线宽与原生注释外观。撤销、重做和重开后 QuadPoints 保持。缩短原生正文，选中对应波浪线会显示原锚错开，删除只作用该条注释。 | [pdfCrossPageSelection][run60]、[pdfTextMarkup][run119] |
| PDF-062 | 便签就地创建 | 实测通过 | pdf-ui-overlap-routing-20261210 | 在页上放置便签锚点并聚焦输入。Esc 清除后重建，提交中文原生注释和作者。确认页上选中和列表内容，保存重开核对。 | [pdfAnnotationPlacement][run44] |
| PDF-063 | 便签拖动 | 实测通过 | pdf-ui-overlap-routing-20261210 | 短点击固定便签气泡，连续拖动显示轮廓，松手按实际页单位更新 Rect。气泡继续固定，连线随其中心移动，便签尺寸保持。撤销重做及保存重开核对当前 Rect。 | [pdfAnnotationPlacement][run44] |
| PDF-064 | 批注气泡与连线 | 实测通过 | 原生 Popup 样本、重叠批注样本 | 实际悬停延时打开，单击固定，245% 缩放触发边缘翻转。滚动后连线仍锚在图标中心，误差小于 1 DIP。点击空白收起，关闭按钮恢复可聚焦入口。另一份样本保持气泡打开并拖动便签。重开的 Popup 保留文件定义的颜色、初始开合和位置。 | [pdfAnnotationPlacement][run44]、[pdfPopup][run110] |
| PDF-065 | 批注列表面板 | 实测通过 | pdf-18、pdfium-linearized-circle-annotation | 在实际侧栏验证图标、文字、作者、时间、状态，按页、作者及原生时间排序。按作者或关键词过滤，在更多菜单跳到第二页目标，再点列表回到首条。正文及事务保持原样。 | [pdfReviewWorkflow][run113]、[review][run132] |
| PDF-066 | 回复、解决及状态 | 实测通过 | pdf-18 | 从原批注卡片进入回复并检查输入焦点。草稿存在时点击其他页不离开当前对话，Esc 后核对无写入。提交回复，检查层级，解决后再打开，列表及实际页上的状态图标同步。重开副本核对原批注内容、回复原生 IRT 与 State。 | [pdfReviewWorkflow][run113] |
| PDF-067 | 注释文本框/打字机 | 实测通过 | pdf-ui-overlap-routing-20261210 | 拖框放置，释放时在框内聚焦 caret。独立设置字色、边框和填充颜色、透明度、虚线和线宽。重开实际 PDF 并检查 FreeText 和原生 AP。 | [pdfAnnotationPlacement][run44] |
| PDF-068 | 文本框控制点 | 实测通过 | pdf-ui-overlap-routing-20261210 | 使用八向手柄缩窄文本框并检查实际换行，内部显示 I-beam 并进入文字态。文字态 Delete 删字符，对象态 Delete 删批注。撤销、重做及关页重开后复查形状和外观。 | [pdfAnnotationPlacement][run44] |
| PDF-069 | 绘制矩形和椭圆批注 | 实测通过 | pdf-18、原位重叠样本 | 实机在页上分别拖出矩形与椭圆，核对点击阈值和取消。拖动不再移动指针时按下或放开 Shift，椭圆即时在等宽高与原尺寸之间切换。核对描边、填充、虚线、不透明度以及保存重开后的 Circle、Square 和原有对象。 | [pdfAnnotationPlacement][run44]、[pdfLineTools][run85] |
| PDF-070 | 线条及箭头 | 实测通过 | pdf-ui-overlap-routing-20261210、pdf-18 | 绘制直线和箭头时显示箭头头部、长度和角度，按住并释放 Shift 观察变化。单独拖终点，撤销重做，再拖线身一起移动端点。调整线宽后保存重开核对 Line、端点、宽度和 AP。 | [pdfLineTools][run85]、[review][run132] |
| PDF-071 | 多边形/云线 | 实测通过 | pdf-ui-overlap-routing-20261210 | 实机逐点绘制，核对橡皮筋、点数不足、退格撤点和 Esc 全部取消。点击起点闭合多边形，拖动顶点确认或取消，双击闭合云线，保存重开核对 Vertices 与 BE。 | [pdfPolygon][run109] |
| PDF-072 | 自由画笔墨迹 | 实测通过 | pdf-18 | 真实鼠标悬停显示笔宽，连续采样平滑，松手一次事务。Electron 注入不同压感的笔指针，捕获取消后无半笔，重新落笔的多级线宽写入原生墨迹外观。独立重读实际副本，检查四个压力采样及写入的线宽。压感和掌触用 Chromium 指针注入，实体笔验证另列 PDF-UI-034。 | [pdfInkAndFields][run79]、[pdfPenPressure][run107]、[压力与笔宽][pen-event-appearance] |
| PDF-073 | 橡皮擦墨迹 | 实测通过 | pdf-18 | 用真实鼠标核对圆形热区，悬停显示可擦墨迹。Esc 取消一笔暂态擦除，连续扫过中段只产生一次事务，原墨迹拆为两个 Ink 路径。整笔擦除、撤销、重做及保存重开时保留另一条墨迹和 Handoff outline 原生矩形。 | [pdfInkAndFields][run79] |
| PDF-074 | 注释属性浮动面板 | 实测通过 | pdf-18、重叠模式样本 | 从原生便签、FreeText、形状属性更改颜色、文字属性、线宽、线型、填充及不透明度。默认样式仅影响新绘制对象，新椭圆预览和保存结果一致。多选显示颜色混合，批量统一绘制颜色后撤销。 | [pdfAnnotationPlacement][run44]、[review][run132] |
| PDF-075 | 图章库与放置 | 实测通过 | pdf-ui-overlap-routing-20261210 | 分类查找图章，核对选中、指针跟随和取消。点击放置后核对八个手柄、尺寸变化、撤销重做与重开后的图章、作者和时间。 | [pdfStampGallery][run116] |
| PDF-119 | 批注交换与范围核对 | 实测通过 | pdf-19、原版的第二份副本、测试 XFDF | 预览每条记录的来源作者、物理页和同名更新。先用不存在的第 29 页得到阻止和原因，随后分别导入第 1、2 页。导出所选回复、当前页和全部。将整份 XFDF 导回独立原始 PDF 副本并保存重开，比对坐标、颜色、回复引用和原正文。 | [review][run132] |
| PDF-112 | 创建空白 PDF 或从图片创建 | 实测通过 | A4 空白页、01-intake-gray.jpg | 从文件树新建空白 PDF 和图像 PDF，保存、重开，以 pdfinfo 验证页数和 A4，并核对扫描像素。 | [pdfCreation][run59] |
| PDF-080 | 页面组织模式 | 实测通过 | pdf-09 | 阅读缩略图跳至逻辑页 ii。组织模式才接收多选、拖动、重排和页面删除。检查物理序号、逻辑标签、活动页、组选和页操作。保存重开的目录与页内链接仍指向原目标，退出组织后导航至结果页。 | [pdfPageReorder][run105]、[reader][run129] |
| PDF-081 | 页面缩略图多选 | 实测通过 | pdf-09 | 组织模式用 Shift 连选、Cmd 非连续选择、Cmd+A 全选。核对计数、活动与组选边框及保留一页的反馈。实际 Backspace 打开仅针对所选页的确认。取消及受引用页失败保留页树，确认另一组选页后撤销、重做及保存重开。 | [pdfPageReorder][run105] |
| PDF-082 | 拖动缩略图重排 | 实测通过 | pdf-09 | 非邻页向后拖与连续组向前拖，核对数量、插入线、滚动、逻辑标签及撤销重做。保存重开后分别点击既有链接和书签，均跳至原目标迁移后的物理页。 | [pdfPageReorder][run105] |
| PDF-083 | 页面插入/复制入口 | 实测通过 | pdf-49、comparison-50、pdf-47 | 页面工具打开空白或外来页预览，插入起点带线条和新页序。取消后原页序保持。确认空白及复制页后，新页实际成为活动页，分别撤销恢复。外来页显示两张缩略图及原方向，保存重开对照逻辑标签和内部链接。 | [pdfPageImport][run103]、[pdfPageReorder][run105] |
| PDF-084 | 永久旋转选定页 | 实测通过 | 原生负原点、旋转及 UserUnit 样本 | 多选不同原生角度的两页执行一次永久旋转，查看方向独立。拖动前后核对页面和 Widget 的真实命中，整笔撤销重做，关闭重开后核对两个原生 Rotate 值。实际打印 PDF 的纸张尺寸也与永久方向相符。 | [pdfPageRotation][run106] |
| PDF-085 | 删除与提取页 | 实测通过 | pdf-09、pdf-47、pdf-49 | 实机打开选页删除确认，核对页标签及仍引用所选页的链接。文档拒绝断开真实引用时保留原页树。另确认删除两页并定位相邻页，核对全选时必须保留一页。撤销、重做后打开实际已保存页树。从另一份副本抽取指定页并拆分，核对生成路径、原生方向、可编辑内容和源字节。 | [pageCopies][run40]、[pageSurfaces][run41]、[pdfPageReorder][run105] |
| PDF-113 | 跨文件插页与合并 | 实测通过 | pdf-49、comparison-50、pdf-47、pdf-67、pdf-89 | 实际选来源、范围和插入点，预览缩略图页序、方向及映射说明。遗漏链接目标和导入含结构标签的页时报告原生限制，取消保持当前页树。合并时显示同名字段及其具体新名。实际重开验证资源像素、链接跳转、命名字段值和隔离重置。 | [pdfFormMerge][run74]、[pdfPageImport][run103] |
| PDF-086 | 页面裁剪模式 | 实测通过 | pdf-09 | 从旋转 90 度、UserUnit 1.25 的实页拖出裁框，检查八点、遮罩和原生画布，核对 CropBox 和 MediaBox。 | [pdfPageCrop][run102]、[内容核验][independent-details] |
| PDF-087 | 裁剪手柄与精确边距 | 实测通过 | pdf-09 | 实机拖动旋转页的裁剪边与裁剪角，核对两个边距轴、八个手柄及 pt 输入。无效边距须保留至少 1 pt，Escape、失去捕获和切模式后回滚，旧 CropBox 可撤销重做。 | [pdfPageCrop][run102]、[内容核验][independent-details] |
| PDF-088 | 裁剪应用范围 | 实测通过 | pdf-09 | 逐项操作当前、选定、奇数、偶数和全部页。按页数预览、说明混合页面按比例处理。实测 CropBox、当前缩略图及画布比例、编辑控件更新、整体撤销重做并保存重开。 | [pdfPageCrop][run102]、[内容核验][independent-details] |
| PDF-089 | 裁剪结果及内容范围提示 | 实测通过 | pdf-09 | 确认页上提示裁剪限制可见范围，保存重开核对全部原文仍可读且 MediaBox 保留。进入保护工具定位可发起实际移除的待遮盖入口。 | [pdfPageCrop][run102]、[内容核验][independent-details] |
| PDF-090 | 阅读态链接与目标确认 | 实测通过 | pdf-ui-overlap-routing-20261210、pdf-64-passive-action-trigger-atlas、原生嵌入导航样本 | 在重叠处点击实际内部链接并核对原生页和位置。拖选同一区域时不打开链接。外链先展示真实目标，离线禁用打开，取消还原焦点。确认后核对宿主接收的地址。检查目标不存在及不受支持外部动作的反馈，原文件保持原字节。 | [pdfEmbeddedNavigation][run66]、[pdfExternalLinks][run67]、[pdfModeRouting][run93] |
| PDF-091 | 链接编辑模式 | 实测通过 | pdf-ui-overlap-routing-20261210 | 在重叠处选中现有链接而留在原页。检查八个手柄并拖宽链接，验证目的地不变，撤销恢复。Escape 回到正文工具，重开后阅读态可访问新链接。 | [pdfLinkEdit][run86] |
| PDF-092 | 新建链接拖框 | 实测通过 | pdf-ui-overlap-routing-20261210 | 按实际矩形拖出新链接，校验选择目的地期间框仍在。取消清除，再创建并改正越界目标，撤销重做、保存重开并点击跳至第 2 页。 | [pdfLinkEdit][run86] |
| PDF-114 | 编辑书签与命名目的地 | 实测通过 | pdf-01、pdf-50、pdf-91 | 从真实目录重命名、拖至另一节点前和缩进到该节点。Esc 取消待放置位置。在第 3 页 175% 捕获并更新 XYZ，添加子书签并撤销重做，保存重开核对层级和确切坐标。另校验命名目的地在页面移动、裁剪和移除后解析及无效目标提示。另创建、更新、改名和删除命名目的地，撤销后保存重开，解析 Inspection number 114 指向第 2 页 XYZ、缩放 175%。 | [actionRegistry][run22]、[catalogStructures][run24]、[pdfBookmarkEditing][run49]、[pdfBookmarkPane][run50]、[reader][run129]、[内容核验][independent-details] |
| PDF-120 | 附件、嵌入内容与外部动作 | 实测通过 | pdf-04、关联文件及嵌入影音样本、外链样本 | 文件树打开后检查所属文档、页、对象及附件名、类型和缩略图。实际查看或下载所选附件。显式打开嵌入影音并检查真实帧及权限，关闭后回到原页。核对外链确认、离线、取消和受限动作，重开已保存附件和媒体。 | [actionRegistry][run22]、[catalogStructures][run24]、[pdfAttachmentPresentation][run47]、[pdfEmbeddedMedia][run65]、[pdfExternalLinks][run67] |
| PDF-094 | 复选、单选和列表字段 | 实测通过 | pdf-16、pdf-17、重叠字段样本 | 下拉选择用键盘变更预选后 Esc 保留原值，确认后核对导出值。单选按钮在对应 Widget 互斥，Shift 方向键扩展列表两项，关闭重开核对三个原生值及外观。另检验复选框、边柄和填写命中。 | [pdfFieldPlacement][run69]、[pdfFormInteraction][run73]、[字段值][form-values] |
| PDF-095 | 签名字段与动作按钮 | 实测通过 | pdf-89、pdf-30、comparison-30-certified-and-approved、pdf-ui-form-action-signature-restriction-20261211 | 页内核对未签署、已签署和受限状态，从未签署字段打开签名报告。点击原生 ResetForm 按钮，只重置其声明字段。设计态在同处选中 Widget 并检查动作，撤销重做后保存重开。用表单按钮核对目标、离线禁用、取消还原焦点、确认后仅向宿主窗口处理器提交一次 URL。文件 URI 无法激活。外部窗口处理器记录授权请求，使用保留测试域。 | [appearance][run23]、[appearance · 测试根][run5]、[pdfFormActionSignature][run71]、[字段值][form-values] |
| PDF-096 | 表单设计模式 | 实测通过 | pdf-ui-overlap-routing-20261210、日期与计算字段样本 | 同一重叠处依次实际命中正文、链接、批注、Widget 和页内填写输入。核对设计态名称、字段类型、八点控制和字段几何属性。切回填写态焦点立即归原 Widget，从真实值填写到跨页 Tab，保存重开核对布局和值。 | [pdfFieldGroup][run68]、[pdfModeRouting][run93] |
| PDF-097 | 字段创建与定位 | 实测通过 | pdf-ui-overlap-routing-20261210 | 实机画出文本、复选、下拉和单选字段。指针停留时按 Shift，实时显示 144 × 24 pt 的吸附结果，确认前无事务。取消一框、修正重名，验证单选共享组、撤销重做，并关闭重开核对原生矩形及 7 个 Widget。 | [pdfFieldPlacement][run69]、[内容核验][independent-details] |
| PDF-098 | 字段拖动与缩放 | 实测通过 | pdf-ui-overlap-routing-20261210、日期与计算样本 | 核对八个边角热区及四种视角。拖角缩放、拖内部移动，用坐标面板输入精确页面坐标。拖近相邻字段对齐，验证预览框、参考线和 Esc 恢复。保存重开独立比较 Rect、AP、V 和 DV，核对计算值及默认值。 | [pdfFieldGroup][run68]、[pdfModeRouting][run93]、[内容核验][independent-details] |
| PDF-100 | 字段属性及 Tab 顺序编辑 | 实测通过 | pdf-14、pdf-15、字段设计和日期校验样本 | 调整字段名、默认值、限定格式及属性。对照共享值与独立 Widget。改写第一页的 /Tabs 和对象顺序，在页内逐个按 Tab 走完实际排序，继续跳到下一页，Shift+Tab 返回。原生文件关闭重开后再次遍历，其他页排序保持。 | [form][run29]、[pdfFormTabOrder][run75]、[pdfFormValidation][run76] |
| PDF-116 | 表单数据交换与扁平化 | 实测通过 | pdf-17、pdf-15、既有 XFDF | 先预览字段匹配、无匹配、非法值和将覆盖的原值，换有效 XFDF 后应用并另外导出数据。在页码标示下选择第 1 和第 2 页的三个字段生成扁平化副本，从文件树重开验证外观及交互。更改保留字段的选项，保存再重开并独立核对字段树及 AP。 | [form][run29]、[字段值][form-values] |
| PDF-101 | 数字签名流程 | 实测通过 | pdf-30、pdf-31、既有测试 RSA 和 EC PKCS #12 | 检查签名域未签时的原生图片外观及读回。选择真实签名域、证书、认证权限和输出位置。错误口令后取消输出，源文件保留并可重试。实际签署认证及会签副本，重开核对第 2 和第 3 修订，独立验证两种密钥的 ByteRange CMS。 | [appearance][run23]、[appearance · 测试根][run5]、[signedRevision][run135]、[signedRevision · 测试根][run7]、[signing][run136]、[signing · 测试根][run8]、[文件核验][pdf-verification]、[签名外观][signature-appearance] |
| PDF-121 | 打印范围、页面与批注设置 | 实测通过 | pdf-14、pdf-59、批量打印样本 | 预览奇偶、选定页、标签与物理页序，分别设置纸张、方向、缩放、边距、批注和表单。取消及受控失败后重试。用桌面导出及 Chrome 打印文档核对五组共九页。单验 Letter 纵向、75% 缩放、36 pt 边距，以及开关字段外观后的像素。 | [pdfBatchPrint][run48]、[pdfOutputForms][run100]、[pdfPrintLayout][run111]、[文件核验][pdf-verification]、[内容核验][independent-details]、[打印对照][chrome-desktop-print] |
| PDF-122 | 页面输出与色彩校样 | 实测通过 | pdf-14、pdf-21、pdf-59、原生输出配置样本 | 核对颜色配置校样。两主题分别导出 PDF 和 PNG，比较实际内容、表单开关、打印批注及旋转。解开图像 ZIP，核对第 1、3 页在裁左 10 pt、旋转 180° 后为 1173×918，读取 PNG 物理分辨率约 108 dpi，无工作台覆盖层。 | [pdfOutputForms][run100]、[pdfOutputProof][run101]、[pdfPrintLayout][run111]、[scan][run133]、[文件核验][pdf-verification]、[内容核验][independent-details]、[打印对照][chrome-desktop-print] |
| PDF-123 | 版本或文件对比 | 实测通过 | pdf-22 与 comparison-22 | 从文件树选择两份原件，逐侧切换第 2/1、2/3 页，回到文字修改和图像差异，另核对增页及关闭后源视图。分别导出两份实际打印 PDF，独立重读为 3、4 页，第 2 页重新栅格化仍存在对应图形差异，源文件字节保持。 | [review][run132]、[对比输出][comparison-print] |

## P2

| 编号 | 条目 | 结果 | 样本 | 操作和实测结果 | 本轮证据 |
|---|---|---|---|---|---|
| PDF-UI-034 | 触控与触笔 | 待实机 | pdf-18、macOS HID 设备清单 | 同页注入多点触摸和触笔事件，长按选词、拖动选择柄、双指缩放、单指平移。书写时注入掌触，检查撤销重做和重开后的笔迹与线宽。系统只识别内置触控板，直接触屏和实体笔尚待设备验证。 | [pdfInkAndFields][run79]、[pdfPenPressure][run107]、[pdfTouchInput][run125]、[系统输入与屏幕][system-input-and-display]、[压力与笔宽][pen-event-appearance] |
| PDF-018 | 可选内容组/图层面板 | 实测通过 | pdf-ast-screen-and-print-layers、pdf-12 | 真正折叠和由键盘展开组，检查显示状态、锁定说明和焦点。通过 Space 开关真实图层，屏幕绘制和可命中文字同步更新，互斥层只绘制选定的一侧。读取原生打印图层状态，分别核对屏幕实际像素与打印预览。 | [pdfLayerPanel][run84]、[reader][run129] |
| PDF-041 | 复杂文本边界调整 | 实测通过 | pdf-40、pdf-60、pdf-65、pdf-ui-ligature-native-hit-20261210 | 实机双击和读取说明，覆盖定义剪裁的字形、Type 3、竖排和未映射 CID、原生连字。验证 Type 3 保留原字体的安全入口、仿射字形实际命中、相邻普通字可原位编辑，撤销重做及重开后核对源编码和矩阵。 | [glyphHit][run31]、[pdfComplexText][run57] |
| PDF-054 | 路径/矢量编辑模式 | 实测通过 | pdf-83 | 原始复合路径编辑节点不可用且有原因。选中独立椭圆后，用真实鼠标拖曲线控制点，核对实时曲线、节点和连接线，Esc 复原。再次拖动写入局部 PDF 路径，撤销、重做及保存重开核对原生三次曲线及其他路径参数。 | [pathHit][run42]、[vectorAppearance][run140] |
| PDF-055 | 剪裁路径和可见范围提示 | 实测通过 | pdf-29 第 2 页、pdf-57 | 点击剪裁外与公共图像实际可见区，显示原始框、实际剪裁路径和可见边界。独立修改同一实例的剪裁与尺寸，分别撤销重做，保存重开核对两个实例。 | [pdfObjectClipping][run99] |
| PDF-056 | 对象列表与资源实例定位 | 实测通过 | pdf-29、pdf-57、pdf-84 | 切换旋转页对象列表，核对 Excerpt 的可定位状态及裁切前后范围。从共用图像资源定位第 2 个实例，只修改该实例并保存重开。另列出同页复用图形的绘制顺序、独立可编辑实例及两个共用 Form 实例，保存后核对原始几何。 | [formObjects][run30]、[pdfObjectClipping][run99] |
| PDF-076 | 签名外观放置 | 实测通过 | pdf-30、签名外观 PNG | 通过实际指针手写、从文件选择导入和输入文字分别进入页上预览。取消手写及导入外观，确认输入外观前在纸面使用尺寸及旋转柄，应用后一次撤销重做。重开 PDF 核对新增图像矩阵及各签名字段仍为未签署。 | [appearance][run23]、[appearance · 测试根][run5]、[pdfSignaturePlacement][run115]、[签名外观][signature-appearance] |
| PDF-077 | 测距工具 | 实测通过 | pdf-18、pdf-77 | 实际端点可拖动，测量保留导入的横纵比例。旋转视图后同一线仍为 3 m 40 cm，拖动端点时实时重算约 4 m。一次撤销重做，保存重开核对坐标及标定。另测新箭头测距的实际标注。 | [measurementCalibration][run36]、[review][run132] |
| PDF-078 | 周长/面积测量 | 实测通过 | pdf-18、pdf-77 | 真实指针逐点描边，未闭合仅显示累计距离，Esc 取消。移回起点预览平方单位，分别生成约 80 cm² 的面与 36 cm 的闭合周长路径。重开核对两类原生注释的尺度、端点与读数。 | [measurementCalibration][run36] |
| PDF-079 | 批注多选和批量操作 | 实测通过 | 重叠及受保护批注样本 | 修饰键多选并检查主次边框。实机框选同时包含锁定方框与可编辑方框，删除确认只列一条，验证锁定方框仍存在，撤销恢复可编辑方框。另测试批量改色、隐藏及删除重做的原生事务。 | [pdfAnnotationLocks][run43]、[pdfAnnotationPlacement][run44] |
| PDF-099 | 字段多选、复制及对齐 | 实测通过 | pdf-ui-form-date-calculation-20261210 | ⌘ 选中两字段，按主字段对齐。拖框选三字段做垂直等距分布。将跨页共享字段的当前 Widget 复制为独立名称，单独填写，撤销重做及保存重开核对所有值、默认值、坐标和外观。按钮、签名与单选组限制独立复制，保留原动作关系。 | [pdfFieldGroup][run68]、[字段值][form-values] |
| PDF-105 | 水印、页眉脚及背景定位预览 | 实测通过 | pdf-48、pdf-49 | 分页预览旋转水印的偏移和透明度，检查取消与清理。添加页眉脚、普通页码、Bates、纯色及图片背景，另在真实旋转页预览和应用图像水印。撤销重做，关闭重开核对原生位置、颜色、透明度、矩阵及原有字体。 | [pageSurfaces][run41]、[stationery][run137] |
| PDF-125 | 生成指定配置的 PDF 副本 | 实测通过 | pdf-64、原生清理样本、comparison-96、comparison-53 | 核对针对具体文件修订的保留说明及 QPDF 清理、快速 Web 查看副本。分别验证、下载、从文件树重开 PDF/A-4、4e、4f，再用独立 veraPDF 读取实际下载文件。缺字体样本显示失败规则，阻止下载并可切配置重试。 | [fastWebCopy][run28]、[pdfConformanceCopy][run58]、[resourceCleanup][run131]、[内容核验][independent-details]、[veraPDF][verapdf-4] |

[run5]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-trusted/appearance/
[run6]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-trusted/signatureValidation/
[run7]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-trusted/signedRevision/
[run8]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-trusted/signing/
[run9]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-trusted/timestamp/
[run10]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-visible/pdfInteractionTiming/
[run21]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/accessibleReading/
[run22]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/actionRegistry/
[run23]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/appearance/
[run24]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/catalogStructures/
[run25]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/certificationScope/
[run26]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/cleanup/
[run27]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/editableOcr/
[run28]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/fastWebCopy/
[run29]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/form/
[run30]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/formObjects/
[run31]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/glyphHit/
[run32]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/legacyRc4PageOrder/
[run33]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/macInlineIme/
[run34]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/macToolbarIme/
[run35]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/marks/
[run36]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/measurementCalibration/
[run37]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/native/
[run38]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/objectPicks/
[run39]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/ocr/
[run40]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pageCopies/
[run41]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pageSurfaces/
[run42]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pathHit/
[run43]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfAnnotationLocks/
[run44]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfAnnotationPlacement/
[run45]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfAnnotationSplitPermissions/
[run46]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfArrangeObjects/
[run47]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfAttachmentPresentation/
[run48]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfBatchPrint/
[run49]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfBookmarkEditing/
[run50]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfBookmarkPane/
[run51]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfCanvasTools/
[run52]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfCaretNavigation/
[run53]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfCertificate/
[run54]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfClipboard/
[run55]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfClipboardRouting/
[run56]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfCompactDock/
[run57]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfComplexText/
[run58]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfConformanceCopy/
[run59]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfCreation/
[run60]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfCrossPageSelection/
[run61]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfDirectEdit/
[run62]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfDrafts/
[run63]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfDragSelection/
[run64]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfEmbeddedFont/
[run65]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfEmbeddedMedia/
[run66]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfEmbeddedNavigation/
[run67]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfExternalLinks/
[run68]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfFieldGroup/
[run69]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfFieldPlacement/
[run70]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfFindReplace/
[run71]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfFormActionSignature/
[run72]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfFormCalculations/
[run73]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfFormInteraction/
[run74]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfFormMerge/
[run75]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfFormTabOrder/
[run76]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfFormValidation/
[run77]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfImageTransform/
[run78]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfInPlacePictureEditing/
[run79]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfInkAndFields/
[run80]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfInlineAppearance/
[run81]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfInteractionTiming/
[run82]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfIsolation/
[run83]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfKeyboard/
[run84]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfLayerPanel/
[run85]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfLineTools/
[run86]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfLinkEdit/
[run87]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfLocale/
[run88]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfMixedOcr/
[run89]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfMixedStyleDraft/
[run90]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfMixedStyleToolbar/
[run91]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfModeDrafts/
[run92]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfModeHover/
[run93]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfModeRouting/
[run94]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfNativeAccessibility/
[run95]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfNativeNavigation/
[run96]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfNativeQuarterTurns/
[run97]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfNativeScrolling/
[run98]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfNumericProperties/
[run99]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfObjectClipping/
[run100]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfOutputForms/
[run101]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfOutputProof/
[run102]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfPageCrop/
[run103]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfPageImport/
[run104]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfPageJumpHistory/
[run105]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfPageReorder/
[run106]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfPageRotation/
[run107]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfPenPressure/
[run108]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfPhysicalScreens/
[run109]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfPolygon/
[run110]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfPopup/
[run111]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfPrintLayout/
[run112]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfReaderGlyphs/
[run113]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfReviewWorkflow/
[run114]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfSearch/
[run115]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfSignaturePlacement/
[run116]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfStampGallery/
[run117]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfTextBlock/
[run118]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfTextGroup/
[run119]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfTextMarkup/
[run120]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfTextResize/
[run121]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfTextRotation/
[run122]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfTextStyle/
[run123]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfTextStyleCombos/
[run124]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfThumbnailNavigation/
[run125]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfTouchInput/
[run126]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pdfWorkbench/
[run127]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/pictureEdit/
[run128]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/rasterTiles/
[run129]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/reader/
[run130]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/redaction/
[run131]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/resourceCleanup/
[run132]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/review/
[run133]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/scan/
[run134]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/selectionHistory/
[run135]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/signedRevision/
[run136]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/signing/
[run137]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/stationery/
[run138]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/timestamp/
[run139]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/unlock/
[run140]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/vectorAppearance/
[run141]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d/viewport/
[pdf-verification]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/pdf-verification.json
[system-input-and-display]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/system-input-and-display.json
[independent-details]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/independent-details.json
[comparison-print]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/comparison-print.json
[pen-event-appearance]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/pen-event-appearance.json
[signature-appearance]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/signature-appearance.json
[form-values]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/form-values.json
[chrome-desktop-print]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/chrome-desktop-print.json
[verapdf-4]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/verapdf-4.json
[verapdf-4e]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/verapdf-4e.json
[verapdf-4f]: ../tmp/pdf-visual-acceptance/verify-adbfa8539d-evidence/verapdf-4f.json
