# PDF 核心引擎与 AST 架构验收记录

2026-12-15 在 macOS 独立工作树完成验收。基线为 `61ce2c90533d`，分支为 `chenjiandong/pdf-visual-interactions`。最终构建的 `tree-lock.sha256` 为 `b059a34d7ea59db09d27507739aecdf0fd30cc8b0f8236290b41345104d7f8b6`。

| 优先级 | 通过 | 总数 |
|---|---:|---:|
| P0 | 149 | 149 |
| P1 | 64 | 64 |
| P2 | 17 | 17 |
| 合计 | 230 | 230 |

## 验收方法与范围

- 桌面回归从 `MOKREW_TEST1_DIR` 指向的 test1 文件树打开样本副本。人工和 Agent 先修改同一活动 AST，保存时编译指定修订。50 号活动阶段记录 61 次 AST 读取、12 次编辑调用，重新解析源文件与整文编译均为零。保存触发一次编译。
- K223 固定组的 79 份常规文件全部打开，另有 1 份要求口令。8 个预标注目标的首屏、原文定位、编辑与撤销重做、写回、非目标区域保持和独立重开均通过。首屏按 144 dpi 比对，通道差超过 32 的像素全页上限 0.2%，8 × 8 分区的最差格上限 4%。
- 67、84 号原文件和 K223 两页最小样本均从桌面修改、撤销、重做、保存并重开。桌面输出与独立进程编译的文件逐字节相同。MuPDF 仅用于独立对照。
- K230 逐项核对 287 个必测命令。按执行方式另核对共 188 条桌面和 185 条引擎及文件检查分支，两种统计有重叠。139 次失败中有 46 次同输入复测，1 次更正了无效桌面命令，92 次缺少当轮输入，按受控引用复测。无法从后续运行反推缺失的历史输入。
- 另列的 26 份留出文件中，3 份首屏达到像素阈值，25 份可改写元数据，24 份严格重开通过。并行回归中页内输入到完整预览刷新的 p95 为 2031.7 ms。Linux ARM64 只测了无界面运行，未测 Windows、Linux 桌面和实体打印机。
- 旧版 [PDF 可视化交互验收记录](pdf-visual-acceptance.md) 单独维护。PDF-UI-034 仍待真实触屏与触笔验证。

## 核验入口

详细回执保存在仓库外的 `design/core list/验收/PDF/2026-12-14`。保留原工作树、对应构建、受控输入及验证产物时，可将 `REPORT` 设为该目录的绝对路径，在仓库根目录复核。

```sh
python3 scripts/check-pdf-core-evidence.py "$REPORT" "$REPORT/b059a34d7ea5/逐项结论.json" tmp/pdf-core-audit --release
```

## 编号与通过的检查分支

分支名对应运行回执的 `case` 字段。桌面场景在 [桌面回归入口](../scripts/check-desktop.mjs) 注册，引擎脚本按 `scripts/check-pdf-<分支名>.mjs` 命名。文件核验、签名与分组统计的具体命令见归档回执。

### P0

| 编号 | 验收目标 | 通过的分支 |
|---|---|---|
| PDF-K-001 | 确定唯一可编辑状态 | `core-ast`、`core-memory`、`core-semantic`、`core-snapshots`、`pdfAst` |
| PDF-K-002 | 区分原生事实和推断结果 | `core-ast`、`core-semantic`、`reading-order` |
| PDF-K-003 | 分开文档、会话和文件身份 | `ast-save`、`core-ast` |
| PDF-K-004 | 定义节点身份寿命 | `core-snapshots`、`core-structure`、`pdfPageImport`、`pdfRegionSplit` |
| PDF-K-005 | 标识共享资源的每次出现 | `core-ast`、`core-nested`、`pdfNestedImage` |
| PDF-K-006 | 保留原始数据与未知扩展 | `core-nested`、`core-snapshots` |
| PDF-K-007 | 冻结修订与嵌套数据 | `ast-model`、`core-snapshots` |
| PDF-K-008 | 统一对象树和内容流视图 | `core-ast`、`pdfAst` |
| PDF-K-009 | 维护引用和失效范围 | `core-snapshots` |
| PDF-K-010 | 新建和导入也从 AST 起步 | `core-access`、`core-layout`、`scan` |
| PDF-K-011 | 逐一登记所有内容读取入口 | `core-access`、`core-ast`、`core-routes` |
| PDF-K-012 | 按 ID 读取当前活动树 | `core-ast`、`pdfAst` |
| PDF-K-013 | 统一默认查询与旧页码参数 | `core-ast` |
| PDF-K-014 | 明确按路径查已保存版 | `core-ast`、`pdfAst` |
| PDF-K-015 | 禁止隐式换源 | `core-access`、`core-ast` |
| PDF-K-016 | 覆盖只读和受保护文档 | `core-access`、`core-ast`、`core-policy`、`pdfCertificate`、`protected-edit` |
| PDF-K-017 | 让选区摘录直接查询 AST | `core-ast` |
| PDF-K-018 | 让页面与资源呈现绑定 AST | `core-ast`、`core-images`、`pdfAst`、`pdfAttachmentPresentation`、`pdfCollectionFolderPresentation` |
| PDF-K-019 | 固定多次查询与分页 | `core-access`、`core-ast`、`core-snapshots` |
| PDF-K-020 | 检查摘要、搜索与自动验收的数据来源 | `core-access`、`core-ast`、`core-output-sources`、`core-policy`、`core-routes` |
| PDF-K-021 | 返回可核验的文档概览 | `core-ast` |
| PDF-K-023 | 提供原生节点检查 | `core-ast`、`core-snapshots` |
| PDF-K-024 | 返回文字与样式范围 | `core-access`、`core-glyphs`、`core-ocr`、`core-snapshots`、`core-sources` |
| PDF-K-025 | 将搜索结果反向绑定节点 | `core-snapshots` |
| PDF-K-029 | 返回可重用的编辑目标 | `core-ast`、`core-nested`、`core-snapshots`、`core-tables`、`core-targets` |
| PDF-K-030 | 给部分结果明确边界 | `core-access`、`core-semantic`、`core-snapshots` |
| PDF-K-031 | 盘点每条写入路径 | `core-ast`、`core-intents`、`core-output-sources`、`core-policy`、`core-recovery`、`core-routes`、`core-structure`、`desktop-files`、`fastWebCopy`、`pdfModelPreview`、`pdfPageImport`、`resourceCleanup` |
| PDF-K-032 | 归一编辑意图 | `core-intents`、`pdfAst` |
| PDF-K-033 | 在引擎端强制保护规则 | `core-access`、`core-permissions`、`core-policy`、`core-signing`、`core-snapshots`、`core-targets`、`pdfAnnotationLocks`、`pdfAnnotationSplitPermissions` |
| PDF-K-034 | 同时校验会话版本和节点版本 | `core-ast` |
| PDF-K-035 | 以候选 AST 预演修改 | `core-layout`、`core-preflight`、`core-snapshots`、`core-text`、`signature-revisions` |
| PDF-K-036 | 结构校验通过后原子发布 | `ast-save`、`core-ast`、`core-preflight`、`pdfAst`、`protected-edit` |
| PDF-K-037 | 批量命令维护成员身份 | `core-ast`、`pdfAst` |
| PDF-K-038 | 区分无变化与实际修改 | `core-intents`、`core-preflight`、`core-structure`、`pdfAst` |
| PDF-K-039 | 禁止编译后回读来完成编辑 | `core-ast` |
| PDF-K-040 | 让两端立即观察到同一提交 | `core-ast`、`pdfAst` |
| PDF-K-041 | 区分会话修订、树版本和磁盘版本 | `ast-save`、`core-ast` |
| PDF-K-042 | 区分输入草稿与已提交内容 | `chromiumImeCommit`、`macIme`、`macInlineIme`、`macToolbarIme`、`pdfDrafts`、`pdfImeCancellationReplay`、`pdfModeDrafts` |
| PDF-K-043 | 解决同一基线的交替写入 | `core-intents`、`pdfAst` |
| PDF-K-044 | 对齐撤销、重做和历史分叉 | `ast-save`、`core-intents`、`core-snapshots`、`pdfAst` |
| PDF-K-045 | 保护慢查询和异步预演 | `core-access`、`core-preflight`、`pdfAst`、`pdfIsolation` |
| PDF-K-046 | 让引擎与文档服务共同回滚 | `ast-save`、`core-intents`、`protected-edit` |
| PDF-K-047 | 恢复未保存的 AST 变更 | `core-intents`、`core-recovery`、`protected-edit` |
| PDF-K-048 | 处理外部源变化 | `ast-save` |
| PDF-K-049 | 处理保存期间继续编辑 | `ast-save` |
| PDF-K-050 | 释放会话与保护恢复资料 | `core-access`、`core-policy`、`protected-edit` |
| PDF-K-051 | 保留文件级来源与诊断 | `ast-model`、`core-structure`、`syntax` |
| PDF-K-052 | 还原完整交叉引用链 | `core-structure`、`signature-revisions`、`syntax` |
| PDF-K-053 | 正确解析对象与词法边界 | `core-snapshots`、`core-structure`、`syntax` |
| PDF-K-054 | 解析过滤链和图像编码 | `core-snapshots`、`core-structure`、`filter-codecs`、`image-codecs` |
| PDF-K-055 | 重建页树与继承关系 | `ast-model`、`core-structure`、`pdfPageReorder`、`syntax` |
| PDF-K-056 | 处理分段内容与局部损坏 | `core-snapshots`、`core-structure`、`graphics-operators` |
| PDF-K-058 | 隔离恢复推断与正式修改 | `core-structure`、`syntax` |
| PDF-K-059 | 控制解析资源消耗 | `core-budgets`、`core-memory`、`core-structure`、`filter-codecs`、`syntax` |
| PDF-K-061 | 统一页面坐标与单位 | `core-coordinates`、`core-snapshots`、`pdfCoreCoordinates`、`pdfNativeQuarterTurns`、`viewport` |
| PDF-K-063 | 解释图形状态栈 | `core-budgets`、`graphics-operators`、`graphicsOperators` |
| PDF-K-064 | 跟踪嵌套绘制实例 | `core-nested`、`pdfNestedImage` |
| PDF-K-065 | 区分几何边界和可见区域 | `core-layers`、`path-hit`、`pathHit`、`pdfLayerPanel`、`pdfObjectClipping` |
| PDF-K-066 | 将字形几何映射到字符范围 | `core-glyphs`、`core-metrics`、`glyphHit`、`pdfCaretNavigation`、`pdfComplexText`、`pdfCoreGlyphRanges`、`pdfReaderGlyphs` |
| PDF-K-070 | 使渲染和语义几何可相互校验 | `core-regions`、`core-snapshots`、`glyph-hit`、`path-hit` |
| PDF-K-071 | 还原矢量路径和细线 | `core-regions`、`graphics-operators`、`path-hit`、`vector-objects` |
| PDF-K-072 | 还原字形外观与文字绘制模式 | `glyph-hit`、`glyphHit`、`text-operators`、`textOperators` |
| PDF-K-073 | 还原图像样本与方向 | `image-codecs`、`imageCodecs`、`pdfImageTransform`、`raster-tiles`、`rasterTiles` |
| PDF-K-074 | 还原透明与混合 | `transparency` |
| PDF-K-078 | 消除图块与分辨率差异 | `pdfCoreTileSwitch`、`raster-tiles`、`rasterTiles`、`viewport` |
| PDF-K-079 | 区分纸面与临时视觉反馈 | `desktop-files`、`pdfCoreInline`、`pdfCorePaper`、`pdfOutputForms`、`pdfPrintLayout` |
| PDF-K-081 | 保留原始字符代码与映射 | `cid-fonts`、`cidFonts`、`core-glyphs`、`core-layout`、`core-snapshots` |
| PDF-K-082 | 区分能画、能读、能反向编码 | `core-glyphs`、`core-snapshots`、`glyph-hit`、`pdfComplexText` |
| PDF-K-084 | 统一字宽、基线与垂直度量 | `cid-fonts`、`cidFonts`、`core-glyphs`、`core-metrics` |
| PDF-K-085 | 建立字形簇映射 | `core-glyphs`、`core-layout`、`core-redaction-assets`、`pdfCaretNavigation`、`pdfComplexText`、`pdfCrossPageSelection` |
| PDF-K-086 | 新增字符前检查原字体覆盖 | `core-glyphs`、`core-layout`、`core-metrics`、`pdfCoreMissing` |
| PDF-K-087 | 按最小范围使用替代字体 | `core-clearance`、`core-fallback`、`embedded-font`、`pdfCoreFallback`、`pdfEmbeddedFont` |
| PDF-K-088 | 生成可移植的字体资源 | `core-font-reuse`、`embedded-font`、`pdfEmbeddedFont` |
| PDF-K-091 | 统一测量、预演与写回 | `core-layout`、`core-line-metrics`、`pdfCoreInline`、`pdfCoreLineMetrics`、`pdfCorePrint` |
| PDF-K-092 | 实现中文自然换行 | `core-layout` |
| PDF-K-093 | 处理标点禁则与不可拆组合 | `core-layout` |
| PDF-K-094 | 控制中英数字混排 | `core-layout` |
| PDF-K-095 | 保持行内混合样式 | `core-impact-text`、`core-line-metrics`、`pdfCoreLineMetrics`、`pdfMixedStyleDraft`、`pdfMixedStyleToolbar`、`pdfTextStyleCombos` |
| PDF-K-099 | 预判溢出与相邻内容冲突 | `core-clearance`、`core-layout`、`core-line-metrics`、`core-preflight`、`core-snapshots`、`pdfCoreClearance`、`pdfFindReplace`、`pdfKeepText`、`pdfMixedStyleDraft`、`text-block-geometry` |
| PDF-K-101 | 保留从文本到原生绘制的映射 | `core-semantic`、`core-snapshots`、`core-text` |
| PDF-K-102 | 合并分散绘制的文字片段 | `core-snapshots` |
| PDF-K-103 | 判断行、独立框和分栏边界 | `core-semantic`、`core-snapshots`、`core-text` |
| PDF-K-104 | 重建段落及换行关系 | `core-layout`、`core-line-metrics`、`core-reading`、`core-semantic`、`core-snapshots`、`pdfCoreReading` |
| PDF-K-105 | 分开绘制次序和阅读次序 | `core-reading`、`core-semantic`、`pdfCoreReading`、`reading-order`、`readingOrder` |
| PDF-K-106 | 使用标签、替代文本与标记内容 | `accessibleReading`、`core-reading`、`core-semantic`、`pdfCoreReading`、`readingOrder` |
| PDF-K-109 | 报告推断证据和不确定性 | `core-reading`、`core-semantic`、`core-snapshots`、`pdfCoreReading` |
| PDF-K-121 | 按当前原生范围修改文字 | `core-impact-text`、`core-snapshots`、`core-text`、`pdfFlowText`、`pdfKeepText`、`pdfMixedStyleDraft` |
| PDF-K-122 | 提供原位保留邻字的策略 | `core-text`、`pdfKeepText` |
| PDF-K-123 | 提供行内连续重排策略 | `core-text`、`pdfFlowText` |
| PDF-K-125 | 在提交前返回影响范围 | `core-clearance`、`core-fallback`、`core-impact-text`、`core-permissions`、`core-preflight`、`pdfCoreClearance`、`pdfFlowText`、`pdfKeepText` |
| PDF-K-126 | 保持混合格式与局部样式 | `pdfMixedStyleDraft`、`pdfMixedStyleToolbar`、`pdfTextStyleCombos` |
| PDF-K-127 | 编辑旋转和复杂背景文字 | `pdfCoreInline`、`pdfInlineAppearance`、`pdfTextRotation` |
| PDF-K-130 | 拒绝伪造原生编辑成功 | `core-access`、`core-glyphs`、`core-snapshots`、`core-sources` |
| PDF-K-131 | 区分资源定义与实例修改 | `core-ast`、`core-nested`、`pdfNestedImage`、`pictureEdit` |
| PDF-K-132 | 隔离嵌套共享路径 | `core-nested`、`pdfNestedImage`、`pictureEdit` |
| PDF-K-134 | 区分视觉裁切和去除源像素 | `core-images`、`pdfInPlacePictureEditing`、`pdfObjectClipping`、`redaction-verifiers` |
| PDF-K-138 | 删除对象时维护引用完整性 | `core-images`、`core-snapshots`、`resource-cleanup` |
| PDF-K-141 | 分别维护页面身份、物理序号与标签 | `core-ast`、`core-snapshots`、`core-structure`、`pdfPageReorder` |
| PDF-K-142 | 增删、移位和复制页 | `core-ast`、`core-pages`、`core-structure`、`pdfPageReorder`、`tagged-page-order`、`taggedPageOrder`、`taggedPages` |
| PDF-K-143 | 区分视图旋转、相对旋转与设定角度 | `core-structure`、`pdfNativeQuarterTurns`、`pdfPageRotation`、`pdfPrintLayout` |
| PDF-K-144 | 维护页面坐标与相关对象 | `core-coordinates`、`core-pages`、`pdfCorePages`、`pdfPageCrop`、`pdfPageRotation` |
| PDF-K-148 | 维护书签、命名目标和链接 | `core-pages`、`core-structure`、`linked-contents`、`pdfPageReorder` |
| PDF-K-153 | 分开查看、打印、可编辑与锁定 | `core-policy`、`pdfAnnotationLocks`、`pdfAnnotationSplitPermissions`、`pdfReviewWorkflow` |
| PDF-K-154 | 维护字段树与各处控件 | `core-fields`、`form-merge`、`pdfCoreFields`、`pdfFieldGroup`、`pdfFormMerge`、`pdfFormValidation` |
| PDF-K-155 | 按字段类型验证和提交 | `core-fields`、`pdfCoreFields`、`pdfFormInteraction`、`pdfFormValidation` |
| PDF-K-156 | 同步真实外观流 | `ast-appearances`、`core-fields`、`pdfCoreAppearances`、`pdfCoreFields`、`pdfFormValidation`、`pdfOutputForms` |
| PDF-K-161 | 识别页面上每块文字的来源 | `core-ocr`、`core-sources`、`core-visible-ocr`、`pdfMixedOcr` |
| PDF-K-166 | 避免重复文字和错误去重 | `core-ocr`、`pdfMixedOcr` |
| PDF-K-171 | 让编译器只消费指定 AST 快照 | `ast-model`、`core-snapshots` |
| PDF-K-172 | 显式区分编辑提交和文件生成 | `core-ast`、`core-locality` |
| PDF-K-173 | 保证未修改文件的字节保留 | `ast-save`、`core-snapshots`、`pdfIsolation` |
| PDF-K-174 | 生成可审计的编译计划 | `core-page-tree-copies`、`core-snapshots` |
| PDF-K-175 | 支持可靠的增量保存 | `authenticated-incremental`、`core-page-tree-copies`、`core-snapshots`、`signature-revisions` |
| PDF-K-176 | 支持受控的完整重写 | `core-page-tree-copies`、`core-snapshots`、`protected-edit` |
| PDF-K-177 | 保留编辑后的内容流语义 | `core-snapshots`、`core-text`、`pdfFlowText`、`pdfKeepText` |
| PDF-K-178 | 将写盘成功与编译成功分开 | `ast-save` |
| PDF-K-179 | 区分原位保存、另存和导出副本 | `ast-save`、`core-output-sources`、`core-policy`、`desktop-files`、`pdfCorePrint` |
| PDF-K-180 | 在新进程复核多轮往返 | `core-snapshots`、`core-structure` |
| PDF-K-181 | 建立按动作校验的权限表 | `core-access`、`core-permissions`、`core-policy`、`legacyRc4PageOrder`、`pdfAnnotationSplitPermissions`、`pdfCertificate`、`pdfCorePermissions`、`protected-edit` |
| PDF-K-182 | 处理密码和证书保护 | `certificate-protection`、`core-policy`、`pdfCertificate`、`protected-edit` |
| PDF-K-183 | 保护加密文件写回 | `certificate-protection`、`core-policy`、`protected-edit`、`unlock` |
| PDF-K-184 | 分开签名外观、字段和密码学签署 | `core-signing`、`desktop-files`、`pdfFormActionSignature`、`pdfSignaturePlacement` |
| PDF-K-185 | 签署绑定确定修订 | `core-signed-policy`、`core-signing`、`pdfExplicitSigningPolicy` |
| PDF-K-187 | 执行认证和字段锁规则 | `certificationScope`、`core-signing`、`signature-revisions` |
| PDF-K-188 | 分别报告完整性、信任和时间 | `core-access`、`core-trust`、`signature-revisions`、`signedRevision` |
| PDF-K-190 | 阻止不相容的重写与签名保留承诺 | `core-policy`、`core-snapshots`、`desktop-files`、`signature-revisions` |
| PDF-K-191 | 保留可撤销的待遮盖标记 | `desktop-files`、`marks` |
| PDF-K-192 | 隔离外观预览 | `core-policy`、`marks` |
| PDF-K-193 | 生成脱敏计划并检查覆盖范围 | `core-policy`、`redaction`、`redaction-verifiers` |
| PDF-K-194 | 精确移除原生字符 | `core-redaction-assets`、`desktop-files`、`redaction` |
| PDF-K-196 | 真正处理图像、蒙版和矢量内容 | `core-images`、`core-redaction-assets`、`desktop-files`、`pdfAlternateImages`、`redaction`、`redaction-verifiers` |
| PDF-K-197 | 消除历史和未引用对象残留 | `core-policy`、`desktop-files`、`redaction-verifiers` |
| PDF-K-199 | 重开实际输出并交叉核验 | `core-policy`、`desktop-files`、`redaction`、`redaction-verifiers` |
| PDF-K-200 | 隔离脱敏副本和原文资料 | `core-policy`、`redaction` |
| PDF-K-201 | 冻结输出的来源和范围 | `core-output-sources`、`pdfCorePrint` |
| PDF-K-211 | 测量首屏与首个有效内容 | `core-throughput`、`pdfCoreStartup` |
| PDF-K-212 | 按需解析和局部查询 | `core-locality` |
| PDF-K-213 | 限制内存和缓存占用 | `core-history`、`core-locality`、`core-memory`、`pdfCoreTileSwitch`、`raster-tiles`、`rasterTiles` |
| PDF-K-215 | 控制每次编辑的计算范围 | `core-locality` |
| PDF-K-218 | 隔离不可信文件和主动内容 | `actionRegistry`、`core-passive` |
| PDF-K-219 | 从异常和中断中恢复 | `ast-save`、`core-ast`、`core-budgets`、`core-fields`、`core-interruptions`、`core-recovery`、`core-snapshots`、`pdfIsolation` |
| PDF-K-221 | 登记构建和样本基线 | `core-evidence`、`core-holdout`、`core-manifest`、`core-public`、`core-public-holdout`、`core-routes` |
| PDF-K-222 | 建立真实文件分层样本库 | `core-archive-envelopes`、`core-compact-xref`、`core-holdout`、`core-manifest`、`core-public`、`core-public-holdout`、`core-structure`、`pdfCorePublic`、`pdfCorePublicHoldout` |
| PDF-K-224 | 自动发现架构绕行 | `core-ast`、`core-locality` |
| PDF-K-225 | 交叉验证三种入口 | `core-access`、`core-intents`、`core-preflight`、`pdfAst`、`pdfIsolation` |
| PDF-K-226 | 逐层检查修改前后差异 | `core-differences`、`core-external`、`core-snapshots`、`core-text`、`desktop-files`、`pdfAst` |
| PDF-K-227 | 用独立程序验证文件互操作 | `core-external`、`core-signed-policy`、`core-text`、`desktop-files`、`pdfAst`、`pdfCoreAppearances` |
| PDF-K-229 | 按风险和分母发布质量指标 | `core-access`、`core-ast`、`core-differences`、`core-external`、`core-holdout`、`core-ocr`、`core-quality-report`、`core-reading`、`core-recovery`、`core-tables`、`core-throughput`、`pdfInteractionTiming` |
| PDF-K-230 | 维护逐项证据和防回退样本 | `core-ast`、`core-compact-xref`、`core-evidence`、`core-manifest`、`core-memory`、`core-page-tree-copies`、`core-quality`、`core-replays`、`core-standard`、`pdfCoreStandard` |

### P1

| 编号 | 验收目标 | 通过的分支 |
|---|---|---|
| PDF-K-022 | 支持页面与矩形范围查询 | `core-snapshots` |
| PDF-K-026 | 按结构查询段落和表格 | `core-queries`、`core-reading`、`core-tables` |
| PDF-K-027 | 查询非文字对象 | `core-budgets`、`core-layers`、`core-nested`、`core-queries` |
| PDF-K-028 | 查询字段、批注与导航 | `core-passive`、`core-permissions`、`core-queries`、`core-signing` |
| PDF-K-060 | 区分保留、显示、查询和可编辑性 | `core-access`、`core-passive`、`core-restricted` |
| PDF-K-062 | 正确处理五类页面框 | `core-boxes`、`pdfCoreBoxes`、`pdfCorePaper`、`pdfPrintLayout` |
| PDF-K-067 | 输出重叠点的候选列表 | `core-boxes`、`pdfCoreBoxes`、`pdfModeRouting` |
| PDF-K-068 | 按显示用途解析图层 | `core-access`、`core-layers`、`pdfLayerPanel` |
| PDF-K-075 | 渲染渐变和图案 | `color-shadings`、`colorShadings`、`core-shading-anchors` |
| PDF-K-076 | 统一常用颜色管理 | `color-shadings`、`core-color-fallbacks`、`icc-intents`、`iccIntents`、`output-proof`、`pdfOutputProof` |
| PDF-K-080 | 建立区域级保真诊断 | `core-regions` |
| PDF-K-083 | 解释内嵌和非内嵌字体 | `cid-fonts`、`cidFonts`、`core-font-diagnostics`、`core-font-isolation`、`core-font-reuse`、`font-fallback`、`fontFallback`、`pdfEmbeddedFont` |
| PDF-K-089 | 控制多轮编辑的字体增长 | `core-font-reuse` |
| PDF-K-096 | 重建段落参数 | `core-layout`、`core-paragraphs`、`core-reading`、`pdfCoreParagraphs`、`pdfTextBlock` |
| PDF-K-098 | 支持复杂文字塑形与双向顺序 | `core-layout`、`core-shaped-files`、`core-shaping`、`core-snapshots`、`pdfCaretNavigation`、`pdfComplexText`、`pdfCoreShaping`、`pdfEmbeddedFont` |
| PDF-K-100 | 限定增量排版的影响 | `core-layout`、`core-locality`、`core-paragraphs`、`pdfCoreParagraphs` |
| PDF-K-107 | 识别文档层级和重复区域 | `core-semantic` |
| PDF-K-110 | 保持语义索引与修订一致 | `core-semantic`、`core-snapshots` |
| PDF-K-111 | 读取原生表格结构 | `core-table-edges`、`core-tables`、`pdfCoreTableEdges`、`pdfXlsxConversion` |
| PDF-K-112 | 由边线和填充重建网格 | `core-table-edges`、`core-tables`、`pdfCoreTableEdges` |
| PDF-K-113 | 识别无框表与对齐文本 | `core-table-edges`、`core-tables`、`pdfCoreTableEdges` |
| PDF-K-114 | 恢复合并、空白与多行格 | `core-table-edges`、`core-tables`、`pdfCoreTableEdges`、`pdfXlsxConversion` |
| PDF-K-115 | 绑定每格原始来源 | `core-table-edges`、`core-tables`、`pdfCoreTableEdges` |
| PDF-K-117 | 保持金额、编号和日期原文 | `core-tables` |
| PDF-K-118 | 区分印刷表格与可填写字段 | `core-fields`、`core-table-edges`、`core-tables`、`pdfCoreTableEdges` |
| PDF-K-119 | 对推断表格实施受控局部写入 | `core-access`、`core-tables`、`pdfCoreTables` |
| PDF-K-124 | 提供指定区域内段落重排 | `core-layout`、`core-locality`、`core-paragraphs`、`pdfCoreParagraphs`、`pdfTextBlock` |
| PDF-K-128 | 让批量查找替换可逐处核验 | `core-snapshots`、`pdfFindReplace`、`pdfMixedOcr` |
| PDF-K-129 | 新增、变换和删除原生文字块 | `core-oblique`、`pdfCoreOblique`、`pdfDirectEdit`、`pdfTextBlock`、`pdfTextGroup`、`pdfTextResize`、`pdfTextRotation`、`text-block-geometry` |
| PDF-K-133 | 准确替换和插入图片 | `core-masks`、`core-nested`、`imageCodecs`、`pdfCoreMasks`、`pdfInPlacePictureEditing`、`pdfNestedImage`、`pictureEdit` |
| PDF-K-135 | 精确计算对象变换 | `core-oblique`、`core-routes`、`core-targets`、`formObjects`、`pdfArrangeObjects`、`pdfCoreMatrices`、`pdfCoreOblique`、`pdfImageTransform`、`vector-objects` |
| PDF-K-136 | 编辑原生路径和绘制属性 | `core-oblique`、`path-hit`、`pdfCoreOblique`、`vector-objects`、`vectorAppearance`、`vectorObjects` |
| PDF-K-139 | 提供原始资源与显示结果两种提取 | `core-ast`、`core-images`、`core-policy` |
| PDF-K-145 | 跨文件导入完整依赖 | `core-page-imports`、`form-merge`、`pdfCoreTaggedCopy`、`pdfFormMerge`、`pdfPageImport` |
| PDF-K-146 | 替换页面时明确保留策略 | `core-page-imports`、`pdfCoreReplacement`、`pdfPageImport` |
| PDF-K-147 | 分割、拼接、提取与合并 | `core-page-imports`、`core-stitch`、`core-structure`、`pageCopies`、`pdfPageImport`、`pdfPageReorder`、`pdfRegionSplit` |
| PDF-K-149 | 维护标签树和辅助阅读关系 | `core-page-imports`、`pdfCoreTaggedCopy`、`tagged-page-order`、`taggedPageOrder`、`taggedPages` |
| PDF-K-151 | 维护批注类型和原生几何 | `core-exchange`、`pdfAnnotationPlacement`、`pdfInkAndFields`、`pdfSpecialAnnotations`、`review` |
| PDF-K-152 | 保持审阅关系与回复层级 | `core-exchange`、`pdfReviewWorkflow`、`review` |
| PDF-K-157 | 处理计算、验证和动作依赖 | `core-policy`、`core-rules`、`pdfFormActionSignature`、`pdfFormCalculations`、`pdfFormValidation` |
| PDF-K-158 | 原子导入导出字段与批注 | `core-exchange`、`core-rules`、`form`、`pdfLegacyForm`、`review` |
| PDF-K-159 | 创建和设计控件 | `core-rules`、`pdfCoreDesign`、`pdfFieldGroup`、`pdfFormActionSignature`、`pdfFormTabOrder` |
| PDF-K-160 | 生成扁平化副本 | `core-exchange`、`core-policy`、`core-rules`、`form`、`pdfCoreFlatten` |
| PDF-K-162 | 把本机识别输入绑定到 AST | `core-ocr`、`core-ocr-details`、`core-visible-ocr`、`editableOcr`、`ocr`、`pdfCoreOcrRange`、`pdfMixedOcr` |
| PDF-K-164 | 反算识别区域与文字坐标 | `core-ocr`、`core-ocr-details`、`core-visible-ocr`、`editableOcr`、`ocr`、`pdfCoreOcrRange`、`pdfMixedOcr` |
| PDF-K-165 | 保留候选置信度和校订记录 | `core-ocr`、`core-ocr-details`、`core-visible-ocr`、`editableOcr`、`ocr`、`pdfCoreOcrRange`、`pdfMixedOcr` |
| PDF-K-167 | 写入可搜索的隐藏层 | `core-ocr`、`pdfMixedOcr` |
| PDF-K-168 | 生成可编辑的可见文字 | `core-ocr`、`core-visible-ocr`、`editableOcr`、`pdfMixedOcr` |
| PDF-K-169 | 控制多页任务和部分失败 | `core-ocr`、`core-ocr-details`、`core-visible-ocr`、`editableOcr`、`ocr`、`pdfCoreOcrRange`、`pdfIsolation`、`pdfMixedOcr` |
| PDF-K-186 | 保留多次签署与历史视图 | `core-signing`、`desktop-files`、`signature-revisions`、`signedRevision` |
| PDF-K-195 | 同步清理隐藏内容和 OCR | `core-policy`、`core-redaction-assets`、`desktop-files`、`redaction`、`redaction-verifiers` |
| PDF-K-198 | 单独定义文档清理策略 | `cleanup`、`core-clean`、`core-policy`、`pdfCoreClean`、`redaction-verifiers` |
| PDF-K-202 | 导出文字与结构化数据 | `core-output-sources`、`core-snapshots`、`core-tables`、`core-text-export`、`ocr`、`pdfCoreTextExport` |
| PDF-K-203 | 转换为可编辑的 DOCX | `core-output-sources`、`core-text-export`、`core-word`、`docx-conversion`、`pdfCoreWord`、`pdfDocxConversion` |
| PDF-K-204 | 转换为可编辑的 XLSX | `core-table-edges`、`core-tables`、`pdfCoreTableEdges`、`pdfXlsxConversion`、`xlsx-conversion` |
| PDF-K-205 | 转换为可编辑的 PPTX | `core-output-sources`、`core-slides`、`pdfCoreSlides`、`pdfPptxConversion`、`pptx-conversion` |
| PDF-K-206 | 控制图像和扫描输出 | `core-images`、`scan` |
| PDF-K-208 | 生成打印版并核对实际文件 | `desktop-files`、`pdfPrintLayout` |
| PDF-K-209 | 分别处理可打印批注和表单 | `core-layers`、`pdfCoreBoxes`、`pdfCorePaper`、`pdfOutputForms`、`pdfPrintLayout` |
| PDF-K-214 | 调度可见页与后台任务 | `core-ocr-details`、`core-queue`、`pdfCoreQueue`、`pdfCoreSlides`、`pdfCoreTextExport`、`pdfDragSelection`、`pdfIsolation`、`pdfMixedOcr`、`pdfNativeScrolling` |
| PDF-K-216 | 控制长历史和恢复成本 | `core-history` |
| PDF-K-217 | 测量保存和输出吞吐 | `core-throughput`、`pdfCorePrint` |
| PDF-K-223 | 建立人工标注与独立对照 | `core-adjudication`、`core-page-tree-copies`、`core-pixel-causes`、`core-quality`、`core-standard`、`core-tables`、`desktop-files`、`pdfCoreStandard` |
| PDF-K-228 | 保留大型文档与重复往返压力组 | `core-endurance`、`core-holdout`、`core-locality`、`core-memory`、`core-public-holdout`、`core-signing`、`signature-revisions` |

### P2

| 编号 | 验收目标 | 通过的分支 |
|---|---|---|
| PDF-K-057 | 兼容线性化及配套引用 | `core-compact-xref`、`core-xref-binding`、`fastWebCopy`、`pdfExternalXref` |
| PDF-K-069 | 统一度量与工程单位 | `core-measurement`、`measurementCalibration` |
| PDF-K-077 | 处理专色与叠印 | `arlington-spectral`、`core-ink-plates`、`overprint`、`process-screen-proof`、`process-screen-state`、`profiles` |
| PDF-K-090 | 诊断不同环境的替代差异 | `core-font-diagnostics`、`font-fallback` |
| PDF-K-097 | 支持竖排和任意方向排版 | `cid-fonts`、`cidFonts`、`core-clearance`、`core-glyphs`、`core-oblique`、`core-vertical`、`pdfComplexText`、`pdfCoreOblique`、`pdfCoreVertical`、`pdfTextRotation` |
| PDF-K-108 | 连接跨页正文与列表 | `core-semantic` |
| PDF-K-116 | 衔接跨页续表 | `core-tables` |
| PDF-K-120 | 量化结构识别质量 | `core-table-edges`、`core-tables`、`pdfCoreTableEdges` |
| PDF-K-137 | 处理对象排列、组合与解除组合 | `core-oblique`、`pdfArrangeObjects`、`vector-objects`、`vectorAppearance`、`vectorObjects` |
| PDF-K-140 | 保留特殊图形和多媒体 | `core-media-roundtrip`、`core-restricted`、`pdfAlternateImages`、`pdfEmbeddedMedia`、`pdfSpecialAnnotations` |
| PDF-K-150 | 保持页眉、水印和纸面编号独立 | `core-decorations`、`core-reading`、`pdfPrintOverlays`、`stationery` |
| PDF-K-163 | 分离去斜、旋转和图像预处理 | `core-images`、`core-ocr`、`core-ocr-details`、`core-vision`、`pdfCoreOcrRange`、`pdfCoreVision`、`pdfMixedOcr`、`scan` |
| PDF-K-170 | 衡量识别文字和定位质量 | `core-ocr`、`core-ocr-details`、`core-vision`、`pdfCoreOcrRange`、`pdfCoreVision`、`pdfMixedOcr` |
| PDF-K-189 | 处理文档时间戳与长期验证资料 | `core-policy`、`core-trust`、`signature-revisions`、`timestamp` |
| PDF-K-207 | 比较两份文件或两个修订 | `core-alignment`、`core-output-sources`、`pdfCoreAlignment` |
| PDF-K-210 | 验证批处理与专用输出 | `conformance-copy`、`desktop-files`、`fastWebCopy`、`overprint`、`pdfBatchPrint`、`pdfCorePrint`、`process-screen-proof` |
| PDF-K-220 | 比较不同运行环境 | `core-environments`、`core-fields`、`core-tables`、`desktop-parity`、`pdfCoreFields`、`pdfCoreTables` |
