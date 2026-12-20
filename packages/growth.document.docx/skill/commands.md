# DOCX · command.kind

下列名称需加 `word.` 前缀。先按 [指南](guide.md) 核对目标与权限，再按 [编辑配方](edit.md) 选择参数。控件、嵌入内容、跟踪修订、结构边界和保护可能限制当前操作。缺少参数或受支持的目标时不要猜测内部计划。

- **文字和段落**　editTextSelection moveText setParagraph setParagraphs insertParagraph deleteParagraph mergeParagraph splitParagraph splitAtSelection joinParagraphs moveParagraphs moveChapter pasteParagraphs sortParagraphs replaceText replaceFoundRanges transformText insertSymbol updateSymbol deleteSymbol setHyperlinkTarget
- **字符与样式**　setRunFormat setParagraphFormat createStyle updateStyle deleteStyle setDocumentTheme setPhoneticGuide addDropCap editList
- **分页与分节**　insertHardBreak deleteHardBreak insertPageBreak setParagraphColumnBreak insertSectionBreak deleteSectionBreak deleteSection setSectionLayout setSectionLineNumbers setSectionPageBorders setPageBackground setLastRenderedPageBreaks insertCoverPage
- **表格结构**　insertTable insertTableRow deleteTableRow insertTableColumn deleteTableColumn deleteLastTableBand deleteTable mergeTableCells splitTableCell splitTable reshapeTable reorderTableBand sortTableRows moveTable pasteTable convertTextToTable convertTableToText
- **表格布局**　setTableProperties setTableRowProperties setTableCellProperties setTableBorderEdge setTableOuterBorders patchTableCellBorders autoFitTable resizeTable resizeTableColumn distributeTableRows distributeTableColumns positionTable
- **图像和图形**　insertImage replaceImage setImageProperties moveImageAnchor shiftImageLayer insertShape insertCanvas insertWordArt updateDrawing deleteDrawing groupShapes ungroupShapes transformGroupMembers
- **文本框**　insertTextBox editTextBoxParagraph setTextBoxText setTextBoxDirection linkTextBoxes
- **图表和图解**　insertChart updateChart updateDiagram changeDiagramLevel insertDiagramNode deleteDiagramNode refreshDiagramDrawing insertDiagram editLocalDiagram
- **公式、墨迹和附件**　insertMath updateMath deleteMath editMathSlot writeMathLinear moveMath setMathFont toggleMathNumber insertInk updateInk insertFileAttachment replaceFileAttachment setEmbeddedObjectPreview
- **常规域和书签**　insertBookmark renameBookmark deleteBookmark insertField updateField deleteField refreshFields selectAutoTextFieldEntry answerFieldPrompt fillLegacyFormField setCustomProperty setCoreProperty
- **目录及引文**　insertHeadingContents updateHeadingContents refreshReferencedContents insertCaption insertCaptionReference insertIndex markIndexEntry insertBibliography insertCitation updateBibliographySource setBibliographyStyle
- **页眉页脚和水印**　setHeaderFooter deleteHeaderFooter editPageStory setSectionWatermark
- **脚注与尾注**　insertNote editNoteRange updateNote deleteNote updateNoteSpecialStory convertEndnoteToFootnote convertFootnoteToEndnote
- **修订和比较**　setTrackChanges replaceTextAsRevision resolveRevision resolveRevisions
- **批注和任务记录**　anonymizeReviewers addComment updateComment deleteComment replyComment setCommentResolved createCommentTask updateCommentTask undoCommentTaskEvent
- **控件和保护**　insertContentControl updateContentControl updateContentControlOptions setContentControlBinding insertRepeatingSectionItem deleteRepeatingSectionItem setDocumentProtection setEditableRange
- **插入和数据引用**　insertDocumentContent materializeAltChunk deleteAltChunk refreshDatabaseField refreshLinkedField
- **本地合并**　setMailMergeSource setMailMergeMappings setMailMergeRecipientIncluded setGreetingFallback

比较合并使用服务命令 `word.mergeComparison`，需要授权的当前比较结果。多项操作用 `document.batch`。`document.removeDigitalSignatures` 只有明确授权移除签名时才可使用。不要自行提交派生写入计划。

对 `document_read` 在 `drawings` 返回的 `drawingExtensions`，可把单项原值作为 `word.setImageProperties` 的 `removeDrawingExtension`，同时指定 `drawingId`。仅移除选中对象的标记或内容引用，保留关联部件和其他图元。该操作独立提交。

用 `word.insertCanvas` 在 `afterParagraphId` 后插入绘图画布。传给 `word.insertShape` 的 `canvasId` 取自画布的 `drawingId`。画布内的 `horizontalOffset` 和 `verticalOffset` 从画布左上角起按磅计算。移动整块画布用 `word.setImageProperties`，移动其中的图形用 `word.transformGroupMembers`，后者的位移单位为 EMU。
