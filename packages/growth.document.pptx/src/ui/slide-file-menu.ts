/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { readView } from '@mokrew/document/ui/document-results';
import { omitUndefined, object, records } from '@mokrew/contracts/field-values';
import { openOfficePackageProtection } from '@mokrew/document/ui/document-protection';
import { openOfficeFileVersions } from '@mokrew/document/ui/office-file-versions';
import { openOfficeCustomProperties } from '@mokrew/document/ui/office-property-dialog';
import { openOfficeSchemaValidation } from '@mokrew/document/ui/word-schema-dialog';
import { downloadFile } from '@mokrew/workbench/ui/download';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openPresentationAssembly } from './pptx-assembly.js';
import { openPresentationCompression } from './pptx-compress-presentation.js';
import { openSlideDeliveryCopy } from './pptx-delivery-copy.js';
import { openPptxDependencyBundle, packagePresentation } from './pptx-dependency-bundle.js';
import { pptxFileActions, recentPresentations } from './pptx-file-actions.js';
import { openPresentationPackageInspection, presentationPropertyCommand } from './presentation-package-inspection.js';
import type { SlideEditorCursor, SlideEditorDocument, SlideEditorHost } from './slide-editor-host.js';
import type { createSlideOutput } from './slide-output.js';
import { openSlideQualityReview } from './slide-quality-review.js';

type FileAction = (source: SlideEditorDocument, signal: AbortSignal) => unknown;

export function createSlideFileMenu(session: SlideEditorHost, cursor: SlideEditorCursor,
  output: ReturnType<typeof createSlideOutput>, reveal: (page: number, revision: number, id?: string) => void) {
  const { app, tab, lifetime, commands, view } = session;
  const scope = omitUndefined({ ...session.scope });
  const local = (caption: Caption) => officeLabel(app, caption);
  const opened = (path: string) => app.openPath(path, tab.workspaceId, undefined, tab);

  // Opening or rewriting a file must also settle any save already reserved.
  // Inspection works on the current in-memory document, including unsaved edits.
  function run(action: FileAction, settleSave = false) {
    return () => app.act(async () => {
      const id = session.document?.id;
      if (!id) return;
      if (settleSave) await cursor.flush();
      else {
        await cursor.commitInput();
        await session.pending;
      }
      const { document, signal } = session;
      if (lifetime.aborted || !signal || signal.aborted || document?.id !== id) return;
      await action(document, signal);
    });
  }

  const protectCopy = run((source, signal) => openOfficePackageProtection(app, scope, source, signal, opened, 'pptx'));
  const publishPdf = () => output.publish('pdf');
  const openPdf = () => app.act(publishPdf);
  const assemble = (operation: 'split' | 'merge') => run((source, signal) =>
    openPresentationAssembly(app, tab, scope.id, source.path, operation, signal), true);

  const compress = run((source, signal) => openPresentationCompression(app, scope, signal, downloadFile,
    source.mode !== 'edit' ? undefined : async (edits, revision) => {
      const state = readView(await app.api('document.status', scope, signal));
      signal.throwIfAborted();
      if (state.mode !== 'edit' || session.document?.revision !== revision || state.revision !== revision) {
        throw new Error(local(['文稿已变化，请重新试算。', 'Document changed. Recalculate before saving.']));
      }
      await cursor.edit({ kind: 'document.batch', commands: edits });
      await commands.save();
    }), true);

  const review = run(source => openSlideQualityReview(app, lifetime, source.name,
    async selector => (await cursor.read({ view: 'pptx-agent-ast', selector }, lifetime)).content,
    (page, shapeId) => {
      if (session.document?.revision !== source.revision) {
        app.alert(local(['文稿已变化，请重新检查', 'The presentation changed. Run the check again.']));
        return;
      }
      reveal(page, source.revision, shapeId);
    }, downloadFile));

  const properties = run((source, signal) => {
    const values = records(object(object(cursor.presentation.package).properties).custom);
    openOfficeCustomProperties(app, source.name, values, signal, cursor.edit,
      (draft, selected) => presentationPropertyCommand(values, draft, selected));
  });

  function menu(source: SlideEditorDocument) {
    const { items: documents, copy } = pptxFileActions(app, tab, source, async () => {
      await cursor.flush();
      return session.document?.id === source.id ? session.document : undefined;
    }, view.show, view.toggle);
    const pdf: MenuAction = { label: local(['输出为 PDF', 'Export to PDF']), icon: 'file-down', run: openPdf };
    const images: MenuAction = { label: local(['批量输出图片', 'Export images in batches']), icon: 'images',
      run: () => app.act(() => output.publish('png')) };
    const tools: MenuAction[] = [
      pdf,
      { label: local(['输出为视频', 'Export video']), icon: 'video', run: () => output.video(commands.fileMenu) },
      { label: local(['其他输出格式', 'Other output formats']), icon: 'file-down', run: openPdf },
      images,
      { label: local(['转图片演示文稿', 'Picture presentation']), icon: 'presentation', run: () => app.act(() => output.publish('pictures')) },
      { label: local(['导出幻灯片图片', 'Export slide images']), icon: 'image-down', run: () => app.act(output.images) },
      { label: local(['导出当前幻灯片图像', 'Export current slide image']), icon: 'image-down', run: () => app.act(output.page) },
      { label: local(['导出备注和页面摘要', 'Export notes and outline']), icon: 'file-text', run: output.notes },
      { label: local(['对象清单', 'Object list']), icon: 'layers', run: () => commands.officeRibbon.runCommand('tools', 'Object list') },
      { label: local(['属性窗格', 'Properties pane']), icon: 'panel-right', run: () => commands.officeRibbon.runCommand('tools', 'Properties pane') },
      { label: local(['文件版本', 'File versions']), icon: 'history',
        run: run((source, signal) => openOfficeFileVersions(app, scope, source, signal, opened, 'pptx')) },
      { label: local(['保护演示文稿副本', 'Protect a presentation copy']), icon: 'lock', run: protectCopy },
      { label: local(['文档拆分', 'Split presentation']), icon: 'split', run: assemble('split') },
      { label: local(['合并演示文稿', 'Merge presentations']), icon: 'combine', run: assemble('merge') },
      { label: local(['压缩演示文稿', 'Compress presentation']), icon: 'shrink', run: compress },
      { label: local(['清理交付副本', 'Prepare a clean copy']), icon: 'file-check',
        run: run((_, signal) => openSlideDeliveryCopy(app, scope, signal, downloadFile)) },
      { label: local(['文件打包', 'Package presentation']), icon: 'package', run() {},
        children: [false, true].map(archive => ({
          label: local(archive ? ['将演示文档打包成压缩文件', 'Package as ZIP'] : ['打包成文件夹', 'Package as folder']),
          run: run((source, signal) => packagePresentation(app, scope, source, archive, signal)),
        })) },
      { label: local(['打包演示文稿依赖', 'Package presentation dependencies']), icon: 'package',
        run: run((_, signal) => openPptxDependencyBundle(app, scope, signal, downloadFile)) },
      { label: local(['检查演示文稿内容', 'Check presentation contents']), icon: 'clipboard-check', run: review },
      { label: local(['检查演示文稿封装', 'Inspect presentation package']), icon: 'clipboard-check',
        run: run(source => openPresentationPackageInspection(app, scope, source.name, lifetime,
          source.mode === 'edit' ? () => cursor.edit({ kind: 'document.removeDigitalSignatures' }) : undefined)) },
      { label: local(['自定义属性', 'Custom properties']), icon: 'list-plus', disabled: source.mode !== 'edit', run: properties },
      { label: local(['验证 XML 模式', 'Validate XML schema']), icon: 'file-check',
        run: run((source, signal) => openOfficeSchemaValidation(app, scope, source.name, signal, 'pptx')) },
    ];
    return { documents, tools, tab: [copy, pdf, images] };
  }

  return {
    menu, protectCopy, publishPdf,
    recent: () => recentPresentations(app, tab, cursor.flush),
  };
}
