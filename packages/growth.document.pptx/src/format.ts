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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import { PptxDrawingClipboard } from './engine/pptxRuntime/drawingClipboard.js';
import { PptxSlideClipboard } from './engine/pptxRuntime/slideClipboard.js';
import { localSlideRules, slidePolicy, slideTargets, type SlideRules } from './engine/pptxRuntime/compatibility/profiles.js';
import { NativeFormat, resourceUrl } from '@mokrew/document/native';
import type { DocumentDevice, NativeSession } from '@mokrew/document/native';
import { imageRecognition } from '@mokrew/document/canvas/image-recognition';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import { pptxDirectoryErrorCode, officePasswordRequiredCode } from '@mokrew/contracts/document-engine';
import { inspectOfficeCompoundContainer } from '@mokrew/document/opc/ooxml/encryption';
import { hasOoxmlZipSignature } from '@mokrew/document/opc/opc/package';

type PresentationSession = ReturnType<typeof import('./engine/pptxRuntime/session.js').createPptxDocumentSession>;
type PresentationReview = NativeSession & Pick<PresentationSession, 'compatibility' | 'checkSave'>;

function hasPresentationReview(native: NativeSession): native is PresentationReview {
  return 'checkSave' in native && typeof native.checkSave === 'function'
    && 'compatibility' in native && typeof native.compatibility === 'function';
}

function presentationReview(native: NativeSession) {
  if (!hasPresentationReview(native)) throw new Error('PPTX compatibility review is unavailable');
  return native;
}

export function create(files?: Pick<FileEnvironment, 'existsSync'>, processes?: Pick<ProcessEnvironment, 'spawn'>, device?: DocumentDevice, local?: SlideRules) {
  const rules = localSlideRules(local);
  const slideClipboard = new PptxSlideClipboard();
  const drawingClipboard = new PptxDrawingClipboard();
  const ocr = files && processes ? imageRecognition(processes.spawn, files.existsSync) : undefined;
  return new NativeFormat<PresentationSession>('pptx', {
    ...optionalField('device', device),
    compatibility:{
      version:'pptx-compatibility/1',
      targets:slideTargets,
      checkSave:(native,operation)=>presentationReview(native).checkSave(operation),
      async review(native,request) {
        const session=presentationReview(native);
        if (!device) return session.compatibility(request,true);
        if (!await device.available()) return session.compatibility(request,false);
        return device.run(async()=>session.compatibility(request,true),request.signal);
      },
    },
    policy: target => slidePolicy(target,rules),
    originalIfUnchanged: true,
    async open({ name, bytes, password }, signal) {
      signal?.throwIfAborted();
      const compound = inspectOfficeCompoundContainer(bytes);
      if (compound?.kind === 'legacy-presentation') throw new Error('此文件使用旧版 PowerPoint 二进制格式（.ppt），请在 PowerPoint 中另存为 PPTX。');
      if (!compound && !hasOoxmlZipSignature(bytes)) throw new Error('未找到 OOXML ZIP 文件签名，无法打开演示文稿。');
      if (compound && compound.kind !== 'encrypted') throw new Error('OLE 复合文件缺少可识别的 PowerPoint 文稿或 Office 加密记录。');
      if (/\.ppt$/iu.test(name)) throw new Error('扩展名 .ppt 与 Office Open XML 封装不符，请核对原文件的 PowerPoint 格式。');
      const engine = await import('./engine/pptxRuntime/session.js');
      signal?.throwIfAborted();
      if (compound?.kind !== 'encrypted') {
        try {
          return await engine.openPptxDocumentSession(name, bytes, omitUndefined({ signal, slideClipboard, drawingClipboard, rules, archiveMode: 'incremental' as const }));
        } catch (error) {
          const cause = error instanceof Error ? error.cause : undefined;
          if (error instanceof Error && /\.pptx$/iu.test(name) && cause instanceof Error && 'code' in cause && cause.code === 'ooxml-zip-central-directory'
            && 'offset' in cause && cause.offset === bytes.length) throw Object.assign(error, { code:pptxDirectoryErrorCode });
          throw error;
        }
      }
      if (compound.method === 'unknown') throw new Error('不支持此 Office 加密版本 ' + compound.version);
      const prompt = () => Object.assign(new Error('此演示文稿需要打开密码。'), { code: officePasswordRequiredCode });
      if (!password) throw prompt();
      try { return await engine.createPptxDocumentSessionWithPassword(name, bytes, omitUndefined({ signal, password, slideClipboard, drawingClipboard, rules, archiveMode: 'incremental' as const })) }
      catch (error) {
        if (error instanceof Error && 'code' in error && error.code === 'INVALID_OFFICE_PASSWORD') throw prompt();
        throw error;
      }
    },
    projection({ native }, request, signal) {
      if (request.view === 'pptx-agent-ast' || request.view === 'pptx-agent-resource' || request.view === 'selection-reference') return native?.preview?.(omitUndefined({ ...request, signal }));
      if (request.view === 'presentation-print-page' || request.view === 'pptx-agent-page') return native?.preview?.(omitUndefined({ ...request, signal, deferred: true }));
      if (request.view === 'presentation-delivery-plan' || request.view === 'presentation-export-copy') return native?.preview?.(omitUndefined({ ...request, signal }));
      if (request.view === 'presentation-compression' || request.view === 'presentation-assembly' && typeof request.publish === 'function') {
        return native?.preview?.(omitUndefined({ ...request, signal }));
      }
      if (request.view === 'presentation-save-copy' && typeof request.publish === 'function')
        return native?.preview?.(omitUndefined({ ...request, signal }));
      if (request.view === 'presentation-export-pictures') return native?.preview?.(request);
      if (request.view === 'presentation-attachment') return native?.preview?.(request);
      if (request.view === 'presentation-shape-merge') return native?.preview?.(request);
      if (request.view === 'presentation-package') return native?.inspectPackage(request, signal);
      if (request.view === 'presentation-schema-validation') return native?.validateSchema(request, signal);
      if (request.view === 'presentation-timing-structure') return native?.preview?.(request);
      if (request.view === 'presentation-import-source' || request.view === 'presentation-theme-preview') return native?.preview?.(request);
      if (request.view === 'presentation-playback' || request.view === 'presentation-text-fit' || request.view === 'presentation-frame-resize' || request.view === 'presentation-frame-text') return native?.preview?.(omitUndefined({ ...request, signal }));
      if (request.view === 'presentation-revision' || request.view === 'search') return native?.preview?.(request);
      if (request.view === 'screenshot-ocr') {
        if (!ocr) throw new Error('Local image recognition is unavailable');
        const base64 = request.pngBase64;
        if (typeof base64 !== 'string' || base64.length > 16_000_000) throw new RangeError('PPTX OCR image exceeds the local limit');
        const png = Buffer.from(base64, 'base64');
        if (!png.subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]))) throw new TypeError('PPTX OCR requires a PNG image');
        return ocr.recognize(png, request.languages ?? [], [0, 0, 1, 1], signal).then(lines => ({ lines }));
      }
      if (typeof request.view === 'string' && ['shape-clipboard','slide-clipboard','svg-paint','presentation-dependencies','presentation-dependency-bundle','presentation-handoff'].includes(request.view)) return native?.preview?.(request);
      return native?.preview?.({ resourceUrlBuilder: resourceUrl, authorFrames: true, target:request.target });
    },
  });
}
