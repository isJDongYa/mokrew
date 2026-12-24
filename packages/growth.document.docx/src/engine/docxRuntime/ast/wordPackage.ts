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
import type { OoxmlPackageModel } from '@mokrew/document/opc/ooxml/index';
import type { WordDocument, WordDiagnostic } from './wordModel.js';
import type { docxStandardProfile } from './packageView.js';
import type { MissingDocxTarget } from './nativeReferences.js';

type CoreIssue = {part:string;code:string;name:string};
type Span = {start:number;end:number};
type ReferenceKind = 'subDocument' | 'frame' | 'hyperlink';
type Reference = {
  id?: string; part: string; sourceSpan?: Span; relationshipPart: string; target?: string; targetMode?: 'External';
};
type Diagnostic = Reference & { kind: ReferenceKind; reason: 'missing-relationship' | 'invalid-relationship' | 'invalid-external-uri' };
type Frame = {
  kind: 'frame'; name?: string; title?: string; size?: string; marginWidth?: string; marginHeight?: string;
  scrollbar?: string; noResize?: boolean; linkedToFile?: boolean; reference?: Reference; description?: Reference;
};
type FrameSet = {
  kind: 'frameset'; title?: string; size?: string; layout: string;
  splitter?: { width?: string; color?: string; noBorder?: boolean; flatBorders?: boolean };
  children: Array<Frame | FrameSet>;
};
export type WordAuxiliary = {
  subdocuments: Reference[]; frameset: (FrameSet & {
    part: string;
  }) | undefined; characteristics: {
    part: string; key: string; value: string; relation: string; vocabulary: string | undefined;
  }[]; attachments: {
    kind: 'package' | 'control' | 'oleObject' | 'audio' | 'video' | 'printerSettings'; sourcePart: string;
    relationshipPart: string; id: string; target: string; targetMode: 'Internal' | 'External';
    targetPart: string | undefined; contentType: string | undefined; contentTypeSource: string | undefined;
    diagnostic: string | undefined;
  }[]; diagnostics: Diagnostic[];
};

export type DocumentContainer = OoxmlPackageModel & {
   documentPart:string; contentType:string; identity:'document'|'template'|'macroTemplate'|'macroDocument';
   coreDiagnostics?:CoreIssue[];auxiliary:WordAuxiliary;
   signatureInspection:ReturnType<typeof import('@mokrew/document/opc/ooxml/digitalSignatures').inspectOoxmlDigitalSignatures>;
   parts:{path:string;contentType?:string;retainedDigest?:string}[];
   missingTargets:readonly MissingDocxTarget[];
   invalidExternalUris:{part:string;id:string;target:string}[];
};
type Standard=ReturnType<typeof docxStandardProfile>;
type PackagePreview=Pick<DocumentContainer,'documentPart'|'identity'|'contentType'|'missingTargets'|'invalidExternalUris'|
  'properties'|'auxiliary'|'coreDiagnostics'> &
  Pick<DocumentContainer['specialParts'],'thumbnails'|'macros'|'embeddedObjects'> & {
    partCount:number;expectedExtension:string;extensionMismatch:boolean;
    signatureOrigins:string[];signatures:DocumentContainer['signatureInspection']['signatures'];
    schemaFamily:WordDocument['documentFamily'];standard:Standard;partDiagnostics?:WordDiagnostic[];
    contentTypeDiagnostics:({
      readonly code: 'duplicate-default'; readonly extension: string; readonly contentType: string;
    } | {
      code: string; part: string;
    })[];
};
export type DocumentContent={
  word:WordDocument;standard:Standard;wordPackage:PackagePreview;
  wordEditHints?:{restorableBodyOutlines:string[]};
  resources:Record<string,{id:string;path:string;mimeType:string;url:string}>;
};
