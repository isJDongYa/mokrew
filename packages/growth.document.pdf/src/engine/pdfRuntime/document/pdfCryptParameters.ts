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
import { isPdfDict, isPdfName, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';

// Missing DecodeParms and an omitted /Name both select Identity. A malformed
// explicit choice must never silently turn encrypted content into plain bytes.
export function pdfCryptParameterName(parameters: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined, resolve: (v: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue)=>import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined = v=>v): string {
    if (parameters==null) return 'Identity';
    const source=resolve(parameters);
    if (!isPdfDict(source)) throw new Error('Invalid PDF Crypt filter parameters');
    const field=(key:string)=>{
        const raw=source.entries[key];
        const value=raw==null ? undefined : resolve(raw);
        if (isPdfRef(raw) && value==null || value!=null && !isPdfName(value))
            throw new Error('Invalid PDF Crypt filter /'+key);
        return value?.value;
    };
    const type=field('Type');
    if (type!==undefined && type!=='CryptFilterDecodeParms') throw new Error('Invalid PDF Crypt filter /Type');
    return field('Name') ?? 'Identity';
}
