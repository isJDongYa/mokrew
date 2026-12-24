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
import {fileURLToPath} from 'node:url';

// Resolve the destination for a confirmation prompt only. Do not open it.
export function localHyperlink(target:unknown):string|undefined {
    if (typeof target!=='string'||!/^file:/iu.test(target.trim())) return;
    try {
        const url=new URL(target.trim());
        if(url.hostname&&url.hostname!=='localhost')return;
        const path=fileURLToPath(url);
        if(!/[\u0000-\u001F\u007F]/u.test(path))return path;
    } catch { /* Unsupported or invalid local path. */ }
    return undefined;
}
