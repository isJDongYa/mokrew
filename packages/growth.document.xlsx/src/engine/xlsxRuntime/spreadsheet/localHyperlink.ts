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
