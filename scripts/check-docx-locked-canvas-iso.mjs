import {resolve} from 'node:path';
import {mkdirSync} from 'node:fs';
import {checkLockedCanvas} from './check-docx-locked-canvas.mjs';
import {loadIsoCatalog} from './check-docx-iso-catalog.mjs';
const out=resolve(process.argv[3]);mkdirSync(out,{recursive:true});
await checkLockedCanvas(await loadIsoCatalog(out,resolve(process.argv[4])));
