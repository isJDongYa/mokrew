import {mkdirSync} from 'node:fs';
import {resolve} from 'node:path';
import {loadIsoCatalog} from './check-docx-iso-catalog.mjs';
import {checkDrawingOptions} from './check-docx-drawing-options.mjs';
const out=resolve(process.argv[3]);
mkdirSync(out,{recursive:true});
await checkDrawingOptions(await loadIsoCatalog(out,resolve(process.argv[4])));
