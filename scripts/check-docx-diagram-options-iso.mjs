import {mkdirSync} from 'node:fs';
import {resolve} from 'node:path';
import {loadIsoCatalog} from './check-docx-iso-catalog.mjs';
import {runDiagrams} from './check-docx-diagram-options.mjs';
const out=resolve(process.argv[3]);
mkdirSync(out,{recursive:true});
await runDiagrams(await loadIsoCatalog(out,resolve(process.argv[4])));
