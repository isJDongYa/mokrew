import test from 'node:test';
import {execFileSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {out} from './pdf-core-runtime.mjs';
test('PDF-K-227 macOS PDFKit reader opens actual desktop text and widget files, copies, changes fields and prints to PDF',()=>{
  execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',
    [fileURLToPath(new URL('./check-pdf-core-external.py',import.meta.url)),out],{timeout:60000,stdio:'inherit'});
});
