// Set MOKREW_TEST1_DIR and MOKREW_DOCUMENT_TREE. Pass suite names to focus a run.
import { runInstalledSuites } from './document-suites.mjs';

runInstalledSuites('pdf', /(PDF-[A-Z0-9]+-)(\d{3}(?:\/\d{3})*)/gu);
