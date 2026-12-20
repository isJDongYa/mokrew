// Set MOKREW_TEST1_DIR and MOKREW_DOCUMENT_TREE. Pass suite names to focus a run.
import { runInstalledSuites } from './document-suites.mjs';

runInstalledSuites('pptx', /(PPTX-[A-Z0-9]+-|P)(\d{3}(?:\/\d{3})*)\b/gu);
