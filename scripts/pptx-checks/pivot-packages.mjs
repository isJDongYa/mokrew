import { packageCheck } from './support/package-check.mjs';
import { verifyParts } from './support/verify-parts.mjs';

const { out, run } = packageCheck('chart-pivot', ['pptx-07-tables-and-charts.pptx']);
run();
verifyParts('pivot-parts', [out]);
