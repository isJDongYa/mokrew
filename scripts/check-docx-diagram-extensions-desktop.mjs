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
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {diagramHierarchyFixtures as book,exerciseDiagramHierarchy} from './check-docx-diagram-hierarchy-desktop.mjs';
import {annotatedDiagram,branch,promotion,restoration,inspectArchive} from './docx-diagram-extensions.mjs';

export {book};
export async function branches(c){
  const [name]=book;
  const source=assertTestCopy(c.project,name);
  const file=join(c.project,name);
  const input=annotatedDiagram(readFileSync(file));
  writeFileSync(file,input);writeFileSync(join(c.savedChecklistSamples,'diagram-extensions-input.docx'),input);
  const {initial,promoted,demoted}=await exerciseDiagramHierarchy(c);
  const before=branch(initial),raised=branch(promoted),restored=branch(demoted);
  promotion(before,raised);
  restoration(before,restored);
  const first=readFileSync(join(c.savedChecklistSamples,'promoted-'+name));
  const last=readFileSync(join(c.savedChecklistSamples,'demoted-'+name));
  assert.deepEqual(last,readFileSync(file));
  const edits=[inspectArchive(first,input),inspectArchive(last,first)];
  const report={source:source.hash,current:source.check(),before,raised,restored,edits};
  writeFileSync(join(c.savedChecklistSamples,'diagram-extensions.json'),JSON.stringify(report,null,2)+'\n');
  c.passed('OX-047','OX-048','OX-089','OX-099','OX-100');
}
