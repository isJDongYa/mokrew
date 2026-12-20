import { installed } from '../scripts/document-check.mjs';

const { Tree } = await installed('growth/dist/index.js');
const { Seed } = await installed('seed/dist/index.js');
const { receiptIssuer } = await installed('trait/dist/index.js');

export function fixtureTree({ id, evidence, root, storage, revision, soil, choices }) {
  const issuer = receiptIssuer();
  const seed = new Seed(id, evidence, issuer, storage, revision, root);
  return new Tree({ seed, issuer, root, soil, choices });
}
