import { Tree } from '../dist/tree/node_modules/@mokrew/growth/dist/index.js';
import { Seed } from '../dist/tree/node_modules/@mokrew/seed/dist/index.js';
import { receiptIssuer } from '../dist/tree/node_modules/@mokrew/trait/dist/index.js';

export function fixtureTree({ id, evidence, root, storage, revision, soil, choices }) {
  const issuer = receiptIssuer();
  const seed = new Seed(id, evidence, issuer, storage, revision, root);
  return new Tree({ seed, issuer, root, soil, choices });
}
