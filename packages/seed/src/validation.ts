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
import { isComponent, isNeed, isTrait } from '@mokrew/trait';
import type { Authority, BondRecord, SeedState } from './index.js';

const object = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value);
const list = (value: unknown): value is readonly unknown[] => Array.isArray(value);
const strings = (value: unknown) => list(value) && value.every(item => typeof item === 'string');
const text = (value: unknown) => typeof value === 'string';
const number = (value: unknown) => typeof value === 'number' && Number.isFinite(value);
const isolation = (value: unknown) => value === 'local' || value === 'process' || value === 'peer';

function authority(value: unknown): value is Authority {
  return object(value) && text(value.issuer) && text(value.consumer) && text(value.provider)
    && strings(value.operations) && isolation(value.isolation) && number(value.generation)
    && (value.expires === null || number(value.expires)) && (value.expiresAt === undefined || number(value.expiresAt))
    && typeof value.delegate === 'boolean' && (value.upstream === undefined || text(value.upstream));
}

export function isBondRecord(value: unknown): value is BondRecord {
  if (!object(value)) return false;
  const { requirement, expression, receipt, selection, endpoint, peer } = value;
  return [value.id, value.transaction, value.tree, value.boot, value.consumer, value.provider, value.trait].every(text)
    && (value.scope === 'environment' || value.scope === 'intra-tree' || value.scope === 'peer')
    && object(requirement) && isComponent(requirement.consumer) && isNeed(requirement.need)
    && object(expression) && isComponent(expression.provider) && isTrait(expression.trait)
    && object(receipt) && [receipt.id, receipt.verifier, receipt.requires, receipt.expresses, receipt.proof].every(text)
    && strings(receipt.evidence) && strings(receipt.operations)
    && object(selection) && text(selection.id) && strings(selection.candidates) && text(selection.provider) && text(selection.receipt)
    && text(selection.reason) && ['configured', 'sole-candidate', 'peer-agreement', 'replacement', 'restored'].includes(selection.reason)
    && object(endpoint) && text(endpoint.id) && isolation(endpoint.transport) && strings(endpoint.operations)
    && authority(value.authority) && [value.generation, value.epoch, value.revocation].every(number)
    && (peer === undefined || object(peer) && text(peer.id) && text(peer.transcript) && text(peer.remote))
    && (value.selectedFor === undefined || text(value.selectedFor))
    && text(value.state) && ['prepared', 'committed', 'active', 'revoked', 'aborted', 'expired'].includes(value.state)
    && typeof value.revoked === 'boolean';
}

export function isSeedState(value: unknown): value is SeedState {
  return object(value) && [value.tree, value.installation, value.revision, value.boot, value.evidence].every(text)
    && (value.instance === undefined || text(value.instance)) && (value.runGeneration === undefined || number(value.runGeneration))
    && number(value.epoch) && number(value.generation) && (value.root === undefined || isComponent(value.root))
    && list(value.records) && value.records.every(isBondRecord);
}
