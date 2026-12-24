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
import type { Component, Declaration, Isolation, Need, Trait } from './index.js';

export const object = (value: unknown): value is Record<string, unknown> =>
  !!value && typeof value === 'object' && !Array.isArray(value);
export const list = (value: unknown): value is readonly unknown[] => Array.isArray(value);
const strings = (value: unknown): value is string[] => list(value) && value.every(item => typeof item === 'string');
const optionalText = (value: unknown) => value === undefined || typeof value === 'string';
const optionalFlag = (value: unknown) => value === undefined || typeof value === 'boolean';
const isolation = (value: unknown): value is Isolation => value === 'local' || value === 'process' || value === 'peer';

export function isTrait(value: unknown): value is Trait {
  return object(value) && typeof value.id === 'string' && typeof value.version === 'number'
    && (value.interaction === 'call' || value.interaction === 'stream' || value.interaction === 'mixed')
    && strings(value.operations) && optionalText(value.schema) && optionalText(value.key)
    && (value.contract === undefined || object(value.contract));
}

export function isNeed(value: unknown): value is Need {
  return object(value) && isTrait(value.trait) && optionalFlag(value.optional) && optionalFlag(value.delegate)
    && optionalText(value.provider) && (value.isolation === undefined || isolation(value.isolation));
}

export function isComponent(value: unknown): value is Component {
  return object(value) && typeof value.definition === 'string' && optionalText(value.parent)
    && typeof value.id === 'string' && typeof value.instance === 'string' && (value.kind === 'sand' || value.kind === 'growth')
    && isolation(value.isolation) && typeof value.evidence === 'string' && typeof value.boot === 'string';
}

function permissions(value: unknown): value is Declaration['permissions'] {
  return value === undefined || object(value)
    && [value.read, value.write, value.network].every(item => item === undefined || strings(item))
    && (value.commands === undefined || list(value.commands)
      && value.commands.every(item => object(item) && typeof item.file === 'string' && strings(item.args)));
}

/** Check wire types before applying composition and policy rules to untrusted declarations. */
export function isDeclaration(value: unknown): value is Declaration {
  if (!object(value)) return false;
  const { provides, needs, environment, browser, access, activation, imports, children } = value;
  return typeof value.id === 'string' && typeof value.version === 'string' && typeof value.entry === 'string'
    && list(provides) && provides.every(isTrait) && list(needs) && needs.every(isNeed)
    && list(environment) && environment.every(isNeed) && strings(value.dependencies) && strings(value.optionalDependencies)
    && [value.name, value.publisher, value.evidence].every(optionalText)
    && [value.resources, value.executables, value.views, value.actions, value.tools].every(item => item === undefined || strings(item))
    && permissions(value.permissions) && (value.isolation === undefined || isolation(value.isolation))
    && (activation === undefined || strings(activation) && activation.every(mode => mode === 'startup' || mode === 'dynamic'))
    && (access === undefined || strings(access) && access.every(role => ['storage', 'inspect', 'extensions', 'peers'].includes(role)))
    && (imports === undefined || list(imports) && imports.every(rule =>
      object(rule) && typeof rule.namespace === 'string' && isolation(rule.isolation)))
    && (browser === undefined || object(browser) && (browser.clientOnly === undefined || browser.clientOnly === true)
      && strings(browser.entries) && strings(browser.assets))
    && (children === undefined || list(children) && children.every(child => object(child)
      && (child.when === undefined || child.when === 'browser') && typeof child.name === 'string'
      && (child.expose === undefined || list(child.expose) && child.expose.every(isTrait))
      && isDeclaration(child.declaration)));
}
