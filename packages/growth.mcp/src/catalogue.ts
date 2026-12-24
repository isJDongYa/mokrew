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
import { createHash } from 'node:crypto';
import type { Tool } from '@modelcontextprotocol/client';
import { Ajv, type ErrorObject, type ValidateFunction } from 'ajv';
import { Ajv2020 } from 'ajv/dist/2020.js';
import { array, obj, str, type Obj } from '@mokrew/contracts/json-values';
import type { ToolResult } from '@mokrew/contracts/schema';

const options = { strict: false, allErrors: false, addUsedSchema: false, validateFormats: false };
const modern = new Ajv2020(options);
const legacy = new Ajv(options);

export function validator(schema: Obj): ValidateFunction {
  return (typeof schema.$schema === 'string' && /draft-0[467]/u.test(schema.$schema) ? legacy : modern).compile(schema);
}

export function verify(validate: ValidateFunction, input: Obj): void {
  if (validate(input)) return;
  const first: Pick<ErrorObject, 'instancePath' | 'message'> | undefined = validate.errors?.[0];
  const path = first?.instancePath || '/';
  throw new Error(`MCP 参数 ${path} ${first?.message ?? '与服务定义不匹配'}`);
}

function toolName(serverId: string, rawName: string) {
  const cleaned = rawName.replace(/[^a-zA-Z0-9_-]/gu, '_');
  const plain = `mcp__${serverId}__${cleaned}`;
  if (plain.length <= 64 && cleaned === rawName && !serverId.includes('__') && !cleaned.includes('__')) return plain;
  const suffix = createHash('sha256').update(JSON.stringify([serverId, rawName])).digest('hex').slice(0, 12);
  return plain.slice(0, 51) + '_' + suffix;
}

export interface Definition {
  name: string;
  remote: Tool;
  validate: ValidateFunction;
  description: string;
  parameters: Obj;
  cost: number;
}

export function definitions(serverId: string, label: string, tools: Tool[]) {
  const bindings = new Map<string, Definition>();
  const duplicates = new Set<string>();
  const rejected: { name: string; error: string }[] = [];
  for (const remote of tools) {
    const name = toolName(serverId, remote.name);
    if (duplicates.has(name)) continue;
    if (bindings.has(name)) {
      duplicates.add(name);
      bindings.delete(name);
      rejected.push({ name: remote.name, error: '服务返回重复工具名称' });
      continue;
    }
    try {
      const validate = validator(remote.inputSchema);
      const { $schema: _dialect, ...parameters } = remote.inputSchema;
      const description = (remote.description?.trim() || remote.title || remote.name).slice(0, 4096) + `（MCP · ${label}）`;
      const cost = Math.ceil(Buffer.byteLength(JSON.stringify({ name, description, parameters })) / 3) + 8;
      bindings.set(name, { name, remote, validate, description, parameters, cost });
    } catch {
      rejected.push({ name: remote.name, error: '工具参数 Schema 无法验证' });
    }
  }
  return { tools: [...bindings.values()].sort((a, b) => a.name.localeCompare(b.name)), rejected };
}

const suffixes: Record<string, string> = { 'image/png': '.png', 'image/jpeg': '.jpg', 'image/gif': '.gif', 'image/webp': '.webp',
  'audio/wav': '.wav', 'audio/mpeg': '.mp3', 'application/pdf': '.pdf' };
export function outputContent(result: Obj, attach: (name: string, bytes: Buffer, mime: string) => string): ToolResult {
  const references: string[] = [];
  const text: string[] = [];
  const messages = array(result.messages).map(message => {
    const item = obj(message);
    return { role: item.role, content: obj(item.content) };
  });
  function append(value: unknown) {
    const item = obj(value);
    const content = item.type === 'resource' ? obj(item.resource) : item;
    if (typeof content.text === 'string') text.push(content.text);
    const data = str(content.data ?? content.blob);
    if (data) {
      const mime = str(content.mimeType) ?? 'application/octet-stream';
      const suggestion = str(content.name) ?? 'MCP 结果' + (suffixes[mime] ?? '');
      references.push(attach(suggestion, Buffer.from(data, 'base64'), mime));
    } else if (content.uri && !content.text) text.push(String(content.uri));
  }
  for (const value of array(result.content ?? result.contents)) append(value);
  for (const message of messages) append(message.content);
  if (result.structuredContent !== undefined) text.push(JSON.stringify(result.structuredContent));
  return { ok: result.isError !== true, text: text.join('\n') || (!references.length ? JSON.stringify(result) : ''),
    resources: references, value: result.structuredContent ?? (messages.length
      ? { description: result.description, messages: messages.map(message => ({ role: message.role, text: str(message.content.text) })) }
      : undefined) };
}
