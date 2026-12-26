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
import { trait } from '@mokrew/trait';
import type { AccountEvents } from './account.js';
import type { DiagnosticPublisher, DiagnosticReader } from './diagnostics.js';
import type { Workspaces, Templates, Skills } from './catalog.js';
import type { Agent } from '@mokrew/growth.agent/agent';
import type { Browser } from '@mokrew/growth.browser/browser';
import type { Documents } from '@mokrew/growth.documents/documents';
import type { Environment } from '@mokrew/growth.environment/environment';
import type { Mcp } from '@mokrew/growth.mcp/mcp';
import type { Models } from '@mokrew/growth.models/models';
import type { Peers } from '@mokrew/growth.peers/peers';
import type { Resources } from '@mokrew/growth.resources/resources';
import type { Sessions } from '@mokrew/growth.sessions/sessions';
import type { Settings } from '@mokrew/growth.settings/settings';
import type { Terminals } from '@mokrew/growth.terminals/terminals';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import type { FileObservationSource } from './file-observation.js';
import type { Extensions } from '@mokrew/growth.extensions/extensions';
import type { Entry, ClientEntry } from '@mokrew/growth.entry';

export const workspace = trait<Pick<Workspaces, 'workspace' | 'selected' | 'snapshot' | 'refresh' | 'restoreIn' | 'matchesRestored' | 'movePathsIn'>>(
  'mokrew.workspace', 'call', 'workspace', 'selected', 'snapshot', 'refresh', 'restoreIn', 'matchesRestored', 'movePathsIn');
export const templates = trait<Pick<Templates, 'templates' | 'template'>>('mokrew.templates', 'call', 'templates', 'template');
export const promptRenderer = trait<Pick<Templates, 'renderPrompt'>>('mokrew.templates', 'call', 'renderPrompt');
export const promptLibrary = trait<Pick<Templates, 'templates' | 'template' | 'variables' | 'saveTemplate' | 'removeTemplate'>>(
  'mokrew.templates', 'call', 'templates', 'template', 'variables', 'saveTemplate', 'removeTemplate');
export const promptEditor = trait<Pick<Templates, 'editorRoot'>>('mokrew.templates.editor', 'call', 'editorRoot');
export const skills = trait<Pick<Skills, 'skills' | 'readSkill' | 'readSkillFile'>>('mokrew.skills', 'call', 'skills', 'readSkill', 'readSkillFile');
export const skillLibrary = trait<Pick<Skills, 'skills' | 'readSkill' | 'readSkillFile' | 'createSkill' | 'editSkill' | 'deleteSkill'>>(
  'mokrew.skills', 'call', 'skills', 'readSkill', 'readSkillFile', 'createSkill', 'editSkill', 'deleteSkill');
export const skillEditor = trait<Pick<Skills, 'editorRoot'>>('mokrew.skills.editor', 'call', 'editorRoot');
export const fileChanges = trait<FileObservationSource>(
  'mokrew.files.changes', 'mixed', 'observe', 'snapshot', 'subscribe');
export const resources = trait<Pick<Resources, 'create' | 'get' | 'bytes' | 'describe' | 'movedIn' | 'stream' | 'snapshot' | 'prepareRead'>>(
  'mokrew.resources', 'mixed', 'create', 'get', 'bytes', 'describe', 'movedIn', 'stream', 'snapshot', 'prepareRead');
export const toolResources = trait<Pick<Resources, 'create' | 'capture'>>('mokrew.resources', 'mixed', 'create', 'capture');
export const modelSnapshot = trait<Pick<Models, 'snapshot'>>('mokrew.model', 'mixed', 'snapshot');
export const modelSelection = trait<Pick<Models, 'validateSelection' | 'prepareRequest'>>('mokrew.model', 'mixed', 'validateSelection', 'prepareRequest');
export const draftModels = trait<Pick<Models, 'setProvider' | 'validateSelection'>>(
  'mokrew.model', 'mixed', 'setProvider', 'validateSelection');
export const modelRequests = trait<Pick<Models, 'prepareRequest' | 'request'>>('mokrew.model', 'mixed', 'prepareRequest', 'request');
export const toolPublisher = trait<Pick<ToolKit, 'publish'>>('mokrew.tools', 'mixed', 'publish');
export const toolkit = trait<Pick<ToolKit, 'available' | 'prepare' | 'compactResult' | 'scope' | 'setOutput' | 'register'
  | 'path' | 'plan' | 'output'>>(
  'mokrew.tools', 'mixed', 'available', 'prepare', 'compactResult', 'scope', 'setOutput', 'register',
  'path', 'plan', 'output');
export const terminalToolkit = trait<Pick<ToolKit, 'register' | 'path' | 'plan' | 'output' | 'capture'>>(
  'mokrew.tools', 'mixed', 'register', 'path', 'plan', 'output', 'capture');
export const dynamicTools = trait<Pick<ToolKit, 'registerSource' | 'requestCatalogue'>>(
  'mokrew.tools.dynamic', 'call', 'registerSource', 'requestCatalogue');
export const agent = trait<Pick<Agent, 'request' | 'title' | 'tool'>>('mokrew.agent', 'stream', 'request', 'title', 'tool');
export const diagnosticPublisher = trait<DiagnosticPublisher>('mokrew.diagnostics.publish', 'call', 'publish', 'clear');
export const diagnosticReader = trait<DiagnosticReader>('mokrew.diagnostics', 'mixed', 'snapshot', 'forRequest', 'subscribe');
export const accountEvents = trait<AccountEvents>('mokrew.account', 'mixed', 'snapshot', 'subscribe', 'recover', 'deviceRequest');
export const session = trait<Pick<Sessions, 'get' | 'submit' | 'snapshot' | 'subscribe' | 'recover' | 'tree'>>(
  'mokrew.sessions', 'mixed', 'get', 'submit', 'snapshot', 'subscribe', 'recover', 'tree');
export const context = trait<Pick<Sessions, 'context'>>('mokrew.session.context', 'call', 'context');
export const sessionModel = trait<Pick<Sessions, 'modelForSession' | 'setModelForSession'>>(
  'mokrew.session.model', 'call', 'modelForSession', 'setModelForSession');
export const sessionSharing = trait<Pick<Sessions, 'referenceShared'>>('mokrew.session.resources', 'call', 'referenceShared');
export const referenceValidation = trait<Pick<Sessions, 'validateReferences'>>('mokrew.reference.validation', 'call', 'validateReferences');
export const documentState = trait<Pick<Documents, 'movePathsIn' | 'recover'>>('mokrew.document.state', 'call', 'movePathsIn', 'recover');
export const documentSelection = trait<Pick<Documents, 'readReferenceSelection'>>('mokrew.document.selection', 'call', 'readReferenceSelection');
export const settings = trait<Pick<Settings, 'apply' | 'protect' | 'snapshot'>>('mokrew.settings', 'call', 'apply', 'protect', 'snapshot');
export const environment = trait<Pick<Environment, 'snapshot' | 'subscribe'>>('mokrew.environment', 'mixed', 'snapshot', 'subscribe');
export const managedPrograms = trait<Pick<Environment, 'resolveProgram' | 'track'>>('mokrew.environment', 'mixed', 'resolveProgram', 'track');
export const managedShells = trait<Pick<Environment, 'shellPath' | 'prepareShell' | 'track'>>(
  'mokrew.environment', 'mixed', 'shellPath', 'prepareShell', 'track');
export const mcpSettings = trait<Pick<Mcp, 'list' | 'configurations' | 'writeConfigurations' | 'validateConnections'>>(
  'mokrew.mcp', 'call', 'list', 'configurations', 'writeConfigurations', 'validateConnections');
export const mcp = trait<Pick<Mcp, 'list' | 'configurations' | 'writeConfigurations' | 'validateConnections' | 'subscribe' | 'inputs' | 'warm'>>(
  'mokrew.mcp', 'call', 'list', 'configurations', 'writeConfigurations', 'validateConnections', 'subscribe', 'inputs', 'warm');
export const browser = trait<Pick<Browser, 'list' | 'observePeer' | 'externalBrowsers' | 'subscribe' | 'recover'>>('mokrew.browser', 'mixed',
  'list', 'observePeer', 'externalBrowsers', 'subscribe', 'recover');
export const terminals = trait<Pick<Terminals, 'snapshot' | 'subscribe'>>('mokrew.terminals', 'mixed', 'snapshot', 'subscribe');
export const peers = trait<Pick<Peers, 'display' | 'accept'>>('mokrew.peers', 'call', 'display', 'accept');
export const growthExports = trait<Pick<Extensions, 'peerExports' | 'readExport'>>('mokrew.growth.exports', 'call', 'peerExports', 'readExport');
export const extensions = trait<Pick<Extensions, 'display' | 'prepare'>>('mokrew.extensions', 'call', 'display', 'prepare');

export const entry = trait<Entry>('mokrew.entry', 'mixed', 'dispatch', 'snapshot', 'cursor', 'subscribe', 'recover', 'asset', 'acceptPeer');
export const client = trait<ClientEntry>('mokrew.entry', 'mixed', 'dispatch', 'cursor', 'subscribe', 'asset');
export const surfaceEntry = trait<ClientEntry>('mokrew.surface.entry', 'mixed', 'dispatch', 'cursor', 'subscribe', 'asset');
export const peerEntry = trait<Pick<Entry, 'acceptPeer'>>('mokrew.entry', 'mixed', 'acceptPeer');
