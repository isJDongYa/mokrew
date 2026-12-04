import type { Input, PermissionMode, Receipt, Resource, Session, ThinkingCapability, Turn } from '@mokrew/contracts/schema';
import type { ConversationReference } from '@mokrew/contracts/references';
import { parseReferences, referenceKey, referenceLabel } from '@mokrew/contracts/references';
import { openSkillReferencePicker, referenceTransfer } from './reference-picker.js';
import { providerModels, sessionPermissionMode } from '@mokrew/contracts/schema';
import type { Label } from '@mokrew/workbench/workbench-ui';
import type { SessionHome } from '@mokrew/workbench/workbench';
import { button, cursor, element, icon, resourceIcon, updateIconButton } from './dom.js';
import type { Anchor, MenuAction } from './dom.js';
import type { Workbench } from './web.js';
import { openPathPicker } from './path-picker.js';

type SendMode = 'send' | 'replace' | 'steer';
interface Submission {
  requestId: string;
  mode: SendMode;
  workspace?: string;
  template?: string;
  language?: string;
  turnId?: string;
  permissionMode?: PermissionMode;
}

export interface DraftInput {
  text: string;
  references: ConversationReference[];
  replace?: { turnId: string; requestId: string };
  submission?: Submission;
  template?: string;
  permissionMode?: PermissionMode;
}

export interface ComposerDraft {
  value: DraftInput;
  pending?: 'sending' | 'stopping';
  savingPermission?: boolean;
  uploading?: number;
  error?: string;
  longform?: boolean;
  caret?: { start: number; end: number; scroll: number };
  update?: () => void;
}

const actions = {
  send: ['send', 'arrow-up'], queue: ['queueMessage', 'list-plus'],
  replace: ['sendReplacement', 'rotate-ccw'], stop: ['stop', 'square'], retry: ['retrySend', 'rotate-cw'],
  sending: ['sending', 'loader-circle'], stopping: ['stopping', 'loader-circle'],
} satisfies Record<string, [Label, string]>;
const permissions = [
  ['read-only', 'permissionReadOnly'],
  ['approval', 'permissionApproval'],
  ['full', 'permissionFull'],
] as const satisfies readonly [PermissionMode, Label][];

export function createComposer(app: Workbench, id: string | undefined, accepted: () => void, expanded: (active: boolean) => void, home?: SessionHome) {
  const key = id ?? app.homeDraftKey(home);
  const draft = app.draft(key);
  const editor = element('div', 'composer');
  const edge = element('span', 'composer-edge');
  edge.setAttribute('aria-hidden', 'true');
  const writing = element('div', 'composer-writing');
  const editorText = element('textarea');
  editorText.setAttribute('aria-label', app.tr('messageInput'));
  editorText.placeholder = app.tr('messagePlaceholder');
  const editIndicator = element('div', 'edit-indicator');
  editIndicator.append(icon('pencil-line'), element('span', '', app.tr('replaceLast')),
    button(app.tr('cancel'), () => revise(draft.value.text, draft.value.references), 'x'));
  const chips = element('div', 'attachments');
  chips.setAttribute('role', 'group');
  chips.setAttribute('aria-label', app.tr('attach'));
  writing.append(editIndicator, chips, editorText);

  const feedback = element('div', 'composer-error');
  const feedbackText = element('span');
  feedback.setAttribute('role', 'alert');
  feedback.append(icon('circle-alert'), feedbackText);
  const bar = element('div', 'composer-actions');
  const options = element('div', 'composer-options');
  const commands = element('div', 'composer-commands');
  const add = element('input');
  add.type = 'file'; add.multiple = true; add.hidden = true;
  const attach = button(app.tr('attach'), chooseReferences, 'paperclip', 'composer-attach');
  attach.setAttribute('aria-haspopup', 'dialog');
  const permissionLabel = element('span', 'composer-model-name');
  const permission = button(app.tr('permissionMode'), showPermissions, undefined, 'composer-model composer-permission');
  permission.replaceChildren(permissionLabel, icon('chevron-down'));
  permission.setAttribute('aria-haspopup', 'menu');

  const modelName = element('span', 'composer-model-name');
  const effort = element('span', 'composer-effort');
  const models = button(app.tr('chooseModel'), () => showModels(), undefined, 'composer-model');
  models.replaceChildren(modelName, icon('chevron-down'));
  models.setAttribute('aria-haspopup', 'menu');
  const thinking = button(app.tr('thinkingOptions'), () => {
    const choice = selectedChoice();
    if (choice) app.popups.menu(thinking, thinkingActions(choice), { session: true });
  }, undefined, 'composer-model composer-thinking');
  thinking.replaceChildren(effort, icon('chevron-down'));
  thinking.setAttribute('aria-haspopup', 'menu');
  const configure = button(app.tr('configureModel'), () => {
    app.openManagement('settings', 'providers');
  }, undefined, 'composer-model configure-model');
  configure.replaceChildren(icon('plug'), element('span', 'composer-model-name', app.tr('configureModel')));
  options.append(add, attach, permission, models, thinking, configure);

  const long = button(app.tr('longForm'), () => setLongForm(!draft.longform), undefined, 'composer-long');
  const budget = button(app.tr('context'), () => showContext(), undefined, 'icon-button context-button');
  budget.setAttribute('aria-haspopup', 'dialog');
  const ring = element('span', 'context-ring');
  ring.setAttribute('aria-hidden', 'true');
  const readout = element('span');
  ring.append(readout);
  budget.replaceChildren(ring);
  const alternatives = button(app.tr('turnActions'), () => showTurnActions(alternatives), 'chevron-down', 'composer-alternatives');
  alternatives.setAttribute('aria-haspopup', 'menu');
  const primary = button(app.tr('send'), () => {
    if (primary.dataset.action === 'stop') {
      const turn = activeTurn(currentSession());
      if (turn) app.act(() => stopTurn(turn.id));
    } else app.act(sendDraft);
  }, 'arrow-up', 'primary-button composer-primary');
  commands.append(long, budget, alternatives, primary);
  bar.append(options, commands);
  editor.append(edge, writing, bar);

  const uploaded = new Map<string, Resource>();
  const labels = new Map<string, { name: string; mime?: string; node: HTMLElement }>();
  const tokenCount = new Intl.NumberFormat(app.language);
  const percent = new Intl.NumberFormat(app.language, { style: 'percent', maximumFractionDigits: 0 });
  const currentSession = () => id ? app.session(id) : undefined;
  const activeTurn = (session?: Session) => session?.turns.find(turn => turn.id === session.activeTurnId);
  const awaitingApproval = (session = currentSession()) => activeTurn(session)?.status === 'waiting';
  const selection = () => currentSession()?.model ?? app.state?.defaultModel;
  const hasDraft = () => Boolean(draft.value.text.trim() || draft.value.references.length);
  function selectedPermission(session = currentSession()): PermissionMode {
    if (session) return sessionPermissionMode(session);
    const choice = draft.value.permissionMode;
    if (choice === 'full' || choice === 'read-only' || choice === 'approval') return choice;
    return 'read-only';
  }
  function syncPermission(session?: Session): void {
    const mode = selectedPermission(session);
    if (permission.dataset.mode !== mode) {
      const label = app.tr(permissions.find(([value]) => value === mode)![1]);
      permissionLabel.textContent = label;
      permission.dataset.mode = mode;
      permission.dataset.hint = app.tr('permissionMode') + ' · ' + label;
      permission.setAttribute('aria-label', permission.dataset.hint);
    }
    permission.disabled = Boolean(draft.savingPermission || !id && draft.value.submission);
  }
  function showPermissions(): void {
    const mode = selectedPermission();
    app.popups.menu(permission, permissions.map(([value, label]) => ({
      label: app.tr(label),
      checked: value === mode,
      icon: value === mode ? 'check' : undefined,
      run: () => {
        permission.focus({ preventScroll: true });
        if (value === mode) return;
        if (!id) {
          app.putDraft(key, { ...draft.value, permissionMode: value });
          return;
        }
        draft.savingPermission = true;
        draft.update?.();
        app.act(async () => {
          try {
            await app.api('session.permissionMode', { id, mode: value });
            await app.refresh();
            if (currentSession() && selectedPermission() !== value) await app.refresh();
          } finally {
            delete draft.savingPermission;
            draft.update?.();
          }
        });
      },
    })), { session: true });
  }

  function revise(text: string, references: ConversationReference[], replace?: DraftInput['replace']): void {
    draft.error = undefined;
    app.putDraft(key, { text, references, replace, template: draft.value.template, permissionMode: draft.value.permissionMode });
  }

  function setLongForm(active: boolean, focus = true): void {
    draft.longform = active;
    const scroll = editorText.scrollTop;
    expanded(active);
    editor.toggleAttribute('data-longform', active);
    const label = app.tr(active ? 'collapse' : 'longForm');
    long.textContent = label;
    long.setAttribute('aria-label', label);
    long.setAttribute('aria-expanded', String(active));
    if (focus) editorText.focus({ preventScroll: true });
    editorText.scrollTop = scroll;
  }

  function syncAction(session = currentSession()): void {
    const active = activeTurn(session);
    const pending = draft.pending ?? (active?.status === 'stopping' ? 'stopping' : undefined);
    const waiting = active?.status === 'waiting';
    const retry = Boolean(draft.value.submission);
    const canSend = hasDraft() && Boolean(selection()) && !(draft.value.replace && session?.replacement);
    const action = pending ?? (waiting ? 'stop' : retry ? 'retry' : canSend ? draft.value.replace ? 'replace' : active ? 'queue' : 'send'
      : active ? 'stop' : 'send');
    if (primary.dataset.action !== action) {
      const [label, glyph] = actions[action];
      updateIconButton(primary, app.tr(label), glyph);
      primary.dataset.action = action;
    }
    primary.disabled = Boolean(pending || (draft.uploading && action !== 'stop')) || (action === 'send' && !canSend);
    alternatives.hidden = !active || Boolean(pending) || !['queue', 'replace', 'retry'].includes(action);
    const phase = pending ?? (retry ? 'error' : active?.status ?? 'idle');
    if (editor.dataset.phase !== phase) editor.dataset.phase = phase;
    feedback.hidden = Boolean(pending) || waiting || !retry;
    const error = retry ? [app.tr('sendFailed'), draft.error].filter(Boolean).join(' · ') : '';
    if (feedbackText.textContent !== error) feedbackText.textContent = error;
    feedback.title = error;
  }

  function submission(mode: SendMode, turnId?: string): Submission {
    const previous = draft.value.submission;
    if (previous?.mode === mode && previous.turnId === turnId) return previous;
    return {
      requestId: crypto.randomUUID(), mode, turnId, ...home, language: !id ? app.language : undefined, template: home ? draft.value.template : undefined,
      ...(!id ? { permissionMode: selectedPermission() } : {}),
    };
  }

  function sendDraft(): Promise<void> {
    const request = draft.value.submission ?? submission(draft.value.replace ? 'replace' : 'send');
    return send(request);
  }

  async function send(request: Submission): Promise<void> {
    if (draft.pending || draft.uploading || awaitingApproval() || activeTurn(currentSession())?.status === 'stopping' || !hasDraft()) return;
    if (!draft.value.submission && !selection()) throw new Error(app.tr('chooseModel'));
    const value = { ...draft.value, submission: request };
    draft.pending = 'sending';
    draft.error = undefined;
    try {
      // Persist the request ID with its draft so a lost response can be retried idempotently.
      app.putDraft(key, value);
      let result: Receipt;
      try {
        const saved = await app.flushDraft(key, value);
        result = await app.api<Receipt>('message.send', {
          composer: saved ? { key: saved.key, revision: saved.revision } : undefined,
          ...request, session: id, text: value.text, references: value.references,
          expectedTurnId: value.replace?.turnId, expectedInputId: value.replace?.requestId,
        });
      } catch (error) {
        if (draft.value !== value) throw error;
        draft.error = error instanceof Error ? error.message : String(error);
        return;
      }
      if (draft.value === value) {
        draft.longform = false;
        app.acceptDraft(key);
      }
      accepted();
      if (id) await app.refresh();
      else await app.openSentSession(result.sessionId, key);
    } finally { draft.pending = undefined; draft.update?.() }
  }

  async function stopTurn(turnId: string): Promise<void> {
    if (!id || draft.pending) return;
    draft.pending = 'stopping';
    draft.update?.();
    try {
      await app.api('session.stop', { id, turnId });
      await app.refresh();
    } finally { draft.pending = undefined; draft.update?.() }
  }

  function showTurnActions(anchor: HTMLElement): void {
    const session = currentSession();
    const turn = activeTurn(session);
    if (!turn || alternatives.hidden) return;
    const items: MenuAction[] = [];
    if (!draft.value.replace && !session?.replacement) items.push({
      label: app.tr('steer'), icon: 'message-square-plus', run: () => app.act(() => send(submission('steer', turn.id))),
    });
    items.push({ label: app.tr('stop'), icon: 'square', danger: true, run: () => app.act(() => stopTurn(turn.id)) });
    app.popups.menu(anchor, items, { session: true });
  }

  function contextTurn(session = currentSession()): Turn | undefined {
    const active = activeTurn(session);
    if (active) return active;
    const turn = session?.turns.at(-1);
    const model = selection();
    if (turn?.model && model && (turn.model.providerId !== model.providerId || turn.model.modelId !== model.modelId)) return undefined;
    return turn;
  }

  function syncContext(session: Session | undefined): void {
    const turn = contextTurn(session);
    const estimate = turn?.estimate;
    const limit = turn?.inputBudget;
    const ratio = estimate !== undefined && Number.isFinite(estimate) && estimate >= 0 && limit !== undefined && Number.isFinite(limit) && limit > 0
      ? Math.min(1, estimate / limit) : undefined;
    budget.hidden = !selection() && estimate === undefined && !turn?.usage;
    const usage = ratio === undefined ? '' : ratio > 0 && ratio < .01 ? '<1%' : percent.format(ratio);
    readout.textContent = usage.replace(/\s/g, '');
    ring.style.setProperty('--context-fill', ((ratio ?? 0) * 100) + '%');
    ring.dataset.level = ratio === undefined ? 'unknown' : ratio >= .9 ? 'high' : 'normal';
    const description = ratio === undefined ? undefined : usage + ' · ' + tokenCount.format(estimate!) + ' / ' + tokenCount.format(limit!);
    budget.dataset.hint = description ? app.tr('context') + ' · ' + description : app.tr('context');
    if (description) budget.setAttribute('aria-description', description);
    else budget.removeAttribute('aria-description');
  }

  function showContext(): void {
    const turn = contextTurn();
    const panel = element('div', 'menu menu--animated context-popover');
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', app.tr('context'));
    panel.tabIndex = -1;
    const rows: [Label, number | undefined][] = [['inputEstimate', turn?.estimate], ['inputBudget', turn?.inputBudget]];
    if (turn?.usage?.input !== undefined) rows.push(['providerInput', turn.usage.input]);
    if (turn?.usage?.total !== undefined) rows.push(['providerTotal', turn.usage.total]);
    const stats = element('dl');
    for (const [label, value] of rows) {
      stats.append(element('dt', '', app.tr(label)), element('dd', '', value === undefined ? '—' : tokenCount.format(value)));
    }
    panel.append(stats);
    app.popups.open(budget, panel);
    panel.focus({ preventScroll: true });
  }

  function referenceChip(item: ConversationReference, name: string, mime: string | undefined): HTMLElement {
    const ref = referenceKey(item);
    const badge = item.kind === 'skill' ? icon('book-open') : item.kind === 'directory' ? icon('folder') : resourceIcon(name, mime);
    const chip = element('span', 'composer-attachment');
    chip.dataset.kind = badge.dataset.kind ?? item.kind;
    chip.dataset.referenceKind = item.kind;
    chip.dataset.hint = name;
    const filename = element('span', 'attachment-name');
    const dot = name.lastIndexOf('.');
    const split = dot > 0 && dot < name.length - 1;
    filename.append(element('span', 'attachment-stem', split ? name.slice(0, dot) : name));
    if (split) filename.append(element('span', 'attachment-extension', name.slice(dot)));
    const remove = button(app.tr('removeAttachment', { name }), () => {
      revise(draft.value.text, draft.value.references.filter(value => referenceKey(value) !== ref), draft.value.replace);
      editorText.focus();
    }, 'x');
    const open = button(name, () => app.act(() => app.openConversationReference(item, currentSession())), undefined, 'composer-reference-open');
    open.replaceChildren(badge, filename);
    chip.append(open, remove);
    return chip;
  }

  function drawReferences(): void {
    const retained = new Map(draft.value.references.map(item => [referenceKey(item), item]));
    for (const [key, label] of labels) {
      if (retained.has(key)) continue;
      label.node.remove();
      labels.delete(key);
    }
    let next = chips.firstElementChild;
    for (const [key, item] of retained) {
      const asset = item.kind === 'resource' ? app.state?.resources.find(entry => entry.id === item.id) ?? uploaded.get(item.id) : undefined;
      const name = asset?.name ?? referenceLabel(item);
      let label = labels.get(key);
      if (!label || name !== label.name || asset?.mime !== label.mime) {
        const node = referenceChip(item, name, asset?.mime);
        label?.node.replaceWith(node);
        if (label?.node === next) next = node;
        label = { name, mime: asset?.mime, node };
        labels.set(key, label);
      }
      if (label.node === next) next = next.nextElementSibling;
      else chips.insertBefore(label.node, next);
    }
    chips.hidden = !retained.size;
    editIndicator.hidden = !draft.value.replace;
  }

  function attachmentWorkspace(): string | undefined { return id ? currentSession()?.workspaceId : home?.workspace }
  function appendReferences(items: ConversationReference[], text = draft.value.text): void {
    if (!items.length || awaitingApproval() || draft.pending) return;
    const unique = new Map([...draft.value.references, ...items].map(item => [referenceKey(item), item]));
    revise(text, [...unique.values()], draft.value.replace);
  }
  async function addFiles(files: File[]): Promise<void> {
    if (!files.length || awaitingApproval() || draft.pending) return;
    draft.uploading = (draft.uploading ?? 0) + 1;
    draft.update?.();
    try {
      for (const file of files) {
        const asset = await app.upload(file, attachmentWorkspace());
        uploaded.set(asset.id, asset);
        appendReferences([{ kind: 'resource', id: asset.id, name: asset.name }]);
      }
    } finally {
      draft.uploading -= 1;
      draft.update?.();
      await app.refresh().catch(error => app.alert(error));
    }
  }
  function choosePaths(kind: 'file' | 'directory'): void {
    if (awaitingApproval() || draft.pending) return;
    const workspace = attachmentWorkspace();
    openPathPicker(app, { kind, title: app.tr(kind === 'file' ? 'pickerAttachments' : 'referenceDirectory'),
      accept: app.tr('pickerAddAttachments'), multiple: kind === 'file', workspace,
      uploadFromDevice: kind !== 'file' || app.localRuntime ? undefined : () => add.click(),
      confirm: async paths => appendReferences(paths.map(path => ({ kind, path, workspaceId: workspace }))),
    });
  }
  function chooseSkills(trigger?: { start: number; end: number; original: string }): void {
    if (awaitingApproval() || draft.pending) return;
    openSkillReferencePicker(app, editorText, item => {
      const text = trigger && draft.value.text === trigger.original
        ? trigger.original.slice(0, trigger.start) + trigger.original.slice(trigger.end) : draft.value.text;
      appendReferences([item], text);
      if (trigger) requestAnimationFrame(() => editorText.setSelectionRange(trigger.start, trigger.start));
    });
  }
  function skillTrigger() {
    const end = editorText.selectionStart;
    const original = editorText.value;
    if (end !== editorText.selectionEnd || end < original.length && !/\s/u.test(original[end]!)) return;
    const match = original.slice(0, end).match(/(^|\s)(\/(?:技能|skill))$/iu);
    if (match) return { start: end - match[2]!.length, end, original };
  }
  function chooseReferences(): void {
    if (awaitingApproval() || draft.pending) return;
    app.popups.menu(attach, [
      { label: app.tr('referenceFiles'), icon: 'file', run: () => choosePaths('file') },
      { label: app.tr('referenceDirectory'), icon: 'folder', run: () => choosePaths('directory') },
      { label: app.tr('pickerDeviceUpload'), icon: 'upload', run: () => add.click() },
      { label: app.tr('chooseSkillReference'), icon: 'book-open', run: () => chooseSkills() },
    ]);
  }

  function showEditMenu(anchor: Anchor): void {
    const start = editorText.selectionStart;
    const end = editorText.selectionEnd;
    const selected = editorText.value.slice(start, end);
    const replaceSelection = (value: string) => {
      editorText.setRangeText(value, start, end, 'end');
      editorText.dispatchEvent(new Event('input'));
      editorText.focus();
    };
    app.popups.menu(anchor, [
      { label: app.tr('copy'), shortcut: 'Ctrl+C', disabled: !selected,
        run: () => app.act(() => navigator.clipboard.writeText(selected)) },
      { label: app.tr('cut'), shortcut: 'Ctrl+X', disabled: !selected, run: () => app.act(async () => {
        await navigator.clipboard.writeText(selected); replaceSelection('');
      }) },
      { label: app.tr('paste'), shortcut: 'Ctrl+V', run: () => app.act(async () => replaceSelection(await navigator.clipboard.readText())) },
      { label: app.tr('selectAll'), shortcut: 'Ctrl+A', run: () => { editorText.focus(); editorText.select() } },
    ], { session: true });
  }

  const canTune = (capability?: ThinkingCapability): boolean => Boolean(capability && capability.reasoning !== false && capability.adjustable !== false
    && (capability.levels?.length || capability.modes?.length || capability.budget || capability.adjustable === undefined));
  let choices: { providerId: string; modelId: string; label: string; thinking: ThinkingCapability }[] = [];
  let controlsVersion = '';
  async function setModel(choice: { providerId: string; modelId: string }, thinking?: Record<string, unknown>): Promise<void> {
    await app.api('model.use', { provider: choice.providerId, modelId: choice.modelId, session: id, thinking });
    await app.refresh();
  }

  function thinkingActions(choice: typeof choices[number]): MenuAction[] {
    const current = selection()?.thinking;
    const capability = choice.thinking;
    const items: MenuAction[] = [];
    for (const { name, values, field } of [
      { name: 'thinkingLevel', values: capability.levels, field: 'level' },
      { name: 'thinkingMode', values: capability.modes, field: 'mode' },
    ] as const) {
      if (!values?.length) continue;
      const choose = (value?: string) => {
        thinking.focus({ preventScroll: true });
        app.act(() => setModel(choice, { ...current, [field]: value }));
      };
      items.push({ label: app.tr(name), icon: 'sliders-horizontal', run: () => {}, children: [
        { label: app.tr('defaultThinking'), run: () => choose(), icon: current?.[field] === undefined ? 'check' : undefined },
        ...values.map(value => ({ label: value, run: () => choose(value), icon: current?.[field] === value ? 'check' : undefined })),
      ] });
    }
    if (capability.budget) items.push({ label: app.tr('thinkingBudget'), run: () => app.form(thinking,
      [{ id: 'budget', label: app.tr('thinkingBudget'), type: 'number', value: current?.budget?.toString() }],
      config => setModel(choice, { ...current, budget: config.budget ? Number(config.budget) : undefined })) });
    if (capability.adjustable === undefined) items.push({ label: app.tr('manualThinking'), run: () => app.form(thinking, [
      { id: 'level', label: app.tr('thinkingLevel'), value: current?.level },
      { id: 'mode', label: app.tr('thinkingMode'), value: current?.mode },
      { id: 'budget', label: app.tr('thinkingBudget'), value: current?.budget?.toString() },
    ], config => setModel(choice, { level: config.level || undefined, mode: config.mode || undefined,
      budget: config.budget ? Number(config.budget) : undefined })) });
    return items;
  }

  const selectedChoice = () => {
    const model = selection();
    return choices.find(choice => choice.providerId === model?.providerId && choice.modelId === model?.modelId);
  };
  function showModels(): void {
    const current = selectedChoice();
    const items: MenuAction[] = choices.map(choice => ({
      label: choice.label, icon: current === choice ? 'check' : undefined,
      run: () => {
        models.focus({ preventScroll: true });
        if (current !== choice) app.act(() => setModel(choice));
      },
    }));
    app.popups.menu(models, items, { session: true });
  }

  function updateModels(): void {
    const providers = app.state?.providers ?? [];
    const model = selection();
    const stamp = JSON.stringify([providers, model]);
    if (controlsVersion === stamp) return;
    controlsVersion = stamp;
    choices = providers.flatMap(provider => providerModels(provider).map(value => ({
      providerId: provider.id, modelId: value.id, thinking: value.thinking,
      label: value.label + (providers.length > 1 ? ' · ' + provider.name : ''),
    })));
    const current = selectedChoice();
    const label = current?.label ?? app.tr('chooseModel');
    modelName.textContent = label;
    const settings = canTune(current?.thinking) ? [
      model?.thinking?.level ?? current?.thinking.defaultLevel, model?.thinking?.mode, model?.thinking?.budget,
    ].filter(value => value !== undefined).join(' · ') : '';
    effort.textContent = settings || app.tr('defaultThinking');
    thinking.hidden = !canTune(current?.thinking);
    thinking.dataset.hint = app.tr('thinkingOptions') + ' · ' + effort.textContent;
    models.dataset.hint = label;
    models.setAttribute('aria-label', label);
    models.hidden = !choices.length;
    configure.hidden = Boolean(choices.length);
  }

  function update(session = currentSession()): void {
    if (editorText.value !== draft.value.text) {
      editorText.value = draft.value.text;
    }
    const waiting = awaitingApproval(session);
    if (waiting && draft.longform) setLongForm(false, false);
    if (editor.hasAttribute('data-longform') !== Boolean(draft.longform)) setLongForm(Boolean(draft.longform), false);
    writing.inert = editorText.disabled = attach.disabled = add.disabled = long.disabled = waiting;
    drawReferences();
    updateModels();
    syncPermission(session);
    syncContext(session);
    syncAction(session);
  }

  primary.addEventListener('contextmenu', event => {
    if (alternatives.hidden) return;
    event.preventDefault();
    showTurnActions(primary);
  });
  primary.addEventListener('keydown', event => {
    if (alternatives.hidden || !(event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10')) return;
    event.preventDefault();
    showTurnActions(primary);
  });
  editorText.addEventListener('input', event => {
    if (!awaitingApproval() && editorText.value !== draft.value.text) revise(editorText.value, draft.value.references, draft.value.replace);
    if (!(event instanceof InputEvent && event.isComposing) && !/delete/iu.test(event instanceof InputEvent ? event.inputType : '')) {
      const trigger = skillTrigger();
      if (trigger) chooseSkills(trigger);
    }
  });
  editorText.addEventListener('compositionend', () => {
    const trigger = skillTrigger();
    if (trigger) chooseSkills(trigger);
  });
  editorText.addEventListener('paste', event => {
    const files = Array.from(event.clipboardData?.files ?? []);
    if (files.length && !event.clipboardData?.getData('text/plain')) {
      event.preventDefault();
      app.act(() => addFiles(files));
    }
  });
  editor.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.isComposing || !draft.longform) return;
    event.preventDefault();
    setLongForm(false);
  });
  editorText.addEventListener('contextmenu', event => {
    event.preventDefault(); event.stopPropagation(); showEditMenu(cursor(event));
  });
  editorText.addEventListener('keydown', event => {
    if (event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10') {
      event.preventDefault(); showEditMenu(editorText);
    }
    if (event.key !== 'Enter' || event.isComposing || event.keyCode === 229 || event.shiftKey) return;
    event.preventDefault();
    const trigger = skillTrigger();
    if (trigger) chooseSkills(trigger);
    else app.act(sendDraft);
  });
  add.addEventListener('change', () => {
    const files = Array.from(add.files ?? []);
    add.value = '';
    app.act(() => addFiles(files));
  });
  editor.addEventListener('dragover', event => {
    if (!event.dataTransfer?.types.some(type => type === 'Files' || type === referenceTransfer)) return;
    event.preventDefault();
    if (awaitingApproval()) return;
    editor.toggleAttribute('data-dragging', true);
  });
  editor.addEventListener('dragleave', event => {
    if (!(event.relatedTarget instanceof Node && editor.contains(event.relatedTarget))) delete editor.dataset.dragging;
  });
  editor.addEventListener('drop', event => {
    if (!event.dataTransfer?.types.some(type => type === 'Files' || type === referenceTransfer)) return;
    event.preventDefault();
    event.stopPropagation();
    delete editor.dataset.dragging;
    const internal = event.dataTransfer.getData(referenceTransfer);
    if (internal) app.act(() => appendReferences(parseReferences(JSON.parse(internal))));
    else app.act(() => addFiles(Array.from(event.dataTransfer!.files)));
  });
  draft.update = update;
  update();
  setLongForm(Boolean(draft.longform), false);
  if (draft.caret) {
    editorText.setSelectionRange(draft.caret.start, draft.caret.end);
    editorText.scrollTop = draft.caret.scroll;
  }
  return {
    editor, feedback, update,
    focus: () => editorText.focus({ preventScroll: true }),
    edit(value: Input, turn: Turn) {
      if (awaitingApproval()) return;
      revise(value.text, [...value.references], { turnId: turn.id, requestId: value.requestId });
      editorText.focus();
    },
    dispose() {
      draft.caret = { start: editorText.selectionStart, end: editorText.selectionEnd, scroll: editorText.scrollTop };
      if (draft.update === update) delete draft.update;
      app.savePendingDraft(key);
    },
  };
}
