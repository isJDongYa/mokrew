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
import { optionalField } from '@mokrew/contracts/field-values';
import { readToolResult } from '@mokrew/contracts/action-results';
import type { MediaBlock, MediaProgress, Session } from '@mokrew/contracts/schema';
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { Workbench } from './web.js';

async function copyImage(blob: Blob): Promise<void> {
  const png = async () => {
    if (blob.type === 'image/png') return blob;
    const bitmap = await createImageBitmap(blob);
    try {
      const canvas = element('canvas');
      canvas.width = bitmap.width;
      canvas.height = bitmap.height;
      const context = canvas.getContext('2d');
      if (!context) throw new Error('PNG');
      context.drawImage(bitmap, 0, 0);
      return await new Promise<Blob>((resolve, reject) => canvas.toBlob(result => result ? resolve(result) : reject(new Error('PNG')), 'image/png'));
    } finally { bitmap.close() }
  };
  await navigator.clipboard.write([new ClipboardItem({ 'image/png': png() })]);
}

export function mediaStatus(app: Workbench, progress: MediaProgress) {
  const english = app.language === 'en-US';
  const image = progress.type === 'image';
  const panel = element('div', 'reply-media-status');
  panel.setAttribute('role', 'status');
  if (image && progress.preview) {
    const preview = element('img');
    preview.alt = english ? 'Image preview' : '生成预览';
    preview.src = 'data:image/png;base64,' + progress.preview;
    panel.append(preview);
  }
  const text = progress.phase === 'generating' ? (english ? 'Generating ' : '正在生成') :
    progress.phase === 'receiving' ? (english ? 'Receiving ' : '正在接收') : (english ? 'Saving ' : '正在保存');
  const row = element('span');
  row.append(icon(image ? 'image' : 'audio-lines'), text + (image ? (english ? 'image' : '图片') : (english ? 'audio' : '音频')) + '…');
  panel.append(row);
  return panel;
}

export function renderMedia(app: Workbench, session: Session, block: MediaBlock, text: string) {
  const english = app.language === 'en-US';
  const figure = element('figure', 'reply-media reply-' + block.type);
  const controller = new AbortController();
  const { signal } = controller;
  let url: string | undefined;
  let blob: Blob | undefined;
  const player = block.type === 'audio' ? element('audio') : undefined;
  const image = !player ? element('img') : undefined;
  const caption = element('figcaption');
  const actions = element('div', 'reply-media-actions');
  const label = element('span', 'reply-media-label');
  const loading = element('span', 'reply-media-label', english ? 'Loading…' : '正在加载…');
  const onError = () => { loading.hidden = false; loading.textContent = app.tr('resourceUnavailable') };
  if (player) {
    player.controls = true;
    player.preload = 'metadata';
    player.setAttribute('aria-label', block.name);
    player.addEventListener('error', onError, { signal });
    figure.append(player);
    label.append(icon('audio-lines'), block.mime.slice(6).toUpperCase());
  } else if (image) {
    image.alt = block.name;
    image.decoding = 'async';
    image.addEventListener('error', onError, { signal });
    const zoom = button(english ? 'Open image' : '放大查看', () => app.act(() => app.openResource(block.resource, session)), undefined, 'reply-media-zoom');
    zoom.replaceChildren(image);
    figure.append(zoom);
    label.append(block.mime.slice(6).toUpperCase());
    image.addEventListener('load', () => {
      label.textContent = `${block.mime.slice(6).toUpperCase()} · ${image.naturalWidth} × ${image.naturalHeight}`;
    }, { signal });
    actions.append(button(english ? 'Copy image' : '复制图片', () => {
      const current = blob;
      if (current) app.act(() => copyImage(current));
    }, 'copy'));
  }
  actions.append(button(english ? 'Download original' : '下载原件', () => {
    if (!url) return;
    const link = element('a');
    link.href = url;
    link.download = block.name;
    link.click();
  }, 'download'));
  actions.append(button(english ? 'Save to workspace' : '另存到工作区', () => {
    openPathPicker(app, { kind: 'save', title: app.tr('saveAs'), accept: app.tr('save'), ...optionalField('workspace', session.workspaceId),
      name: block.name, confirm: async ([path]) => {
        const result = readToolResult(await app.api('tool.invoke', { name: 'file_write', session: session.id,
          input: { path, mode: 'create', resource: block.resource } }));
        if (!result.ok) throw new Error(result.text);
        await app.refresh();
      } });
  }, 'folder-down'));
  actions.append(button(english ? 'Reference in conversation' : '在会话中引用', () => app.act(() =>
    app.addConversationReferences([{ kind: 'resource', id: block.resource, name: block.name }])), 'paperclip'));
  actions.hidden = true;
  caption.append(label, loading, actions);
  figure.append(caption);
  if (block.transcript?.trim() && !text.includes(block.transcript.trim())) {
    const details = element('details');
    details.append(element('summary', '', english ? 'Transcript' : '文字稿'), element('p', '', block.transcript));
    figure.append(details);
  }
  void app.resourceBlob(block.resource, signal).then(value => {
    if (signal.aborted) return;
    blob = value;
    url = URL.createObjectURL(value);
    if (image) image.src = url;
    else if (player) player.src = url;
    loading.hidden = true;
    actions.hidden = false;
  }).catch(() => { if (!signal.aborted) onError() });
  return { element: figure, dispose() {
    controller.abort();
    player?.pause();
    player?.removeAttribute('src');
    if (url) URL.revokeObjectURL(url);
  } };
}
