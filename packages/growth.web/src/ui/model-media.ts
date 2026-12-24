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
import type { Model, Protocol } from '@mokrew/contracts/schema';
import { button, element, field } from '@mokrew/workbench/ui/elements';
import type { Workbench } from './web.js';

export function modelMediaEditor(app: Workbench, host: HTMLElement, anchor: HTMLElement, providerId: string, protocol: Protocol, model: Model) {
  const en = app.language === 'en-US';
  const caps = model.media;
  const selection = app.state?.mediaModels;
  const isDefault = (type: 'image' | 'audio') => selection?.[type]?.providerId === providerId && selection[type]?.modelId === model.id;
  const openai = protocol.startsWith('openai-');
  const av = protocol === 'openai-chat' || protocol === 'gemini-generate';
  const output = protocol !== 'anthropic-messages';
  const panel = element('dialog', 'provider-form model-media-settings');
  panel.setAttribute('closedby', 'any');
  const title = element('h3', 'provider-form-title', model.label);
  title.id = 'media-settings-' + crypto.randomUUID();
  panel.setAttribute('aria-labelledby', title.id);
  const form = element('form');
  const group = (label: string) => {
    const section = element('fieldset', 'model-media-group');
    section.append(element('legend', '', label));
    form.append(section);
    return section;
  };
  const check = (section: HTMLElement, label: string, value = false, enabled = true) => {
    const box = element('input');
    box.type = 'checkbox';
    box.checked = enabled && value;
    box.disabled = !enabled;
    const row = element('label');
    row.append(box, label);
    section.append(row);
    return box;
  };
  const input = group(en ? 'Agent input' : 'Agent 读取');
  const tools = check(input, en ? 'Tool calls' : '工具调用', caps?.tools !== false);
  const imageInput = check(input, en ? 'Images' : '图片', caps?.imageInput ?? model.vision !== false);
  const audioInput = check(input, en ? 'Audio' : '原生音频', caps?.audioInput, av);
  const videoInput = check(input, en ? 'Video' : '原生视频', caps?.videoInput, av);
  const videoAudio = check(input, en ? 'Video soundtrack' : '视频内的音轨', caps?.videoAudio, av);
  const generate = group(en ? 'Output' : '生成能力');
  const imageOutput = check(generate, en ? 'Images' : '生成图片', caps?.imageOutput, output);
  const audioOutput = check(generate, en ? 'Audio' : '生成音频', caps?.audioOutput, output);
  const routes = element('div', 'model-media-routes');
  const api = (label: string, native: boolean, path: string, extra: string, selected?: string) => {
    const select = element('select');
    if (native) select.append(new Option(en ? 'Model response' : '模型原生回复', 'model'));
    if (openai) select.append(new Option(path, extra));
    if (selected && [...select.options].some(o => o.value === selected)) select.value = selected;
    routes.append(field(label, select));
    return select;
  };
  const imageApi = api(en ? 'Image API' : '图片接口', true, '/images/generations', 'images', caps?.imageApi);
  const audioApi = api(en ? 'Audio API' : '音频接口', protocol !== 'openai-responses', '/audio/speech', 'speech', caps?.audioApi);
  const voice = element('input');
  voice.value = caps?.voice ?? '';
  voice.placeholder = en ? 'Model default' : '采用模型默认值';
  routes.append(field(en ? 'Voice' : '默认音色', voice));
  form.append(routes);
  const dedicated = group(en ? 'Dedicated generation model' : '用作专用生成模型');
  const imageDefault = check(dedicated, en ? 'Images' : '图片', isDefault('image'));
  const audioDefault = check(dedicated, en ? 'Audio' : '音频', isDefault('audio'));
  const note = element('p', 'provider-model-hint', en
    ? 'When selected, other conversations can send generation prompts and explicitly chosen references to this model. Leave unchecked to use the current model.'
    : '选中后，其他会话可把生成指令和明确选取的参考图发给此模型。未指定专用模型时使用会话当前模型。');
  form.append(note);
  const limits = element('details');
  limits.append(element('summary', '', en ? 'Input limits' : '输入限制'));
  const number = (label: string, value?: number) => {
    const input = element('input');
    input.type = 'number';
    input.min = '1';
    input.step = '1';
    input.placeholder = en ? 'Default' : '默认';
    input.value = value?.toString() ?? '';
    limits.append(field(label, input));
    return input;
  };
  const maxInputBytes = number(en ? 'Maximum bytes' : '单次媒体上限（字节）', caps?.maxInputBytes);
  const maxDuration = number(en ? 'Maximum seconds' : '单段时长（秒）', caps?.maxDuration);
  if (av) form.append(limits);
  const feedback = element('p', 'provider-feedback');
  feedback.setAttribute('role', 'alert');
  const actions = element('div', 'provider-form-actions');
  const save = element('button', 'primary-button', app.tr('save'));
  save.type = 'submit';
  actions.append(button(app.tr('cancel'), () => panel.close(), undefined, 'flat-button'), save);
  form.append(feedback, actions);
  function update() {
    videoAudio.disabled = !videoInput.checked;
    imageDefault.disabled = !imageOutput.checked;
    audioDefault.disabled = !audioOutput.checked;
    if (imageApi.parentElement) imageApi.parentElement.hidden = !imageOutput.checked || !openai;
    if (audioApi.parentElement) audioApi.parentElement.hidden = !audioOutput.checked || !openai;
    if (voice.parentElement) voice.parentElement.hidden = !audioOutput.checked;
    routes.hidden = !audioOutput.checked && !(imageOutput.checked && openai);
    dedicated.hidden = note.hidden = !output;
    feedback.hidden = true;
  }
  form.addEventListener('input', update);
  form.addEventListener('submit', async event => {
    event.preventDefault();
    if (save.disabled || !form.reportValidity()) return;
    save.disabled = true;
    try {
      await app.api('model.media', { providerId, modelId: model.id, media: {
        tools: tools.checked, imageInput: imageInput.checked, audioInput: audioInput.checked, videoInput: videoInput.checked,
        videoAudio: videoInput.checked && videoAudio.checked, imageOutput: imageOutput.checked, audioOutput: audioOutput.checked,
        imageApi: imageApi.value, audioApi: audioApi.value, voice: voice.value.trim() || undefined,
        maxInputBytes: maxInputBytes.valueAsNumber || undefined, maxDuration: maxDuration.valueAsNumber || undefined,
      }, imageDefault: imageOutput.checked && imageDefault.checked, audioDefault: audioOutput.checked && audioDefault.checked });
      await app.refresh();
      panel.close();
    } catch (error) {
      feedback.hidden = false;
      feedback.textContent = error instanceof Error ? error.message : String(error);
    } finally { save.disabled = false }
  });
  update();
  panel.append(title, form);
  panel.addEventListener('close', () => { panel.remove(); anchor.focus({ preventScroll: true }) }, { once: true });
  app.popups.closeAll();
  host.append(panel);
  panel.showModal();
}
