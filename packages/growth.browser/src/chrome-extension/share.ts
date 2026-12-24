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
import { isPrompt } from './protocol.js';
import type { Decision } from './protocol.js';

function element(id: string) {
  const node = document.getElementById(id);
  if (!node) throw new Error('Missing sharing control ' + id);
  return node;
}

const request = new URL(location.href).searchParams.get('request');
const send = (message: Decision) => chrome.runtime.sendMessage<Decision, unknown>(message);
const value = request ? await send({ request, action: 'list' }).catch(() => undefined) : undefined;
const chinese = chrome.i18n.getUILanguage().startsWith('zh');
const select = document.querySelector('select');
const form = document.querySelector('form');
if (!select || !form) throw new Error('Missing sharing form');
const deny = element('deny');
const allow = element('allow');
element('heading').textContent = chinese ? '授权 Mokrew 使用浏览器资源' : 'Share browser resources with Mokrew';
deny.textContent = chinese ? '取消' : 'Cancel';
allow.textContent = chinese ? '共享' : 'Share';
if (request && isPrompt(value)) {
  element('session').textContent = value.title;
  element('label').textContent = chinese ? ({ window: '选择窗口', group: '选择标签组', tab: '选择标签页' })[value.kind]
    : ({ window: 'Choose a window', group: 'Choose a tab group', tab: 'Choose a tab' })[value.kind];
  for (const option of value.options) select.add(new Option(option.label, String(option.id)));
  form.addEventListener('submit', event => {
    event.preventDefault();
    void send({ request, action: 'allow', id: Number(select.value) });
  });
  deny.addEventListener('click', () => { void send({ request, action: 'deny' }); });
} else {
  form.hidden = true;
  element('status').textContent = chinese ? '授权请求已结束。' : 'This sharing request is no longer active.';
}
