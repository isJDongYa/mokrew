const request = new URL(location.href).searchParams.get('request');
const value = await chrome.runtime.sendMessage({ request, action: 'list' }).catch(() => undefined);
const chinese = chrome.i18n.getUILanguage().startsWith('zh');
const select = document.querySelector('select');
const form = document.querySelector('form');
const deny = document.querySelector('#deny');
const allow = document.querySelector('#allow');
document.querySelector('#heading').textContent = chinese ? '授权 Mokrew 使用浏览器资源' : 'Share browser resources with Mokrew';
deny.textContent = chinese ? '取消' : 'Cancel';
allow.textContent = chinese ? '共享' : 'Share';
if (value) {
  document.querySelector('#session').textContent = value.title;
  document.querySelector('#label').textContent = chinese ? ({ window: '选择窗口', group: '选择标签组', tab: '选择标签页' })[value.kind]
    : ({ window: 'Choose a window', group: 'Choose a tab group', tab: 'Choose a tab' })[value.kind];
  for (const option of value.options) select.add(new Option(option.label, option.id));
  form.addEventListener('submit', event => {
    event.preventDefault();
    void chrome.runtime.sendMessage({ request, action: 'allow', id: Number(select.value) });
  });
  deny.addEventListener('click', () => { void chrome.runtime.sendMessage({ request, action: 'deny' }); });
} else {
  form.hidden = true;
  document.querySelector('#status').textContent = chinese ? '授权请求已结束。' : 'This sharing request is no longer active.';
}
