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
import { accountSiteOrigin, type AccountMethod } from '@mokrew/contracts/account';
import { optionalField } from '@mokrew/contracts/field-values';
import { list as listOf, reader, shape, text } from '@mokrew/contracts/response-checks';
import type { RunningTree } from '@mokrew/tree/startup';
import type { Client } from '@mokrew/tree/transport';
import type { Tab } from './workbench.js';
import { providerModels, selectedProviderId } from '@mokrew/contracts/schema';
import type { Thinking, ThinkingCapability } from '@mokrew/contracts/schema';
type RuntimeSnapshot = ReturnType<RunningTree['snapshot']>;
// SSH relays omit the remote account. Account controls always use the local runtime.
export type Snapshot = Omit<RuntimeSnapshot, 'account'> & { account?: RuntimeSnapshot['account'] };
export type Language = string;

export function thinkingChoices(capability: ThinkingCapability): { label: string; thinking?: Thinking }[] {
  const defaults = [{ label: 'default' }];
  if (capability.reasoning === false || capability.adjustable === false) return defaults;
  const levels = [...new Set(capability.levels)].filter(level => level && level !== 'default');
  if (levels.length) {
    const choices = levels.map(level => ({ label: level, thinking: { level } }));
    return capability.defaultLevel && levels.includes(capability.defaultLevel) ? choices : [...defaults, ...choices];
  }
  return [...defaults, ...[...new Set(capability.modes)].map(mode => ({ label: mode, thinking: { mode } }))];
}

export const views = [
  { id: 'sessions', zh: '会话树', en: 'Sessions', icon: 'message-square' },
  { id: 'files', zh: '文件', en: 'Files', icon: 'folder-open' },
  { id: 'search', zh: '搜索', en: 'Search', icon: 'search' },
  { id: 'skills', zh: '技能', en: 'Skills', icon: 'book-open' },
  { id: 'templates', zh: '系统提示词', en: 'System prompts', icon: 'file-text' },
  { id: 'terminal', zh: '终端', en: 'Terminal', icon: 'square-terminal' },
  { id: 'browser', zh: '浏览器', en: 'Browser', icon: 'globe' },
  { id: 'settings', zh: '设置', en: 'Settings', icon: 'settings-2' },
] as const;
export function availableViews(snapshot?: Pick<Snapshot, 'available'>) {
  const enabled = snapshot?.available?.views;
  return enabled ? views.filter(view => enabled.includes(view.id)) : views;
}

export const words = {
  deviceRead: ['阅读', 'Read'],
  deviceChat: ['只读会话', 'Read-only sessions'],
  deviceAgent: ['Agent 与审批', 'Agent and approvals'],
  deviceRefresh: ['刷新', 'Refresh'],
  deviceTitle: ['我的设备与共享', 'My devices and sharing'],
  deviceWorkspace: ['共享工作区', 'Shared workspace'],
  deviceMaximum: ['最高权限', 'Maximum access'],
  devicePublish: ['允许其他设备连接', 'Allow connections'],
  deviceLocal: ['此电脑', 'This computer'],
  deviceHint: ['共享 1 小时。登录同一账号的运行端可访问所选工作区。Agent 权限允许提交任务和批准工具。其他账号需逐台确认。', 'Share for one hour with runtimes signed into this account. Agent access includes task submission and tool approvals. Review other accounts individually.'],
  deviceSharing: ['已开启', 'Sharing'],
  deviceOffline: ['离线', 'Offline'],
  deviceInvite: ['邀请其他账号', 'Invite another account'],
  deviceClose: ['关闭共享', 'Stop sharing'],
  devicePending: ['待确认', 'Pending'],
  deviceRevoked: ['已撤销', 'Revoked'],
  deviceOwn: ['同账号', 'My account'],
  deviceDeny: ['拒绝', 'Deny'],
  deviceRevoke: ['撤销', 'Revoke'],
  devicePrivate: ['未共享', 'Private'],
  deviceOnline: ['在线', 'Online'],
  deviceCode: ['五分钟内有效的一次性邀请', 'Single-use invitation, valid for five minutes'],
  deviceCopyCode: ['复制邀请', 'Copy invitation'],
  deviceExpires: ['5 分钟内有效，领取后请核对账号', 'Expires in 5 minutes. Check the requesting account.'],
  deviceUnavailable: ['请确认本机账号已登录，设备服务可用，然后刷新。', 'Check your local sign-in and device service, then refresh.'],
  deviceInvitation: ['粘贴一次性邀请', 'Paste a single-use invitation'],
  deviceClaim: ['申请连接', 'Request access'],
  deviceRequested: ['申请已发送，等待运行端确认。', 'Waiting for approval on the other runtime.'],
  deviceForget: ['取消关联', 'Forget'],
  deviceGrowth: ['只读插件工具', 'Read-only plugin tools'],
  deviceBrowser: ['共享工作区会话的内置网页与交互权限', 'View and interact with embedded pages in shared chats'],
  deviceScripts: ['终端命令审批', 'Terminal command approvals'],
  deviceWorkspaceApproval: ['工作区长期授权', 'Remember approvals for the workspace'],
  deviceEarlier: ['更早消息', 'Earlier messages'],
  deviceDisconnect: ['断开连接', 'Disconnect'],
  devicePreviousPage: ['上一页', 'Previous page'],
  deviceNextPage: ['下一页', 'Next page'],
  deviceFailure: ['运行端连接失败或权限已变化，请刷新后重试。', 'Connection or permissions changed. Refresh and try again.'],
  deviceUnknownReceipt: ['无法确认是否已送达，请先检查会话。', 'Delivery unconfirmed. Check the chat before retrying.'],
  account: ['墨伴账号', 'Mokrew account'],
  accountSignedOut: ['未登录', 'Signed out'],
  accountLogin: ['登录', 'Sign in'],
  accountContinue: ['前往官网登录或注册', 'Sign in or register on the website'],
  accountTerms: ['账号服务协议', 'Account Service Agreement'],
  accountPrivacy: ['隐私政策', 'Privacy Policy'],
  accountPolicyRequired: ['请重新登录，在官网确认最新的账号服务协议和隐私政策。', 'Sign in again to review the current Account Service Agreement and Privacy Policy.'],
  accountWaiting: ['等待网页确认', 'Waiting for website approval'],
  accountOpenApproval: ['打开授权网页', 'Open authorization page'],
  accountCopyLink: ['复制授权链接', 'Copy authorization link'],
  accountLinkCopied: ['已复制授权链接', 'Authorization link copied'],
  accountCode: ['授权码', 'Authorization code'],
  accountEmailPassword: ['邮箱 + 密码', 'Email and password'],
  accountForgotPassword: ['忘记密码？', 'Forgot password?'],
  accountEmailCode: ['邮箱验证码', 'Email code'],
  accountSmsCode: ['短信验证码', 'SMS code'],
  accountCheckCode: ['请在官网确认协议、核对授权码并授权登录。', 'Review the policies, match the code and approve sign-in on the website.'],
  accountCancel: ['取消授权', 'Cancel authorization'],
  accountManage: ['管理账号', 'Manage account'],
  accountSecurity: ['密码与安全', 'Password & security'],
  accountLogout: ['退出登录', 'Sign out'],
  accountOffline: ['账号暂时离线', 'Account temporarily offline'],
  accountUnavailable: ['目前无法连接墨伴官网，请稍后重试。', 'Unable to reach the Mokrew website. Try again shortly.'],
  accountDenied: ['已拒绝登录授权。', 'Sign-in authorization was declined.'],
  accountExpired: ['授权已过期，请重新登录。', 'Authorization expired. Sign in again.'],
  accountCancelled: ['登录授权已取消。', 'Sign-in was canceled.'],
  accountCredentials: ['无法访问账号凭据，请检查数据目录权限。', 'Unable to access your account credential. Check data directory permissions.'],
  accountRevocation: ['本机已退出。可在官网的「登录与安全」撤销这台设备的授权。', 'Signed out on this device. Revoke its authorization in Sign-in and security on the website.'],
  pageMenu: ['页面', 'Pages'], inputDetails: ['输入详情', 'Input details'],
  navigationFocus: ['F6 焦点 · F10 操作 · +/- 翻页 · : 命令', 'F6 focus · F10 actions · +/- page · : commands'],
  editingQueued: ['Enter 保存 · Esc 取消 · F10 更多', 'Enter save · Esc cancel · F10 more'],
  editingDuringTurn: ['Enter {action} · F3 切换或停止 · F8 补充 · F9 队列 · Ctrl+J 换行', 'Enter {action} · F3 mode or stop · F8 add to turn · F9 queue · Ctrl+J newline'],
  editingEmptyTurn: ['F3 本轮操作 · F9 队列 · Ctrl+J 换行', 'F3 turn actions · F9 queue · Ctrl+J newline'],
  editingInput: ['Enter 发送 · Shift+Enter 或 Ctrl+J 换行 · Esc 返回', 'Enter send · Shift+Enter or Ctrl+J newline · Esc return'],
  tuiHomeOptions: ['工作区与系统提示词', 'Workspace and system prompt'],
  tuiPromptUnavailable: ['系统提示词不可用', 'System prompt unavailable'],
  tuiPromptLanguageUnavailable: ['当前语言不可用', 'Unavailable in this language'],
  tuiSessionInstructions: ['会话指令', 'Session instructions'],
  tuiRemoveReferences: ['移除已选引用', 'Remove selected references'],
  tuiReferenceKeys: ['/ 技能 · @ 文件 · @@ 目录', '/ skill · @ file · @@ folder'],
  tuiSessionProvider: ['会话提供商', 'Chat provider'],
  tuiSwitch: ['切换会话', 'Switch chat'],
  tuiEditLast: ['编辑上一条消息', 'Edit last message'],
  tuiCancelEdit: ['取消编辑上一条消息', 'Cancel message edit'],
  tuiDraftExists: ['草稿已保留，请先发送或清空', 'Send or clear the current draft first'],
  tuiCopyUser: ['用户消息', 'User message'], tuiCopyReply: ['模型回复', 'Assistant reply'],
  tuiCopyCode: ['代码块', 'Code block'],
  tuiCopyRequested: ['已请求终端复制，需支持 OSC 52', 'Copy requested (requires OSC 52)'],
  tuiNoProvider: ['配置模型提供商', 'Configure providers'],
  tuiQueue: ['查看队列', 'View queue'],
  tuiArchiveRead: ['查看记录', 'Read history'],
  tuiRuntime: ['运行端状态', 'Runtime status'],
  tuiToolInput: ['工具等待输入', 'Tool input required'],
  tuiCommands: ['命令面板', 'Command palette'], quitTui: ['退出 TUI', 'Quit TUI'],
  tuiCommandKeys: ['↑↓ 选择 · Tab 补全 · Enter 执行 · Esc 关闭', '↑↓ select · Tab complete · Enter run · Esc close'],
  tuiCommandPlaceholder: ['输入命令', 'Type a command'],
  tuiCommandCandidates: ['可用命令', 'Available commands'],
  tuiCommandNoMatch: ['没有匹配的命令', 'No matching commands'],
  tuiCommandHosts: ['SSH 主机', 'SSH hosts'],
  tuiCommandHostInput: ['输入 SSH 主机名', 'Enter an SSH host'],
  tuiFieldKeys: ['Enter 确认 · Esc 返回', 'Enter to accept · Esc to return'],
  tuiApprovalKeys: ['Tab 选择 · Enter 确认 · Esc 会话树', 'Tab select · Enter confirm · Esc session tree'],
  askUser: ['AI 提问', 'Questions'], questionWaiting: ['可回答', 'Optional'],
  questionAnswered: ['已回答', 'Answered'], questionSubmit: ['提交回答', 'Submit answers'],
  questionNext: ['下一题', 'Next'], questionPrevious: ['上一题', 'Back'],
  questionSingle: ['单选', 'Choose one'], questionMultiple: ['多选', 'Select all that apply'],
  questionText: ['自由回答', 'Free response'], questionCustom: ['其他', 'Other'],
  questionPlaceholder: ['输入你的回答…', 'Type your answer…'], questionRecommended: ['推荐', 'Recommended'],
  questionSkip: ['跳过', 'Skip'], questionSkipBatch: ['跳过整组', 'Skip group'], questionSkipItem: ['跳过此题', 'Skip question'],
  questionSkipped: ['已跳过', 'Skipped'], questionUndo: ['撤销跳过', 'Undo skip'],
  questionGroup: ['第 {n}/{total} 组', 'Group {n}/{total}'], questionNumber: ['第 {n}/{total} 题', 'Question {n}/{total}'],
  questionPrevBatch: ['上一组', 'Previous group'], questionNextBatch: ['下一组', 'Next group'],
  questionOptional: ['可选回答，任务会继续执行', 'Optional. Work continues independently.'],
  tuiQuestionKeys: ['Tab 选择 · Enter 确认 · Esc 收起', 'Tab select · Enter confirm · Esc close'],
  tuiUnknownCommand: ['找不到这条命令，按 Tab 补全', 'Unknown command. Press Tab to complete.'],
  tuiExitImpact: ['退出会中断运行中的任务，并断开其他客户端', 'Quitting interrupts running tasks and disconnects other clients'],
  stopRuntimeAndQuit: ['停止运行端并退出', 'Stop runtime and quit'],
  choosePage: ['选择页码', 'Choose page'], generatingReply: ['正在生成回复', 'Preparing the reply'],
  use: ['使用', 'Use'], moreActions: ['更多操作', 'More actions'], jumpLatest: ['回到最新', 'Jump to latest'],
  session: ['会话', 'Chat'], sessionHome: ['会话首页', 'Chat home'], newSession: ['新建会话', 'New chat'],
  more: ['更多', 'More'], workspace: ['工作区', 'Workspace'],
  connected: ['运行端已连接', 'Runtime connected'], disconnected: ['运行端连接中断', 'Runtime disconnected'],
  runtimeConnection: ['运行端', 'Runtime'], runtimeAddress: ['访问地址', 'Address'],
  managementRuntime: ['查看运行端地址和启停状态', 'View the runtime address and lifecycle'],
  runtimeDesktopOwned: ['随桌面退出', 'Stops when the desktop closes'],
  runtimeTuiOwned: ['随 TUI 退出', 'Stops when the owning TUI exits'],
  runtimePersistent: ['常驻', 'Persistent'],
  copyRuntimeLink: ['复制访问地址', 'Copy address'],
  runtimeLocal: ['本机', 'Local'], runtimeLocalService: ['本机服务', 'Local service'],
  runtimeRemote: ['远程 · {host}', 'Remote · {host}'], runtimeRemoteOffline: ['远程 · {host} · 已断线', 'Remote · {host} · Disconnected'],
  sshHost: ['SSH 主机', 'SSH host'], sshHostHint: ['主机别名或 user@host', 'Host alias or user@host'],
  sshConnecting: ['正在连接 {host}…', 'Connecting to {host}…'],
  sshUnavailable: ['当前环境缺少 SSH 客户端，远程连接不可用', 'SSH client unavailable in this environment'],
  sshConnect: ['连接 SSH 主机', 'Connect to an SSH host'], sshDisconnect: ['断开连接', 'Disconnect'],
  draftRecoveryFailed: ['无法读写本机草稿备份', 'Could not access the local draft backup'],
  reconnecting: ['运行端连接中断，正在重连…', 'Connection lost. Reconnecting…'],
  sshReconnect: ['重连', 'Reconnect'],
  sshTrust: ['信任并继续', 'Trust and continue'], sshVerify: ['SSH 验证', 'SSH verification'],
  sshAnswer: ['验证输入', 'Verification response'],
  connect: ['连接', 'Connect'], token: ['连接凭据', 'Connection key'], close: ['关闭', 'Close'],
  awaitingConnection: ['待连接', 'Awaiting connection'], connecting: ['正在连接', 'Connecting'],
  connectionFailed: ['连接失败：{reason}', 'Connection failed: {reason}'],
  addWorkspace: ['添加工作区', 'Add workspace'], path: ['运行端目录', 'Runtime directory'],
  pickerWorkspace: ['选择工作区目录', 'Choose a workspace folder'],
  pickerFile: ['选择文件', 'Choose a file'], pickerAttachments: ['选择引用文件', 'Choose files to reference'],
  pickerFolderAccept: ['选择此目录', 'Choose folder'],
  pickerAddAttachments: ['添加引用', 'Add references'],
  pickerParent: ['上级目录', 'Parent folder'], pickerPath: ['运行端路径', 'Runtime path'], pickerGo: ['前往路径', 'Go to path'],
  pickerLocations: ['快捷位置', 'Shortcuts'], pickerWorkspaces: ['工作区', 'Workspaces'], pickerContents: ['目录内容', 'Folder contents'],
  pickerHome: ['用户目录', 'Home'], pickerDesktop: ['桌面', 'Desktop'], pickerDocuments: ['文档', 'Documents'],
  pickerDownloads: ['下载', 'Downloads'], pickerDrive: ['文件系统', 'Filesystem'], pickerFilename: ['文件名', 'File name'],
  pickerNeedsFolder: ['请选择目录', 'Choose a folder'], pickerLoading: ['正在加载目录…', 'Loading folder…'],
  pdfExternalXrefTitle: ['选择 PDF 交叉引用文件 {file}', 'Choose PDF cross-reference file {file}'],
  pdfExternalXrefExpected: ['请选择文件名为 {file} 的文件，注意大小写。', 'Choose the file named {file}, matching its capitalization.'],
  pdfExternalXrefDesktopOnly: ['请在本机桌面应用中打开本地 PDF，然后选择交叉引用文件 {file}。',
    'Open a local copy of the PDF in the desktop app, then choose the cross-reference file {file}.'],
  pdfExternalXrefEncrypted: ['暂不支持打开依赖外置交叉引用文件的加密 PDF。',
    'An encrypted PDF that uses an external cross-reference file cannot be opened yet.'],
  pdfExternalXrefUnavailable: ['无法使用已选文件 {file} 读取 PDF 的交叉引用。', 'The selected file {file} could not supply the PDF cross-reference.'],
  pickerEmpty: ['此目录为空', 'This folder is empty'], pickerSelected: ['已选择 {count} 个文件', '{count} files selected'],
  pickerResize: ['调整选择窗口大小', 'Resize path picker'],
  unassignedWorkspace: ['未关联工作区', 'No workspace'],
  useToolWorkspace: ['设为工具工作区', 'Use workspace for tools'], removeWorkspace: ['删除工作区', 'Remove workspace'],
  name: ['名称', 'Name'], open: ['打开', 'Open'], copy: ['复制', 'Copy'], rename: ['重命名', 'Rename'],
  stop: ['停止', 'Stop'], archive: ['归档', 'Archive'], restore: ['还原', 'Restore'], delete: ['永久删除', 'Delete permanently'],
  enterSession: ['进入', 'Open chat'], archiveEmpty: ['暂无归档会话', 'No archived chats'],
  archiveDelete: ['删除', 'Delete'], restoreArchivedSession: ['还原「{name}」？', 'Restore “{name}”?'],
  deleteArchivedSession: ['永久删除「{name}」？', 'Permanently delete “{name}”?'],
  edit: ['编辑', 'Edit'], read: ['只读', 'Read only'], save: ['保存', 'Save'], saveAs: ['另存为', 'Save as'],
  switchToEdit: ['只读 · 点击编辑', 'Read only · Click to edit'],
  switchToRead: ['编辑中 · 点击切换到只读', 'Editing · Click for read only'],
  discard: ['放弃', 'Discard'], cancel: ['取消', 'Cancel'], confirm: ['确认', 'Confirm'], send: ['发送', 'Send'],
  queueShort: ['排队', 'Queue'], queuePaused: ['队列已暂停', 'Queue paused'], queueNext: ['下一条', 'Next'],
  pendingSteer: ['待并入', 'Pending'], notDelivered: ['未送达', 'Undelivered'], queuePeer: ['协作或提问', 'Collaboration or question'],
  pauseQueue: ['暂停队列', 'Pause queue'], resumeQueue: ['继续队列', 'Resume queue'], queueWithdraw: ['撤回到草稿', 'Return to draft'],
  clearQueue: ['清空排队', 'Clear queue'], clearQueueConfirm: ['确认清空普通排队消息？', 'Clear all queued user messages?'],
  queueRecover: ['重新排队', 'Requeue'], queueEmpty: ['没有待处理的消息', 'No pending messages'],
  queueFirst: ['移至最前', 'Move to front'], queueUp: ['上移', 'Move up'], queueDown: ['下移', 'Move down'],
  queueEdit: ['编辑排队消息 {id}', 'Editing queued message {id}'], saveQueueEdit: ['保存修改', 'Save changes'],
  queueConflict: ['请先结束当前编辑或确认上次发送', 'Finish editing or confirm your previous send first'],
  queueStale: ['原消息已变化，已保留修改内容', 'The message changed. Your changes were kept.'],
  queueSaved: ['已保存修改', 'Changes saved'], queueDraft: ['保留为草稿', 'Keep as draft'],
  queueRemove: ['移除消息', 'Remove message'], queueDetails: ['查看完整消息', 'View full message'],
  queueStop: ['停止本轮', 'Stop turn'], queueStopPending: ['停止本轮并暂停后续排队', 'Stop turn and pause queue'],
  queueSteer: ['补充本轮', 'Add to turn'], queuePrompt: ['补充本轮，或安排下一项任务…', 'Add to this turn or queue a task…'],
  moreReferences: ['查看全部 {count} 项引用', 'View all {count} references'],
  invalidReference: ['引用已失效，请移除或重新选择', 'Reference unavailable. Remove or reselect it.'],
  queueMessage: ['排队发送', 'Queue'], sending: ['正在发送', 'Sending'], stopping: ['正在停止', 'Stopping'],
  turnStopped: ['已停止', 'Stopped'], turnFailed: ['本轮失败', 'Turn failed'],
  turnConfigError: ['本轮失败 · 请检查模型配置或额度', 'Failed · Check the model configuration or quota'],
  turnNetworkError: ['本轮失败 · 模型连接中断', 'Failed · Model connection interrupted'],
  turnTimedOut: ['本轮失败 · 模型请求超时', 'Failed · Model request timed out'],
  turnRateLimit: ['本轮失败 · 模型服务限流', 'Failed · Rate limit reached'],
  turnServiceError: ['本轮失败 · 模型服务请求失败', 'Failed · Model service request failed'],
  turnPromptError: ['本轮失败 · 请检查系统提示词', 'Failed · Check the system prompt'],
  turnUncertain: ['工具操作结果无法确认，请先核对实际结果', 'Tool outcome unknown. Check for side effects before trying again.'],
  retrySend: ['重试发送', 'Retry sending'], sendFailed: ['发送未确认，草稿已保留', 'Send not confirmed. Draft kept.'],
  directive: ['指令', 'Instruction'], goal: ['目标', 'Goal'], goalCheck: ['目标检查', 'Goal check'],
  cancelGoalMark: ['取消目标', 'Cancel goal'],
  cancelGoalMarkHint: ['将当前输入改回普通消息，保留正文和引用。', 'Switch back to a regular message and keep the text and references.'],
  goalPlaceholder: ['描述你想达成的目标…', 'Describe what you want to achieve…'],
  goalExisting: ['当前会话已有目标', 'This conversation already has a goal'],
  goalConflict: ['当前会话已有目标，已保留输入内容。', 'A goal already exists. Your input has been kept.'],
  goalQueued: ['等待执行', 'Queued'], goalView: ['查看目标', 'View goal'], goalEdit: ['编辑目标', 'Edit goal'],
  goalChanged: ['目标已更新，请取消后重新编辑。', 'Goal updated. Cancel and reopen to edit the latest version.'],
  goalSaveRun: ['保存并执行', 'Save and run'], goalClearQueued: ['清除等待执行的目标？', 'Clear the queued goal?'],
  goalContinuation: ['自动续跑', 'Auto-continue'], goalChecking: ['检查中', 'Checking'],
  goalRunning: ['执行中', 'Working'], goalPaused: ['已暂停', 'Paused'],
  goalComplete: ['已完成', 'Complete'], goalBlocked: ['已阻塞', 'Blocked'], goalPartial: ['部分完成', 'Partially complete'],
  goalSkipped: ['已跳过', 'Skipped'], goalSkippedCount: ['已跳过 {count} 项', 'Skipped {count}'],
  goalGap: ['未完成', 'Incomplete'], goalEvidence: ['证据', 'Evidence'], goalGaps: ['差距', 'Gaps'],
  goalNotes: ['备注', 'Notes'],
  goalCheckFailed: ['检查失败', 'Check failed'], goalCheckStopped: ['检查已取消', 'Check cancelled'],
  goalRunFailed: ['执行失败', 'Run failed'],
  goalRetryCheck: ['重新检查', 'Retry check'], goalRetry: ['重新尝试', 'Retry'],
  goalPauseShort: ['暂停', 'Pause'], goalResumeShort: ['继续', 'Resume'], goalMore: ['更多目标操作', 'Goal options'],
  goalCopy: ['复制目标', 'Copy goal'], goalClearPrompt: ['清除目标？历史记录会保留。', 'Clear the goal? History will be kept.'],
  goalClearRunning: ['清除目标并停止当前任务？历史记录会保留。', 'Clear the goal and stop work? History will be kept.'],
  goalAudit: ['检查记录', 'Check log'], goalDetails: ['返回详情', 'Back to details'], goalReadTurn: ['读取会话轮次', 'Read conversation turn'],
  goalCheckUnavailable: ['本轮检查未能得出结论，可以重新检查。', 'No verdict was returned. You can retry the check.'],
  goalCheckingNow: ['正在核对本轮结果和目标要求。', 'Verifying this turn against the goal.'],
  goalNoLog: ['本轮没有其他检查记录。', 'No additional check records for this turn.'],
  goalPause: ['暂停目标', 'Pause goal'], goalResume: ['继续目标', 'Resume goal'], goalClear: ['清除目标', 'Clear goal'],
  resumeGeneration: ['继续生成', 'Resume generation'],
  previousDraftAccepted: ['上一条消息已送达，当前草稿已保留。', 'The earlier message was delivered. This draft was kept.'],
  sendReplacement: ['替换并发送', 'Replace and send'], turnActions: ['当前轮操作', 'Turn actions'],
  steer: ['补充发送', 'Add to turn'], attach: ['引用', 'References'], chooseModel: ['选择模型', 'Choose model'],
  removeAttachment: ['移除引用 {name}', 'Remove reference {name}'], addToConversation: ['添加到会话', 'Add to conversation'],
  referenceFiles: ['引用文件', 'Reference files'], referenceDirectory: ['引用目录', 'Reference a folder'],
  referenceWorkspaceScope: ['工作区内', 'In workspace'], referenceGlobalScope: ['全局', 'Global'],
  referenceSearching: ['正在匹配…', 'Finding matches…'], referenceSearchFailed: ['无法匹配引用', 'Unable to find references'],
  referenceLimited: ['搜索已达上限，可缩小路径范围', 'Search limit reached. Type a more specific path.'],
  chooseSkillReference: ['使用技能', 'Use skill'], searchSkillReferences: ['搜索技能', 'Search skills'],
  referenceSelectOnRuntime: ['请通过引用菜单选择当前运行端的文件。', 'Use the reference menu to select files on the active runtime.'],
  referenceChanged: ['引用位置已变化，已保留当时选中的内容', 'The source changed. The original selection is preserved.'],
  referenceNeedsSelection: ['引用位置已变化，请重新选择。', 'The source changed. Select the reference again.'],
  openCurrentFile: ['打开当前文件', 'Open current file'],
  messageInput: ['输入消息', 'Write a message'], configureModel: ['配置模型', 'Configure model'],
  permissionMode: ['会话权限', 'Chat permissions'], permissionReadOnly: ['只读', 'Read only'],
  permissionApproval: ['授权', 'Approval'], permissionFull: ['完全', 'Full access'],
  approvalRequired: ['请求授权', 'Approval required'], approvalWaiting: ['等待授权', 'Waiting for approval'],
  approvalOnceRequired: ['请求单次授权', 'One-time approval required'], approvalAllowOnce: ['仅允许本次', 'Allow once'],
  approvalAsk: ['允许执行「{action}」吗？', 'Allow this action — {action}?'],
  approvalCreate: ['允许创建「{name}」吗？', 'Allow creating “{name}”?'],
  approvalWrite: ['允许写入「{name}」吗？', 'Allow writing to “{name}”?'],
  approvalCommand: ['允许运行这条命令吗？', 'Allow this command?'],
  approvalStop: ['停止「{name}」正在执行的任务吗？', 'Stop the current task in “{name}”?'],
  approvalStopInfo: ['只停止指定轮次。已完成的操作会保留，授权不会延续到下一轮。', 'Only the selected turn will stop. Completed actions are kept. This grant does not apply to later turns.'],
  approvalKeepRunning: ['保持运行', 'Keep running'], confirmStopAction: ['停止本轮', 'Stop this turn'],
  approvalThisTurn: ['指定轮次', 'Selected turn'], approvalNoRule: ['不保存授权规则', 'No rule will be saved'],
  approvalOnlyFile: ['仅此文件', 'This file only'], approvalFiles: ['所列文件', 'Listed files'],
  approvalAdjust: ['调整授权范围', 'Adjust permissions'],
  approvalWorkspaceName: ['工作区「{name}」', 'Workspace “{name}”'],
  approvalAllChats: ['「{name}」下的所有会话', 'All chats in “{name}”'],
  approvalRuleHint: ['{who}可用此工具重复执行这项操作，无需再次授权。', '{who} can repeat this action on the listed targets with this tool without asking again.'],
  approvalDirectoryHint: ['{who}可直接用此工具操作下列目录及其子目录中的文件。', '{who} can use this tool on files in these directories and their subdirectories without asking again.'],
  approvalCapabilityHint: ['{who}将获得以上操作权限。', '{who} will have the permissions listed above.'],
  approvalStopHint: ['{who}可以停止此会话的指定轮次。', '{who} can stop the selected turn of the target chat.'],
  approvalConnect: ['连接「{name}」应用吗？', 'Connect to “{name}”?'],
  approvalConnectTerminal: ['连接终端', 'Connect terminal'],
  approvalTerminalScope: ['本运行端的所有会话共享连接。每个 Agent 只能操作自己会话的终端，打开窗口和执行命令仍遵循会话权限。', 'All chats on this runtime share the connection. Agents can only use terminals in their own chat. Chat permissions still apply to opening windows and running commands.'],
  approvalDisconnectHint: ['可在管理中心断开', 'Disconnect in Management'],
  approvalGranted: ['已授权', 'Approved'], approvalDenied: ['已拒绝', 'Declined'],
  approvalTarget: ['授权对象', 'Target'], approvalScope: ['适用范围', 'Applies to'],
  approvalTargetFile: ['文件', 'File'], approvalTargetDirectory: ['所在目录', 'Containing directory'],
  approvalDirectoryOnly: ['目录', 'Directory'],
  approvalTargetOperation: ['此操作', 'This operation'], approvalScopeSession: ['当前会话', 'This chat'],
  approvalScopeWorkspace: ['工作区', 'Workspace'], approvalAllow: ['允许并记住', 'Allow and remember'],
  approvalReject: ['拒绝', 'Decline'], approvalCommandDetails: ['查看操作参数', 'View operation details'],
  approvalSwitchToResolve: ['当前会话正在等待授权', 'This chat is waiting for approval'],
  approvalFocusWindow: ['切换前台窗口', 'Focus window'], approvalDesktopInput: ['操作桌面键鼠', 'Control the desktop'],
  approvalComputerWindow: ['授权桌面控制', 'Allow desktop control'],
  approvalBrowserTab: ['操作此浏览器标签页', 'Control this browser tab'],
  approvalClosedTab: ['标签页已关闭', 'Tab closed'],
  approvalComputerWindowHelp: ['允许在所列桌面范围内操作。切换授权目标或重启运行端后，需要重新授权。', 'Allow desktop actions on the listed target. Changing the target or restarting the runtime requires a new grant.'],
  approvalBrowserTabHelp: ['允许在此标签页导航、点击、输入和上传下载。关闭后打开的新标签页需要单独授权。', 'Allow navigation, clicks, typing, uploads, and downloads in this tab. A newly opened tab needs its own grant.'],
  browserAction: ['操作网页', 'Interact with webpage'],
  settings: ['设置', 'Settings'], dark: ['深色', 'Dark'], light: ['浅色', 'Light'],
  system: ['跟随系统', 'System'],
  setupProgress: ['初始设置 · {step} / {total}', 'Setup · {step} / {total}'],
  setupNext: ['下一步', 'Next'], setupBack: ['上一步', 'Back'], setupSkip: ['跳过', 'Skip'],
  setupFinish: ['进入工作台', 'Open workbench'],
  setupLanguage: ['选择界面语言', 'Choose your language'],
  setupLanguageHint: ['选择后立即预览。之后可以在「设置」中更改。', 'Preview your choice now. You can change it later in Settings.'],
  setupAccountStep: ['账号', 'Account'],
  setupAccountHint: ['在浏览器中登录或注册，也可以稍后在账号菜单中登录。', 'Sign in or register in your browser, or sign in later from the account menu.'],
  setupLogin: ['前往官网确认并登录或注册', 'Review and sign in or register on the website'],
  setupTheme: ['选择外观', 'Choose your theme'],
  setupThemeHint: ['选择喜欢的配色，或让墨伴随系统切换深浅模式。', 'Pick a look or let Mokrew follow your system appearance.'],
  setupModel: ['配置模型', 'Set up a model'],
  setupModelHint: ['选择对话使用的模型。也可以稍后在「设置」中添加提供商。', 'Choose a model for chats or add a provider later in Settings.'],
  setupProvider: ['模型提供商', 'Model provider'],
  defaultWorkspace: ['默认工作区', 'Default workspace'],
  setupWorkspace: ['选择默认工作区', 'Choose your default workspace'],
  setupWorkspaceHint: ['在工作区内新建的会话归该工作区。只有未指定工作区时，才使用默认工作区。', 'Chats belong to the workspace where you create them. The default applies only when no workspace is specified.'],
  setupFolder: ['更改文件夹', 'Change folder'],
  setupDefaultFolder: ['默认文件夹', 'Default folder'],
  settingsCategory: ['设置分类', 'Settings categories'], appearance: ['外观', 'Appearance'],
  tools: ['工具', 'Tools'],
  theme: ['主题', 'Theme'], dockSwitch: ['切换 Dock', 'Switch Dock'],
  restoreDefaultLayout: ['恢复默认布局', 'Restore default layout'], maximize: ['最大化', 'Maximize'], fold: ['折叠', 'Fold'],
  dockNumber: ['Dock {number}', 'Dock {number}'], moveToDock: ['移动到 Dock', 'Move to Dock'],
  showWorkbenchWindow: ['从左侧栏打开窗口', 'Open a window from the activity bar'],
  restoreDockSize: ['取消最大化', 'Exit maximized Dock'],
  left: ['向左拆分', 'Split left'], right: ['向右拆分', 'Split right'], up: ['向上拆分', 'Split up'], down: ['向下拆分', 'Split down'],
  queued: ['排队消息', 'Queued messages'], running: ['运行中', 'Running'],
  received: ['待送入模型', 'Waiting to be included'], included: ['已纳入当前轮', 'Included in current turn'],
  latest: ['回到最新', 'Jump to latest'],
  model: ['模型', 'Model'], defaultThinking: ['服务默认值', 'Provider default'], context: ['上下文用量', 'Context usage'],
  files: ['文件', 'Files'], search: ['搜索', 'Search'], terminal: ['终端', 'Terminal'], browser: ['浏览器', 'Browser'],
  newTerminal: ['新建终端', 'New terminal'],
  terminalWindow: ['独立终端窗口', 'Terminal window'], terminalDock: ['移回侧栏终端', 'Move terminal back to dock'],
  terminalWindowHint: ['此终端在独立窗口中显示', 'This terminal is displayed in a separate window'],
  terminalWindowBlocked: ['浏览器拦截了终端窗口，请从终端侧栏点击打开。', 'The browser blocked the terminal window. Open it from the terminal dock.'],
  externalTerminals: ['外部终端', 'External terminals'],
  managementExternalTerminals: ['管理 Agent 与系统终端的连接', 'Manage the agent’s connection to the system terminal'],
  noExternalTerminal: ['当前运行端没有可接入的外部终端', 'No supported external terminal on this runtime'],
  externalTerminalConfirm: ['确认连接 {name}', 'Connect to {name}'],
  externalTerminalScope: ['连接对本运行端的所有会话有效，可在管理中心断开。Agent 只能操作各自会话的终端，打开窗口和执行命令仍遵循会话权限。',
    'This connection applies to all chats on this runtime. Disconnect in Management. Agents can only use terminals in their own chat. Chat permissions still apply to opening windows and running commands.'],
  externalTerminalDetachHint: ['在终端按 Ctrl+] 只断开当前窗口。下方按钮会断开所有窗口。两种方式都会保留 Shell 和运行中的任务，可让 Agent 重新接入。',
    'Press Ctrl+] in a terminal to detach one window. Disconnecting here detaches all windows. Shells and tasks keep running. After reconnecting, ask the agent to reattach the shells.'],
  externalTerminalResumeHint: ['原有 Shell 和任务仍可运行。连接原应用后，可让 Agent 重新接入。',
    'Existing shells and tasks can keep running. Reconnect the same app and ask the agent to reattach.'],
  externalTerminalCounts: ['窗口已接入 {attached} · 未接入 {detached} · 任务运行中 {running} · Shell 已退出 {exited}',
    'Attached {attached} · Detached {detached} · Running tasks {running} · Exited shells {exited}'],
  terminalAttached: ['窗口已接入', 'Window attached'], terminalDetached: ['窗口未接入', 'Window detached'],
  terminalShellExited: ['Shell 已退出', 'Shell exited'], terminalClosed: ['终端已关闭', 'Terminal closed'],
  terminalBusy: ['使用中', 'Busy'], terminalStarting: ['Shell 启动中', 'Shell starting'],
  noTerminals: ['此会话还没有终端', 'No terminals in this chat'],
  terminalTab: ['终端 {number}', 'Terminal {number}'],
  terminalExited: ['已退出（{code}）', 'Exited ({code})'],
  template: ['模板', 'Templates'], skills: ['技能', 'Skills'], provider: ['连接配置', 'Providers'],
  bundledPrompts: ['内置 · 只读', 'Built in · Read only'], customPrompts: ['自定义', 'Custom'],
  promptDirectoryName: ['目录名', 'Directory name'],
  unknownPromptLanguage: ['未识别', 'Unrecognized'], addPromptLanguage: ['添加语言版本', 'Add language version'],
  duplicatePromptLanguage: ['请输入尚未添加的语言标识', 'Enter a language tag that has not been added'],
  templateVariables: ['模板变量', 'Template variables'],
  templateVariableExample: ['示例 {value}', 'Example {value}'],
  templateConditional: ['条件分支', 'Conditional sections'],
  toolCatalog: ['会话工具', 'Chat tools'], managementToolCatalog: ['查看会话实际提供给模型的工具', 'Inspect the tools available to the model'],
  noGlobalSkills: ['暂无全局技能', 'No global skills'], loadingSkills: ['正在读取技能…', 'Loading skills…'],
  fileChangedOnDisk: ['磁盘上的文件已变更，草稿已保留', 'File changed on disk. Draft kept.'],
  fileMissingOnDisk: ['磁盘上的文件已移除或移动', 'File removed or moved on disk'],
  skillFiles: ['技能资料', 'Skill files'],
  addProvider: ['添加模型连接', 'Add model provider'], addMcpServer: ['添加 MCP 服务', 'Add MCP server'],
  modelCount: ['{count} 个模型', 'Models: {count}'],
  none: ['无', 'None'], reload: ['刷新', 'Refresh'], download: ['导出', 'Export'], undo: ['撤销', 'Undo'], redo: ['重做', 'Redo'],
  url: ['网址', 'URL'], downloadLink: ['下载链接', 'Download link'],
  externalBrowsers: ['外部浏览器', 'External browsers'], managementExternalBrowsers: ['连接并授权外部浏览器', 'Connect and authorize external browsers'],
  computerUse: ['桌面操作', 'Computer use'],
  managementComputerUse: ['查看运行端桌面能力和系统权限', 'Check desktop capabilities and system permissions on the runtime host'],
  computerUseModes: ['只读会话可查看截图、窗口和控件。完全会话也可以切换前台窗口与使用鼠标键盘。截图会交给当前会话使用的模型。', 'Read-only chats can view screenshots, windows, and controls. Full-access chats can also focus windows and use the mouse and keyboard. Screenshots are sent to the current chat model.'],
  computerCapture: ['屏幕截图', 'Screen capture'], computerInput: ['鼠标和键盘', 'Mouse and keyboard'],
  computerWindows: ['窗口列表', 'Window list'], computerAccessibility: ['控件识别', 'Accessibility inspection'],
  computerAvailable: ['可用', 'Available'], computerUnavailable: ['不可用', 'Unavailable'],
  computerAllowCapture: ['设置屏幕录制', 'Screen recording settings'], computerAllowInput: ['设置辅助功能', 'Accessibility settings'],
  computerMacPermissions: ['在 macOS 系统设置授权后刷新状态。系统要求重启时，请退出并重新打开 mokrew。', 'Refresh after granting access in macOS System Settings. Quit and reopen mokrew if macOS requests a restart.'],
  computerWaylandPermissions: ['在系统弹窗中选择要共享的显示器。', 'Choose the display to share in the system prompt.'],
  computerShareDisplay: ['共享显示器', 'Share display'],
  computerShareInput: ['共享显示器和输入', 'Share display and input'],
  computerStopSharing: ['停止共享', 'Stop sharing'],
  computerChecking: ['正在检查运行端桌面…', 'Checking the runtime desktop…'],
  externalBrowserSetup: ['在运行端用 {browser} {version} 或更新版本打开下面的地址，启用远程调试。点击连接后，在浏览器弹窗中选择允许。', 'Open the address below in {browser} {version} or later on the runtime machine and enable remote debugging. Click Connect, then confirm in the browser.'],
  externalBrowserSetupAddress: ['浏览器设置地址', 'Browser setup address'],
  externalConnectBrowser: ['连接 {browser}', 'Connect to {browser}'],
  externalConnected: ['已连接', 'Connected'], externalDisconnected: ['未连接', 'Disconnected'],
  externalAwaitingApproval: ['等待浏览器授权…', 'Waiting for browser approval…'],
  externalReconnect: ['重连', 'Reconnect'], externalDisconnect: ['断开连接', 'Disconnect'],
  externalManualAddress: ['手动调试地址', 'Manual debugging address'],
  externalDebugAddress: ['运行端调试地址', 'Runtime debugging address'],
  externalUnavailable: ['无可接入浏览器', 'No available browser'],
  externalExtensionConnected: ['扩展和调试均已连接', 'Extension and debugging connected'],
  externalExtensionInstall: ['准备本地 Chrome 扩展', 'Prepare local Chrome extension'],
  externalExtensionPath: ['本地扩展目录', 'Local extension directory'],
  externalExtensionLoad: ['在 Chrome 的扩展程序页开启开发者模式，选择「加载已解压的扩展程序」，再选择这个目录。', 'Enable developer mode on Chrome’s Extensions page, choose Load unpacked, and select this directory.'],
  browserBack: ['后退', 'Back'], browserForward: ['前进', 'Forward'], browserNewTab: ['新建标签页', 'New tab'],
  browserEmptyTab: ['新标签页', 'New Tab'], browserTabs: ['浏览器标签页', 'Browser tabs'],
  browserAddress: ['输入网址或搜索', 'Enter an address or search'], browserPageActions: ['网页工具', 'Page tools'],
  browserSearchEngine: ['默认搜索引擎', 'Default search engine'], browserSearchWith: ['使用 {engine} 搜索', 'Search with {engine}'],
  browserSearchEngineScope: ['内置浏览器和网页搜索共用此设置。外部浏览器使用自己的设置。',
    'The built-in browser and web search share this setting. External browsers use their own settings.'],
  mcpServer: ['MCP 服务', 'MCP server'], protocolVersion: ['协议版本', 'Protocol version'],
  dockRatio: ['新区域比例（%）', 'New Dock size (%)'], dockResize: ['调整分隔线', 'Resize divider'],
  foldPreview: ['折叠区域', 'Fold Docks'],
  sessionTree: ['会话树', 'Session tree'], language: ['语言', 'Language'], apiUrl: ['API 地址', 'API URL'],
  protocol: ['协议', 'Protocol'], manualModel: ['手填模型 ID', 'Enter model ID'],
  modelId: ['模型 ID', 'Model ID'], purpose: ['用途', 'Purpose'], systemPrompt: ['系统提示词', 'System prompt'],
  copyPath: ['复制路径', 'Copy path'], createFolder: ['新建目录', 'New folder'],
  unsavedChanges: ['有未保存的改动', 'Unsaved changes'],
  workspaceUnavailable: ['工作区目录不可用', 'Workspace directory unavailable'],
  emptyFolder: ['目录为空', 'Folder is empty'],
  loadComponent: ['载入组件失败 {url}', 'Could not load component {url}'],
  loadEditor: ['编辑器加载失败', 'Could not load editor'], loadTerminal: ['终端组件无法加载', 'Could not load terminal'],
  replaceText: ['替换文字', 'Replace text'], find: ['查找', 'Find'], replaceWith: ['替换为', 'Replace with'],
  insertParagraph: ['插入段落', 'Insert paragraph'], paragraph: ['段落正文', 'Paragraph text'],
  setCell: ['设置单元格', 'Set cell'], cellAddress: ['单元格地址', 'Cell address'], value: ['值', 'Value'],
  addText: ['添加文字', 'Add text'], text: ['文字', 'Text'], nativeCommand: ['原生命令', 'Native command'], commandJson: ['命令 JSON', 'Command JSON'],
  worksheet: ['工作表', 'Worksheet'], slide: ['幻灯片', 'Slide'], page: ['页码', 'Page'],
  previousPage: ['上一页', 'Previous page'], nextPage: ['下一页', 'Next page'],
  continuousPages: ['连续查看', 'Continuous pages'], singlePage: ['单页查看', 'Single page'],
  pageView: ['页面视图', 'Page view'], gridView: ['工作表网格', 'Worksheet grid'],
  printPreview: ['打印预览', 'Print preview'], formulaBar: ['公式栏', 'Formula bar'],
  officeHome: ['开始', 'Home'], officeInsert: ['插入', 'Insert'], officeLayout: ['布局', 'Layout'],
  officeMore: ['更多编辑命令', 'More editing commands'],
  addSlide: ['新建幻灯片', 'New slide'], duplicateSlide: ['复制幻灯片', 'Duplicate slide'],
  slideNavigator: ['幻灯片导航', 'Slide navigator'], slideHidden: ['隐藏的幻灯片', 'Hidden slide'],
  pdfBlankPage: ['插入空白页', 'Insert blank page'], documentLandscape: ['横向纸张', 'Landscape paper'],
  documentPortrait: ['纵向纸张', 'Portrait paper'],
  zoomIn: ['放大', 'Zoom in'], zoomOut: ['缩小', 'Zoom out'], zoomLevel: ['缩放比例', 'Zoom level'],
  fitImage: ['适应窗口', 'Fit to window'], actualSize: ['原始大小', 'Actual size'],
  fitWidth: ['适应宽度', 'Fit width'], fitPage: ['适应整页', 'Fit page'],
  imageLoadFailed: ['图片无法预览', 'Image could not be previewed'],
  playLocalVideo: ['播放本地视频', 'Play local video'],
  localVideoFailed: ['视频无法播放', 'Video could not be played'],
  pdfPageUnavailable: ['PDF 页面无法预览', 'PDF page could not be previewed'],
  retryDocumentPage: ['重试此页', 'Retry this page'],
  unsupportedFileFormat: ['不支持打开该格式', 'This file format cannot be opened'],
  expand: ['展开', 'Expand'], replaceLast: ['重编辑开轮消息', 'Replace the opening message'],
  estimate: ['估算 {count}', 'Estimate {count}'], actualUsage: ['已知用量 {count}', 'Reported usage {count}'],
  inputEstimate: ['估算输入', 'Estimated input'], inputBudget: ['输入预算', 'Input budget'],
  providerInput: ['已知输入用量', 'Reported input usage'], providerTotal: ['已知本轮总用量', 'Reported turn usage'],
  providerUnreported: ['用量未完整报告的请求', 'Requests missing complete usage'],
  goalUsage: ['目标检查用量', 'Goal check usage'],
  thinkingLevel: ['思考档位', 'Thinking effort'], thinkingMode: ['思考模式', 'Thinking mode'], thinkingBudget: ['思考预算', 'Thinking budget'],
  thinkingOptions: ['思考强度', 'Thinking effort'],
  readFile: ['读取文件', 'Read file'], writeFile: ['写入文件', 'Write file'], listFiles: ['列出文件', 'List files'],
  runCommand: ['运行命令', 'Run command'],
  openPage: ['打开网页', 'Open webpage'],
  sessionUnavailable: ['会话不可访问', 'Conversation unavailable'], openDockFirst: ['请先打开 Dock', 'Open a Dock first'],
  resourceUnavailable: ['资源无法打开', 'Could not open resource'], eventConnectionFailed: ['事件订阅失败', 'Could not subscribe to updates'],
  terminalRequired: ['请在交互式终端运行 TUI', 'Run the TUI in an interactive terminal'],
  extensions: ['扩展', 'Extensions'],
  growthDock: ['停靠到工作台', 'Dock in workbench'],
  growthFloat: ['在浮动窗口中打开', 'Open in floating window'],
  growthWindow: ['在独立窗口中打开', 'Open in separate window'],
  growthWindowFallback: ['无法打开独立窗口，已在工作台中浮动显示', 'Separate window unavailable. Opened in a floating window.'],
  growthRemoteView: ['请在扩展所在的主机上打开交互界面。仍可查看会话中的工具结果。', 'Open this interactive view on the host where it is installed. Tool results remain available in the conversation.'],
  growthMissingMount: ['扩展缺少界面入口 mount', 'The extension has no mount function'],
  growthOpenTab: ['在编辑区标签页中打开', 'Open in editor tab'],
  toolGrowthApply: ['安装并启用扩展', 'Install and enable extension'],
  toolGrowthStatus: ['核对扩展状态', 'Check extension status'],
  growthWaitingRestart: ['扩展已保存，重启运行端后继续验证', 'Extension saved. Verification will resume after restart.'],
  growthRestartNow: ['重启以应用扩展', 'Restart to apply extensions'],
  growthReviewUpdates: ['查看扩展更新', 'Review extension updates'],
  aboutMokrew: ['关于 Mokrew', 'About Mokrew'],
  aboutLicensing: ['软件版本、许可与源码、商业授权', 'Version, licenses, source and commercial grants'],
  growthManager: ['Growth 管理', 'Growth manager'],
  managementGrowths: ['安装、启用和切换组件，查看依赖和权限', 'Install and switch components, inspect dependencies and access'],
  manualThinking: ['手填思考设置', 'Enter thinking settings'],
  pending: ['待执行', 'Pending'], completed: ['已完成', 'Complete'], failed: ['未完成', 'Failed'],
  uncertain: ['结果不确定', 'Uncertain result'], selectAll: ['全选', 'Select all'], paste: ['粘贴', 'Paste'], cut: ['剪切', 'Cut'],
  upload: ['上传', 'Upload'], selector: ['表单控件选择器', 'File input selector'],
  createFile: ['新建文件', 'New file'], replaceInFile: ['在该文件中替换', 'Replace in this file'],
  providerId: ['连接 ID', 'Provider ID'], apiKey: ['API Key', 'API key'],
  unknownCommand: ['未知命令', 'Unknown command'], commandArgumentRequired: ['需要命令参数', 'An argument is required'],
  commandArgumentInvalid: ['命令参数无效', 'Invalid command argument'], viewUnavailable: ['视图不可用', 'View unavailable'],
  selectCurrentSession: ['请先打开会话', 'Open a conversation first'], selectModelCandidate: ['请从候选选择 Provider 和模型', 'Select a provider and model from the candidates'],
  associateWorkspace: ['关联工作区', 'Associate workspace'],
  copySessionName: ['复制会话名称', 'Copy chat name'],
  toolDetails: ['工具详情', 'Tool details'],
  terminalOutput: ['终端输出', 'Terminal output'],
  terminalExitStatus: ['退出 {code}', 'Exit {code}'],
  copyTurnText: ['复制本轮纯文本', 'Copy turn as plain text'], copyTurnMarkdown: ['复制本轮 Markdown', 'Copy turn as Markdown'],
  toolOutput: ['输出', 'Output'], toolNoOutput: ['没有返回内容', 'No content returned'],
  toolReadSelection: ['第 {from}–{to} 行', 'Lines {from}–{to}'],
  toolChangeBefore: ['查找文本', 'Matching text'], toolChangeAfter: ['替换为', 'Replacement'],
  toolEmptyReplacement: ['空文本', 'Empty text'], toolChangedFiles: ['修改了 {count} 处，涉及 {files} 个文件', 'Changed {count} matches in {files} files'],
  toolSource: ['来源', 'Source'], toolDestination: ['目标', 'Destination'], toolEncoding: ['编码', 'Encoding'],
  toolLineCount: ['行数', 'Lines'], toolRevision: ['修订版本', 'Revision'], toolCommand: ['命令', 'Command'],
  toolWorkingDirectory: ['工作目录', 'Working directory'], toolShell: ['Shell', 'Shell'], toolHost: ['主机', 'Host'],
  toolTerminalJobActive: ['命令仍在运行', 'Command still running'], toolTerminalJobStarting: ['命令正在启动', 'Command starting'],
  toolTerminalReadScreen: ['读取终端屏幕', 'Read terminal screen'], toolTerminalReadHistory: ['读取终端历史', 'Read terminal history'],
  toolTerminalReadJob: ['读取命令输出', 'Read command output'], toolTerminalList: ['查看终端', 'List terminals'],
  toolTerminalOpen: ['打开终端', 'Open terminal'], toolTerminalRunExternal: ['在外部终端运行', 'Run in external terminal'],
  toolTerminalRunInternal: ['在内置终端运行', 'Run in internal terminal'], toolTerminalShow: ['调出终端', 'Show terminal'],
  toolTerminalOpenExternal: ['打开外部终端', 'Open external terminal'], toolTerminalInterrupt: ['中断终端命令', 'Interrupt terminal command'],
  toolTerminalClose: ['关闭终端', 'Close terminal'], toolTerminalConnect: ['连接外部终端', 'Connect external terminal'],
  toolTerminalReattach: ['重新打开终端窗口', 'Reopen terminal window'], toolTerminalControl: ['控制终端', 'Control terminal'],
  mediaInspect: ['查看媒体信息', 'Inspect media'], audioListen: ['读取音频', 'Read audio'], videoWatch: ['读取视频', 'Read video'],
  imageGenerate: ['生成图片', 'Generate image'], audioGenerate: ['生成音频', 'Generate audio'],
  toolWebSearch: ['搜索网页', 'Search the web'], toolFileSearch: ['搜索文件', 'Search files'], toolViewImage: ['查看图片', 'View image'],
  toolFileCreate: ['创建文件', 'Create file'], toolFileModify: ['修改文件', 'Modify file'], toolDocumentCreate: ['创建文档', 'Create document'],
  toolTabs: ['查看浏览器标签页', 'List browser tabs'], toolClosePage: ['关闭网页', 'Close webpage'],
  toolBrowserNavigate: ['访问网页', 'Navigate to webpage'], toolBrowserClick: ['点击网页', 'Click on webpage'],
  toolBrowserType: ['在网页输入', 'Type on webpage'], toolBrowserScroll: ['滚动网页', 'Scroll webpage'],
  toolBrowserReload: ['刷新网页', 'Reload webpage'], toolBrowserConnect: ['连接外部浏览器', 'Connect external browser'],
  toolBrowserShare: ['请求共享浏览器内容', 'Request browser access'], toolBrowserWindow: ['管理浏览器窗口', 'Manage browser window'],
  toolBrowserTab: ['管理浏览器标签页', 'Manage browser tab'], toolBrowserGroup: ['管理标签组', 'Manage tab group'],
  toolBrowserWindowOpen: ['打开浏览器窗口', 'Open browser window'], toolBrowserWindowFocus: ['切换浏览器窗口', 'Focus browser window'],
  toolBrowserWindowClose: ['关闭浏览器窗口', 'Close browser window'], toolBrowserTabOpen: ['新开浏览器标签页', 'Open browser tab'],
  toolBrowserTabMove: ['移动浏览器标签页', 'Move browser tab'], toolBrowserTabFocus: ['切换浏览器标签页', 'Focus browser tab'],
  toolBrowserTabClose: ['关闭浏览器标签页', 'Close browser tab'], toolBrowserGroupCreate: ['创建标签组', 'Create tab group'],
  toolBrowserGroupAdd: ['添加到标签组', 'Add to tab group'], toolBrowserGroupMove: ['移动标签组', 'Move tab group'],
  toolBrowserGroupRemove: ['解散标签组', 'Ungroup tabs'], toolBrowserGroupUpdate: ['修改标签组', 'Update tab group'],
  toolDesktopStatus: ['检查桌面能力', 'Check desktop capabilities'], toolDesktopWindows: ['列出窗口', 'List windows'],
  toolDesktopInspect: ['查看窗口控件', 'Inspect window controls'], toolDesktopScreenshot: ['截取桌面画面', 'Capture desktop'],
  toolDesktopClick: ['点击桌面', 'Click on desktop'], toolDesktopDrag: ['拖动', 'Drag'], toolDesktopScroll: ['滚动', 'Scroll'],
  toolDesktopKeys: ['按键', 'Press keys'], toolDesktopType: ['输入文字', 'Type text'],
  toolSkillList: ['查看技能', 'List skills'], toolSkillCreate: ['创建技能', 'Create skill'],
  toolSkillEdit: ['修改技能', 'Edit skill'], toolSkillDelete: ['删除技能', 'Delete skill'],
  toolPromptList: ['查看系统提示词', 'List system prompts'], toolPromptRead: ['读取系统提示词', 'Read system prompt'],
  toolPromptVariables: ['查看提示词变量', 'List prompt variables'],
  toolPromptCreate: ['创建系统提示词', 'Create system prompt'], toolPromptEdit: ['修改系统提示词', 'Edit system prompt'],
  toolPromptDelete: ['删除系统提示词', 'Delete system prompt'], toolMcpList: ['查看 MCP 服务', 'List MCP services'],
  toolMcpRead: ['查看 MCP 服务配置', 'Read MCP service settings'], toolMcpCreate: ['创建 MCP 服务', 'Create MCP service'],
  toolMcpEdit: ['修改 MCP 服务', 'Edit MCP service'], toolMcpDelete: ['删除 MCP 服务', 'Delete MCP service'],
  toolMcpTest: ['测试 MCP 服务', 'Test MCP service'], toolMcpTransport: ['连接方式', 'Transport'],
  toolMcpCall: ['调用 {name}', 'Call {name}'], toolPageCount: ['{count} 个页面', '{count} pages'],
  toolStatus: ['状态', 'Status'], toolPlacement: ['位置', 'Location'],
  toolTerminalDockLocation: ['侧栏', 'Sidebar'], toolTerminalExternalLocation: ['系统终端', 'System terminal'],
  toolRoundNumber: ['第 {count} 轮', 'Turn {count}'], toolDisplaySize: ['画面尺寸', 'Image dimensions'],
  toolYes: ['是', 'Yes'], toolNo: ['否', 'No'], toolIdle: ['空闲', 'Idle'], toolWaiting: ['等待中', 'Waiting'],
  markdownMathError: ['公式无法渲染', 'Formula could not be rendered'],
  markdownFootnotes: ['脚注', 'Footnotes'], markdownFootnoteBack: ['返回正文', 'Back to text'],
  toolPath: ['路径', 'Path'], toolSelector: ['选择器', 'Selector'],
  toolItems: ['{count} 项', '{count} items'], toolItemsLimited: ['显示 {shown} / {count} 项', 'Showing {shown} of {count} items'],
  toolResultLoading: ['正在读取结果…', 'Loading result…'], toolResultRetry: ['重新读取', 'Load again'],
  toolReadOutput: ['读取输出', 'Read output'],
  toolResultUnavailable: ['无法读取完整结果', 'Could not load the full result'],
  toolInterrupted: ['执行中断', 'Execution interrupted'], toolTimedOut: ['执行超时', 'Execution timed out'],
  toolCancelled: ['已取消', 'Cancelled'], toolUnavailablePage: ['页面已关闭', 'Page closed'],
  fileFormat: ['文件格式', 'File format'], fileSize: ['大小', 'Size'], byteCount: ['{count} 字节', '{count} bytes'],
  inspectFile: ['识别文件', 'Inspect file'], moveFile: ['移动文件', 'Move file'],
  moveToTrash: ['移到垃圾桶', 'Move to Trash'], moveNamedFileToTrash: ['将「{name}」移到垃圾桶', 'Move “{name}” to Trash'],
  readPage: ['读取网页', 'Read webpage'],
  capturePage: ['网页截图', 'Capture webpage'],
  openDocument: ['打开文档', 'Open document'], readDocument: ['读取文档', 'Read document'], renderDocument: ['渲染文档', 'Render document'],
  editDocument: ['编辑文档', 'Edit document'], saveDocument: ['保存文档', 'Save document'],
  sendToSession: ['发送给会话', 'Send to chat'], readSessionTree: ['查看会话树', 'Read chat tree'],
  searchSessionNames: ['按名称查找会话', 'Find chats by name'],
  readSessionTurns: ['读取会话轮次', 'Read chat turns'], createPeerSession: ['创建协作会话', 'Create a peer chat'],
  waitForSession: ['等待会话', 'Wait for chat'], stopSession: ['停止会话', 'Stop chat'],
  delegateTask: ['委派子任务', 'Delegate task'], listSubtasks: ['查看子任务', 'List subtasks'],
  readSubtaskTurns: ['读取子任务轮次', 'Read subtask turns'], sendToSubtask: ['补充子任务资料', 'Send subtask details'],
  waitForSubtask: ['等待子任务', 'Wait for subtask'], stopSubtask: ['停止子任务', 'Stop subtask'],
  readSkill: ['读取技能', 'Read skill'], findMcpTools: ['查找 MCP 工具', 'Find MCP tools'],
  listMcpResources: ['列出 MCP 资源', 'List MCP resources'], readMcpResource: ['读取 MCP 资源', 'Read MCP resource'],
  listMcpPrompts: ['列出 MCP 提示词', 'List MCP prompts'], renderMcpPrompt: ['渲染 MCP 提示词', 'Render MCP prompt'],
  thinkingNow: ['思考中', 'Thinking'], thoughtDuration: ['思考了 {seconds} 秒', 'Thought for {seconds}s'],
  modelReasoning: ['思考过程', 'Thought'],
  executionHistory: ['执行过程', 'Activity'],
  executionCount: ['{count} 项操作', '{count} actions'],
  executionSingle: ['1 项操作', '1 action'],
  executionFailures: ['{count} 项未完成', '{count} unsuccessful'],
  turnEndedAt: ['结束于 {time}', 'Ended at {time}'],
  executionElapsed: ['用时 {seconds} 秒', '{seconds}s'],
  executionTool: ['正在{action}', 'Running · {action}'],
  executionTools: ['正在执行操作', 'Running actions'],
  executionCheck: ['正在检查目标', 'Checking the goal'],
  executionQueue: ['排队中', 'Queued'],
  noMatch: ['未找到匹配内容', 'No matches found'],
  filesWorkspace: ['文件工作区', 'Files workspace'], searchWorkspace: ['搜索工作区', 'Search workspace'],
  approvals: ['授权', 'Approvals'], approvalsWorkspace: ['授权工作区', 'Approvals workspace'],
  approvalsSessions: ['会话', 'Chats'],
  approvalsNone: ['暂无授权', 'No approvals'], revokeApproval: ['撤销授权', 'Revoke approval'],
  chooseWorkspace: ['选择工作区', 'Choose a workspace'],
  searchContents: ['搜索工作区内容', 'Search workspace content'], searchResults: ['搜索结果', 'Search results'],
  includePaths: ['包含路径（如 src/**, *.tsx）', 'Include paths (e.g. src/**, *.tsx)'],
  excludePaths: ['排除路径（如 dist/**, *.spec.ts）', 'Exclude paths (e.g. dist/**, *.spec.ts)'],
  expandReplace: ['展开替换', 'Show replace'], collapseReplace: ['收起替换', 'Hide replace'],
  replaceAll: ['全部替换', 'Replace all'], searching: ['正在搜索…', 'Searching…'], replacing: ['正在替换…', 'Replacing…'],
  searchCount: ['{count} 处匹配，{files} 个文件', 'Matches {count} · Files {files}'],
  searchLimited: ['显示前 {shown} 条，共 {rows} 条', 'Showing {shown} of {rows} matching lines'],
  replaceSummary: ['已替换 {count} 处，修改 {files} 个文件', 'Replaced {count} matches, changed {files} files'],
  replaceChanged: ['搜索或替换条件已变化，请重新确认', 'Search or replacement changed. Confirm again.'],
  replaceDirty: ['{name} 有未保存的改动，请保存或放弃后重新搜索', 'Save or discard changes in {name}, then search again'],
  expandFolder: ['展开 {name}', 'Expand {name}'], collapseFolder: ['收起 {name}', 'Collapse {name}'],
  editor: ['编辑器', 'Editor'], editorEmpty: ['没有打开的文件', 'No open files'],
  editorOpenFromTree: ['从文件树打开文件', 'Open a file from the file tree'],
  openFiles: ['全部打开文件', 'All open files'],
  previousTabs: ['向前翻动标签', 'Scroll tabs back'], nextTabs: ['向后翻动标签', 'Scroll tabs forward'],
  closeOtherFiles: ['关闭其他文件', 'Close other files'], closeAllFiles: ['关闭所有文件', 'Close all files'],
  wordWrap: ['自动换行', 'Word wrap'], markdownPreview: ['预览 Markdown', 'Preview Markdown'],
  csvAlignment: ['CSV 列对齐', 'Align CSV columns'],
  reopenEncoding: ['按编码重新打开', 'Reopen with encoding'],
  autoEncoding: ['自动检测编码', 'Detect encoding automatically'],
  saveBeforeReopen: ['请先保存当前改动，再重新选择编码', 'Save the current changes before reopening with another encoding'],
  svgPreview: ['预览 SVG', 'Preview SVG'], svgPreviewFailed: ['无法预览此 SVG', 'This SVG could not be previewed'],
  markdownSource: ['显示源文件', 'Show source'], editorPosition: ['行 {line}，列 {column}', 'Ln {line}, Col {column}'],
  markdownContents: ['内容目录', 'Contents'], markdownHeadingLink: ['跳转到 {title}', 'Jump to {title}'],
  markdownDiagram: ['Mermaid 图表', 'Mermaid diagram'], markdownDiagramLoading: ['正在渲染 Mermaid…', 'Rendering Mermaid…'],
  markdownDiagramFailed: ['Mermaid 渲染失败，已回退到源码。', 'Mermaid could not render this diagram. Showing source.'],
  copied: ['已复制', 'Copied'],
  saveAndClose: ['保存并关闭', 'Save and close'],
  longForm: ['长文', 'Long form'], collapse: ['收起', 'Collapse'], messagePlaceholder: ['落墨生音…', 'Write a message…'],
  management: ['管理中心', 'Management center'], closeManagement: ['关闭管理中心', 'Close management center'],
  dockLayouts: ['停靠与布局', 'Docks and layouts'],
  managementLayouts: ['恢复默认 Dock、保存和切换布局', 'Restore default docks, save and switch layouts'],
  defaultDockLayout: ['默认布局', 'Default layout'], saveCurrentLayout: ['保存当前布局', 'Save current layout'],
  layoutName: ['布局名称', 'Layout name'], layoutNameRequired: ['请输入布局名称。', 'Enter a layout name.'],
  layoutNameTaken: ['已有同名布局。', 'A layout with this name already exists.'],
  layoutPresetMissing: ['找不到该布局。', 'This layout could not be found.'],
  applyLayout: ['应用', 'Apply'], applyNamedLayout: ['应用布局 {name}', 'Apply layout {name}'],
  layoutActions: ['布局 {name} 的操作', 'Actions for layout {name}'],
  updateLayoutPreset: ['更新为当前布局', 'Update to current layout'],
  removeLayoutPreset: ['移除布局', 'Remove layout'],
  layoutApplied: ['已应用「{name}」。', 'Applied “{name}”.'],
  layoutSaved: ['已保存「{name}」。', 'Saved “{name}”.'],
  layoutRemoved: ['已移除「{name}」。', 'Removed “{name}”.'],
  back: ['返回', 'Back'], general: ['常规', 'General'], modelProviders: ['模型提供商', 'Model providers'],
  contextWindowLimit: ['上下文窗口上限', 'Context window limit'], modelDefaultWindow: ['模型默认', 'Model default'],
  backToManagement: ['返回管理中心', 'Back to management center'], backToProviders: ['返回模型提供商', 'Back to model providers'],
  templateLibrary: ['系统提示词模板', 'System prompt templates'], conversationFont: ['阅读字号', 'Reading size'],
  typography: ['字体与字号', 'Fonts and sizes'], interfaceFontSize: ['界面字号', 'Interface size'],
  editorFontSize: ['编辑器字号', 'Editor size'], terminalFontSize: ['终端字号', 'Terminal size'],
  editorFontFamily: ['编辑器字体', 'Editor font'], editorLigatures: ['编程连字', 'Programming ligatures'],
  sarasaFixed: ['更纱等宽', 'Sarasa Fixed SC'], fontPreview: ['字体预览', 'Font preview'],
  resetTypography: ['恢复默认字体', 'Reset fonts'],
  restoreDefaults: ['恢复默认', 'Restore defaults'], preferencesSaved: ['已保存界面偏好', 'Preferences saved'],
  filterProviders: ['搜索模型提供商', 'Search model providers'], testConnection: ['测试连接', 'Test connection'],
  connectionTested: ['连接成功', 'Connection succeeded'], providerModels: ['模型列表', 'Models'],
  connectedProviders: ['已连接', 'Connected'], unconnectedProviders: ['未连接', 'Unconnected'],
  connectProvider: ['连接', 'Connect'], activeProvider: ['当前使用', 'Current provider'],
  useProvider: ['设为当前', 'Use provider'],
  addBuiltinProvider: ['添加内置提供商', 'Add built-in provider'],
  addCustomProvider: ['新增自定义提供商', 'Add custom provider'],
  addProviderModel: ['添加模型', 'Add model'], editProviderModels: ['编辑模型', 'Edit models'],
  removeProviderModel: ['移除模型', 'Remove model'],
  customThinkingHint: ['思考档位用英文逗号分隔，留空使用 default。', 'Separate thinking levels with commas. Leave blank to use default.'],
  chooseProvider: ['选择提供商', 'Choose a provider'], chooseProtocol: ['选择协议', 'Choose a protocol'],
  domesticProviders: ['国内', 'China'], internationalProviders: ['海外', 'International'], localProviders: ['本机', 'Local'],
  unauthenticated: ['无认证', 'No authentication'], keyOptional: ['留空则无认证', 'Leave blank for no authentication'],
  replaceKey: ['更换 Key', 'Change API key'],
  setDefaultModel: ['设为默认', 'Set as default'], globalDefaultModel: ['全局默认', 'Global default'],
  noProviders: ['尚未添加模型提供商', 'No model providers'],
  testMcp: ['检查服务', 'Check service'], mcpTools: ['{count} 个可用工具', '{count} tools available'],
  addTemplate: ['添加模板', 'Add template'],
  smallerText: ['减小{name}', 'Decrease {name}'], largerText: ['增大{name}', 'Increase {name}'],
  managementSettings: ['界面、浏览器和模型提供商', 'Appearance, browser, and model providers'],
  environment: ['环境', 'Environment'], managementEnvironment: ['运行端程序清单', 'Runtime program inventory'],
  environmentRuntime: ['运行端默认', 'Runtime defaults'], environmentScope: ['默认程序的范围', 'Scope for program defaults'],
  environmentRefresh: ['重新检测', 'Detect again'], environmentReading: ['正在检查运行端环境…', 'Checking the runtime environment…'],
  environmentSaved: ['环境清单已更新', 'Program inventory updated'], environmentMissing: ['未检测到程序', 'No programs detected'],
  environmentInvalid: ['路径不可用', 'Path unavailable'], environmentProcessCount: ['{count} 个进程正在使用', 'In use by {count} processes'],
  environmentFindProgram: ['添加程序…', 'Add program…'], environmentRegister: ['验证并登记', 'Verify and register'],
  environmentRemoveProgram: ['移除手动登记', 'Remove registration'], environmentSetDefault: ['设为默认', 'Set as default'],
  environmentDefault: ['默认', 'Default'], environmentAuto: ['恢复自动', 'Use automatic'],
  environmentInherit: ['继承运行端', 'Inherit runtime default'], environmentIsolated: ['支持进程隔离', 'Supports process isolation'],
  environmentSourcePath: ['PATH', 'PATH'], environmentSourceSystem: ['系统安装', 'System installation'],
  environmentSourceEnv: ['环境变量', 'Environment variable'], environmentSourceRuntime: ['运行端解释器', 'Runtime executable'],
  environmentSourceManual: ['手动登记', 'Manually registered'], environmentNoVersion: ['版本未报告', 'Version unavailable'],
  managementMcp: ['服务配置与连接状态', 'Service configuration and connections'],
  managementLibrary: ['管理全局系统提示词模板', 'Manage global system prompt templates'],
  chooseTemplate: ['选择系统提示词模板', 'Choose a system prompt template'],
  defaultSystemPrompt: ['默认系统提示词', 'Default system prompt'],
  searchTemplates: ['搜索目录、用途或标签', 'Search directories, purposes, or tags'],
  searchPromptFiles: ['搜索提示词', 'Search prompts'],
  templateCategory: ['分类', 'Category'],
  allTemplateCategories: ['全部分类', 'All categories'],
  templateTags: ['标签', 'Tags'],
  templateTagsInput: ['标签（用逗号分隔）', 'Tags (comma-separated)'],
  templateUnavailable: ['模板已移除', 'Template removed'],
  noMatchingTemplates: ['没有符合条件的模板', 'No matching templates'],
  configured: ['已配置', 'Configured'],
} as const;
export type Label = keyof typeof words;
function accountLanguage(language: Language): string {
  return language.toLowerCase().startsWith('zh') ? 'zh-CN' : 'en';
}

export function accountSecurityUrl(website: string, language: Language): string {
  return accountSiteOrigin(website) + '/account/security?lang=' + accountLanguage(language);
}

export function accountRecoveryUrl(website: string, language: Language, code: string): string {
  const url = new URL('/forgot-password', accountSiteOrigin(website));
  url.searchParams.set('next', 'activate-' + code);
  url.searchParams.set('lang', accountLanguage(language));
  return url.href;
}

export function accountPolicyLinks(website: string, language: Language): { label: Label; url: string }[] {
  const origin = accountSiteOrigin(website);
  const lang = accountLanguage(language);
  return [
    { label: 'accountTerms', url: origin + '/terms?lang=' + lang },
    { label: 'accountPrivacy', url: origin + '/privacy?lang=' + lang },
  ];
}

export function accountMethods(methods: readonly AccountMethod[], tr: (key: Label) => string, passwordLogin = false): string {
  const labels: Record<AccountMethod, string> = { email: tr('accountEmailCode'), phone: tr('accountSmsCode'), github: 'GitHub', google: 'Google' };
  const names = methods.map(method => labels[method]);
  if (passwordLogin) names.unshift(tr('accountEmailPassword'));
  return names.join(' · ');
}

type Translation = Partial<Record<Label, string>>;
const languageCatalog = new Map<Language, { name: string; translations: Translation }>();
const formatParameters = /\{([a-zA-Z][\w]*)\}/g;
const parameters = (text: string) => [...text.matchAll(formatParameters)].map(match => match[1]).sort().join(',');
function isLabel(key: string): key is Label { return Object.hasOwn(words, key) }
export function registerLanguage(code: Language, name: string, translations: Translation): void {
  if (Intl.getCanonicalLocales(code)[0] !== code || languageCatalog.has(code) || !name.trim()) throw new Error('界面语言登记无效 ' + code);
  for (const [key, value] of Object.entries(translations)) {
    const fallback = isLabel(key) ? words[key][1] : undefined;
    if (!fallback || parameters(fallback) !== parameters(value)) throw new Error('文案 ID 或参数无效 ' + key);
  }
  languageCatalog.set(code, { name, translations: Object.freeze({ ...translations }) });
}
registerLanguage('en-US', 'English', Object.fromEntries(Object.entries(words).map(([key, value]) => [key, value[1]])));
registerLanguage('zh-CN', '简体中文', Object.fromEntries(Object.entries(words).map(([key, value]) => [key, value[0]])));
export function languages() { return [...languageCatalog].map(([code, item]) => ({ code, name: item.name })) }
export function say(language: Language, key: Label, values: Record<string, string | number> = {}): string {
  const pattern = languageCatalog.get(language)?.translations[key] ?? words[key][1];
  return pattern.replace(formatParameters, (placeholder, id: string) => Object.hasOwn(values, id) ? String(values[id]) : placeholder);
}
export function viewTab(id: string, language: Language, workspaceId?: string): Tab {
  const entry = views.find(view => view.id === id);
  if (entry) return { type: entry.id, name: say(language, entry.id === 'sessions' ? 'sessionTree' : entry.id === 'templates' ? 'systemPrompt' : entry.id),
    ...optionalField('workspaceId', ['files', 'search', 'terminal'].includes(entry.id) ? workspaceId : undefined) };
  const label = id === 'archived' ? 'archive' : id === 'templates' ? 'systemPrompt' : id === 'skills' ? 'skills'
    : id === 'editor-empty' ? 'editor' : 'session';
  return { type: id, name: say(language, label) };
}
export function tabLabel(tab: Tab, language: Language): string {
  if (tab.resource) return tab.name;
  if (tab.type === 'session') return say(language, 'sessionHome');
  return viewTab(tab.type, language, tab.workspaceId).name;
}

export interface WorkbenchActions {
  call: Client['call'];
  open(tab: Tab): void;
  session(id: string): Promise<void>;
  newSession(): void | Promise<void>;
  split(direction: 'left' | 'right' | 'up' | 'down'): void;
  restore(): void;
  currentSession(): string | undefined;
  snapshot(): Snapshot;
  language(): Language;
}

type Candidate = { value: string; label: string; insert: string; more?: boolean };
function quote(value: string): string { return /\s|"/.test(value) ? '"' + value.replace(/["\\]/g, '\\$&') + '"' : value }
export function tokens(value: string): string[] {
  const result: string[] = [];
  let word = '';
  let escaped = false;
  let inQuote = false;
  let started = false;
  for (const character of value) {
    if (escaped) { word += character; escaped = false }
    else if (character === '\\' && inQuote) { escaped = true; continue }
    else if (character === '"') { inQuote = !inQuote; started = true; continue }
    else if (/\s/.test(character) && !inQuote) {
      if (started) result.push(word);
      started = false; word = ''; continue;
    } else word += character;
    started = true;
  }
  if (started) result.push(word);
  return result;
}

export const paletteCommands = {
  view: ['open'],
  session: ['new', 'open', 'list'],
  dock: ['split', 'restore'],
  workspace: ['select'],
  model: ['select'],
} as const;
function commandOptions(group: string): readonly string[] {
  const commands: Readonly<Record<string, readonly string[]>> = paletteCommands;
  return Object.hasOwn(commands, group) ? commands[group] ?? [] : [];
}
function argumentList(group: string, verb: string, surface: WorkbenchActions): { value: string; label: string }[] {
  const state = surface.snapshot();
  const language = surface.language();
  if (group === 'view' && verb === 'open') return availableViews(state).map(view => ({ value: view.id, label: viewTab(view.id, language).name }));
  if (group === 'session' && verb === 'open') return state.sessions.filter(session => !session.archive).map(session => ({
    value: session.id, label: session.name + ' · ' + (state.workspaces.find(item => item.id === session.workspaceId)?.name ?? '') + ' · ' + session.id,
  }));
  if (group === 'dock' && verb === 'split') return (['left', 'right', 'up', 'down'] as const).map(value => ({ value, label: say(language, value) }));
  if (group === 'workspace' && verb === 'select') return state.workspaces.map(item => ({ value: item.id, label: item.name + ' · ' + item.id }));
  if (group === 'model' && verb === 'select') {
    const provider = state.providers.find(item => item.id === selectedProviderId(state));
    return provider ? providerModels(provider).map(model => ({ value: provider.id + '/' + model.id,
      label: model.label + ' · ' + model.id })) : [];
  }
  return [];
}
function hasArgument(group: string, verb: string): boolean {
  return verb === 'open' || verb === 'select' || group === 'dock' && verb === 'split';
}
export function paletteCandidates(input: string, surface: WorkbenchActions): Candidate[] {
  const [group = '', verb = '', ...args] = tokens(input);
  const endsSpace = /\s$/.test(input);
  if (!group || !verb && !endsSpace) {
    return Object.keys(paletteCommands).filter(key => key.startsWith(group)).map(value => ({
      value, label: value, insert: value + ' ', more: true,
    }));
  }
  const options = commandOptions(group);
  if (!verb || !args.length && !endsSpace) {
    return options.filter(option => option.startsWith(verb)).map(option => ({
      value: option, label: option, insert: group + ' ' + option + (hasArgument(group, option) ? ' ' : ''),
    }));
  }
  const query = args.join(' ').toLowerCase();
  return argumentList(group, verb, surface).filter(entry =>
    entry.label.toLowerCase().includes(query) || entry.value.toLowerCase().includes(query))
    .map(entry => ({ ...entry, insert: group + ' ' + verb + ' ' + quote(entry.value) }));
}

export async function runPalette(input: string, surface: WorkbenchActions): Promise<string[] | undefined> {
  const [group = '', verb = '', ...args] = tokens(input);
  const error = (key: Label) => new Error(say(surface.language(), key));
  if (!commandOptions(group).includes(verb)) throw error('unknownCommand');
  const argument = args.join(' ');
  if (hasArgument(group, verb) && !argument) throw error('commandArgumentRequired');
  if (!hasArgument(group, verb) && args.length) throw error('commandArgumentInvalid');
  switch (group + ' ' + verb) {
    case 'view open': {
      const view = availableViews(surface.snapshot()).find(entry => entry.id === argument);
      if (!view) throw error('viewUnavailable');
      surface.open(viewTab(view.id, surface.language(), surface.snapshot().selectedWorkspaceId));
      return;
    }
    case 'session new': await surface.newSession(); return;
    case 'session open': {
      const item = await surface.call('session.show', { id: argument }).then(reader(shape({ id: text })));
      await surface.session(item.id);
      return;
    }
    case 'session list': {
      const list = await surface.call('session.list').then(reader(listOf(shape({ id: text, name: text }))));
      return list.map(item => item.name + '  ' + item.id);
    }
    case 'dock split': {
      if (argument !== 'left' && argument !== 'right' && argument !== 'up' && argument !== 'down') throw error('commandArgumentInvalid');
      surface.split(argument);
      return;
    }
    case 'dock restore': surface.restore(); return;
    case 'workspace select': await surface.call('workspace.select', { id: argument }); return;
    case 'model select': {
      const current = surface.currentSession();
      if (!current) throw error('selectCurrentSession');
      const index = argument.indexOf('/');
      if (index < 1) throw error('selectModelCandidate');
      await surface.call('model.use', { session: current, modelId: argument.slice(index + 1), provider: argument.slice(0, index) });
      return;
    }
  }
  return undefined;
}
