# Mokrew 墨伴

[English license](LICENSE) · [中文许可](LICENSE.zh-CN) · [版权与来源](NOTICE) · [商业授权](LICENSES/commercial/Commercial-Grants.zh-CN.txt) · [贡献](CONTRIBUTING.md)

Mokrew 的唯一官方 GitHub 仓库为 [isJDongYa/mokrew](https://github.com/isJDongYa/mokrew)。© 2026 陈建东（Chen Jiandong）。本版本的自有部分适用 **Mokrew License 1.0**。第三方材料保留各自条款。

个人非商业使用、社区公益协作、常规教学和符合条件的独立授课可免费使用。商用需事先授权。共同控制的经营主体按全球全部业务总流水核定，不超过 500,000 美元时共享 20 个免费商业席位。经营云端处理能力或商业发行须另行取得专项授权。请通过 [jidon.j.chen@gmail.com](mailto:jidon.j.chen@gmail.com) 申请。

在「管理中心 → 关于 Mokrew」或运行 `mk license --lang zh-CN` 查看全文。查看[许可、源码及授权操作指南](LICENSES/README.md)。

Mokrew 是一款面向 **AI 办公与 AI 编程**的工作台。打开存放资料或代码的文件夹，告诉智能体你要完成什么，然后在同一个工作区查看进度、检查结果并继续修改。

## AI 办公

- **写报告。** 把会议纪要和经营数据整理成带摘要、关键指标和行动计划的 Word 报告。
- **做汇报。** 从一份提纲做出演示文稿，也可以用最新数据更新已有幻灯片的图表和结论。
- **分析表格。** 汇总销售数据、计算毛利率、对比渠道表现，直接打开 Excel 工作簿核对公式和结果。
- **处理 PDF。** 在研报里查找关键信息，添加批注、填写表单或更新已有内容。

## AI 编程

打开代码库，交给智能体一项具体任务。比如「给销售看板加一个 CSV 导出按钮，只导出当前筛选结果，再补上测试」。它可以查找相关代码、跨文件实现功能并运行测试。你可以在同一个工作台里查看改动、切回编辑器继续调整，或在会话里补充要求。

## 开始使用

打开 Mokrew，选择一个工作区并配置模型提供商。可以把文件、目录或编辑器里的选区加到会话，也可以输入 `/技能` 选择本轮要用的技能。按任务选择只读、授权或完全模式，再发送你的要求。

### 工作台布局

默认布局左侧是会话树（Dock 1），右侧是会话详情（Dock 2）。拖动分隔线调整大小，按 Esc 取消拖动。收起再打开窗口会恢复原来的分区和比例。窗口菜单里的最大化只在本次使用时生效，重新打开工作台会恢复分屏。要重新排布所有窗口，可以从头像进入「停靠与布局」并选择「恢复默认布局」。

### 在会话里使用图片、音频和视频

在「设置 → 模型提供商」打开某个提供商，点击模型旁的「多模态」，按实际接口开启输入、输出和工具调用。普通会话沿用当前模型。需要专用模型时，在目标模型上勾选「用作专用生成模型」的图片或音频。该模型只收到生成指令和明确选择的参考图。选择语音合成接口时，模型只负责朗读。

- 添加本地文件引用后，智能体按需调用 `image_view`、`audio_listen` 或 `video_watch`。打开预览不会把文件发送给模型。`media_inspect` 用于查看轨道、时间基准和帧索引。
- 可以要求「比较第 1356 到 1358 帧」或「查左声道第 12 秒附近的爆音」。工具的帧、轨道、声道和采样索引从 0 开始，区间包含起点、排除终点。视频按显示顺序定位，音频按原采样率解码。长片段可以分批读取。
- 生成结果保存在运行端。点击图片可放大，音频按播放键后才出声。可以下载、另存到工作区或重新引用。视频仅用于读取和分析。
- 音视频读取和缩放图片需要在**运行端**安装 `ffmpeg` 和 `ffprobe`，视频片段编码需要 `libx264`。可通过 `PATH` 或 `MOKREW_FFMPEG`、`MOKREW_FFPROBE` 指定可执行文件。SSH 连接时在远端配置。原尺寸图片读取和模型输出不依赖 FFmpeg。

| 协议 | 音视频输入 | 图片与音频生成 |
| --- | --- | --- |
| Gemini GenerateContent | 内嵌音频、视频及其音轨 | 模型原生图片或音频 |
| OpenAI Chat Completions | `input_audio`，兼容服务可选 `video_url` | 音频和兼容服务的图片回复，可选专用接口 |
| OpenAI Responses | 通过独立帧或本地分析读取 | 内置图片生成，可选专用接口 |
| Anthropic Messages | 通过独立帧或本地分析读取 | 可选择其他已配置的专用生成模型 |

输入和生成能力取决于模型及服务实现。使用兼容服务时，先确认服务支持相应字段。媒体通过内嵌数据发送，默认每批最多 14 MiB，超出时工具会提示缩小范围。专用图片和朗读接口分别使用 `/images/generations` 和 `/audio/speech`。仅取回同源文件。服务以 HTTP 202 和同源可查询地址返回异步任务时，运行端会继续查询原任务。请求结果未知时不会自动重新提交生成。

### 从源码运行

构建工具链版本记录在 `.node-version`。支持 macOS arm64、Windows x64 和 Linux x64。macOS 构建还需要 Xcode Command Line Tools。

```sh
npm ci
npm run build
npm run desktop
```

`npm run build` 只生成本机平台的 `dist/tree`。源码下用 `node dist/cli.js <命令>` 调用 CLI，用 `node dist/cli.js tui` 打开终端工作台。

### 选择文档组件

默认构建包含所有已声明的格式。可以另外构建仅有表格的桌面工作台，或仅提供文档服务的无界面运行端。不同组合分别写入独立目录。

```sh
node scripts/build-tree.mjs --formats=xlsx
node scripts/check-document-installation.mjs dist/tree-xlsx
node scripts/build-tree.mjs --profile=headless --formats=docx,xlsx,pptx
node scripts/check-document-installation.mjs dist/tree-headless-docx-pptx-xlsx
```

安装检查在临时工作区内核对可用工具、技能、组件与界面材料，并新建文档检查编辑、保存和重开。桌面回归使用 `MOKREW_TEST1_DIR` 指定本机样本根目录。运行 `npm test` 可构建默认组合并执行项目测试。

### 安装与开发 Growth

从头像进入「管理中心 → Growth 管理」，可以核对并安装 `.growth` 包、目录或 HTTPS 地址，也能直接挂载开发目录。自定义 Growth 和 Trait 可以直接使用 `calendar`、`acme.translation` 等 ID。页面会显示当前版本、来源、权限、依赖和是否需要重启。

[Growth 安装与开发指南](GROWTH.md) 包含可运行的示例、工具和界面契约、模型协议、版本切换，以及从管理页独立安装 XLSX 的验收步骤。

### 本地体验包

运行 `npm run package`。macOS 产物是 `release/mokrew.app`，Windows 和 Linux 产物是 `release/` 下对应平台的可运行目录。本地与正式发布共用应用包的组装逻辑，包内命令是 `mokrew` 和 `mk`。

桌面版首次启动时，导览依次提供语言、账号、主题、模型和默认工作区设置。每页都能跳过。跳过会保留原有设置，首次使用时采用默认值，也可以暂不登录、不配置模型。完成后直接进入工作台。中途退出，下次正常启动时会再次显示导览。已有桌面用户升级时默认跳过导览。

本地打包会生成三个启动脚本。macOS、Windows 和 Linux 的扩展名分别为 `.command`、`.cmd` 和 `.sh`。

| 启动脚本 | 默认数据目录 | `MOKREW_ONBOARDING` 默认值 | 启动行为 |
| --- | --- | --- | --- |
| `start-mokrew` | `~/.mokrew` | `auto` | 首次使用时显示 |
| `start-mokrew-dev` | `~/.mokrew-dev` | `0` | 直接进入工作台 |
| `start-mokrew-dev-onboarding` | `~/.mokrew-dev` | `1` | 每次启动都显示导览 |

可以直接更改脚本中的默认值，也可以从外部覆盖，例如在 macOS 下执行 `MOKREW_ONBOARDING=1 ./release/start-mokrew-dev.command`。同一数据目录只运行一个桌面实例，切换脚本前请先彻底退出该实例。两个开发脚本共享数据，重看导览时确认的更改会保存到开发环境。

语言、主题和默认工作区可在「设置 → 常规」里更改。账号菜单提供登录入口，模型可在「设置 → 模型提供商」中配置。

在工作区内新建会话时，会话自动归属该工作区。只有未指定工作区时，才使用默认工作区。更改默认工作区会保留原来的目录、会话和草稿。

打包后自动注册包外的 `mokrewd` 和 `mkd` 入口，macOS 和 Linux 使用软链接，Windows 使用命令转发。通过 `mokrewd tui` 或 `mkd tui` 打开开发环境的 TUI。

开发版的默认工作区独立于运行数据。macOS 使用 `~/Documents/mokrew-dev`，Linux 使用 `~/mokrew-dev`，Windows 使用 `%USERPROFILE%\Documents\mokrew-dev`。首次启动前可用 `MOKREW_DEFAULT_WORKSPACE_DIR` 指定其他绝对路径。旧的 `~/.mokrew-dev/workspace` 为空时，启动器会在保留工作区 ID 和会话归属的前提下切换到新目录。旧目录中有文件时不会自动搬移或改绑。

### GitHub 发布

GitHub Actions 在三个目标平台构建和运行测试。`v<版本>` 标签生成 macOS arm64 DMG、Windows x64 安装程序和 Ubuntu x64 DEB，通过包内 CLI、TUI 和桌面启动检查后，统一发布到 GitHub Releases。macOS 发布需要工作流里的 `APPLE_*` 签名和公证密钥配置。

正式版 CLI 命令为 `mokrew` 和 `mk`。macOS 将 DMG 内的应用拖入「应用程序」，在「工具」菜单安装命令行入口。Windows 和 Ubuntu 的安装包会提供命令行入口。运行 `mokrew tui` 可以进入终端工作台。

### 命令行

`mokrew` 和 `mk` 可以互换。运行 `mk --help` 查看完整命令和简写对照，运行 `mk ss --help` 查看会话命令，运行 `mk ss ct --help` 查看轮次参数。各级命令都可以独立使用全称或简写。

#### 开始会话

每个终端独立记住工作区、会话、模型、列表编号和会话首页草稿。同一终端可以用上次列表显示的序号选择对应条目。脚本需要跨进程共用同一份选择和草稿时，可设置相同的 `MOKREW_CLI_CONTEXT`。

先启动运行端。首次连接模型提供商时，用 `mk prov link <提供商> [API-Key]` 验证并保存连接。可以通过 `--key-stdin` 从标准输入读取密钥。自定义连接还需要提供 `--url`、`--protocol` 和 `--model`。

已有提供商后，可以按下面的流程选择工作区和模型，然后发送第一条消息。请根据列表结果替换示例中的序号。

```sh
mk start
mk ws ls
mk ws use 1
mk ss new
mk prov ls
mk prov use 1
mk ss mdl ls
mk ss mdl use 1
mk msg "请总结这份资料"
mk ref ./brief.md
mk msg send
```

`mk ss new` 打开会话首页，首条消息发送成功后才创建会话。用 `mk ss ls` 查看已有会话，`mk ss use 2` 切到列表中的第二个会话。用 `mk ss th ls` 查看当前模型的思考档位，`mk ss th use <档位或序号>` 选择档位。

#### 常用命令对照

| 操作 | 完整命令 | 简写 |
| --- | --- | --- |
| 查看最后一轮 | `mokrew session content` | `mk ss ct` |
| 查看第一轮 | `mokrew session content 1` | `mk ss ct 1` |
| 搜索会话 | `mokrew session list 关键词` | `mk ss ls 关键词` |
| 查看会话树 | `mokrew session tree` | `mk ss tree` |
| 重命名会话 | `mokrew session rename 名称` | `mk ss rename 名称` |
| 更换空会话的工作区 | `mokrew session move 2` | `mk ss move 2` |
| 查看消息队列 | `mokrew session queue` | `mk ss queue` |
| 查看第一轮的完整记录 | `mokrew session content 1 --full --json` | `mk ss ct 1 --full --json` |
| 查看工具输出 | `mokrew session output <资源ID>` | `mk ss output <资源ID>` |
| 列出全部轮次 | `mokrew session content list` | `mk ss ct ls` |
| 查看当前会话状态 | `mokrew session status` | `mk ss st` |
| 切换到授权模式 | `mokrew session permission approval` | `mk ss perm ask` |
| 列出提供商 | `mokrew provider list` | `mk prov ls` |
| 查看内置和已连接的提供商 | `mokrew provider list --all` | `mk prov ls --all` |
| 测试当前提供商 | `mokrew provider test` | `mk prov test` |
| 列出模型 | `mokrew session model list` | `mk ss mdl ls` |
| 列出思考档位 | `mokrew session thinking list` | `mk ss th ls` |
| 列出系统提示词 | `mokrew sysprompt list` | `mk sp ls` |
| 为新会话选择第二项 | `mokrew sysprompt use 2` | `mk sp use 2` |
| 查看当前系统提示词 | `mokrew sysprompt show` | `mk sp show` |
| 恢复默认系统提示词 | `mokrew sysprompt reset` | `mk sp reset` |
| 将上一条用户消息载入草稿 | `mokrew message edit` | `mk msg edit` |
| 把当前草稿加入队列，立即返回 | `mokrew message queue` | `mk msg queue` |
| 将草稿补充到运行中的轮次 | `mokrew message steer` | `mk msg steer` |
| 发送当前草稿 | `mokrew message send` | `mk msg send` |
| 移除第一条引用 | `mokrew reference remove 1` | `mk ref rm 1` |
| 列出待授权请求 | `mokrew approval pending` | `mk ap pend` |
| 回答提问 | `mokrew question answer` | `mk que ans` |
| 列出归档会话 | `mokrew archive list` | `mk arc ls` |
| 只读查看归档 | `mokrew archive show 1` | `mk arc show 1` |
| 查看会话工具输入 | `mokrew session input list` | `mk ss in ls` |

#### 会话与执行过程

桌面和 Web 将同一轮的思考和操作收在一行，默认收起。点击这一行可按时间查看过程，选中某项操作可查看详情。回复正文、交付的媒体和需要处理的授权或提问保持可见。

CLI 和 TUI 在对话中显示请求和回复。运行时有一行动态状态，结束后自动清除。CLI 等待回复时按 Esc 或 Ctrl+C 可以回到终端，运行端继续执行。用 `mk ss wait` 恢复等待，用 `mk ss stop` 停止当前轮次。

**`mk ss ct` 默认查看最后一轮对话**。用 `mk ss ct 1 3` 查看第一轮和第三轮。需要查执行记录时，用 `mk ss ct --tools --json` 获取工具输出预览，或用 `mk ss ct --full --json` 查看完整步骤、已记录的思考和工具调用。

#### 系统提示词

在会话首页运行 `mk sp ls` 查看列表，再用 `mk sp use 2` 选择第二项，也可以传名称或 ID。选择随当前终端和工作区的首页草稿保存。`mk sp reset` 恢复默认，保留草稿正文、引用和目标标记。`mk msg clear` 会清空整份草稿，包括系统提示词选择。

`mk sp show` 显示当前名称、语言和用途，`mk sp show --body` 查看变量替换前的原文。TUI 可在会话首页选择「系统提示词」，在「输入详情 → 系统提示词」查看原文。

首条消息发送成功后，会话绑定选定的系统提示词。已有会话只能查看，每轮继续读取绑定的提示词及其语言版本。要换用其他提示词，请用 `mk ss new` 返回首页，新草稿默认使用「默认助手」。如需创建或编辑系统提示词，可在会话中请 Agent 操作。

#### 排队与补充

桌面和 Web 的输入框右下角只有一个图标按钮。空闲时点击箭头或按 Enter 发送，Shift+Enter 换行。本轮运行时，输入框为空就显示停止方块，输入文字或添加引用后默认排队发送。在空输入框里按 Enter 不会停止任务。

点击按钮右侧的小箭头或按 Alt+↓，可以切换「排队发送」和「补充发送」，也可以保留草稿并停止本轮。切换模式后再点击主图标或按 Enter 才会发送。清空草稿、发送成功或本轮结束后，补充模式自动取消。

按 ⌘+Enter 或 Ctrl+Enter 可以直接补充。补充会交给当前轮次的下一次模型请求，不会打断正在执行的操作。「待并入」期间仍可撤回，已并入的内容会出现在对话里。

点击输入框上方的队列摘要可修改、调整顺序、撤回或移除。保存或取消排队编辑都会恢复先前的草稿。撤回到草稿会追加正文并合并引用。停止本轮时，仍在排队的普通消息会暂停，需手动继续。未送达的补充可以单独恢复到草稿或重新排队。

CLI 中，`mk msg send` 会等待执行结果，`mk msg queue` 和 `mk msg steer` 提交后立即返回。后两条命令省略正文时使用草稿和引用，直接带正文时保留现有草稿。例如先运行 `mk msg queue 检查剩余文件`，再用 `mk ss queue` 查看消息 ID。ID 在排序后保持不变。以下示例中的 ID 以实际列表为准。

| 操作 | 命令 |
| --- | --- |
| 修改正文，保留原位置和引用 | `mk ss queue edit Q2 检查剩余测试` |
| 移到队首 | `mk ss queue move Q2 1` |
| 改为补充当前轮次 | `mk ss queue steer Q2` |
| 撤回到 CLI 草稿 | `mk ss queue withdraw S3` |
| 移除一条消息 | `mk ss queue remove Q2` |
| 将未送达的补充重新排队 | `mk ss queue recover S3` |
| 暂停或继续普通队列 | `mk ss queue pause`、`mk ss queue resume` |
| 清空普通排队消息，保留补充、目标和协作请求 | `mk ss queue clear` |

#### 草稿、引用与目标

用 `mk msg edit` 载入上一条开轮消息和引用，再用 `mk msg 新正文` 修改。`mk msg send` 替换原轮次并重新执行，`mk msg clear` 取消编辑。任务运行期间，普通草稿可以用 `mk msg steer` 补充到当前轮次，用 `mk msg send` 排队等待下一轮。

`mk msg` 查看当前草稿，`mk ref ls` 查看引用，`mk sk ls` 列出可用技能。用 `mk ref sk 2` 或 `mk ref sk <技能ID>` 将技能加入草稿，作为发送后这一轮的必用技能。正文或文件名与子命令同名时，用 `--` 分隔。例如 `mk msg -- send` 将正文设为 `send`，`mk ref -- ls` 引用名为 `ls` 的文件。

```sh
mk msg "修复登录失败并验证回归测试"
mk goal set
mk msg
mk msg send
```

`mk goal set` 给当前草稿加上 `^goal` 标记，可以先标记再写正文。发送前用 `mk goal unset` 取消标记，正文和引用都会保留。只有 `mk msg send` 才会提交目标，提交时需要正文。发送后 CLI 会跟随目标检查和自动续跑。可用 `mk goal show` 查看目标，`mk goal edit <目标>` 编辑，`mk goal clear` 清除已提交的目标。

#### 归档与还原

桌面和 Web 在左侧栏头像下方提供「更多」（···）。悬停或点击即可展开图标栏，选择「归档」查看和还原会话。键盘聚焦「更多」后按 → 进入图标栏，按 Esc 收起。右键点击归档图标或按 Shift+F10 可以选择停靠位置。

`mk ss shelve` 归档当前会话，也可传入会话 ID 或 `mk ss ls` 显示的序号。`mk arc ls` 列出归档会话、所属工作区和归档时间。用 `mk arc restore <序号或ID>` 还原，`mk arc delete <序号或ID>` 永久删除。

#### 权限与授权

`mk ss perm` 查看当前权限模式。用 `mk ss perm ro` 切到只读模式，`mk ss perm ask` 切到授权模式，`mk ss perm full` 切到完全模式。

授权只会暂停发出请求的会话。桌面和 Web 的授权面板占用该会话的输入区，仍可查看历史、使用编辑器和终端、切换会话。TUI 会自动弹出授权面板，按 Esc 返回会话树。切回原会话时，如果请求仍在等待，面板会重新显示。

交互式 CLI 遇到授权时，按 `Y` 允许或 `N` 拒绝，随后自动继续等待回复。有多个选项时，按 `T` 切换授权对象，按 `S` 切换会话或工作区范围。按 Esc 退出等待后可以切换会话。用 `mk ss use <序号或ID>` 切回，或用 `mk ss wait` 恢复授权提示。当前会话需要先处理授权，才能修改草稿、目标、权限模式或模型。原草稿会保留，处理后需重新执行之前的命令。

使用 `--json` 或管道时，CLI 不会询问按键。用 `mk ap pend` 列出请求，再用 `mk ap allow 1` 或 `mk ap deny 1` 处理第一项。可记住的授权默认仅适用于当前会话。要在工作区内共享，可在 `mk ap allow`、`mk ap ls` 和 `mk ap revoke` 后添加 `--scope workspace`。Agent 发起的外部终端连接也在当前会话通过 `mk ap pend` 查看，用 `mk ap allow 1` 或 `mk ap deny 1` 处理。连接确认不保存为会话授权规则。

CLI 和 TUI 专注会话。Agent 能使用哪些终端和浏览器由实际执行任务的主机决定。SSH 会话使用远端环境。仅有 Shell 时可以执行一次性命令，有可用 PTY 时还支持后台持久终端。网页搜索和正文抓取无需图形浏览器。外部 Chrome 需要可连接的本机调试端点。

会话工具请求必填信息时，用 `mk ss in ls` 查看本会话及其子任务的请求，使用 `mk ss in accept 1 --from form.json` 提交表单，或在网页操作完成后使用 `mk ss in accept 1` 确认。拒绝使用 `mk ss in decline 1`，之后用 `mk ss wait` 查看进度。Agent 主动提出的可选问题仍使用 `mk que ls` 和 `mk que ans`。

#### 回答 AI 提问

AI 可以用 `ask_user` 询问偏好，提问期间任务继续执行，也可以照常发送消息。每次提问是一组。组内每题都要回答或跳过，然后统一提交。不同组可以单独提交或整组跳过。整组跳过后不再提示，也不会触发新回复。任务进行中提交的回答会作为补充消息送入下一次模型请求，任务结束后提交则开始新一轮。提问不授予任何操作权限。

桌面和 Web 可以在输入框上方展开或收起提问，TUI 按 F7 打开、Esc 收起。切换提问组会保留已填写的内容。CLI 用 `mk que ls` 列出各组，用 `mk que ans` 开始作答。输入 `:g` 刷新列表，`:g 2` 切到第二组，`:s` 跳过单题，`:send` 提交整组，`:skip` 跳过整组，`:q` 退出并放弃未提交的内容。也可以直接用 `mk que skip 2` 跳过上次列表中的第二组。

脚本可以用 `mk que ls --json` 获取提问 ID，再用 `mk que ans <ID> --from answers.json` 按题目顺序一次提交整组。文件内容例如 `[{"selected":["研发团队"]},{"text":"包含下周计划"},null]`，其中 `null` 表示跳过该题。用 `--from -` 从标准输入读取。

#### TUI 会话操作

在会话树按 `/` 搜索，按 Enter 进入选中的会话，按 F10 或右键打开更多操作。选择工作区后按 `n` 在该工作区开始新草稿。

TUI 输入框右侧的文字按钮会随会话和草稿切换为「发送」「停止」「排队发送」或「补充发送」。运行时按 F3 或点击按钮上的 ▾，用方向键和 Enter 选择发送模式，回到输入框后再按 Enter 发送。要保留草稿并结束本轮，在菜单里选择「停止本轮」。按 F8 可以直接补充。

在会话中按 F4 选模型，F5 选权限，F7 处理 AI 提问，F9 管理队列，F10 查看当前可用的操作。排队编辑时按 Enter 保存，Esc 取消编辑。在普通输入状态按 Esc 返回导航。

按 `:` 打开命令面板。用 `:new`、`:switch`、`:search`、`:workspace` 切换会话上下文。会话中的 `:provider`、`:model` 和 `:sysprompt` 分别对应提供商、模型和系统提示词。首页的模型选择按工作区保留，已有会话的选择只影响该会话。

用 `:edit` 载入上一条用户消息，再次执行可取消编辑。`:copy` 可选择用户消息、模型回复或代码块，剪贴板需要终端支持并允许 OSC 52。`:approval` 可查看和撤销已保存的授权。待处理的会话授权会自动打开。

本机运行端支持 `:login`、`:logout` 和 `:status`。连接 SSH 之后，账号仍由本机管理，会话任务由所选远端执行。

#### 运行端与 SSH

普通 CLI 命令和 `mk st` 使用已启动的运行端。`mk ver` 可在服务关闭时运行。

`mk start` 将本机运行端启动为后台常驻服务，等就绪后打印访问地址，再返回终端。运行端在线时，浏览器可以直接打开这个地址。桌面管理中心也可查看和复制访问地址。`mk stop` 等待服务退出。

桌面和 `mk tui` 共用同一个本机运行端。需要启动时，后台服务由实际启动它的桌面或 TUI 实例管理，随那个入口退出。运行 `mk start` 可以把已有实例原地转为常驻，保留地址、连接和会话。TUI 按 `:` 打开命令面板，输入 `quit` 后按 Enter 退出，也可使用 Ctrl+C。同一台机器只运行一个服务，正式版与开发版切换时先停止当前环境的服务。

SSH 连接由本机运行端管理，需要本机可用的系统 SSH 客户端和目标机器可用的 SSH 服务。远端需安装 Mokrew，且 SSH 登录后可以运行 `mokrew`。连接时会复用远端已运行的服务，也可以启动远端已安装的 Mokrew。

CLI 先执行 `mk start`，再执行 `mk conn devbox`。SSH 主机接受别名、`user@host` 和 `ssh://user@host:端口`。后续命令使用当前终端的目标，`mk st` 显示目标和连接状态。`mk disc` 切回本机。TUI 启动后用 `:connect` 选择主机，用 `:disconnect` 切回本机。桌面和 Web 在管理中心的「运行端」连接和断开，Web 继续打开本机的访问地址。

`mk stop` 断开本机持有的 SSH 连接并停止本机服务。要停止远端服务，在远端机器执行同一条命令。
