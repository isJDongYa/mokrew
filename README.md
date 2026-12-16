# Mokrew 墨伴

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

### 本地体验包

运行 `npm run package`。macOS 产物是 `release/mokrew.app`，Windows 和 Linux 产物是 `release/` 下对应平台的可运行目录。本地与正式发布共用应用包的组装逻辑，包内命令是 `mokrew` 和 `mk`。

本地目录里还有 `start-mokrew` 和 `start-mokrew-dev` 两个启动脚本，扩展名按平台分别为 `.command`、`.cmd` 或 `.sh`。正常启动使用默认的数据目录，开发脚本为同一个应用设置 `~/.mokrew-dev`。打包后自动注册包外的 `mokrewd` 和 `mkd` 入口，macOS 和 Linux 使用软链接，Windows 使用命令转发。通过 `mokrewd tui` 或 `mkd tui` 打开开发环境的 TUI。

### GitHub 发布

GitHub Actions 在三个目标平台构建和运行测试。`v<版本>` 标签生成 macOS arm64 DMG、Windows x64 安装程序和 Ubuntu x64 DEB，通过包内 CLI、TUI 和桌面启动检查后，统一发布到 GitHub Releases。macOS 发布需要工作流里的 `APPLE_*` 签名和公证密钥配置。

正式版 CLI 命令为 `mokrew` 和 `mk`。macOS 将 DMG 内的应用拖入「应用程序」，在「工具」菜单安装命令行入口。Windows 和 Ubuntu 的安装包会提供命令行入口。运行 `mokrew tui` 可以进入终端工作台。

### 命令行

每个终端会记住各自的工作区、会话、模型选择、列表编号和会话首页草稿。不同终端可以共用同一个运行端，也可以各自进入不同的会话。`session new` 打开当前工作区的会话首页，首条草稿被接收时才创建会话。列表里的序号可以直接用于对应的选择命令。

```sh
mokrew workspace list
mokrew workspace use 1
mokrew session new
mokrew provider list
mokrew provider use 1
mokrew session model list
mokrew session model use 1
mokrew message "请总结这份资料"
mokrew reference ./brief.md
mokrew message send
```

提供商通过 `mokrew provider link <提供商> [API-Key]` 连接，验证成功后会保存。自定义连接可以指定 `--url`、`--protocol` 和 `--model`，也可以用 `--key-stdin` 从标准输入读取密钥。`mokrew session thinking list` 显示当前模型的思考档位，`mokrew session thinking use <档位或序号>` 选择档位。

`mokrew session shelve` 归档当前会话，也可传入 `session list` 显示的序号或会话 ID。`mokrew archive list` 显示已归档的会话名、工作区和归档时间。`mokrew archive restore <序号或ID>` 还原会话，`mokrew archive delete <序号或ID>` 永久删除。

`mokrew skill list` 列出技能及其序号。可用 `mk ref skill 2` 或 `mk ref skill <技能ID>` 把技能加入当前草稿，作为发送后的本轮必用技能。

用 `mokrew goal set` 给当前消息草稿加上 `^goal` 标记。可以先标记再写正文，也可以先写正文再标记。用 `mokrew message` 查看正文、标记和引用，用 `mokrew status` 查看草稿摘要。

```sh
mokrew message "修复登录失败并验证回归测试"
mokrew goal set
mokrew message
mokrew message send
```

只有 `mokrew message send` 才提交草稿。目标草稿需要正文，发送后 CLI 会跟随目标检查与自动续跑。发送前可用 `mokrew goal unset` 移除标记，正文和引用都会保留。发送后用 `mokrew goal show` 查看目标，用 `mokrew goal edit <目标>` 编辑，用 `mokrew goal clear` 清除已提交的目标。

等待回复时按 Esc 或 Ctrl+C 可以回到终端，运行端会继续处理当前轮次。`mokrew session status` 查询运行状态，`mokrew session wait` 恢复等待，`mokrew session stop` 停止活动轮次。`mokrew session content` 查看最近一轮，`mokrew session content list` 列出轮次，随后可以用 `mokrew session content 1` 查看指定轮次。

授权只会暂停发出请求的会话。桌面和 Web 的授权面板占用该会话的输入区，仍可查看历史、使用编辑器和终端、切换会话。TUI 会自动弹出授权面板，按 Esc 返回会话树。切回原会话时，如果请求仍在等待，面板会重新显示。

交互式 CLI 遇到授权请求时，按 `Y` 允许或 `N` 拒绝，随后自动继续等待回复。可选时，按 `T` 切换授权对象，按 `S` 切换当前会话或工作区。按 Esc 退出等待后，可以切换会话。用 `mokrew session use` 切回原会话或运行 `mokrew session wait` 会恢复待处理的授权。此时编辑或发送草稿、修改目标或切换权限模式和模型都要先处理授权。原草稿保留，处理完需要重新执行之前的命令。

使用 `--json` 或管道时，CLI 不会询问按键。用 `mokrew approval pending` 列出当前会话的请求，用 `mokrew approval allow 1` 或 `mokrew approval deny 1` 处理第一项。可记住的授权默认仅适用于当前会话。需要共享时，可在 `approval allow`、`approval list` 和 `approval revoke` 后添加 `--scope workspace`。外部终端连接请求通过 `mokrew terminal status` 查看，通过 `mokrew terminal approve <id>` 或 `mokrew terminal deny <id>` 处理。

普通 CLI 命令和 `mokrew status` 使用已启动的运行端。`mokrew version` 可在服务关闭时运行。

`mokrew start` 将本机运行端启动为后台常驻服务，等就绪后打印访问地址，再返回终端。运行端在线时，浏览器可以直接打开这个地址。桌面管理中心也可查看和复制访问地址。`mokrew stop` 等待服务退出。

桌面和 `mokrew tui` 共用同一个本机运行端。需要启动时，后台服务由实际启动它的桌面或 TUI 实例管理，随那个入口退出。运行 `mokrew start` 可以把已有实例原地转为常驻，保留地址、连接和会话。TUI 按 `:` 打开命令面板，输入 `quit` 后按 Enter 退出，也可使用 Ctrl+C。同一台机器只运行一个服务，正式版与开发版切换时先停止当前环境的服务。

SSH 连接由本机运行端管理，需要本机可用的系统 SSH 客户端和目标机器可用的 SSH 服务。远端需安装 Mokrew，且 SSH 登录后可以运行 `mokrew`。连接时会复用远端已运行的服务，也可以启动远端已安装的 Mokrew。

CLI 先执行 `mokrew start`，再执行 `mokrew connect devbox`。SSH 主机接受别名、`user@host` 和 `ssh://user@host:端口`。后续命令使用当前终端的目标，`mokrew status` 显示目标和连接状态。`mokrew disconnect` 切回本机。TUI 启动后用 `:connect` 选择主机，用 `:disconnect` 切回本机。桌面和 Web 在管理中心的「运行端」连接和断开，Web 继续打开本机的访问地址。

`mokrew stop` 断开本机持有的 SSH 连接并停止本机服务。要停止远端服务，在远端机器执行同一条命令。

运行 `mokrew --help` 或 `mokrew <命令> --help` 查看完整用法。需要让多次脚本调用共用一个上下文时，可设置相同的 `MOKREW_CLI_CONTEXT`。简写包括 `ws`、`ss`、`msg`、`ref`、`session ct` 和 `ss perm`。
