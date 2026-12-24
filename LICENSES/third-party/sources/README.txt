Mokrew third-party source links / 第三方源码链接

Each entry in archives.json links to an upstream file for a specific build.
The packaged notices and components.json include only the selected components.
Check direct downloads with SHA-256 where provided. Generated tar archives
can vary by timestamp or directory layout. Use their pinned source revisions.
Third-party terms and notices apply independently of the Mokrew License.

archives.json 列出上游文件的下载链接。包内声明和 components.json 按实际组件
选取链接。固定文件可用 SHA-256 核验。动态生成的 tar 包可能包含不同的时间戳或
目录结构，请核对清单所列的源代码修订。第三方许可与署名要求独立适用。

FFmpeg

Electron 45.2.3 uses Chromium 156.0.8078.80 and FFmpeg revision
9db86ce5b5b454dfc96c435f9f0723012980c37f. The FFmpeg links include the
Chromium source, DEPS, build files and media configuration. The Electron
tag contains DEPS, build/args and patches/ffmpeg/.patches. Follow Electron's
build instructions for the same tag and target. A synchronized Electron
checkout already applies the patches. For standalone FFmpeg source, apply
the four linked patches once in the order recorded in .patches.

Users may replace the shared library with an interface-compatible build
and debug their changes. Local re-signing may be needed on macOS.

FFmpeg 条目列出 Chromium 中的源代码、依赖、编译配置和 Electron 补丁。
按对应版本和目标架构构建。已同步的 Electron 工作区会自动应用补丁。
单独下载原始源码时，按 patches/ffmpeg/.patches 的顺序应用四个补丁。
用户可以替换接口兼容的动态库并调试修改。macOS 用户可能需要在本地重新签名。

MTX and Canvas

The links cover the unmodified TypeScript source for mtx-decompressor and
the MPL-2.0 Rust crates in the Canvas supplier's inventory. A .crate is a
gzip-compressed tar archive. The inventory includes build tools and macros.

链接指向未经修改的演示文稿字体解压器源码和画布构建清单中的 MPL-2.0 组件。
.crate 文件为 gzip 压缩的 tar 包。供应商清单包含构建工具和宏。

Source inquiries / 源码咨询
jidon.j.chen@gmail.com
