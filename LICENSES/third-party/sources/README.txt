Mokrew third-party sources / 第三方对应源码

Use the archive matching your release. The source for Mokrew itself is in
the separately supplied project archive. archives.json records each source,
URL, length and SHA-256. For Gitiles, the recorded checksum is for the
included .tar file. The downloader normalizes changing timestamps without
changing file contents, modes or paths. Keep each upstream license and
notice. No Mokrew commercial grant is needed to exercise the rights granted
by those third-party licenses.

请选择与发行版本相同的源码包。Mokrew 自身源码另行提供。archives.json 逐项
记录来源、长度、下载地址及 SHA-256。Gitiles 归档使用去除可变时间戳后的 tar
校验值，保留文件内容、权限及路径。请保留各组件的许可和署名。用户行使第三方
许可授予的权利无需另购 Mokrew 商业授权。

ffmpeg/

Electron 45.2.3 uses Chromium 156.0.8078.80 and FFmpeg revision
9db86ce5b5b454dfc96c435f9f0723012980c37f. Extract electron-build.tar
and consult DEPS, patches/ffmpeg/.patches, build/args/all.gn and
build/args/release.gn. Chromium inputs include chromium-DEPS, the build/
and media/ffmpeg/ source trees and media/media_options.gni. ffmpeg.tar is
the original Chromium third_party/ffmpeg tree, with configure, generated
platform settings, source lists and BUILD.gn. The file named ffmpeg records
the four upstream patch names in order.

Use Electron's source build procedure for this tag and target architecture.
In a synchronized Electron checkout the patches are applied automatically.
For a fresh extraction of ffmpeg.tar, run git apply on the four adjacent
.patch files in the listed order from its root. Do not apply a patch twice.
Use the Electron release configuration with is_component_ffmpeg = true.
Build the ffmpeg target using the matching GN and Ninja toolchain.
https://www.electronjs.org/docs/latest/development/build-instructions-gn

The runtime uses a shared library. For local testing, close the application,
work on a private copy and use a compatible library for the same ABI and
architecture. The library is ffmpeg.dll on Windows, libffmpeg.so on Linux
or Contents/Frameworks/Electron Framework.framework/Libraries/libffmpeg.dylib
on macOS. A changed bundle may need to be re-signed locally, including its
nested code. The publisher's signature cannot authenticate a modified copy.

ffmpeg.tar 为未打补丁的源文件。按 ffmpeg 清单顺序应用四个补丁，已同步并打过
补丁的 Electron 工作区无需重复操作。使用同一目标架构及发布配置构建 ffmpeg。
用户可以依法在自己的副本中替换接口兼容的动态库并进行调试。变更后的程序可能
需要由用户重新签名。原发行签名不适用于用户修改后的副本。

mtx/ and canvas/

mtx.tar.gz contains the TypeScript source of mtx-decompressor 1.9.0.
The four .crate files are original Rust source archives for the MPL-2.0
entries in the native canvas supplier's build inventory. A .crate is a
gzip-compressed tar file. Build tools and macros in the inventory may not
be linked into the application. The source archives retain upstream terms.
MPL-covered files were not edited by Mokrew.
演示文稿字体解压器及画布构建清单中的四个 MPL 组件均提供上游源码。构建清单
包含工具和宏，不代表其中每一项都链接在程序中。

win-gcc/

The Windows QPDF build uses the MSYS2 16.2.0-4 libgcc and libstdc++ DLLs.
The MSYS2 source package includes PKGBUILD, original sources and patches.
Use the MINGW64 environment and that recipe to build the libraries.
Windows 运行库源码包包括 MSYS2 构建配方、源码和补丁，适用于 QPDF 的两个
GCC 动态库。其他平台不携带这两个动态库。

For a missing source file contact jidon.j.chen@gmail.com.
如有源码缺失，请联系 jidon.j.chen@gmail.com。
