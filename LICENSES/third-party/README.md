# 第三方材料与发行核验 / Third-party distribution

Mokrew 自有部分遵循根目录的 Mokrew License。陈建东确认原 Echo Ink Studio 项目中的自有实现归其所有，已并入 Mokrew。历史文档标识仅用于兼容。第三方来源的字体、编码表、库和图形仍保留各自权利。独立 Growth 保留作者提供的许可。商业订单不能替代第三方要求的授权，亦不限制第三方明确授予的修改、调试、获取源码和再分发权利。

Mokrew License governs the applicable first-party code. Independent Growth packages keep their authors’ licenses. The terms of each third-party work govern its use, including any rights to source, modification, debugging and redistribution. A commercial order for Mokrew cannot substitute for any required third-party permission.

## 使用者 / Users

在管理中心的「关于 Mokrew」选择第三方声明、组件及对应源码、CycloneDX SBOM 或已安装的 Growth。输入组件名或作者可筛选声明，下载保留完整文本。外部插件的正文仅在本机受控接口中按安装版本读取。命令行和无界面版支持以下入口。

The About panel includes searchable notices, component sources, a software bill of materials and installed Growth licenses. The command line works without the desktop application.

```sh
mk license --third-party
mk license --source --json
mk license --components --json
mk license --sbom --json
```

源文件入口见 [archives.json](sources/archives.json)，构建与动态库替换说明见 [README.txt](sources/README.txt)。正式发行页与安装文件同时提供对应源码包。离线分发时一并交付。请勿将仅限个人保管的凭证、签署材料或订单放入该目录。

## 维护者 / Maintainers

[registry.json](registry.json) 将补充文本、适用版本、使用者、平台与源码要求关联起来。[assets.json](assets.json) 固定原始资源及关键转换代码的摘要。修改或新增材料时，先核实许可、版权、修改状态和适用范围，在相应目录保留完整上游文本，再更新登记和摘要。只在确认版本和内容一致后更新固定值。正文、源码清单和资源摘要随 Git 保存，源码归档缓存在 `dist/vendor/third-party`。

The registry supplements license files from actual package inputs. Review version changes before updating any pins. The first esbuild pass preserves the resolved package paths and texts in each `.LICENSE.txt`. The final pass follows those paths even when it inlines the earlier bundle into a standalone Growth. System components and tools absent from the product are excluded. The native supplier graph is identified separately from runtime dependencies.

```sh
npm run license:check
npm run build
npm run license:check -- --tree dist/tree
npm run license:inventory
npm run license:audit
npm run license:sbom
npm run license:report:distribution
npm run license:sources
npm run license:release
npm run license:pack -- @mokrew/seed dist/packages
node scripts/growth.mjs pack packages/growth.document.pptx dist/packages/slides.growth
npm run license:verify -- dist/packages/*.growth dist/packages/*.tgz
npm run build -- --profile=headless
npm run license:verify -- dist/tree-headless
```

`license:report` 保持原有工作区条款报告用途。`license:release` 输出本次构建的双语核验结果、声明包与 SBOM。`license:sources` 需要 Python 3 与 curl，优先使用已校验缓存，校验失败即停止。运行产品、普通构建、阅读许可均无需下载对应源码。Gitiles 下载的 tar 时间戳会变化，校验采用保留相对路径、执行位和内容的规范化 tar。打包机还需检查安装后的目录，例如 `npm run license:verify -- --installed /opt/mokrew`。

For a designated release, build from a clean commit. Verify each installed application, the headless tree, official standalone Growth archives and npm tarballs. Publish checksums together with the exact project archive, third-party sources, notices and platform bills of materials. Test access from the recipient’s distribution channel. A local checkout or a hash alone does not establish that a recipient has access. Private contracts, grants and signing keys stay outside this directory.

### 重建 PDF 资源 / Rebuilding PDF assets

常规构建使用已登记的 `packages/growth.document.pdf/assets/codecs/mokrew-pdf.wasm`。PDF.js 仅供独立对照测试。更新编解码器时，以 Rust 1.99.1 和 `wasm32-unknown-unknown` 目标运行 `node scripts/build-pdf-codecs.mjs`。依赖版本和校验值见 [Cargo.lock](../../scripts/pdf-codecs/Cargo.lock)。

重建字体表时，把 [ReportLab 4.4.4 源码包](https://pypi.org/project/reportlab/4.4.4/#files)、[glyphlist.txt](https://github.com/adobe-type-tools/agl-aglfn/blob/master/glyphlist.txt) 和 [zapfdingbats.txt](https://github.com/adobe-type-tools/agl-aglfn/blob/master/zapfdingbats.txt) 放在同一目录。运行 `python3 scripts/pdf-font-tables.py <目录>`，脚本会在生成前核对三份输入的 SHA-256。更新材料后核对 `assets.json` 和 `registry.json`，再运行 `npm run license:check`。

Normal builds use the pinned WebAssembly module. Only comparison tests use PDF.js. To reproduce the module, run `node scripts/build-pdf-codecs.mjs` with Rust 1.99.1 and the `wasm32-unknown-unknown` target. To regenerate the tables, place the three linked source files in one directory and run `python3 scripts/pdf-font-tables.py <directory>`. Check the recorded hashes and notices before releasing changes.

## 来源与修改记录 / Provenance and changes

- ECMA-376 第五版的 Strict、Transitional、样式和艺术边框附档按原字节保存。仅用于对应格式的解析、验证和绘制。适用说明见 [Ecma 默认版权文本](standards/ecma.txt) 第 (iv) 项和各资源旁的 SOURCES.md。艺术边框只作为 Word 内置样式实现交付，不另作图片库授权。商业渠道应核实实施范围，另行提取、独立售卖或用于宣传需要单独审查。
- DrawingML 形状基础来自 Ecma 2016 年版附件。向上箭头由向下箭头镜像并调整路径绕序得到。矩形标注线使用边缘裁剪，椭圆标注线用两个半径和方向求交，圆形箭头避免退化半径。ISO/IEC 29500-1 第五版只作为互操作比对依据。独立的标准参考附件不进产品。回归入口为 `scripts/check-pptx-annex-h.mjs`、`scripts/docx-checks/preset-annex.mjs` 和 `scripts/xlsx-checks/drawing-annex.mjs`。
- W3C 原档和加载时的调整见 [W3C 许可](standards/w3c.txt)。PDF 字体数据来自 [Adobe](datasets/pdf-tables.txt) 和 [ReportLab](datasets/reportlab.txt)。JBIG2 和 JPEG 2000 解码使用 [Hayro](native/hayro.txt)，JPEG 解码使用 [jpeg-decoder](native/jpeg-decoder.txt)，ICC 色彩转换使用 [QCMS](native/qcms.txt)。PDF 标签层次按行内、块级、表格、列表、注音及特殊容器分别计算，兼容性对照为 [ISO 32000-2 Annex L 更正](https://pdf-issues.pdfa.org/32000-2-2020/clauseAnnexL.html)、[ISO/TS 32005 更正](https://pdf-issues.pdfa.org/32005-2023/clause07.html) 和 [PDF Association Tagging PDF School](https://taggedpdfschool.pdfa.org/)。不附带网站数据库或标准正文。
- PPTX 与 DOCX 的 OpenCC 词典来源按版本分开。DOCX 上游声明了 opencc-data ~1.0.7，保留该系列的 Apache 文本。不能由这个版本范围推定上游当时的确切补丁版本。DOMPurify 采用可选的 Apache-2.0 授权。
- Fira Code、Sarasa、TeX Gyre 与 KaTeX 字体分别保留许可。`fsType` 仅是技术限制。文档预览、编辑、子集化、位图使用与单独导出字体分开判断。用户提供的字体仍应遵守实际授权。
- 文件类型关联保留 Material Icon Theme 的 MIT 声明。`scripts/file-type-icons.mjs` 绘制通用文档、代码、媒体和数据图形，替代选定的供应商品牌图样。Codicons 用于 Monaco 编辑器，见 [图形署名及许可](icons/codicons.txt)。Mokrew 自身字标和图形的 SVG 源文件与摘要随仓库保留。商标名称仅用于识别，不表示认可或合作。
- [Mermaid 内联版本清单](software/mermaid.json) 根据实际 ESM 源映射核验。[@napi-rs/canvas 清单](native/canvas.json) 保留上游原生构建记录，包含构建工具和宏。四个 MPL 条目的源码全部提供。SBOM 中的 `canvas-build` 不代表这些记录全都是静态链接组件。
- QPDF 使用上游平台包。Windows 仅包含主程序、qpdf30 及三个必要运行库。MSYS2 16.2.0-4 中 libgcc 与 libstdc++ 的二进制摘要分别为 `d7e343dd266747177c3699bc3201ea36eceef158e98530e089263bc55bb2a6d7`、`494bd9045948198ef4d3bc838c7362d4cfd49c890b439c096b1817aa7c7fa6ff`。终端保留 winpty、ConPTY 与 OpenConsole 的独立声明。
- Electron 与 Chromium 原有材料随桌面程序保留。FFmpeg 随 Electron 动态装载，源码附件补充 Chromium 精确修订、构建配置及 Electron 补丁。更换发行渠道、签名方式、编解码器或目标地区时需复核动态库替换、专利和其他当地条件。无界面版不引入 Electron。
- 依赖声明、文件校验与回归测试用于核对交付内容。它们不能替代权属证明、专利分析、商标检索、特定市场或第三方服务的授权审查。

Original Office archives are retained for format implementation. Geometry adaptations and PDF structure rules are implemented in Mokrew. Vendor font and icon terms remain separate from the surrounding code. Supplier build records may include tools and macros. Verify asset rights, patents, marks, signing conditions and channel-specific terms for the actual distribution. A passing technical check is not legal clearance.
