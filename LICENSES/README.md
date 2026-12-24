# Mokrew License 1.0

© 2026 陈建东（Chen Jiandong） · [唯一官方 GitHub 仓库](https://github.com/isJDongYa/mokrew) · [授权与源码联系](mailto:jidon.j.chen@gmail.com)

许可人随材料提供本许可证或明确指定适用时，按该材料所对应的许可文本确定授权范围。根目录 [NOTICE](../NOTICE) 记录发行来源。仓库中有权许可的源代码、构建脚本、文档、官方组件和相应制品在指定范围内适用。第三方材料及其适用许可见[声明清单](third-party/README.md)。本说明不增加许可义务。

The English and Chinese versions have equal authority. Coverage follows the terms the Licensor supplies with or expressly designates for the materials. Third-party materials retain their own terms. This guide does not add obligations.

- 正文 [中文](../LICENSE.zh-CN) · [English](../LICENSE)
- A、B、AB 商业授权与订单 [中文](commercial/Commercial-Grants.zh-CN.txt) · [English](commercial/Commercial-Grants.txt)
- C 贡献者著作权转让及许可协议 [中文](contributor/MCCALA.zh-CN.txt) · [English](contributor/MCCALA.txt)
- D 来源声明模板 [中文](notices/Notices.zh-CN.txt) · [English](notices/Notices.txt)
- 适用说明 [中文](guidance/Guide.zh-CN.txt) · [English](guidance/Guide.txt)
- 36 个案例 [中文](guidance/Examples.zh-CN.txt) · [English](guidance/Examples.txt)
- 发布核对清单 [中文](guidance/Release-Checklist.zh-CN.txt) · [English](guidance/Release-Checklist.txt)

## 查看、下载与确认

管理中心的「关于 Mokrew」提供双语文本、来源、第三方声明、下载及本机授权管理。浏览或启动导览不会生成确认。确认前请阅读收费、服务、复刻、源码、终止、责任及其他重大条款。异议可通过上方邮箱联系。个人软件许可确认不能替代单位订单或贡献签署。

```sh
mk license
mk license --lang zh-CN
mk license --notice
mk license --source --json
mk license --third-party
mk license --components --json
mk license --sbom --json
mk license --document MCCALA --lang zh-CN
mk license --document Commercial-Grants
mk license status
```

HTTP 服务公开只读的 `/license`、`/license/zh-CN`、`/license/notice`、`/license/third-party`、`/license/source`，以及 `/license/MCCALA-en` 等文档。无界面代处理须将适用入口送达客户。发行清单绑定提交和许可文本摘要。未提交的本地开发构建展示源码联系渠道，不能以其作为正式发布制品。正式发行需验证实际接收者可以取得对应源码，保留备用入口并按各个构建履行第 10 条。

核对当前条款摘要后，可使用 `mk license accept <termsId> <姓名> <本人或代表权限> --lang zh-CN` 明确确认。确认资料及订单仅保存于运行端数据目录下的 `data/licenses/records.json`，受本机访问权限保护。运行端默认目录为 `~/.mokrew`。保留必要的记录并按约定管理、更正或删除。不得公开记录文件。

## 官方文本修订与独立商业许可

陈建东本人有权修改官方许可文本的任意内容，也可为同一版本与指定个人、公司或其他组织另签独立商业许可。协议明确排除 Mokrew License 时，约定范围内的许可条件完全按独立协议执行，无须填写 A、B 或 AB。更新官方文本或另行授权本身不改写已经生效的约定。详见[第 12.3 至 12.5 款](../LICENSE.zh-CN)。

Chen Jiandong alone may revise any part of the official license text. He may separately license the same release to specified individuals, companies or other organizations. An independent commercial agreement that expressly excludes the Mokrew License alone sets licensing terms within its scope, without A, B or AB. Revisions and separate grants do not by themselves change binding agreements. See [§§12.3–12.5](../LICENSE).

以下离线核验流程用于依据 Mokrew License 签发的商业订单。凭证绑定签发时的条款摘要 `termsId`。独立协议的授权范围按协议本身核对。

## 商业授权与离线核验

先通过邮箱联系并按 A、B、AB 核定。请勿在公开 Issue 上传财务、身份或订单材料。以下示例只展示操作。

```sh
mk license quote 500000 21
mk license verify /path/to/order.mokrew-grant
mk license import /path/to/order.mokrew-grant
mk license seat add ORDER-1 internal user-01
mk license seat replace ORDER-1 internal user-01 user-02 离职交接
mk license check ORDER-1 internal user-02 office
mk license seat remove ORDER-1 internal user-02
mk license seat add ORDER-2 special operator-01
mk license check ORDER-2 special operator-01 cloud service
```

报价命令按输入的美元总流水和人数估算普通月份的内部席位，不自动授予权限。签发方按第 5、6 条逐月核实控制组、全部业务流水、人员变化和 A、B 重叠范围。超过 500,000 美元且无过渡时无免费席位。首次越线原席按原条件最多 30 天，新增席另核。使用北京时间。恢复、续期和变更另签相应期间的凭证。专项权利仅限订单写明的范围。

一台运行端离线核对签名、适用软件及条款版本、时间、席位、部署标识和专项权利。人员使用不含敏感信息的稳定标识。撤权不会清空当月已使用的席位，真实替换需给出原因。集成方可在商业任务前运行 `mk license check`，返回非零时不得依赖该凭证。多台离线设备的合并用量、实际用途、付款、身份、提前终止和例外应由签发方与客户依订单另核。本机记录并非实时联网审计。普通个人使用可离线进行。

## 签发方

仅由陈建东或其有权代表签发。先私下完成实际订单并核对权利。私钥存放在签发机的 `~/.config/mokrew-issuer/<key-id>.pem`，不应进入源码、CI、安装包或客户设备。限制访问并离线备份。新增签发人时才运行 `npm run license:issuer -- init <key-id>`，将公钥随新版本可信发布。删除旧公钥会影响旧凭证的核验，轮换前须制定存量方案。私钥泄漏应立即停用并通知有关方。签发机的 allocations.json 单独记录订单摘要和控制组占用，拒绝重号改签、同期免费席位超过 20 和重复过渡。请与私钥分开安全备份，多个代表签发时须统一核对台账。若输出写入失败，使用完全相同的订单重新导出到新文件。

以下仅为内部使用订单的数据格式。版本和日期须按该笔授权填写。金额单位为美分。用 `npm run license:report` 确定 termsId。订单和凭证文件必须存放在仓库外。

```json
{
  "order": "ORDER-1",
  "holder": "Example",
  "group": "GROUP-1",
  "deployment": "office",
  "version": "<software version>",
  "termsId": "<current termsId>",
  "from": "<YYYY-MM-DD>",
  "until": "<YYYY-MM-DD>",
  "internal": {
    "seats": 21,
    "free": 20,
    "receiptsUsdCents": 50000000,
    "reviewMonth": "<YYYY-MM>"
  }
}
```

过渡期订单可在 internal 内加入 `"transition":{"firstCrossing":"<YYYY-MM-DD>","existingSeats":18}`。受保护原席的免费数不能大于原席数量。B 订单单独或同时提供 `"special":{"rights":["service"],"scope":"Tenant A","operators":4,"zeroFee":false}`。权利枚举为 service、distribution、embedding、resale、white-label。报价、收费、源码例外等依实际双方文件确定。

```sh
npm run license:issuer -- issue mokrew-2026 /private/order.mokrew-order /private/order.mokrew-grant
```

## 维护与发行

根目录 LICENSE 和 LICENSE.zh-CN 为唯一维护源。新增官方包须在 policy.json 中登记。外部 Growth 由作者决定许可，不纳入官方同步。仅复制白名单中的空白附件。签署文件、订单和私钥一律不得放入发行材料。

新增自有源码后运行 `npm run license:sync` 写入英文许可头。同步会保留解释器指令、编码和换行符，并跳过第三方材料与不支持注释的格式。`npm run license:check` 检查源码，`npm run license:verify -- <路径>` 检查构建目录、桌面应用、Growth 或 npm 归档中的声明。完整条款以随包提供的 LICENSE 和 LICENSE.zh-CN 为准。

Run `npm run license:sync` after adding first-party source files. It preserves interpreter directives, encoding declarations and line endings, and skips third-party materials and formats that do not support comments. Use `npm run license:check` for sources and `npm run license:verify -- <path>` for a built Tree, app, Growth or npm archive. The bundled LICENSE and LICENSE.zh-CN contain the full terms.

```sh
npm run license:sync
npm run license:check
npm run build
npm run license:check -- --tree dist/tree
npm run license:pack -- @mokrew/seed
npm run growth -- pack packages/growth.document.xlsx dist/growths/xlsx.growth
```

独立 npm 归档使用 license:pack，以便附上完整附件。正式发布前核对干净的 Git 提交、第三方组件、目标平台、许可版本、变更记录及源码可用性。标签构建会生成对应提交的源码归档。通过 GitHub 发布或镜像时，确认接收者能访问完整地址并具备停服后的获取途径。
