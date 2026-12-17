# XLSX · 写入、结构和历史

## 选择命令

- 值用原始类型。`{"kind":"sheet.setCell","sheet":"S","cell":"A1","value":12}` 写数字，布尔用 true 或 false。文本编号保留前导零，用字符串。清空值传 null，空文本传 ""。先核对格式、日期系统、验证和保护。显示值不等于存储值。
- `{"kind":"sheet.setRange","sheet":"S","startCell":"A1","values":[["地区","数量"],["北区",12]]}` 按行写矩形。先检查完整目标范围的现有内容、筛选隐藏行、合并格和表格边界。写局部数据不能重写整表。公式用 setCell 的 formula 字段。
- `{"kind":"document.batch","commands":[{"kind":"sheet.setCell","sheet":"S","cell":"A2","value":3},{"kind":"sheet.setCell","sheet":"S","cell":"A3","value":5}]}` 表示同次提交。外层传 id、revision 与唯一 requestId。关注 commandIndex、kind、sheetId 和 cell。预期值失效时重新检查整批，不盲目拆分重试。
- `{"kind":"workbook.renameSheet","sheetId":"S","name":"明细"}` 按节点改名。结构命令多用 sheetId。增删行列、合并、排序、复制和重命名前后检查公式、命名区域、表、图表数据、引用和隐藏区域。丢弃被合并内容须明确授权。跨文件复制使用 workbook.copyWorksheetFrom，两个文档必须均已授权并锁定当前版本。
- `{"kind":"sheet.manageStructuredTable","sheetId":"S","action":"create","range":"A1:B4","header":true,"name":"Sales"}` 前先检查表头、重名和相交。交付前复读 tables、相关公式和筛选范围。

## 协议和恢复

[命令参数](commands.md) 仅列 Agent 可请求的命令。优先使用当前读取结果和命令可用性。示例为普通无版本命令。有明确版本要求时，commandVersion=1 必须选与字段集合完全相符的一条 argumentProfile。batch 的子命令也遵从父版本。例 `{"kind":"sheet.setCell","commandVersion":1,"argumentProfile":"cell=string,sheet=string,value=number","cell":"A1","sheet":"S","value":12}`。标签描述类型或取值，array1 为单项数组，arrayN 为多项数组，area 为区域地址，normal 为普通公式对象。传实际参数。未知版本和必需特性不能降级绕过。

只有 XLSX 通过该工具提供历史方向。先看当前 revision、canUndo 或 canRedo，确认最近操作确为本次目标。`document_edit({"id":"DOC","revision":1,"direction":"undo"})`，再读后按新 revision 提交 redo。不得并传 command 或 edit。共享稿须避免撤回他人操作。

[指南](guide.md) · [通用命令字段](../common/command.md)
