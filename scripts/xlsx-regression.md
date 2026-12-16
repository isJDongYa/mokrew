# XLSX 本机回归

在仓库根目录使用 .node-version 指定的 Node，准备好项目依赖。可移植层只使用生成数据和仓库里的测试向量。

~~~sh
npm run build
npm run typecheck
node scripts/check-xlsx-tier.mjs core
node scripts/check-xlsx-tier.mjs extended
~~~

核心层检查解析、AST、预览和编译依赖，实际执行每个本地函数的七类输入，保存前记录求值器调用，重开后核对公式与结果。扩展层追加五组资源基准。没有本机档案时，只能报告相应层的结果。

## 使用本机样本和产品保存件

先设置 DESIGN 指向包含 core list、core list2、core list3 和 XLSX差异清单的 design 目录。LIBRARY 指向 __echoink_document_fixtures__ 的上一级目录。全量流程需要可信的本机测试资料、Python 3.11 以上、Bash、Git 和项目依赖，按指定机器与输入的基线检查资源预算。

~~~sh
id="$(date +%Y%m%d-%H%M%S)-xlsx"
bash scripts/run-xlsx-acceptance.sh "$DESIGN" "$LIBRARY" "$id"
out="$DESIGN/core list2/验收/$id"
node scripts/validate-xlsx-engine.mjs "$out"
node scripts/validate-xlsx-round-two.mjs "$out" --check-docs
~~~

每次写入全新目录。失败时保留目录和原始日志，排查后换新名称运行。封存前检查 160 + 64 项的逐项依据、独立构建、所有适用脚本和故障注入。验收摘要绑定提交、工作树内容、构建、输入与输出。重查时使用采集时对应的源码、Node 与构建。验证历史证据时，分别向两个校验器提供原始首轮和第二轮目录。历史版本只认固定摘要，不能进入现版发布流程。

只有私有样本库时，以下命令仍可运行四组检查。目标必须是新目录。

~~~sh
python3 scripts/run-xlsx-corpus.py "$LIBRARY" "$OUTPUT" --full
node scripts/check-xlsx-function-matrix.mjs "$OUTPUT/matrix"
node scripts/check-xlsx-regression.mjs "$OUTPUT/matrix" "$OUTPUT/transactions.tsv"
~~~

## 变更和复核

- 首轮 424 个实机样例和第二轮 477 个实机样例各有固定的输入、名称和保存件。新增函数在 xlsx-regression-contract.mjs 的 additions 登记引入轮次、公式和独立预期，保留原先两个样本集。变更参数范围时同时核对清单、求值器和各个边界。
- 测试向量文件 xlsx-k2-expressions.json 保存第二轮已经实际调用的主表达式。原始、省略、错误、空白、引用、数组和易变上下文都要进入受测函数。能重开不能单独证明数学结果正确，数值参考和实机差异分别检查。
- External 使用封存的真实输入及保存件。输入、应用版本、字段绑定或输出语义变化时会阻止沿用旧结论。用新副本执行实机操作，保留旧件，独立核对后再更新对应版本的预期。X14 用分数运算复核大数抵消。X15 独立解包核对图表、绘图、关系和主题。
- 工作流对相关 PR、分支推送执行核心层，每周及手动运行扩展层。可信离线运行器使用 xlsx-offline 标签。配置 XLSX_LIBRARY 和 XLSX_DESIGN 后运行完整本机检查。仅配置库时，另设 XLSX_REPORTS 存放四组检查的输出。私有文件留在本机。外部 PR 不触发离线任务。
- 发布只读。XLSX_RELEASE_EVIDENCE 指向本机 core list2/验收，子目录名与标签一致。独立评审提供 release-review.json，包含 reviewedBy、reason、release、productVersion、baselineSha256 及绑定验收摘要文件的 acceptanceSha256。另需 XLSX_REVIEWED_BASELINE、XLSX_K3_CAPTURE、XLSX_K3_REVIEWED_BASELINE、XLSX_K3_REVIEW。使用 node scripts/check-xlsx-tier.mjs release "$out" 核验。未签署、工作树不干净、证据丢失或版本错配均阻止放行。工具不会代签或上传工作簿。
