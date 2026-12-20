# XLSX 回归

从工作树根目录执行。使用仓库指定的 Node 版本，先完成依赖安装和构建。每次选用新的输出目录。保存构建的 tree-lock.sha256、脚本版本、输入摘要、日志和实际工作簿。回归完成后还要比较原件摘要。

## 引擎与公式

```sh
node scripts/check-xlsx-tier.mjs core "$OUT/core"
```

入口检查层间依赖，运行函数矩阵、回归断言、模型和样本检查。单独查公式时，将下列两步指向同一份新矩阵。

```sh
node scripts/check-xlsx-function-matrix.mjs "$OUT/matrix"
node scripts/check-xlsx-regression.mjs "$OUT/matrix"
```

新增公式时为参数省略、空白、错误、数组和引用分别给出独立预期。数值、错误类型、缓存、重算和重开分别核对。保留原样本的预期与摘要。涉及表格、图表或嵌入对象的改动还要解包检查关系、资源、样式及未改部分。

## 桌面

MOKREW_TEST1_DIR 指向含有 __echoink_document_fixtures__ 的样本库。APP 指向待测安装。下例在项目副本内打开 xlsx-04-tables-validation-review.xlsx 和 AZinc.png，使用本机图像识别。

```sh
MOKREW_XLSX_SCENARIO=retainedPictures MOKREW_XLSX_SCENARIO_ONLY=1 \
  MOKREW_TEST_SCREENSHOTS="$OUT/screens" MOKREW_CHECKLIST_SAVED="$OUT/saved" \
  node scripts/check-desktop.mjs "$APP"
```

核对取消后修订不变、六格选区、两份 PNG、校对文字写入、保存重开的单元格 AST。脚本拦截屏幕捕获和图片剪贴板，系统剪贴板互通需要单独验证。

## 真实文件与交替编辑

完整样本库可单独运行批处理。将未支持、损坏、保护和正常文件分开计数，保留失败输入、步骤、错误和恢复路径。

```sh
python3 scripts/run-xlsx-corpus.py "$MOKREW_TEST1_DIR" "$OUT/corpus" --full
```

交替编辑为每次运行保留原始文件、各端版本和每一步保存件。按各自来源与摘要配对。分别验证两个方向的读、改、存和重开。缺原件、缺外部步骤或版本不符时保留待验。发布复核只读取已封存的证据，工作流参数见 [XLSX 工作流](../.github/workflows/xlsx-engine.yml)。
