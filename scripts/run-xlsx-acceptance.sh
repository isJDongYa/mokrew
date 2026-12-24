#!/usr/bin/env bash
# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
# Full local run from a trusted, offline design and fixture library.
set -euo pipefail
cd "$(dirname "$0")/.."
D="$(cd "${1:?Supply the design directory}" && pwd)"
L="$(cd "${2:?Supply the fixture library}" && pwd)"
Q="$L/__echoink_document_fixtures__/xlsx"
ID="${3:-$(date +%Y%m%d-%H%M%S)-xlsx}"
[[ "$ID" != */* && "$ID" != .* ]] || { echo "Use a fresh directory name" >&2; exit 1; }
P="$D/core list/验收/2026-12-13-核心全表"
V="$D/core list2/验收/2026-12-13-第二轮"
K="$D/core list3"
B="$K/验收/2026-12-13-十一项修复"
C="$D/core list2/验收/$ID"
E="$C/兼容"
export Q P
test -d "$Q"
test -z "${PYTHONOPTIMIZE:-}"
echo "New XLSX evidence: $C"
mkdir "$C"
mkdir "$C/性能" "$C/477函数" "$E" "$E/最终兼容"
git rev-parse HEAD > "$C/基准提交.txt"
npm run build > "$C/构建.log" 2>&1
npm run typecheck > "$C/类型检查.log" 2>&1
node scripts/validate-xlsx-engine.mjs "$P" > "$C/历史首轮复核.log"
node scripts/validate-xlsx-round-two.mjs "$V" --check-docs > "$C/历史归档复核.log"
python3 scripts/verify-xlsx-acceptance.py "$C" --archives
# Only copy controls whose digests have been checked. Native saves are immutable inputs.
for file in 复验.mjs 复算.mjs 图表操作.mjs 图表核查.py 在新目录复核.py 大文件复跑.py 并发和长会话.mjs 单格汇总.mjs 混合工作簿.mjs 场景.mjs 独立数值.py 数值复验.mjs 独立样本.mjs 独立读包.py 核对数组与文本.py 数组与文本.mjs 图表-External.xlsx Mokrew-Core2.xlsx External-Core2.xlsx 数组与文本-输入.xlsx External-数组与文本.xlsx 输入矩阵.json 手工录入.txt; do
  cp "$V/$file" "$C/"
done
cp "$V/477函数/"*.xlsx "$C/477函数/"
cp -R "$V/名称样本" "$C/"
python3 scripts/run-xlsx-corpus.py "$L" "$C/实测" --full --jobs 4 > "$C/全样本复跑.log" 2>&1
for result in "$C/实测/"*; do mv "$result" "$C/"; done
rmdir "$C/实测"
node scripts/check-xlsx-function-matrix.mjs "$C" --fixture > "$C/参数矩阵.log"
node scripts/check-xlsx-regression.mjs "$C" > "$C/矩阵负控.log"
node scripts/check-xlsx-tier.mjs extended "$C/分层" > "$C/分层.log"

cp "$V/477函数/公式样例.jsonl" "$V/477函数/函数输入.json" "$C/477函数/"
cp "$V/数组与文本-矩阵.json" "$C/"
node "$C/复验.mjs" > "$C/after.json"
node scripts/check-xlsx-ast-concurrency.mjs "$Q/../.." > "$C/权限与跨簿.log"
node scripts/check-xlsx-recovery.mjs "$Q/../.." > "$C/保存恢复矩阵.log"
node scripts/check-xlsx-worksheet-transfer.mjs "$Q" "$C/跨簿" > "$C/跨簿.log"
XLSX_TRACE="$C/专项轨迹.tsv" XLSX_STRICT_TRACE=1 node --import ./scripts/trace-xlsx-transactions.mjs scripts/check-xlsx-round-two-fixtures.mjs "$Q" > "$C/复合回归.log"
for route in domain source; do
  XLSX_REPLAYS="$C/复跑-$route.jsonl" node --import ./scripts/audit-xlsx-entries.mjs scripts/check-xlsx-dual-routes.mjs "$route" > "$C/双路径-$route.log"
done
node scripts/check-xlsx-second-round.mjs > "$C/second.log"
node --test-name-pattern=K071 scripts/check-xlsx-core-properties.mjs > "$C/缩减.log"
python3 "$C/独立数值.py"
node "$C/数值复验.mjs"
python3 "$C/独立数值.py" --check > "$C/独立数值.log"
node "$C/复算.mjs" > "$C/复算.log"
node scripts/check-xlsx-function-interop.mjs "$C/477函数" > "$C/477函数/函数复算.json"
python3 "$C/独立读包.py" > "$C/读包.log"
node "$C/数组与文本.mjs" > "$C/数组与文本.log"
python3 "$C/核对数组与文本.py" > "$C/数组核查.log"
node "$C/独立样本.mjs" > "$C/独立样本.log"
python3 scripts/audit-xlsx-package.py "$C" "$P" > "$C/独立验包.log"
node "$C/图表操作.mjs" > "$C/图表操作.log"
node "$C/图表操作.mjs" --reopen > "$C/图表重开.log"
python3 "$C/图表核查.py" > "$C/图表核查.log"

python3 scripts/check-xlsx-witnesses.py "$C" > "$C/补充差异核验.log"
F="$C/首轮"
mkdir "$F"
for name in 回归索引.tsv Mokrew-对照输入.xlsx Mokrew-External-往返.xlsx Mokrew-函数输入.xlsx External-函数复算.xlsx 函数输入.json Mokrew-对象输入.xlsx External-对象往返.xlsx External-本机回归原件.xlsx Mokrew-本机回归补录.xlsx External-本机回归复核.xlsx;do cp "$P/$name" "$F/"; done
node scripts/check-xlsx-core-interop.mjs "$Q" "$D/ui list2/XLSX_公式与函数P0验收" "$F" check > "$F/interop.log"
node scripts/check-xlsx-function-interop.mjs "$F" k1 > "$F/函数复算.json"
node scripts/check-xlsx-external-objects.mjs "$Q" "$F" check > "$F/对象复算.log"
node scripts/check-xlsx-native-interop.mjs "$F" check > "$F/反向往返.log"
for code in S1 S2 S3a S4a S8;do
  for n in 1 2 3 4 5;do
    node --expose-gc --max-old-space-size=4096 scripts/benchmark-xlsx-engine.mjs "$code" "$C/性能" "$n" > "$C/性能/$code-$n.json"
    case "$code" in S1|S2) ;; *) break ;; esac
  done
done

node scripts/check-xlsx-library.mjs "$Q" "$C" > "$C/本机样本读取.log"
node --expose-gc "$C/单格汇总.mjs" > "$C/性能/sum.log"
node --expose-gc "$C/混合工作簿.mjs" > "$C/性能/混合.json"
node --expose-gc "$C/场景.mjs" > "$C/性能/场景.log"
node --expose-gc "$C/并发和长会话.mjs" > "$C/性能/会话.json"
for code in S3b S4b; do
  node --expose-gc --max-old-space-size=8192 scripts/benchmark-xlsx-engine.mjs "$code" "$C/性能" 1 > "$C/性能/$code-1.json"
done
python3 "$C/大文件复跑.py" --run

# Reuse a native capture only if its input still matches byte for byte.
for file in K3-entry-source.xlsx K3-entry.xlsx input-paths.json; do cp "$B/$file" "$E/"; done
for file in 本机重算.mjs 核心复现.mjs; do
  sed -e 's#\.\./\.\./\.\./core list2/验收/2026-12-13-第二轮#../../2026-12-13-第二轮#g' \
      -e 's#\.\./\.\./基线#../../../../core list3/基线#g' "$B/$file" > "$E/$file"
done
node scripts/check-xlsx-external-formulas.mjs "$E/最终兼容" "$K"
# Require the paired input and native save from an ordinary workbook handoff.
: "${XLSX_K3_CAPTURE:?Supply the ordinary workbook and the independently saved recalculation in XLSX_K3_CAPTURE}"
cmp "$XLSX_K3_CAPTURE/K3-普通导出.xlsx" "$E/最终兼容/K3-普通导出.xlsx"
cp "$XLSX_K3_CAPTURE/K3-native-recalc.xlsx" "$E/最终兼容/"
node scripts/check-xlsx-external-formulas.mjs "$E/最终兼容" "$K"
python3 scripts/audit-xlsx-external.py "$E" --write
python3 scripts/audit-xlsx-external.py "$E"
node "$E/本机重算.mjs" > "$E/本机重算.log"
node "$E/核心复现.mjs" > "$E/核心复现.log"
node scripts/check-xlsx-third-round-fixtures.mjs "$E" "$Q" > "$E/三轮专项.log"
python3 scripts/audit-xlsx-round-three.py "$E" > "$E/独立验包.log"
node scripts/check-xlsx-eleven.mjs "$E/专项" "$E/rich-source.xlsx" "$Q/xlsx-109-shared-and-array-formula-editing.xlsx" > "$E/专项.log"

python3 "$C/在新目录复核.py" > "$C/新目录.log" 2>&1
node scripts/validate-xlsx-engine.mjs "$C" > "$C/首轮核验.log"
node scripts/validate-xlsx-round-two.mjs "$C" --index > "$C/核验.log"
python3 scripts/verify-xlsx-acceptance.py "$C" --negative > "$C/缺项负控.log"
python3 scripts/verify-xlsx-acceptance.py "$C" --seal
node scripts/validate-xlsx-round-two.mjs "$C" --check-docs
