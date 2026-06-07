# HWE-bench Root Cause Localization

> 纯仿真驱动的硬件 Bug 根因自动定位工具。通过 Hunk 二分排除法，确定 fix_patch 中哪些代码修改是测试通过的**必要条件**。

## 快速开始

```bash
# 1. 准备 HWE-bench 数据集
hf download henryen/hwe-bench --repo-type dataset --local-dir datasets/

# 2. Docker 模式（推荐）
docker pull ghcr.io/pku-liang/lowrisc_m_ibex:pr-166
docker tag ghcr.io/pku-liang/lowrisc_m_ibex:pr-166 hwebench/lowrisc_m_ibex:pr-166

python3 method_b.py \
    --dataset datasets/lowRISC__ibex.jsonl \
    --output results.json \
    --granularity medium \
    --pr-list 166,176,475

# 3. 本地模式（无需 Docker）
python3 method_b.py \
    --dataset datasets/lowRISC__ibex.jsonl \
    --output results.json \
    --granularity medium \
    --pr-list 166,475 \
    --local \
    --repo /path/to/ibex/source
```

## 输出格式

```json
{
  "166": {
    "files": ["rtl/ibex_decoder.sv"],
    "signals": ["illegal_insn"],
    "line_ranges": [[422, 428]]
  }
}
```

三个字段：
- `files` — 根因所在 RTL 文件
- `signals` — 根因信号（赋值逻辑有 bug 的信号）
- `line_ranges` — buggy 代码中需修改的行号范围

## 原理

```
full_patch  → test PASS ✅
empty_patch → test FAIL ❌

二分排除:
  排除一组 hunk → 跑仿真
    ├── 仍 PASS → 被排除的无关
    └── 变 FAIL → 被排除的包含根因

递归缩小 → 收敛到最小根因 hunk 集
```

## 参数

| 参数 | 默认值 | 说明 |
|------|--------|------|
| `--dataset` | (必需) | HWE-bench JSONL 数据集 |
| `--output` | `results.json` | 输出 JSON 路径 |
| `--granularity` | `medium` | hunk 粒度：`coarse` / `medium` / `fine` |
| `--timeout` | `300` | 单次仿真超时（秒） |
| `--max-iters` | `30` | 单个 PR 最大迭代次数 |
| `--pr-list` | 全部 | 逗号分隔的 PR 编号 |
| `--local` | | 使用本地 Verilator 替代 Docker |
| `--repo` | | 本地源码路径（`--local` 时必需） |
| `--image-prefix` | `hwebench/lowrisc_m_ibex` | Docker 镜像前缀 |
| `--home-prefix` | `/home/ibex` | tb_script 中的路径前缀（`--local` 时替换） |
| `--rtl-ext` | `.sv,.svh,.v` | RTL 文件扩展名 |

## Hunk 粒度

| 粒度 | 划分方式 | 行号精度 | 迭代次数 |
|------|---------|:---:|:---:|
| `coarse` | 原样保留 diff hunk | 宽 | 最少 |
| `medium` | 按连续 +/- 块分割 | ~10 行 | 居中 |
| `fine` | 每个变更块独立 | ~3 行 | 最多 |

## 适配新 Repo

只需改命令行参数，无需修改代码：

```bash
# cva6
python3 method_b.py \
    --dataset datasets/openhwgroup__cva6.jsonl \
    --image-prefix hwebench/openhwgroup_m_cva6

# rocket-chip (Chisel)
python3 method_b.py \
    --dataset datasets/chipsalliance__rocket-chip.jsonl \
    --image-prefix hwebench/chipsalliance_m_rocket-chip \
    --rtl-ext .scala
```

## 前置要求

**Docker 模式**：Docker 20.10+

**本地模式**：Verilator 5.0+, g++, make, git, Python 3.12+

## 文件

```
method_b.py     — 主脚本（Docker + 本地双模式）
orchestrator.py — 原版 Orchestrator（含 Method A 信号追踪 + 路由）
```
