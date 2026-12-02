# 辅助脚本开箱指南 · Hy个人办公智能体

> 适用版本：v1.1.0　｜　**核心应用 `console.html` 不需要本目录下的任何东西**
>
> 对应测评 `docQuality / usability / progressive / stability` 指出的「脚本缺标准输入输出样例、
> 依赖安装命令和通用参数设计、依赖本机绝对路径、换电脑后不能直接运行」。

---

## 0. 先分清两件事

| | 需要什么 | 说明 |
|---|---|---|
| **主程序** `console.html` | 一个浏览器 | 零依赖、零安装、离线可用，双击即用 |
| **本目录 10 个 `.py`** | Python 3.9+，部分需 `python-pptx` / `lxml` / `node` / 自备 PPTX 模板 | 全部是**可选辅助工具**，不参与主程序运行 |

「零依赖」只描述前者。本指南负责把后者的依赖与参数一次说清。

```bash
python scripts/env_check.py      # 先看这一条：哪些是 OPTIONAL、哪些真的缺
python -m pip install python-pptx lxml
```

---

## 1. 统一环境变量（替代旧版 9 处本机绝对路径）

v1.0.4 起**所有脚本都不再写死开发者本机路径**。路径统一由
`_common.py` 的 `env_path()` 解析：环境变量 > 包内相对默认。

| 环境变量 | 作用 | 默认值（相对包根） | 用在哪 |
|---|---|---|---|
| `HY_OFFICE_TPL_PPTX` | 自备的 PPTX 基底模板（**未随包分发**） | `templates/月报模板v3.pptx` | `build_monthly_ppt.py`、`extract_pptx_format.py` |
| `HY_OFFICE_OUT_PPTX` | 生成版 PPTX 输出路径 | `out/月报.pptx` | `build_monthly_ppt.py` |
| `HY_OFFICE_CMP_A` / `HY_OFFICE_CMP_B` | 对比用的两份 PPTX | `templates/月报模板v3.pptx` / `out/生成版.pptx` | `compare_pptx.py` |
| `HY_OFFICE_UNPACK_DIR` | PPTX 解包目录（含 `ppt/...`） | `.pptx_unpack` | `extract_layouts.py`、`extract_themes.py`、`compare_pptx.py` |
| `HY_OFFICE_CMP_UNPACK` | 生成版解包目录 | `.pptx_unpack/gen` | `compare_pptx.py` |
| `HY_OFFICE_OUT_FORMAT_JSON` | 格式要素输出 | `templates/_pptx_format_raw.json` | `extract_pptx_format.py` |
| `HY_OFFICE_OUT_LAYOUTS_JSON` | 版式占位符输出 | `templates/_pptx_layouts.json` | `extract_layouts.py` |
| `HY_OFFICE_OUT_THEMES_JSON` | 主题配色输出 | `templates/_pptx_themes.json` | `extract_themes.py` |
| `HY_OFFICE_OUT_DIR` | 收件摘要输出目录 | `inbox` | `mail_digest.py` |
| `HY_OFFICE_NODE_BIN` | node 可执行文件所在目录 | 空（用系统 PATH） | `mail_digest.py` |

设置方式：

```bash
# macOS / Linux (bash)
export HY_OFFICE_TPL_PPTX="/path/to/你的模板.pptx"

# Windows PowerShell
$env:HY_OFFICE_TPL_PPTX = "C:\path\to\你的模板.pptx"

# Windows CMD
set HY_OFFICE_TPL_PPTX=C:\path\to\你的模板.pptx
```

> 也可以给**绝对路径**（POSIX `/...` 与 Windows `C:\...` 都能识别），
> 但别把路径写回脚本源码——那正是旧版换电脑就失效的原因。

---

## 2. 脚本清单

| 脚本 | 类别 | 额外依赖 | 输入 | 输出 | 主要参数/环境变量 |
|---|---|---|---|---|---|
| `_common.py` | 公共层 | 无 | 无 | 打印包根与错误码表 | — |
| `env_check.py` | 自检 | 无 | 包内文件 | 环境报告 + 退出码 | — |
| `sync_check.py` | 自检 | 无 | 包内文件 | 一致性断言报告 + 退出码 | — |
| `build_monthly_ppt.py` | 生成 | `python-pptx` | 自备 PPTX 模板 | `out/月报.pptx` | `HY_OFFICE_TPL_PPTX` / `HY_OFFICE_OUT_PPTX` |
| `pptx_style.py` | 常量库 | 仅 `apply_run()` 需 `python-pptx` | 无 | 打印样式常量 | — |
| `extract_pptx_format.py` | 提取 | `python-pptx` | 自备 PPTX 模板 | `_pptx_format_raw.json` | `HY_OFFICE_TPL_PPTX` / `HY_OFFICE_OUT_FORMAT_JSON` |
| `extract_layouts.py` | 提取 | `lxml` | PPTX 解包目录 | `_pptx_layouts.json` | `HY_OFFICE_UNPACK_DIR` / `HY_OFFICE_OUT_LAYOUTS_JSON` |
| `extract_themes.py` | 提取 | `lxml` | PPTX 解包目录 | `_pptx_themes.json` | `HY_OFFICE_UNPACK_DIR` / `HY_OFFICE_OUT_THEMES_JSON` |
| `compare_pptx.py` | 验收 | `python-pptx` + `lxml` | 两份解包目录 + 两份 PPTX | 终端对比报告 | `HY_OFFICE_UNPACK_DIR` / `HY_OFFICE_CMP_UNPACK` / `HY_OFFICE_CMP_A` / `HY_OFFICE_CMP_B` |
| `mail_digest.py` | 外接 | `node` + 企业微信邮箱授权 | 邮箱接口 | `inbox/收件摘要-YYYY-MM-DD.md` | `--days`（1–7）/ `--stdout` / `HY_OFFICE_NODE_BIN` / `HY_OFFICE_OUT_DIR` |

---

## 3. 可复现示例（按依赖从无到有）

### 示例 1｜零依赖自检（任何环境都能跑）

```bash
python scripts/env_check.py
python scripts/sync_check.py
python scripts/_common.py
```

期望输出（节选）：

```
核心检查全部通过：console.html 可直接使用（双击即可，无需上述任何依赖）。
一致性自检全部通过（8 项断言）。
Hy个人办公智能体 · 脚本公共层
包根目录: <你的解压目录>
错误码表: E-000, E-101, E-110, E-201, E-202, E-203, E-301, E-401, E-402, E-501
```

### 示例 2｜零依赖查看 PPTX 格式规范（不需要自备模板）

包内已附 3 份**从真实模板提取的 JSON 样例**，可直接读取，无需跑任何提取脚本：

```bash
python -c "import json; d=json.load(open('templates/_pptx_themes.json',encoding='utf-8')); print(list(d)[:5])"
```

更完整的图文说明在 `templates/pptx-format-spec.md`（含逐页排版校验清单）。

### 示例 3｜自备模板后生成月报 PPT

```bash
python -m pip install python-pptx
export HY_OFFICE_TPL_PPTX="/path/to/月报模板v3.pptx"     # Windows 用 $env: 写法
export HY_OFFICE_OUT_PPTX="out/月报.pptx"
python scripts/build_monthly_ppt.py
```

期望输出：`基底模板: 月报模板v3.pptx` / `画布: …` / `页数: …` / 校验结果。
未设模板时会明确报：

```
[E-201] 输入文件不存在：基底 PPTX 模板：<包根>/templates/月报模板v3.pptx
  修复：把 HY_OFFICE_TPL_PPTX 指向实际文件（PPTX 模板本体未随包分发，需自备）
```

**不会再出现** `FileNotFoundError` 裸堆栈或指向别人电脑的 `/Users/...` 路径。

### 示例 4｜解包 PPTX 后提取版式 / 主题

```bash
# PPTX 本质是 zip，解压到 .pptx_unpack（或用任一解压工具）
mkdir -p .pptx_unpack
python -c "import zipfile; zipfile.ZipFile('/path/to/月报模板v3.pptx').extractall('.pptx_unpack')"
python -m pip install lxml

export HY_OFFICE_UNPACK_DIR=".pptx_unpack"
python scripts/extract_layouts.py
python scripts/extract_themes.py
```

输出分别落到 `templates/_pptx_layouts.json` 与 `templates/_pptx_themes.json`
（可用 `HY_OFFICE_OUT_*_JSON` 改到别处，避免覆盖包内样例）。

### 示例 5｜对比模板与生成版（格式验收）

```bash
export HY_OFFICE_UNPACK_DIR=".pptx_unpack/src"
export HY_OFFICE_CMP_UNPACK=".pptx_unpack/gen"
export HY_OFFICE_CMP_A="/path/to/月报模板v3.pptx"
export HY_OFFICE_CMP_B="out/月报.pptx"
python scripts/compare_pptx.py
```

对比 7 组：结构 / 母版 / 版式 / 主题 / 字体颜色 / 内容页版式 / 功能开关。

### 示例 6｜收件摘要（需外接授权，未授权请勿伪造）

```bash
export HY_OFFICE_NODE_BIN="/path/to/node/bin"        # 或保证 PATH 里有 node
python scripts/mail_digest.py --days 3 --stdout      # 先只打印不落盘
python scripts/mail_digest.py --days 6               # 再写到 inbox/
```

已知硬限制：回看最多 7 天（超出接口返回 680220，脚本会钳制）；
`is_not_reminder` 恒为 false，故摘要只按「未读 / 含附件 / 其他」分类。

---

## 4. 统一错误码

所有脚本共用一个码表，失败时输出 `[E-xxx] 原因` + `修复：…`。
完整码表、症状清单与上报信息见包根 `TROUBLESHOOTING.md` §1–§4。
码表定义在 `scripts/_common.py` 的 `ERRORS`；改代码请同步文档，
`env_check.py` 会校验两者一致。

---

## 5. 已知限制（如实披露）

- **PPTX 模板本体未随包分发**：含真实版式素材与历史业务数据，见 `目录清单.md`。
  3 份 JSON 是已提取的脱敏格式样例，可替代「看规范」的需求，但不能替代模板文件本身。
- **邮件接口外部依赖**：包内不含企业微信邮箱凭证，也不含查询命令；
  未授权时 `mail_digest.py` 会报 `E-401/E-402`，不会生成假摘要。
- **不自动同步**：`sync_check.py` 只读校验 Markdown ↔ HTML 常量是否漂移，不会改写文件。
- **不落盘记忆**：`console.html` 的记忆只存浏览器 localStorage，脚本不会把它写回 `memory/*.md`。
- **无调度器**：不存在后台进程，任何「定时推送」都需外接 cron / 任务计划。

---

*相关：`CAPABILITY-MATRIX.md`（四档能力状态）· `FAQ.md`（反模式与常见问题）· `TROUBLESHOOTING.md`（错误码）· `TRIGGER-REFERENCE.md`（触发词与参数）*

---

## 计费脚本入口（v1.1.0 新增）

4 个产出型脚本属于按次计费单元，**必须经 `paid_run.py` 调用**；未付费时闸口返回 402 且不执行脚本：

| 计费单元 | 被包装脚本 | 单价（元） |
|---|---|---|
| `pptx.monthly_report` | `build_monthly_ppt.py` | 0.50 |
| `pptx.format_extract` | `extract_pptx_format.py` / `extract_themes.py` / `extract_layouts.py` | 0.30 |
| `pptx.compare` | `compare_pptx.py` | 0.20 |
| `mail.digest` | `mail_digest.py` | 0.10 |

```bash
python3 scripts/paid_run.py --resource pptx.monthly_report -- python3 scripts/build_monthly_ppt.py --out 月报.pptx
python3 scripts/paid_run.py --resource pptx.monthly_report --proof "$PAYMENT_PROOF" -- python3 scripts/build_monthly_ppt.py --out 月报.pptx
python3 scripts/payment_gate.py selftest        # 离线六步链自测
python3 scripts/payment_gate.py serve --port 8311   # 真实 HTTP 402 端到端
```

`pptx_style.py`、`_common.py`、`env_check.py`、`sync_check.py` 为库或自检工具，**不计费、不经闸口**。
配置见 `payment_config.json`，默认 `enabled=false` / `mode=demo`。
