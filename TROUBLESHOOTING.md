# 问题排查清单 · Hy个人办公智能体

> 出品：莫扎特.ai　｜　适用版本：v1.0.4　｜　**出故障只看这一份，不必翻全文**
>
> 对应测评 `errorHandling / stability / antiPatternFaq` 指出的「缺统一错误码、失败只给底层堆栈、
> 没有明确修复步骤、常见错误分散」四项缺口。所有报错文案均取自 `scripts/_common.py` 与
> 各脚本的真实输出，不是示意。

---

## §0　60 秒分流（先判定你在哪个形态）

| 你正在做什么 | 直接跳到 | 第一件事 |
|---|---|---|
| 双击 `console.html` 打不开 / 页面异常 | **A 组** | 换 Chrome / Edge，按 F12 看 Console |
| 跑 `scripts/*.py` 报 `[E-xxx]` | **§1 错误码表** | 按码表照做，别先看堆栈 |
| 跑脚本报依赖 / node / 模板缺失 | **B 组** | `python scripts/env_check.py` |
| 生成 PPT / 提取格式 / 收件摘要结果不对 | **C 组** | 核对 `HY_OFFICE_*` 环境变量 |
| 记忆丢失、数据与 Markdown 对不上 | **D 组** | 查 localStorage 与权威源顺序 |
| 发布前校验、版本号打架、清单数量不对 | **E 组** | `python scripts/sync_check.py` |
| 只是在问「能不能 / 该不该」 | → `FAQ.md` | 反模式速查 14 条 |
| 只是在问「这功能到底做了没有」 | → `CAPABILITY-MATRIX.md` | 四档状态矩阵 |

---

## §1　统一错误码表（与 `scripts/_common.py` 的 `ERRORS` 一一对应）

所有脚本失败时输出 `[E-xxx] 原因` + `修复：…`，**不再抛裸堆栈**。
`env_check.py` 会校验本表与代码里的码表是否一致；改代码请同步改本表。

| 码 | 含义 | 典型触发 | 修复动作 | 退出码 |
|---|---|---|---|---|
| `E-000` | 用户中断 | 运行中按 Ctrl+C | 重新执行上一条命令 | 130 |
| `E-101` | Python 版本过低 | Python < 3.9 | 升级到 3.9+；`python --version` 确认 | 2 |
| `E-110` | 依赖缺失 | 未装 `python-pptx` / `lxml` | `python -m pip install python-pptx lxml`；邮件功能另需 Node.js 18+ | 2 |
| `E-201` | 输入文件不存在 | PPTX 模板未随包分发、路径写错 | 设 `HY_OFFICE_TPL_PPTX` / `HY_OFFICE_CMP_A` / `HY_OFFICE_CMP_B` 指向自备文件 | 3 |
| `E-202` | PPTX 解包目录不存在 | 未解压 PPTX、目录指错 | 先解包，再设 `HY_OFFICE_UNPACK_DIR`（对比功能另设 `HY_OFFICE_CMP_UNPACK`） | 3 |
| `E-203` | 参数不合法 | 天数超限、必填参数为空、环境变量值异常 | 见 `scripts/README.md` 的参数与环境变量表 | 2 |
| `E-301` | 输出目录不可写 | 无写权限、磁盘满、路径被占用 | 设 `HY_OFFICE_OUT_DIR` 指向可写目录，或检查权限 | 4 |
| `E-401` | 外部命令或接口不可用 | 找不到 `node`、企业微信邮箱查询命令缺失 | 设 `HY_OFFICE_NODE_BIN` 指向 node 可执行文件；或跳过邮件类可选功能 | 5 |
| `E-402` | 外部接口返回错误 | 邮箱接口报错、授权失效 | 查看接口返回的 message，确认授权与网络后重试 | 5 |
| `E-501` | 内部解析失败 | PPTX 结构异常、自检断言失败、未知异常 | 先跑 `python scripts/env_check.py` 与 `python scripts/sync_check.py` | 1 |

> 主程序 `console.html` 不产生上述错误码（它是浏览器页面）。
> 页面内异常走 toast 提示：必填未填、复制失败、localStorage 不可用、搜索空结果。

---

## §2　一键自检（可复制）

```bash
python scripts/env_check.py      # 环境：核心文件 / 可选依赖 / 自备模板 / 输出目录 / 码表一致
python scripts/sync_check.py     # 一致性：6 处版本 / 模板数 / 视图数 / KNOW-THR / 脱敏 / 入口
python scripts/_common.py        # 打印包根路径与全部错误码
```

| 输出 | 判定 | 下一步 |
|---|---|---|
| `核心检查全部通过` | ✅ 主程序可直接用 | 双击 `console.html` |
| 出现 `OPTIONAL` | ⚠️ 核心可用，某可选能力缺依赖 | 按该行提示安装/配置；不影响主程序 |
| 出现 `FAIL` | ❌ 包不完整或有漂移 | 按 FAIL 行给的路径修正，再跑一次 |
| `一致性自检全部通过（N 项断言）` | ✅ 可发布 | 再跑 `skillhub publish --dry-run` |
| `[E-501] … 一致性断言未通过` | ❌ 禁止发布 | 版本号改动需同步 6 处，见 E5 |

---

## §3　症状清单（按组，每条含「一眼判定 → 处置 → 替代做法」）

### A 组 · 启动与界面（4 条）

| # | 症状 / 报错原文 | 一眼判定 | 处置 | 替代做法 |
|:-:|---|---|---|---|
| A1 | 双击后页面空白 | 浏览器兼容或脚本被拦 | 换 Chrome / Edge；F12 看 Console | 用 `http://<内网IP>/console.html` 静态部署 |
| A2 | 提示「复制失败，请手动选择」 | 浏览器禁用了 `document.execCommand` | 手动选中正文复制 | 粘贴到文档工具后自行排版 |
| A3 | 记忆/审计刷新后归零 | localStorage 被清或换了浏览器 | 检查是否隐私模式 | 重要内容归档到 Markdown（见 FAQ Q3） |
| A4 | 点了快捷指令「没反应」 | **不是故障**：只写审计日志 + toast | 去「审计日志」看 `L0 / 接收指令` | 复制文字交给 AI 助手（见 `CAPABILITY-MATRIX.md`） |

### B 组 · 依赖与环境（4 条）

| # | 症状 / 报错原文 | 一眼判定 | 处置 | 替代做法 |
|:-:|---|---|---|---|
| B1 | `[E-110] 依赖缺失：缺少 pptx` | 未装 `python-pptx` | `python -m pip install python-pptx lxml` | 只用 `console.html`，不跑脚本 |
| B2 | `[E-101] Python 版本过低` | Python < 3.9 | 升级 Python | 同上 |
| B3 | `[E-401] 外部命令或接口不可用` | 找不到 node / 邮箱查询命令 | 设 `HY_OFFICE_NODE_BIN` | 跳过邮件摘要功能，不要伪造数据 |
| B4 | `[E-402] 外部接口返回错误` | 授权失效或接口报错 | 看 message，查授权与网络 | 手动整理收件摘要 |

### C 组 · 可选脚本（5 条）

| # | 症状 / 报错原文 | 一眼判定 | 处置 | 替代做法 |
|:-:|---|---|---|---|
| C1 | `[E-201] 输入文件不存在：基底 PPTX 模板` | **模板未随包分发**（已知事实） | 设 `HY_OFFICE_TPL_PPTX` 指向自备模板 | 直接读 `templates/pptx-format-spec.md` 与 3 份 JSON 样例 |
| C2 | `[E-202] PPTX 解包目录不存在` | 未解包或路径错 | 解压 PPTX 后设 `HY_OFFICE_UNPACK_DIR` | 用包内已提取的 JSON，无需重跑 |
| C3 | `[E-301] 输出目录不可写` | 权限/磁盘 | 设 `HY_OFFICE_OUT_DIR` | 换到用户目录 |
| C4 | `[E-203] 参数不合法` | 天数 >7 或必填为空 | 见 `scripts/README.md` | 邮件回看固定 ≤7 天 |
| C5 | `[E-501] 内部解析失败` | PPTX 结构异常或未知异常 | 先跑两条自检命令 | 用 `compare_pptx.py` 定位结构差异；仍失败按 §4 上报 |

### D 组 · 数据与一致性（4 条）

| # | 症状 | 一眼判定 | 处置 | 替代做法 |
|:-:|---|---|---|---|
| D1 | HTML 里的知识与 `knowledge/*.md` 不一致 | 发生了人工漂移 | **先改 Markdown，再同步 `KNOW`** | `sync_check.py` 会给出两边数量供核对 |
| D2 | 阈值口径对不上 | 只改了 `THR` 没改 `memory/thresholds.md` | 按权威源顺序重做 | 同上 |
| D3 | 模板数不是 10 | 模板文件或 `TPL` 常量被删改 | 恢复后跑 `sync_check.py` | 以 `templates/README.md` 清单为准 |
| D4 | 「主动感知」开启后无推送 | **不是故障**，无调度器 | 见 `CAPABILITY-MATRIX.md` 第二节 | 外接 cron / 任务计划 |

### E 组 · 打包与发布（5 条）

| # | 症状 | 一眼判定 | 处置 | 替代做法 |
|:-:|---|---|---|---|
| E1 | 版本号在 6 个文件里不一致 | 改版本漏同步 | 同步 `SKILL.md` / `_meta.json` / `console.html` / `版本说明.md` / `发布校验报告.md` / `目录清单.md` | 以 `SKILL.md` frontmatter 为准 |
| E2 | `目录清单.md` 的文件数对不上 | 清单是静态快照 | 跑 `sync_check.py` 取实际数量后更新清单 | 清单只写分类，不写死总数 |
| E3 | 脱敏残留命中 `/Users/` 或个人标识 | 脚本里混入了本机绝对路径 | 改用 `env_path()` + `HY_OFFICE_*` 环境变量 | 发布前必跑 `sync_check.py` |
| E4 | `env_check.py` 报「错误码表与文档一致」FAIL | 加了码忘了写文档 | 把新码补进 §1 | 反之亦然 |
| E5 | `skillhub publish` 报版本冲突 | 同版本重复发布 | 升 patch 版本，同步 6 处后重发 | 参考 `版本说明.md` 的版本沿革 |

---

## §4　最小可用形态与故障上报

**降级顺序**（任一步能通就停）：

1. 只用 `console.html`：双击打开，10 套模板 + 记忆 + 知识库 + 授权 + 审计全部可用，**零依赖**。
2. 需要 PPT 格式参考：不改代码，直接读 `templates/pptx-format-spec.md` 与 `templates/_pptx_*.json`。
3. 需要跑脚本：按 `scripts/README.md` 装依赖、设环境变量，先跑 `env_check.py`。
4. 需要发布/改包：跑 `sync_check.py` 全绿后再 `skillhub publish --dry-run`。

**上报故障时请带上这 6 项**（密码 / token / 工号务必打码）：

| # | 要提供什么 | 从哪拿 |
|:-:|---|---|
| 1 | 完整错误码与报错原文 | 终端 stderr，形如 `[E-201] …` |
| 2 | 形态（A 启动 / B 依赖 / C 脚本 / D 数据 / E 打包） | §0 分流结果 |
| 3 | `python --version` 与操作系统 | 终端 |
| 4 | `python scripts/env_check.py` 完整输出 | 终端 |
| 5 | `python scripts/sync_check.py` 完整输出 | 终端 |
| 6 | 已设置的 `HY_OFFICE_*` 环境变量**名称**（不要给值） | `env` / 系统设置 |

---

*相关：`FAQ.md`（反模式 14 条 + 12 问）· `CAPABILITY-MATRIX.md`（四档能力状态）· `TRIGGER-REFERENCE.md`（触发词与参数）· `scripts/README.md`（可复现示例）*
