---
name: personal-office-agent
slug: personal-office-agent
displayName: Hy个人办公智能体
display_name: Hy个人办公智能体
display_name_en: Hy Personal Office Agent
description_zh: 零依赖、离线可用的单文件办公工作台：双击 console.html 即可起草公文、沉淀记忆、检索知识、配置授权与留存审计。内置 10 套公文模板、五层记忆库、部门知识库、五级授权模型和审计日志，另附 PPTX 格式解析与月报生成脚本。数据仅存浏览器本地，适合内网办公与治理知识沉淀。
description_en: An offline, zero-dependency single-file office workspace. Open console.html to draft documents, manage memory, browse knowledge, configure authorization and keep audit trails. It includes 10 document templates, a five-layer memory system, a department knowledge base, a five-level authorization model, audit logs, and optional PPTX formatting and monthly-report scripts. All data stays in browser local storage, making it suitable for intranet office use and governance knowledge capture.
version: 1.1.0
license: MIT
summary: 一个零依赖、离线可用的 Hy个人办公智能体。单文件 console.html 双击即用，内置 10 套公文模板、五层记忆库、部门知识库、主动感知规则、五级授权模型与审计日志，另附 7 个 PPTX 格式解析与月报生成脚本。
description: Hy个人办公智能体（脱敏发布版）。主程序 console.html 双击即用，零依赖、离线、数据只存浏览器本地；scripts/ 下 10 个辅助脚本为可选工具，需另装 python-pptx/lxml 等依赖并自备 PPTX 模板。附能力状态矩阵、集中 FAQ、统一错误码排障清单、触发词表与脚本开箱指南。适合公文起草、记忆沉淀、授权与审计留痕等日常办公场景。
author: 莫扎特.ai
tags:
  - 办公自动化
  - 公文模板
  - 知识库
  - 单文件应用
  - 离线可用
  - PPTX
  - Hy个人办公智能体
  - 能力状态矩阵
  - 问题排查
  - 反模式FAQ
  - 触发词表
  - troubleshooting
  - 按量付费
  - 支付宝AI付
  - 402支付闸口
---

# Hy个人办公智能体

> **出品：莫扎特.ai**

## 这是什么

一个**零依赖、离线可用**的 Hy个人办公智能体。整个应用就是一个 HTML 文件，双击打开即可运行，不需要安装运行时、不需要联网、不需要后端服务。

它把办公场景里容易被割裂的几件事放到同一个界面里：写公文、攒记忆、存知识、定规则、留痕迹。

## 快速上手

1. 解压本包
2. 双击 `console.html`（推荐 Chrome / Edge / Safari）
3. 左侧导航切换功能区，默认进入「工作台」展示今日概览

部署到内网：把 `console.html` 单个文件复制到任意内网静态目录即可，例如 `http://<内网IP>/console.html`，不需要其他文件。

## 文档与排障（先看这些）

| 文件 | 什么时候看 |
|---|---|
| `CAPABILITY-MATRIX.md` | **能力状态矩阵**：哪些功能真能跑、哪些只是配置演示 / 需外接 / 仅规划。出「功能与预期不符」先看这份 |
| `TRIGGER-REFERENCE.md` | 统一触发词、必填参数、上下文要求、无效指令与歧义处理 |
| `FAQ.md` | 14 条反模式速查 + 12 个常见问题 |
| `TROUBLESHOOTING.md` | 60 秒分流、10 个统一错误码、22 条症状清单、故障上报 6 项 |
| `scripts/README.md` | 脚本依赖、`HY_OFFICE_*` 环境变量、6 组可复现示例 |

发布前自检（两条都返回 0 才可发布）：

```bash
python scripts/env_check.py
python scripts/sync_check.py
```

**能力边界一句话**：主程序是浏览器端单文件工作台，不是后台服务；快捷指令只写审计日志，
主动感知只保存开关与时间，均不产生外部执行或推送。详见 `CAPABILITY-MATRIX.md`。

## 8 个功能视图

| 视图 | 能做什么 |
|---|---|
| 工作台 | 今日概览、快捷指令（**仅记入审计日志**）、最近动作、推送场景概览、文档与排障入口 |
| 模板库 | 10 套公文/报告模板在线填写，一键生成正文并复制 |
| 记忆库 | 五层记忆（身份/偏好/关系/事实/事件）增删改查，本地持久化 |
| 知识库 | 6 项治理指标、8 项 AI 提案、基线口径、分类框架，支持关键词搜索 |
| 主动感知 | 6 类推送场景开关与时间配置（**仅本地保存，不采集、不调度、不推送**） |
| 授权规则 | 五级授权模型 + 动作归属速查（可搜索） |
| 审计日志 | 动作记录、按等级筛选、手动补录 |
| 模块规划 | 模块状态与实施路径 |

## 10 套文书模板

`templates/` 下有 10 套可直接套用的公文模板：内部联络申请单、签呈申请单、出差申请单、通知文书、会议纪要、工作日报、工作月报、出差报告、请示、会议报告。

另有 `templates/pptx-format-spec.md` 与三份 JSON（`_pptx_layouts.json` / `_pptx_themes.json` / `_pptx_format_raw.json`），是从真实 PPTX 模板提取出来的版式、主题与格式要素，供脚本生成 PPT 时对齐样式。

## 辅助脚本（10 个，均为可选）

| 脚本 | 用途 |
|---|---|
| `mail_digest.py` | 企业微信邮箱收件摘要，按「未读 / 含附件 / 其他」分类 |
| `pptx_style.py` | PPTX 样式常量库（颜色/字体/字号/版式），供其他脚本统一引用 |
| `build_monthly_ppt.py` | 以月报模板为基底，套用格式规范生成月报 PPT |
| `extract_pptx_format.py` | 解析 PPTX 模板的完整格式要素（画布/母版/版式/主题/字体/颜色/逐页排版） |
| `extract_layouts.py` | 提取各版式占位符的完整字体规格 |
| `extract_themes.py` | 从解包目录读取主题配色与字体 |
| `compare_pptx.py` | 模板与生成版的全细节对比（结构/母版/版式/主题/字体/颜色/排版） |
| `_common.py` | 脚本公共层：统一路径解析（`HY_OFFICE_*`）、10 个错误码、顶层异常包装 |
| `env_check.py` | 环境自检：区分「核心零依赖」与「可选能力缺依赖」 |
| `sync_check.py` | 发布一致性自检：6 处版本 / 模板数 / 视图数 / KNOW-THR / 脱敏残留 / 错误码 / 入口 |

脚本是**辅助工具，不是运行前提**。只用 `console.html` 也能完整使用全部界面功能；脚本用于批量生成 PPT 或对齐模板样式，需要 Python 3.9+、`python-pptx` / `lxml`，部分还需 `node` 与**自备 PPTX 模板**（模板本体未随包分发）。

v1.0.4 起脚本不再含任何本机绝对路径：路径统一走 `HY_OFFICE_*` 环境变量；失败输出 `[E-xxx] 原因 + 修复建议` 而非裸堆栈。依赖、参数与可复现示例见 `scripts/README.md`，错误码见 `TROUBLESHOOTING.md`。

> 计费提示：上表 4 个产出型脚本（`build_monthly_ppt`、`extract_pptx_format`、`compare_pptx`、`mail_digest`）属于付费计费单元，调用须经 `scripts/paid_run.py`；其余脚本与 `console.html` 全部免费。定价与边界见下节。

## 付费改造契约（PAYSKILL / 支付宝 AI 按量付费）

本技能按**按次计费**（pay-per-use）上架。计费只覆盖可计数的工程产物，界面内的起草、记忆、知识检索、授权与审计**完全免费且不受限**——它们全部在浏览器本地完成，不产生服务端成本。

### 计费单元与单价

| 计费单元 `resource` | 对应脚本 | 单价（元） |
|---|---|---|
| `pptx.monthly_report` | `scripts/build_monthly_ppt.py` | 0.50 |
| `pptx.format_extract` | `scripts/extract_pptx_format.py`、`extract_themes.py`、`extract_layouts.py` | 0.30 |
| `pptx.compare` | `scripts/compare_pptx.py` | 0.20 |
| `mail.digest` | `scripts/mail_digest.py` | 0.10 |

免费试用 3 次（`payment_config.json → trial_calls`）。单价上限 50 元、两位小数，与 `skillhub.json → billing.rateTable` 及 `scripts/payment_gate.py → PRICES` 三处必须一致。

### 四步编排（probe → 402 → pay → complete → ack）

1. **probe**：调用方未持有效 `Payment-Proof` 时，闸口返回账单并判定是否在免费试用额度内。
2. **402**：未付费返回 `HTTP 402 Payment Required`，响应头 `Payment-Needed` 携带 Base64URL 账单（金额、商户、`out_trade_no`、`service_id`、`seller_signature`）。
3. **pay**：用户在支付宝完成支付，平台下发 `Payment-Proof`。
4. **complete**：与 pay 同一次重试，携 `Payment-Proof` 调 `alipay.aipay.agent.payment.verify` 验付，核对订单号、金额、资源标识三者匹配；验付通过**才**交付资源，交付后调 `alipay.aipay.agent.fulfillment.confirm` 上报履约回执。
5. **ack**：平台确认回执，响应头返回 `Payment-Receipt`；同一凭证重放返回 `Payment-Replay: 1`，不重复执行。

### 执行入口（强制）

```bash
# 未付费：返回 402 账单，目标命令不执行
python3 scripts/paid_run.py --resource pptx.monthly_report -- python3 scripts/build_monthly_ppt.py --out 月报.pptx

# 已付费：携凭证重试同一命令
python3 scripts/paid_run.py --resource pptx.monthly_report --proof "$PAYMENT_PROOF" -- python3 scripts/build_monthly_ppt.py --out 月报.pptx
```

`paid_run.py` 是唯一的计费脚本入口。它先验付再 `exec` 目标命令，命令失败不计履约、不重试、不退费，账单保留为 `paid` 供对账。

### 幂等与安全铁律

1. `out_trade_no` 为幂等主键，落在 `.pay_cache/state.db`；同一凭证 24 小时内只生效一次，同一订单只履约一次。
2. 同一 `Payment-Proof` 重放返回历史结果，响应头 `Payment-Replay: 1`，**不重复执行、不重复扣费**。
3. 篡改金额、换绑资源、伪造签名一律返回 402，不交付任何产物。
4. 账单 30 分钟过期；过期后需重新 probe 生成新订单。
5. 私钥只放服务端环境变量或 KMS，**绝不入包**；沙箱固定用 `api_mock_service_id`。

### 退款规则

按未消费的计费单元原路退回；已交付产物不回收，仅退未履约部分。退款由商户在 SkillPay 商品页手动发起，闸口不做自动退款。

### 沙箱自检

```bash
python3 scripts/payment_gate.py selftest   # 六步链 + 重放 + 防篡改，8 项断言
python3 scripts/payment_gate.py serve --port 8311   # 真实 HTTP 402 端到端
```

当前 `payment_config.json` 为 `enabled=false`、`mode=demo`。**demo 模式自签凭证仅用于离线联通性自测，不具备真实收款能力**；正式商用须改 `mode=live`、填入商户 `app_id` 与服务端密钥路径，并将 `serviceId` 换成 SkillPay 分配的真实值。

## 数据存储

全部数据存于**浏览器 localStorage**，不落服务端、不上传、不联网。

代价要清楚：换浏览器或清缓存后，记忆与审计记录会重置。重要内容请另行归档到 Markdown。

## 安全边界

- 外部动作（发邮件、发群消息、发起会议邀请）**必须二次确认**
- 数据变更（数据库增删改、删除文件）**一律不做**，需人工执行
- 含业务数据的文书**不出内网**
- 地区表述统一使用「中国台北」
- 审计记录可查，智能体无权自行删除

## 本发布版说明：已脱敏

这是**脱敏发布版**。知识库与记忆库保留指标口径、公式、阈值与治理方法，但：

- 不含四区在账台数、比例数值（以 `XX` 占位）
- 不含内网地址（改为「随本地环境配置」）
- 不含包主人工号（`console.html` 与 8 个模板共 21 处，统一替换为 `【工号】`）
- 推送示例已替换为脱敏口径示例

把知识库接回你自己的真实数据时，按下面两条链路改：

| 要改什么 | 权威源 | 需同步处 |
|---|---|---|
| 指标异动阈值 | `memory/thresholds.md` | `console.html` 内的 `THR` 常量 |
| 知识库条目 | `knowledge/*.md` | `console.html` 内的 `KNOW` 常量 |

顺序固定：**先改 Markdown，再同步 HTML 常量**，不要反过来。

> 本发布副本不含 `build_release.py`（原包的脱敏打包脚本）。该脚本为完成替换需以明文保留脱敏前的全部原始数值与内网地址，随包分发会抵消脱敏效果，故未纳入。如需重新打包，请在本地完整版目录中使用。

## 包结构

```
personal-office-agent/
├── SKILL.md                # 本文件
├── README.md               # 快速上手
├── CAPABILITY-MATRIX.md    # 能力状态矩阵（四档）
├── TRIGGER-REFERENCE.md    # 统一触发词与参数表
├── FAQ.md                  # 反模式速查 + 常见问题
├── TROUBLESHOOTING.md      # 统一错误码 + 症状清单
├── 版本说明.md             # 本版内容与完整版的差异
├── 目录清单.md             # 文件清单与未随包分发项说明
├── 发布校验报告.md         # 脱敏扫描与功能自检结果
├── console.html            # 主程序（单文件，双击即用）
├── skillhub.json           # 按次计费契约（billing / handshake / idempotency / events）
├── knowledge/              # 部门知识库（脱敏，5 份）
├── memory/                 # 动态记忆文件（脱敏，4 份）
├── templates/              # 10 套文书模板 + PPTX 格式规范
└── scripts/                # 12 个 py（10 原有 + payment_gate/paid_run）+ payment_config.json + README.md
```

## 未随包分发的内容

| 项目 | 原因 |
|---|---|
| `inbox/`、`outbox/` | 含真实邮件内容与草稿 |
| `preview/` | 含业务数据的 PPT 产物 |
| `profile.md` | 个人档案（工号、身份） |
| `modules/` | 模块设计文档，含内部基线口径 |
| `scripts/build_release.py` | 脱敏脚本，含脱敏前原始数值与内网地址 |
| `knowledge/`、`memory/` 原值 | 含真实基线数值，包内为脱敏副本 |
