# 常见问题与反模式速查 · Hy个人办公智能体

> 出品：莫扎特.ai　｜　适用版本：v1.0.4
>
> 把原先散落在脚本注释、PPT 格式规范、安全边界和界面提示里的坑点集中到这一页。
> 测评指出「常见错误清单、替代方案及集中 FAQ 缺失」，本文件即为该缺口的补齐。
> **查报错请先去 `TROUBLESHOOTING.md`；查「能不能 / 该不该」看这里。**

---

## 一、反模式 → 替代做法速查（14 条）

| # | 别这么做 | 为什么危险 | 改怎么做 | 原始出处 |
|:-:|---|---|---|---|
| A1 | 把工作台「快捷指令」按钮当成已执行的任务 | 点击只写一条审计日志 + toast，不生成任何内容 | 复制按钮文字交给 AI 助手，或到对应视图手动操作 | `console.html` 快捷指令点击处理 |
| A2 | 认为开启「主动感知」就会定时收到提醒 | 只有开关与时间配置，无采集、无调度、无推送进程 | 外接系统任务计划 / cron 做采集，结果手动填入；本包不提供调度器 | `console.html` 主动感知视图 |
| A3 | 认为记忆已自动写回 `memory/*.md` | 数据只在浏览器 localStorage，包内无落盘实现 | 手动导出归档；用 `sync_check.py` 校验 md ↔ HTML 是否漂移 | `SKILL.md`「数据存储」 |
| A4 | 直接改 `console.html` 里的 `KNOW` / `THR` / `TPL` 常量 | Markdown 是权威源，改 HTML 会被下次同步覆盖，产生口径漂移 | 先改 `knowledge/*.md` / `memory/thresholds.md` / `templates/*.md`，再同步 HTML | `CAPABILITY-MATRIX.md` 第五节 |
| A5 | 在脚本里写死本机绝对路径 | 换电脑即失效，且旧版路径夹带可识别个人标识 | 用 `HY_OFFICE_*` 环境变量或 `scripts/_common.py` 的 `env_path()` | `scripts/README.md` |
| A6 | 认为「零依赖、零安装」等于 7 个脚本都能直接跑 | 零依赖只适用于 `console.html`；脚本需 `python-pptx` / `lxml` / `node` / 自备 PPTX 模板 | 先跑 `python scripts/env_check.py` 看 OPTIONAL 项 | `scripts/README.md` |
| A7 | 用 `is_not_reminder` 筛「重要邮件」 | 该字段在此邮箱中恒为 false，筛选命中全部邮件、无区分度 | 只用「未读 / 含附件 / 其他」三分类 | `scripts/mail_digest.py` 文件头 |
| A8 | 把邮件回看天数设成 >7 天 | 邮箱读取范围硬限制为当前时刻前后 7 天，超出返回 680220 | 最大 7 天（脚本已做 `min(days, 7)` 钳制） | `scripts/mail_digest.py` 文件头 |
| A9 | 生成 PPT 时只改文字、忽略母版/版式/主题 | 会破坏模板一致性，出现字体与配色漂移 | 以模板为基底复制后替换占位符；用 `compare_pptx.py` 做全细节对比 | `scripts/build_monthly_ppt.py`、`templates/pptx-format-spec.md` |
| A10 | 逐页排版时不检查溢出 / 重叠 / 留白 | 文字超框、元素压叠是 PPT 生成最常见的静默错误 | 按 `templates/pptx-format-spec.md` 的逐页排版校验清单核对 | `templates/pptx-format-spec.md` |
| A11 | 让智能体自动执行发邮件、发群消息、数据库增删改、删文件 | 越过安全红线；包内也没有执行通道 | 外部动作一律人工执行 + 二次确认；数据变更由人操作 | `SKILL.md`「安全边界」 |
| A12 | 把含业务数据的文书发到外网 / 公网 AI 服务 | 违反「含业务数据的文书不出内网」 | 用本包离线生成，或走内网部署 | `SKILL.md`「安全边界」 |
| A13 | 把 `【工号】` 占位符当成真实工号，或反过来把真实工号填进发布包 | 前者生成错误文书，后者抵消脱敏 | 本地使用时按实际填写；对外发布保持占位符 | `发布校验报告.md` |
| A14 | 以 `版本说明.md` / `目录清单.md` 里的旧版本号判断当前版本 | 这些文件曾标 v1.0.1 / v1.0.0，与程序实际版本不一致 | 以 `SKILL.md` frontmatter 的 `version` 为准；`sync_check.py` 会校验 6 处一致 | `版本说明.md`、`目录清单.md` |

---

## 二、常见问题（按场景）

### Q1｜双击 `console.html` 打不开 / 页面空白？
先换 Chrome / Edge 打开；再按 F12 看 Console 是否有脚本错误。
**不需要**起服务、不需要联网、不需要 Python。若仍失败，跑 `python scripts/sync_check.py` 确认包文件完整。

### Q2｜填完模板点「生成」后，怎么拿到文件？
本包生成的是**正文文本**，不是 `.docx` / `.pdf` 文件。点「复制」后粘贴到你的文档工具里。
Word / PDF 导出属 📋 仅规划，见 `CAPABILITY-MATRIX.md` 第四节。

### Q3｜换电脑 / 清缓存后记忆和审计记录没了？
设计如此：数据只存浏览器 localStorage，不落服务端。重要内容请另行归档到 Markdown。
这不是故障，`console.html` 对 localStorage 异常已有 try/catch 降级。

### Q4｜「快捷指令」点了没反应？
它只写审计日志并弹提示。去「审计日志」视图能看到那条 `L0 / 接收指令` 记录，即属正常。
详见 `CAPABILITY-MATRIX.md` 第二节。

### Q5｜「主动感知」开了但没收到任何提醒？
预期行为：本页只保存开关与时间，不产生推送。需要真实推送须外接调度与数据采集。
详见 `CAPABILITY-MATRIX.md` 第二节与第四节。

### Q6｜跑脚本报 `[E-110] 依赖缺失`？
`python -m pip install python-pptx lxml`。这只影响可选脚本，`console.html` 不受影响。
全部错误码见 `TROUBLESHOOTING.md`。

### Q7｜跑 PPT 脚本报 `[E-201] 输入文件不存在`？
**PPTX 模板本体未随包分发**（含真实版式素材，不宜外发）。
把 `HY_OFFICE_TPL_PPTX` 指向你自备的模板；只想看格式规范可直接读 `templates/pptx-format-spec.md`
或使用包内 3 份已提取的 JSON 样例。

### Q8｜想改阈值 / 知识条目，改哪个文件？
阈值 → `memory/thresholds.md`；知识 → `knowledge/*.md`；模板 → `templates/0X-*.md`。
**先改 Markdown，再同步 `console.html` 的 `THR` / `KNOW` / `TPL` 常量**，最后跑 `sync_check.py`。

### Q9｜为什么包里没有 `inbox/` `outbox/` `preview/` `profile.md` `modules/`？
这些含真实邮件、业务数据、个人档案与内部基线，属脱敏边界外内容，见 `目录清单.md`。
同理不含 `scripts/build_release.py`（该脚本需明文保留脱敏前原始数值）。

### Q10｜`mail_digest.py` 能直接用吗？
不能开箱即用：需外部邮件查询命令与企业微信邮箱授权，且需 `HY_OFFICE_NODE_BIN` 或 PATH 里的 `node`。
未授权时请跳过该功能，不要伪造摘要。详见 `CAPABILITY-MATRIX.md` 第三节。

### Q11｜部署到内网需要装什么？
把 `console.html` **单个文件**复制到任意内网静态目录即可，例如 `http://<内网IP>/console.html`。
其余文件是文档与可选脚本，不参与主程序运行。

### Q12｜怎么确认我手上的包是完整、未漂移的？
```bash
python scripts/env_check.py     # 环境与核心文件
python scripts/sync_check.py    # 版本 / 数量 / 脱敏 / 错误码 / 入口
```
两条都返回 0 即可。发布前请务必跑一遍，替代旧版「只做静态脱敏扫描」的校验方式。

---

## 三、口径与安全红线（复述，便于一页查全）

- 外部动作（发邮件、发群消息、发起会议邀请）**必须二次确认**，且一律由人执行。
- 数据变更（数据库增删改、删除文件）**一律不做**。
- 含业务数据的文书**不出内网**。
- 地区表述统一使用「中国台北」。
- 审计记录可查，智能体无权自行删除。
- 知识库 / 记忆库为**脱敏副本**，基线数值请对照当期看板获取。

---

*相关：`CAPABILITY-MATRIX.md`（能力状态）· `TROUBLESHOOTING.md`（错误码与症状）· `TRIGGER-REFERENCE.md`（触发词与参数）· `scripts/README.md`（脚本指南）*
