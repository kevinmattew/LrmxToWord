# P0-REA-REVIEW — 打印预览 / 打印 / Word 导出 独立评审

- 任务编号：P0-REA-REVIEW（REA Skill 驱动的独立评审与风险排查）
- 评审对象：`lrmx-editor-rust` **main `dd73c66`**（`merge(p4): 合并 P4-UI 实机还原度收口`）
- 参照基线：**P0-CONTRACT v0.11（commit `ec75f5d`）**，本轮仅以用户转述的 6 条要点作为评审基线（该 commit 不在本沙箱对象库内，见 §8-1）
- 评审方式：只读。未修改被评审仓库任何代码、未 commit、未 push；本文档为新增交付物，写在主工作目录
- 评审环境：linux / 2026-12-19 / 无真实干部数据；样本全部为 `p0-golden/samples/desensitized` 的虚构合成数据

---

## 1. 结论（Gate：**BLOCK — 不具备合并条件**）

| 判定项 | 结论 |
|---|---|
| 打印预览 / 打印 / 导出是否同一数据快照 | **否**（预览与导出各读一次 live 模型，不存在“打印作业快照”对象） |
| 是否同一模板 | **是**（只有 `spbmb.docx` 一个模板，sha256 一致，REA 比对 `unchanged`） |
| 是否同一页面设置 | **否**（预览是 px 表单重绘，导出是模板 twips 版面；两套版式引擎） |
| 是否只是表单重绘 / 伪成功 | **是**：预览=只读表单重绘；打印三条命令=明确“待实现”提示 |
| A4/B5/档案审核三套官方模板是否混用 | **当前无混用（也没有 B5/档案审核实现）**；但架构上缺“模板=页面设置”抽象，属高危待建项 |
| 是否 A4 缩放冒充 B5/档案审核 | 当前无 B5 代码，**尚未发生**；风险在 P0 方案落地方式（见 §5） |

主因三条（可复核）：

1. **打印能力为零**：`Command::PrintAll / PrintCurrentPage / PrintCurrentForm` 仅弹“待实现”，无任何打印子系统接入（`crates/lrmx-editor/src/state.rs:373-381`、`app.rs:668-670`）。
2. **预览不是页面渲染**：预览复用编辑态表单的 px 布局（`form.rs` + `theme.rs` 行高 42/36/25 px），窗口宽度被钳到 420–600 px（`app.rs:558`），固定两页（`Page::Front/Back`），不读 `sectPr`、不计算分页、不体现页边距 → **无法预测打印/导出的真实版式**。
3. **v0.11 的“导出文档可见可操作”在代码里不存在**：预览窗口只有页签与告警文字，没有导出按钮；`app.rs:377-379` 的注释仍是旧的“界面不提供按钮、仅保留库内方法”。契约与实现已漂移。

---

## 2. REA Skill 与 REA MCP 的实际可用性（不平滑，但不是全不可用）

### 2.1 环境事实（实测）

| 检查项 | 实测结果 |
|---|---|
| Skill 注册表 | `Skill(reverse-engineer-anything)` → **`Skill 'reverse-engineer-anything' not found`**；本会话可用 Skill 只有 `TRAE-browseruse`、`TRAE-code-mode-orchestrator`、`skill-creator` |
| Skill 文件本体 | 存在于 `~/.trae/skills/reverse-engineer-anything/`（`SKILL.md` + 9 个 `references/*.md`，metadata `version: 64`、`tool_count: 288`） |
| MCP 注册文件 | `~/.config/Trae/User/mcp.json` 有 `rea` 条目（`node …/rea mcp`），但 `rea doctor` 判定 **`state: stale`**（launcher 指向另一个 npx 包/运行时） |
| 本会话 MCP 工具 | `ToolSearch` 检索 `rea/open_binary/inspect_artifact` → 只返回 `computer-use` 系列，**没有任何 REA 工具被加载** |
| REA CLI | `npx -y rea-agents@7.2.0 --version` → `7.2.0`（可取用，npm registry 可达） |
| REA MCP 服务端本体 | 手工 stdio 握手成功：`serverInfo {name:"rea", version:"7.2.0"}`，`tools/list` = **288 个工具**，其中 `open_binary`、`inspect_artifact` 存在 |

结论：**Skill 本体在、服务端能跑、客户端注册没被本会话加载**。因此按 SKILL.md 的“CLI 后备路径”用 `npx rea-agents@7.2.0` 实际执行了工作流，全部调用见 2.2。

### 2.2 调用日志（脱敏；含失败）

| # | 工具/命令 | 输入摘要 | 输出摘要 | 结果 |
|---|---|---|---|---|
| 1 | `Skill` | `reverse-engineer-anything` | `not found`，仅列出 3 个内置 Skill | **失败** |
| 2 | `ToolSearch` | queries: rea / open_binary / MCP binary tools | 无 REA 工具，仅 computer-use | **失败**（预期工具缺失） |
| 3 | `npx rea-agents@7.2.0 --version` | — | `7.2.0` | 成功 |
| 4 | `rea doctor` | — | `cli_package_version 7.2.0`；`skill.installed_version 64 / state aligned`；`registrations[1] client:trae state: stale` @ `~/.config/Trae/User/mcp.json` | 成功（诊断出 stale） |
| 5 | `rea inspect-artifact <模板spbmb.docx> --detail summary --evidence_output /tmp/rea-evidence/template-inventory.json` | 模板路径（仓库内） | `root_format: zip`、`root_sha256 c922cae7…5cbd9`、`node_count 17`、`file 12 / dir 5`、`integrity_contradictions 0`、证据 `ev_6bb3e88f…` | 成功 |
| 6 | `rea extract-artifact <模板> --detail summary` | 同 5 | `PARSE_ERROR: Summary delivery requires --evidence_output so complete source Evidence remains available.` | **失败**（参数用法） |
| 7 | `rea extract-artifact <模板> --output-root /tmp/rea-tpl --evidence_output …` | 同上 + 输出目录 | 解出 11 个 part（`word/document.xml` 85801 B、`styles.xml` 28642 B 等），`containment_verified true` | 成功 |
| 8 | `rea compare-artifacts --left … --right …` | 两份模板副本 | `PARSE_ERROR: Unknown flag: --left` | **失败**（位置参数，非 flag） |
| 9 | `rea compare-artifacts '{"left":{…},"right":{…}}'` | 同上（JSON 入参） | `status: unchanged`；左右 `manifest_id` 相同；`left/right_evidence_ids = ev_9b2c3b0d…` | 成功 |
| 10 | `rea mcp`（stdio 手工握手） | `initialize` + `tools/list` | `rea 7.2.0`，`tool_count 288`，`open_binary/inspect_artifact` 存在；关 stdin 后服务端记 `connection_lost`（预期） | 成功 |

证据边界（必须如实标注）：`inspect-artifact` 只做 ZIP 中央目录清单，**不解析 OOXML 语义**；§3 的页边距/字号结论是“REA 解包 → 本地读取 XML”得到的，属于 observed，不是 REA 的格式语义推断。

### 2.3 恢复方案（按 SKILL.md 的 recovery ladder，未擅自执行）

1. 客户端侧：`rea setup`（刷新 `~/.config/Trae/User/mcp.json` 的 launcher 指向当前安装），随后**重启客户端**——doctor 的 stale 就是这一条。
2. 若仍不加载：用现有安装在 `mcp.json` 写绝对路径 stdio 注册（`<node 绝对路径> <rea 入口脚本绝对路径> mcp`），避免依赖 npx 临时目录。
3. 本次评审期间用 CLI 等价路径继续（已完成），MCP `binary_session` 的 288 工具清单已核实存在。
4. 官方目标缺失（见 §8-1）：拿到 `ZZBRMB.exe` 安装目录或三套 `.doc` 后，走 `open_binary` → `inspect_artifact`，界面行为走 `capture-native-ui-scenario`。

---

## 3. 评审基线核对：v0.11 要点 vs `dd73c66` 实测

### 3.1 独立复核 v0.11 的 A4 数值 —— **一致（observed）**

从 REA 解出的 `word/document.xml` 读到 2 个 `w:sectPr`（twips；1 mm = 56.6929 twips）：

| 项 | 第 1 节（主表页） | 第 2 节（附表页） | v0.11 表述 | 复核 |
|---|---|---|---|---|
| `w:pgSz` | 11907 × 16840 | 11907 × 16840 | A4 210×297 mm | **一致**（210.0 × 297.0 mm） |
| 上边距 | 629 → **11.10 mm** | 1621 → **28.59 mm** | 正面 11.1 / 背面 28.6 | **一致** |
| 左边距 | 1247 → **21.99 mm** | 1191 → **21.01 mm** | 正面 22.0 / 背面 21.0 | **一致** |
| 右边距 | 1134 → 20.00 mm | 1134 → 20.00 mm | （待确认） | 实测两面均 20.0 mm |
| 下边距 | 680 → 12.00 mm | 567 → 10.00 mm | （待确认） | 实测正 12.0 / 背 10.0 mm |
| 默认字体 | `Normal`(styleId=1) `w:rFonts` 宋体 + `w:sz=28` | 同 | 宋体 14 pt | **一致** |

补充事实：`RM templates.xml`（`RMBTemplates.xml`）**不在本仓库、也不在本沙箱**，v0.11 的“与该文件逐项一致”无法独立复核；另一套 `.doc`（B5 / 档案审核）**完全不存在**。

### 3.2 契约与代码的漂移点（需 P0 分支修）

| # | v0.11 / 用户基线 | `dd73c66` 现状 | 证据 |
|---|---|---|---|
| A | 预览底部「导出文档」**可见可操作** | 预览窗口无任何导出按钮；注释仍称“界面不提供按钮” | `app.rs:508-568`、`app.rs:377-379` |
| B | B5/档案审核不得用 A4 缩放冒充 | 代码**无** page size / 模板枚举概念，只有唯一内嵌模板 | `lrmx-docx/src/lib.rs:29`、`package.rs` |
| C | A4 可做“打印 ↔ Word 导出”同版式对拍 | 预览无页面渲染，**无法对拍**（对拍对象不存在） | `app.rs:558-562` |
| D | `spbmb.docx` 为唯一 Word 基准（D-07） | 一致，且模板 sha256 在 Rust/C# 两仓库相同 | REA #9 `unchanged` |
| E | 导出命名/扩展名待确认 | 已默认 `<姓名>.docx` 且覆盖同名文件 | `document.rs` `suggested_stem()` |
| F | `.lrm` 真实格式待确认 | 打开过滤器只有 `lrmx`，无 `.lrm` 分支 | `io.rs:9`、`io.rs:13-19` |

---

## 4. 核心问题：预览 / 打印 / 导出是否“同一快照、同一模板、同一页面设置”

| 维度 | 打印预览 | 打印（三条命令） | Word 导出 | 结论 |
|---|---|---|---|---|
| 数据源 | `state.docs[active].ganbu` 实时借用（`app.rs:548-557`） | 无 | `state.current().ganbu` 实时读取（`app.rs:394`） | 同一内存模型，**但不是冻结快照**；没有 job/快照/版本号 |
| 模板 | 无模板概念（px 表单常量） | 无 | 内嵌 `spbmb.docx`（`lib.rs:29`） | **不同源** |
| 页面设置 | 无：不读 `pgSz/pgMar`；纸面宽度 420–600 px 钳制 | 无 | 模板 `sectPr` 透传（A4 + 2 节） | **不同源** |
| 分页 | 固定 2 页（`Page::Front/Back`），不计算 | 无 | 由 Word/LibreOffice 排版决定 | **不互通** |
| 长简历 | 只读分支按行数**截断**（`form.rs:803-818`） | 无 | 全量写入，靠固定行高裁剪（D-04） | **两套裁剪语义** |
| 多家庭成员 | px 行流，不改变页数 | 无 | >7 人**克隆行扩表**（`fill.rs:371-381`）→ 可能变 3 页 | **预览会低估页数** |
| 失败分支 | 无（纯渲染） | 无 | 写盘/结构错误 → 状态栏 + 弹窗（`app.rs:399-402`） | 只有导出有失败分支 |
| 取消 | 关窗即退出预览 | 无 | 文件对话框取消 → 明确提示（`app.rs:388-391`） | 导出侧处理正确 |

关键定性：
- **预览 = 编辑态表单的只读重绘**（`form.rs` 文件头注释自述：“`read_only` 为打印预览复用同一套布局”），属典型的“表单重绘冒充打印预览”。
- **页数量承诺不可靠**：`crates/lrmx-docx/assets/README.md:19-21` 写“输出固定为 2 页”，但 `fill.rs:371-381` 在成员 >7 时会克隆行；实测基线 PDF 为 11/11 全 2 页（`acceptance/p2p3/out/p2-docx-pdf.json`，ours=2 / baseline=3），**只在 ≤7 成员样本上成立**。而 `acceptance/p1/fixtures/family_8_members.lrmx` 恰是 8 人样本 —— 该组合没有被 docx/PDF 验收覆盖。
- **“伪成功”风险已具体化**：任何“预览 2 页 → 打印/导出 3 页”的差异都会直接命中用户列的“伪成功”判据。

---

## 5. 模板混用与“A4 缩放冒充 B5/档案审核”风险（重点项）

### 5.1 现状：没有混用，但也没有防线

- 仓库内**只有一份**模板（`crates/lrmx-docx/assets/spbmb.docx`），与 C# 仓库 `spbmb.docx` 经 REA 比对 `unchanged`（同 manifest），`spbmb1.docx` 已按 D-07 退出基准。
- 代码里**不存在** page size / orientation / 模板枚举 / 纸张选择任何抽象；`lib.rs` 直接 `include_bytes!` 一个模板，`package.rs` 全量透传 part。
- 因此当前**不会混用**，但也**没有任何机制阻止**下一分支用“把 A4 版面按比例缩放”实现 B5/档案审核——这正是需要提前设卡的地方。

### 5.2 结构性风险（推断，需 P0 方案正面回答）

1. 预览没有“页面模型”（纸张/边距/分页），一旦加 A4/B5 切换，最省事的实现就是 `scale = target_width / 600px`，即**缩放冒充**。
2. Word 导出只有一个内嵌模板，若 B5 走“改 `pgSz` 常量”，就会与官方 B5 `.doc` 的真实边距/字号脱钩（官方三套模板右/下边距尚未确认）。
3. B5 规格本身未定：ISO B5 176×250 vs JIS B5 182×257 —— 若代码里先写死一个，后续所有版式对拍基线全部作废。

### 5.3 建议的强制约束（写进 P0 方案，评审时逐条验）

- **单一页面设置来源**：预览与导出都必须从同一份“页面描述”（来自模板 `sectPr` 或显式 `PageSpec`）取 `pgSz/pgMar`，禁止预览侧另写一套常量；A4 对拍的前提就是这个。
- **模板 = 页面设置的单位**：`TemplateKind { A4, B5, ArchiveReview }` 与模板文件/`sectPr` 一一绑定；**没有对应 docx 的档位直接 `unimplemented`/禁用并提示“待官方模板”**，不得回退到 A4。
- **禁止缩放断言**：代码评审时搜索 `scale`/`resize`/`* (target / base)` 出现在纸张分支即拦截；B5 档必须给出 B5 自己的 `pgSz/pgMar` 数值与来源（哪个 `.doc`、哪个节）。
- **对拍口径固定**：A4 才做“打印预览 ↔ docx 渲染（LibreOffice/WPS）逐页/逐边距对拍”；B5/档案审核在拿到官方 `.doc` 前只做“未实现”声明，不进对拍矩阵。

---

## 6. 风险清单

严重度：**S1 阻断合并 / S2 须在 P0 方案内闭环 / S3 记录跟踪**

| ID | 级别 | 风险 | 证据 | 建议 |
|---|---|---|---|---|
| R-01 | S1 | 打印完全未实现，三条打印命令是提示框；无打印子系统、无打印机枚举/无打印机分支 | `state.rs:373-381`、`app.rs:668-670` | P0 必须给出打印技术路径（CUPS/系统打印对话框/导出 PDF 打）与“无打印机/取消/失败”分支 |
| R-02 | S1 | 预览不是页面渲染：px 表单重绘、宽度 420–600 px、固定 2 页、不读 `sectPr` | `app.rs:558-562`、`theme.rs:34-40`、`state.rs:195-200` | 预览改由页面模型（纸张+边距）驱动；否则不得宣称“打印预览” |
| R-03 | S1 | v0.11 要求预览有「导出文档」按钮，代码没有；旧注释仍写“仅内部方法” | `app.rs:377-379`、`app.rs:508-568` | P0 分支同时改代码与帮助文案，避免“契约说可见、实机不可见” |
| R-04 | S1 | 页数承诺失真：资产 README 称“固定 2 页”，>7 家庭成员会扩行 | `assets/README.md:19-21`、`fill.rs:371-381`、`p0-golden/CONTRACT.md` D-13 Q25 仍“待定” | 先裁决 D-13（扩行/缩字号），再改文案与验收；验收须含 8 人样本 |
| R-05 | S1 | 预览与导出裁剪语义不同（预览按行截断；导出全量+固定行高） | `form.rs:803-818`、D-04 | P0 明确“预览必须显示与导出相同的裁剪结果”或明确标注“预览不保证溢出部分” |
| R-06 | S2 | 无打印快照：导出/打印直接读 live 模型，单线程阻塞 UI，无进度/取消 | `app.rs:394`、`io.rs:61-69` | 引入 `RenderSnapshot`（字段+照片+派生年龄冻结），导出/打印基于快照；50 份批量时给进度与取消 |
| R-07 | S2 | 打印范围/份数/单双面/分页全部无定义（全部/正/背/当前页/当前表/指定范围） | 全仓库无相关代码；命令标签仅 4 条 | 契约补齐语义映射（页 = 正面/反面？表 = 一人两页？），并定义非法范围 |
| R-08 | S2 | 50 份同时编辑：`docs` 无上限、无批量打印/批量导出、无内存与耗时策略 | `state.rs:277-290`、`app.rs:377-431` | 明确 50 份场景的入口（批量导出/批量打印）与失败汇总；补 50 份压测 |
| R-09 | S2 | 批量导出命名 `姓名.docx` 会**同名覆盖**且文件名即 PII | `document.rs` `suggested_stem()` | 契约定命名规则（含重名后缀）；PII 目录策略与提示 |
| R-10 | S2 | 导出 docx **继承模板元数据**：`dc:creator=COMPAQ`、`lastModifiedBy=后来`、`lastPrinted=2015-07-02`、`Company=JadeBird`、`Pages=2`、`Words=179` | REA 解出 `docProps/core.xml`、`app.xml`（`package.rs` 全量透传） | P0 决定是否清洗/重写 `docProps`；`Pages/Words` 与实际页数不一致会被“文档属性”暴露 |
| R-11 | S2 | 脏关闭无保护：`any_dirty()` 定义了但全仓库无调用，无 `CloseRequested` 拦截 | `state.rs:293`、`app.rs:616-619` | 合并前必须加“未保存确认”，否则 50 份场景极易数据丢失 |
| R-12 | S2 | `.lrm`（legacy）完全不支持，打开过滤器只有 `lrmx` | `io.rs:9` | 契约确认 `.lrm` 真实格式；不支持也要给明确错误文案而非“解析失败” |
| R-13 | S2 | 快捷键未实现（含“输入框内 Ctrl+方向键是否翻页”争议） | `app.rs:499`（帮助文案“快捷键 / hover / 校验错误态：未确认，未实现”） | 契约裁决后实现；注意与 egui 文本编辑的光标跳词冲突 |
| R-14 | S2 | 浏览记录/批量修改仍是占位弹窗 | `state.rs:386-405` | 与 50 份/批量场景一起排期，避免“看起来有入口但不可用” |
| R-15 | S3 | User 配置覆盖无载体：无配置文件、无 eframe 持久化，`last_dir` 仅内存 | `main.rs`、`state.rs:226` | B5/档案审核与导出默认值若需用户覆盖，先引入配置层 |
| R-16 | S3 | 验收产物过期：`acceptance/p2p3/out/summary.json` 仍为 `gate: fail`（`tested_commit 64ab1fd`，P3-F1），但 P3 报告称已修 | `acceptance/p2p3/out/summary.json`、`p3-golden/REPORT.md:170` | 合并前在 `dd73c66`（或 P0 分支头）重跑 `run_all.sh` 并提交新 summary |
| R-17 | S3 | 预览与编辑共用同一 `paper_frame` 但宽度钳制不同（编辑 360–900；预览 420–600），宽屏下比例不一致 | `app.rs:267`、`app.rs:558` | 预览应固定“物理比例+缩放倍率”，与窗口宽度解耦 |
| R-18 | S3 | IME 组字未上屏时导出可能取到“未提交文本” | 推断（egui `TextEdit` + `response.changed()`，`form.rs:842-845`） | 导出/打印前主动 `surrender_focus`/提交一次，作为低概率但零成本加固 |

离线与 PII 小结：`Cargo.toml` **无任何网络依赖**（无 reqwest/hyper/tokio/ureq）；模板 `word/_rels/document.xml.rels` **无 `TargetMode="External"`**；字体取系统（缺失进错误页，不静默降级）。真正的 PII 面在 **导出文件名（姓名）** 与 **docx 模板元数据**（R-09/R-10），与“是否联网”无关。

---

## 7. 合并前检查项（P0 分支到达后逐条验）

**A. 版式同源**
- [ ] 预览与导出都从同一 `PageSpec`（`pgSz/pgMar`，单位 twips→mm）取版面，代码中不存在第二套纸张常量
- [ ] A4 对拍通过：预览页数/四边距/标题位置 与 `spbmb.docx` 渲染（LibreOffice 或 WPS）逐项一致
- [ ] `pgMar` 数值与 §3.1 实测一致（正 11.1/22.0/20.0/12.0；背 28.6/21.0/20.0/10.0 mm），变更需说明来源

**B. 模板不混用**
- [ ] 存在 `TemplateKind`（A4 / B5 / 档案审核）与模板/`sectPr` 的显式绑定
- [ ] B5、档案审核在缺少官方 `.doc` 时返回“未实现/缺模板”错误，**不得回退 A4、不得缩放**
- [ ] 全仓库搜索无“把 A4 尺寸按比例缩放当 B5”的实现（`scale`/`resize`/宽度比例常量）
- [ ] B5 规格（ISO 176×250 / JIS 182×257）已在契约中定论并落到测试

**C. 打印能力**
- [ ] 打印范围（全部/正/背/当前页/当前表/指定范围）语义与页模型一致，非法范围有明确报错
- [ ] 份数、单双面、逐份/逐页排序有明确实现或明确“不支持”
- [ ] 无打印机 / 渲染失败 / 用户取消 / 部分失败（多份时）四个分支都有可见结果，不静默成功
- [ ] 打印与导出使用**同一快照**（同一 job 输入），且有测试证明二者页数与内容一致

**D. 内容边界**
- [ ] 长简历（case24，26 条）：预览、打印、导出三处裁剪一致（或契约明确差异）
- [ ] 家庭成员 8 人（`family_8_members.lrmx`）：页数与预览一致，验收覆盖
- [ ] 照片缺失/非 JPEG/尺寸 376×460 与 406×504：三处一致降级，不中断整份
- [ ] A4 下“填表人/审批机关/呈报单位”落页正确（不出现跨页错位）

**E. 文件与状态**
- [ ] 50 份批量场景（打开/编辑/导出/打印）有入口、有进度、有逐条失败汇总
- [ ] 脏关闭拦截（关窗、退出、批量关闭）已实现并测试（`any_dirty` 不再是死代码）
- [ ] legacy `.lrm`：支持或给出明确拒绝文案
- [ ] 导出命名规则落实（重名不覆盖、PII 提示），默认名与契约一致

**F. 质量门禁（在本沙箱已实测 `dd73c66`）**
- [x] `cargo fmt --all --check` → 无差异
- [x] `cargo test -p lrmx-core -p lrmx-docx` → 82 passed / 0 failed
- [x] `cargo test -p lrmx-editor` → 58 passed / 0 failed（49 unit + 9 UI）
- [ ] `cargo clippy --workspace --all-targets -- -D warnings`（本轮未跑，避免长时间编译，需在 P0 分支跑）
- [ ] `acceptance/p2p3/run_all.sh` 在当前 HEAD 重跑，`summary.json` 更新且 `gate: pass`

---

## 8. 未验证 / 待确认（如实记录）

1. **P0-CONTRACT v0.11 原文不可读**：`git cat-file -t ec75f5d` → `Not a valid object name ec75f5d`；`git ls-remote origin` → 需要凭据（`could not read Username for 'https://github.com'`）。本报告的 v0.11 结论全部来自用户转述的 6 条要点，**未逐字核对契约文本**。合并前请把 `ec75f5d` 推入本仓或提供 CONTRACT v0.11 文件。
2. **官方 3.2.1.6 产物缺失**：全盘无 `ZZBRMB.exe`、无任何 `.doc`、无 `RMBTemplates.xml` → A4 以外档位、官方打印对话框、打印范围/份数的官方行为都无法取得一手证据；REA 也无从分析（`open_binary` 无目标）。
3. **B5 规格未定**（ISO vs JIS），且三套模板右/下边距仅 A4 已知。
4. **`.lrm` 真实格式未知**，仓库无样本。
5. 未做 GUI 实机截图复核（本轮为只读代码评审 + 既有 `p4-golden/screenshots`），未启动 Xvfb 重跑界面。
6. `clippy` 与 `acceptance/run_all.sh` 未在本轮执行（只读评审 + 编译耗时），列为合并前必跑项。

---

## 9. 证据索引（便于复核）

- 打印/预览：`crates/lrmx-editor/src/state.rs:65-72,195-200,368-381`；`crates/lrmx-editor/src/app.rs:377-404,494-499,508-568,668-670`
- 版式常量：`crates/lrmx-editor/src/theme.rs:34-40,72-82`；`crates/lrmx-editor/src/form.rs:1-9,800-819`（只读截断）、`FrontLayout::new`（`info 4×42 + education 2×76 + duty 3×36 + resume 168` → 596 px）
- 导出：`crates/lrmx-docx/src/lib.rs:1-29`、`package.rs:1-78`、`fill.rs:32-35,365-381`、`assets/README.md:17-21`
- 模板实测：REA `extract-artifact` 解出的 `word/document.xml`（2×`sectPr`、`pgSz 11907×16840`）、`word/styles.xml`（`Normal` 宋体 `w:sz=28`）、`docProps/core.xml`、`docProps/app.xml`、`word/_rels/document.xml.rels`（无 External）
- 验收证据：`acceptance/p2p3/out/summary.json`（gate fail @ 64ab1fd）、`acceptance/p2p3/out/p2-docx-pdf.json`（ours 2 页 / baseline 3 页 × 11）
- 契约与报告：`p0-golden/CONTRACT.md`（v0.10，无打印章节；D-13 Q25 待定）、`p4-golden/REPORT.md:79-96,151-180`、`p2-golden/REPORT.md`
- 依赖与离线：`Cargo.toml`（无网络 crate）
