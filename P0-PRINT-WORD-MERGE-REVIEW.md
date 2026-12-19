# P0-PRINT-WORD 合并前独立审查（REA 驱动，第二轮）

- 任务：P0 打印预览 / 打印 / 导出文档 —— 合并前 Gate 复审
- 被测提交：`0485f1e`（`feat(print): 真实打印预览/打印/导出 + 三套模板页设置与元数据重写`）
- 分支 / 基线：`trae/agent-02e37333d0bd20e1` ⊃ `dd73c66`（中间另有 `1535d2d`、`1ecf5e7` 两个 `feat: update workspace` 提交）
- 契约基线：`ec75f5d`（`CONTRACT.md` v0.11 + `PRINT-CONTRACT.md` v1.0），本轮已逐字核对
- 方式：只读。未改代码、未 commit、未 push；评审在 `/tmp` 的独立浅克隆中进行（工作区仓库保持 `dd73c66`、无改动）
- 数据：仅 `p0-golden/samples/desensitized` 虚构样本与仓库内既有产物，无真实干部数据

## 0. 证据链完整性（先验）

| 项 | 校验 | 结果 |
|---|---|---|
| `p0-print-word.bundle` | `sha256sum` | `37bc1a64586fe7fd077d32d3d1622cb87a7aa410ff225f0137ff8be638b1ede0` **一致** |
| bundle 可直接 clone | `git clone <bundle>` | **失败**（`Could not read c28640c8…`，浅克隆导出，符合预期） |
| 正确取法 | 在含 `dd73c66` 的克隆里 `git fetch <bundle> refs/heads/trae/agent-02e37333d0bd20e1:refs/heads/p0review` | 成功，HEAD = `0485f1e` |
| `p0-contract-v0.11.bundle` | `sha256sum` | `a2b8cf8fdff5dd9dcdb7488093f6e8d6ac1c9278e93824c94c1e492b5d665fbf` **一致** |
| 契约提交 | fetch 后 `git show ec75f5d` | `docs(p0): 固化官方 3.2.1.6 打印/导出契约 v0.11`，diff 仅 5 个文档文件，`crates/` 无改动（与 `VERIFY.txt` 一致） |

commit 链：`dd73c66 → 1535d2d → 1ecf5e7 → 0485f1e`，`git diff --stat dd73c66..0485f1e` = 146 文件 / +6154 / −117。

---

## 1. 结论（Gate：**8 条中 5 条关闭、3 条部分关闭 → 不建议无条件合并**）

| # | 上轮 Gate 条目 | 判定 | 一句话依据 |
|---|---|---|---|
| G1 | 真实打印 / 预览链路（非表单重绘） | **已关闭** | 预览=真实 `docx→LibreOffice PDF→PNG`；打印=虚拟 spool / `lp`；旧 `PreviewState` 与重绘窗口已删除 |
| G2 | 可见「导出文档」 | **已关闭** | 预览底部「打印 / 导出文档 / 关闭」三按钮，`add_enabled(can_export())`；实测导出 docx 2 页 A4 |
| G3 | 模板抽象 + B5/档案审核门禁 | **部分关闭** | `PaperKind/PageSetup` 抽象与默认拒绝都在；但 B5/档案审核正文确由 A4 内容等比缩放（`table_scale=0.8125`、`row_scale≈0.8306`），与 `PRINT-CONTRACT §3 补充2`「禁止用 A4 等比缩放冒充」字面冲突，仅靠「默认禁用 + 显式勾选 + 标注非官方」缓解 |
| G4 | >7 家属 docx/PDF 验收 | **部分关闭** | 新测试断言克隆行 ≥15、真实 PDF、预览 ≥2 页；**未断言导出页数**（`PA-19` 要求 2 页，8 人极可能 3 页） |
| G5 | 长简历同裁剪 | **已关闭** | 预览/打印/导出共用同一 `fill` 与模板固定行高；实测各面 1 页（case24 26 条简历不增页） |
| G6 | 元数据清理 | **部分关闭** | `core.xml`/`app.xml` 的 `creator/lastModifiedBy/Company/lastPrinted` 已重写；**`docProps/custom.xml` 仍留 WPS `KSOProductBuildVer 2052-11.1.0.14309` + `ICV`**，`app.xml` 仍留 `Pages=2 / Words=179 / Template=Normal.dotm` 陈旧值 |
| G7 | 同名不覆盖 | **已关闭（规则待裁决）** | `unique_path` 追加 `-2/-3`，单测锁定；但命名用 `姓名.docx`，与 `PRINT-CONTRACT U-01` 暂定的 `{源文件名}-任免审批表.docx` 不一致 |
| G8 | 快照接口 | **部分关闭** | `FormSnapshot` 类型 + 后台线程克隆已就位；但 `PrintDialog::sync()` 只在「设置/当前表」变化时重渲染，**文档内容编辑不会让预览失效**，打印/导出却取新数据 → 预览与产物可能不同版本，且界面无版本标识（违反 `D-20 Q52` 冻结语义） |

**门槛结论**：本轮实现质量明显高于上轮，G1/G2/G5/G7 可签收；G3/G4/G6/G8 需补 4 处小改或明文裁决后方可合并。若按 `PRINT-CONTRACT` 全量 `PA-01~PA-29` 验收，另有 4 条**明确未实现**（`PA-20` 快捷键、`PA-25/PA-29` 浏览记录、`PA-26` 批量修改、`PA-27` 脏关闭），需契约方确认是否属本分支范围。

---

## 2. REA 调用日志（本轮实测，脱敏）

| # | 工具/命令 | 输入摘要 | 输出摘要 | 结果 |
|---|---|---|---|---|
| 1 | `Skill(reverse-engineer-anything)`（上轮） | skill 名 | `not found`；本会话仅 3 个内置 Skill | 失败（注册未加载，沿用上轮结论） |
| 2 | `rea doctor` | — | `cli 7.2.0`；`skill 64 / aligned`；`registrations[1] client:trae` 仍 **stale**；node/host 健康 | 成功（诊断） |
| 3 | `rea inspect-artifact p0-print/docx/case23.docx --detail summary` | 导出产物 | `root_format: zip`、`root_sha256 a7bb0ad2045d2445fa55e1b6a571ac35b50fa1edb807eb5e6fb18840d2909855`、`node_count 13`、`occurrence 13` | 成功 |
| 4 | `rea compare-artifacts '{left:a4-front.pdf,right:b5-front.pdf}'` | 两份打印 PDF | `code: target_unavailable / unsupported binary format`，`retry_class: change_first`，`leading_bytes: 255044462d312e37…`（`%PDF-1.7`） | **失败**（REA 不识别 PDF，按其 remediation 改走熵/哈希） |
| 5 | `rea inspect-byte-entropy p0-print/pdf/a4/case23-front.pdf` | A4 正面 PDF | `sha256 05944edd2d416288393d31d4b51d9dcdf9c25cc50a52da16f709d5150db1a102` | 成功 |
| 6 | `rea inspect-byte-entropy p0-print/pdf/b5/case23-front.pdf` | B5 正面 PDF | `sha256 edfec721c7a56c302dacc5cb5e227dbd778de6c601f39a8a6b36922d1abe66c4` | 成功（与 A4 不同 → 非同源复用） |
| 7 | `rea extract-artifact p0-print/docx/case23.docx --output-root /tmp/rea-p0-docx` | 导出产物 | 解出 13 个 part（`word/document.xml` 95768 B、`docProps/core.xml` 694 B …），`containment_verified: true` | 成功 |
| 8 | 本地（REA 解包后）读 `docProps/core.xml` / `custom.xml` / `app.xml` | 同 #7 | `creator/lastModifiedBy = lrmx-editor-rust`、`created/modified = 2026-12-19T00:00:00Z`、无 `COMPAQ/JadeBird/lastPrinted`；**custom.xml 残留 WPS 两项** | 观察到 |

> 与上轮一致：REA 的 MCP 注册仍为 stale，本会话未加载 REA MCP 工具（288 工具在服务端存在，上轮已用 stdio 握手证实）；所有调用走 `npx rea-agents@7.2.0` CLI 等价路径。恢复方案不变：`rea setup` + 重启客户端。

---

## 3. 八条 Gate 的逐条核验（含我自己的独立复算）

### G1 真实打印 / 预览链路 —— 关闭

- 旧 `PreviewState` / `preview: Option<...>` 与表单重绘窗口已删除（全仓库仅剩 `print.rs:228 pub preview: Option<PreviewImage>`）。
- 链路：`build_side_docx` → `Renderer::render_docx`（LibreOffice headless，独立 profile）→ `pdf_page_count` → `pdftoppm` 栅格化 → egui `Texture`（`app.rs:889-906`）。
- 打印：`printer.rs` 用 `lpstat` 发现队列、`lp` 提交（`sides`、`num-copies`、`page-ranges`），虚拟 PDF 队列写 spool；`SubmitReport` 逐表保留失败原因。
- 我实测：`cargo test --workspace` = **208 passed / 0 failed**，其中 `lrmx-print/tests/render_pdf.rs` 5 项真实渲染耗时 **48.24s**，`pdfinfo` 复核页数。
- 残留：本沙箱无 `lp/lpstat`，真实队列只验证到参数拼装与错误分支；**Windows 打印后端未实现**（报告已承认）。

### G2 可见「导出文档」—— 关闭

- `app.rs:947-952`：`add_enabled(dialog.can_export(), Button::new("导出文档"))`，`can_export = !busy && template_allowed()`。
- 导出真实落盘：`Session::export_documents` → `unique_path` → `fs::write`；单测锁定 `乙.docx` 与 2 份批量。
- 我独立复核：`soffice` 转 `p0-print/docx/case23.docx` → `Pages: 2`、`595.304 × 841.89 pts (A4)`，与「正面 1 页 + 反面 1 页」一致。

### G3 模板抽象与 B5/档案审核门禁 —— 部分关闭（**需裁决**）

- 抽象存在：`PaperKind{A4,B5,DangAn}` + `PaperSpec` + `PageSetup`（纸张/正反面页边距/字号/表格·行高·照片缩放）。
- 门禁存在且默认关闭：`check_template()` 在 `print()` 与 `export_documents()` 入口，非 A4 且未勾选 → `PrintError::UnofficialTemplate`；UI 仅在非 A4 时显示勾选框与 `UNOFFICIAL_NOTE` 横幅；`can_print/can_export` 同步置灰。
- A4 身份性：`PageSetup::template_default()` 与模板 `sectPr` 数值一致；`is_template_default()` 时不改写任何 XML（`fill.rs` 走 `None` 分支）；我复核 `p0-print/docx/case23.docx` 的 `pgSz 11907×16840`、`pgMar 629/1134/680/1247` 与 `1621/1134/567/1191`，与模板**逐值相同**。
- B5 不是 A4 出纸：`pdfinfo` 实测 B5 正面 = `498.898 × 708.661 pts`（176×250mm），A4 = `595.304 × 841.89 pts`；REA 哈希 `05944edd…` vs `edfec721…` 不同。
- **冲突点**：B5 的**正文版式**由 A4 模板内容等比缩放而来（`table_scale 0.8125`、`row_scale 0.8306`、照片同步缩放）；`PRINT-CONTRACT §3 补充2` 写「必须独立取版式，**禁止**用 A4 等比缩放冒充」。实现方的处理是「默认禁用 + 显式勾选 + `official_template=false` + 横幅」，属于诚实的参数近似，但字面上仍触碰该禁令。
  → 需要契约方一句话裁决：**「默认禁用 + 显式勾选 + 标注非官方」是否等价于合规**；若否，B5/档案审核必须在拿到官方 `.doc` 前彻底不可打印/导出（只留预览占位）。

### G4 >7 家属 docx/PDF 验收 —— 部分关闭

- 新测试 `eight_member_family_renders_with_expanded_rows`：解析 `acceptance/p1/fixtures/family_8_members.lrmx`（断言 8 人）→ 生成反面 docx → 断言 `<w:tr` ≥ 15 行 → 真实 PDF 渲染 → 预览总页 ≥ 2。
- 缺口：**没有断言「导出 docx 的页数」**，而 `PA-19` 明确要求「导出产物页数 2」。8 人扩行后附表极可能变 3 页（上轮已指出 `assets/README.md` 的「固定 2 页」被改写为「取决于内容」，说明作者已意识到）。
- 建议：补一条 `export_docx_page_count == 2`（或按实际裁决为 3）的断言，并把 `PA-19` 的「页数 2」在契约里对多家属情形写清楚。

### G5 长简历同裁剪 —— 关闭

- 预览/打印/导出同源：`fill_document_side` 与 `fill_document_with_setup` 都走同一个 `fill_bytes`，行高来自模板 `w:trHeight`（A4 身份设置不改写），因此不存在「预览截断、导出全量」两套规则。
- 我复核：`case24`（26 条简历）A4 正面 PDF = 1 页，与导出 2 页一致；`p0-print/summary.json` 中 66 个打印 PDF 全部「正 1 + 背 1」。

### G6 元数据清理 —— 部分关闭

- 已清理（实测）：`dc:creator`/`cp:lastModifiedBy` = `lrmx-editor-rust`，`created/modified` 固定，`lastPrinted` 删除，`revision=1`，`Company` 改写；`COMPAQ`/`JadeBird`/`后来` 均不存在（单测 + 我读 XML 双证）。
- **未清理**：`docProps/custom.xml` 仍含
  `KSOProductBuildVer = 2052-11.1.0.14309`、`ICV = 433466DC63AC4C71959138499164ECA0_13`（WPS 遗留）；
  `docProps/app.xml` 仍含 `Template=Normal.dotm`、`Pages=2`、`Words=179`、`Characters=179`、`Lines=3`、`Paragraphs=1`（模板陈旧统计，8 人样本会与实际页数矛盾）。
- 影响：不涉 PII，但属于「第三方残留元数据 + 与实际不符的文档属性」；`PA-19` 抽查时可被用户直接看到。

### G7 同名不覆盖 —— 关闭（命名规则漂移）

- `unique_path`：`甲.docx → 甲-2.docx → 甲-3.docx`，单测锁定；导出按范围逐份写文件。
- 漂移：`PRINT-CONTRACT U-01` 暂定 `{源文件名}-任免审批表.docx`，实现用 `姓名.docx`；报告称「保守实现、未取证」，但契约已给出暂定值，二者需对齐。
- 另：`std::fs::write` 非原子写（无临时文件 + rename），磁盘满/中断会留半成品，与 `PA-13`「无半成品文件」有出入。

### G8 快照接口 —— 部分关闭（**最需要改的一处**）

- 已有：`lrmx_print::FormSnapshot { name, ganbu }`；后台线程收到 `Vec<FormSnapshot>` 克隆；`Session` 内按内容哈希缓存 PDF。
- 问题 1（冻结语义）：`PrintDialog::sync()` 只在 `active` 变化或 `layout_dirty`（设置改动）时重渲染预览；**编辑器正文改动不会让预览失效**，而「打印/导出」每次都用 `print_forms()` 重新克隆当前状态。用户开着预览窗改字段 → 预览是旧版、产物是新版，且界面无「数据版本已变」提示。违反 `D-20 Q52`。
- 问题 2（性能）：`print_window()` 每帧调用 `print_forms()`，对**全部已打开文档**做 `ganbu.clone()`（含 base64 照片字符串）。50 份场景每帧深拷贝，属明显浪费；并放大 `PA-18`（50 份）风险。
- 建议：改为「显式快照 + 内容哈希」——对话框打开时冻结一份快照，正文变更时比对哈希并提示「数据已变更，点击重建快照」，或直接自动重建并递增版本号显示在标题栏；`print_forms` 只在快照重建时调用。

---

## 4. 与契约 v0.11 / PRINT-CONTRACT v1.0 的逐条对照

`PA` 状态：✅ 通过（有代码+测试/实测）｜◐ 部分｜✗ 未实现｜— 不在本分支范围（需契约方确认）

| 条目 | 状态 | 证据 / 缺口 |
|---|---|---|
| PA-01 预览按纸张比例、页码 n/N、正背可切 | ✅ | PNG 按原比例缩放（`app.rs:891-905`）；`第 x / y 页 · 正面/反面` |
| PA-02 打印机下拉 + 默认选中 | ◐ | `lpstat -a` / `-d`；无 CUPS 时只留虚拟 PDF 并注明（本沙箱无 CUPS，真实路径未端到端验证） |
| PA-03 三档切换后页边距读数 | ✅ | `front_margin()` 无覆盖时回落 `PaperKind::spec()`；三档数值与 `EV-03` 一致 |
| PA-04 份数 1/2/99，非法拒绝 | ✅ | `DragValue::clamp_range(1..=99)` + `validate()`；非文本输入，天然拒绝 `abc` |
| PA-05 单面队列选双面 → 提示或禁用 | ✗ | 仅把 `sides` 传给 `lp`，**未探测打印机能力**，无提示/禁用 |
| PA-06 6 项范围 + 非法输入禁用打印 | ◐ | 6 项语义与 `select_pages` 正确；非法范围只在点击后报错，**按钮不置灰**；且 `build_job` 先全量渲染再校验范围（先花 40s 再报错） |
| PA-07 改边距即时重排 / 恢复默认 / 保存设置持久化 | ✅ | `print-settings.json` 写用户配置目录（`LRMX_CONFIG_DIR` / `%APPDATA%` / XDG），不碰安装目录 |
| PA-08 翻页边界禁用 | ✅ | `add_enabled(page > 1)` / `page < total_pages()` |
| PA-09 底部三按钮可见可点，导出真实产出 | ✅ | 实测导出 docx 2 页 A4 |
| PA-10 打印 PDF 与 docx→PDF 页数、逐页文本相等 | ◐ | 页数：集成测试 + 我实测 2=1+1；**逐页文本我手工复核 case23 正/背完全相等**；页边距 ≤0.5mm 未做数值断言 |
| PA-11 提交后队列出现对应份数文件 | ✅ | `p0-print/spool/` 11 份作业 × 正背面 PDF + `job.json`；`summary.json` 记录 22 页 |
| PA-12 无打印机 → 打印禁用 + 提示 | ◐ | `can_print` 要求有打印机；但「虚拟 PDF 打印机」始终存在，实际用户不会看到「无可用打印机」态（需契约澄清虚拟队列是否算可用打印机） |
| PA-13 模板/字体/照片故障 → 指明环节、无半成品 | ◐ | 错误信息完整；导出为非原子写，可能留半成品 |
| PA-14 对话框取消 → 已取消、无文件/任务 | ✅ | 导出取消有明确提示；打印本身无确认流程（见 PA-17） |
| PA-15 3 份中 1 份失败 → 2 成功 / 1 失败 | ✗ | `Session::build_job` 用 `?` 逐份渲染，**任一份渲染失败即整单中止**；只有 `lp` 提交失败才逐条记录 |
| PA-16 全部=2N 页、当前页=1、当前表=2 | ✅ | `select_pages` 单测 + `spool` 22 页实证 |
| PA-17 打印全部前确认 | ✗ | 全仓库无「确认」交互（`grep 确认` 无打印相关命中） |
| PA-18 50 份同时打开不崩、全部类命令覆盖 50 份 | ✗ | 无 50 份测试；每帧深拷贝全部文档（G8 问题 2） |
| PA-19 导出合法 OOXML、页数 2、字段抽查 | ◐ | OOXML 可解包（REA 13 部分）、页数 2 ✅；**8 人家属页数未验**；字段抽查未写成断言 |
| PA-20 12 个 Ctrl + F1 + 4 个方向键 | ✗ | 快捷键整体未实现 |
| PA-21 三档 PDF 尺寸/边距等于 §3 且互不相同 | ◐ | A4 595.304×841.89、B5 498.898×708.661、档案审核 595.304×841.89（均实测）；**档案审核纸型仍按 A4 推定**；三档 PDF 哈希互不相同 ✅ |
| PA-22 CI 只用虚拟队列、不误提交物理队列 | ✅ | `submit_with(None)` 分支测试；测试不调用真实 `lp` |
| PA-23 0 份禁用 / 空白可打 2 页 / 超长简历不增页 | ◐ | 空白 2 页 ✅、超长简历不增页 ✅；「0 份已打开」在应用里不可能（始终有 1 份空白），该边界无意义，建议契约改写 |
| PA-24 翻页边界（首/末/单份） | ✅ | 同 PA-08 逻辑 + 单测 |
| PA-25 清除浏览记录（确认框/哈希不变） | ✗ | 浏览记录未实现 |
| PA-26 批量修改 3 份 | ✗ | 批量修改未实现 |
| PA-27 脏关闭三分支、退出逐文档处理 | ✗ | 仍无 `CloseRequested` 拦截（上轮 R-11 原样） |
| PA-28 UI 改版后 round-trip / 基线差异不变 | ◐ | `cargo test --workspace` 208 项全绿包含 P1/P2/P3 回归；打印版式无「改版前」基线可比 |
| PA-29 浏览记录内容/筛选/持久化/不含正文 | ✗ | 未实现 |

**统计**：✅ 13 条；◐ 8 条；✗ 8 条。其中 ✗ 里 4 条（PA-20/25/26/29）+ PA-27 属「浏览记录/快捷键/批量修改/脏关闭」——报告 §4 第 8 条自述「不在本任务范围」，但 `PRINT-CONTRACT §0 范围` 明确包含这些项。**这是本轮最大的契约/范围漂移**，必须由契约方裁决为「后续 P0 子任务」还是「本分支必修」。

---

## 5. 契约漂移清单（需裁决或修）

| # | 契约条目 | 契约要求 | `0485f1e` 实现 | 影响 |
|---|---|---|---|---|
| D1 | `PRINT-CONTRACT §0` 范围 | 覆盖浏览记录、快捷键、批量修改、脏关闭/退出 | 全部未实现，报告标注「不在本任务范围」 | 若按契约全量验收 → 不可合并 |
| D2 | `§3 补充2` / `D-19 Q47` | B5/档案审核必须独立取版式，**禁止 A4 等比缩放冒充** | 纸张/边距/字号为真值，但正文栅格仍由 A4 等比缩放 | 需一句话裁决「显式勾选 + 标注非官方」是否合规 |
| D3 | `U-01` | 暂按 `{源文件名}-任免审批表.docx` | `姓名.docx`（非法字符替换）+ `-2` 去重 | 命名规则不一致，需对齐或更新契约 |
| D4 | `PA-19` | 导出页数 2 | 8 人家属未验证，可能 3 页 | 交付物页数承诺与契约不一致 |
| D5 | `PA-15` | 单份失败不整体失败 | 渲染阶段 `?` 整体中止 | 50 份批量打印的健壮性缺口 |
| D6 | `PA-17` | 打印全部前确认 | 无确认 | 误触发大批量打印的风险 |
| D7 | `PA-05` | 单面队列选双面需提示/禁用 | 仅透传 `sides` | 可能静默按单面出纸（契约明令禁止） |
| D8 | `D-20 Q52` | 快照冻结 + 版本标识 | 预览不随正文变更失效，无版本标识 | 预览与产物可能不一致 |
| D9 | `U-02/U-03` | 右/下边距未取证，不得编造对称值 | 沿用 `spbmb.docx` 实测值（右 20.0、下 12.0/10.0）并写进三档 | 与「不编造」精神一致（有来源），但 B5/档案审核沿用了 A4 的右下值 → 属近似，需在报告/UI 标注（当前 `UNOFFICIAL_NOTE` 未提右下边距来源） |
| D10 | `§9 数据安全` | 虚拟队列 PDF 属临时产物，不入库 | `p0-print/` 下 146 个文件（PDF/PNG/spool，约 5 MB）**已提交进 git** | 仓库卫生 + 与契约表述冲突 |

---

## 6. 剩余风险（按严重度）

| ID | 级别 | 风险 | 证据 |
|---|---|---|---|
| R-01 | S1 | 契约覆盖的 5 组能力（快捷键/浏览记录/批量修改/脏关闭/50 份）未实现，若按 `PA` 全量验收即不通过 | §4 统计；`print.rs`、`app.rs` 无对应代码 |
| R-02 | S1 | 单份渲染失败导致整批打印/预览中止，不满足「2 成功 / 1 失败」 | `session.rs:161-171`（`render_side(...)?`） |
| R-03 | S1 | 打印全部无确认，误点即向队列提交 2N 页 | `app.rs:940-946`；全仓库无确认交互 |
| R-04 | S2 | 预览不随正文变更失效 → 用户可能打印/导出未预览过的版本 | `print.rs sync()` 仅在 `layout_dirty/active` 变化时重渲染 |
| R-05 | S2 | **PII 落盘**：`Session::new(std::env::temp_dir().join("lrmx-print"))` 固定目录，渲染出的 docx/PDF 与 LibreOffice profile **不清理**，跨进程/跨用户残留 | `print.rs:165`；`render.rs` 无 `remove_file` |
| R-06 | S2 | 每帧 `ganbu.clone()` 全量文档（含 base64 照片），50 份场景性能与内存放大 | `app.rs:548-557` 在 `print_window()` 每帧调用 |
| R-07 | S2 | 元数据清理不彻底：WPS 自定义属性 + `Pages/Words/Template` 陈旧值 | REA 解包 `custom.xml` / `app.xml` |
| R-08 | S2 | 非法打印范围不置灰按钮，且先渲染后校验（数十秒后才报错） | `can_print` 未含范围校验；`session.print` 顺序 |
| R-09 | S2 | 双面能力未探测，单面打印机可能静默单面输出 | `printer.rs` 仅拼 `sides` |
| R-10 | S2 | 导出非原子写，异常中断留半成品文件 | `session.rs:217 std::fs::write` |
| R-11 | S3 | B5 表格缩放为逐格取整，`gridCol` 合计可能偏离 `tblW`，出现细线错位 | `page_setup.rs:209-221` |
| R-12 | S3 | `p0-print/` 5 MB 产物入库；`.gitignore` 只忽略 `*.bundle` | `git diff --stat` 146 文件；`.gitignore:13` |
| R-13 | S3 | 两个提交信息为 `feat: update workspace`，工作被切成 3 个无语义提交 | `git log` |
| R-14 | S3 | 导出的 docx 丢掉了模板 ZIP 的目录条目（17 → 13 节点） | REA 对比：模板 17、导出 13；Word 可正常打开，属兼容性小风险 |
| R-15 | S3 | `app.rs:393-395` 注释仍写「导出入口仅库内、界面不提供按钮」，与实现相反 | 代码注释陈旧 |
| R-16 | S3 | 档案审核纸型按 A4 推定、B5 ISO/JIS 未定，三档「互不相同」在纸型维度不成立 | `paper.rs:112-122`；`summary.json` 自述待核实 |

---

## 7. 合并前检查项

**必修（建议在本分支内完成）**
- [ ] G8：打印对话框改为「显式快照 + 内容哈希」，正文变更时提示/自动重建并显示版本
- [ ] G8：`print_forms()` 移出每帧路径，只在快照重建时克隆
- [ ] G6：清理 `docProps/custom.xml`（`KSOProductBuildVer`/`ICV`），并重算或删除 `app.xml` 的 `Pages/Words/Characters/Lines/Paragraphs/Template`
- [ ] R-05：`Session` 工作目录改为进程私有临时目录 + 关闭时清理（或明确 spool 保留策略并提示用户）
- [ ] R-02：单份渲染失败降级为「逐份失败」，与 `SubmitReport.failures` 合并输出
- [ ] R-03：`PrintRange::All` 前弹确认（写清「N 份 / 2N 页」）
- [ ] R-08：范围非法时置灰打印按钮并显示原因；范围校验放在渲染之前
- [ ] G4/D4：补「8 人家属导出页数」断言并同步契约 `PA-19`

**需裁决（写入契约后再定实现）**
- [ ] D2：B5/档案审核「参数近似」是否合规；若不合规 → 拿到官方 `.doc` 前彻底禁用打印/导出
- [ ] D1：PA-20/25/26/27/29 是否本 P0 范围（当前 4 组未实现）
- [ ] D3：导出命名规则（`姓名.docx` vs `{源文件名}-任免审批表.docx`）
- [ ] D7：单面打印机选双面对齐策略（提示 / 禁用 / 允许）
- [ ] D9：B5/档案审核的右/下边距来源是否接受沿用 A4 实测值

**验收复跑（我已在本沙箱执行部分）**
- [x] `cargo test --workspace` → **208 passed / 0 failed**（含 5 项真实渲染 48.24s）
- [x] `pdfinfo`：A4 595.304×841.89、B5 498.898×708.661、档案审核 595.304×841.89
- [x] 导出 docx → PDF = 2 页；正/背打印 PDF 各 1 页；case23 逐页文本 `pdftotext` **完全相等**
- [x] 导出 docx `pgSz/pgMar` 与模板逐值一致；元数据无 `COMPAQ/JadeBird`
- [ ] `cargo clippy --workspace --all-targets -- -D warnings`（报告称 0 warning，本轮未复跑）
- [ ] `acceptance/p2p3/run_all.sh` 在该分支头重跑并更新 `summary.json`（仓库内仍是 `gate:fail`@`64ab1fd` 的过期产物）

---

## 8. 未验证 / 无法验证

1. **真实实体打印机**：本沙箱无 `lp/lpstat`，只验证到参数拼装、错误分支与虚拟队列端到端。
2. **Windows/macOS 打印后端**：未实现（报告承认），与「全平台」目标仍有差距。
3. **官方三套 `.doc`**（`A4.doc`/`B5.doc`/`A4_DangAn.doc`）与官方视频：仓库与沙箱均无，B5/档案审核版式只能参数近似，`PA-21` 无法证明「与官方一致」。
4. **GUI 实机截图**：`p0-print/preview/gui-print-preview-a4.png` 为交付证据，本轮未启动 Xvfb 复拍；报告自述截图时用了本地 shim（缺 `libxkbcommon-x11`）。
5. **50 份并发**：无样本、无测试，`PA-18` 未验证。
6. 契约 `U-02/U-03/U-09` 仍开放，直接影响 `PA-21` 的最终判定。

---

## 9. 证据索引

- 实现：`crates/lrmx-print/src/{paper,job,range,settings,render,printer,session}.rs`、`crates/lrmx-docx/src/{page_setup,metadata,fill}.rs`、`crates/lrmx-editor/src/{print,app,state}.rs`
- 测试：`crates/lrmx-print/tests/{page_setup.rs,render_pdf.rs}`、`crates/lrmx-print/tests/snapshots/page_setup__page_setup_layout_snapshot.snap`
- 证据产物：`p0-print/{docx,pdf/a4|b5|dangan,preview,spool,summary.json,errors.json}`
- 契约：`p0-golden/PRINT-CONTRACT.md`、`p0-golden/CONTRACT.md`（`ec75f5d`）
- REA 证据文件：`/tmp/rea-evidence/p0-docx.json`、`p0-docx-extract.json`（会话内生成，未入库）
