# P0-PRINT-WORD 最终合并前独立审查（REA 驱动，第三轮 / v0.12 口径）

- 任务：打印预览 / 打印 / 导出文档 —— **最终合并前 Gate**
- 被测提交：`b40477b`（`fix(print): 修复 REA v0.12 阻塞项（禁缩放/元数据/快照/临时目录/批量隔离/PA-05/06/17/19/34）`）
- 分支 / 基线：`trae/agent-02e37333d0bd20e1` ⊃ `dd73c66`（中间含 `0485f1e` + 4 个 `feat: update workspace`）
- 契约基线：`9de0534`（`CONTRACT.md` v0.12 + `PRINT-CONTRACT.md` v1.1，`PA-01~PA-34`），本轮逐条对照
- 方式：**只读**。未改代码、未 commit、未 push；评审在 `/tmp/rev` 独立浅克隆进行（主工作区仓库保持 `dd73c66`、无改动）
- 数据：仅 `p0-golden/samples/desensitized` 虚构样本与仓库内既有产物，无真实干部数据

---

## 0. 先验：证据链与复现

| 项 | 校验方式 | 实测 |
|---|---|---|
| `p0-print-word.bundle` | `sha256sum` | `dc1d08bec3d4c9002bb957acb40c64cc0170bdbb3061d85f8a97f6847158e19a` **一致** |
| bundle 取法 | `git fetch <bundle> refs/heads/trae/agent-02e37333d0bd20e1:refs/heads/p0review2` | 成功，HEAD=`b40477b`（浅克隆导出，仍不能直接 `clone`） |
| 契约 v0.12 | `git show 9de0534:p0-golden/PRINT-CONTRACT.md` | 取到 `PA-01~PA-34` 全文，逐条对照 |
| 契约文件是否被夹带修改 | `git diff --stat dd73c66..b40477b -- p0-golden/CONTRACT.md p0-golden/PRINT-CONTRACT.md` | **无改动**（实现方未改契约，符合纪律） |
| 构建 | `cargo fmt --all --check` | 通过（无输出） |
| 静态检查 | `cargo clippy --workspace --all-targets -- -D warnings` | 通过（`Finished`，0 warning） |
| 测试 | `cargo test --workspace` | **218 passed / 0 failed**（与报告一致） |
| 真实渲染 | `lrmx-print/tests/render_pdf.rs` 5 项 | 通过，耗时 15.69s（LibreOffice + poppler 真链路） |

改动面：`git diff --stat dd73c66..b40477b` = **107 文件 / +7041 / −154**，其中 `crates/` 31 文件 / +6221；其余为 `p0-print/` 证据产物（62 个受版本控制文件，含 25 PDF + 3 PNG）与文档。

---

## 1. 结论：**GO（有条件）**

上次 `0485f1e` 的 `FAIL_V0_12_NO_GO` 阻塞项**全部实质关闭**，无新增阻断。剩余问题均为**契约裁决项**或**低风险收尾**，不构成 NO-GO。

| 上轮阻塞项 | 本轮判定 | 复核证据 |
|---|---|---|
| B5/档案审核用 A4 内容缩放（`table_scale 0.8125` / `row_scale 0.8306` / 照片缩放） | **已关闭** | 全仓库 `grep table_scale\|row_scale\|photo_scale\|font_scale` **零命中**；`PaperSetup` 只写 `w:pgSz`/`w:pgMar`；`page_setup` 快照锁定 B5/档案审核的 `gridCol/trHeight/sz/extent` 与 A4 **逐值相同** |
| B5/档案审核仍可打印/导出（默认禁用 + 勾选放行） | **已关闭** | 删除 `allow_unofficial_paper`（旧配置字段被忽略，有单测）；`check_template()` 在 `preview`/`print`/`export_documents` 三入口硬拒；UI 三按钮置灰 + D-35 横幅 |
| `custom.xml` 残留 WPS `KSOProductBuildVer`/`ICV` | **已关闭** | 解包实测 `custom.xml` 为**空 `<Properties/>`**；全包扫描 `KSOProductBuildVer/ICV/COMPAQ/JadeBird/Normal.dotm/lastPrinted/后来` **零命中** |
| 固定 `/tmp/lrmx-print` 不清理（PII 落盘） | **已关闭（产品侧）** | `temp_dir/lrmx-print-session-<pid>-<millis>-<seq>` 唯一目录，`Drop` 整目录 `remove_dir_all`；验收脚本改 `mktemp -d` + `atexit/trap` 清理 |
| 快照冻结语义（编辑后预览与产物不同版） | **已关闭** | 打开窗口即冻结 `Vec<FormSnapshot>` + `SnapshotId{version,hash}`；界面显示「快照 v1 · hash」与「内容已变更…关闭重开会生成 vN+1」；预览/打印/导出全部取冻结快照 |
| 命名 `姓名.docx` 与 `U-01` 不一致 | **已关闭** | `{源文件名}-任免审批表.docx`，预览导出/批量导出/主工具栏 Word 导出**同源同规则**，同名 `-2/-3` |
| `build_job` 用 `?` 整单中止（PA-15） | **已关闭** | 渲染与提交两层都逐份 `Result` 收集；`batch_render_reports_two_success_one_failure` 实证 2 成功 / 1 失败不中止 |
| 非法范围不置灰、先渲染后报错 | **已关闭** | `range_error()` 前置校验 + `sync()` 门禁 + `can_print/can_export` 置灰；`1,,2` / `,1` / `1,` 全部拒绝 |
| 打印全部无确认（PA-17） | **已关闭** | 「确认打印」框写明「范围 × 文档数 × 页数 × 份数」；取消不建任务 |
| 无双面能力探测（PA-05） | **已关闭（功能）** | `lpoptions -p <q> -l` 解析 `Duplex/sides`；不支持时 `can_print=false` + 明确报错，不静默降级 |
| 8 人家属导出 3 页（PA-19 要 2 页） | **已关闭** | 我独立 `pdfinfo` 复核 `p0-print/pdf/family8-export.pdf` = **2 页 A4**（595.304×841.89 pts） |

**GO 的前置条件（2 条，缺一不可）**

1. 契约方对 `PA-21`（B5/档案审核 PDF）签署「blocked by design」，并确认 `PA-19` 的 40 twips 行高取舍（见 §5）。
2. 合并说明里明确「虚拟 PDF 打印机的 spool 随预览窗口关闭而清理」（见 R-03），或按建议把 spool 落到稳定目录。

---

## 2. REA 调用日志（本轮实测，脱敏；含失败）

| # | 工具/命令 | 输入摘要 | 输出摘要 | 结果 |
|---|---|---|---|---|
| 1 | `ToolSearch` / `Skill` | REA MCP 工具检索 | 本会话仍未加载 REA MCP（`ToolSearch` 只返回 computer-use 系列）；Skill 列表仍只有 3 个内置项 | **失败**（注册未加载，同前两轮结论） |
| 2 | `npx -y rea-agents@7.2.0 doctor` | — | `cli 7.2.0`；`registration:trae` **stale**（`~/.config/Trae/User/mcp.json` launcher 指向另一安装）；ghidra/ida/jadx 均 `not_configured` | 成功（诊断） |
| 3 | `rea inspect-artifact family8-任免审批表.docx --detail summary --evidence_output …` | 8 人家属导出 docx | `format: zip`、`sha256 36955f6b83133cd5f98e86f0895ac8b8462a2d097f4a703dc44bf8b9e8568f46`、`ev_7acd53f0…`、`coverage complete-within-substeps` | 成功 |
| 4 | `rea inspect-byte-entropy family8-export.pdf` | 8 人家属导出 PDF | 全文件熵/块熵；`runs[0]: 0,40960,high`（PDF 压缩流，符合预期） | 成功（REA 不解析 PDF 语义，仅取字节特征） |
| 5 | `rea extract-artifact family8-任免审批表.docx --output-root /tmp/rea-final/f8 --evidence_output …` | 同 #3 | `status: complete`、`integrity_contradictions: []`，解出 12 条目并落地 | 成功 |
| 6 | `rea compare-artifacts '{"left":{"artifact_path":…},"right":{…}}'` | 模板 vs 导出 docx | `PARSE_ERROR`：需 `{kind:"path",path}` 形状（我用了错误字段） | **失败（用法）** |
| 7 | `rea compare-artifacts --help` | — | 确认入参为 `{left:{kind:"path",path},right:{…}}` 或 evidence-file | 成功（纠正） |
| 8 | `rea compare-artifacts '{left,right: kind=path}' --format json` | 模板 vs 导出 | `status: changed`；`summary {unchanged 0, added 1, removed 5, changed 12}`；`ev_8cb000e9…` | 成功 |
| 9 | 本地（REA 解包后）条目差集 | 同 #8 | `only in template` = **5 个目录条目**（`_rels/`、`docProps/`、`word/`、`word/_rels/`、`word/theme/`）；`only in export` = `word/media/image1.jpg`（照片） | 观察到 → `removed 5` 是目录条目，**无内容 part 丢失** |
| 10 | 本地全包残留扫描（REA 解包目录） | `grep -ril "KSOProductBuildVer\|ICV=\|COMPAQ\|JadeBird\|Normal.dotm\|lastPrinted"` | **零命中** | 观察到 → `PA-30` 正向证据 |

> REA MCP 恢复方案不变：`rea setup` 刷新注册 → 重启客户端；或写绝对路径 stdio 注册。本会话继续走 `npx rea-agents@7.2.0` 等价 CLI，全部调用如实记录（含 2 次失败）。

---

## 3. `PA-01~PA-34` 验收矩阵（v0.12 重排）

状态：✅ 通过（有代码 + 测试/我独立复现）｜◐ 部分（有实现，判据未全满足）｜⊘ 契约性阻断（需签署）｜— 属 `P1-LIFECYCLE`（按 §0.2 不判本分支缺陷）

| 编号 | 判据要点 | 状态 | 证据 / 缺口 |
|---|---|---|---|
| `PA-01` | 预览按纸张比例、`n/N`、正背可切且版式不同 | ✅ | 预览 827×1170 px@100dpi → 比例 0.70684 vs A4 0.70707（误差 **0.03%** ≤0.5%）；`第 x / y 页 · 正面/反面`；正/背为两份独立 docx |
| `PA-02` | 打印机下拉列出队列并**默认选中默认打印机** | ◐ | `lpstat -a` 列表 + `is_default` 已解析，但 `PrintDialog::new` 取 `printers.first()`，**未按 `is_default` 选中**；`is_default` 全仓库无消费点 |
| `PA-03` | 三档切换后页边距读数 = §3（±0.1mm） | ✅ | `front_margin()/back_margin()` 无覆盖时回落 `paper.spec()`，切档即变；A4 11.1/22.0、28.6/21.0；B5 10.5/19.5、24.2/17.5；档案 26.2/17.0、35.0/25.5 |
| `PA-04` | 份数 1/2/99 接受，0/空/负/abc 拒绝 | ✅ | `DragValue::clamp_range(1..=99)`（非文本输入）+ `validate()` 二次校验 |
| `PA-05` | 双面能力探测；不支持 → **选项置灰** + 原因；不得静默改单面 | ◐ | 探测/门禁/原因齐备（`duplex_note` + `can_print=false` + `print_blocker` 报错）；但**双面下拉本身未置灰**，只是打印按钮禁用 |
| `PA-06` | 非法范围先拦截/置灰，token 级定位，不触发渲染 | ✅ | `range_error()` → `sync()` 不发预览、`can_print/can_export` 置灰；`rejects_invalid_ranges` 覆盖 `0/5-3/1,99/a/1-/-2/1,,2/,1/1,/1，,2` |
| `PA-07` | 改边距即时重排 / 恢复默认 / 保存后重启生效 / 安装目录未被改写 | ✅ | `invalidate()`→`layout_dirty`→重渲染；`reset_margins()`；`print-settings.json` 写 `LRMX_CONFIG_DIR`/`%APPDATA%`/XDG，不碰安装目录 |
| `PA-08` | 翻页边界禁用 | ✅ | `add_enabled(page > 1)` / `page < total_pages()` |
| `PA-09` | 底部三按钮可见可点，导出真实产出 | ✅ | `add_enabled(can_export())`；实测导出 docx（12 份，`{源文件名}-任免审批表.docx`） |
| `PA-10` | 打印 PDF 与 docx→PDF 页数、**逐页文本相等** | ✅ | 我独立复核 `case23`：导出 PDF p1 文本 md5 `1ca21fc3…` == front.pdf；p2 `fa615fa1…` == back.pdf（**完全相同**）；页数 2 = 1+1 |
| `PA-11` | 提交后队列出现对应份数文件，页数 = 范围页数 | ✅ | `p0-print/spool/`：11 任务单 + 22 PDF，`local_pages [1,2]`、`page_ranges "1-2"`、`pages=22` |
| `PA-12` | 无打印机：打印禁用 + 「无可用打印机」+ 不产文件不崩溃 | ◐ | `Session::print` 对 CUPS 无 `lp` 报 `NoPrinter`（`errors.json` 有证据）；但 UI 侧虚拟打印机**恒存在**，「无可用打印机」态不可达 → 需契约澄清「虚拟队列是否算可用打印机」 |
| `PA-13` | 模板/字体/照片故障 → 指明环节、**无半成品** | ◐ | 错误信息完整（`缺少 LibreOffice` / `LibreOffice 未生成 PDF` / 退出码 + stderr 尾部）；但导出仍是 `fs::write` **非原子写**，磁盘满/中断可留半截文件 |
| `PA-14` | 对话框取消 → 已取消、无文件无任务 | ✅ | 确认框取消、导出目录对话框取消均有明确「已取消」文案 |
| `PA-15` | N 份中 1 份失败 → N−1 成功 + 逐条失败，不中止 | ◐ | 双层隔离已实现并实证（`submitted_forms=2` / `failures.len()=1`）；判据要求「3 份与 10 份各注入」，**10 份未做** |
| `PA-16` | 全部=2N、当前页=1、当前表=2 | ✅ | `select_pages` 单测 + spool 22 页实证 |
| `PA-17` | 打印全部前确认，写明作用域；取消无任务/无残留 | ✅ | 「将打印「全部」：11 份任免表，约 22 页 × 1 份」；取消走 `cancel_confirm()`，不发起渲染 → 不建临时目录 |
| `PA-18` | 50 份容量 | — | 契约明确归 `P1-LIFECYCLE`；但见 R-06（每帧深拷贝） |
| `PA-19` | 合法 OOXML、**页数 2**、抽查字段一致 | ✅ | 8 人家属 `pdfinfo` = 2 页 A4；`unzip`/REA 解包 12 part 合法；LibreOffice 可打开并渲染 |
| `PA-20` | 快捷键 | — | `P1-LIFECYCLE`（界面已写「由 P1-LIFECYCLE 交付」） |
| `PA-21` | 三档各导出 PDF，尺寸互不相同 | ⊘ | **blocked by design**：无官方 B5/档案 docx，按 D-35 禁用；`errors.json` 两条硬拒证据。需契约方签署 |
| `PA-22` | CI 只用虚拟队列，不向物理队列提交 | ✅ | 测试全部 `PrinterInfo::virtual_pdf()`；本沙箱无 `lp`，`discover_with(None)` 只有虚拟 |
| `PA-23` | 0 份时三命令禁用；空白新建 2 页；长简历不增页；无打印机不静默降级 | ◐ | 0 份时**对话框仍打开**、三按钮禁用（不是命令级禁用）；长简历（case24 26 条）1+1 页；空白新建未单独断言 |
| `PA-24` | 翻页边界四按钮状态 | ✅ | 同 `PA-08`，含单份/多份 |
| `PA-25` `PA-26` `PA-27` `PA-29` | 浏览记录/批量修改/脏关闭 | — | `P1-LIFECYCLE`；`state.rs`/`app.rs` 文案已统一 |
| `PA-28` | 11 样本 round-trip + docx 基线不变 + 打印版式不变 | ✅ | `eleven_cases_match_baseline_cell_by_cell` 通过；≤7 家属样本 `trHeight` 仍为模板 `697`，与 P2 基线一致 |
| `PA-30` | 导出包元数据清理，`content_types`/rels 无悬空，三端可开 | ✅ | `custom.xml` 空；`app.xml` 仅 `Application`/`Company`=lrmx-editor-rust；`core.xml` 无 `lastPrinted`、时间固定；全包残留扫描零命中；`custom.xml` 仍被 rels/CT 正确声明 → **无悬空**；LibreOffice 打开通过（Word/WPS 本机不可用） |
| `PA-31` | 临时目录唯一并清理；异常遗留**下次启动可清扫** | ◐ | 唯一目录（PID+millis+seq）、`Drop` 清理、脚本 `mktemp`+`atexit` 均已做；**无启动时对 `lrmx-print-session-*` 的遗留清扫**（全仓库无 `read_dir` 清扫逻辑） |
| `PA-32` | 预览/打印/导出三处 version+hash 一致；编辑后 vN+1 | ✅ | `SnapshotId` 贯穿 `Preview`/`SubmitReport`/`ExportReport`/spool 任务单；`export_and_preview_share_the_same_snapshot_and_layout` 断言相等且 `version=5`；陈旧提示有独立分支 |
| `PA-33` | B5/档案审核不得 A4 缩放；未完成时置灰并说明 | ✅ | 见 §4.1；快照文件 `page_setup__page_setup_layout_snapshot.snap` 锁定「只变 `sectPr`」 |
| `PA-34` | 默认命名同源同一规则、不静默覆盖 | ✅ | `job::export_stem` 与 `Document::export_stem` 同规则；三入口一致；`unique_path` 追加 `-2/-3` |

**计数**：✅ 20 ｜ ◐ 7 ｜ ⊘ 1 ｜ — 6（P1）。

---

## 4. 重点项逐条取证

### 4.1 B5/档案审核：彻底禁用，且无任何缩放（D-35 关闭）

- 代码级：`PaperSetup` 只剩 `page_width/height_twips`、`front/back` 四个边距、`font_half_points`；`apply_combined/apply_side` **只写 `w:pgSz` 与 `w:pgMar`**，`header/footer/gutter` 原样保留。
- 行为级：`PaperKind::has_official_template()` 仅 A4 为真；`check_template()` 在 `preview`/`print`/`export_documents` **三个入口**都硬拒；旧配置键 `allow_unofficial_paper` 被反序列化忽略（`legacy_allow_unofficial_field_is_ignored`）。
- 版式级：`tests/snapshots/page_setup__page_setup_layout_snapshot.snap` 显示 B5 仅 `pgSz=9978×14173`、`pgMar=595/1106/…`、`1372/992/…`，而 `gridCol / trHeight / sz / wp:extent` 与 A4 **逐值相同** → 证明「没有用缩放凑版式」。
- 证据级：`p0-print/pdf/b5/*` 在本轮被**删除**（diff 中 `Bin N -> 0`），`errors.json` 记录 B5/档案审核两条硬拒文案。
- 残留瑕疵（不阻断）：`PageSetup.font_half_points` **从未写入文档**（`set_section_properties` 不碰 `w:sz`），`font_ratio()` 是缩放实现遗留的**死代码**。当前因禁用而无害，但一旦有人把 `has_official_template` 改成 true，就会静默产出「A4 14pt 内容铺在 B5 纸上」——正是 D-35 禁止的形态。建议合并前删掉 `font_ratio`、并把该字段标注为「仅展示」。

### 4.2 `PA-30` 元数据（custom / app / core）

我用 REA 解包后本地读取（observed）：

```
custom.xml : <Properties …/>                        ← 空，无 KSOProductBuildVer / ICV
app.xml    : <Application>lrmx-editor-rust</Application><Company>lrmx-editor-rust</Company>
             ← 无 Template/Pages/Words/Characters/Application 之外的统计
core.xml   : created/modified = 2026-12-19T00:00:00Z（固定，可复现）
             creator/lastModifiedBy = lrmx-editor-rust，无 lastPrinted
[Content_Types].xml 仍声明 /docProps/custom.xml，rel/.rels 仍指向它 → 不悬空
```
全包 `grep` 残留零命中；`fill_file`（主工具栏 Word 导出）与 `fill_document_with_setup`（导出文档）都经过同一个 `metadata::rewrite`，两条导出路径**行为一致**。

### 4.3 `PA-31` 临时目录与验收脚本

- 产品：`Session::new()` → `temp_dir/lrmx-print-session-<pid>-<millis>-<seq>`；docx/PDF/`lo-profile-<pid>-<seq>`/spool 全在其中；`impl Drop for Session` 整目录删除；`session_temp_dir_is_unique_and_removed` 断言两个 session 目录不同且 drop 后消失。
- 脚本：`acceptance/p2p3/run_pdf.py` 由固定 `/tmp/lrmx-p2p3-lo-profile` 改为 `mkdtemp(prefix="lrmx-p2p3-lo-profile-")` + `atexit.register(shutil.rmtree)`；`p2-golden/tools/verify_pdf.sh` 同步改 `mktemp -d` + `trap`。
- **缺口**：`PA-31` 还要求「异常遗留统一前缀且下次启动可清扫」。当前前缀统一（`lrmx-print-session-`），但**没有任何启动清扫**——进程被 `SIGKILL` 后目录与含 PII 的 docx/PDF 会永久留在 `temp_dir`。

### 4.4 `PA-32` Snapshot 版本 / 哈希 / spool

- `SnapshotId { version, hash }`；`hash = FNV-1a64(全部 form 的 name + source_stem + Debug(ganbu))`。
- 对话框打开时 `state.snapshot_epoch += 1` 并把 `forms` 冻结；`note_live_hash()` 每帧比对实时哈希 → `snapshot_stale()` 显示「编辑器内容已变更：本窗口仍使用冻结快照；关闭重开会生成 vN+1」。
- `Preview.snapshot`、`SubmitReport.snapshot_version/hash`、`ExportReport.snapshot`、spool `*-job.json` 四处同源；实测任务单含 `"snapshot_version": 1, "snapshot_hash": "b2b663d1f182e327"`。
- 观察（非缺陷）：哈希是**批次级**的（`snapshot_id(&forms, …)` 覆盖整个表单集合），因此 `summary.json` 里 11 个 case 共享同一哈希；它能检测「集合变了」，但**不能定位到具体第几份**。若后续要按份追溯，需要 per-form 哈希。

### 4.5 `PA-34` 命名

- `{源文件名}-任免审批表.docx`；源文件名为空回退姓名；`safe_stem` 替换 `\ / : * ? " < > |` 并去尾部 `.`。
- 三个入口同源：`PrintDialog::export`（批量/范围）、`job::export_stem`（证据生成）、`app::export_word_dialog`（主工具栏，`Document::export_stem` 复用 `lrmx_print::safe_stem`）。
- 同名不覆盖：`unique_path` → `-2`、`-3`，有单测。界面标注 `[D]`（U-01 未定）。
- 残留：仍是 `fs::write` 非原子，见 R-05。

### 4.6 `PA-15 / 17 / 06 / 05`

| 项 | 实现 | 我复核到的边界 |
|---|---|---|
| `PA-15` | `render_scope` 逐份 `match (front, back)`，失败只 `push` 原因；`run_print` 仅在 **全部失败** 时才整体报错；`submit` 逐表提交 | 3 份用例过了；**10 份未测**；且 `report.pages` 在 CUPS 分支对失败份也累加（页数统计偏大，仅显示用） |
| `PA-17` | `requires_confirm()` 覆盖 `All/AllFront/AllBack`；确认框文案含范围、文档数、页数、份数 | 取消走 `cancel_confirm()`，不 `Session` 不渲染 → 无临时目录；确认后才 `submit_print()` |
| `PA-06` | `range_error()` 用 `parse_page_range`，并且在 `sync()`/`can_*` 前置；渲染前拦截 | 但预校验的 `max_page = forms.len()*2`（契约 `PA-16` 口径），若某表实际 >2 页，`1-3` 会被**误判非法**；渲染后 `select_pages` 用的是真实总数 → 两处口径不一致（见 R-07） |
| `PA-05` | `lpoptions` 解析支持/仅单面/未知；未知不阻断但提示；仅单面则拒绝 | 下拉未置灰（R-04）；`parse_duplex_options` 对 `sides=one-sided two-sided` 这类 PPD 行判为支持（合理） |

### 4.7 8 人家属 2 页：40 twips 取舍是否可接受

- 实测：`p0-print/pdf/family8-export.pdf` = **2 页 A4**，`sha256 e68f6b5c…`；`family8-任免审批表.docx` 8 个家属行 `w:trHeight w:val="657"`（模板 `697 − 40`）。
- 关键事实校正：模板行高是 `w:hRule="exact"`（**固定行高**），不是代码注释里写的「最小行高」。注释与事实不符，必须改，否则后续维护者会误以为「降行高绝不会截断」。
- 实测余量：家属单元格固定行距 320 twips，两行 = 640 ≤ 657（**余量仅 17 twips ≈ 0.03cm**）；三行（960）在改前（697）就已截断，不是本次新增风险。
- 判断：**可接受**，但需同时满足 ①注释改为「固定行高，下调 40 twips，仍容得下两行」；②在契约里把 `PA-19` 的「页数 2」明确为「8 人及以下」；③保留 `FAMILY_OVERFLOW_SHRINK_TWIPS` 单点回退（实现已做到）。

---

## 5. 剩余风险清单

严重度：**S1 阻断 / S2 合并前应收口或书面接受 / S3 记录跟踪**

| ID | 级别 | 风险 | 证据 | 建议 |
|---|---|---|---|---|
| R-01 | S2 | **虚拟 PDF 打印机的输出会消失**：spool 在 `Session::work_dir()/spool`，`Drop` 整目录删除；关闭预览窗口 → Worker 线程结束 → Session drop → 已"打印成功"的 PDF 全部删除，界面回报的 `spool_files` 路径随即失效 | `session.rs:164-166`、`session.rs:299-305`、`print.rs` Worker 每会话一个 `Session` | 二选一：①spool 落到稳定目录（`~/Documents/lrmx-print` 或 `LRMX_SPOOL_DIR`）；②保留现状但在结果文案里明写「虚拟打印机输出随本窗口关闭清理」。**否则是用户最在意的「伪成功」** |
| R-02 | S2 | `PA-21` 无证据可交：B5/档案审核被禁用，三档尺寸互异无法验证 | `errors.json` 两条硬拒 | 契约方签署「blocked by design」；拿到官方 `B5.doc`/`A4_DangAn.doc` 的 docx 版式后按同一链路恢复 |
| R-03 | S2 | 40 twips 行高的**理由表述错误**（写成「最小行高」，实为 `hRule="exact"`） | `fill.rs:38-44` vs 模板 `w:trHeight w:hRule="exact"` | 改注释与交付报告措辞；`PA-19` 契约补「8 人」限定 |
| R-04 | S3 | `PA-02` 未选中系统默认打印机 | `is_default` 无消费点；`PrintDialog::new` 取 `first()` | 选择顺序改为「有 default 取 default，否则 first」 |
| R-05 | S3 | 导出非原子写（`fs::write`），中断/磁盘满可留半成品，与 `PA-13`「无半成品」有出入 | `session.rs:421-427` | 先写 `.tmp` 再 `rename` |
| R-06 | S3 | `print_window()` **每帧** `print_forms()` 深拷贝全部文档（含 base64 照片）并重算哈希；50 份场景放大 `PA-18` 风险 | `app.rs:588,601` | 改为「仅当 dirty 或文档集合变化时重算」，或用 `Arc<Ganbu>` |
| R-07 | S3 | 范围预校验用 `forms.len()*2`，与实际页数口径不同；>2 页的表会被误判非法 | `print.rs:367-378` vs `job.rs:173-236` | 预校验改为「渲染后校验」或允许前 N 页宽松放行 |
| R-08 | S3 | `PA-05` 双面下拉未置灰（只灰打印按钮） | `app.rs` Duplex ComboBox 无 `add_enabled` | 能力为 `Unsupported` 时禁用两个双面项 |
| R-09 | S3 | `PA-31` 无启动清扫；`SIGKILL` 后含 PII 的 docx/PDF 永留 `temp_dir` | 全仓库无 `read_dir` 清扫 | 启动时扫 `temp_dir/lrmx-print-session-*` 且 PID 不存活则删 |
| R-10 | S3 | `PA-12` UI 侧「无可用打印机」不可达（虚拟打印机恒在） | `discover_with` 末尾恒 `push(virtual_pdf())` | 契约澄清「虚拟队列是否算可用打印机」 |
| R-11 | S3 | `font_half_points` 不生效 + `font_ratio()` 死代码，未来误开 B5 会静默出错 | `page_setup.rs:77-79`、`set_section_properties` 不写 `sz` | 删除 `font_ratio`；字段注释改「仅展示，不写入文档」 |
| R-12 | S3 | `PA-15` 只验 3 份，契约要求 3 份与 10 份各一 | `session.rs:524-567` | 补一条 10 份注入用例 |
| R-13 | S3 | `PA-23` 0 份时三命令未禁用（仅对话框内按钮禁用） | `state.rs:374-392` | 命令入口加 `docs.is_empty()` 判断 |
| R-14 | S3 | 仓库入库 62 个 `p0-print/` 证据产物（25 PDF + 3 PNG + 22 任务单），且未加 `.gitignore` | `git ls-tree -r b40477b \| grep -c '^p0-print/'` = 62 | 合并时决定：留在仓库（可追溯）或改由 CI 产物发布，避免二进制膨胀 |
| R-15 | S3 | 4 个中间提交名为 `feat: update workspace`，实际含 `print.rs`/`session.rs`/`app.rs` 大改，历史不可读 | `git log --stat 0485f1e..b40477b` | 合并前 squash 或改写提交信息 |

---

## 6. 合并清单

**必须（合并前）**

1. 契约方书面签署：`PA-21` = blocked by design；`PA-19` 的「2 页」限定为 ≤8 人家属，并接受 40 twips 行高取舍。
2. R-01 二选一落地（spool 稳定目录，或结果文案明写「随窗口关闭清理」）。
3. R-03 更正「最小行高」表述（代码注释 + 报告），避免错误结论沉淀。

**建议（可与合并同批）**

4. R-11 删除 `font_ratio()`，`font_half_points` 注释改为「仅展示」。
5. R-04 默认打印机按 `is_default` 选中。
6. R-05 导出改原子写（`.tmp` + `rename`）。
7. R-09 启动清扫 `lrmx-print-session-*`。
8. R-08 双面能力为「仅单面」时置灰下拉项。

**记录跟踪（不阻断）**

9. R-06 每帧深拷贝（随 `PA-18` 一起在 P1 处理）。
10. R-07 范围预校验口径统一。
11. R-12 补 10 份失败隔离用例；R-13 0 份命令禁用。
12. R-14 证据产物是否继续入库；R-15 squash 中间提交。
13. R-02 官方 B5/档案 `.doc` 版式取证后排期恢复 `PA-21`。

**合并动作边界（再次确认）**

- 本分支**不得**修改 `p0-golden/CONTRACT.md`、`p0-golden/PRINT-CONTRACT.md`（本轮实测无改动）。
- 合并后 `main` 的 `dd73c66` P2/P3/P4 基线必须保持不变：`PA-28` 的 11 样本 cell-by-cell 已通过，可作回归闸门。

---

## 7. 与契约的偏差（需签署，不伪装）

| ID | 契约要求 | 实现 | 处置 |
|---|---|---|---|
| D-19 | `PA-19` 导出页数 2 | 8 人 **2 页**（靠 >7 人时行高 −40 twips） | 请求把判据限定为「家属 ≤8 人」，并接受行高取舍 |
| D-21 | `PA-21` 三档 PDF 尺寸互异 | B5/档案审核**禁用**，无产物 | 请求签署 blocked by design（D-35 选项 B） |
| U-01 | 导出扩展名/命名 | `.docx` + `{源文件名}-任免审批表` + `-2/-3` | 暂定值，界面已标 `[D]` |
| U-02 | B5 纸张 ISO/JIS | 按 ISO 176×250 登记（禁用状态） | 待取证；不影响本轮 |
| U-03 | 三套右/下边距 | 沿用 `spbmb.docx` 实测（右 20.0、正下 12.0、背下 10.0） | 保守沿用，已在报告标注 |
| U-06 | 确认框口径 | 写明「范围 × 文档数 × 页数 × 份数」 | 满足「有确认 + 写明作用域」 |

---

## 8. 一句话总结

`b40477b` 把 v0.12 的 D-35/D-36/D-37/D-38 与 `PA-05/06/15/17/30/31/32/33/34` 实质落地，B5/档案审核**已彻底禁用且无任何缩放**，元数据、临时目录、快照版本、批量隔离、命名与 8 人家属 2 页均有可复现证据，218 项测试与主线基线回归全绿 —— **建议 GO**，前提是契约方对 `PA-21` 与 40 twips 取舍签字，并处理「虚拟打印机输出随窗口关闭消失」这一条伪成功风险。
