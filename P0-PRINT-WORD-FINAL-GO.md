# P0-PRINT-WORD 最终合并前审查（v0.13 口径，收口版 `0edce4a`）

- 被测提交：`0edce4a fix(print): 按契约 v0.13 收口（Q86/Q87/R-01/S3/PA-02/PA-05/PA-19/PA-21/PA-35）`
- 分支 / 基线：`trae/agent-02e37333d0bd20e1` ⊃ `dd73c66`
- 契约基线：`c118452`（`CONTRACT.md` v0.13 + `PRINT-CONTRACT.md` v1.2，`PA-01~PA-35`、`R-01`、`S1~S3`）
- 方式：只读。未改代码、未 commit、未 push；主工作区仓库保持 `dd73c66`、工作区干净
- 数据：仅虚构样本。9/10 人家属样本由仓库外一次性程序（`/tmp/pa19`，仅 `path` 依赖 `lrmx-core`/`lrmx-docx`）生成，不修改被测仓库

---

## 0. 先验

| 项 | 校验 | 结果 |
|---|---|---|
| bundle sha256 | `sha256sum` | `0b687c04c40145f00c73c720d692b22b6fe25215e9d1ac3184b0337cebb185fb` **一致** |
| fetch | `git fetch <bundle> refs/heads/trae/agent-02e37333d0bd20e1:refs/heads/p0review3` | 成功，HEAD=`0edce4a` |
| 提交历史 | `git log --oneline dd73c66..0edce4a` | 3 条（`2ae3d48` / `15d221f` / `0edce4a`），**4 个 `feat: update workspace` 已清除**（上轮 R-15 关闭） |
| 契约文件 | `git diff --stat … -- p0-golden/CONTRACT.md p0-golden/PRINT-CONTRACT.md` | **无改动** |
| 构建 | `cargo fmt --all --check` | 通过 |
| 静态检查 | `cargo clippy --workspace --all-targets -- -D warnings` | 通过（0 warning） |
| 测试 | `cargo test --workspace` | **223 passed / 0 failed**（上轮 218，+5 条新用例） |
| 真实渲染 | `lrmx-print/tests/render_pdf.rs` 5 项 | 通过，15.68s（LibreOffice + poppler 真链路） |

---

## 1. 结论：**GO**

v0.13 的 7 项必查全部关闭；`R-01`（v1.2 §5.1 明文「失败即 NO-GO」）已由「spool 真实路径 + 产物不随窗口删除 + 清理明示」三条同时满足。上轮 NO-GO 的全部理由均已消除，无新增阻断。

| v0.13 必查项 | 判定 | 实测证据 |
|---|---|---|
| `R-01` Q91 spool 路径真实 | ✅ | spool 根改为**稳定目录** `temp_dir/lrmx-print-spool`（可用 `LRMX_PRINT_SPOOL` 指真实 CUPS 输出目录），每次打印 `unique_spool_dir(root)`；`SubmitReport.spool_dir` 携带真实路径，成功文案输出 `打印产物目录：…`（不再硬编码旧路径 `lrmx-print/spool`） |
| `R-01` Q92 文案与产物生命周期一致 | ✅ | `virtual_spool_survives_session_drop`：`drop(Session)` 后会话目录消失，但 `report.spool_files` **全部仍存在** |
| `R-01` Q93 清理明示 | ✅ | 结果文案含「（窗口关闭后仍保留，可手动删除）」+「关闭预览只清理 `lrmx-print-session-*` 临时目录；spool 产物不随窗口关闭删除」 |
| `S3`/Q94 启动清扫 | ✅ | `cleanup_stale_sessions(1h)`；`main.rs` 启动即调用并 `eprintln!` 打印清理数量；`stale_session_dirs_are_swept` 断言旧目录被删、新目录不误删 |
| Q95 原子导出 | ✅ | `write_atomic`：同目录 `.tmp-<nanos>-<seq>` → `rename`，任一步失败删除临时文件；`atomic_export_leaves_no_temp_files` 断言导出后目录只有 1 个正式文件 |
| `PA-35` 平台缺口 | ✅ | `platform_print_supported() = cfg!(target_os="linux")`；`print_blocker` 返回「当前平台打印未实现 / Windows / macOS 打印后端未实现（D-42 / PA-35）；导出文档不受影响」，`can_print()` 同步为 false；`platform_gate_matches_target_os` |
| `PA-02` 默认打印机 | ✅ | `pick_printer`：保存值仍存在则保留 → 否则取 `is_default` → 再退第一个；`default_printer_is_preferred_and_missing_saved_falls_back` |
| `PA-05` 双面置灰 | ✅ | `ui.add_enabled(支持双面, SelectableLabel)` + `on_disabled_hover_text`；不支持的队列下双面项不可选，打印按钮同时置灰；`duplex_unsupported_greys_out_print` |
| `Q86` 仅 8 人缩行 | ✅ | `if members.len() == 8 { shrink(40) }`；9/10 人不缩行 |
| `Q87` 注释逐字对齐 | ✅ | 注释首行即「8 人、40 twips、exact（仅当家庭成员恰好 8 人时下调固定行高）」，并写明「是 `w:trHeight w:hRule="exact"` 固定行高（不是最小行高）」「9/10 人不缩行、保持 3 页」 |
| `PA-19` 页数 | ✅ | 见 §2（8→2 / 9→3 / 10→3） |
| `PA-21` blocked by design | ✅ | 三入口硬拒；`p0-print` 下 `*b5*`/`*B5*` 产物 **0 个**；`summary.unofficial_artifacts = []`；A4 `pgSz=11907×16840`（= 210.0×297.0mm，严格） |

---

## 2. `PA-19` 页数实测（v0.13 `D-39`）

用 `/tmp/pa19` 在 8 人样本上追加成员 → `lrmx_docx::fill_document` → LibreOffice → `pdfinfo`：

| 家属人数 | 导出页数 | 纸张 | 家属行行高 | 行数（`w:tr`） | 判据 | 结果 |
|---|---|---|---|---|---|---|
| 8 | **2** | 595.304×841.89 pts (A4) | 8 × `657 exact` | 82 | ≤8 人 = 2 页 | ✅ |
| 9 | **3** | A4 | 9 × `697 exact`（**不缩行**） | 85 | ≥9 人允许 3 页 | ✅ |
| 10 | **3** | A4 | 10 × `697 exact`（**不缩行**） | 88 | ≥9 人允许 3 页 | ✅ |

与 v0.13 一致：只对「恰好 8 人」做 40 twips `exact` 微调，未裁行、未缩字号、未动列宽；9 人以上保持模板行高、自然分 3 页。**`D-39` 待用户签字**，签字后本项由「待确认」转「已确认」，实现无需再改。

---

## 3. 其余关键项维持通过（回归）

| 项 | 证据 |
|---|---|
| `PA-30` 元数据 | `custom.xml` 空；`app.xml` 仅 `Application`/`Company`=lrmx-editor-rust；`core.xml` 无 `lastPrinted`；包内无 `KSOProductBuildVer/ICV/COMPAQ/JadeBird/Normal.dotm` |
| `PA-32` 快照 | 预览/`SubmitReport`/`ExportReport`/spool 任务单四处 `snapshot_version/hash` 同源；window 冻结 + 陈旧提示 |
| `PA-34` 命名 | `{源文件名}-任免审批表.docx`，三入口同源，同名 `-2/-3` |
| `PA-10` 同版式 | 上轮已验：导出 PDF 第 1/2 页文本 md5 与正/背打印 PDF **完全相同**；本轮导出仍为 2 页 A4 |
| `PA-28` 基线 | `eleven_cases_match_baseline_cell_by_cell` 通过；≤7 家属样本行高仍 697 |
| `PA-31` 会话目录 | 唯一 `lrmx-print-session-<pid>-<millis>-<seq>`，`Drop` 只删该目录（spool 独立，不受影响） |

---

## 4. REA 调用日志（本轮实测，脱敏）

| # | 工具/命令 | 输入摘要 | 输出摘要 | 结果 |
|---|---|---|---|---|
| 1 | `git fetch` + `sha256sum` | 收口版 bundle | 哈希一致；新分支 `p0review3`，HEAD `0edce4a` | 成功 |
| 2 | `npx rea-agents@7.2.0 inspect-artifact p0-print/docx/family8-任免审批表.docx --detail summary --evidence_output` | 8 人家属导出 docx | `root_format: zip`、`root_sha256 36955f6b83133cd5f98e86f0895ac8b8462a2d097f4a703dc44bf8b9e8568f46`、`coverage complete-within-view` | 成功 |
| 3 | `npx rea-agents@7.2.0 inspect-byte-entropy p0-print/pdf/family8-export.pdf` | 8 人家属导出 PDF | `bytes 116634`、`sha256 9d80c9cd469755578906e92795235aa46c3c2fd53e25b1f079db1156c4527185`、`file_entropy 6.5988` | 成功 |
| 4 | 本地 `pdfinfo` | 同上 | `Pages: 2`、`595.304×841.89 pts (A4)` | 观察到 |
| 5 | 本地解包 + 行高统计 | `/tmp/pa19/g8..g10.docx` | 8 人 657 `exact`×8；9/10 人 697 `exact` | 观察到 |
| 6 | 本地 `grep` 门禁扫描 | `is_default` / `cfg(target_os` / `cleanup_stale_sessions` / `write_atomic` | 均有消费点；`main.rs` 启动调用；导出走 `write_atomic` | 观察到 |

> REA MCP 仍未在本会话加载（`ToolSearch` 无 REA 工具，注册 `stale` 未变），继续走 `npx rea-agents@7.2.0` 等价 CLI；恢复方案：`rea setup` + 重启客户端。
> `inspect-byte-entropy` 的 PDF 哈希与上轮不同（`e68f6b5c` → `9d80c9cd`）属预期：LibreOffice 写入生成时间，且本轮 8 人档实现未变（docx 哈希仍为 `36955f6b…`，与上轮一致）。

---

## 5. 剩余风险（均不阻断合并）

| ID | 级别 | 风险 | 证据 | 建议 |
|---|---|---|---|---|
| N-01 | S3 | **spool 无保留策略**：`temp_dir/lrmx-print-spool/<时间戳>` 会持续累积含 PII 的打印 PDF（这是 R-01 要求的「产物不被清理」的副作用） | `session.rs:492-508` | 加保留期清扫（如启动时清 7 天前的 spool 子目录）或在界面注明「请定期清理」 |
| N-02 | S3 | `PA-05` 在队列不支持双面时会把 `settings.duplex` **自动改回单面**并写回配置，用户原先保存的「长边翻转」偏好被静默覆盖（界面同时给出原因，故不属「静默改单面出纸」） | `app.rs:698-732` | 只改本次会话的临时选择，不持久化覆盖 |
| N-03 | S3 | `PA-12` 的「无可用打印机」UI 态仍不可达（虚拟打印机恒在列表中） | `printer.rs::discover_with` | 需契约澄清虚拟队列是否算可用打印机（v0.13 未改该条） |
| N-04 | S3 | `PA-15` 仍只验 3 份，契约要求「3 份与 10 份各注入」 | `session.rs` 测试 | 补 10 份用例 |
| N-05 | S3 | `PA-23`：0 份时三命令仍可打开对话框（按钮禁用），非命令级禁用；空白新建文档「仍 2 页」无显式断言 | `state.rs` | 补断言或命令级拦截 |
| N-06 | S3 | 范围预校验用 `forms.len()*2`，与真实页数口径不同；≥9 人家属档实际 3 页时，自定义范围 `1-3` 会被误判非法 | `print.rs::range_error` | 预校验改为渲染后校验，或按 3N 上限放宽 |
| N-07 | S3 | `PageSetup.font_half_points` 仍不写入文档（B5 禁用期间无害）；`font_ratio()` 已删除 ✔ | `page_setup.rs` | 保持禁用；若将来解禁 B5 必须同时实现字号写入 |
| N-08 | S3 | 62 个 `p0-print/` 证据产物（22 PDF + 3 PNG + 11 任务单 + docx 等）仍入库 | `git ls-tree -r 0edce4a` = 62 | 与仓库负责人确认：保留可追溯，或改由 CI 产物发布 |
| N-09 | S3 | 真实 CUPS 队列仍未端到端验证（本沙箱无 `lp`/`lpstat`）；Windows/macOS 后端按 `PA-35` 明示为缺口 | 环境限制 | 发布说明按平台写明「打印可用 / 不可用（缺口）」 |

---

## 6. 合并清单

**合并前必须**

1. 用户签署 `D-39`（`PA-19`：≤8 人 2 页 / ≥9 人允许 3 页 / 8 人 40 twips `exact`）。签字前 `PA-19` 只能标「待确认」，但**不影响合并**（实现已与拟定判据一致）。
2. 合并说明附「平台能力」：Linux 打印可用；Windows/macOS 打印**不可用（已知缺口，界面已明示）**；导出全平台可用。

**建议同批**

3. N-01 spool 保留期清扫（PII 累积）。
4. N-02 双面偏好不要写回配置文件。
5. N-04 / N-05 补两条边界用例（10 份失败隔离、0 份命令禁用）。

**合并动作边界（已复核）**

- 本分支未改 `p0-golden/CONTRACT.md`、`p0-golden/PRINT-CONTRACT.md`。
- `main` 的 `dd73c66` P2/P3/P4 基线不变：`PA-28` 11 样本 cell-by-cell 通过。
- 提交历史已整理为 3 条有意义提交（`2ae3d48` / `15d221f` / `0edce4a`），无 `feat: update workspace`。

---

## 7. 一句话

`0edce4a` 在 v0.13 口径下把 `R-01`、`S3`、原子导出、`PA-02/05/35`、`Q86/Q87`、`PA-19`、`PA-21` 全部关闭，223 项测试与 fmt/clippy 全绿，历史与契约纪律干净 —— **GO**；唯一需补的是用户对 `D-39` 的签字，以及 spool 保留策略等 9 条 S3 收尾。
