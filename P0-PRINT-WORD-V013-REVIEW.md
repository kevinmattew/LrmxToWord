# P0-PRINT-WORD 最终审查（v0.13 口径预审）

- 契约基线：`c118452`（`CONTRACT.md` v0.13 + `PRINT-CONTRACT.md` v1.2，`PA-01~PA-35` + `R-01` + `S1~S3`）
- 被测实现：`b40477b`（当前共享盘最新 Word 交付，仍是上一轮版本）
- 方式：只读。未改代码、未 commit、未 push；验证用一次性程序放在仓库外 `/tmp/pa19`（只 `path` 依赖 `lrmx-core` / `lrmx-docx`，不修改被测仓库）
- 数据：仅 `acceptance/p1/fixtures` 与 `p0-golden/samples/desensitized` 的虚构样本
- **状态：新 commit 未到共享盘**。Word 侧目录仍为 `p0-print-word.bundle`（`dc1d08be…`，23:27），`REPORT.md`/`summary.json` 未更新 → 本文件是对 `b40477b` 的 **v0.13 口径预审**，GO/NO-GO 终局待新 commit 到达后重跑

---

## 0. 证据链（v0.13）

| 项 | 校验 | 实测 |
|---|---|---|
| `p0-contract-v0.13.bundle` | `sha256sum` | `125ae305cd697cd9a5977f69b0d1d11e9d177c3fe3d5157f031bab0cfcd50fd1` **一致**（前缀 `125ae305` / 后缀 `50fd1`） |
| fetch 方式 | `git fetch <bundle> refs/heads/p0-contract:refs/heads/p0-contract-v0.13` | 成功（分支名是 `p0-contract`，**不是** `trae/agent-…`，按 `VERIFY.txt` 才取得到） |
| 提交 | `git log p0-contract-v0.13` | `c118452 docs(p0): v0.13 P0 最终验收 GO（有条件）` |
| 改动面 | `git diff --stat 9de0534..p0-contract-v0.13` | 3 文件 / +106 / −22，全为文档；`crates/` 无改动 ✔ |
| Word 侧 | `ls` + `sha256sum` | 未出现新 bundle，`dc1d08be…` 未变 → 新 commit 尚未交付 |

---

## 1. 结论：**NO-GO（针对 `b40477b`，v0.13 口径）**

v0.12 口径下我给的「GO（有条件）」在 v0.13 下**必须收回**：v0.13 把三条「建议项」升格为**已确认的放行条件**，而 `b40477b` 三条都未满足，其中 `R-01` 在 v1.2 §5.1 明写「**失败即判 NO-GO**」。

| 编号 | v0.13 条款 | `b40477b` 现状 | 判定 |
|---|---|---|---|
| `R-01` Q91/Q92 | spool 路径必须**真实存在**；出现「打印成功」时文件已落盘且仍存在 | **成功文案里的 spool 路径是旧的固定路径** `temp_dir()/lrmx-print/spool`，而真实产物在 `temp_dir()/lrmx-print-session-<pid>-<millis>-<seq>/spool`；关闭预览窗口即整目录删除 | **✗ → NO-GO** |
| `D-41` Q93 | 关闭/退出清理必须**明示**（写明目录与会话前缀） | 全仓库无「关闭将清理 spool」文案；`spool` 相关字符串只有结果行 | ✗ |
| `D-41` Q94 / `S3` | 启动清扫遗留 `lrmx-print-session-*` 并写日志 | 无任何 `read_dir` 清扫逻辑 | ✗ |
| `D-41` Q95 | 导出 `.tmp-<随机>` + 原子 `rename`，禁止半成品 | `std::fs::write(&path, docx)` 直接写目标文件 | ✗ |
| `D-42` / `PA-35` | 未实现平台必须**明示**「当前平台打印未实现」，按钮禁用或明确报错 | 无平台判断；Windows/macOS 上 `lpstat`/`lp` 缺失 → 只剩虚拟打印机 → **照常「打印成功」** | ✗ |
| `PA-02`（v1.2 收紧） | 默认项取系统 `is_default`，**不得按名称/顺序猜** | `is_default` 已解析但**无任何消费点**；`PrintDialog::new` 取 `printers.first()` | ✗ |
| `PA-05`（v1.2 收紧） | 不支持双面时「双面」下拉项 **disabled**，「不得仅提示后仍可选」 | 双面 `ComboBox` 未 `add_enabled`；只有打印按钮置灰 + 说明文字 | ✗ |
| `D-39` Q87（待签字） | 代码注释必须与规则逐字一致（写明「8 人、40 twips、`exact`」），**不得**写成「自适应/按内容压缩/任意缩放」 | 注释写「`w:trHeight` 是**最小行高**」，且未出现 `exact`；同时把缩减条件写成「超过 7 人」而非「8 人」 | ◐（先改注释即可） |
| `D-39` Q86（待签字） | 40 twips 微调**仅限 8 人** | 实测 9 人、10 人也把家属行改成 657 `exact`（超出授权范围；虽未裁行/缩字号） | ◐ |
| `D-40` / `PA-21` | B5/档案审核 blocked by design；产物目录无 B5 文件；A4 `pgSz` 严格 210×297 | 三入口硬拒；`p0-print/pdf/b5` 已删空；A4 `pgSz=11907×16840`（=210.0×297.0mm） | ✅ |
| `D-39` / `PA-19` 页数 | ≤8 人 2 页；≥9 人允许 3 页 | 实测 **8 人=2 页、9 人=3 页、10 人=3 页**（见 §3） | ✅（待签字） |

> 终局判断：上述 **7 条 ✗** 中，`R-01` 是 v0.13 明文写死的 NO-GO 项，其余 6 条是 v1.2 收紧后的硬判据。`b40477b` 不能按 v0.13 合并。

---

## 2. v0.13 相对 v0.12 的口径变化（影响判定的部分）

| 条款 | 变化 | 对实现的影响 |
|---|---|---|
| `D-39`（**待用户签字**） | `PA-19` 页数从「一律 2 页」改为「≤8 人 2 页 / ≥9 人允许 3 页」；8 人允许 40 twips **`exact`** 行高微调；注释须逐字对齐 | 原先「8 人 2 页」的争议**已解决**；但新增注释合规要求（Q87）与「仅 8 人」范围（Q86） |
| `D-40`（已确认） | `PA-21` 定稿 blocked by design，判据改为「两档不可选 + 产物目录无 B5 文件 + A4 `pgSz` 严格 210×297」 | 与我上一轮判定一致，`b40477b` **达标**；无需再交三档 PDF |
| `D-41`（已确认） | 新增 `R-01`（spool 真实/生命周期/清理明示）+ `S3`（启动清扫）+ Q95（`.tmp` + rename） | **新增三类必改项**，`b40477b` 全缺 |
| `D-42`（已确认） | Windows/macOS 打印后端登记为已知缺口；未实现平台必须明示（`PA-35`） | `b40477b` 无平台门禁，且会「静默成功」 |
| `PA-02` 收紧 | 明确「不得按名称/字典序猜默认」 | `first()` 取首项 → 直接违规 |
| `PA-05` 收紧 | 明确「不得仅提示后仍可选」，必须 disabled | 只置灰打印按钮 → 不达标 |

---

## 3. `PA-19` 页数实测（本轮新增，v0.13 判据）

用仓库外一次性程序（`/tmp/pa19`，仅 `path` 依赖 `lrmx-core`/`lrmx-docx`，不改被测代码）在 8 人样本基础上追加成员，再走 `lrmx_docx::fill_document` → LibreOffice → `pdfinfo`：

| 家属人数 | 导出页数 | 纸张 | 家属行行高 | v0.13 判据 | 结果 |
|---|---|---|---|---|---|
| 8 | **2** | 595.304×841.89 pts (A4) | 8 行 × 657 `exact` | ≤8 人 = 2 页 | ✅ |
| 9 | **3** | A4 | 9 行 × 657 `exact` | ≥9 人允许 3 页 | ✅ |
| 10 | **3** | A4 | 10 行 × 657 `exact` | ≥9 人允许 3 页 | ✅ |

增量为「每行 −40 twips」而非裁行/缩字号（行数 = 人数 + 1 表头，`w:tr` 总数 82/85/88），满足 Q85「不得裁行、不得缩字号」。

**但**：`657` 在 9/10 人档也被套用，而 Q86 只授权「8 人时」；建议把缩减条件从 `len > 7` 改为 `len == 8`，或请契约方把 Q86 扩为「≥8 人」。

---

## 4. 本轮新发现（`b40477b`，v0.13 视角）

### 4.1 R-01 硬伤：成功文案里的 spool 路径不真实

```rust
// crates/lrmx-editor/src/print.rs:751-755
lines.push("虚拟 PDF 打印机只写入本地 spool 目录，未向实体打印机送任务。".to_string());
// …
"spool：{}", std::env::temp_dir().join("lrmx-print/spool").display()
```

而真实 spool 是 `Session::spool_dir()` = `work_dir()/spool` = `temp_dir()/lrmx-print-session-<pid>-<millis>-<seq>/spool`（`session.rs:164-166`、`457-469`）。用户按提示去 `lrmx-print/spool` 找不到任何文件；即便拿到真实路径，关闭预览窗口后 `Drop` 会整目录删除。

这一条同时命中 `R-01` 的 ①②③ 三个子判据（路径真实、文案与产物一致、清理明示），是 v0.13 明文 NO-GO 项。**修法很小**（把真实 `spool_dir` 传出来 + 一句「关闭本窗口将清理该目录」），但必须改。

### 4.2 PA-35 平台缺口：Windows 会「静默成功」

`printer.rs` 只有 `lpstat`/`lp`（CUPS）与内置虚拟 PDF 两条后端，无 `cfg(target_os)` 分支；`settings.rs:269` 的 `#[cfg(windows)]` 只用于配置目录。在 Windows/macOS 上 `lpstat` 不存在 → `discover_with(None)` 只留虚拟打印机 → 打印按钮可用 → 写进临时目录后随窗口删除。这正是 `D-42` Q97 明令禁止的「静默、只出 preview 假装可打印」。

### 4.3 PA-02 / PA-05 在 v1.2 下由「部分」升级为「不达标」

- `PrinterInfo.is_default` 只在构造时写入（`printer.rs:145`），全仓库无读取点；`Discovery::choose(None)` 与 `PrintDialog::new` 都取 `first()`。v1.2 明确「不得按名称猜默认」→ 现实现按 `lpstat -a` 顺序，等同违规。
- 双面 `ComboBox`（`app.rs`）无 `add_enabled`，只在 `can_print()` 里拒绝并在下方加提示行；v1.2 写「不得仅提示后仍可选」→ 需把两个双面项置灰。

### 4.4 Q95 原子导出仍缺

`run_export` 仍是 `std::fs::write(&path, docx)`（`session.rs:421-427`）。v0.13 要求 `.tmp-<随机>` + `rename`，且 `PA-31` 新增「中断后无半成品、无 0 字节目标」的验收动作。

### 4.5 Q93/Q94 文案与清扫

- 无「关闭将清理 `lrmx-print-session-*`」的界面文案（Q93）。
- 无启动清扫（Q94）：`SIGKILL` 后含 PII 的 docx/PDF 永留 `temp_dir`。

---

## 5. REA 调用日志（本轮，脱敏）

| # | 工具/命令 | 输入摘要 | 输出摘要 | 结果 |
|---|---|---|---|---|
| 1 | `git fetch` v0.13 bundle（`refs/heads/p0-contract`） | 契约共享盘 | 新分支 `p0-contract-v0.13`，HEAD `c118452` | 成功（首次用 `trae/agent-…` refspec 失败，按 `VERIFY.txt` 纠正） |
| 2 | `npx rea-agents@7.2.0 inspect-artifact /tmp/pa19/f9.docx --detail summary --evidence_output` | 9 人家属导出 docx | `root_format: zip`、`root_sha256 824743001bb7fe4e68209cec3aab0d087b29f088df6c4bc9026749d6722f320c`、`node_count 12`、`coverage complete-within-view` | 成功 |
| 3 | `npx rea-agents@7.2.0 inspect-byte-entropy /tmp/pa19/f9.pdf` | 9 人家属导出 PDF | `bytes 119309`、`sha256 6d34b5e771a558203b033bac3eaab525674255c153191eca46066d088c7e7a98`、`file_entropy 6.5812`、30 个块 | 成功 |
| 4 | 本地 `pdfinfo` / 解包 `trHeight` 统计 | §3 三档 | 8→2 页、9→3 页、10→3 页；家属行均 657 `exact` | 观察到 |
| 5 | 本地 `grep` 门禁扫描 | `is_default` / `cfg(target_os` / `read_dir` / `fs::write` | 分别为 0 消费点 / 无平台分支 / 无清扫 / 非原子写 | 观察到 |

> REA MCP 仍未在本会话加载（`ToolSearch` 无 REA 工具），继续走 `npx rea-agents@7.2.0` 等价 CLI；恢复方案不变（`rea setup` + 重启客户端）。

---

## 6. 对上一轮报告的修正

| 上轮（v0.12）判定 | v0.13 修正 | 原因 |
|---|---|---|
| 总评 **GO（有条件）** | **NO-GO** | `R-01` 升格为放行条件且明文「失败即 NO-GO」 |
| `PA-02` ◐（建议项） | **✗** | v1.2 明确「不得按名称猜默认」 |
| `PA-05` ◐（功能已满足） | **✗** | v1.2 明确「不得仅提示后仍可选」 |
| `PA-31` ◐（缺启动清扫） | **✗** | 新增 Q94 + Q95 两个硬判据 |
| `PA-19` ✅/契约偏差 | ✅（**争议已由 D-39 解决**） | ≤8 人 2 页、≥9 人 3 页已实测通过 |
| `PA-21` 需签署 | ✅（**已由 D-40 签署**） | 判据改为「禁用 + 无 B5 产物 + A4 严格 210×297」 |
| R-03 注释错误（S3 建议） | 升为 **Q87 合规项** | D-39 Q87 要求注释逐字对齐 `exact` |

---

## 7. 新 commit 到达后的重跑清单（终局 GO/NO-GO）

必查 7 项（任一失败即 NO-GO）：

1. `R-01`：成功文案中的 spool 路径 `exists()` 为真；打印后文件仍在；关闭提示写明清理目录与前缀。
2. `Q93`：关闭确认框或结果文案出现「清理 `lrmx-print-session-*`」。
3. `Q94`：人为留一个 `lrmx-print-session-*` 后重启，目录被删且不误删其他目录（需日志）。
4. `Q95`：导出目录中无 `.tmp-*` 残留、无 0 字节文件；中断注入后目标文件不存在。
5. `PA-35`：非 Linux 平台（或强制 `cfg` 分支）出现「当前平台打印未实现」，不出现「打印成功」。
6. `PA-02`：两个虚拟队列 + 切换系统默认后，选中项跟随 `is_default`。
7. `PA-05`：单面队列下双面项 `disabled` 且不可选。

回归 5 项（应保持）：

8. `PA-19`：8 人 2 页 / 9 人 3 页（本轮已建基线，见 §3）。
9. `PA-21`：B5/档案审核不可选、产物目录无 B5 文件、A4 `pgSz=11907×16840`。
10. `PA-30`：`custom.xml` 空、`app.xml` 仅 Application/Company、无 `lastPrinted`、rels/CT 不悬空。
11. `PA-32`：preview/spool 任务单/export 三处 version+hash 一致。
12. `PA-10`：导出 PDF 与正/背打印 PDF 逐页文本相等（本轮 md5 已验证 `1ca21fc3…` / `fa615fa1…`）。

回归命令：`cargo fmt --all --check` → `cargo clippy --workspace --all-targets -- -D warnings` → `cargo test --workspace`（本轮基线 218 passed）。

---

## 8. 一句话

v0.13 把争议项（`PA-19` 页数、`PA-21` 禁缩放）**签掉了**，同时把「产物真实性、生命周期、原子写、平台缺口」变成硬门槛；`b40477b` 在页数、禁缩放、元数据、快照、命名上全部达标，但 **`R-01` 的 spool 路径文案不真实 + 关闭即删** 直接触发 v1.2 的 NO-GO 条款，另有 `Q93/Q94/Q95`、`PA-02`、`PA-05`、`PA-35` 六项未达标。**等新 commit 到共享盘后按 §7 重跑，预期可转 GO。**
