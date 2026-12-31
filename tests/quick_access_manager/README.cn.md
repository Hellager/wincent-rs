# QuickAccessManager 综合 VM 测试

面向新 Windows 系统版本的 manager 公开 API 验收套件。只在指定 VMware guest 中执行；
宿主只编译、传文件、取证和回滚，不运行任何 Quick Access 测试。

## 运行

前置条件：VMware Workstation、可用快照、VMware Tools、已登录的测试账户和
同会话 Explorer。宿主需要 Rust/Cargo 和 PowerShell 7，guest 使用系统
Windows PowerShell 5.1。测试会清空 Quick Access、取消用户固定、切换可见性并重启
Explorer，请只用专用 VM，不要在真实工作桌面手动执行 ignored 测试。

复制项目根目录 `.env.example` 为 `.env`，填写 VMX、vmrun、用户名、密码和平台；根目录
`.env` 已由 `.gitignore` 忽略。也可以使用进程环境变量或显式参数覆盖配置。

```powershell
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2
```

统一 runner 提供 `-Suite smoke`、`-Suite api`、`-Suite full` 和 `-Suite parity`。
`-Profile win11-22h2` 或 `-Profile win11-24h2` 选择 Windows 11 guest。
历史入口 `run_quick_access_manager_vm.ps1` 仍保留为兼容包装。

修改 DestList 写入或解析逻辑后，运行 [Win10 v4 对比套件](../vm/README.cn.md)：

```powershell
pwsh -File tests/vm/run_vm_suite.ps1 -Suite parity -Profile win10-22h2 -IncludeDestListUnitTests
```

套件依次运行 `manager_comparison_vm`、`visibility_verify_vm` 和
`existing_usage_display_vm`。通过 `result.json` 的 `cases` 查看各阶段结果；
`-EditBoundaries` 仍是独立的 `full` 专项。

`DestListManager` 三种 direct add 的专项（该旧模式仍以 Win10 v4 为基线；
Win11 v6 请使用 `tests/v6_destlist/` 的专用套件）：

```powershell
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -AddEntries -IncludeDestListUnitTests
```

该模式核对 Recent 文件及父目录 usage、可见的 unpinned Frequent、
末尾追加的 pinned Frequent 与原生 pin 字段，并保存每阶段 Shell 列表、
CFB 和 Explorer 截图。`final-state.json` 与 `host-result.json` 分别记录
guest 文件恢复和整机快照回滚。

`DestListEditSession` 原子替换与占用边界专项：

```powershell
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -EditBoundaries -IncludeDestListUnitTests
```

该模式覆盖 staged preview/discard/commit、原 DestList/CFB 被独占/读写/仅读共享
（含与不含 delete 共享）占用、只读属性、stale 与并发 session、Recent 占用后重试、
失败后原 CFB 不变和临时文件清理等边界。

`DestListManager::empty_entries` 压力与性能专项（仅在 `.env` 指定的 Win10 VM 内运行）：

```powershell
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -EmptyItemsStress -IncludeDestListUnitTests -TimeoutSeconds 7200
```

原生/直接分类清空的 205 文件、23 固定目录、105 普通目录对比：

```powershell
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -ClearStress -TimeoutSeconds 7200
```

每阶段重新生成 fixture，检查 Recent 与 Frequent 跨类别保留和固定项；
`clear-stress-timings.tsv` 记录结果。该模式与其他专项模式互斥，
由统一 runner 负责备份、恢复及整机快照回滚。

`DestListManager::remove_entry` 逐项物理删除专项：

```powershell
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -RemoveItemsStress -IncludeDestListUnitTests -TimeoutSeconds 7200
```

该模式通过 `QuickAccessManager` 原生添加 52 个 Recent 文件、90 个 pinned
目录，并通过三轮间隔 66 秒的文件访问尝试创建 16 个 unpinned 目录。
系统可能在构造期淘汰部分 Recent 项；只有实际持久化的原始表达到
Recent >50、Frequent >100 时才逐一删除这些 entry。每步核对完整 entry id 集合、numeric stream
集合、header、CRC，以及目标 `.lnk` 删除前存在、删除后消失。原生
`QuickAccessManager` 添加可能只写入 DestList 而不生成 Recent `.lnk`；
专项会记录原生链接数，为缺失链接的目标补建标准快捷方式，再核对父目录
`.lnk` 未被误删，并在独立 Shell 查询后比较 CFB 原始字节以识别系统重构。
`remove-steps.tsv` 保存逐步结果，`remove-before/` 与 `remove-after/` 保存 CFB
快照；原有 guest 恢复与整机快照回滚仍生效。仅支持 Win10 v4。

2026-12-03 在 `.env` 指定的 Win10 22H2 VM 中，基线持久化 100 个测试
Recent entry 和 106 个测试 Frequent entry。逐项删除共 206 次，每次目标
entry 与 numeric stream 均消失、剩余 id/stream 集合与预期一致、CRC 有效；
独立 Shell 查询后文件字节保持不变，未观察到校验失败引起的系统重构。
212 项专项检查、126 项库测试通过，guest 恢复及整机快照回滚均通过。
证据位于 `temp/track_wincent/evidence/qam-win10-20261203-102618-65e37d4c/`。
构造阶段的原生添加有容量限制及延迟写回，专项先等待 CFB 稳定再开始删除。

2026-12-03 加入逐项 `.lnk` 核对后，在同一 Win10 22H2 VM 中再次持久化
100 个 Recent、106 个 Frequent 测试 entry。删除前 36 项已有可解析的原生
`.lnk`，其余 170 项由专项补建；206 项删除后目标 `.lnk` 数均为零，已有父目录
链接保留，entry、stream 和校验均通过，Shell 查询后 CFB 字节未变化。
212 项专项检查、216 项库测试通过，guest 恢复及快照回滚通过。证据位于
`temp/track_wincent/evidence/qam-win10-20261203-134509-59b278ce/`。

专项创建 210 个 Recent 文件、510 个 Frequent 目录，并把其中一个目录固定；对
分类扫描与逐条目标比对分别运行三轮副本删除，记录 `timings.tsv`，并验证两者
删除集合的包含关系。实际 `empty_entries` 分类别和 `All` 的耗时记在
`empty-timings.tsv`，还检查保留 CFB 头、无任何 stream、
精确清空保留无 entry 对应的父目录 `.lnk`，广范围清空删除该链接、
跨类别 `.lnk` 不被删除、重复清空、All 的 Recent-first 顺序。副本均在 guest
本轮目录；完整 Recent 树备份与整机快照回滚仍由原 runner 负责。

2026-11-30 Win10 22H2 VM 零 stream 轮结果：分类法文件链接 210/210、目录链接
511/511；逐条比对为 210/210、510/511。独有的 `targets.lnk` 指向
`C:\WincentTrack\qam-<run-id>\targets`，是 Recent 文件生成的父目录链接。
后两轮热缓存计时（毫秒）：文件分类 2.59–2.64、逐条比对 21.70–24.92；
目录分类 2.20–2.59、逐条比对 34.38–34.48。实际清空 210 文件
163.7 ms、510 目录 154.3 ms、All 720 项 260.3 ms（单次计时，
随系统负载波动）。22 项专项检查和 206 项单元测试通过，guest 文件恢复
验收及整机回滚均通过。证据位于
`temp/track_wincent/evidence/qam-win10-20261130-104050-96250f17/`。
该组数字仅描述当时的旧实现；随后零 stream/系统重建专项结果为 30 项检查、
122 项非 DestList 单元测试，证据位于
`temp/track_wincent/evidence/qam-win10-20261130-123016-fcf54e60/`。
当时的精确/类型清空分流验收：31 项专项检查通过，210 个文件精确清空
约 176 ms、510 个目录约 183 ms、All 720 项约 393 ms；精确模式保留一个无
entry 对应的父目录 `.lnk`，类型模式随后删除它。目标路径集合预处理后，
热缓存副本中逐目标清理约 2.2–2.5 秒，与分类扫描约 1.9–2.6 秒接近；
副本计时包括删除文件的开销，不等同于实际 `empty_items` 耗时。
当时的测试脚本将 ignored 测试计入总数：该轮报告 `unit_checks=214`，
实际 211 项执行通过、3 项 ignored。证据位于
`temp/track_wincent/evidence/qam-win10-20261130-142306-081e29b9/`，
guest 文件恢复及整机回滚均通过。后续脚本已改为只统计实际执行的单元测试。

改名为 `empty_items_with_broad_link_cleanup`（现为 `empty_entries_with_broad_link_cleanup`）、精确模式采用净差异以及测试集合
断言后，Win10 22H2 VM 复跑 31 项专项检查和 215 项实际执行的库单元测试，
全部通过；guest 恢复与整机快照回滚通过。210 文件、510 目录和 All 720 项
精确清空单轮分别约 192 ms、239 ms、378 ms。广范围清空在已经空的 CFB 上
约 3 ms，这**不是**非空列表的清空基准。证据位于
`temp/track_wincent/evidence/qam-win10-20261130-145803-cc2c898e/`。
最终综合回归 259 项检查、206 项单元测试通过，guest 恢复和整机回滚成功；
证据位于 `temp/track_wincent/evidence/qam-win10-20261130-104958-562f1727/`。

### 直接清空与系统重建

2026-11-30 的 Win10 22H2 VM 对照在同一轮中采集：`DestListManager` 直接清空后，
Recent Files 和 Frequent Folders 均为 1,536 字节、零 stream、只有 root entry。
静置三秒、独立 Shell 枚举、再次静置三秒后字节和修改时间均未变化；随后直接
添加 210 个文件、510 个目录成功，不依赖系统预先重建。`QuickAccessManager`
走另一条原生清理路径：Recent Files 使用 `SHAddToRecentDocs`，Frequent Folders
删除 backing file 并刷新 Explorer。对直接清空后的文件执行该原生清理，立即
得到如下系统格式：

| CFB | 直接清空 | 原生清理后 |
| --- | --- | --- |
| Recent Files | 1,536 字节，root，无 stream | 2,560 字节，root + 32 字节 v4 DestList，声明 0 项 |
| Frequent Folders | 1,536 字节，root，无 stream | 5,632 字节，root + DestList + 4 个数字 stream；v4 声明 4 项且均固定 |

两种结果均为 CFB v3（512 字节 sector）。系统结果分配 MiniFAT 和 root mini
stream，而直接空容器没有；本轮 header 前 512 字节只有 MiniFAT 起点和扇区数
字段的 5 字节不同。原始证据为
`temp/track_wincent/evidence/qam-win10-20261130-121131-1d35d1fe/`
中的 `empty-rebuild-probe.tsv` 和 `evidence.zip` 内 `probe-*.cfb`；快照已恢复。

完整 `tests/quick_access_manager` 流程调用的是 `QuickAccessManager::clear(All)`，
首次添加前已观察到系统格式（Recent 2,560、Frequent 5,632 字节）；静置与
Shell 枚举没有再次变化。首次运行在后段遇到 Windows 文件占用错误，已回滚；
复跑 259 项检查、122 项非 DestList 单元测试通过，整机回滚成功。
证据分别为 `temp/track_wincent/evidence/qam-win10-20261130-120121-e2786df2/`
与 `temp/track_wincent/evidence/qam-win10-20261130-122007-712f2b96/`，
可查 `empty-suite-probe.tsv` 及归档中的原始 CFB。不可将这个流程的系统
初始化归因于 `DestListManager`。

合并或修改 `src/destlist` 后，可加 `-IncludeDestListUnitTests` 在同一受保护 VM
运行全部库单元测试（包括 DestList）；默认仍只运行非 DestList 单元测试。
该开关不替代针对真实 DestList 编辑行为的专项集成验收。

Win11 使用同一套测试，仅改为 `-Platform win11` 并指定对应 VM。
可用 `-EvidenceDir <全新目录>` 指定证据目录。加密 VM 可设置
`WINCENT_VM_PASSWORD`。不要把真实密码写入已跟踪的文件。

测试期间不要操作 guest 桌面，也不要运行其他会写 Recent 的程序。脚本不会升级系统、
安装工具或修改库实现。

## 覆盖矩阵

| 功能 | 检查内容 |
| --- | --- |
| 构造与超时 | `new/default/builder/build/timeout/try_timeout`、builder/manager clone、零超时错误和 panic 契约 |
| 查询 | `recent_files` 与 `frequent_folders` 的排序、分类内位置、Recent 恒未固定，以及基于 item 的路径匹配与 pin 状态 |
| 独立 Shell 对照 | 独立 STA 中真实 COM 枚举，与 manager 返回结果逐项同序比较，不把 manager 查询冒充 Shell oracle |
| Item 元数据 | 原始 entry 全量检查：可见序号、窗口外不可见、pin 状态；可见性通过 manager API 验证 |
| 路径与错误 | 文件和目录、空格和中文、大小写、正斜线、canonical、目录末尾斜线和点；空路径、缺失路径、重复项、不在列表 |
| 原生增删 | 25 个 Recent 文件、两个 pinned 目录、原生访问生成的 unpinned 父目录；新增可见、删除消失、重复删除返回 `NotInQuickAccess` |
| 锁 | Recent/Frequent/All；克隆共享、重复 lock/unlock 错误、独立 manager、item 与跨进程阻断、backing 文件写拒绝、锁内查询 |
| 锁生命周期 | 不相交类别同时持锁、单 clone drop 后仍锁定、最后一个 clone drop 释放、unlock 返回并删除新增 `.lnk` |
| 可见性 | 三个 target 的 hide/read/show/read；fixture 前显式启用 Start 跟踪 |
| 刷新 | 打开的 Quick Access/Home 窗口；有内容和清空后 API 返回成功，不将其描述为像素级 UI 验证 |
| 清空 | 每种类别都先种入文件与目录；检查目标消失及另一类别保留；重复清空；允许 Windows 重建默认 pin |
| 非 DestList 单元测试 | 自动枚举并逐项运行 `src` 下所有非 `destlist` 测试；覆盖纯逻辑、超时、并发资源生命周期和错误分类 |

原生写入后使用有界轮询等待持久化，不将 `Ok(())` 等同于立即可见，不自动重试超时 mutation。
前置 fixture 失败立即中止依赖阶段并记录 `suite.completed=false`，不会把能力缺失静默
跳过后声称完整通过。对新系统使用原生 API 构造数据，不注入 Win10 v4 fixture。

前 3 个 Recent 文件按 **66 秒间隔**加入，以原生方式生成可见的未固定父目录。
短时重复访问会合并计分，仅快速加入 25 个文件不足以生成该 fixture。
这两个等待是测试数据的必要准备，不是性能计时；含快照和回滚，一轮需要数分钟。
guest 在综合验收前自动枚举库测试，排除 `destlist::` 后逐项精确运行；这些测试不在宿主执行，
测试列表保存在 `unit-tests-list.txt`，避免新增模块后被静态过滤器漏掉。
每个清空用例使用全新文件/目录路径。Recent 的 remove 可能留下 Shell 缓存中的屏蔽状态，
不能通过重新 add 上一阶段已移除的文件来建立下一阶段基线。

## 隔离与恢复

1. 宿主使用 `cargo test --no-run` 生成精确构建产物，记录 SHA-256 和源代码状态。
2. 在任何 guest 改动前创建唯一整机快照；快照失败则停止，不降级为无保护运行。
3. guest 校验 VMware 身份、实际 build 对应平台、账户、二进制哈希和 Explorer 会话；
   不把交互会话号写死为 1。
4. 停 Explorer，备份整个 Recent 树及三项可见性注册表值的存在性、类型和值。
   Rust 测试还要求运行标记和备份完成标记，默认 `#[ignore]`。
5. 成功或失败均在 guest `finally` 中停止测试进程、恢复文件和注册表、删除 fixture，
   在重启 Explorer 前比较完整文件树路径/长度/SHA-256 和注册表。
6. 另存 Explorer 重启后清单，不把系统对未初始化 CFB 的规范化伪装成精确恢复。
7. 宿主等待清理真正结束，再回收证据并回滚整机快照。恢复原电源状态，成功时只删除本轮
   临时快照；失败时保留本轮快照。宿主强制退出或崩溃无法保证 `finally` 执行，届时必须
   使用保留快照手动恢复，不能继续在未知状态上试验。

每轮独立目录和 run ID，拒绝复用已有证据目录，不会清除其他测试的旧备份。失败 marker
不代表恢复完成，只有 `finished.txt` 表示本轮清理尝试已结束。

## 证据与验收

默认目录：`temp/track_wincent/evidence/qam-<platform>-<run-id>/`。

| 文件 | 用途 |
| --- | --- |
| `result.json` | 检查明细、总数、失败数、完成标记、二进制退出码 |
| `checks.tsv`、`test.log` | 流式检查和完整测试日志，失败时仍保留已完成检查 |
| `unit-tests.log`、`unit-tests-list.txt` | 非 DestList 单元测试日志与实际枚举列表；`result.json` 记录 `unit_checks` 和 `unit_passed` |
| `environment.json` | build/UBR、用户、会话、exe SHA-256、提交、Shell DLL/Explorer 版本与哈希 |
| `final-state.json` | guest 文件/注册表恢复、fixture 删除、测试进程残留 |
| `host-result.json` | 整机快照回滚与最终整体通过标记 |
| `archive-verification.json` | 归档内每个原始文件（包括隐藏文件）的长度和 SHA-256 校验 |
| `evidence.zip` | 原始备份、恢复清单、注册表、阶段 CFB、raw entry、独立 Shell 输出、子进程日志 |
| `suite-source/`、`source.diff`、`source-status.txt` | 对应构建的套件源码及工作区改动，不收集 `.env` |
| `library-source/` | 库源码和 Cargo 清单，包含尚未被 Git 跟踪的新模块；两份上传测试程序均校验 SHA-256 |
| `guest-running.png` | 尽力采集的截图，仅作辅助，不作为 UI 通过判据 |

完整通过要求：检查数大于零、`completed=true`、失败数为零、`unit_passed=true`、
`unit_checks>0`、两份程序哈希匹配、guest
`restored=true`、无残留测试进程，以及宿主 `passed=true` / `snapshot_reverted=true`。
任何报告缺失、阶段未执行、恢复失败都不能视为通过。

## 测试范围与边界

本套件验证 `QuickAccessManager` 公开 API 的正常行为与错误契约。验收结论仅适用于
实际受测的库版本和 Windows build；每个目标系统版本都应重新运行本套件并保留证据，
不能将一次通过外推为其他版本或未来版本的兼容保证。

测试会将库的可见数量限制、排序和过滤规则与受测系统的真实 Shell 对账，
使用原生方式准备 fixture，不注入其他 Windows 版本的持久化数据，也不修改私有 API。
遇到不支持的格式或 Shell 行为变化时，应明确失败。

本套件不穷举底层 DestList API、损坏/CRC 恢复矩阵、故意制造的 `PartialClear`、
COM 中途崩溃、所有第三方并发写入、组策略覆盖、网络路径、私有 ABI 稳定性或逐像素 UI。
不使用亚秒级超时断言：原生操作耗时不确定，超时也不能证明原生修改已取消。
