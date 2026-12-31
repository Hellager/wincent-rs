# 统一 VM harness

`tests/vm/run_vm_suite.ps1` 是所有 Windows VM 套件的唯一 host 入口；共享实现位于
[VmHarness.psm1](VmHarness.psm1)，各套件专用的 guest 脚本仍保留在对应目录。

host 只负责构建、传文件、控制 VMware、轮询 marker 和收集证据。所有 Quick Access
操作都在 guest 内执行，并且每轮都会先创建整机快照，退出前回滚。

测试职责按行为区分：`src/` 的默认单元测试使用内存 fixture、mock backend
或专用临时目录；VM 套件源码集中在 `tests/`。系统 DestList 元数据完整性检查
合并到 VM 套件的快照采集，链接清理基准放在 `tests/clear/link_strategies.rs`。
由于部分 VM 用例检查私有 DestList 细节，`src/lib.rs` 在 `#[cfg(test)]`
下将它们编入 library test binary；文件位置不表示它们是独立 Cargo integration
test target。不要在开发机执行 `cargo test -- --ignored`，请使用下面的统一 runner。

## 前置条件

- VMware Workstation 17、`vmrun.exe` 和专用 Windows 10/11 guest。
- host 使用 PowerShell 7、Rust/Cargo，guest 使用已登录的交互 Explorer session。
- 项目根目录 `.env`（从 `.env.example` 复制）填写 VMX、vmrun 和 guest 凭据。
  `WINCENT_VM_PROFILE` 可选；未填写时根据 `WINCENT_VM_PLATFORM` 默认使用
  `win10-22h2` 或 `win11-24h2`。
- guest 脚本使用 Windows PowerShell 5.1。

## Profile

| Profile | 平台 | Build | 预期 DestList |
| --- | --- | ---: | --- |
| `win10-1809` | win10 | 17763 | v4 |
| `win10-22h2` | win10 | 19045 | v4 |
| `win11-22h2` | win11 | 22621 | v6 |
| `win11-24h2` | win11 | 26100 | v6 |
| `win11-25h2` | win11 | 26200 | v6 |

Profile 定义在 `profiles/*.json`。运行结束后会校验 guest 实际上报的平台和 build；
不匹配会直接失败，不会静默跳过。`win11-24h2` 在 v6 直接编辑里程碑完成后标记为
`supported`；`win11-22h2` 尚未重新验证，仍为 `pending`。`win11-25h2` 已在
build 26200.9168 通过 42 项 v6 专项，可用于 direct v6 写入；需要快照的套件仍需
可创建快照的 VM。

## Suite

| Suite | 内容 | 典型用途 |
| --- | --- | --- |
| `smoke` | 构造、可见性读写、只读 item 查询、DestList 读取、输入错误 | 快速健康检查 |
| `api` | 添加/删除、item 删除、重复删除错误、分类清空 | manager API 验收 |
| `full` | 完整 QuickAccessManager 套件、25 个 Recent fixture、锁、清空、Shell oracle | 发布验收 |
| `parity` | Win10 v4 原生操作与直接写入对比、独立 Shell 可见性、父目录重访 | DestList 写入或解析变更后的回归 |
| `bench` | `add_item` / `get_item` 延迟基准 | 独立 benchmark |
| `experiment` | 刷新同步实验 | 独立 experiment |

Windows 11 v6 直接写入实验独立于统一 runner，因为该里程碑 VM 无法创建
`vmrun` 快照：

```powershell
pwsh -File tests/v6_destlist/run_v6_destlist_vm.ps1 `
    -EvidenceDir temp/win11-24h2-tests/evidence/v6-destlist-<date>-v1
```

guest 会备份并恢复整个 Recent 树，并用独立 Shell oracle 验证直接新增、pin、
更新、重排、删除、清空以及 Recent/Frequent 重新初始化。每个阶段由宿主确认
截图后 guest 才继续；证据包括 CFB 原始快照、流与条目解析摘要、Recent 树清单
和 profile 校验。

在项目根目录执行：

```powershell
pwsh -File tests/vm/run_vm_suite.ps1 -Suite smoke -Profile win10-22h2
pwsh -File tests/vm/run_vm_suite.ps1 -Suite api -Profile win10-22h2
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2
pwsh -File tests/vm/run_vm_suite.ps1 -Suite parity -Profile win10-22h2 -IncludeDestListUnitTests

# 一次运行两个 benchmark，证据分别放在 add/ 和 get/ 子目录
pwsh -File tests/vm/run_vm_suite.ps1 -Suite bench -Benchmark all -Profile win10-22h2

# 指定采样次数
pwsh -File tests/vm/run_vm_suite.ps1 -Suite bench -Benchmark add -Profile win10-22h2 `
    -Series 'recent,frequent' -AddIterations 20 -AddWarmup 2

pwsh -File tests/vm/run_vm_suite.ps1 -Suite experiment -Profile win10-22h2 `
    -PhaseSleepMs 3000
```

### 原生与直接写入对比（`parity`）

修改 `src/destlist/` 下的 `add.rs`、`update.rs`、`remove.rs` 或 `parser.rs` 后，
在项目根目录执行上面的 `parity` 命令。需要支持快照、直接写入和原生 Recent 跟踪的
Win10 v4 profile。`-IncludeDestListUnitTests` 可选；单元测试只跑一次，随后按顺序
运行以下三个用例。每个用例都从本轮 guest 备份恢复 Recent 基线。

| 用例 | 验证内容 | 证据目录中的报告 |
| --- | --- | --- |
| `manager_comparison_vm` | DLM 自检、Native/Direct 各 15 步、条目及流、表头、排序和可见性 | `comparison-operations.tsv`、`comparison-summary.tsv`、`comparison-metrics.tsv` |
| `visibility_verify_vm` | Recent 移除与重加、父目录显示顺序、重启 Explorer 后独立 Shell 枚举 | `recent-remove-readd.tsv`、`frequent-display-order.tsv`、五张 `ui-*.png` |
| `existing_usage_display_vm` | 超过访问合并窗口后，已有父目录的计数、分值和显示结果 | `existing-usage-display.txt` |

原生移除保留隐藏记录，直接移除删除记录及数字流；重加后的差异有专门断言。
`comparison-summary.tsv` 也记录时间戳、文件字节等观察项，差异数不等于失败数。
先看 `host-result.json` 的整机回滚与最终状态，再看 `result.json` 的 `cases`，
按用例名前缀在 `checks.tsv` 定位失败。`evidence.zip` 内有 `parity/` 下各用例的
原始检查表及 `comparison/snapshots/` 的 CFB。任一用例失败或缺少完成标记即停止；
宿主还要求三份用例结果、五次截图和六份报告齐全。

`edit_boundaries_vm` 等写入边界专项继续通过 `full` 独立运行，不与 `parity` 混用：

```powershell
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -AddEntries -IncludeDestListUnitTests
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -EditBoundaries -IncludeDestListUnitTests
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -P0Boundaries -TimeoutSeconds 1800
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -UsageBoundaries -IncludeDestListUnitTests -TimeoutSeconds 2400
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -RemoveItemsStress -IncludeDestListUnitTests -TimeoutSeconds 7200
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -EmptyItemsStress -IncludeDestListUnitTests -TimeoutSeconds 7200
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -ClearStress -TimeoutSeconds 7200
```

`-UsageBoundaries` 对应 Windows 10 22H2 build 19045 的差分实验。它构造 pin order、
score、原始条目顺序互相冲突的固定项，验证新增/已有父目录、超过四个普通候选、
29/30/31 秒、长期未访问、总分阈值、Recent 19/20/21 条与隐藏补位、固定生命周期、
重复链接和损坏容器。时间通过 guest 内的 CFB fixture 调整，VM 时钟保持原值。
每次原生时间/分数探测使用新进程，避免跨 fixture 的进程内缓存。`evidence.zip`
内 `usage/` 保存操作前后 CFB、原始字段、独立 Shell 结果和时间区间。
损坏恢复与原生生命周期部分同时记录观察结果，不代表所有状态都承诺自动修复。
可用 `-UsageCases 'score,corruption'` 单独重跑分组。可选名称为 `ordering`、
`timing`、`score`、`recent`、`lifecycle`、`corruption`，默认执行全部六组。
所选分组写入 `config.json` 和 `usage.selection`，分组通过不代表完整矩阵通过。

## 参数

| 参数 | 含义 |
| --- | --- |
| `-Suite` | `smoke`、`api`、`full`、`parity`、`bench` 或 `experiment` |
| `-Profile` | `tests/vm/profiles` 下的 profile 名称 |
| `-Platform` | 可选 `win10` / `win11` 覆盖 |
| `-EvidenceDir` | 新建证据目录；默认位于 `WINCENT_EVIDENCE_ROOT` |
| `-EnvFile` | 使用其他 `.env` 路径 |
| `-Benchmark` | `bench` 使用：`all`、`add` 或 `get` |
| `-AddIterations` / `-AddWarmup` | add_item benchmark 采样数 |
| `-GetIterations` / `-GetWarmup` | get_item benchmark 采样数 |
| `-PhaseSleepMs` | refresh experiment 每阶段停留时间 |
| `-TimeoutSeconds` | 套件完成超时 |
| `-IncludeDestListUnitTests` | `full` 或 `parity` 时同时运行 DestList 单元测试 |
| `-AddEntries`、`-RemoveItemsStress`、`-EmptyItemsStress` | `full` 的 DestList 专项模式 |
| `-EditBoundaries` | `full` 的 `DestListEditSession` preview/discard/commit、原 CFB 占用共享模式、stale/并发 session 与临时文件清理边界试验 |
| `-P0Boundaries` | `full` 的 Win10 v4 写入回归（同名链接、路径预检、双表提交进度、清空分阶段错误、写锁交错、缺失/空/损坏容器）；与其他专项模式互斥 |
| `-UsageBoundaries` | `full` 的 Win10 22H2 原生差分实验，涵盖排序、访问窗口、分数阈值、Recent 窗口及恢复观察；默认宿主超时 2400 秒，与其他专项模式互斥 |
| `-UsageCases` | 与 `-UsageBoundaries` 配合，以逗号分隔选择分组；默认全部执行 |
| `-ClearStress` | `full` 的原生/直接大规模分类清空对比；与其他专项模式互斥 |

VM 凭据也可以通过 `-Vmx`、`-Vmrun`、`-VmPassword`、`-GuestUser` 和
`-GuestPassword` 传入。

## 证据

每轮都会创建新的证据目录，包含：

- `run.json`：套件、profile 和请求的能力。
- `profile-validation.json`：guest 实际平台/build 与 profile 的校验结果。
- `matrix.json`：本轮 profile 的单行汇总。
- `host-result.json`：快照创建、回滚和最终通过状态。
- `result.json`、`final-state.json`、`environment.json`：guest 结果。
- `evidence.zip` 或 `extracted/`：原始 guest 证据。
- `source.diff`、`source-status.txt`、`source-commit.txt`、`toolchain.txt`。
- `library-source/`、`harness-source/`、`suite-source/`：本轮使用的准确源码。
- 各套件阶段的截图。

失败轮会保留快照用于恢复；成功轮在回滚后删除自己的快照。

## 兼容入口

历史套件入口仍然可用，并委托给统一 runner：

- `tests/quick_access_manager/run_quick_access_manager_vm.ps1`
- `tests/add_item_latency/run_add_item_latency_vm.ps1`
- `tests/get_item_latency/run_get_item_latency_vm.ps1`
- `tests/refresh_sync/run_refresh_sync_vm.ps1`

新文档和自动化应使用 `tests/vm/run_vm_suite.ps1`。
