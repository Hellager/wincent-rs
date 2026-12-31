# wincent-rs

[![](https://img.shields.io/crates/v/wincent.svg)](https://crates.io/crates/wincent)
[![][img_doc]][doc]
![Crates.io Total Downloads](https://img.shields.io/crates/d/wincent)
![GitHub Actions Workflow Status](https://img.shields.io/github/actions/workflow/status/Hellager/wincent-rs/publish.yml)
![Crates.io License](https://img.shields.io/crates/l/wincent)

其他语言版本：[English](README.md) | [中文](README.cn.md)

## 概述

Wincent 是一个用于管理 Windows 快速访问功能的 Rust 库。查询操作直接解析 Explorer 的 DestList 文件，并应用从 Shell 查询行为逆向得到的规则；修改操作使用 `SHAddToRecentDocs` 或原生 Shell COM。

## 功能特性

- 直接从 DestList 后端数据查询最近文件和常用文件夹
- 添加和删除项目，自动检测重复项，包括已固定和未固定的常用文件夹
- DestList v4/v6 直接增删与清空，使用原子 CFB 替换
- 清空最近文件、常用文件夹或两个分类
- 通过 `QuickAccessItem` 查询分类内位置与常用文件夹固定状态
- 通过 `QuickAccessItem::remove()` 直接移除已查询项目
- 原生 Shell 修改和刷新操作具备调用方等待超时保护
- 快速访问分区可见性控制
- Windows 推荐的项目中最近使用文件可见性控制
- DestList 解析与诊断

## 安装

在 `Cargo.toml` 中添加以下依赖：

```toml
[dependencies]
wincent = "0.2.6"
```

## 快速开始

```rust,no_run
use wincent::prelude::*;

fn main() -> WincentResult<()> {
    let manager = QuickAccessManager::new();

    // --- 添加 ---
    // 添加文件到最近文件。Ok 表示 Shell 修改调用成功返回；
    // Explorer 可能稍后才完成持久化和界面更新。
    manager.add_item("C:\\Projects\\report.docx")?;

    // 固定文件夹到常用文件夹。
    manager.add_item("C:\\Projects")?;

    // --- 查询 ---
    // 分别查询两个分类中界面可见的项目。
    let recent = manager.recent_files()?;
    println!("最近文件（{}个）：", recent.len());
    for item in &recent {
        println!("  {}：{}", item.index(), item.path().display());
    }

    for item in manager.frequent_folders()? {
        println!(
            "常用文件夹序号 {} 已固定 {}：{}",
            item.index(),
            item.is_pinned(),
            item.path().display()
        );
    }

    // 先通知 Shell，再刷新匹配的 Quick Access/Home 视图。
    manager.refresh()?;

    // --- 删除 ---
    // 移除文件。它与 add_item 具有相同的最终一致性边界。
    manager.remove_item("C:\\Projects\\report.docx")?;

    Ok(())
}
```

## 系统要求与限制

- **操作系统**：Windows 10 或 Windows 11。
- **Rust**：1.85.0 或更高版本。
- **查询语义**：查询 API 返回根据持久化 DestList 数据计算出的 rule-based 结果。相关规则来自对 Shell 查询行为的逆向，匹配已观察到的过滤、排序、去重和结果数量限制，无需调用实时 Shell 查询。
- **UI 一致性**：已打开的 Explorer 视图可能在 UI 缓存刷新前与持久化的 rule-based 结果短暂不同。Explorer 也可能在不同 Windows 版本上异步重建状态。
- **修改成功语义**：`add_item` 或 `remove_item` 返回 `Ok(())`，表示选定的 Shell 修改调用成功返回；不保证 DestList 持久化、后续查询与已打开的 Explorer 视图已经立即同步。
- **超时语义**：超时限制的是调用方等待结果的时间，而不是底层 Shell 或 COM 调用的实际运行时间。超时后的最终状态未知，底层操作仍可能稍后完成。库不会自动重试修改操作；再次修改前应先检查状态。若 STA worker 已达并发上限，新操作会在启动前以 `WincentError::WorkerSaturated` 拒绝；若该错误出现在修改后的验证阶段，则修改可能已经执行，结果需要通过后续查询确认。
- **自动删除分流**：`remove_item(path)` 自动识别文件和目录。Recent file 使用原生 `remove` Shell verb，未固定 Frequent Folder 使用 `removefromhome`，已固定 Frequent Folder 使用 `unpinfromhome`。
- **直接新增**：`DestListManager` 将相对路径转为绝对路径。盘根、UNC 共享根及其直属文件在提交前返回 `InvalidPath`。后端文件缺失时查询返回空，直写返回 `DestListMissingBackingFile`；已有的空 CFB 可初始化，损坏的 CFB 不会被自动覆盖。
- **直接写入失败**：只有单个 CFB 的替换是原子的。`DestListPostCommit.progress` 分别报告 Recent 与 Frequent 的状态：`NotCommitted`（未提交）、`Committed`（已到达提交点，验证或快捷方式处理失败）、`Complete`（本分类已完成）。例如，父目录记录写入失败时，文件和两条快捷方式可能已经存在，重试前应先核对。清空 `All` 按 Recent、Frequent 顺序执行，遇错停止；`PartialClear` 的标志反映分类清空进度，链接清理失败也可能两项均为 `true`。
- **清空行为**：`clear(...)` 成功清空后会刷新 Explorer。`QuickAccess::All` 同时清空两个分类。如果清空成功但随后的刷新失败，调用会返回 `WincentError::PostClearRefresh`；此时破坏性清理已经完成。清空 Frequent Folders 会移除用户创建的项目（包括用户固定项）；Windows 可能重建系统默认固定项。
- **开始菜单推荐项目可见性**：`VisibilityTarget::StartRecommended` 通过当前用户的 `Explorer\Advanced\Start_TrackDocs` 值控制 Windows 11 开始菜单中的最近使用文件。该值在 Windows 10 上也可以读写，但目前未观察到可见的开始菜单推荐效果；该区域目前仅在 Windows 11 上有实际意义。在部分 Windows 11 版本上，隐藏开始菜单推荐项目也可能让文件资源管理器中的最近文件不可见；如果单独设置 `ShowRecent` 无法恢复可见性，请先显示开始菜单推荐项目。
- **可见性写入**：`set_visible(target, bool)` 每次只写入一个当前用户的注册表值；成功不保证界面立即变化。`is_visible(target)` 读取配置值，而非当前界面状态。

## 贡献指南

1. Fork 本仓库
2. 创建功能分支 (`git checkout -b wincent/amazing-feature`)
3. 提交更改 (`git commit -m 'feat: 添加某个很棒的功能'`)
4. 推送到分支 (`git push origin wincent/amazing-feature`)
5. 开启一个 Pull Request

### 开发环境设置

```bash
# 克隆仓库
git clone https://github.com/Hellager/wincent-rs.git
cd wincent-rs

# 构建并运行单元测试（无需 Explorer 桌面会话）
cargo build
cargo test

# 真实 Windows / Explorer 测试只通过受保护的 VM runner 执行
pwsh -File tests/vm/run_vm_suite.ps1 -Suite smoke

# 修改 DestList 写入或解析逻辑后，对比 Win10 原生操作和直接写入
pwsh -File tests/vm/run_vm_suite.ps1 -Suite parity -Profile win10-22h2 -IncludeDestListUnitTests
```

对比用例、预期差异和证据文件见 [VM 测试说明](tests/vm/README.cn.md)。

## 免责声明

本库与系统级快速访问功能进行交互。在进行重要更改之前，请确保您具有适当的权限并创建备份。

## 支持

如果您遇到任何问题或有疑问，请在 GitHub 仓库上提出 issue。

## 致谢

- [Castorix31](https://learn.microsoft.com/en-us/answers/questions/1087928/how-to-get-recent-docs-list-and-delete-some-of-the)
- [Yohan Ney](https://stackoverflow.com/questions/30051634/is-it-possible-programmatically-add-folders-to-the-windows-10-quick-access-panel)
- [libyal](https://github.com/libyal/dtformats/blob/main/documentation/Jump%20lists%20format.asciidoc)
- [Eric Zimmerman](https://github.com/EricZimmerman/JumpList)
- [kacos2000](https://github.com/kacos2000/Jumplist-Browser)
- [Grant Funtila](https://www.ninjaone.com/blog/clear-the-recommended-section-in-the-start-menu-in-windows-11/)

## 许可证

基于 MIT 许可证分发。更多信息请参见 `LICENSE` 文件。

## 作者

由 [@Hellager](https://github.com/Hellager) 用 🦀 开发

[img_doc]: https://img.shields.io/badge/doc-latest-orange
[doc]: https://docs.rs/wincent/latest/wincent/
