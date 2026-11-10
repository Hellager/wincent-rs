use std::env;
use std::fs;
use std::path::Path;
use std::thread;
use std::time::Duration;

use wincent::destlist::{DestListEditSession, DestListEntry, DestListItemUpdate, DestListManager};
use wincent::error::WincentError;
use wincent::{QuickAccess, WincentResult};

fn main() {
    if let Err(error) = run(env::args().skip(1).collect()) {
        eprintln!("error: {error}");
        std::process::exit(1);
    }
}

fn run(args: Vec<String>) -> WincentResult<()> {
    let manager = DestListManager::new();
    let Some(command) = args.first().map(String::as_str) else {
        return usage_error();
    };

    match command {
        "items" | "ui" => {
            require_len(&args, 2)?;
            let category = parse_category(&args[1])?;
            let entries = if command == "items" {
                manager.items(category)?
            } else {
                manager.ui_items(category)?
            };
            print_entries(&entries);
        }
        "add" => {
            require_len(&args, 3)?;
            print_entry(&manager.add_item(&args[2], parse_category(&args[1])?)?);
        }
        "remove" => {
            require_len(&args, 3)?;
            print_entry(&manager.remove_item(&args[2], parse_category(&args[1])?)?);
        }
        "update" => {
            require_len(&args, 4)?;
            let update = parse_update(&args[3..])?;
            print_entry(&manager.update_item(&args[2], parse_category(&args[1])?, update)?);
        }
        "empty" => {
            require_len(&args, 2)?;
            let removed = manager.empty_items(parse_category(&args[1])?)?;
            println!("removed={}", removed.len());
        }
        "edit" => {
            require_len(&args, 3)?;
            let commit = args.iter().any(|arg| arg == "--commit");
            run_edit_script(
                manager.edit(parse_category(&args[1])?)?,
                Path::new(&args[2]),
                commit,
            )?;
        }
        _ => return usage_error(),
    }
    Ok(())
}

fn run_edit_script(
    mut edit: DestListEditSession,
    script_path: &Path,
    commit: bool,
) -> WincentResult<()> {
    let script = fs::read_to_string(script_path).map_err(WincentError::Io)?;
    for (index, raw_line) in script.lines().enumerate() {
        let line = raw_line.trim();
        if line.is_empty() || line.starts_with('#') {
            continue;
        }
        let parts: Vec<_> = line.split('|').map(str::trim).collect();
        match parts.as_slice() {
            ["add", path] => {
                edit.add_item(path)?;
            }
            ["remove", path] => {
                edit.remove_item(path)?;
            }
            ["empty"] => {
                edit.empty_items()?;
            }
            ["sleep", seconds] => {
                let seconds = parse_u64(seconds, "sleep seconds")?;
                println!("sleeping={seconds}");
                thread::sleep(Duration::from_secs(seconds));
            }
            ["update", path, fields @ ..] if !fields.is_empty() => {
                edit.update_item(path, parse_update_strs(fields)?)?;
            }
            _ => {
                return Err(WincentError::InvalidArgument(format!(
                    "invalid edit script line {}: {line}",
                    index + 1
                )));
            }
        }
        println!("staged_after_line_{}={}", index + 1, edit.items()?.len());
    }

    edit.validate()?;
    let items = edit.items()?;
    let ui_items = edit.ui_items()?;
    println!("preview_raw={}", items.len());
    println!("preview_ui={}", ui_items.len());
    print_entries(&items);

    if commit {
        let result = edit.commit()?;
        println!("committed_raw={}", result.items().len());
        println!("committed_ui={}", result.ui_items().len());
    } else {
        edit.discard();
        println!("discarded=true");
    }
    Ok(())
}

fn parse_update(fields: &[String]) -> WincentResult<DestListItemUpdate> {
    parse_update_strs(&fields.iter().map(String::as_str).collect::<Vec<_>>())
}

fn parse_update_strs(fields: &[&str]) -> WincentResult<DestListItemUpdate> {
    let mut update = DestListItemUpdate::new();
    for field in fields {
        let (name, value) = field.split_once('=').ok_or_else(|| {
            WincentError::InvalidArgument(format!("update field must be name=value: {field}"))
        })?;
        update =
            match name {
                "score" => update.with_score(value.parse().map_err(|_| {
                    WincentError::InvalidArgument(format!("invalid score: {value}"))
                })?),
                "pin_status" => update.with_pin_status(parse_i32(value, name)?),
                "rank" => update.with_rank(parse_i32(value, name)?),
                "access_count" => update.with_access_count(parse_u32(value, name)?),
                "reserved_78" => update.with_reserved_78(parse_u32(value, name)?),
                _ => {
                    return Err(WincentError::InvalidArgument(format!(
                        "unknown update field: {name}"
                    )));
                }
            };
    }
    Ok(update)
}

fn parse_category(value: &str) -> WincentResult<QuickAccess> {
    match value {
        "recent" => Ok(QuickAccess::RecentFiles),
        "frequent" => Ok(QuickAccess::FrequentFolders),
        _ => Err(WincentError::InvalidArgument(format!(
            "unknown category: {value}"
        ))),
    }
}

fn print_entries(entries: &[DestListEntry]) {
    println!("count={}", entries.len());
    for entry in entries {
        print_entry(entry);
    }
}

fn print_entry(entry: &DestListEntry) {
    println!(
        "id={} score={} pin_status={} rank={} access_count={} reserved_78={:?} ordinary_candidate_hidden={:?} checksum_valid={} path={}",
        entry.entry_id(),
        entry.score(),
        entry.pin_status(),
        entry.recent_rank(),
        entry.access_count(),
        entry.reserved_78(),
        entry.ordinary_candidate_hidden(),
        entry.checksum_valid(),
        entry.path()
    );
}

fn require_len(args: &[String], minimum: usize) -> WincentResult<()> {
    if args.len() < minimum {
        usage_error()
    } else {
        Ok(())
    }
}

fn parse_i32(value: &str, name: &str) -> WincentResult<i32> {
    value
        .parse()
        .map_err(|_| WincentError::InvalidArgument(format!("invalid {name}: {value}")))
}

fn parse_u32(value: &str, name: &str) -> WincentResult<u32> {
    value
        .parse()
        .map_err(|_| WincentError::InvalidArgument(format!("invalid {name}: {value}")))
}

fn parse_u64(value: &str, name: &str) -> WincentResult<u64> {
    value
        .parse()
        .map_err(|_| WincentError::InvalidArgument(format!("invalid {name}: {value}")))
}

fn usage_error<T>() -> WincentResult<T> {
    Err(WincentError::InvalidArgument(
        "usage: destlist_manager <items|ui|add|remove|update|empty|edit> ...".to_string(),
    ))
}
