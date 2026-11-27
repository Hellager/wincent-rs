use std::env;
use std::fs;
use std::io::{self, Write};
use std::path::Path;
use std::thread;
use std::time::Duration;

use wincent::destlist::{DestListEditSession, DestListEntry, DestListItemUpdate, DestListManager};
use wincent::error::WincentError;
use wincent::{QuickAccess, WincentResult};

fn main() {
    let args: Vec<String> = env::args().skip(1).collect();
    let result = if args.is_empty() {
        interactive_loop()
    } else {
        run(args)
    };

    if let Err(error) = result {
        print_error(&error);
        std::process::exit(1);
    }
}

fn interactive_loop() -> WincentResult<()> {
    println!("wincent advanced DestList example CLI");
    println!("Type `help` to list commands, `exit` or `quit` to leave.");

    loop {
        print!("destlist> ");
        io::stdout().flush().map_err(WincentError::Io)?;

        let mut line = String::new();
        let bytes = io::stdin().read_line(&mut line).map_err(WincentError::Io)?;
        if bytes == 0 {
            println!();
            return Ok(());
        }

        let line = line.trim();
        if line.is_empty() {
            continue;
        }
        if matches!(line, "exit" | "quit") {
            return Ok(());
        }

        let args = match split_command_line(line) {
            Ok(args) => args,
            Err(error) => {
                print_error(&error);
                continue;
            }
        };

        if args.is_empty() {
            continue;
        }

        if let Err(error) = run(args) {
            print_error(&error);
        }
    }
}

fn run(args: Vec<String>) -> WincentResult<()> {
    let Some(command) = args.first().map(String::as_str) else {
        print_help();
        return Ok(());
    };
    if matches!(command, "help" | "--help" | "-h") {
        print_help();
        return Ok(());
    }
    if command == "clear" {
        if args.len() != 1 {
            return usage_error();
        }
        return clear_screen();
    }

    let manager = DestListManager::new();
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
        "contains-path" | "contains-keyword" | "find" => {
            require_len(&args, 3)?;
            let category = parse_query_category(&args[1])?;
            match command {
                "contains-path" => println!("{}", manager.contains_path(&args[2], category)?),
                "contains-keyword" => {
                    println!("{}", manager.contains_keyword(&args[2], category)?);
                }
                "find" => print_entries(&manager.find_items_containing(&args[2], category)?),
                _ => unreachable!("query command already matched"),
            }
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

fn split_command_line(line: &str) -> WincentResult<Vec<String>> {
    let mut args = Vec::new();
    let mut current = String::new();
    let mut quote = None;

    for ch in line.chars() {
        match (quote, ch) {
            (Some(q), c) if c == q => quote = None,
            (Some(_), c) => current.push(c),
            (None, '"' | '\'') => quote = Some(ch),
            (None, c) if c.is_whitespace() => {
                if !current.is_empty() {
                    args.push(std::mem::take(&mut current));
                }
            }
            (None, c) => current.push(c),
        }
    }

    if let Some(q) = quote {
        return Err(WincentError::InvalidArgument(format!(
            "unterminated quote: {q}"
        )));
    }

    if !current.is_empty() {
        args.push(current);
    }

    Ok(args)
}

fn print_error(error: &WincentError) {
    eprintln!("error: {error}");
}

fn clear_screen() -> WincentResult<()> {
    print!("\x1b[2J\x1b[H");
    io::stdout().flush().map_err(WincentError::Io)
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
                "count" => update.with_access_count(parse_u32(value, name)?),
                "hide" => update.with_reserved_78(parse_u32(value, name)?),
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

fn parse_query_category(value: &str) -> WincentResult<QuickAccess> {
    if value == "all" {
        Ok(QuickAccess::All)
    } else {
        parse_category(value)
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
        "id={} score={} pin_status={} rank={} count={} hide={:?} path={}",
        entry.entry_id(),
        entry.score(),
        entry.pin_status(),
        entry.rank(),
        entry.count(),
        entry.hide(),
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

fn print_help() {
    println!(
        r#"wincent advanced DestList example

Usage:
  cargo run --example advanced
  cargo run --example advanced -- <command> [args]
  cargo run --example advanced -- --help

Interactive:
  help
  clear
    clears the terminal screen; use empty to remove DestList entries.
  exit
  quit

DestListManager (recent = files, frequent = folders):
  items <recent|frequent>
    prints all raw DestList entries.
  ui <recent|frequent>
    prints entries selected by the Explorer UI rules; open views may need a refresh.
  contains-path <recent|frequent|all> <path>
    checks exact path membership among raw DestList entries.
  contains-keyword <recent|frequent|all> <keyword>
    checks for a case-insensitive substring in raw entries.
  find <recent|frequent|all> <keyword>
    prints matching raw DestList entries.
  add <recent|frequent> <path>
  remove <recent|frequent> <path>
  update <recent|frequent> <path> <name=value> [name=value ...]
    fields: score, pin_status, rank, count, hide
  empty <recent|frequent>
    removes all entries in the selected list, including pinned folders.
  edit <recent|frequent> <script-path> [--commit]
    stages script operations, validates and previews raw/UI entries.
    Without --commit, discards the staged changes.

Edit script (one operation per line; blank lines and # comments are ignored):
  add|<path>
  remove|<path>
  update|<path>|<name=value>[|<name=value> ...]
  empty
  sleep|<seconds>

Writes modify Explorer's DestList backing file and Recent shortcuts.
Only Windows 10 DestList v4 is writable; v6 is read-only.
"#
    );
}

fn usage_error<T>() -> WincentResult<T> {
    Err(WincentError::InvalidArgument(
        "usage: advanced <items|ui|contains-path|contains-keyword|find|add|remove|update|empty|edit|clear> ... (see --help)"
            .to_string(),
    ))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn clear_accepts_no_arguments() {
        assert!(run(vec!["clear".to_string()]).is_ok());
        assert!(run(vec!["clear".to_string(), "recent".to_string()]).is_err());
    }

    #[test]
    fn split_command_line_preserves_quoted_windows_paths() {
        let args = split_command_line(r#"add recent "D:\Temp\my files\report.txt""#)
            .expect("valid command line");
        assert_eq!(args, vec!["add", "recent", r"D:\Temp\my files\report.txt"]);
    }

    #[test]
    fn split_command_line_preserves_trailing_backslash() {
        let args =
            split_command_line(r#"add frequent "D:\Temp\my folder\""#).expect("valid command line");
        assert_eq!(args, vec!["add", "frequent", r"D:\Temp\my folder\"]);
    }

    #[test]
    fn split_command_line_rejects_unterminated_quote() {
        let error = split_command_line(r#"edit recent "D:\Temp"#).expect_err("unclosed quote");
        assert!(matches!(error, WincentError::InvalidArgument(_)));
    }

    #[test]
    fn query_categories_support_all_without_enabling_all_for_writes() {
        assert_eq!(
            parse_query_category("recent").unwrap(),
            QuickAccess::RecentFiles
        );
        assert_eq!(
            parse_query_category("frequent").unwrap(),
            QuickAccess::FrequentFolders
        );
        assert_eq!(parse_query_category("all").unwrap(), QuickAccess::All);
        assert!(parse_category("all").is_err());
    }

    #[test]
    fn queries_reject_missing_or_invalid_categories_before_reading() {
        for command in ["contains-path", "contains-keyword", "find"] {
            assert!(run(vec![command.into(), "recent".into()]).is_err());
            assert!(run(vec![command.into(), "invalid".into(), "needle".into()]).is_err());
        }
    }
}
