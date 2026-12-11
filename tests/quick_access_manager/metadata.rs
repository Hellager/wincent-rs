//! Real backing-file integrity checks, executed inside the guarded VM suite.

use crate::WincentResult;
use crate::destlist::DestListManager;
use std::path::Path;

pub(super) fn verify(path: &Path) -> WincentResult<()> {
    let parsed = DestListManager::parse_file(path)?;
    let cfb = parsed.cfb_info();
    let streams: Vec<_> = cfb
        .directory_entries()
        .iter()
        .filter(|entry| entry.object_type() == 2)
        .collect();
    assert_eq!(
        parsed.dest_list().declared_entry_count(),
        parsed.dest_list().entries().len(),
        "every declared DestList entry must be parsed: {}",
        path.display()
    );
    assert_eq!(
        streams.len(),
        cfb.streams().len(),
        "every CFB stream directory entry must be fully read"
    );
    for entry in streams {
        let stream = cfb
            .stream_at(entry.path())
            .expect("directory stream was not captured");
        assert_eq!(
            entry.stream_size(),
            stream.len() as u64,
            "captured stream length differs from directory metadata"
        );
    }
    Ok(())
}
