//! Stateful workbook session management.
//!
//! Opening a workbook into the session cache lets subsequent read/edit calls operate in
//! memory without re-parsing or re-writing the zip archive on every call.

use ferroxl::LoadOptions;
use serde_json::json;

use super::Handled;
use crate::tools::Args;
use crate::workspace::Workspace;

/// Open a workbook into the in-memory session cache.
pub fn open_session(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let opened = workspace.open_session(&path, LoadOptions::default())?;
    let summary = if opened {
        format!("opened session for {path}")
    } else {
        format!("session for {path} is already open")
    };
    Ok((summary, json!({ "path": path, "newly_opened": opened })))
}

/// Flush a session workbook to disk, optionally recalculating formulas and/or closing the session.
pub fn save_session(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let close = args.opt_bool("close", false);
    let recalculate = args.opt_bool("recalculate", false);
    let (was_dirty, recalc_counts) = workspace.save_session(&path, close, recalculate)?;
    let state = if close { "saved and closed" } else { "saved" };
    let mut payload = json!({ "path": path, "was_dirty": was_dirty, "closed": close });
    let summary = if let Some((computed, unresolved)) = recalc_counts {
        if let Some(obj) = payload.as_object_mut() {
            obj.insert("computed_count".to_string(), json!(computed));
            obj.insert("unresolved_count".to_string(), json!(unresolved));
        }
        format!(
            "{state} session {path} (recalculated: {computed} computed, {unresolved} unresolved)"
        )
    } else {
        format!("{state} session {path}")
    };
    Ok((summary, payload))
}

/// Close a session workbook without saving.
pub fn close_session(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let discard = args.opt_bool("discard", false);
    let was_dirty = workspace.close_session(&path, discard)?;
    let summary = if was_dirty {
        format!("closed session {path} (unsaved changes discarded)")
    } else {
        format!("closed session {path}")
    };
    Ok((summary, json!({ "path": path, "discarded": was_dirty })))
}

/// List all open session workbooks and whether each has unsaved edits.
pub fn list_sessions(workspace: &Workspace, args: &Args) -> Handled {
    let dirty_only = args.opt_bool("dirty_only", false);
    let sessions: Vec<_> = workspace
        .list_sessions()
        .into_iter()
        .filter(|(_, dirty)| !dirty_only || *dirty)
        .collect();
    let entries: Vec<_> = sessions
        .iter()
        .map(|(path, dirty)| json!({ "path": path, "dirty": dirty }))
        .collect();
    let count = sessions.len();
    let summary = format!("{count} open session{}", if count == 1 { "" } else { "s" });
    Ok((summary, json!({ "count": count, "sessions": entries })))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::handlers::edit;
    use crate::testing;
    use serde_json::json;

    #[test]
    fn session_caches_edits_until_save() {
        let workspace = testing::workspace();
        let open_args = Args::new(&json!({ "path": "report.xlsx" }));
        let (_, opened) = open_session(&workspace, &open_args).unwrap();
        assert_eq!(opened["newly_opened"], json!(true));

        let set_args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
            "cell": "Z1",
            "value": 999,
        }));
        edit::set_cell(&workspace, &set_args).unwrap();

        let (_, listed) = list_sessions(&workspace, &Args::new(&json!({}))).unwrap();
        assert_eq!(listed["count"], json!(1));
        assert_eq!(listed["sessions"][0]["dirty"], json!(true));

        // Refuses to close dirty session without discard: true.
        assert!(close_session(&workspace, &Args::new(&json!({ "path": "report.xlsx" }))).is_err());

        // Saving flushes to disk and closes when requested.
        let save_args = Args::new(&json!({ "path": "report.xlsx", "close": true }));
        let (_, saved) = save_session(&workspace, &save_args).unwrap();
        assert_eq!(saved["was_dirty"], json!(true));
        assert_eq!(saved["closed"], json!(true));

        let reloaded = workspace
            .load("report.xlsx", LoadOptions::default())
            .unwrap();
        let idx = reloaded.get_index("Numbers").unwrap();
        assert_eq!(
            reloaded.worksheets[idx].cell_value("Z1"),
            Some(ferroxl::CellValue::Number(999.0))
        );
    }
}
