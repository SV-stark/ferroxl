//! Filesystem access for the tool handlers.
//!
//! Every path an agent supplies is resolved against a single root — the `--root` flag, or
//! `FERROXL_ROOT`, or the process working directory. A path that escapes the root is
//! refused. This is not a security sandbox, but it does stop a mistyped `../` from
//! reaching somewhere the user never meant, and it gives the tools a documented boundary
//! an agent can reason about.

use std::collections::BTreeMap;
use std::path::{Component, Path, PathBuf};
use std::sync::{Arc, Mutex};

use ferroxl::{LoadOptions, Workbook};

#[derive(Debug)]
struct SessionEntry {
    workbook: Workbook,
    dirty: bool,
}

/// A rooted view of the filesystem, with the helpers the tools need.
#[derive(Debug, Clone)]
pub struct Workspace {
    root: PathBuf,
    sessions: Arc<Mutex<BTreeMap<PathBuf, SessionEntry>>>,
    auto_session: bool,
    compact_tools: bool,
}

impl Workspace {
    /// Create a workspace rooted at `root`, making the directory if it does not exist.
    pub fn new(root: impl Into<PathBuf>) -> std::io::Result<Self> {
        let root = root.into();
        std::fs::create_dir_all(&root)?;
        Ok(Workspace {
            root: normalise(&root),
            sessions: Arc::new(Mutex::new(BTreeMap::new())),
            auto_session: false,
            compact_tools: false,
        })
    }

    /// Enable or disable automatic session caching on load/save.
    pub fn with_auto_session(mut self, enabled: bool) -> Self {
        self.auto_session = enabled;
        self
    }

    /// Whether automatic session caching is enabled.
    pub fn auto_session(&self) -> bool {
        self.auto_session
    }

    /// Enable or disable compact meta-tool discovery in `tools/list`.
    pub fn with_compact_tools(mut self, enabled: bool) -> Self {
        self.compact_tools = enabled;
        self
    }

    /// Whether compact meta-tool discovery is enabled.
    pub fn compact_tools(&self) -> bool {
        self.compact_tools
    }

    /// The directory every path is resolved against.
    pub fn root(&self) -> &Path {
        &self.root
    }

    /// Resolve a user-supplied path, refusing anything that leaves the root.
    pub fn resolve(&self, path: &str) -> Result<PathBuf, String> {
        if path.trim().is_empty() {
            return Err("path must not be empty".to_string());
        }
        let candidate = Path::new(path);
        let joined = if candidate.is_absolute() {
            candidate.to_path_buf()
        } else {
            self.root.join(candidate)
        };
        let normalised = normalise(&joined);
        if normalised == self.root || normalised.starts_with(&self.root) {
            Ok(normalised)
        } else {
            Err(format!(
                "path {path:?} is outside the workspace root {}",
                self.root.display()
            ))
        }
    }

    /// Resolve a path and check the suffix is one Excel understands.
    pub fn resolve_spreadsheet(&self, path: &str) -> Result<PathBuf, String> {
        let resolved = self.resolve(path)?;
        let extension = resolved
            .extension()
            .map(|e| e.to_string_lossy().to_ascii_lowercase())
            .unwrap_or_default();
        if !matches!(extension.as_str(), "xlsx" | "xlsm" | "xltx" | "xltm") {
            return Err(format!(
                "{path:?} must end in .xlsx or .xlsm, not {extension:?}"
            ));
        }
        Ok(resolved)
    }

    /// Read a workbook from the session cache if open, otherwise from disk.
    pub fn load(&self, path: &str, options: LoadOptions) -> Result<Workbook, String> {
        let resolved = self.resolve_spreadsheet(path)?;
        if let Ok(sessions) = self.sessions.lock() {
            if let Some(entry) = sessions.get(&resolved) {
                return Ok(entry.workbook.clone());
            }
        }
        if !resolved.exists() {
            return Err(format!("no such workbook: {path}"));
        }
        let workbook = ferroxl::load_workbook(&resolved, options)
            .map_err(|e| format!("could not read {path}: {e}"))?;
        if self.auto_session {
            if let Ok(mut sessions) = self.sessions.lock() {
                sessions.insert(
                    resolved,
                    SessionEntry {
                        workbook: workbook.clone(),
                        dirty: false,
                    },
                );
            }
        }
        Ok(workbook)
    }

    /// Write a workbook into the session cache if open (or in auto-session mode),
    /// otherwise flush directly to disk.
    pub fn save(&self, workbook: Workbook, path: &str) -> Result<(), String> {
        let resolved = self.resolve_spreadsheet(path)?;
        if let Ok(mut sessions) = self.sessions.lock() {
            if self.auto_session || sessions.contains_key(&resolved) {
                sessions.insert(
                    resolved,
                    SessionEntry {
                        workbook,
                        dirty: true,
                    },
                );
                return Ok(());
            }
        }
        self.write_to_disk(workbook, &resolved, path)
    }

    /// Explicitly open a workbook into the in-memory session cache.
    pub fn open_session(&self, path: &str, options: LoadOptions) -> Result<bool, String> {
        let resolved = self.resolve_spreadsheet(path)?;
        if let Ok(sessions) = self.sessions.lock() {
            if sessions.contains_key(&resolved) {
                return Ok(false);
            }
        }
        if !resolved.exists() {
            return Err(format!("no such workbook: {path}"));
        }
        let workbook = ferroxl::load_workbook(&resolved, options)
            .map_err(|e| format!("could not read {path}: {e}"))?;
        let mut sessions = self
            .sessions
            .lock()
            .map_err(|_| "session cache lock poisoned".to_string())?;
        sessions.insert(
            resolved,
            SessionEntry {
                workbook,
                dirty: false,
            },
        );
        Ok(true)
    }

    /// Flush a cached session workbook to disk, optionally recalculating formulas and/or
    /// removing it from memory.
    pub fn save_session(
        &self,
        path: &str,
        close: bool,
        recalculate: bool,
    ) -> Result<(bool, Option<(usize, usize)>), String> {
        let resolved = self.resolve_spreadsheet(path)?;
        let (mut workbook, was_dirty) = {
            let mut sessions = self
                .sessions
                .lock()
                .map_err(|_| "session cache lock poisoned".to_string())?;
            let entry = sessions
                .get_mut(&resolved)
                .ok_or_else(|| format!("no open session for {path}"))?;
            let wb = entry.workbook.clone();
            let was_dirty = entry.dirty;
            (wb, was_dirty)
        };
        let recalc_counts = if recalculate {
            let report = workbook.recalculate();
            Some((report.computed_count(), report.unresolved.len()))
        } else {
            None
        };
        self.write_to_disk(workbook.clone(), &resolved, path)?;
        let mut sessions = self
            .sessions
            .lock()
            .map_err(|_| "session cache lock poisoned".to_string())?;
        if close {
            sessions.remove(&resolved);
        } else if let Some(entry) = sessions.get_mut(&resolved) {
            if recalculate {
                entry.workbook = workbook;
            }
            entry.dirty = false;
        }
        Ok((was_dirty, recalc_counts))
    }

    /// Close a cached session workbook without writing. Refuses if dirty unless `discard`.
    pub fn close_session(&self, path: &str, discard: bool) -> Result<bool, String> {
        let resolved = self.resolve_spreadsheet(path)?;
        let mut sessions = self
            .sessions
            .lock()
            .map_err(|_| "session cache lock poisoned".to_string())?;
        let entry = sessions
            .get(&resolved)
            .ok_or_else(|| format!("no open session for {path}"))?;
        if entry.dirty && !discard {
            return Err(format!(
                "session {path} has unsaved changes; call save_session first or pass discard: true"
            ));
        }
        let was_dirty = entry.dirty;
        sessions.remove(&resolved);
        Ok(was_dirty)
    }

    /// Return `(relative_path, dirty)` for every open session workbook.
    pub fn list_sessions(&self) -> Vec<(String, bool)> {
        let Ok(sessions) = self.sessions.lock() else {
            return Vec::new();
        };
        sessions
            .iter()
            .map(|(path, entry)| {
                let display = path
                    .strip_prefix(&self.root)
                    .unwrap_or(path)
                    .to_string_lossy()
                    .replace('\\', "/");
                (display, entry.dirty)
            })
            .collect()
    }

    /// Flush all dirty session workbooks to disk (used on clean server shutdown).
    pub fn flush_all_sessions(&self) -> Result<usize, String> {
        let dirty: Vec<(PathBuf, Workbook)> = {
            let sessions = self
                .sessions
                .lock()
                .map_err(|_| "session cache lock poisoned".to_string())?;
            sessions
                .iter()
                .filter(|(_, entry)| entry.dirty)
                .map(|(path, entry)| (path.clone(), entry.workbook.clone()))
                .collect()
        };
        let count = dirty.len();
        for (resolved, workbook) in dirty {
            let display = resolved.to_string_lossy();
            self.write_to_disk(workbook, &resolved, &display)?;
            if let Ok(mut sessions) = self.sessions.lock() {
                if let Some(entry) = sessions.get_mut(&resolved) {
                    entry.dirty = false;
                }
            }
        }
        Ok(count)
    }

    fn write_to_disk(
        &self,
        workbook: Workbook,
        resolved: &Path,
        label: &str,
    ) -> Result<(), String> {
        if let Some(parent) = resolved.parent() {
            std::fs::create_dir_all(parent)
                .map_err(|e| format!("could not create {}: {e}", parent.display()))?;
        }
        workbook
            .save(resolved)
            .map_err(|e| format!("could not write {label}: {e}"))
    }

    /// Read a non-spreadsheet file, such as an image to embed.
    pub fn read_asset(&self, path: &str, limit: usize) -> Result<Vec<u8>, String> {
        let resolved = self.resolve(path)?;
        let data = std::fs::read(&resolved).map_err(|e| format!("could not read {path}: {e}"))?;
        if data.len() > limit {
            return Err(format!(
                "{path} is {} bytes, over the {limit}-byte limit",
                data.len()
            ));
        }
        Ok(data)
    }
}

/// Resolve `.` and `..` lexically, without touching the filesystem.
///
/// `canonicalize` would be simpler but it fails for paths that do not exist yet, and most
/// of the paths an agent hands over are about to be created.
fn normalise(path: &Path) -> PathBuf {
    let mut out = PathBuf::new();
    for component in path.components() {
        match component {
            Component::CurDir => {}
            Component::ParentDir => {
                // A leading `..` on a relative path has nowhere to go, so it is kept.
                if !out.pop() {
                    out.push("..");
                }
            }
            other => out.push(other.as_os_str()),
        }
    }
    if out.as_os_str().is_empty() {
        out.push(".");
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    fn workspace() -> Workspace {
        crate::testing::empty_workspace("workspace")
    }

    #[test]
    fn relative_paths_land_inside_the_root() {
        let workspace = workspace();
        let resolved = workspace.resolve("book.xlsx").unwrap();
        assert!(resolved.starts_with(workspace.root()));
        assert!(resolved.ends_with("book.xlsx"));
    }

    #[test]
    fn dot_segments_are_resolved_away() {
        let workspace = workspace();
        let resolved = workspace.resolve("nested/../book.xlsx").unwrap();
        assert_eq!(resolved.file_name().unwrap(), "book.xlsx");
    }

    #[test]
    fn escaping_the_root_is_refused() {
        let workspace = workspace();
        assert!(workspace.resolve("../escape.xlsx").is_err());
        assert!(workspace.resolve("a/../../escape.xlsx").is_err());
    }

    #[test]
    fn an_empty_path_is_refused() {
        assert!(workspace().resolve("   ").is_err());
    }

    #[test]
    fn only_spreadsheet_extensions_are_accepted() {
        let workspace = workspace();
        assert!(workspace.resolve_spreadsheet("book.xlsx").is_ok());
        assert!(workspace.resolve_spreadsheet("macro.xlsm").is_ok());
        assert!(workspace.resolve_spreadsheet("notes.txt").is_err());
        assert!(workspace.resolve_spreadsheet("noextension").is_err());
    }

    #[test]
    fn missing_workbooks_are_reported_by_name() {
        let workspace = workspace();
        let error = workspace
            .load("absent.xlsx", LoadOptions::default())
            .unwrap_err();
        assert!(error.contains("absent.xlsx"), "{error}");
    }

    #[test]
    fn a_workbook_round_trips_through_the_workspace() {
        let workspace = workspace();
        let mut workbook = Workbook::new();
        workbook.worksheets[0]
            .set("A1", ferroxl::CellValue::text("hi"))
            .unwrap();
        workspace.save(workbook, "round-trip.xlsx").unwrap();
        let reloaded = workspace
            .load("round-trip.xlsx", LoadOptions::default())
            .unwrap();
        assert_eq!(
            reloaded.worksheets[0].cell_value("A1"),
            Some(ferroxl::CellValue::text("hi"))
        );
    }

    #[test]
    fn oversized_assets_are_refused() {
        let workspace = workspace();
        workspace
            .save(Workbook::new(), "asset-holder.xlsx")
            .unwrap();
        let error = workspace.read_asset("asset-holder.xlsx", 4).unwrap_err();
        assert!(error.contains("limit"), "{error}");
    }
}
