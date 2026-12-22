//! Tools that change a workbook's values and structure.

use ferroxl::{CellValue, NamedRange, Workbook};
use serde_json::{json, Value};

use super::{err, open_at_sheet, open_for_edit, Handled};
use crate::tools::Args;
use crate::values;
use crate::workspace::Workspace;

/// Create a new workbook.
pub fn create_workbook(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let resolved = workspace.resolve_spreadsheet(&path)?;
    if resolved.exists() && !args.opt_bool("overwrite", false) {
        return Err(format!(
            "{path} already exists; pass overwrite to replace it"
        ));
    }
    let requested: Vec<String> = match args.opt_array("sheets") {
        Some(items) => items
            .iter()
            .map(|item| match item.as_str() {
                Some(name) if !name.trim().is_empty() => Ok(name.to_string()),
                _ => Err("every entry in sheets must be a non-empty string".to_string()),
            })
            .collect::<Result<_, _>>()?,
        None => vec!["Sheet".to_string()],
    };
    let mut workbook = Workbook::new();
    // `Workbook::new` already made one sheet, so the first requested name renames it and
    // the rest are appended.
    for (position, name) in requested.iter().enumerate() {
        if position == 0 {
            workbook.worksheets[0].set_title(name, &[]).map_err(err)?;
        } else {
            workbook.create_sheet(Some(name)).map_err(err)?;
        }
    }
    let names = workbook.get_sheet_names();
    workspace.save(workbook, &path)?;
    let summary = format!("created {path} with {}", names.join(", "));
    Ok((summary, json!({ "path": path, "sheets": names })))
}

/// Append a sheet.
pub fn add_sheet(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let title = args.require_str("title")?;
    let (mut workbook, _) = open_for_edit(workspace, args)?;
    let index = match args.opt_usize("index") {
        Some(position) => workbook
            .create_sheet_at(Some(&title), Some(position))
            .map_err(err)?,
        None => workbook.create_sheet(Some(&title)).map_err(err)?,
    };
    workspace.save(workbook, &path)?;
    let summary = format!("added sheet {title:?} at position {index}");
    Ok((
        summary,
        json!({ "path": path, "name": title, "index": index }),
    ))
}

/// Delete a sheet.
pub fn remove_sheet(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let name = args.require_str("sheet")?;
    let (mut workbook, index) = open_for_edit(workspace, args)?;
    if workbook.worksheets.len() == 1 {
        return Err("a workbook must keep at least one sheet".to_string());
    }
    workbook.remove_sheet(index).map_err(err)?;
    let remaining = workbook.get_sheet_names();
    workspace.save(workbook, &path)?;
    let summary = format!("removed sheet {name:?}");
    Ok((summary, json!({ "path": path, "remaining": remaining })))
}

/// Rename a sheet.
pub fn rename_sheet(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let from = args.require_str("sheet")?;
    let to = args.require_str("title")?;
    let (mut workbook, index) = open_for_edit(workspace, args)?;
    // `set_title` checks the name against the other sheets, not the one being renamed.
    let others: Vec<String> = workbook
        .get_sheet_names()
        .into_iter()
        .filter(|name| *name != from)
        .collect();
    workbook.worksheets[index]
        .set_title(&to, &others)
        .map_err(err)?;
    // openpyxl appends a counter rather than refusing a duplicate, so the effective name
    // is read back rather than assumed.
    let name = workbook.worksheets[index].title().to_string();
    workspace.save(workbook, &path)?;
    let summary = format!("renamed {from:?} to {name:?}");
    Ok((summary, json!({ "path": path, "name": name })))
}

/// Add a data-bar conditional format.
pub fn add_data_bar(workspace: &Workspace, args: &Args) -> Handled {
    use ferroxl::formatting::Rule;
    let (mut workbook, _) = open_for_edit(workspace, args)?;
    let index = crate::handlers::sheet_index(&workbook, args)?;
    let range = args.require_str("range")?;
    let color = format!("FF{}", args.opt_str("color").unwrap_or("638EC6".into()));
    let start_type = args.opt_str("start_type").unwrap_or("min".into());
    let start_value = args.opt_str("start_value").unwrap_or("0".into());
    let end_type = args.opt_str("end_type").unwrap_or("max".into());
    let end_value = args.opt_str("end_value").unwrap_or("0".into());
    let show_value = args.opt_bool("show_value", true);

    let rule = Rule::data_bar(
        (start_type.as_str(), start_value.as_str()),
        (end_type.as_str(), end_value.as_str()),
        &color,
        Some(show_value),
        None,
        None,
    );
    let title = workbook.worksheets[index].title.clone();
    workbook.worksheets[index]
        .conditional_formatting
        .add(&range, rule);
    let path = args.require_str("path")?;
    workspace.save(workbook, &path)?;

    Ok((
        format!("Data bar over {range} in {title}, {start_type} to {end_type}, colour {color}"),
        json!({ "range": range, "color": color, "type": "dataBar" }),
    ))
}

/// Add an icon-set conditional format.
pub fn add_icon_set(workspace: &Workspace, args: &Args) -> Handled {
    use ferroxl::formatting::Rule;
    let (mut workbook, _) = open_for_edit(workspace, args)?;
    let index = crate::handlers::sheet_index(&workbook, args)?;
    let range = args.require_str("range")?;
    let style = args.opt_str("style").unwrap_or("3TrafficLights1".into());
    // Three thresholds, evenly spaced, which is what Excel writes for a three-icon set and
    // what openpyxl's `IconSetRule` produces from a three-element list.
    //
    // `percent` and `percentile` are the two ways to say "evenly spread through the range",
    // and they are not interchangeable: the first is a fraction of the total, the second a
    // fraction of the cell count. Picking the wrong one moves every threshold.
    let percent = args.opt_bool("percent", true);
    let kind = if percent { "percent" } else { "percentile" };
    let positions: Vec<(&str, &str)> = vec![(kind, "0"), (kind, "33"), (kind, "67")];
    let rule = Rule::icon_set(
        &style,
        &positions,
        Some(args.opt_bool("show_value", true)),
        Some(percent),
        Some(args.opt_bool("reverse", false)),
    );
    let title = workbook.worksheets[index].title.clone();
    workbook.worksheets[index]
        .conditional_formatting
        .add(&range, rule);
    let path = args.require_str("path")?;
    workspace.save(workbook, &path)?;

    Ok((
        format!("Icon set {style} over {range} in {title}"),
        json!({ "range": range, "style": style, "percent": percent }),
    ))
}

/// Define an Excel table over a range.
pub fn add_table(workspace: &Workspace, args: &Args) -> Handled {
    use ferroxl::worksheet::table::{Table, TableStyleInfo, TOTALS_ROW_FUNCTIONS};
    let (mut workbook, _) = open_for_edit(workspace, args)?;
    let index = crate::handlers::sheet_index(&workbook, args)?;
    let range = args.require_str("range")?;
    let name = args.require_str("name")?;
    let table = Table::new(&name, &range).map_err(|e| e.to_string())?;
    let mut table = table;
    if !args.opt_bool("header_row", true) {
        table.set_header_row(false);
    }
    let show_totals = args.opt_bool("show_totals", false)
        || args.opt_bool("totals_row", false)
        || args.opt_object("total_functions").is_some();
    if show_totals {
        table.set_totals_row(true);
    }
    let style = match args.opt_str("style") {
        Some(name) => TableStyleInfo::banded().with_name(name),
        None => TableStyleInfo::banded(),
    };
    table.style_info = style;

    // Read the columns back off the worksheet rather than off `table`, because the borrow of
    // `workbook` has to end before it can be saved.
    let columns = {
        workbook.worksheets[index]
            .add_table(table)
            .map_err(|e| e.to_string())?;

        if let Some(t_funcs) = args.opt_object("total_functions") {
            if let Some(tbl) = workbook.worksheets[index].table_mut(&name) {
                for (col_name, func_val) in t_funcs {
                    if let Some(func_str) = func_val.as_str() {
                        let func_str_lower = func_str.to_lowercase();
                        for col in &mut tbl.columns {
                            if col.name.eq_ignore_ascii_case(col_name) {
                                for known in TOTALS_ROW_FUNCTIONS {
                                    if known.eq_ignore_ascii_case(&func_str_lower) {
                                        col.totals_row_function = Some((*known).to_string());
                                        break;
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }

        // `column_names` borrows from the worksheet, so the names are copied out here. A
        // `Vec<&str>` would keep the whole workbook borrowed and the save below would not
        // compile -- which is the type system correctly saying the borrow outlives the sheet.
        workbook.worksheets[index]
            .table(&name)
            .map(|t| {
                t.column_names()
                    .into_iter()
                    .map(str::to_string)
                    .collect::<Vec<_>>()
            })
            .unwrap_or_default()
    };
    let path = args.require_str("path")?;
    workspace.save(workbook, &path)?;

    Ok((
        format!(
            "Table {name} over {range} with columns {}",
            columns.join(", ")
        ),
        json!({ "name": name, "range": range, "columns": columns, "totals_row": show_totals }),
    ))
}

/// Fill a range with a two-colour gradient.
pub fn set_gradient_fill(workspace: &Workspace, args: &Args) -> Handled {
    use ferroxl::styles::colors::Color;
    use ferroxl::styles::fills::Fill;
    let (mut workbook, _) = open_for_edit(workspace, args)?;
    let index = crate::handlers::sheet_index(&workbook, args)?;
    let range = args.require_str("range")?;
    let start = args.require_str("start_color")?;
    let end = args.require_str("end_color")?;
    let kind = match args
        .opt_str("direction")
        .unwrap_or("linear".into())
        .as_str()
    {
        "path" => Fill::path_gradient(&[Color::new(&start), Color::new(&end)]),
        _ => Fill::linear_gradient(&[Color::new(&start), Color::new(&end)]),
    };

    let bounds =
        ferroxl::worksheet::cell_range::CellRange::parse(&range).map_err(|e| e.to_string())?;
    let mut applied = 0usize;
    for row in bounds.min_row..=bounds.max_row {
        for column in bounds.min_col..=bounds.max_col {
            let coordinate = format!(
                "{}{row}",
                ferroxl::cell::utils::get_column_letter(column).map_err(|e| e.to_string())?
            );
            let mut style = workbook.worksheets[index].get_style(&coordinate);
            style.fill = kind.clone();
            workbook.worksheets[index]
                .set_style(&coordinate, style)
                .map_err(|e| e.to_string())?;
            applied += 1;
        }
    }
    let path = args.require_str("path")?;
    workspace.save(workbook, &path)?;

    Ok((
        format!("Gradient {start} to {end} over {range}, {applied} cells"),
        json!({ "range": range, "cells": applied, "start": start, "end": end }),
    ))
}

/// Merge a range.
pub fn merge_cells(workspace: &Workspace, args: &Args) -> Handled {
    change_range(workspace, args, Merge::Merge)
}

/// Unmerge a range.
pub fn unmerge_cells(workspace: &Workspace, args: &Args) -> Handled {
    change_range(workspace, args, Merge::Unmerge)
}

/// Freeze the panes at a cell, or unfreeze when no cell is given.
pub fn freeze_panes(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let (mut workbook, index) = open_for_edit(workspace, args)?;
    let requested = args.opt_str("cell");
    workbook.worksheets[index].set_freeze_panes(requested.as_deref().unwrap_or(""));
    let applied = workbook.worksheets[index].freeze_panes.clone();
    let name = workbook.worksheets[index].title().to_string();
    workspace.save(workbook, &path)?;
    let summary = match &applied {
        Some(cell) => format!("froze panes at {cell} on {name}"),
        None => format!("unfroze panes on {name}"),
    };
    Ok((
        summary,
        json!({ "path": path, "sheet": name, "cell": applied }),
    ))
}

/// Set or clear the autofilter.
pub fn set_auto_filter(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let (mut workbook, index) = open_for_edit(workspace, args)?;
    let range = args.opt_str("range");
    workbook.worksheets[index]
        .auto_filter
        .set_reference(&range.clone().unwrap_or_default());
    let applied = workbook.worksheets[index]
        .auto_filter
        .reference()
        .map(str::to_string);
    workspace.save(workbook, &path)?;
    let summary = match &applied {
        Some(range) => format!("autofilter set to {range}"),
        None => "autofilter cleared".to_string(),
    };
    Ok((summary, json!({ "path": path, "range": applied })))
}

/// Define a named range.
pub fn add_named_range(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let name = args.require_str("name")?;
    let sheet = args.require_str("sheet")?;
    let range = args.require_str("range")?;
    let (mut workbook, index) = open_at_sheet(workspace, args, &sheet)?;
    if workbook.get_named_range(&name).is_some() {
        return Err(format!("there is already a named range called {name:?}"));
    }
    let scope = match args.opt_str("scope") {
        Some(scope) => Some(
            workbook
                .get_index(&scope)
                .ok_or_else(|| format!("the scope sheet {scope:?} does not exist"))?,
        ),
        None => None,
    };
    // The sheet is passed separately, so a sheet qualifier on the range would be written
    // twice. openpyxl's `create_named_range` has the same shape and takes a bare range.
    let bare = range
        .rsplit_once('!')
        .map(|(_, tail)| tail)
        .unwrap_or(&range);
    workbook.add_named_range(NamedRange::new(
        name.clone(),
        vec![(index, bare.to_string())],
        scope,
    ));
    workspace.save(workbook, &path)?;
    let summary = format!("defined {name:?} as {sheet}!{bare}");
    Ok((
        summary,
        json!({ "path": path, "name": name, "sheet": sheet, "range": bare }),
    ))
}

/// Write one cell.
pub fn set_cell(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let cell = args.require_str("cell")?;
    // `raw` is used because the schema types this as anything, including an explicit null.
    let raw = args
        .raw("value")
        .ok_or_else(|| "value is required".to_string())?;
    let value = values::from_json(raw).map_err(|e| e.0)?;
    let (mut workbook, index) = open_for_edit(workspace, args)?;
    workbook.worksheets[index]
        .set(&cell, value.clone())
        .map_err(err)?;
    let name = workbook.worksheets[index].title().to_string();
    workspace.save(workbook, &path)?;
    let summary = format!("wrote {} to {name}!{cell}", values::to_display(&value));
    Ok((
        summary,
        json!({
            "path": path,
            "sheet": name,
            "cell": cell,
            "value": values::to_json(&value),
        }),
    ))
}

/// Write a block of values.
pub fn write_cells(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let start = args
        .opt_str("start")
        .or_else(|| args.opt_str("start_cell"))
        .ok_or_else(|| "start (or start_cell) is required".to_string())?;
    let rows = args
        .opt_array("rows")
        .or_else(|| args.opt_array("values"))
        .ok_or_else(|| "rows (or values) is required".to_string())?;
    let (mut workbook, index) = open_for_edit(workspace, args)?;

    let (start_column, start_row) = ferroxl::coordinate_from_string(&start).map_err(err)?;
    let start_column = ferroxl::column_index_from_string(&start_column).map_err(err)?;
    let mut written = 0usize;
    for (row_offset, row) in rows.iter().enumerate() {
        let cells = row
            .as_array()
            .ok_or_else(|| "every entry in rows must itself be an array".to_string())?;
        for (column_offset, raw) in cells.iter().enumerate() {
            let value = values::from_json(raw).map_err(|e| e.0)?;
            let letter =
                ferroxl::get_column_letter(start_column + column_offset as u32).map_err(err)?;
            let coordinate = format!("{letter}{}", start_row + row_offset as u32);
            workbook.worksheets[index]
                .set(&coordinate, value)
                .map_err(err)?;
            written += 1;
        }
    }
    let name = workbook.worksheets[index].title().to_string();
    workspace.save(workbook, &path)?;
    let summary = format!("wrote {written} cells from {start} on {name}");
    Ok((
        summary,
        json!({ "path": path, "sheet": name, "start": start, "cells_written": written }),
    ))
}

/// Write a 2D matrix of values starting at a top-left cell.
pub fn write_range(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let start = args
        .opt_str("start_cell")
        .or_else(|| args.opt_str("start"))
        .ok_or_else(|| "start_cell (or start) is required".to_string())?;
    let rows = args
        .opt_array("values")
        .or_else(|| args.opt_array("rows"))
        .ok_or_else(|| "values (or rows) is required".to_string())?;
    let (mut workbook, index) = open_for_edit(workspace, args)?;

    let (start_column, start_row) = ferroxl::coordinate_from_string(&start).map_err(err)?;
    let start_column = ferroxl::column_index_from_string(&start_column).map_err(err)?;
    let mut written = 0usize;
    for (row_offset, row) in rows.iter().enumerate() {
        let cells = row
            .as_array()
            .ok_or_else(|| "every entry in values/rows must itself be an array".to_string())?;
        for (column_offset, raw) in cells.iter().enumerate() {
            let value = values::from_json(raw).map_err(|e| e.0)?;
            let letter =
                ferroxl::get_column_letter(start_column + column_offset as u32).map_err(err)?;
            let coordinate = format!("{letter}{}", start_row + row_offset as u32);
            workbook.worksheets[index]
                .set(&coordinate, value)
                .map_err(err)?;
            written += 1;
        }
    }
    let name = workbook.worksheets[index].title().to_string();
    workspace.save(workbook, &path)?;
    let summary = format!("wrote {written} cells in range from {start} on {name}");
    Ok((
        summary,
        json!({
            "path": path,
            "sheet": name,
            "start_cell": start,
            "cells_written": written,
            "rows_written": rows.len()
        }),
    ))
}

/// Append a row of values below the data.
pub fn append_row(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let raw_values = args.require_array("values")?;
    let (mut workbook, index) = open_for_edit(workspace, args)?;
    let parsed: Vec<CellValue> = raw_values
        .iter()
        .map(|raw| values::from_json(raw).map_err(|e| e.0))
        .collect::<Result<_, _>>()?;
    let row = workbook.worksheets[index].highest_row() + 1;
    workbook.worksheets[index]
        .write_row(row, 1, &parsed)
        .map_err(err)?;
    let name = workbook.worksheets[index].title().to_string();
    workspace.save(workbook, &path)?;
    let summary = format!("appended {} value(s) to row {row} of {name}", parsed.len());
    Ok((
        summary,
        json!({ "path": path, "sheet": name, "row": row, "values_written": parsed.len() }),
    ))
}

/// Clear the values in a range.
pub fn clear_cells(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let range = args.require_str("range")?;
    let (mut workbook, index) = open_for_edit(workspace, args)?;
    let coordinates: Vec<String> = workbook.worksheets[index]
        .range_coordinates(&range)
        .map_err(err)?;
    for coordinate in &coordinates {
        workbook.worksheets[index]
            .set(coordinate, CellValue::None)
            .map_err(err)?;
    }
    let name = workbook.worksheets[index].title().to_string();
    workspace.save(workbook, &path)?;
    let summary = format!("cleared {} cells in {range} on {name}", coordinates.len());
    Ok((
        summary,
        json!({
            "path": path,
            "sheet": name,
            "range": range,
            "cells_cleared": coordinates.len(),
        }),
    ))
}

/// Whether a range is being merged or unmerged.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Merge {
    /// Combine the cells into one.
    Merge,
    /// Split them back apart.
    Unmerge,
}

/// Apply a merge or unmerge to a range argument.
fn change_range(workspace: &Workspace, args: &Args, change: Merge) -> Handled {
    let path = args.require_str("path")?;
    let range = args.require_str("range")?;
    let (mut workbook, index) = open_for_edit(workspace, args)?;
    match change {
        Merge::Merge => workbook.worksheets[index]
            .merge_cells(&range)
            .map_err(err)?,
        Merge::Unmerge => workbook.worksheets[index]
            .unmerge_cells(&range)
            .map_err(err)?,
    }
    let name = workbook.worksheets[index].title().to_string();
    let merged: Vec<String> = workbook.worksheets[index].merged_cells().to_vec();
    workspace.save(workbook, &path)?;
    let verb = match change {
        Merge::Merge => "merged",
        Merge::Unmerge => "unmerged",
    };
    let summary = format!("{verb} {range} on {name}");
    Ok((
        summary,
        json!({ "path": path, "sheet": name, "range": range, "merged_ranges": merged }),
    ))
}

/// Sort rows in a rectangular range in place by a column header, column letter, or 1-based offset.
pub fn sort_range(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let by = args.require_str("by")?;
    let descending = args.opt_bool("descending", false);
    let has_header = args.opt_bool("has_header", true);
    let case_sensitive = args.opt_bool("case_sensitive", false);

    let (mut workbook, index) = open_for_edit(workspace, args)?;
    let sheet = &mut workbook.worksheets[index];
    let range = crate::handlers::used_range(sheet, args)?;

    let (start_str, end_str) = range
        .split_once(':')
        .ok_or_else(|| format!("sort_range expects a range like \"A1:D20\", not {range:?}"))?;
    let (sc_letter, sr) = ferroxl::coordinate_from_string(start_str).map_err(err)?;
    let (ec_letter, er) = ferroxl::coordinate_from_string(end_str).map_err(err)?;
    let sc = ferroxl::column_index_from_string(&sc_letter).map_err(err)?;
    let ec = ferroxl::column_index_from_string(&ec_letter).map_err(err)?;
    let (start_col, end_col) = (sc.min(ec), sc.max(ec));
    let (start_row, end_row) = (sr.min(er), sr.max(er));

    let data_start_row = if has_header { start_row + 1 } else { start_row };
    if data_start_row > end_row {
        return Ok((
            format!("no data rows to sort in {range}"),
            json!({ "path": path, "sheet": sheet.title, "range": range, "rows_sorted": 0 }),
        ));
    }

    // Resolve sort column: 1-based index, header text (when has_header), or column letter.
    let width = (end_col - start_col + 1) as usize;
    let key_offset: usize = if let Ok(one_based) = by.trim().parse::<usize>() {
        if one_based == 0 || one_based > width {
            return Err(format!(
                "column index {one_based} is out of range 1..={width}"
            ));
        }
        one_based - 1
    } else {
        let mut found = None;
        if has_header {
            for offset in 0..width {
                let col_letter =
                    ferroxl::get_column_letter(start_col + offset as u32).map_err(err)?;
                let coord = format!("{col_letter}{start_row}");
                let header = sheet
                    .cell_value(&coord)
                    .map(|v| values::to_display(&v))
                    .unwrap_or_default();
                if header.trim().eq_ignore_ascii_case(by.trim()) {
                    found = Some(offset);
                    break;
                }
            }
        }
        if found.is_none() {
            if let Ok(col_idx) = ferroxl::column_index_from_string(&by.trim().to_ascii_uppercase())
            {
                if col_idx >= start_col && col_idx <= end_col {
                    found = Some((col_idx - start_col) as usize);
                }
            }
        }
        found.ok_or_else(|| format!("could not resolve sort column {by:?} within range {range}"))?
    };

    // Snapshot every row (value + style) within the data region.
    let mut rows: Vec<Vec<(CellValue, Option<ferroxl::Style>)>> = Vec::new();
    for r in data_start_row..=end_row {
        let mut row_cells = Vec::with_capacity(width);
        for c in start_col..=end_col {
            let col_letter = ferroxl::get_column_letter(c).map_err(err)?;
            let coord = format!("{col_letter}{r}");
            let value = sheet.cell_value(&coord).unwrap_or(CellValue::None);
            let style = sheet.get_style_read_only(&coord).cloned();
            row_cells.push((value, style));
        }
        rows.push(row_cells);
    }

    let cmp_values = |a: &CellValue, b: &CellValue| -> std::cmp::Ordering {
        // Empty cells always sort last regardless of direction.
        match (matches!(a, CellValue::None), matches!(b, CellValue::None)) {
            (true, true) => return std::cmp::Ordering::Equal,
            (true, false) => return std::cmp::Ordering::Greater,
            (false, true) => return std::cmp::Ordering::Less,
            (false, false) => {}
        }
        let ord = match (a, b) {
            (CellValue::Number(x), CellValue::Number(y)) => x.total_cmp(y),
            (CellValue::Bool(x), CellValue::Bool(y)) => x.cmp(y),
            (CellValue::Date(x), CellValue::Date(y)) => x.cmp(y),
            (CellValue::DateTime(x), CellValue::DateTime(y)) => x.cmp(y),
            (CellValue::Time(x), CellValue::Time(y)) => x.cmp(y),
            _ => {
                let sa = values::to_display(a);
                let sb = values::to_display(b);
                if case_sensitive {
                    sa.cmp(&sb)
                } else {
                    sa.to_lowercase().cmp(&sb.to_lowercase())
                }
            }
        };
        if descending {
            ord.reverse()
        } else {
            ord
        }
    };

    rows.sort_by(|r1, r2| cmp_values(&r1[key_offset].0, &r2[key_offset].0));

    let rows_sorted = rows.len();
    for (idx, row_cells) in rows.into_iter().enumerate() {
        let r = data_start_row + idx as u32;
        for (offset, (value, style)) in row_cells.into_iter().enumerate() {
            let col_letter = ferroxl::get_column_letter(start_col + offset as u32).map_err(err)?;
            let coord = format!("{col_letter}{r}");
            sheet.set(&coord, value).map_err(err)?;
            if let Some(st) = style {
                sheet.set_style(&coord, st).map_err(err)?;
            }
        }
    }

    let sheet_title = sheet.title().to_string();
    workspace.save(workbook, &path)?;
    let dir = if descending {
        "descending"
    } else {
        "ascending"
    };
    let summary = format!("sorted {rows_sorted} rows in {range} on {sheet_title} by {by} ({dir})");
    Ok((
        summary,
        json!({
            "path": path,
            "sheet": sheet_title,
            "range": range,
            "by": by,
            "descending": descending,
            "rows_sorted": rows_sorted,
        }),
    ))
}

/// The structured payload a test needs to see the file's state after an edit.
#[allow(dead_code)]
fn payload(path: &str, sheet: String, extra: Value) -> Value {
    json!({ "path": path, "sheet": sheet, "extra": extra })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::handlers::inspect;
    use crate::testing;

    #[test]
    fn create_refuses_to_clobber_without_permission() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "report.xlsx" }));
        let error = create_workbook(&workspace, &args).unwrap_err();
        assert!(error.contains("already exists"), "{error}");

        let args = Args::new(&json!({ "path": "report.xlsx", "overwrite": true }));
        let (summary, _) = create_workbook(&workspace, &args).unwrap();
        assert!(summary.contains("created"), "{summary}");
    }

    #[test]
    fn create_names_the_sheets_it_was_asked_for() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "fresh.xlsx",
            "sheets": ["Summary", "Detail"],
        }));
        let (_, payload) = create_workbook(&workspace, &args).unwrap();
        assert_eq!(payload["sheets"], json!(["Summary", "Detail"]));
    }

    #[test]
    fn set_cell_round_trips_through_the_file() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
            "cell": "C1",
            "value": "=SUM(A1:B1)",
        }));
        set_cell(&workspace, &args).unwrap();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
            "range": "C1:C1",
        }));
        let (_, read_back) = inspect::read_cells(&workspace, &args).unwrap();
        assert_eq!(read_back["cells"][0]["value"]["type"], json!("formula"));
    }

    #[test]
    fn a_null_value_clears_the_cell() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
            "cell": "A1",
            "value": null,
        }));
        set_cell(&workspace, &args).unwrap();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
            "range": "A1:A1",
        }));
        let (_, read_back) = inspect::read_cells(&workspace, &args).unwrap();
        assert_eq!(read_back["cells"][0]["value"], Value::Null);
    }

    #[test]
    fn write_cells_fills_a_block() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
            "start": "C3",
            "rows": [[1, 2], [3, 4]],
        }));
        let (_, written) = write_cells(&workspace, &args).unwrap();
        assert_eq!(written["cells_written"], json!(4));

        let args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
            "range": "C3:D4",
        }));
        let (_, read_back) = inspect::export_csv(&workspace, &args).unwrap();
        assert_eq!(read_back["csv"], json!("1,2\r\n3,4"));
    }

    #[test]
    fn write_cells_rejects_ragged_input() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "start": "A1",
            "rows": [1, 2],
        }));
        let error = write_cells(&workspace, &args).unwrap_err();
        assert!(error.contains("array"), "{error}");
    }

    #[test]
    fn append_row_lands_below_the_data() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
            "values": [5, 6],
        }));
        let (_, appended) = append_row(&workspace, &args).unwrap();
        assert_eq!(appended["row"], json!(3));

        let args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
            "range": "A3:B3",
        }));
        let (_, read_back) = inspect::read_cells(&workspace, &args).unwrap();
        assert_eq!(read_back["cells"][0]["value"]["value"], json!(5.0));
    }

    #[test]
    fn sheets_can_be_added_renamed_and_removed() {
        let workspace = testing::workspace();
        add_sheet(
            &workspace,
            &Args::new(&json!({ "path": "report.xlsx", "title": "Extra" })),
        )
        .unwrap();
        rename_sheet(
            &workspace,
            &Args::new(&json!({
                            "path": "report.xlsx",
                            "sheet": "Extra",
                            "title": "Renamed",
            })),
        )
        .unwrap();
        let (_, removed) = remove_sheet(
            &workspace,
            &Args::new(&json!({ "path": "report.xlsx", "sheet": "Renamed" })),
        )
        .unwrap();
        assert_eq!(removed["remaining"], json!(["Data", "Numbers"]));
    }

    #[test]
    fn the_last_sheet_cannot_be_removed() {
        let workspace = testing::workspace();
        create_workbook(
            &workspace,
            &Args::new(&json!({ "path": "one-sheet.xlsx", "sheets": ["Only"] })),
        )
        .unwrap();
        let args = Args::new(&json!({ "path": "one-sheet.xlsx", "sheet": "Only" }));
        let error = remove_sheet(&workspace, &args).unwrap_err();
        assert!(error.contains("at least one sheet"), "{error}");
    }

    #[test]
    fn renaming_onto_a_taken_name_gets_a_counter_appended() {
        let workspace = testing::workspace();
        add_sheet(
            &workspace,
            &Args::new(&json!({ "path": "report.xlsx", "title": "Extra" })),
        )
        .unwrap();
        // openpyxl does not reject a duplicate; it appends a counter, so the workbook keeps
        // a unique name for every sheet.
        let (_, renamed) = rename_sheet(
            &workspace,
            &Args::new(&json!({
                "path": "report.xlsx",
                "sheet": "Extra",
                "title": "Numbers",
            })),
        )
        .unwrap();
        assert_ne!(renamed["name"], json!("Numbers"));
        assert!(
            renamed["name"].as_str().unwrap().starts_with("Numbers"),
            "the new name should still read as Numbers, got {renamed}"
        );
    }

    #[test]
    fn merging_and_unmerging_are_reversible() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
            "range": "A1:B1",
        }));
        merge_cells(&workspace, &args).unwrap();
        let (_, described) = inspect::describe_sheet(&workspace, &args).unwrap();
        assert_eq!(described["merged_ranges"], json!(["A1:B1"]));

        unmerge_cells(&workspace, &args).unwrap();
        let (_, described) = inspect::describe_sheet(&workspace, &args).unwrap();
        assert_eq!(described["merged_ranges"], json!([]));
    }

    #[test]
    fn freeze_panes_sets_and_clears() {
        let workspace = testing::workspace();
        let (_, frozen) = freeze_panes(
            &workspace,
            &Args::new(&json!({
                "path": "report.xlsx",
                "sheet": "Numbers",
                "cell": "B2",
            })),
        )
        .unwrap();
        assert_eq!(frozen["cell"], json!("B2"));

        let (summary, cleared) = freeze_panes(
            &workspace,
            &Args::new(&json!({ "path": "report.xlsx", "sheet": "Numbers" })),
        )
        .unwrap();
        assert!(summary.contains("unfroze"), "{summary}");
        assert_eq!(cleared["cell"], Value::Null);
    }

    #[test]
    fn the_autofilter_can_be_set_and_cleared() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
            "range": "A1:B2",
        }));
        let (_, filtered) = set_auto_filter(&workspace, &args).unwrap();
        assert_eq!(filtered["range"], json!("A1:B2"));

        let args = Args::new(&json!({ "path": "report.xlsx", "sheet": "Numbers" }));
        let (summary, cleared) = set_auto_filter(&workspace, &args).unwrap();
        assert!(summary.contains("cleared"), "{summary}");
        assert_eq!(cleared["range"], Value::Null);
    }

    #[test]
    fn named_ranges_can_be_added_once() {
        let workspace = testing::workspace();
        add_named_range(
            &workspace,
            &Args::new(&json!({
                            "path": "report.xlsx",
                            "name": "Extra",
                            "sheet": "Numbers",
                            "range": "A1:A5",
            })),
        )
        .unwrap();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "name": "Extra",
            "sheet": "Numbers",
            "range": "B1:B5",
        }));
        let error = add_named_range(&workspace, &args).unwrap_err();
        assert!(error.contains("already"), "{error}");
    }

    #[test]
    fn clear_cells_empties_a_range() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
            "range": "A1:B1",
        }));
        let (_, cleared) = clear_cells(&workspace, &args).unwrap();
        assert_eq!(cleared["cells_cleared"], json!(2));

        let args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
            "range": "A1:B1",
        }));
        let (_, read_back) = inspect::read_cells(&workspace, &args).unwrap();
        assert_eq!(read_back["cells"][0]["value"], Value::Null);
    }

    #[test]
    fn a_data_bar_rule_reaches_the_saved_workbook() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "range": "B2:B10",
            "color": "638EC6",
            "start_type": "num",
            "start_value": "0",
            "end_type": "num",
            "end_value": "100",
        }));
        let (summary, payload) = add_data_bar(&workspace, &args).unwrap();
        assert!(summary.contains("Data bar"), "{summary}");
        assert_eq!(payload["type"], json!("dataBar"));

        // Read the file back rather than trusting the handler: the rule has to survive the
        // writer, which is a separate code path from the one that built it.
        let workbook = ferroxl::reader::excel::load_workbook(
            workspace.root().join("report.xlsx"),
            Default::default(),
        )
        .expect("saved and readable");
        let rules: Vec<_> = workbook.worksheets[0]
            .conditional_formatting
            .all_rules()
            .collect();
        assert_eq!(rules.len(), 1);
        let bar = rules[0].data_bar.as_ref().expect("a data bar");
        assert_eq!(bar.cfvo.len(), 2);
        assert_eq!(bar.cfvo[0].cfvo_type.as_deref(), Some("num"));
        assert_eq!(bar.cfvo[1].cfvo_type.as_deref(), Some("num"));
    }

    #[test]
    fn an_icon_set_rule_reaches_the_saved_workbook() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "range": "C2:C10",
            "style": "3TrafficLights1",
            "percent": true,
        }));
        let (_, payload) = add_icon_set(&workspace, &args).unwrap();
        assert_eq!(payload["style"], json!("3TrafficLights1"));

        let workbook = ferroxl::reader::excel::load_workbook(
            workspace.root().join("report.xlsx"),
            Default::default(),
        )
        .expect("saved and readable");
        let rules: Vec<_> = workbook.worksheets[0]
            .conditional_formatting
            .all_rules()
            .collect();
        let set = rules[0].icon_set.as_ref().expect("an icon set");
        assert_eq!(set.cfvo.len(), 3);
        assert_eq!(set.icon_set.as_deref(), Some("3TrafficLights1"));
    }

    #[test]
    fn a_table_can_be_added_and_then_described() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "range": "A1:B3",
            "name": "Sales",
        }));
        let (summary, payload) = add_table(&workspace, &args).unwrap();
        assert!(summary.contains("Sales"), "{summary}");
        // The columns come from the header cells, which is what makes a structured reference
        // resolve. The fixture's headers are `alpha` and `10`, so reading them back is the
        // evidence that they were read rather than generated.
        assert_eq!(payload["columns"], json!(["alpha", "10"]));

        let describe = Args::new(&json!({ "path": "report.xlsx", "name": "Sales" }));
        let (summary, payload) =
            crate::handlers::inspect::describe_table(&workspace, &describe).unwrap();
        assert!(summary.contains("A1:B3"), "{summary}");
        assert_eq!(payload["ref"], json!("A1:B3"));
        assert_eq!(payload["columns"][0]["name"], json!("alpha"));
    }

    #[test]
    fn a_table_name_with_a_space_is_refused() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "range": "A1:B3",
            "name": "My Sales",
        }));
        // Excel rejects it when the file is opened and says which file rather than which
        // table, so catching it here is worth the check.
        assert!(add_table(&workspace, &args).is_err());
    }

    #[test]
    fn a_gradient_fill_reaches_the_saved_workbook() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "range": "A1:A3",
            "start_color": "102030",
            "end_color": "A0B0C0",
        }));
        let (summary, payload) = set_gradient_fill(&workspace, &args).unwrap();
        assert!(summary.contains("3 cells"), "{summary}");
        assert_eq!(payload["cells"], json!(3));

        let workbook = ferroxl::reader::excel::load_workbook(
            workspace.root().join("report.xlsx"),
            Default::default(),
        )
        .expect("saved and readable");
        let style = workbook.worksheets[0].get_style("A1");
        assert!(style.fill.is_gradient(), "{:?}", style.fill);
        assert_eq!(style.fill.stops.len(), 2);
    }

    #[test]
    fn the_new_tools_are_advertised() {
        for name in [
            "add_data_bar",
            "add_icon_set",
            "add_table",
            "describe_table",
            "set_gradient_fill",
            "write_range",
        ] {
            assert!(
                crate::tools::find(name).is_some(),
                "{name} is not in the catalogue"
            );
        }
    }

    #[test]
    fn write_range_writes_2d_matrix_of_cells() {
        let workspace = testing::empty_workspace("write_range");
        let wb = ferroxl::Workbook::new();
        workspace.save(wb, "matrix.xlsx").unwrap();

        let args = Args::new(&json!({
            "path": "matrix.xlsx",
            "start_cell": "B2",
            "values": [
                ["Date", "Description", "Amount"],
                ["2025-08-01", "Cheque Book Chg", 125.0],
                ["2025-08-02", "Kaithu Store", 21600.0]
            ]
        }));
        let (summary, payload) = write_range(&workspace, &args).unwrap();
        assert!(summary.contains("wrote 9 cells"), "{summary}");
        assert_eq!(payload["cells_written"], json!(9));
        assert_eq!(payload["rows_written"], json!(3));

        let reloaded = workspace
            .load("matrix.xlsx", ferroxl::LoadOptions::default())
            .unwrap();
        let sheet = reloaded.active_sheet().unwrap();
        assert_eq!(sheet.cell_value("B2").unwrap().as_text(), Some("Date"));
        assert_eq!(
            sheet.cell_value("D3").unwrap(),
            ferroxl::CellValue::Number(125.0)
        );
    }

    #[test]
    fn add_table_supports_show_totals_and_total_functions() {
        let workspace = testing::empty_workspace("tbl_totals");
        let mut wb = ferroxl::Workbook::new();
        let sheet = wb.active_sheet_mut().unwrap();
        sheet.set("A1", ferroxl::CellValue::text("Item")).unwrap();
        sheet.set("B1", ferroxl::CellValue::text("Amount")).unwrap();
        sheet.set("A2", ferroxl::CellValue::text("Widget")).unwrap();
        sheet.set("B2", ferroxl::CellValue::Number(100.0)).unwrap();
        workspace.save(wb, "table_totals.xlsx").unwrap();

        let args = Args::new(&json!({
            "path": "table_totals.xlsx",
            "range": "A1:B2",
            "name": "ExpensesTable",
            "show_totals": true,
            "total_functions": {
                "Amount": "sum"
            }
        }));
        let (summary, payload) = add_table(&workspace, &args).unwrap();
        assert!(summary.contains("ExpensesTable"), "{summary}");
        assert_eq!(payload["totals_row"], json!(true));

        let reloaded = workspace
            .load("table_totals.xlsx", ferroxl::LoadOptions::default())
            .unwrap();
        let sheet = reloaded.active_sheet().unwrap();
        let tbl = sheet.table("ExpensesTable").expect("table exists");
        assert_eq!(tbl.totals_row_shown, Some(true));
        let amount_col = tbl.columns.iter().find(|c| c.name == "Amount").unwrap();
        assert_eq!(amount_col.totals_row_function.as_deref(), Some("sum"));
    }
}
