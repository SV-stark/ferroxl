//! Read-only tools: everything an agent needs to understand a file before editing it.

use ferroxl::CellValue;
use serde_json::{json, Value};

use super::{cells_in_range, err, open, sheet_index, unknown_sheet, used_range, Handled};
use crate::tools::Args;
use crate::values;
use crate::workspace::Workspace;

/// List every sheet with a short description of what it holds.
pub fn list_sheets(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let active = workbook.active();
    let sheets: Vec<Value> = workbook
        .worksheets
        .iter()
        .map(|sheet| {
            json!({
                "index": sheet.index,
                "name": sheet.title,
                "active": sheet.index == active,
                "state": sheet.sheet_state,
                "dimension": sheet.calculate_dimension().unwrap_or_default(),
                "highest_row": sheet.highest_row(),
                "highest_column": sheet.highest_column(),
                "cells": sheet.cell_count(),
                "formulas": count_kind(&sheet_cells(sheet), |value| {
                    matches!(value, CellValue::Formula(_))
                }),
                "merged_ranges": sheet.merged_cells(),
            })
        })
        .collect();
    let summary = format!(
        "{} has {} sheet{}: {}",
        args.require_str("path").unwrap_or_default(),
        sheets.len(),
        if sheets.len() == 1 { "" } else { "s" },
        sheets
            .iter()
            .map(|sheet| sheet["name"].as_str().unwrap_or("?").to_string())
            .collect::<Vec<_>>()
            .join(", ")
    );
    Ok((summary, json!({ "sheets": sheets })))
}

/// Describe one sheet in enough detail to plan an edit.
pub fn describe_sheet(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let cells = sheet_cells(sheet);
    let numeric = count_kind(&cells, |value| matches!(value, CellValue::Number(_)));
    let text = count_kind(&cells, |value| matches!(value, CellValue::Text(_)));
    let boolean = count_kind(&cells, |value| matches!(value, CellValue::Bool(_)));
    let temporal = count_kind(&cells, |value| {
        matches!(
            value,
            CellValue::Date(_)
                | CellValue::DateTime(_)
                | CellValue::Time(_)
                | CellValue::Duration(_)
        )
    });
    let formulas = count_kind(&cells, |value| matches!(value, CellValue::Formula(_)));
    let hyperlinks = sheet.cells_with_hyperlinks().count();

    let validations: Vec<Value> = sheet
        .data_validations
        .iter()
        .map(|rule| {
            json!({
                "type": rule.validation_type.as_str(),
                "operator": rule.operator.map(|o| o.as_str()),
                "formula1": rule.formula1,
                "formula2": rule.formula2,
                "cells": rule.cells,
                "ranges": rule.ranges,
                "allow_blank": rule.allow_blank,
            })
        })
        .collect();
    let conditional: Vec<Value> = sheet
        .conditional_formatting
        .cf_rules
        .iter()
        .map(|(range, rules)| {
            json!({
                "range": range,
                "rules": rules
                    .iter()
                    .map(|rule| json!({ "type": rule.rule_type, "priority": rule.attributes.get("priority") }))
                    .collect::<Vec<_>>(),
            })
        })
        .collect();

    let payload = json!({
        "name": sheet.title,
        "index": sheet.index,
        "state": sheet.sheet_state,
        "dimension": sheet.calculate_dimension().unwrap_or_default(),
        "highest_row": sheet.highest_row(),
        "highest_column": sheet.highest_column(),
        "populated_cells": cells.len(),
        "by_type": {
            "number": numeric,
            "text": text,
            "boolean": boolean,
            "date_or_time": temporal,
            "formula": formulas,
        },
        "hyperlinks": hyperlinks,
        "merged_ranges": sheet.merged_cells(),
        "freeze_panes": sheet.freeze_panes,
        "autofilter": sheet.auto_filter.reference(),
        "row_dimensions": sheet.row_dimensions.len(),
        "column_dimensions": sheet.column_dimensions.len(),
        "data_validations": validations,
        "conditional_formats": conditional,
        "comments": sheet.comment_count(),
        "charts": sheet.charts.len(),
        "images": sheet.images.len(),
    });
    let summary = format!(
        "{:?} is a {} sheet with {} populated cells over {}",
        sheet.title,
        sheet.calculate_dimension().unwrap_or_default(),
        cells.len(),
        cells.len()
    );
    Ok((summary, payload))
}

/// Read a rectangle of cells, optionally filtering rows by a column predicate and/or
/// evaluating formulas in memory (`evaluate: true`) without modifying the file.
pub fn read_cells(workspace: &Workspace, args: &Args) -> Handled {
    let mut workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let evaluate_live = args.opt_bool("evaluate", false);

    // Capture cached `<v>` values before recalculating so the caller can compare
    // what the file stored vs what ferroxl freshly computed.
    let (cached_before, recalc_report) = if evaluate_live {
        let sheet_title = workbook.worksheets[index].title.clone();
        let before: std::collections::BTreeMap<String, CellValue> = workbook.worksheets[index]
            .cells()
            .filter_map(|cell| {
                let coord = cell.coordinate();
                workbook.worksheets[index]
                    .cached_value(&coord)
                    .cloned()
                    .map(|v| (coord, v))
            })
            .collect();
        let report = workbook.recalculate();
        let _ = sheet_title;
        (Some(before), Some(report))
    } else {
        (None, None)
    };

    let sheet = &workbook.worksheets[index];
    let range = used_range(sheet, args)?;
    let include_empty = args.opt_bool("include_empty", true);
    let matrix_mode = args
        .opt_str("format")
        .is_some_and(|f| f.eq_ignore_ascii_case("matrix"));

    let filter_obj = args.opt_object("filter");
    let cells = cells_in_range(sheet, &range)?;

    let allowed_rows: Option<std::collections::HashSet<u32>> = if let Some(filter) = filter_obj {
        let col_name = filter
            .get("column")
            .and_then(|v| v.as_str())
            .ok_or_else(|| "filter.column must be a string".to_string())?;
        let op = filter
            .get("op")
            .and_then(|v| v.as_str())
            .unwrap_or("eq")
            .to_ascii_lowercase();
        let target = filter.get("value");

        let (start_str, end_str) = range.split_once(':').unwrap_or((&range, &range));
        let (sc_letter, sr) = ferroxl::coordinate_from_string(start_str).map_err(err)?;
        let (ec_letter, er) = ferroxl::coordinate_from_string(end_str).map_err(err)?;
        let sc = ferroxl::column_index_from_string(&sc_letter).map_err(err)?;
        let ec = ferroxl::column_index_from_string(&ec_letter).map_err(err)?;
        let (start_col, end_col) = (sc.min(ec), sc.max(ec));
        let (start_row, end_row) = (sr.min(er), sr.max(er));

        let mut target_col = None;
        for c in start_col..=end_col {
            let letter = ferroxl::get_column_letter(c).map_err(err)?;
            let header = sheet
                .cell_value(&format!("{letter}{start_row}"))
                .map(|v| values::to_display(&v))
                .unwrap_or_default();
            if header.trim().eq_ignore_ascii_case(col_name.trim())
                || letter.eq_ignore_ascii_case(col_name.trim())
            {
                target_col = Some(letter);
                break;
            }
        }
        let target_col = target_col
            .ok_or_else(|| format!("filter column {col_name:?} not found in range {range}"))?;

        let mut kept = std::collections::HashSet::new();
        // Always include the header row so agents retain column labels.
        kept.insert(start_row);
        for r in (start_row + 1)..=end_row {
            let val = sheet
                .cell_value(&format!("{target_col}{r}"))
                .unwrap_or(CellValue::None);
            let display = values::to_display(&val);
            let num = match &val {
                CellValue::Number(n) => Some(*n),
                _ => display.trim().replace(',', "").parse::<f64>().ok(),
            };
            let target_str = target
                .map(|v| match v {
                    Value::String(s) => s.clone(),
                    other => other.to_string(),
                })
                .unwrap_or_default();
            let target_num =
                target.and_then(|v| v.as_f64().or_else(|| v.as_str()?.parse::<f64>().ok()));

            let matches = match op.as_str() {
                "is_empty" => matches!(val, CellValue::None) || display.trim().is_empty(),
                "not_empty" => !matches!(val, CellValue::None) && !display.trim().is_empty(),
                "eq" | "=" | "==" => match (num, target_num) {
                    (Some(a), Some(b)) => (a - b).abs() < 1e-9,
                    _ => display.eq_ignore_ascii_case(&target_str),
                },
                "neq" | "!=" | "<>" => match (num, target_num) {
                    (Some(a), Some(b)) => (a - b).abs() >= 1e-9,
                    _ => !display.eq_ignore_ascii_case(&target_str),
                },
                "gt" | ">" => matches!((num, target_num), (Some(a), Some(b)) if a > b),
                "gte" | ">=" => matches!((num, target_num), (Some(a), Some(b)) if a >= b),
                "lt" | "<" => matches!((num, target_num), (Some(a), Some(b)) if a < b),
                "lte" | "<=" => matches!((num, target_num), (Some(a), Some(b)) if a <= b),
                "contains" => display.to_lowercase().contains(&target_str.to_lowercase()),
                "startswith" => display
                    .to_lowercase()
                    .starts_with(&target_str.to_lowercase()),
                "endswith" => display.to_lowercase().ends_with(&target_str.to_lowercase()),
                other => return Err(format!("unsupported filter op {other:?}")),
            };
            if matches {
                kept.insert(r);
            }
        }
        Some(kept)
    } else {
        None
    };

    if matrix_mode {
        let (start_str, end_str) = range.split_once(':').unwrap_or((&range, &range));
        let (sc_letter, sr) = ferroxl::coordinate_from_string(start_str).map_err(err)?;
        let (ec_letter, er) = ferroxl::coordinate_from_string(end_str).map_err(err)?;
        let sc = ferroxl::column_index_from_string(&sc_letter).map_err(err)?;
        let ec = ferroxl::column_index_from_string(&ec_letter).map_err(err)?;
        let (start_col, end_col) = (sc.min(ec), sc.max(ec));
        let (start_row, end_row) = (sr.min(er), sr.max(er));

        let mut matrix: Vec<Vec<Value>> = Vec::new();
        for r in start_row..=end_row {
            if let Some(ref allowed) = allowed_rows {
                if !allowed.contains(&r) {
                    continue;
                }
            }
            let mut row_vals: Vec<Value> = Vec::with_capacity((end_col - start_col + 1) as usize);
            for c in start_col..=end_col {
                let letter = ferroxl::get_column_letter(c).map_err(err)?;
                let coord = format!("{letter}{r}");
                let raw = sheet.cell_value(&coord).unwrap_or(CellValue::None);
                let chosen = if evaluate_live && matches!(raw, CellValue::Formula(_)) {
                    sheet.cached_value(&coord).cloned().unwrap_or(raw)
                } else {
                    raw
                };
                let scalar = match chosen {
                    CellValue::None => Value::Null,
                    CellValue::Bool(b) => Value::Bool(b),
                    CellValue::Number(n) => {
                        if n.is_finite() {
                            json!(n)
                        } else {
                            Value::String(n.to_string())
                        }
                    }
                    CellValue::Text(s) | CellValue::Formula(s) | CellValue::Error(s) => {
                        Value::String(s)
                    }
                    CellValue::Date(d) => Value::String(d.to_string()),
                    CellValue::DateTime(dt) => Value::String(dt.to_string()),
                    CellValue::Time(t) => Value::String(t.to_string()),
                    CellValue::Duration(d) => Value::String(d.to_string()),
                };
                row_vals.push(scalar);
            }
            matrix.push(row_vals);
        }
        let row_count = matrix.len();
        let mut payload = json!({
            "sheet": sheet.title,
            "range": range,
            "values": matrix,
        });
        if let Some(ref report) = recalc_report {
            if let Some(obj) = payload.as_object_mut() {
                obj.insert(
                    "recalc_summary".to_string(),
                    json!({
                        "computed_count": report.computed_count(),
                        "unresolved_count": report.unresolved.len(),
                    }),
                );
            }
        }
        return Ok((
            format!("{range} in {}: {row_count} row(s)", sheet.title),
            payload,
        ));
    }

    let mut rows: Vec<Value> = Vec::new();
    let mut included = 0usize;
    for (coordinate, value) in cells {
        if let Some(ref allowed) = allowed_rows {
            if let Ok((_, row_num)) = ferroxl::coordinate_from_string(&coordinate) {
                if !allowed.contains(&row_num) {
                    continue;
                }
            }
        }
        let empty = matches!(value, CellValue::None);
        if empty && !include_empty {
            continue;
        }
        if !empty {
            included += 1;
        }
        let mut entry = json!({
            "cell": coordinate,
            "value": values::to_json(&value),
            "display": values::to_display(&value),
            "number_format": sheet.number_format(&coordinate),
        });
        if evaluate_live && matches!(value, CellValue::Formula(_)) {
            if let Some(obj) = entry.as_object_mut() {
                let cached = cached_before
                    .as_ref()
                    .and_then(|m| m.get(&coordinate))
                    .map(values::to_json)
                    .unwrap_or(Value::Null);
                let computed = sheet
                    .cached_value(&coordinate)
                    .map(values::to_json)
                    .unwrap_or(Value::Null);
                obj.insert("cached".to_string(), cached);
                obj.insert("computed".to_string(), computed);
                if let Some(ref report) = recalc_report {
                    if let Some(unres) = report
                        .unresolved
                        .iter()
                        .find(|u| u.sheet == sheet.title && u.coordinate == coordinate)
                    {
                        obj.insert(
                            "unresolved_reason".to_string(),
                            Value::String(unres.reason.clone()),
                        );
                    }
                }
            }
        }
        rows.push(entry);
    }
    let summary = format!(
        "{} in {}: {included} populated cell{}",
        range,
        sheet.title,
        if included == 1 { "" } else { "s" }
    );
    let mut payload = json!({
        "sheet": sheet.title,
        "range": range,
        "cells": rows,
    });
    if let Some(ref report) = recalc_report {
        if let Some(obj) = payload.as_object_mut() {
            obj.insert(
                "recalc_summary".to_string(),
                json!({
                    "computed_count": report.computed_count(),
                    "unresolved_count": report.unresolved.len(),
                }),
            );
        }
    }
    Ok((summary, payload))
}

/// List the formula cells in a range.
pub fn read_formulas(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let range = used_range(sheet, args)?;
    let mut formulas = Vec::new();
    for (coordinate, value) in cells_in_range(sheet, &range)? {
        if let CellValue::Formula(formula) = value {
            formulas.push(json!({ "cell": coordinate, "formula": formula }));
        }
    }
    let summary = format!(
        "{} formula{} in {}",
        formulas.len(),
        if formulas.len() == 1 { "" } else { "s" },
        sheet.title
    );
    Ok((
        summary,
        json!({ "sheet": sheet.title, "range": range, "formulas": formulas }),
    ))
}

/// What feeds a cell, in the order a recalculation would visit it.
pub fn trace_precedents(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let cell = args.require_str("cell")?;
    let precedents = sheet.trace_precedents(&cell).map_err(|e| e.to_string())?;
    let summary = if precedents.is_empty() {
        format!("{} has no precedents in {}", cell, sheet.title)
    } else {
        format!(
            "{} in {} is fed by {} cell{}: {}",
            cell,
            sheet.title,
            precedents.len(),
            if precedents.len() == 1 { "" } else { "s" },
            join_capped(&precedents)
        )
    };
    Ok((
        summary,
        json!({ "sheet": sheet.title, "cell": cell, "precedents": precedents }),
    ))
}

/// Every formula that would go stale if a cell changed.
pub fn trace_dependents(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let cell = args.require_str("cell")?;
    let dependents = sheet.trace_dependents(&cell).map_err(|e| e.to_string())?;
    let summary = if dependents.is_empty() {
        format!("Nothing in {} depends on {}", sheet.title, cell)
    } else {
        format!(
            "Changing {} in {} affects {} formula{}: {}",
            cell,
            sheet.title,
            dependents.len(),
            if dependents.len() == 1 { "" } else { "s" },
            join_capped(&dependents)
        )
    };
    Ok((
        summary,
        json!({ "sheet": sheet.title, "cell": cell, "dependents": dependents }),
    ))
}

/// Every circular reference in a sheet, as closed paths.
pub fn check_circular_references(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let cycles = sheet.circular_references().map_err(|e| e.to_string())?;
    let summary = if cycles.is_empty() {
        format!("No circular references in {}", sheet.title)
    } else {
        format!(
            "{} circular reference{} in {}: {}",
            cycles.len(),
            if cycles.len() == 1 { "" } else { "s" },
            sheet.title,
            cycles
                .iter()
                .map(|cycle| cycle.join(" -> "))
                .collect::<Vec<_>>()
                .join("; ")
        )
    };
    Ok((summary, json!({ "sheet": sheet.title, "cycles": cycles })))
}

/// Join coordinates for a summary line without letting a large graph fill the context.
fn join_capped(cells: &[String]) -> String {
    const SHOWN: usize = 12;
    if cells.len() <= SHOWN {
        return cells.join(", ");
    }
    format!(
        "{} and {} more",
        cells[..SHOWN].join(", "),
        cells.len() - SHOWN
    )
}

/// Describe one Excel table: its range, columns and style.
pub fn describe_table(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let name = args.require_str("name")?;
    let table = sheet
        .table(&name)
        .ok_or_else(|| format!("{name} is not a table on this sheet"))?;

    let columns: Vec<serde_json::Value> = table
        .columns
        .iter()
        .map(|column| {
            json!({
                "name": column.name,
                "totals_function": column.totals_row_function,
                "totals_label": column.totals_row_label,
                "formula": column.calculated_column_formula.as_ref().map(|f| f.text.clone()),
            })
        })
        .collect();

    let summary = format!(
        "{name} covers {} with {} columns ({})",
        table.reference,
        table.columns.len(),
        table.column_names().join(", ")
    );
    Ok((
        summary,
        json!({
            "sheet": sheet.title,
            "name": table.formula_name(),
            "display_name": table.display_name,
            "ref": table.reference,
            "header_rows": table.header_row_count,
            "totals_row_shown": table.totals_row_shown,
            "style": table.style_info.name,
            "row_stripes": table.style_info.show_row_stripes,
            "columns": columns,
        }),
    ))
}

/// Search a sheet for text.
pub fn search_values(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let query = args.require_str("query")?;
    let case_sensitive = args.opt_bool("case_sensitive", false);
    let match_formulas = args.opt_bool("match_formulas", true);
    let limit = args
        .opt_usize("max_results")
        .unwrap_or(100)
        .clamp(1, 10_000);
    let range = used_range(sheet, args)?;

    let needle = if case_sensitive {
        query.clone()
    } else {
        query.to_lowercase()
    };
    let mut matches = Vec::new();
    let mut truncated = false;
    for (coordinate, value) in cells_in_range(sheet, &range)? {
        let haystacks: Vec<String> = match &value {
            CellValue::Formula(formula) if match_formulas => vec![formula.clone()],
            other => vec![values::to_display(other)],
        };
        let hit = haystacks.iter().any(|text| {
            if case_sensitive {
                text.contains(&needle)
            } else {
                text.to_lowercase().contains(&needle)
            }
        });
        if !hit {
            continue;
        }
        if matches.len() == limit {
            truncated = true;
            break;
        }
        matches.push(json!({
            "cell": coordinate,
            "value": values::to_json(&value),
        }));
    }
    let summary = format!(
        "{} match{} for {query:?} in {}",
        matches.len(),
        if matches.len() == 1 { "" } else { "es" },
        sheet.title
    );
    Ok((
        summary,
        json!({
            "sheet": sheet.title,
            "range": range,
            "query": query,
            "truncated": truncated,
            "matches": matches,
        }),
    ))
}

/// Count and measure a range.
pub fn summarize_range(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let range = used_range(sheet, args)?;
    let cells = cells_in_range(sheet, &range)?;

    let mut numeric = Vec::new();
    let mut blanks = 0usize;
    let mut text = 0usize;
    let mut booleans = 0usize;
    let mut temporals = 0usize;
    for (_, value) in &cells {
        match value {
            CellValue::Number(number) if number.is_finite() => numeric.push(*number),
            CellValue::None => blanks += 1,
            // An empty string is a blank, not a piece of text.
            CellValue::Text(text) if text.is_empty() => blanks += 1,
            CellValue::Text(_) => text += 1,
            CellValue::Bool(_) => booleans += 1,
            CellValue::Date(_)
            | CellValue::DateTime(_)
            | CellValue::Time(_)
            | CellValue::Duration(_) => temporals += 1,
            // A non-finite serial has no useful aggregate, so it is left out entirely.
            _ => {}
        }
    }
    // A range with no numbers in it has nothing to aggregate, so every aggregate is
    // reported as null rather than as a sum of zero — a zero would read as "the total is
    // zero" when the truth is "there are no numbers here".
    let sum = if numeric.is_empty() {
        None
    } else {
        Some(numeric.iter().sum::<f64>())
    };
    let mean = sum.map(|sum| sum / numeric.len() as f64);
    let payload = json!({
        "sheet": sheet.title,
        "range": range,
        "cells": cells.len(),
        "blanks": blanks,
        "text": text,
        "booleans": booleans,
        "dates_or_times": temporals,
        "numeric": numeric.len(),
        "sum": sum,
        "mean": mean,
        "min": numeric.iter().copied().reduce(f64::min),
        "max": numeric.iter().copied().reduce(f64::max),
    });
    let summary = match sum {
        Some(sum) => format!("{range}: {} numeric, sum {sum}", numeric.len()),
        None => format!("{range}: {} cells, none of them numeric", cells.len()),
    };
    Ok((summary, payload))
}

/// List the cell comments in a sheet.
pub fn list_comments(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let mut comments: Vec<(u32, Value)> = sheet
        .cells()
        .filter_map(|cell| {
            let comment = cell.comment.as_ref()?;
            let column = cell.column_index().ok()?;
            Some((
                column,
                json!({
                    "cell": cell.coordinate(),
                    "author": comment.author(),
                    "text": comment.text(),
                }),
            ))
        })
        .collect();
    comments.sort_by_key(|(column, _)| *column);
    let rows: Vec<Value> = comments.into_iter().map(|(_, entry)| entry).collect();
    let summary = format!(
        "{} comment{} in {}",
        rows.len(),
        if rows.len() == 1 { "" } else { "s" },
        sheet.title
    );
    Ok((summary, json!({ "sheet": sheet.title, "comments": rows })))
}

/// List the workbook's defined names.
pub fn list_named_ranges(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let titles = workbook.get_sheet_names();
    let names: Vec<Value> = workbook
        .get_named_ranges()
        .iter()
        .map(|defined| match defined {
            ferroxl::DefinedName::Range(range) => {
                let destinations: Vec<Value> = range
                    .destinations
                    .iter()
                    .map(|(index, reference)| {
                        json!({
                            "sheet": titles.get(*index).cloned().unwrap_or_default(),
                            "range": reference,
                        })
                    })
                    .collect();
                json!({
                    "name": range.name,
                    "kind": "range",
                    "scope": range
                        .scope
                        .and_then(|index| titles.get(index).cloned()),
                    "destinations": destinations,
                })
            }
            ferroxl::DefinedName::Value(value) => json!({
                "name": value.name,
                "kind": "value",
                "scope": value.scope.and_then(|index| titles.get(index).cloned()),
                "value": value.value,
            }),
        })
        .collect();
    let summary = format!("{} defined name(s)", names.len());
    Ok((summary, json!({ "names": names })))
}

/// Render a range as CSV.
pub fn export_csv(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let range = used_range(sheet, args)?;
    let rows = sheet.range_values(&range).map_err(err)?;
    let mut csv = String::new();
    for (number, row) in rows.iter().enumerate() {
        if number > 0 {
            csv.push_str("\r\n");
        }
        let line: Vec<String> = row
            .iter()
            .map(|value| values::csv_field(&values::to_display(value)))
            .collect();
        csv.push_str(&line.join(","));
    }
    let summary = format!(
        "{} row{} of {range} as CSV",
        rows.len(),
        if rows.len() == 1 { "" } else { "s" }
    );
    Ok((
        summary,
        json!({
            "sheet": sheet.title,
            "range": range,
            "row_count": rows.len(),
            "csv": csv,
        }),
    ))
}

/// The values of a sheet's populated cells, in a stable order.
fn sheet_cells(sheet: &ferroxl::Worksheet) -> Vec<CellValue> {
    let mut cells: Vec<CellValue> = sheet
        .cells()
        .map(|cell| {
            sheet
                .cell_value(&cell.coordinate())
                .unwrap_or(CellValue::None)
        })
        // A cell exists but carries nothing — a merged cell's follower, for instance — and
        // that is a blank rather than an empty piece of text.
        .filter(|value| !is_blank(value))
        .collect();
    // `cells()` iterates a hash map, so the counts are the same either way but a stable
    // order keeps the tool output reproducible.
    cells.sort_by_key(|value| match value {
        CellValue::Formula(formula) => formula.clone(),
        other => values::to_display(other),
    });
    cells
}

/// Count the values that satisfy `predicate`.
fn count_kind(cells: &[CellValue], predicate: impl Fn(&CellValue) -> bool) -> usize {
    cells.iter().filter(|value| predicate(value)).count()
}

/// Whether a cell exists but holds nothing worth counting.
fn is_blank(value: &CellValue) -> bool {
    match value {
        CellValue::None => true,
        CellValue::Text(text) => text.is_empty(),
        _ => false,
    }
}

/// Report an unreadable sheet in a form the model can act on.
#[allow(dead_code)]
fn sheet_error(workbook: &ferroxl::Workbook, name: &str) -> String {
    unknown_sheet(workbook, name)
}

/// Read a rectangular range as a GitHub-flavored Markdown table.
pub fn read_range_markdown(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let range = used_range(sheet, args)?;
    let headers = args.opt_bool("headers", true);
    let rows = sheet.range_values(&range).map_err(err)?;
    if rows.is_empty() {
        return Ok((
            "Empty range".to_string(),
            json!({ "markdown": "", "rows": 0, "columns": 0 }),
        ));
    }
    let cols = rows.iter().map(|r| r.len()).max().unwrap_or(0);
    let mut md = String::new();

    if headers && !rows.is_empty() {
        let header_row = &rows[0];
        md.push('|');
        for c in 0..cols {
            let text = header_row
                .get(c)
                .map(values::to_display)
                .unwrap_or_default();
            md.push(' ');
            md.push_str(&text.replace('|', "\\|"));
            md.push_str(" |");
        }
        md.push('\n');
        md.push('|');
        for _ in 0..cols {
            md.push_str(" --- |");
        }
        md.push('\n');
        for row in rows.iter().skip(1) {
            md.push('|');
            for c in 0..cols {
                let text = row.get(c).map(values::to_display).unwrap_or_default();
                md.push(' ');
                md.push_str(&text.replace('|', "\\|"));
                md.push_str(" |");
            }
            md.push('\n');
        }
    } else {
        md.push('|');
        for c in 0..cols {
            md.push_str(&format!(" Col {} |", c + 1));
        }
        md.push('\n');
        md.push('|');
        for _ in 0..cols {
            md.push_str(" --- |");
        }
        md.push('\n');
        for row in &rows {
            md.push('|');
            for c in 0..cols {
                let text = row.get(c).map(values::to_display).unwrap_or_default();
                md.push(' ');
                md.push_str(&text.replace('|', "\\|"));
                md.push_str(" |");
            }
            md.push('\n');
        }
    }

    let summary = format!(
        "{} row{} x {} column{} from {}!{} as Markdown table",
        rows.len(),
        if rows.len() == 1 { "" } else { "s" },
        cols,
        if cols == 1 { "" } else { "s" },
        sheet.title,
        range
    );
    Ok((
        summary,
        json!({
            "sheet": sheet.title,
            "range": range,
            "rows": rows.len(),
            "columns": cols,
            "markdown": md
        }),
    ))
}

/// Retrieve all values of a column by looking up its header label.
pub fn get_column_by_header(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let name = args.require_str("name")?;
    let header_row_idx = args.opt_usize("header_row").unwrap_or(1) as u32;

    let dim = sheet
        .calculate_dimension()
        .unwrap_or_else(|_| "A1:A1".to_string());
    let cell_range = ferroxl::worksheet::cell_range::CellRange::parse(&dim).map_err(err)?;
    let (min_col, _, max_col, max_row) = cell_range.bounds();

    let mut found_col: Option<u32> = None;
    let mut candidate_headers: Vec<String> = Vec::new();

    for col in min_col..=max_col {
        let coord =
            ferroxl::cell::utils::coordinate_from_index(col, header_row_idx).map_err(err)?;
        let val = sheet.cell_value(&coord).unwrap_or(CellValue::None);
        let val_text = val.as_text().unwrap_or_default().trim().to_string();
        if !val_text.is_empty() {
            if val_text.eq_ignore_ascii_case(name.trim()) {
                found_col = Some(col);
                break;
            }
            candidate_headers.push(val_text);
        }
    }

    match found_col {
        Some(col) => {
            let col_letter = ferroxl::cell::utils::get_column_letter(col).map_err(err)?;
            let mut values: Vec<Value> = Vec::new();
            for r in (header_row_idx + 1)..=max_row {
                let coord = ferroxl::cell::utils::coordinate_from_index(col, r).map_err(err)?;
                let val = sheet.cell_value(&coord).unwrap_or(CellValue::None);
                values.push(json!({
                    "cell": coord,
                    "value": values::to_json(&val),
                    "display": values::to_display(&val)
                }));
            }
            let summary = format!(
                "Column {} (header {:?}) in {} has {} values",
                col_letter,
                name,
                sheet.title,
                values.len()
            );
            Ok((
                summary,
                json!({
                    "sheet": sheet.title,
                    "column": col_letter,
                    "header": name,
                    "row_range": format!("{}:{}", header_row_idx + 1, max_row),
                    "count": values.len(),
                    "values": values
                }),
            ))
        }
        None => {
            let needle = name.to_lowercase();
            let mut close_matches: Vec<&String> = candidate_headers
                .iter()
                .filter(|h| {
                    let h_lower = h.to_lowercase();
                    h_lower.contains(&needle) || needle.contains(&h_lower)
                })
                .collect();
            if close_matches.is_empty() {
                close_matches = candidate_headers.iter().take(5).collect();
            }
            let suggestions = close_matches
                .iter()
                .map(|s| format!("\"{}\"", s))
                .collect::<Vec<_>>()
                .join(", ");
            Err(format!(
                "no column named {:?} found at row {}; available candidates: {}",
                name,
                header_row_idx,
                if suggestions.is_empty() {
                    "none".to_string()
                } else {
                    suggestions
                }
            ))
        }
    }
}

/// Perform a structural diff between two workbooks.
pub fn diff_workbooks(workspace: &Workspace, args: &Args) -> Handled {
    let path_a = args.require_str("path")?;
    let path_b = args.require_str("other_path")?;

    let resolved_a = workspace.resolve(&path_a)?;
    let resolved_b = workspace.resolve(&path_b)?;

    let wb_a = ferroxl::load_workbook(&resolved_a, ferroxl::LoadOptions::default()).map_err(err)?;
    let wb_b = ferroxl::load_workbook(&resolved_b, ferroxl::LoadOptions::default()).map_err(err)?;

    let sheets_a = wb_a.get_sheet_names();
    let sheets_b = wb_b.get_sheet_names();

    let mut sheets_added = Vec::new();
    let mut sheets_removed = Vec::new();
    let mut sheets_common = Vec::new();

    for name in &sheets_b {
        if !sheets_a.contains(name) {
            sheets_added.push(name.clone());
        } else {
            sheets_common.push(name.clone());
        }
    }
    for name in &sheets_a {
        if !sheets_b.contains(name) {
            sheets_removed.push(name.clone());
        }
    }

    let mut sheet_diffs = Vec::new();
    let mut total_cell_diffs = 0usize;
    let mut total_forensic_overwrites = 0usize;

    for name in &sheets_common {
        let sheet_a = wb_a.get_sheet_by_name(name).unwrap();
        let sheet_b = wb_b.get_sheet_by_name(name).unwrap();

        let mut cells_changed = Vec::new();
        let mut all_coords = std::collections::BTreeSet::new();

        for cell in sheet_a.cells() {
            all_coords.insert(cell.coordinate());
        }
        for cell in sheet_b.cells() {
            all_coords.insert(cell.coordinate());
        }

        let mut forensic_overwrites_sheet = 0usize;
        for coord in all_coords {
            let val_a = sheet_a.cell_value(&coord).unwrap_or(CellValue::None);
            let val_b = sheet_b.cell_value(&coord).unwrap_or(CellValue::None);
            if val_a != val_b {
                let change_type = match (&val_a, &val_b) {
                    (CellValue::Formula(_), CellValue::Formula(_)) => "formula_modified",
                    (CellValue::Formula(_), _) => {
                        forensic_overwrites_sheet += 1;
                        "formula_overwritten_with_literal"
                    }
                    (_, CellValue::Formula(_)) => "formula_added",
                    _ => "value_modified",
                };
                cells_changed.push(json!({
                    "cell": coord,
                    "change_type": change_type,
                    "before": values::to_display(&val_a),
                    "after": values::to_display(&val_b)
                }));
            }
        }

        total_forensic_overwrites += forensic_overwrites_sheet;
        total_cell_diffs += cells_changed.len();
        if !cells_changed.is_empty() {
            sheet_diffs.push(json!({
                "sheet": name,
                "changed_count": cells_changed.len(),
                "forensic_overwrites": forensic_overwrites_sheet,
                "changes": cells_changed.into_iter().take(50).collect::<Vec<_>>()
            }));
        }
    }

    let summary = if total_forensic_overwrites > 0 {
        format!(
            "Diff between {} and {}: {} sheet(s) added, {} removed, {} total cell change(s) [FORENSIC ALERT: {} formula(s) overwritten with hardcoded values!]",
            path_a,
            path_b,
            sheets_added.len(),
            sheets_removed.len(),
            total_cell_diffs,
            total_forensic_overwrites
        )
    } else {
        format!(
            "Diff between {} and {}: {} sheet(s) added, {} removed, {} total cell change(s)",
            path_a,
            path_b,
            sheets_added.len(),
            sheets_removed.len(),
            total_cell_diffs
        )
    };

    Ok((
        summary,
        json!({
            "baseline": path_a,
            "comparison": path_b,
            "sheets_added": sheets_added,
            "sheets_removed": sheets_removed,
            "total_cell_changes": total_cell_diffs,
            "forensic_overwrites": total_forensic_overwrites,
            "sheet_diffs": sheet_diffs
        }),
    ))
}

/// Sandbox evaluation of a spreadsheet formula against the active workbook.
pub fn evaluate_formula(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let formula = args.require_str("formula")?;

    let sheet_names: std::collections::BTreeMap<String, usize> = workbook
        .worksheets
        .iter()
        .enumerate()
        .map(|(at, s)| (s.title.clone(), at))
        .collect();
    let snapshot: Vec<std::collections::BTreeMap<String, CellValue>> = workbook
        .worksheets
        .iter()
        .map(|s| {
            s.cells()
                .map(|cell| (cell.coordinate(), cell.internal_value().clone()))
                .collect()
        })
        .collect();

    struct EvalSource<'a> {
        values: &'a [std::collections::BTreeMap<String, CellValue>],
        titles: &'a std::collections::BTreeMap<String, usize>,
    }
    impl ferroxl::formula::eval::ValueSource for EvalSource<'_> {
        fn cell(&self, sheet_name: &str, coordinate: &str) -> CellValue {
            let at = match self.titles.get(sheet_name) {
                Some(at) => *at,
                None => return CellValue::Error("#REF!".to_string()),
            };
            self.values
                .get(at)
                .and_then(|cells| cells.get(coordinate))
                .cloned()
                .unwrap_or(CellValue::None)
        }
    }

    let source = EvalSource {
        values: &snapshot,
        titles: &sheet_names,
    };

    match ferroxl::formula::eval::evaluate(&formula, &sheet.title, &source) {
        Ok(val) => {
            let summary = format!(
                "Evaluated formula {:?} on {} -> {}",
                formula,
                sheet.title,
                values::to_display(&val)
            );
            Ok((
                summary,
                json!({
                    "formula": formula,
                    "sheet": sheet.title,
                    "value": values::to_json(&val),
                    "display": values::to_display(&val)
                }),
            ))
        }
        Err(reason) => Err(format!("cannot evaluate {:?}: {}", formula, reason)),
    }
}

/// Audit workbook integrity for calculation errors, cycles, and anomalies.
pub fn audit_health(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let mut issues = Vec::new();
    let mut total_errors = 0usize;
    let mut total_cycles = 0usize;

    for sheet in &workbook.worksheets {
        if let Some(target_sheet) = args.opt_str("sheet") {
            if sheet.title != target_sheet {
                continue;
            }
        }

        if let Ok(cycles) = sheet.circular_references() {
            total_cycles += cycles.len();
            for cycle in cycles {
                issues.push(json!({
                    "sheet": sheet.title,
                    "kind": "circular_reference",
                    "details": cycle.join(" -> ")
                }));
            }
        }

        for cell in sheet.cells() {
            let is_err = match cell.internal_value() {
                CellValue::Error(code) => Some(code.clone()),
                CellValue::Formula(f) if f.contains("#REF!") || f.contains("#NAME?") => {
                    Some("broken_formula_syntax".to_string())
                }
                _ => None,
            };
            if let Some(code) = is_err {
                total_errors += 1;
                issues.push(json!({
                    "sheet": sheet.title,
                    "cell": cell.coordinate(),
                    "kind": "error_value",
                    "code": code
                }));
            }
        }
    }

    let status = if issues.is_empty() {
        "clean"
    } else {
        "issues_found"
    };
    let summary = format!(
        "Workbook health {}: {} error cell(s), {} circular reference(s)",
        status, total_errors, total_cycles
    );
    Ok((
        summary,
        json!({
            "status": status,
            "error_count": total_errors,
            "cycle_count": total_cycles,
            "issues": issues
        }),
    ))
}

/// Recalculate all formulas in dependency order and cache computed values in `<v>` tags.
pub fn recalculate_workbook(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let dry_run = args.opt_bool("dry_run", false);
    let resolved = workspace.resolve(&path)?;
    let mut workbook =
        ferroxl::load_workbook(&resolved, ferroxl::LoadOptions::default()).map_err(err)?;

    let recalc = workbook.recalculate();
    let computed_count = recalc.computed_count();
    let unresolved_count = recalc.unresolved.len();

    let unresolved_details: Vec<Value> = recalc
        .unresolved
        .iter()
        .map(|u| {
            json!({
                "sheet": u.sheet,
                "cell": u.coordinate,
                "formula": u.formula,
                "reason": u.reason,
            })
        })
        .collect();

    if !dry_run {
        workbook.save(&resolved).map_err(err)?;
    }

    let summary = if dry_run {
        format!(
            "Dry-run recalculate {}: {} formula(s) computed, {} unresolved",
            path, computed_count, unresolved_count
        )
    } else {
        format!(
            "Recalculated and cached {}: {} formula(s) computed, {} unresolved",
            path, computed_count, unresolved_count
        )
    };

    Ok((
        summary,
        json!({
            "path": path,
            "dry_run": dry_run,
            "computed_count": computed_count,
            "unresolved_count": unresolved_count,
            "unresolved": unresolved_details,
        }),
    ))
}

/// Helper to resolve column specifiers (by header text or column letter).
fn resolve_columns(headers: &[CellValue], spec: &str) -> Result<(Vec<usize>, bool), String> {
    let mut indices = Vec::new();
    let mut matched_header = false;
    for token in spec.split(',') {
        let token = token.trim();
        if token.is_empty() {
            continue;
        }
        let mut found = None;
        for (idx, cell) in headers.iter().enumerate() {
            let text = values::to_display(cell).trim().to_string();
            if text.eq_ignore_ascii_case(token) {
                found = Some(idx);
                matched_header = true;
                break;
            }
        }
        if let Some(idx) = found {
            indices.push(idx);
        } else if let Ok(col_num) = ferroxl::column_index_from_string(token) {
            indices.push((col_num - 1) as usize);
        } else {
            return Err(format!(
                "column {:?} not found in header row or as a column letter",
                token
            ));
        }
    }
    if indices.is_empty() {
        return Err(format!("no valid columns specified in {:?}", spec));
    }
    Ok((indices, matched_header))
}

fn parse_numeric_cell(cell: &CellValue) -> f64 {
    match cell {
        CellValue::Number(n) => *n,
        other => {
            let s = values::to_display(other)
                .replace(',', "")
                .trim()
                .to_string();
            s.parse::<f64>().unwrap_or(0.0)
        }
    }
}

/// Cross-reconcile two workbooks or sheets on composite key columns.
pub fn reconcile_ranges(workspace: &Workspace, args: &Args) -> Handled {
    let path_a = args.require_str("path_a")?;
    let path_b = args.require_str("path_b")?;
    let key_spec_a = args.require_str("key_columns_a")?;
    let key_spec_b = args.require_str("key_columns_b")?;
    let val_spec_a = args.opt_str("value_column_a");
    let val_spec_b = args.opt_str("value_column_b");
    let tolerance = args.opt_number("tolerance").unwrap_or(0.01).abs();

    let resolved_a = workspace.resolve(&path_a)?;
    let resolved_b = workspace.resolve(&path_b)?;

    let wb_a = ferroxl::load_workbook(&resolved_a, ferroxl::LoadOptions::default()).map_err(err)?;
    let wb_b = ferroxl::load_workbook(&resolved_b, ferroxl::LoadOptions::default()).map_err(err)?;

    let sheet_a_name = args.opt_str("sheet_a");
    let sheet_b_name = args.opt_str("sheet_b");

    let idx_a = match &sheet_a_name {
        Some(name) => wb_a
            .get_index(name)
            .ok_or_else(|| unknown_sheet(&wb_a, name))?,
        None => 0,
    };
    let idx_b = match &sheet_b_name {
        Some(name) => wb_b
            .get_index(name)
            .ok_or_else(|| unknown_sheet(&wb_b, name))?,
        None => 0,
    };

    let sheet_a = &wb_a.worksheets[idx_a];
    let sheet_b = &wb_b.worksheets[idx_b];

    let range_a = match args.opt_str("range_a") {
        Some(r) => r,
        None => sheet_a.calculate_dimension().map_err(err)?,
    };
    let range_b = match args.opt_str("range_b") {
        Some(r) => r,
        None => sheet_b.calculate_dimension().map_err(err)?,
    };

    let rows_a = sheet_a.range_values(&range_a).map_err(err)?;
    let rows_b = sheet_b.range_values(&range_b).map_err(err)?;

    if rows_a.is_empty() {
        return Err(format!("range {} in {} contains no data", range_a, path_a));
    }
    if rows_b.is_empty() {
        return Err(format!("range {} in {} contains no data", range_b, path_b));
    }

    let (keys_a, header_match_a) = resolve_columns(&rows_a[0], &key_spec_a)?;
    let (keys_b, header_match_b) = resolve_columns(&rows_b[0], &key_spec_b)?;

    if keys_a.len() != keys_b.len() {
        return Err(format!(
            "key columns count mismatch: {} has {} key(s), {} has {} key(s)",
            path_a,
            keys_a.len(),
            path_b,
            keys_b.len()
        ));
    }

    let val_col_a = match &val_spec_a {
        Some(spec) => Some(resolve_columns(&rows_a[0], spec)?.0[0]),
        None => None,
    };
    let val_col_b = match &val_spec_b {
        Some(spec) => Some(resolve_columns(&rows_b[0], spec)?.0[0]),
        None => None,
    };

    let start_row_a = if header_match_a { 1 } else { 0 };
    let start_row_b = if header_match_b { 1 } else { 0 };

    // Build records for A
    let mut map_a: std::collections::BTreeMap<String, (usize, f64, Vec<String>)> =
        std::collections::BTreeMap::new();
    for (offset, row) in rows_a.iter().skip(start_row_a).enumerate() {
        let key_parts: Vec<String> = keys_a
            .iter()
            .map(|&k| {
                row.get(k)
                    .map(values::to_display)
                    .unwrap_or_default()
                    .trim()
                    .to_string()
            })
            .collect();
        let composite_key = key_parts.join(" | ");
        if composite_key.is_empty() || key_parts.iter().all(|p| p.is_empty()) {
            continue;
        }
        let val = val_col_a
            .and_then(|c| row.get(c))
            .map(parse_numeric_cell)
            .unwrap_or(0.0);
        map_a.insert(composite_key, (start_row_a + offset + 1, val, key_parts));
    }

    // Build records for B
    let mut map_b: std::collections::BTreeMap<String, (usize, f64, Vec<String>)> =
        std::collections::BTreeMap::new();
    for (offset, row) in rows_b.iter().skip(start_row_b).enumerate() {
        let key_parts: Vec<String> = keys_b
            .iter()
            .map(|&k| {
                row.get(k)
                    .map(values::to_display)
                    .unwrap_or_default()
                    .trim()
                    .to_string()
            })
            .collect();
        let composite_key = key_parts.join(" | ");
        if composite_key.is_empty() || key_parts.iter().all(|p| p.is_empty()) {
            continue;
        }
        let val = val_col_b
            .and_then(|c| row.get(c))
            .map(parse_numeric_cell)
            .unwrap_or(0.0);
        map_b.insert(composite_key, (start_row_b + offset + 1, val, key_parts));
    }

    let mut matched_samples = Vec::new();
    let mut zero_variance_count = 0usize;
    let mut discrepancies = Vec::new();
    let mut missing_in_b = Vec::new();
    let mut missing_in_a = Vec::new();

    let has_value_comparison = val_col_a.is_some() && val_col_b.is_some();

    for (key, (row_a, val_a, _)) in &map_a {
        if let Some((row_b, val_b, _)) = map_b.get(key) {
            if has_value_comparison {
                let diff = val_b - val_a;
                if diff.abs() <= tolerance {
                    zero_variance_count += 1;
                    if matched_samples.len() < 20 {
                        matched_samples.push(json!({
                            "key": key,
                            "baseline_row": row_a,
                            "comparison_row": row_b,
                            "value": val_a,
                        }));
                    }
                } else {
                    discrepancies.push(json!({
                        "key": key,
                        "baseline_row": row_a,
                        "comparison_row": row_b,
                        "baseline_value": val_a,
                        "comparison_value": val_b,
                        "variance": diff,
                    }));
                }
            } else {
                zero_variance_count += 1;
                if matched_samples.len() < 20 {
                    matched_samples.push(json!({
                        "key": key,
                        "baseline_row": row_a,
                        "comparison_row": row_b,
                    }));
                }
            }
        } else {
            missing_in_b.push(json!({
                "key": key,
                "baseline_row": row_a,
                "baseline_value": val_a,
            }));
        }
    }

    for (key, (row_b, val_b, _)) in &map_b {
        if !map_a.contains_key(key) {
            missing_in_a.push(json!({
                "key": key,
                "comparison_row": row_b,
                "comparison_value": val_b,
            }));
        }
    }

    let total_baseline = map_a.len();
    let total_comparison = map_b.len();
    let total_matched = zero_variance_count + discrepancies.len();
    let agreement_pct = if total_matched > 0 {
        (zero_variance_count as f64 / total_matched as f64) * 100.0
    } else {
        0.0
    };

    let summary = format!(
        "Reconciliation of {} vs {}: {} matched ({:.1}% match rate), {} value discrepancies, {} missing in comparison ({}), {} missing in baseline ({})",
        path_a, path_b, zero_variance_count, agreement_pct, discrepancies.len(), missing_in_b.len(), path_b, missing_in_a.len(), path_a
    );

    Ok((
        summary,
        json!({
            "baseline": path_a,
            "comparison": path_b,
            "total_baseline_records": total_baseline,
            "total_comparison_records": total_comparison,
            "matched_zero_variance_count": zero_variance_count,
            "discrepancy_count": discrepancies.len(),
            "missing_in_comparison_count": missing_in_b.len(),
            "missing_in_baseline_count": missing_in_a.len(),
            "discrepancies": discrepancies.into_iter().take(100).collect::<Vec<_>>(),
            "missing_in_comparison": missing_in_b.into_iter().take(100).collect::<Vec<_>>(),
            "missing_in_baseline": missing_in_a.into_iter().take(100).collect::<Vec<_>>(),
            "matched_samples": matched_samples,
        }),
    ))
}

/// Audit worksheet for accounting anomalies, suspicious entries, and red flags.
pub fn scan_audit_anomalies(workspace: &Workspace, args: &Args) -> Handled {
    let workbook = open(workspace, args)?;
    let index = sheet_index(&workbook, args)?;
    let sheet = &workbook.worksheets[index];
    let range = used_range(sheet, args)?;

    let rows = sheet.range_values(&range).map_err(err)?;
    if rows.is_empty() {
        return Ok((
            format!(
                "Audit scan for {} sheet '{}': range {} is empty",
                args.require_str("path").unwrap_or_default(),
                sheet.title,
                range
            ),
            json!({
                "status": "clean",
                "total_anomalies": 0,
                "anomalies": [],
            }),
        ));
    }

    let start_cell = range.split(':').next().unwrap_or("A1");
    let (start_col_letter, start_row) = ferroxl::coordinate_from_string(start_cell).map_err(err)?;
    let start_col = ferroxl::column_index_from_string(&start_col_letter).map_err(err)?;

    // Headers are in rows[0]
    let headers: Vec<String> = rows[0]
        .iter()
        .map(|c| values::to_display(c).trim().to_string())
        .collect();

    // Negative balance headers to inspect
    let neg_headers_spec = args.opt_str("negative_balance_headers");
    let mut neg_cols = std::collections::BTreeSet::new();

    if let Some(spec) = neg_headers_spec {
        if let Ok((cols, _)) = resolve_columns(&rows[0], &spec) {
            for c in cols {
                neg_cols.insert(c);
            }
        }
    } else {
        // Auto-detect cash/asset/inventory/closing headers
        for (idx, h) in headers.iter().enumerate() {
            let lower = h.to_lowercase();
            if lower.contains("cash")
                || lower.contains("bank")
                || lower.contains("closing")
                || lower.contains("stock")
                || lower.contains("inventory")
                || lower.contains("asset")
                || lower.contains("नकद")
                || lower.contains("हाथ में")
                || lower.contains("रोकड़")
                || lower.contains("बैलेंस")
                || lower.contains("शेष")
            {
                neg_cols.insert(idx);
            }
        }
    }

    let round_sum_threshold = args
        .opt_number("round_sum_threshold")
        .unwrap_or(10000.0)
        .abs();
    let high_cash_threshold = args
        .opt_number("high_value_cash_threshold")
        .unwrap_or(10000.0)
        .abs();

    let suspense_keywords_raw = args.opt_str("suspense_keywords");
    let suspense_keywords: Vec<String> = match suspense_keywords_raw {
        Some(s) => s
            .split(',')
            .map(|k| k.trim().to_lowercase())
            .filter(|k| !k.is_empty())
            .collect(),
        None => vec![
            "suspense".into(),
            "unreconciled".into(),
            "plug".into(),
            "difference".into(),
            "clearing".into(),
            "अंतर".into(),
            "उचंत".into(),
        ],
    };

    let mut anomalies = Vec::new();
    let mut critical_count = 0usize;
    let mut high_count = 0usize;
    let mut medium_count = 0usize;
    let mut low_count = 0usize;

    for (r_offset, row) in rows.iter().enumerate().skip(1) {
        let current_row_num = start_row + r_offset as u32;
        let row_text = row
            .iter()
            .map(|c| values::to_display(c).to_lowercase())
            .collect::<Vec<_>>()
            .join(" ");

        // Check if row matches suspense keyword
        let mut row_has_suspense = false;
        let mut matched_suspense_keyword = String::new();
        for kw in &suspense_keywords {
            if row_text.contains(kw) {
                row_has_suspense = true;
                matched_suspense_keyword = kw.clone();
                break;
            }
        }

        // Check if row is cash/self transaction
        let row_is_cash = row_text.contains("cash")
            || row_text.contains("self")
            || row_text.contains("नकद")
            || row_text.contains("हाथ में");

        for (c_offset, cell) in row.iter().enumerate() {
            let col_num = start_col + c_offset as u32;
            let col_letter = ferroxl::get_column_letter(col_num).unwrap_or_else(|_| "A".into());
            let coord = format!("{}{}", col_letter, current_row_num);
            let col_header = headers
                .get(c_offset)
                .cloned()
                .unwrap_or_else(|| col_letter.clone());

            // 1. Check for calculation / broken formula errors
            match cell {
                CellValue::Error(code) => {
                    critical_count += 1;
                    anomalies.push(json!({
                        "coordinate": coord,
                        "row": current_row_num,
                        "column": col_header,
                        "kind": "broken_calculation",
                        "severity": "critical",
                        "value": code,
                        "details": format!("Cell contains calculation error {}", code),
                    }));
                }
                CellValue::Formula(f)
                    if f.contains("#REF!")
                        || f.contains("#NAME?")
                        || f.contains("#VALUE!")
                        || f.contains("#DIV/0!") =>
                {
                    high_count += 1;
                    anomalies.push(json!({
                        "coordinate": coord,
                        "row": current_row_num,
                        "column": col_header,
                        "kind": "broken_formula_syntax",
                        "severity": "high",
                        "value": f,
                        "details": format!("Formula contains broken error code: {}", f),
                    }));
                }
                _ => {}
            }

            let num_val = parse_numeric_cell(cell);

            // 2. Check for negative balances in asset/cash columns
            if neg_cols.contains(&c_offset) && num_val < -0.001 {
                critical_count += 1;
                anomalies.push(json!({
                    "coordinate": coord,
                    "row": current_row_num,
                    "column": col_header.clone(),
                    "kind": "negative_asset_balance",
                    "severity": "critical",
                    "value": num_val,
                    "details": format!("Abnormal negative balance of {:.2} in asset/cash column '{}'", num_val, col_header),
                }));
            }

            // 3. Check for suspense / balancing plug entries
            if row_has_suspense && num_val.abs() > 0.001 {
                high_count += 1;
                anomalies.push(json!({
                    "coordinate": coord,
                    "row": current_row_num,
                    "column": col_header.clone(),
                    "kind": "suspense_plug_entry",
                    "severity": "high",
                    "value": num_val,
                    "details": format!("Suspense/plug entry of {:.2} detected matching keyword '{}'", num_val, matched_suspense_keyword),
                }));
            }

            // 4. Check for high-value cash transactions
            if row_is_cash && num_val >= high_cash_threshold {
                medium_count += 1;
                anomalies.push(json!({
                    "coordinate": coord,
                    "row": current_row_num,
                    "column": col_header.clone(),
                    "kind": "high_value_cash",
                    "severity": "medium",
                    "value": num_val,
                    "details": format!("Cash transaction of {:.2} exceeds statutory threshold of {:.2}", num_val, high_cash_threshold),
                }));
            }

            // 5. Check for round-sum estimates
            if num_val >= round_sum_threshold {
                let rounded = num_val.round();
                if (num_val - rounded).abs() < 0.001 {
                    let int_val = rounded as i64;
                    if int_val % 1000 == 0 {
                        low_count += 1;
                        anomalies.push(json!({
                            "coordinate": coord,
                            "row": current_row_num,
                            "column": col_header.clone(),
                            "kind": "round_sum_entry",
                            "severity": "low",
                            "value": num_val,
                            "details": format!("Round-sum entry of {:.2} (multiple of 1,000) may indicate estimated/unvouched posting", num_val),
                        }));
                    }
                }
            }
        }
    }

    let status = if anomalies.is_empty() {
        "clean"
    } else {
        "anomalies_detected"
    };
    let summary = format!(
        "Audit scan for {} sheet '{}': {} anomaly(ies) found ({} critical, {} high, {} medium, {} low)",
        args.require_str("path").unwrap_or_default(),
        sheet.title,
        anomalies.len(),
        critical_count,
        high_count,
        medium_count,
        low_count
    );

    Ok((
        summary,
        json!({
            "status": status,
            "total_anomalies": anomalies.len(),
            "by_severity": {
                "critical": critical_count,
                "high": high_count,
                "medium": medium_count,
                "low": low_count
            },
            "anomalies": anomalies
        }),
    ))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::testing;
    use crate::tools;

    #[test]
    fn list_sheets_reports_names_and_dimensions() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "sheet": "Numbers",
        }));
        let (summary, payload) = list_sheets(&workspace, &args).unwrap();
        assert!(summary.contains("2 sheets"), "{summary}");
        assert_eq!(payload["sheets"][1]["name"], json!("Numbers"));
        assert_eq!(payload["sheets"][1]["dimension"], json!("A1:B2"));
        assert_eq!(payload["sheets"][1]["cells"], json!(4));
    }

    #[test]
    fn describe_sheet_counts_each_kind_of_value() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "report.xlsx" }));
        let (_, payload) = describe_sheet(&workspace, &args).unwrap();
        assert_eq!(payload["by_type"]["number"], json!(3));
        assert_eq!(payload["by_type"]["text"], json!(2));
        assert_eq!(payload["by_type"]["formula"], json!(1));
        assert_eq!(payload["merged_ranges"], json!(["E1:F1"]));
    }

    #[test]
    fn trace_precedents_returns_what_feeds_a_cell() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "chain.xlsx", "cell": "A5" }));
        let (summary, payload) = trace_precedents(&workspace, &args).unwrap();
        // A5 reads A4, A4 reads A1:A3, so the numbers come before the formula that used them.
        assert_eq!(payload["precedents"], json!(["A1", "A2", "A3", "A4"]));
        assert!(summary.contains("A1, A2, A3, A4"), "{summary}");
        // The cell asked about is not one of its own precedents, which the payload above
        // already shows; the summary names it only as the subject of the question.
    }

    #[test]
    fn trace_precedents_says_so_when_there_are_none() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "chain.xlsx", "cell": "A1" }));
        let (summary, payload) = trace_precedents(&workspace, &args).unwrap();
        assert_eq!(payload["precedents"], json!([]));
        assert!(summary.contains("no precedents"), "{summary}");
    }

    #[test]
    fn trace_dependents_covers_the_whole_transitive_closure() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "chain.xlsx", "cell": "A1" }));
        let (summary, payload) = trace_dependents(&workspace, &args).unwrap();
        let affected: Vec<&str> = payload["dependents"]
            .as_array()
            .unwrap()
            .iter()
            .map(|c| c.as_str().unwrap())
            .collect();
        // A5 does not read A1, but it reads A4, which does. Everything downstream breaks.
        assert_eq!(affected, ["A4", "B1", "A5"]);
        assert!(summary.contains("3 formulas"), "{summary}");
    }

    #[test]
    fn a_cycle_is_reported_as_a_closed_path() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "cycle.xlsx" }));
        let (summary, payload) = check_circular_references(&workspace, &args).unwrap();
        let cycles = payload["cycles"].as_array().unwrap();
        assert_eq!(cycles.len(), 1, "{payload}");
        let cells: Vec<&str> = cycles[0]
            .as_array()
            .unwrap()
            .iter()
            .map(|c| c.as_str().unwrap())
            .collect();
        assert_eq!(cells.len(), 4, "three cells plus the return: {cells:?}");
        assert_eq!(cells.first(), cells.last(), "the path closes: {cells:?}");
        assert!(summary.contains("->"), "{summary}");
    }

    #[test]
    fn a_clean_sheet_reports_no_cycles() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "chain.xlsx" }));
        let (summary, payload) = check_circular_references(&workspace, &args).unwrap();
        assert_eq!(payload["cycles"], json!([]));
        assert!(summary.contains("No circular"), "{summary}");
    }

    #[test]
    fn the_new_tools_are_advertised_with_a_schema() {
        for name in [
            "trace_precedents",
            "trace_dependents",
            "check_circular_references",
        ] {
            let spec =
                tools::find(name).unwrap_or_else(|| panic!("{name} is not in the catalogue"));
            assert!(
                spec.input_schema["properties"]["path"].is_object(),
                "{name}"
            );
        }
        assert!(
            tools::find("trace_precedents").unwrap().input_schema["properties"]["cell"].is_object()
        );
    }

    #[test]
    fn read_cells_can_skip_the_blanks() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "range": "A1:D2",
            "include_empty": false,
        }));
        let (summary, payload) = read_cells(&workspace, &args).unwrap();
        assert!(summary.contains('5'), "{summary}");
        assert_eq!(payload["cells"].as_array().unwrap().len(), 5);
    }

    #[test]
    fn read_cells_reports_the_number_format_alongside_the_value() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "range": "A4:A4",
        }));
        let (_, payload) = read_cells(&workspace, &args).unwrap();
        assert_eq!(payload["cells"][0]["number_format"], json!("0.00%"));
        assert_eq!(payload["cells"][0]["value"]["value"], json!(0.125));
    }

    #[test]
    fn read_formulas_finds_only_formulas() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "report.xlsx" }));
        let (_, payload) = read_formulas(&workspace, &args).unwrap();
        assert_eq!(payload["formulas"].as_array().unwrap().len(), 1);
        assert_eq!(payload["formulas"][0]["cell"], json!("B2"));
    }

    #[test]
    fn search_finds_values_case_insensitively_by_default() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "query": "alpha",
        }));
        let (_, payload) = search_values(&workspace, &args).unwrap();
        assert_eq!(payload["matches"].as_array().unwrap().len(), 1);
        assert_eq!(payload["matches"][0]["cell"], json!("A1"));
    }

    #[test]
    fn search_can_be_limited_and_marks_truncation() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "query": "a",
            "max_results": 1,
        }));
        let (_, payload) = search_values(&workspace, &args).unwrap();
        assert_eq!(payload["matches"].as_array().unwrap().len(), 1);
        assert_eq!(payload["truncated"], json!(true));
    }

    #[test]
    fn summarise_measures_the_numbers_and_ignores_the_rest() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "range": "A1:C1",
        }));
        let (_, payload) = summarize_range(&workspace, &args).unwrap();
        assert_eq!(payload["numeric"], json!(2));
        assert_eq!(payload["sum"], json!(30.0));
        assert_eq!(payload["min"], json!(10.0));
        assert_eq!(payload["max"], json!(20.0));
        assert_eq!(payload["mean"], json!(15.0));
    }

    #[test]
    fn a_range_with_no_numbers_reports_no_aggregates() {
        // A sum of zero would say "the total is zero"; the truth is "there are no numbers",
        // so every aggregate is null.
        let workspace = testing::workspace();
        let args = Args::new(&json!({
            "path": "report.xlsx",
            "range": "B2:B2",
        }));
        let (summary, payload) = summarize_range(&workspace, &args).unwrap();
        assert_eq!(payload["numeric"], json!(0));
        assert_eq!(payload["sum"], Value::Null);
        assert_eq!(payload["mean"], Value::Null);
        assert_eq!(payload["min"], Value::Null);
        assert_eq!(payload["max"], Value::Null);
        assert!(summary.contains("none of them numeric"), "{summary}");
    }

    #[test]
    fn csv_export_quotes_only_what_needs_it() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "report.xlsx", "range": "A1:C1" }));
        let (_, payload) = export_csv(&workspace, &args).unwrap();
        assert_eq!(payload["csv"], json!("alpha,10,20"));
    }

    #[test]
    fn named_ranges_are_listed_with_their_destinations() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "names.xlsx" }));
        let (_, payload) = list_named_ranges(&workspace, &args).unwrap();
        let names = payload["names"].as_array().unwrap();
        assert_eq!(names[0]["name"], json!("Totals"));
        assert_eq!(
            names[0]["destinations"][0]["sheet"],
            json!("Data"),
            "{names:?}"
        );
    }

    #[test]
    fn a_missing_sheet_is_reported_with_the_names_that_exist() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "report.xlsx", "sheet": "Ghost" }));
        let error = read_cells(&workspace, &args).unwrap_err();
        assert!(error.contains("Ghost"), "{error}");
        assert!(error.contains("Data"), "{error}");
    }

    #[test]
    fn read_range_markdown_renders_table() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "report.xlsx", "range": "A1:B3" }));
        let (summary, payload) = read_range_markdown(&workspace, &args).unwrap();
        assert!(summary.contains("Markdown table"), "{summary}");
        assert!(payload["markdown"].as_str().unwrap().contains("| --- |"));
    }

    #[test]
    fn get_column_by_header_finds_column_and_reports_candidates_on_error() {
        let workspace = testing::workspace();
        let args_ok = Args::new(&json!({ "path": "report.xlsx", "name": "alpha" }));
        let (summary, payload) = get_column_by_header(&workspace, &args_ok).unwrap();
        assert_eq!(payload["column"], json!("A"));
        assert!(summary.contains("Column A"), "{summary}");

        let args_bad = Args::new(&json!({ "path": "report.xlsx", "name": "alfa" }));
        let err = get_column_by_header(&workspace, &args_bad).unwrap_err();
        assert!(err.contains("candidates"), "{err}");
    }

    #[test]
    fn diff_workbooks_detects_structural_differences() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "report.xlsx", "other_path": "chain.xlsx" }));
        let (summary, payload) = diff_workbooks(&workspace, &args).unwrap();
        assert!(summary.contains("Diff between"), "{summary}");
        assert!(
            !payload["sheets_added"].as_array().unwrap().is_empty()
                || !payload["sheets_removed"].as_array().unwrap().is_empty()
        );
    }

    #[test]
    fn evaluate_formula_computes_in_sandbox() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "report.xlsx", "formula": "=SUM(10, 25)" }));
        let (summary, payload) = evaluate_formula(&workspace, &args).unwrap();
        assert!(summary.contains("35"), "{summary}");
        assert_eq!(payload["value"]["value"], json!(35.0));
    }

    #[test]
    fn audit_health_inspects_clean_workbook() {
        let workspace = testing::workspace();
        let args = Args::new(&json!({ "path": "report.xlsx" }));
        let (summary, payload) = audit_health(&workspace, &args).unwrap();
        assert!(summary.contains("Workbook health clean"), "{summary}");
        assert_eq!(payload["status"], json!("clean"));
    }

    #[test]
    fn recalculate_workbook_computes_and_caches_values() {
        let workspace = testing::empty_workspace("recalc");
        let mut wb = ferroxl::Workbook::new();
        let sheet = wb.active_sheet_mut().unwrap();
        sheet.set("A1", ferroxl::CellValue::Number(10.0)).unwrap();
        sheet.set("A2", ferroxl::CellValue::Number(20.0)).unwrap();
        sheet
            .set("A3", ferroxl::CellValue::formula("=SUM(A1:A2)"))
            .unwrap();
        workspace.save(wb, "test_recalc.xlsx").unwrap();

        let args = Args::new(&json!({ "path": "test_recalc.xlsx" }));
        let (summary, payload) = recalculate_workbook(&workspace, &args).unwrap();
        assert!(summary.contains("1 formula(s) computed"), "{summary}");
        assert_eq!(payload["computed_count"], json!(1));
        assert_eq!(payload["unresolved_count"], json!(0));

        // Read back and verify cached value
        let reloaded = workspace
            .load("test_recalc.xlsx", ferroxl::LoadOptions::default())
            .unwrap();
        assert_eq!(
            reloaded.cached_value("Sheet1", "A3"),
            Some(&ferroxl::CellValue::Number(30.0))
        );
    }

    #[test]
    fn diff_workbooks_flags_forensic_formula_overwrites() {
        let workspace = testing::empty_workspace("forensic_diff");
        let mut wb_a = ferroxl::Workbook::new();
        let sheet_a = wb_a.active_sheet_mut().unwrap();
        sheet_a.set("A1", ferroxl::CellValue::Number(10.0)).unwrap();
        sheet_a
            .set("A2", ferroxl::CellValue::formula("=A1*2"))
            .unwrap();
        workspace.save(wb_a, "wb_a.xlsx").unwrap();

        let mut wb_b = ferroxl::Workbook::new();
        let sheet_b = wb_b.active_sheet_mut().unwrap();
        sheet_b.set("A1", ferroxl::CellValue::Number(10.0)).unwrap();
        // Overwrite formula with hardcoded literal
        sheet_b.set("A2", ferroxl::CellValue::Number(25.0)).unwrap();
        workspace.save(wb_b, "wb_b.xlsx").unwrap();

        let args = Args::new(&json!({ "path": "wb_a.xlsx", "other_path": "wb_b.xlsx" }));
        let (summary, payload) = diff_workbooks(&workspace, &args).unwrap();
        assert!(summary.contains("FORENSIC ALERT"), "{summary}");
        assert_eq!(payload["forensic_overwrites"], json!(1));
        assert_eq!(
            payload["sheet_diffs"][0]["changes"][0]["change_type"],
            json!("formula_overwritten_with_literal")
        );
    }

    #[test]
    fn reconcile_ranges_matches_records_and_detects_discrepancies() {
        let workspace = testing::empty_workspace("recon");
        // Create baseline (e.g. GSTR-2B)
        let mut wb_a = ferroxl::Workbook::new();
        let s_a = wb_a.active_sheet_mut().unwrap();
        s_a.set("A1", ferroxl::CellValue::text("Invoice_No"))
            .unwrap();
        s_a.set("B1", ferroxl::CellValue::text("GSTIN")).unwrap();
        s_a.set("C1", ferroxl::CellValue::text("Taxable_Amount"))
            .unwrap();
        s_a.set("A2", ferroxl::CellValue::text("INV-001")).unwrap();
        s_a.set("B2", ferroxl::CellValue::text("07AAAAA0000A1Z5"))
            .unwrap();
        s_a.set("C2", ferroxl::CellValue::Number(1000.0)).unwrap();
        s_a.set("A3", ferroxl::CellValue::text("INV-002")).unwrap();
        s_a.set("B3", ferroxl::CellValue::text("07AAAAA0000A1Z5"))
            .unwrap();
        s_a.set("C3", ferroxl::CellValue::Number(2000.0)).unwrap();
        s_a.set("A4", ferroxl::CellValue::text("INV-003")).unwrap();
        s_a.set("B4", ferroxl::CellValue::text("07AAAAA0000A1Z5"))
            .unwrap();
        s_a.set("C4", ferroxl::CellValue::Number(3000.0)).unwrap();
        workspace.save(wb_a, "gstr2b.xlsx").unwrap();

        // Create comparison (e.g. Purchase Register)
        let mut wb_b = ferroxl::Workbook::new();
        let s_b = wb_b.active_sheet_mut().unwrap();
        s_b.set("A1", ferroxl::CellValue::text("Bill_No")).unwrap();
        s_b.set("B1", ferroxl::CellValue::text("Party_GSTIN"))
            .unwrap();
        s_b.set("C1", ferroxl::CellValue::text("Amount")).unwrap();
        // Exact match
        s_b.set("A2", ferroxl::CellValue::text("INV-001")).unwrap();
        s_b.set("B2", ferroxl::CellValue::text("07AAAAA0000A1Z5"))
            .unwrap();
        s_b.set("C2", ferroxl::CellValue::Number(1000.0)).unwrap();
        // Discrepancy in amount
        s_b.set("A3", ferroxl::CellValue::text("INV-002")).unwrap();
        s_b.set("B3", ferroxl::CellValue::text("07AAAAA0000A1Z5"))
            .unwrap();
        s_b.set("C3", ferroxl::CellValue::Number(1995.0)).unwrap();
        // INV-003 is missing in Purchase Register, and INV-004 is extra
        s_b.set("A4", ferroxl::CellValue::text("INV-004")).unwrap();
        s_b.set("B4", ferroxl::CellValue::text("07BBBBB0000B1Z6"))
            .unwrap();
        s_b.set("C4", ferroxl::CellValue::Number(4000.0)).unwrap();
        workspace.save(wb_b, "books.xlsx").unwrap();

        let args = Args::new(&json!({
            "path_a": "gstr2b.xlsx",
            "path_b": "books.xlsx",
            "key_columns_a": "Invoice_No,GSTIN",
            "key_columns_b": "Bill_No,Party_GSTIN",
            "value_column_a": "Taxable_Amount",
            "value_column_b": "Amount",
            "tolerance": 0.05
        }));
        let (summary, payload) = reconcile_ranges(&workspace, &args).unwrap();
        assert!(summary.contains("Reconciliation of"), "{summary}");
        assert_eq!(payload["matched_zero_variance_count"], json!(1));
        assert_eq!(payload["discrepancy_count"], json!(1));
        assert_eq!(payload["missing_in_comparison_count"], json!(1));
        assert_eq!(payload["missing_in_baseline_count"], json!(1));
    }

    #[test]
    fn scan_audit_anomalies_detects_accounting_red_flags() {
        let workspace = testing::workspace();
        let mut wb = ferroxl::Workbook::new();
        let s = wb.active_sheet_mut().unwrap();
        s.set("A1", ferroxl::CellValue::text("Particulars"))
            .unwrap();
        s.set("B1", ferroxl::CellValue::text("Cash Balance"))
            .unwrap();
        s.set("C1", ferroxl::CellValue::text("Narration")).unwrap();

        // Row 2: Negative cash balance
        s.set("A2", ferroxl::CellValue::text("Closing Cash"))
            .unwrap();
        s.set("B2", ferroxl::CellValue::Number(-500.0)).unwrap();
        s.set("C2", ferroxl::CellValue::text("Cash in hand"))
            .unwrap();

        // Row 3: Suspense plug entry
        s.set("A3", ferroxl::CellValue::text("Unreconciled plug"))
            .unwrap();
        s.set("B3", ferroxl::CellValue::Number(95216.0)).unwrap();
        s.set("C3", ferroxl::CellValue::text("Difference to balance"))
            .unwrap();

        // Row 4: High value cash self withdrawal
        s.set("A4", ferroxl::CellValue::text("Self Withdrawal"))
            .unwrap();
        s.set("B4", ferroxl::CellValue::Number(40000.0)).unwrap();
        s.set("C4", ferroxl::CellValue::text("Paid by CASH to SELF"))
            .unwrap();

        workspace.save(wb, "audit_test.xlsx").unwrap();

        let args = Args::new(&json!({
            "path": "audit_test.xlsx",
            "round_sum_threshold": 10000.0,
            "high_value_cash_threshold": 10000.0,
        }));
        let (summary, payload) = scan_audit_anomalies(&workspace, &args).unwrap();
        assert!(summary.contains("anomaly(ies) found"), "{summary}");
        assert_eq!(payload["status"], json!("anomalies_detected"));
        assert!(payload["total_anomalies"].as_u64().unwrap() >= 3);
    }
}
