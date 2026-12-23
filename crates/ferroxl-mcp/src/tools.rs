//! The catalogue of tools this server exposes, and the argument helpers used to read
//! them.
//!
//! Every tool carries a JSON Schema for its arguments. The schemas are the contract with
//! the model, so they are written out in full rather than generated: a missing
//! description here shows up as a tool the agent refuses to call.

use std::sync::OnceLock;

use serde_json::{json, Value};

/// One callable tool.
#[derive(Debug, Clone)]
pub struct ToolSpec {
    /// The name the model sends in `tools/call`.
    pub name: &'static str,
    /// What the tool does, and when to prefer it over its neighbours.
    pub description: &'static str,
    /// The JSON Schema for the arguments object.
    pub input_schema: Value,
}

impl ToolSpec {
    /// Render the spec in the shape `tools/list` expects.
    pub fn to_json(&self) -> Value {
        json!({
            "name": self.name,
            "description": self.description,
            "inputSchema": self.input_schema,
        })
    }
}

/// Look a tool up by name.
pub fn find(name: &str) -> Option<&'static ToolSpec> {
    catalogue().iter().find(|tool| tool.name == name)
}

/// Every tool, in the order they are advertised to the client.
///
/// The catalogue is built once and kept, because `tools/list` is asked for on every
/// connection and the schemas are not cheap to assemble.
pub fn catalogue() -> &'static [ToolSpec] {
    static CATALOGUE: OnceLock<Vec<ToolSpec>> = OnceLock::new();
    CATALOGUE.get_or_init(build_catalogue)
}

fn build_catalogue() -> Vec<ToolSpec> {
    vec![
        // -- Inspection -----------------------------------------------------------------
        ToolSpec {
            name: "list_sheets",
            description: "List the sheets in a workbook with their index, visibility, used \
                          range and cell count. Start here when you do not know what a file \
                          contains.",
            input_schema: object(
                &[
                    ("path", string("Path to the .xlsx or .xlsm file, relative to the workspace root.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "describe_sheet",
            description: "Describe one sheet in detail: dimensions, how many cells hold each \
                          kind of value, merged ranges, freeze panes, the autofilter, data \
                          validations, conditional formats, comments, charts and images. Use \
                          this to plan an edit before making it.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "read_cells",
            description: "Read a rectangular range of cells. Returns each cell's coordinate, \
                          value, data type and number format. Use an A1 range such as \
                          \"A1:D20\"; omit `range` to read the sheet's used range. Optionally \
                          pass `filter` to keep only matching rows plus the header row.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range, for example \"B2:F40\". Defaults to the used range.")),
                    ("include_empty", boolean("Include cells with no value. Defaults to true.")),
                    (
                        "evaluate",
                        boolean(
                            "When true, evaluate formulas in memory without saving and return \
                             both `cached` (file `<v>`) and `computed` side-by-side along with \
                             any `unresolved_reason`.",
                        ),
                    ),
                    (
                        "format",
                        enum_of(
                            &["cells", "matrix"],
                            "\"cells\" (default) returns per-cell metadata objects; \
                             \"matrix\" returns a compact 2D `values` array (~30x fewer tokens).",
                        ),
                    ),
                    (
                        "filter",
                        object(
                            &[
                                ("column", string("Header name or column letter to filter on.")),
                                (
                                    "op",
                                    enum_of(
                                        &[
                                            "eq",
                                            "neq",
                                            "gt",
                                            "gte",
                                            "lt",
                                            "lte",
                                            "contains",
                                            "startswith",
                                            "endswith",
                                            "is_empty",
                                            "not_empty",
                                        ],
                                        "Comparison operator. Defaults to \"eq\".",
                                    ),
                                ),
                                ("value", value("Comparison value (ignored for is_empty/not_empty).")),
                            ],
                            &["column"],
                        ),
                    ),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "read_formulas",
            description: "List the formula cells in a range together with the formula text. \
                          Formulas are not evaluated: the value returned is what the file \
                          cached when it was last saved by Excel.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range to search. Defaults to the used range.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "trace_precedents",
            description: "List every cell that feeds a cell, transitively, in the order a \
                          recalculation would visit them. Use before overwriting a formula \
                          cell, to find out what its value is actually built from.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("cell", string("A single coordinate, for example \"D10\".")),
                ],
                &["path", "cell"],
            ),
        },
        ToolSpec {
            name: "trace_dependents",
            description: "List every formula that reads a cell, transitively, and would \
                          therefore go stale if the cell changed. Use before editing a value \
                          to see the blast radius.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("cell", string("A single coordinate, for example \"B2\".")),
                ],
                &["path", "cell"],
            ),
        },
        ToolSpec {
            name: "check_circular_references",
            description: "Report every circular reference in a sheet as a closed path such \
                          as A1 -> B1 -> C1 -> A1. Excel refuses to calculate a workbook with \
                          a cycle, so this is worth running before trusting a file you did \
                          not create.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "add_data_bar",
            description: "Add a data-bar conditional format: a bar drawn behind each cell \
                          in a range, scaled between two thresholds. Use when a column of \
                          numbers needs magnitude shown in place rather than read.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range to apply the rule to, e.g. \"B2:B200\".")),
                    ("color", string("Bar colour as RRGGBB, e.g. \"638EC6\". Defaults to Excel's blue.")),
                    ("start_type", string("Lowest threshold kind: \"min\", \"num\" or \"percent\".")),
                    ("start_value", string("Lowest threshold's value.")),
                    ("end_type", string("Highest threshold kind: \"max\", \"num\" or \"percent\".")),
                    ("end_value", string("Highest threshold's value.")),
                    ("show_value", boolean("Whether the cell's value stays visible beside the bar.")),
                ],
                &["path", "range"],
            ),
        },
        ToolSpec {
            name: "add_icon_set",
            description: "Add an icon-set conditional format: three or more icons lit \
                          according to a value's position in the range. Use for at-a-glance \
                          status where a bar's precision does not matter.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range to apply the rule to.")),
                    ("style", string("Icon set name, e.g. \"3TrafficLights1\" or \"3Arrows\".")),
                    ("percent", boolean("Whether the thresholds are percentages rather than counts.")),
                    ("reverse", boolean("Whether to reverse the icon order.")),
                    ("show_value", boolean("Whether the cell's value stays visible beside the icons.")),
                ],
                &["path", "range"],
            ),
        },
        ToolSpec {
            name: "add_table",
            description: "Define an Excel table (ListObject) over a range, reading its column \
                          names from the header row. Use for filtering, banding and \
                          structured references such as =SUM(Total[Sales]).",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range the table covers, e.g. \"A1:C100\".")),
                    ("name", string("Table name. May not contain a space.")),
                    ("style", string("Built-in style name, e.g. \"TableStyleMedium9\".")),
                    ("header_row", boolean("Whether the first row holds the column names.")),
                    ("totals_row", boolean("Whether to show a totals row.")),
                    ("show_totals", boolean("Whether to show a totals row (alias for totals_row).")),
                    ("total_functions", map_object("Map of column name to totals function ('sum', 'average', 'count', 'min', 'max').")),
                ],
                &["path", "range", "name"],
            ),
        },
        ToolSpec {
            name: "describe_table",
            description: "Describe an Excel table: its range, columns, header and totals \
                          settings, and style. Use before editing one, and to answer which \
                          cells a structured reference covers.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("name", string("Table name.")),
                ],
                &["path", "name"],
            ),
        },
        ToolSpec {
            name: "set_gradient_fill",
            description: "Fill a cell or range with a two-colour gradient. Use when a single \
                          flat colour would lose information a gradient shows.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range to fill.")),
                    ("start_color", string("First colour as RRGGBB.")),
                    ("end_color", string("Second colour as RRGGBB.")),
                    ("direction", string("Either linear or path. A path gradient radiates from the centre.")),
                ],
                &["path", "range", "start_color", "end_color"],
            ),
        },
        ToolSpec {
            name: "search_values",
            description: "Search a sheet for text. Returns matching cells with their \
                          coordinates and surrounding row context, which is usually enough to \
                          answer a question without reading the whole sheet.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("query", string("Text to look for. Case-insensitive unless case_sensitive is set.")),
                    ("case_sensitive", boolean("Match case exactly. Defaults to false.")),
                    ("match_formulas", boolean("Also search formula text, not just values. Defaults to true.")),
                    ("max_results", integer("Stop after this many matches. Defaults to 100.")),
                ],
                &["path", "query"],
            ),
        },
        ToolSpec {
            name: "summarize_range",
            description: "Compute count, numeric count, sum, mean, min, max and blank count for \
                          a range. Use this instead of reading a large numeric block just to \
                          describe it.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range. Defaults to the used range.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "list_comments",
            description: "List the cell comments in a sheet, with their author and text.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "list_named_ranges",
            description: "List the workbook's defined names and the ranges or values they point at.",
            input_schema: object(
                &[("path", string("Path to the workbook."))],
                &["path"],
            ),
        },
        ToolSpec {
            name: "export_csv",
            description: "Render a range as RFC 4180 CSV text. Cheaper than reading cells when \
                          you only need the data to paste somewhere else.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range. Defaults to the used range.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "read_range_markdown",
            description: "Read a rectangular range of cells formatted as a clean, compact                           GitHub-flavored Markdown table. Greatly reduces token usage compared                           to reading individual cell objects.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range, e.g. \"A1:E20\". Defaults to used range.")),
                    ("headers", boolean("Treat the first row of the range as table headers. Defaults to true.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "get_column_by_header",
            description: "Locate a column by its header label and return all values in that                           column. If no exact match is found, returns helpful candidate suggestions                           instead of guessing.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("name", string("The column header label to look for, e.g. \"Revenue\" or \"Total\".")),
                    ("header_row", integer("1-based row index containing the column headers. Defaults to 1.")),
                ],
                &["path", "name"],
            ),
        },
        ToolSpec {
            name: "diff_workbooks",
            description: "Perform a structural diff between two workbooks, identifying added,                           removed, or modified sheets, cells, formulas, and values.",
            input_schema: object(
                &[
                    ("path", string("Path to the first (baseline) workbook.")),
                    ("other_path", string("Path to the second (comparison) workbook.")),
                ],
                &["path", "other_path"],
            ),
        },
        ToolSpec {
            name: "evaluate_formula",
            description: "Evaluate a spreadsheet formula against an existing workbook without                           changing any cells or persisting modifications to disk.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("formula", string("Formula to evaluate, with or without leading = (e.g. \"=SUM(A1:A10)\").")),
                ],
                &["path", "formula"],
            ),
        },
        ToolSpec {
            name: "audit_health",
            description: "Audit workbook integrity: identifies formula errors (#REF!, #NAME?, #DIV/0!),                           circular calculation references, and phantom styled empty ranges.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name to inspect. Defaults to inspecting all sheets.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "recalculate_workbook",
            description: "Evaluate formulas in dependency order and cache computed values in \
                          <v> tags, returning a detailed audit report of computed and unresolved formulas.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("dry_run", boolean("If true, recalculates in-memory and returns the report without writing changes to disk. Defaults to false.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "reconcile_ranges",
            description: "Cross-reconcile two workbooks or sheets on composite key columns \
                          (e.g. matching GSTR-2B against Purchase Register on [Invoice_No, GSTIN]) \
                          reporting zero-variance matches, value discrepancies, and missing entries.",
            input_schema: object(
                &[
                    ("path_a", string("Path to primary baseline workbook (e.g. GSTR-2B or Bank Statement).")),
                    ("path_b", string("Path to comparison workbook (e.g. Purchase Register or Cash Book).")),
                    ("sheet_a", string("Sheet name in workbook A. Defaults to the first sheet.")),
                    ("sheet_b", string("Sheet name in workbook B. Defaults to the first sheet.")),
                    ("range_a", string("Cell range in sheet A. Defaults to the used range.")),
                    ("range_b", string("Cell range in sheet B. Defaults to the used range.")),
                    ("key_columns_a", string("Comma-separated key column names or letters in sheet A (e.g. 'Invoice_No,GSTIN' or 'Invoice').")),
                    ("key_columns_b", string("Comma-separated key column names or letters in sheet B matching key_columns_a.")),
                    ("value_column_a", string("Optional numeric value column in sheet A to compare (e.g. 'Taxable_Amount' or 'Amount').")),
                    ("value_column_b", string("Optional numeric value column in sheet B to compare.")),
                    ("tolerance", number("Maximum allowable variance for matching values. Defaults to 0.01.")),
                ],
                &["path_a", "path_b", "key_columns_a", "key_columns_b"],
            ),
        },
        ToolSpec {
            name: "scan_audit_anomalies",
            description: "Audit worksheet for accounting anomalies, suspicious entries, and red flags: \
                          negative balances in asset/cash columns, suspense/unreconciled plug items, \
                          high-value cash transactions exceeding statutory thresholds, round-sum \
                          estimates, and broken calculation errors.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet to audit. Defaults to the first sheet.")),
                    ("range", string("Cell range to audit. Defaults to the used range.")),
                    ("negative_balance_headers", string("Comma-separated column names or letters that must never be negative (e.g. 'Cash, Bank, Closing Balance, Stock'). Flags negative numbers in these columns.")),
                    ("round_sum_threshold", number("Minimum amount to flag as suspicious round-sum entry (multiples of 1,000, 5,000, 10,000). Defaults to 10000.0.")),
                    ("suspense_keywords", string("Comma-separated keywords identifying balancing plugs (e.g. 'suspense, plug, unreconciled, difference, clearing'). Defaults to standard audit plug terms.")),
                    ("high_value_cash_threshold", number("Threshold to flag high-value cash/self transactions (e.g. Section 40A(3) 10000.0 or CBO petty cash 2000.0). Defaults to 10000.0.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "sql_query",
            description: "Run in-process SQL queries directly over worksheet tables and cell ranges \
                          supporting SELECT (with expressions, aliases, COUNT, SUM, AVG, MIN, MAX), \
                          FROM [Sheet] or [Sheet!Range], WHERE (comparisons, LIKE, IN, IS NULL, AND, OR), \
                          GROUP BY, HAVING, ORDER BY [ASC|DESC], and LIMIT / OFFSET.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("query", string("SQL query string (e.g. 'SELECT Narration, SUM(Amount) as Total FROM [FY] WHERE Amount > 1000 GROUP BY Narration ORDER BY Total DESC LIMIT 10').")),
                    ("sheet", string("Default sheet name if not specified in the FROM clause.")),
                    ("range", string("Default cell range if not specified in the FROM clause. Defaults to the used range.")),
                ],
                &["path", "query"],
            ),
        },
        // -- Structure ------------------------------------------------------------------
        ToolSpec {
            name: "create_workbook",
            description: "Create a new workbook with the given sheet names. Refuses to \
                          overwrite an existing file unless overwrite is true.",
            input_schema: object(
                &[
                    ("path", string("Path for the new .xlsx file.")),
                    ("sheets", strings("Sheet names, in order. Defaults to a single \"Sheet\".")),
                    ("overwrite", boolean("Replace the file if it already exists. Defaults to false.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "add_sheet",
            description: "Add a sheet to an existing workbook, optionally at a given position.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("title", string("Name for the new sheet. Must be unique in the workbook.")),
                    ("index", integer("Zero-based position. Appended to the end when omitted.")),
                ],
                &["path", "title"],
            ),
        },
        ToolSpec {
            name: "remove_sheet",
            description: "Delete a sheet. The workbook must keep at least one sheet, so this \
                          fails on a single-sheet workbook.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet to delete.")),
                ],
                &["path", "sheet"],
            ),
        },
        ToolSpec {
            name: "rename_sheet",
            description: "Rename a sheet, keeping its position in the workbook.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Current sheet name.")),
                    ("title", string("New sheet name.")),
                ],
                &["path", "sheet", "title"],
            ),
        },
        ToolSpec {
            name: "merge_cells",
            description: "Merge a range into a single cell, keeping the top-left value.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range to merge, for example \"A1:C1\".")),
                ],
                &["path", "range"],
            ),
        },
        ToolSpec {
            name: "unmerge_cells",
            description: "Split a previously merged range back into individual cells.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range to unmerge.")),
                ],
                &["path", "range"],
            ),
        },
        ToolSpec {
            name: "freeze_panes",
            description: "Freeze the rows and columns above and to the left of a cell, or unfreeze \
                          by passing no cell.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("cell", string("Cell to freeze at, for example \"B2\". Omit to unfreeze.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "set_auto_filter",
            description: "Set or clear a sheet's autofilter range. The range should cover \
                          the header row and every row the filter applies to.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range to filter, for example \"A1:F100\". Omit to clear.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "add_named_range",
            description: "Define a named range such as `Total` pointing at a sheet range.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("name", string("The name, without spaces or punctuation Excel forbids.")),
                    ("sheet", string("Sheet the range lives on.")),
                    ("range", string("A1 range, for example \"A1:A100\".")),
                    ("scope", string("Sheet name to scope the name to. Workbook-scoped when omitted.")),
                ],
                &["path", "name", "sheet", "range"],
            ),
        },
        // -- Values ---------------------------------------------------------------------
        ToolSpec {
            name: "set_cell",
            description: "Write a single cell. A value beginning with '=' is stored as a formula, \
                          \"YYYY-MM-DD\" as a date, \"YYYY-MM-DDTHH:MM:SS\" as a timestamp, a \
                          trailing '%' as a percentage, and anything else as text.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("cell", string("Cell coordinate, for example \"C7\".")),
                    ("value", value("The value to store.")),
                ],
                &["path", "cell", "value"],
            ),
        },
        ToolSpec {
            name: "write_cells",
            description: "Write a block of values starting at a cell. `rows` is a list of rows, \
                          each a list of values, written left to right.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("start", string("Coordinate of the top-left cell, for example \"A1\".")),
                    ("start_cell", string("Alias for start.")),
                    ("rows", array("Rows of values, outermost is the row.", object(&[], &[]))),
                    ("values", array("Alias for rows.", object(&[], &[]))),
                ],
                &["path", "start", "rows"],
            ),
        },
        ToolSpec {
            name: "write_range",
            description: "Write a 2D matrix of values starting at a top-left cell coordinate, \
                          optimized for high-density tabular writes like cash books and journals.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("start_cell", string("Coordinate of top-left cell, e.g. \"A1\". Also accepts \"start\".")),
                    ("start", string("Alias for start_cell.")),
                    ("values", array("2D array of rows, each containing cell values. Also accepts \"rows\".", object(&[], &[]))),
                    ("rows", array("Alias for values.", object(&[], &[]))),
                ],
                &["path", "start_cell", "values"],
            ),
        },
        ToolSpec {
            name: "append_row",
            description: "Append one row of values below the last row that has data. Values are \
                          placed in the columns given, so 0 is column A.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("values", strings("Values in column order.")),
                ],
                &["path", "values"],
            ),
        },
        ToolSpec {
            name: "clear_cells",
            description: "Remove the values in a range. Formatting and comments are left alone.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range to clear.")),
                ],
                &["path", "range"],
            ),
        },
        // -- Layout ---------------------------------------------------------------------
        ToolSpec {
            name: "set_column_width",
            description: "Set the width of one column or a span of columns, in Excel's character \
                          units (roughly the width of one digit).",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("columns", string("A column, or a span such as \"B:D\".")),
                    ("width", number("Width in character units.")),
                ],
                &["path", "columns", "width"],
            ),
        },
        ToolSpec {
            name: "autofit_columns",
            description: "Automatically calculate and adjust column widths based on maximum \
                          cell text length across all rows in the sheet.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("min_width", number("Minimum column width in characters. Defaults to 10.0.")),
                    ("padding", number("Padding in characters added to the max content length. Defaults to 2.0.")),
                    ("max_width", number("Maximum allowable column width in characters. Defaults to 60.0.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "set_row_height",
            description: "Set the height of one row or a span of rows, in points.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("rows", string("A row number, or a span such as \"3:5\".")),
                    ("height", number("Height in points. 72 points is one inch.")),
                ],
                &["path", "rows", "height"],
            ),
        },
        ToolSpec {
            name: "set_header_footer",
            description: "Set the printed header and footer. Sections are introduced with &L, &C \
                          and &R, and &P, &N and &D insert the page number, page count and date.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("left_header", string("Left header text.")),
                    ("center_header", string("Centre header text.")),
                    ("right_header", string("Right header text.")),
                    ("left_footer", string("Left footer text.")),
                    ("center_footer", string("Centre footer text.")),
                    ("right_footer", string("Right footer text.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "add_hyperlink",
            description: "Attach a hyperlink to a cell. A cell with no text of its own is given \
                          the target as its display text.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("cell", string("Cell coordinate.")),
                    ("target", string("URL or file path.")),
                    ("display", string("Text to show. Defaults to the target.")),
                ],
                &["path", "cell", "target"],
            ),
        },
        // -- Formatting -----------------------------------------------------------------
        ToolSpec {
            name: "style_cells",
            description: "Apply a font, fill, border, alignment or number format to a range. Only \
                          the keys you pass are changed, so this composes with earlier calls.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range to style.")),
                    ("style", object_style()),
                ],
                &["path", "range", "style"],
            ),
        },
        ToolSpec {
            name: "set_number_format",
            description: "Set the number format of a range, for example \"0.00%\", \"#,##0\" or \
                          \"yyyy-mm-dd\". A cell that looks like a date only becomes a date when \
                          its format says so.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range to format.")),
                    ("format", string("A number format code.")),
                ],
                &["path", "range", "format"],
            ),
        },
        ToolSpec {
            name: "add_data_validation",
            description: "Restrict what may be typed into a range: a list, a whole number, a \
                          decimal, a date, a length, or a custom formula.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range the rule covers.")),
                    ("type", enum_of(&["list", "whole", "decimal", "date", "time", "textLength", "custom"], "The kind of rule.")),
                    ("formula1", string("The first bound, or a comma-separated list for type \"list\".")),
                    ("formula2", string("The second bound, for ranges such as \"between\".")),
                    ("operator", string("For two-bound rules: between, notBetween, equal, notEqual, greaterThan, lessThan, greaterThanOrEqual, lessThanOrEqual.")),
                    ("allow_blank", boolean("Accept an empty cell. Defaults to true.")),
                    ("error_message", string("Message shown when the value is rejected.")),
                    ("prompt_message", string("Message shown when the cell is selected.")),
                ],
                &["path", "range", "type", "formula1"],
            ),
        },
        ToolSpec {
            name: "add_conditional_format",
            description: "Add a conditional format to a range: highlight cells that compare a \
                          certain way against a value, cells matching a formula, or a colour scale.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range the rule covers.")),
                    ("kind", enum_of(&["cellIs", "formula", "colorScale"], "The kind of rule.")),
                    ("operator", string("For cellIs: greaterThan, lessThan, between, equal, and the not- variants.")),
                    ("formula", string("The value to compare against, or the formula for kind \"formula\".")),
                    ("second_formula", string("The upper bound when operator is \"between\".")),
                    ("font_color", string("ARGB colour for matching text, for example \"FF9C0006\".")),
                    ("fill_color", string("ARGB colour for the matching background, for example \"FFFFC7CE\".")),
                    ("bold", boolean("Make matching text bold.")),
                    ("start_color", string("Colour at the low end of a colour scale.")),
                    ("mid_color", string("Colour at the midpoint of a colour scale.")),
                    ("end_color", string("Colour at the high end of a colour scale.")),
                ],
                &["path", "range", "kind"],
            ),
        },
        // -- Media and annotations -------------------------------------------------------
        ToolSpec {
            name: "add_chart",
            description: "Add a chart to a sheet. Give the category range and one or more series \
                          as A1 ranges; the axis bounds are computed from the data. openpyxl \
                          does not read charts back, so a reloaded workbook will not list it.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet to draw on. Defaults to the first sheet.")),
                    ("type", enum_of(&["bar", "line", "scatter", "pie"], "The chart type.")),
                    ("anchor", string("Top-left cell of the chart, for example \"E2\".")),
                    ("title", string("Chart title.")),
                    ("categories", string("A1 range holding the category labels, for example \"A2:A8\".")),
                    ("series", array("One entry per series.", series_schema())),
                    ("width", number("Chart width in centimetres. Defaults to 15.")),
                    ("height", number("Chart height in centimetres. Defaults to 7.5.")),
                ],
                &["path", "type", "anchor", "series"],
            ),
        },
        ToolSpec {
            name: "add_image",
            description: "Embed a PNG image on a sheet, anchored at a cell.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet to draw on. Defaults to the first sheet.")),
                    ("image_path", string("Path to a .png file, relative to the workspace root.")),
                    ("anchor", string("Top-left cell for the image, for example \"E2\".")),
                    ("width", number("Width in centimetres. Defaults to the image's own size.")),
                    ("height", number("Height in centimetres. Defaults to the image's own size.")),
                ],
                &["path", "image_path", "anchor"],
            ),
        },
        ToolSpec {
            name: "add_comment",
            description: "Attach a note to a cell. Pass an empty text to remove an existing comment.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("cell", string("Cell coordinate.")),
                    ("text", string("The note. An empty string removes the note.")),
                    ("author", string("Who is annotating. Defaults to \"ferroxl-mcp\".")),
                ],
                &["path", "cell", "text"],
            ),
        },
        // -- Sessions & batch editing ---------------------------------------------------
        ToolSpec {
            name: "open_session",
            description: "Open a workbook into the in-memory session cache so subsequent reads \
                          and edits avoid re-parsing and re-writing the zip archive on every call.",
            input_schema: object(
                &[("path", string("Path to the workbook."))],
                &["path"],
            ),
        },
        ToolSpec {
            name: "save_session",
            description: "Flush an open session workbook to disk. Set `close: true` to also \
                          release it from memory.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("close", boolean("Also close the session after saving. Defaults to false.")),
                    (
                        "recalculate",
                        boolean(
                            "When true, recalculate formulas in topological order and cache `<v>` \
                             values before writing to disk. Defaults to false.",
                        ),
                    ),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "close_session",
            description: "Close an open session workbook without writing to disk. Refuses if \
                          there are unsaved changes unless `discard: true` is passed.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("discard", boolean("Discard unsaved changes. Defaults to false.")),
                ],
                &["path"],
            ),
        },
        ToolSpec {
            name: "list_sessions",
            description: "List all workbooks currently held in the in-memory session cache and \
                          whether each has unsaved changes.",
            input_schema: object(
                &[(
                    "dirty_only",
                    boolean("When true, only return sessions with unsaved changes."),
                )],
                &[],
            ),
        },
        // -- Sorting --------------------------------------------------------------------
        ToolSpec {
            name: "sort_range",
            description: "Sort rows in a rectangular range in place by a column header, column \
                          letter, or 1-based column offset, preserving cell values and styles. \
                          Empty cells always sort last.",
            input_schema: object(
                &[
                    ("path", string("Path to the workbook.")),
                    ("sheet", string("Sheet name. Defaults to the first sheet.")),
                    ("range", string("A1 range to sort. Defaults to the sheet's used range.")),
                    ("by", string("Column header name, column letter (e.g. \"B\"), or 1-based offset within the range.")),
                    ("descending", boolean("Sort descending instead of ascending. Defaults to false.")),
                    ("has_header", boolean("Treat the first row of the range as a fixed header. Defaults to true.")),
                    ("case_sensitive", boolean("Case-sensitive text sort. Defaults to false.")),
                ],
                &["path", "by"],
            ),
        },
    ]
}

/// Logical group name for a tool, used by compact/grouped tool discovery.
pub fn group_of(name: &str) -> &'static str {
    match name {
        "open_session" | "save_session" | "close_session" | "list_sessions" => "session",
        "create_workbook" | "add_sheet" | "remove_sheet" | "rename_sheet" | "merge_cells"
        | "unmerge_cells" | "freeze_panes" | "set_auto_filter" | "add_named_range" => "structure",
        "set_cell" | "write_cells" | "write_range" | "append_row" | "clear_cells"
        | "sort_range" => "values",
        "set_column_width" | "autofit_columns" | "set_row_height" | "set_header_footer"
        | "add_hyperlink" => "layout",
        "style_cells"
        | "set_number_format"
        | "add_data_validation"
        | "add_conditional_format"
        | "add_data_bar"
        | "add_icon_set"
        | "set_gradient_fill" => "format",
        "add_chart" | "add_image" | "add_comment" => "media",
        _ => "inspect",
    }
}

/// Compact meta-tool catalogue advertised when `--compact` / `FERROXL_COMPACT=1` is enabled.
///
/// Reduces upfront `tools/list` context usage from ~57 full schemas to 3 small meta-tools.
pub fn compact_catalogue() -> Vec<ToolSpec> {
    vec![
        ToolSpec {
            name: "list_tool_groups",
            description: "List ferroxl tool groups and their tool names with short summaries. \
                          Use this first in compact mode to discover available tools.",
            input_schema: object(
                &[(
                    "group",
                    string("Optional group filter: session, inspect, structure, values, layout, format, media."),
                )],
                &[],
            ),
        },
        ToolSpec {
            name: "describe_tool",
            description: "Return the full JSON Schema definition for a named tool (or list of \
                          tool names) from the ferroxl catalogue.",
            input_schema: object(
                &[
                    ("name", string("Single tool name to inspect.")),
                    ("names", strings("Multiple tool names to inspect.")),
                ],
                &[],
            ),
        },
        ToolSpec {
            name: "call_tool",
            description: "Invoke any ferroxl tool by name with its JSON arguments object.",
            input_schema: object(
                &[
                    ("name", string("Exact tool name from list_tool_groups.")),
                    ("arguments", map_object("JSON arguments matching the tool's schema.")),
                ],
                &["name"],
            ),
        },
    ]
}

/// The style object accepted by `style_cells`.
fn object_style() -> Value {
    json!({
        "type": "object",
        "description": "Only the keys present are changed.",
        "properties": {
            "bold": boolean("Bold text."),
            "italic": boolean("Italic text."),
            "underline": string("\"single\", \"double\" or \"none\"."),
            "font_size": number("Font size in points."),
            "font_name": string("Font family, for example \"Calibri\"."),
            "font_color": string("ARGB colour for the text, for example \"FF000000\"."),
            "fill_color": string("ARGB solid background colour, for example \"FFFFFF00\"."),
            "number_format": string("Number format code, for example \"0.00%\"."),
            "horizontal": string("\"left\", \"center\", \"right\" or \"general\"."),
            "vertical": string("\"top\", \"center\", \"bottom\"."),
            "wrap_text": boolean("Wrap long text within the cell."),
            "indent": integer("Left indent, in indent levels."),
            "text_rotation": integer("Text rotation in degrees, from -90 to 90."),
            "border": string("Border style applied to all four edges, for example \"thin\" or \"medium\"."),
            "border_color": string("ARGB colour for the border."),
        },
    })
}

/// One entry of the `series` array accepted by `add_chart`.
fn series_schema() -> Value {
    json!({
        "type": "object",
        "required": ["values"],
        "properties": {
            "name": string("A literal series name, such as \"Revenue\"."),
            "values": string("A1 range holding the series values, for example \"B2:B8\"."),
        },
    })
}

// -- Schema helpers -------------------------------------------------------------------

fn object(properties: &[(&str, Value)], required: &[&str]) -> Value {
    json!({
        "type": "object",
        "properties": properties
            .iter()
            .map(|(name, schema)| (name.to_string(), schema.clone()))
            .collect::<serde_json::Map<String, Value>>(),
        "required": required,
        "additionalProperties": false,
    })
}

fn string(description: &str) -> Value {
    json!({ "type": "string", "description": description })
}

fn number(description: &str) -> Value {
    json!({ "type": "number", "description": description })
}

fn integer(description: &str) -> Value {
    json!({ "type": "integer", "description": description })
}

fn boolean(description: &str) -> Value {
    json!({ "type": "boolean", "description": description })
}

fn array(description: &str, items: Value) -> Value {
    json!({ "type": "array", "description": description, "items": items })
}

fn strings(description: &str) -> Value {
    array(description, json!({ "type": "string" }))
}

fn enum_of(options: &[&str], description: &str) -> Value {
    json!({
        "type": "string",
        "description": description,
        "enum": options,
    })
}

fn map_object(description: &str) -> Value {
    json!({
        "type": "object",
        "description": description,
    })
}

fn value(description: &str) -> Value {
    json!({
        "description": description,
        "type": ["string", "number", "boolean", "null"],
    })
}

// -- Argument reading -----------------------------------------------------------------

/// A typed reader over a tool's `arguments` object.
///
/// The object is owned so a handler can be handed a `&Args` without borrowing the caller's
/// JSON. The error messages name the argument and say what was expected, because a model
/// that gets a clear correction will fix its call rather than guessing again.
#[derive(Debug, Clone)]
pub struct Args {
    value: Value,
}

impl Args {
    /// Wrap an arguments object. Anything that is not an object reads as empty.
    pub fn new(value: &Value) -> Self {
        Args {
            value: if value.is_object() {
                value.clone()
            } else {
                Value::Null
            },
        }
    }

    /// A required string argument.
    pub fn require_str(&self, name: &str) -> Result<String, String> {
        match self.value.get(name) {
            Some(Value::String(text)) if !text.trim().is_empty() => Ok(text.clone()),
            Some(Value::String(_)) => Err(format!("{name} must not be empty")),
            Some(other) => Err(format!("{name} must be a string, got {other}")),
            None => Err(format!("{name} is required")),
        }
    }

    /// An optional string argument, treating an empty string as absent.
    pub fn opt_str(&self, name: &str) -> Option<String> {
        match self.value.get(name) {
            Some(Value::String(text)) if !text.trim().is_empty() => Some(text.clone()),
            _ => None,
        }
    }

    /// A required number argument.
    pub fn require_number(&self, name: &str) -> Result<f64, String> {
        match self.value.get(name) {
            Some(Value::Number(number)) => number
                .as_f64()
                .ok_or_else(|| format!("{name} must be a finite number")),
            Some(other) => Err(format!("{name} must be a number, got {other}")),
            None => Err(format!("{name} is required")),
        }
    }

    /// An optional number argument.
    pub fn opt_number(&self, name: &str) -> Option<f64> {
        self.value.get(name).and_then(Value::as_f64)
    }

    /// An optional integer argument.
    pub fn opt_usize(&self, name: &str) -> Option<usize> {
        self.value
            .get(name)
            .and_then(Value::as_u64)
            .map(|number| number as usize)
    }

    /// An optional boolean argument.
    pub fn opt_bool(&self, name: &str, default: bool) -> bool {
        self.value
            .get(name)
            .and_then(Value::as_bool)
            .unwrap_or(default)
    }

    /// A required array argument.
    pub fn require_array(&self, name: &str) -> Result<&Vec<Value>, String> {
        match self.value.get(name) {
            Some(Value::Array(items)) => Ok(items),
            Some(other) => Err(format!("{name} must be an array, got {other}")),
            None => Err(format!("{name} is required")),
        }
    }

    /// An optional array argument.
    pub fn opt_array(&self, name: &str) -> Option<&Vec<Value>> {
        self.value.get(name).and_then(Value::as_array)
    }

    /// A required object argument.
    pub fn require_object(&self, name: &str) -> Result<&Value, String> {
        match self.value.get(name) {
            Some(value @ Value::Object(_)) => Ok(value),
            Some(other) => Err(format!("{name} must be an object, got {other}")),
            None => Err(format!("{name} is required")),
        }
    }

    /// An optional object argument.
    pub fn opt_object(&self, name: &str) -> Option<&serde_json::Map<String, Value>> {
        self.value.get(name).and_then(Value::as_object)
    }

    /// An argument of any type, including a `null` that the schema allows.
    ///
    /// This is how a value the schema types as "anything" is read, such as a cell value
    /// that may legitimately be `null`.
    pub fn raw(&self, name: &str) -> Option<&Value> {
        self.value.get(name)
    }

    /// Reject any argument the tool's schema does not declare.
    ///
    /// The schemas are written with `additionalProperties: false`, so this makes the
    /// runtime agree with what the model was told. An unrecognised key is nearly always a
    /// typo, and ignoring it silently is how a caller ends up believing it set something it
    /// did not.
    pub fn reject_unknown(&self, spec: &ToolSpec) -> Result<(), String> {
        let Some(declared) = spec
            .input_schema
            .get("properties")
            .and_then(Value::as_object)
        else {
            return Ok(());
        };
        let Some(sent) = self.value.as_object() else {
            return Ok(());
        };
        let unknown: Vec<&str> = sent
            .keys()
            .map(String::as_str)
            .filter(|key| !declared.contains_key(*key))
            .collect();
        if unknown.is_empty() {
            return Ok(());
        }
        let mut allowed: Vec<&str> = declared.keys().map(String::as_str).collect();
        allowed.sort_unstable();
        Err(format!(
            "{} does not take {}; it takes {}",
            spec.name,
            unknown
                .iter()
                .map(|name| format!("{name:?}"))
                .collect::<Vec<_>>()
                .join(", "),
            allowed.join(", ")
        ))
    }

    /// The sheet name, defaulting to the first sheet when the caller did not name one.
    pub fn sheet(&self) -> Option<String> {
        self.opt_str("sheet")
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_catalogue_is_non_empty_and_uniquely_named() {
        let catalogue = catalogue();
        assert!(catalogue.len() >= 25, "only {} tools", catalogue.len());
        let mut names: Vec<&str> = catalogue.iter().map(|tool| tool.name).collect();
        names.sort_unstable();
        let before = names.len();
        names.dedup();
        assert_eq!(before, names.len(), "duplicate tool names");
    }

    #[test]
    fn every_tool_has_a_usable_schema() {
        for tool in catalogue() {
            assert!(
                tool.description.len() > 40,
                "{} needs a real description",
                tool.name
            );
            assert_eq!(tool.input_schema["type"], json!("object"));
            let properties = tool.input_schema["properties"]
                .as_object()
                .unwrap_or_else(|| panic!("{} has no properties", tool.name));
            assert!(!properties.is_empty(), "{} has no properties", tool.name);
            for required in tool.input_schema["required"]
                .as_array()
                .unwrap_or(&Vec::new())
            {
                let name = required.as_str().unwrap();
                assert!(
                    properties.contains_key(name),
                    "{} requires {name} but does not declare it",
                    tool.name
                );
            }
        }
    }

    #[test]
    fn tools_serialise_to_the_shape_the_specification_wants() {
        let tool = find("list_sheets").expect("a tool");
        let json = tool.to_json();
        assert_eq!(json["name"], json!("list_sheets"));
        assert!(json["description"].is_string());
        assert_eq!(json["inputSchema"]["type"], json!("object"));
    }

    #[test]
    fn unknown_tool_names_are_not_found() {
        assert!(find("no_such_tool").is_none());
    }

    #[test]
    fn required_arguments_are_reported_by_name() {
        let args = Args::new(&json!({ "cell": "A1" }));
        let error = args.require_str("path").unwrap_err();
        assert_eq!(error, "path is required");
        assert_eq!(args.require_str("cell").unwrap(), "A1");
    }

    #[test]
    fn wrong_argument_types_are_reported_rather_than_coerced() {
        let args = Args::new(&json!({ "cell": 7, "flag": "yes", "list": "not a list" }));
        assert!(args
            .require_str("cell")
            .unwrap_err()
            .contains("must be a string"));
        assert!(args
            .require_array("list")
            .unwrap_err()
            .contains("must be an array"));
        // A string is not read as a number, so an optional number falls back to `None`.
        assert_eq!(args.opt_number("flag"), None);
    }

    #[test]
    fn a_flag_of_the_wrong_type_falls_back_to_its_default() {
        // The schema types this as a boolean, so a string is not a value worth arguing
        // about; the default is used and the model sees the documented behaviour in the
        // tool's own description.
        let args = Args::new(&json!({ "flag": "yes" }));
        assert!(args.opt_bool("flag", true));
        assert!(!args.opt_bool("flag", false));
    }

    #[test]
    fn optional_arguments_fall_back_to_their_defaults() {
        let args = Args::new(&json!({ "blank": "  " }));
        assert_eq!(args.opt_str("blank"), None);
        assert!(args.opt_bool("missing", true));
        assert!(!args.opt_bool("missing", false));
        assert_eq!(args.opt_number("missing"), None);
    }

    #[test]
    fn a_non_object_arguments_value_reads_as_empty() {
        let args = Args::new(&json!("oops"));
        assert!(args.require_str("path").unwrap_err().contains("required"));
        assert!(args.reject_unknown(find("list_sheets").unwrap()).is_ok());
    }

    #[test]
    fn unknown_arguments_are_rejected_against_the_schema() {
        let spec = find("list_sheets").unwrap();
        let args = Args::new(&json!({ "path": "a.xlsx", "shetts": [] }));
        let error = args.reject_unknown(spec).unwrap_err();
        assert!(error.contains("shetts"), "{error}");
        assert!(error.contains("list_sheets"), "{error}");
    }

    #[test]
    fn declared_arguments_are_accepted() {
        let spec = find("set_cell").unwrap();
        let args = Args::new(&json!({
            "path": "a.xlsx", "sheet": "S", "cell": "A1", "value": 1,
        }));
        assert!(args.reject_unknown(spec).is_ok());
    }

    #[test]
    fn the_style_schema_names_every_key_the_handler_reads() {
        let schema = object_style();
        let properties = schema["properties"].as_object().unwrap();
        for key in [
            "bold",
            "italic",
            "underline",
            "font_size",
            "font_name",
            "font_color",
            "fill_color",
            "number_format",
            "horizontal",
            "vertical",
            "wrap_text",
            "indent",
            "text_rotation",
            "border",
            "border_color",
        ] {
            assert!(
                properties.contains_key(key),
                "{key} is read but not declared"
            );
        }
    }
}
