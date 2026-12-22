//! In-process SQL query engine over worksheet tables and cell ranges.
//!
//! Evaluates SELECT ... FROM ... WHERE ... GROUP BY ... HAVING ... ORDER BY ... LIMIT queries
//! directly over spreadsheet rows without external database dependencies.

use ferroxl::CellValue;
use serde_json::{json, Value};
use std::collections::BTreeMap;

use super::{err, open, sheet_index, Handled};
use crate::tools::Args;
use crate::values;
use crate::workspace::Workspace;

/// Run an in-process SQL query directly over worksheet tables and cell ranges.
pub fn sql_query(workspace: &Workspace, args: &Args) -> Handled {
    let path = args.require_str("path")?;
    let query_str = args.require_str("query")?;

    let parsed_query = parse_query(&query_str)?;

    let workbook = open(workspace, args)?;

    // Determine target sheet and range
    let (target_sheet_name, target_range_str) =
        match (&parsed_query.from_sheet, &parsed_query.from_range) {
            (Some(s), Some(r)) => (Some(s.clone()), Some(r.clone())),
            (Some(s), None) => (Some(s.clone()), args.opt_str("range")),
            (None, Some(r)) => (args.opt_str("sheet"), Some(r.clone())),
            (None, None) => (args.opt_str("sheet"), args.opt_str("range")),
        };

    let sheet_idx = match target_sheet_name {
        Some(ref name) => workbook
            .get_index(name)
            .ok_or_else(|| super::unknown_sheet(&workbook, name))?,
        None => sheet_index(&workbook, args)?,
    };

    let sheet = &workbook.worksheets[sheet_idx];
    let range = match target_range_str {
        Some(r) => r,
        None => sheet.calculate_dimension().map_err(err)?,
    };

    let raw_rows = sheet.range_values(&range).map_err(err)?;
    if raw_rows.is_empty() {
        return Ok((
            format!("SQL query returned 0 rows and 0 columns from {}", path),
            json!({
                "columns": [],
                "rows": [],
                "row_count": 0
            }),
        ));
    }

    let start_cell = range.split(':').next().unwrap_or("A1");
    let (start_col_letter, _start_row) =
        ferroxl::coordinate_from_string(start_cell).map_err(err)?;
    let start_col = ferroxl::column_index_from_string(&start_col_letter).map_err(err)?;

    // Headers from first row
    let mut headers = Vec::new();
    let mut col_map: BTreeMap<String, usize> = BTreeMap::new();

    for (c_idx, cell) in raw_rows[0].iter().enumerate() {
        let display = values::to_display(cell).trim().to_string();
        let letter = ferroxl::get_column_letter(start_col + c_idx as u32).map_err(err)?;
        let header_name = if display.is_empty() {
            letter.clone()
        } else {
            display
        };
        col_map.insert(header_name.to_lowercase(), c_idx);
        col_map.insert(letter.to_lowercase(), c_idx);
        headers.push(header_name);
    }

    let data_rows = &raw_rows[1..];

    // Execute query
    let start_time = std::time::Instant::now();
    let (res_columns, res_rows) = execute_sql(&parsed_query, &headers, &col_map, data_rows)?;
    let duration_ms = start_time.elapsed().as_millis();

    let row_count = res_rows.len();
    let col_count = res_columns.len();

    let summary = format!(
        "SQL query returned {} row(s) and {} column(s) from {} in {}ms",
        row_count, col_count, path, duration_ms
    );

    Ok((
        summary,
        json!({
            "columns": res_columns,
            "rows": res_rows,
            "row_count": row_count,
            "execution_time_ms": duration_ms
        }),
    ))
}

// ---------------------------------------------------------------------------
// SQL AST & Tokenizer
// ---------------------------------------------------------------------------

#[derive(Debug, Clone, PartialEq)]
pub struct Query {
    pub select: Vec<SelectItem>,
    pub from_sheet: Option<String>,
    pub from_range: Option<String>,
    pub where_clause: Option<Expr>,
    pub group_by: Vec<String>,
    pub having_clause: Option<Expr>,
    pub order_by: Vec<(String, bool)>, // (col_or_alias, is_asc)
    pub limit: Option<usize>,
    pub offset: Option<usize>,
}

#[derive(Debug, Clone, PartialEq)]
pub enum SelectItem {
    Star,
    Column {
        name: String,
        alias: Option<String>,
    },
    Aggregate {
        func: AggFunc,
        arg: Option<String>,
        alias: Option<String>,
    },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum AggFunc {
    CountStar,
    Count,
    Sum,
    Avg,
    Min,
    Max,
}

#[derive(Debug, Clone, PartialEq)]
pub enum Expr {
    Binary {
        left: Box<Expr>,
        op: BinaryOp,
        right: Box<Expr>,
    },
    Not(Box<Expr>),
    IsNull(String),
    IsNotNull(String),
    InList {
        col: String,
        list: Vec<SqlValue>,
    },
    Column(String),
    Literal(SqlValue),
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BinaryOp {
    Eq,
    Neq,
    Lt,
    Lte,
    Gt,
    Gte,
    Like,
    ILike,
    And,
    Or,
}

#[derive(Debug, Clone, PartialEq)]
pub enum SqlValue {
    Null,
    Number(f64),
    Text(String),
    Bool(bool),
}

impl SqlValue {
    pub fn from_cell(cell: &CellValue) -> Self {
        match cell {
            CellValue::None => SqlValue::Null,
            CellValue::Number(n) => SqlValue::Number(*n),
            CellValue::Bool(b) => SqlValue::Bool(*b),
            CellValue::Text(s) => {
                let trimmed = s.trim();
                // Preserve identifier-like strings with leading zeros (e.g. "01234", "007")
                // as text so zip codes, account numbers, and invoice codes are not corrupted.
                let unsigned = trimmed.strip_prefix(['+', '-']).unwrap_or(trimmed);
                let has_leading_zero = unsigned.len() > 1
                    && unsigned.starts_with('0')
                    && unsigned.as_bytes()[1].is_ascii_digit();
                if !has_leading_zero && !trimmed.is_empty() {
                    let clean = trimmed.replace(',', "");
                    if let Ok(n) = clean.parse::<f64>() {
                        return SqlValue::Number(n);
                    }
                }
                SqlValue::Text(s.clone())
            }
            CellValue::Date(d) => SqlValue::Text(d.to_string()),
            CellValue::DateTime(dt) => SqlValue::Text(dt.to_string()),
            CellValue::Time(t) => SqlValue::Text(t.to_string()),
            CellValue::Duration(dur) => SqlValue::Text(dur.to_string()),
            CellValue::Formula(f) => SqlValue::Text(f.clone()),
            CellValue::Error(e) => {
                if e.starts_with('#') {
                    SqlValue::Text(e.clone())
                } else {
                    SqlValue::Text(format!("#{e}"))
                }
            }
        }
    }

    pub fn to_json(&self) -> Value {
        match self {
            SqlValue::Null => Value::Null,
            SqlValue::Number(n) => json!(n),
            SqlValue::Text(s) => json!(s),
            SqlValue::Bool(b) => json!(b),
        }
    }

    pub fn as_f64(&self) -> Option<f64> {
        match self {
            SqlValue::Number(n) => Some(*n),
            SqlValue::Text(s) => s.replace(',', "").trim().parse::<f64>().ok(),
            SqlValue::Bool(b) => Some(if *b { 1.0 } else { 0.0 }),
            SqlValue::Null => None,
        }
    }

    pub fn as_str(&self) -> String {
        match self {
            SqlValue::Null => String::new(),
            SqlValue::Number(n) => n.to_string(),
            SqlValue::Text(s) => s.clone(),
            SqlValue::Bool(b) => b.to_string(),
        }
    }
}

// ---------------------------------------------------------------------------
// Parser
// ---------------------------------------------------------------------------

#[derive(Debug, Clone, PartialEq)]
enum Token {
    Keyword(String),
    Ident(String),
    StrLiteral(String),
    NumLiteral(f64),
    Op(String),
    Comma,
    OpenParen,
    CloseParen,
    Star,
}

fn tokenize(input: &str) -> Result<Vec<Token>, String> {
    let mut tokens = Vec::new();
    let chars: Vec<char> = input.chars().collect();
    let mut idx = 0;

    while idx < chars.len() {
        let ch = chars[idx];

        if ch.is_whitespace() {
            idx += 1;
            continue;
        }

        if ch == ',' {
            tokens.push(Token::Comma);
            idx += 1;
            continue;
        }
        if ch == '(' {
            tokens.push(Token::OpenParen);
            idx += 1;
            continue;
        }
        if ch == ')' {
            tokens.push(Token::CloseParen);
            idx += 1;
            continue;
        }
        if ch == '*' {
            tokens.push(Token::Star);
            idx += 1;
            continue;
        }

        // Bracketed identifiers [Sheet Name] or [Column]
        if ch == '[' {
            idx += 1;
            let mut s = String::new();
            while idx < chars.len() && chars[idx] != ']' {
                s.push(chars[idx]);
                idx += 1;
            }
            if idx < chars.len() && chars[idx] == ']' {
                idx += 1;
            }
            tokens.push(Token::Ident(s));
            continue;
        }

        // String literals '...' or "..."
        if ch == '\'' || ch == '"' {
            let quote = ch;
            idx += 1;
            let mut s = String::new();
            while idx < chars.len() && chars[idx] != quote {
                if chars[idx] == '\\' && idx + 1 < chars.len() {
                    idx += 1;
                    s.push(chars[idx]);
                } else {
                    s.push(chars[idx]);
                }
                idx += 1;
            }
            if idx < chars.len() && chars[idx] == quote {
                idx += 1;
            }
            tokens.push(Token::StrLiteral(s));
            continue;
        }

        // Numbers
        if ch.is_ascii_digit()
            || (ch == '-' && idx + 1 < chars.len() && chars[idx + 1].is_ascii_digit())
        {
            let mut s = String::new();
            s.push(ch);
            idx += 1;
            while idx < chars.len() && (chars[idx].is_ascii_digit() || chars[idx] == '.') {
                s.push(chars[idx]);
                idx += 1;
            }
            if let Ok(n) = s.parse::<f64>() {
                tokens.push(Token::NumLiteral(n));
                continue;
            }
        }

        // Operators: =, !=, <>, <=, >=, <, >
        if ch == '=' {
            tokens.push(Token::Op("=".into()));
            idx += 1;
            continue;
        }
        if ch == '!' && idx + 1 < chars.len() && chars[idx + 1] == '=' {
            tokens.push(Token::Op("!=".into()));
            idx += 2;
            continue;
        }
        if ch == '<' {
            if idx + 1 < chars.len() && chars[idx + 1] == '>' {
                tokens.push(Token::Op("<>".into()));
                idx += 2;
                continue;
            }
            if idx + 1 < chars.len() && chars[idx + 1] == '=' {
                tokens.push(Token::Op("<=".into()));
                idx += 2;
                continue;
            }
            tokens.push(Token::Op("<".into()));
            idx += 1;
            continue;
        }
        if ch == '>' {
            if idx + 1 < chars.len() && chars[idx + 1] == '=' {
                tokens.push(Token::Op(">=".into()));
                idx += 2;
                continue;
            }
            tokens.push(Token::Op(">".into()));
            idx += 1;
            continue;
        }

        // Identifiers or Keywords
        if ch.is_alphabetic() || ch == '_' || ch > '\x7F' {
            let mut s = String::new();
            while idx < chars.len()
                && (chars[idx].is_alphanumeric()
                    || chars[idx] == '_'
                    || chars[idx] == '.'
                    || chars[idx] > '\x7F')
            {
                s.push(chars[idx]);
                idx += 1;
            }

            let upper = s.to_uppercase();
            match upper.as_str() {
                "SELECT" | "FROM" | "WHERE" | "GROUP" | "BY" | "HAVING" | "ORDER" | "ASC"
                | "DESC" | "LIMIT" | "OFFSET" | "AND" | "OR" | "NOT" | "LIKE" | "ILIKE" | "IN"
                | "IS" | "NULL" | "AS" | "TRUE" | "FALSE" | "COUNT" | "SUM" | "AVG" | "MIN"
                | "MAX" => {
                    tokens.push(Token::Keyword(upper));
                }
                _ => {
                    tokens.push(Token::Ident(s));
                }
            }
            continue;
        }

        idx += 1;
    }

    Ok(tokens)
}

struct Parser {
    tokens: Vec<Token>,
    pos: usize,
}

impl Parser {
    fn new(tokens: Vec<Token>) -> Self {
        Self { tokens, pos: 0 }
    }

    fn peek(&self) -> Option<&Token> {
        self.tokens.get(self.pos)
    }

    fn next(&mut self) -> Option<Token> {
        if self.pos < self.tokens.len() {
            let tok = self.tokens[self.pos].clone();
            self.pos += 1;
            Some(tok)
        } else {
            None
        }
    }

    fn expect_keyword(&mut self, kw: &str) -> Result<(), String> {
        match self.next() {
            Some(Token::Keyword(k)) if k.eq_ignore_ascii_case(kw) => Ok(()),
            other => Err(format!("expected keyword '{}', got {:?}", kw, other)),
        }
    }

    fn check_keyword(&self, kw: &str) -> bool {
        match self.peek() {
            Some(Token::Keyword(k)) => k.eq_ignore_ascii_case(kw),
            _ => false,
        }
    }

    fn parse_query(&mut self) -> Result<Query, String> {
        self.expect_keyword("SELECT")?;

        let select = self.parse_select_list()?;

        let mut from_sheet = None;
        let mut from_range = None;

        if self.check_keyword("FROM") {
            self.next(); // consume FROM
            match self.next() {
                Some(Token::Ident(s)) | Some(Token::StrLiteral(s)) => {
                    if s.contains('!') {
                        let parts: Vec<&str> = s.split('!').collect();
                        from_sheet = Some(parts[0].to_string());
                        if parts.len() > 1 {
                            from_range = Some(parts[1].to_string());
                        }
                    } else if s.contains(':') && s.chars().any(|c| c.is_ascii_digit()) {
                        from_range = Some(s);
                    } else {
                        from_sheet = Some(s);
                    }
                }
                other => {
                    return Err(format!(
                        "expected table or sheet name after FROM, got {:?}",
                        other
                    ))
                }
            }
        }

        let mut where_clause = None;
        if self.check_keyword("WHERE") {
            self.next();
            where_clause = Some(self.parse_expr()?);
        }

        let mut group_by = Vec::new();
        if self.check_keyword("GROUP") {
            self.next();
            self.expect_keyword("BY")?;
            loop {
                match self.next() {
                    Some(Token::Ident(col)) | Some(Token::Keyword(col)) => {
                        group_by.push(col);
                    }
                    other => {
                        return Err(format!("expected column name in GROUP BY, got {:?}", other))
                    }
                }
                if let Some(Token::Comma) = self.peek() {
                    self.next();
                } else {
                    break;
                }
            }
        }

        let mut having_clause = None;
        if self.check_keyword("HAVING") {
            self.next();
            having_clause = Some(self.parse_expr()?);
        }

        let mut order_by = Vec::new();
        if self.check_keyword("ORDER") {
            self.next();
            self.expect_keyword("BY")?;
            loop {
                let col = match self.next() {
                    Some(Token::Ident(c)) | Some(Token::Keyword(c)) => c,
                    other => {
                        return Err(format!("expected column name in ORDER BY, got {:?}", other))
                    }
                };
                let mut is_asc = true;
                if self.check_keyword("DESC") {
                    self.next();
                    is_asc = false;
                } else if self.check_keyword("ASC") {
                    self.next();
                    is_asc = true;
                }
                order_by.push((col, is_asc));
                if let Some(Token::Comma) = self.peek() {
                    self.next();
                } else {
                    break;
                }
            }
        }

        let mut limit = None;
        if self.check_keyword("LIMIT") {
            self.next();
            match self.next() {
                Some(Token::NumLiteral(n)) => limit = Some(n as usize),
                other => return Err(format!("expected number after LIMIT, got {:?}", other)),
            }
        }

        let mut offset = None;
        if self.check_keyword("OFFSET") {
            self.next();
            match self.next() {
                Some(Token::NumLiteral(n)) => offset = Some(n as usize),
                other => return Err(format!("expected number after OFFSET, got {:?}", other)),
            }
        }

        Ok(Query {
            select,
            from_sheet,
            from_range,
            where_clause,
            group_by,
            having_clause,
            order_by,
            limit,
            offset,
        })
    }

    fn parse_select_list(&mut self) -> Result<Vec<SelectItem>, String> {
        let mut items = Vec::new();

        loop {
            if let Some(Token::Star) = self.peek() {
                self.next();
                items.push(SelectItem::Star);
            } else {
                let item = self.parse_select_item()?;
                items.push(item);
            }

            if let Some(Token::Comma) = self.peek() {
                self.next();
            } else {
                break;
            }
        }

        if items.is_empty() {
            return Err("SELECT list cannot be empty".into());
        }
        Ok(items)
    }

    fn parse_select_item(&mut self) -> Result<SelectItem, String> {
        match self.next() {
            Some(Token::Keyword(k))
                if matches!(k.as_str(), "COUNT" | "SUM" | "AVG" | "MIN" | "MAX") =>
            {
                let func_name = k;
                if self.next() != Some(Token::OpenParen) {
                    return Err(format!(
                        "expected '(' after aggregate function {}",
                        func_name
                    ));
                }

                let (func, arg) = match func_name.as_str() {
                    "COUNT" => {
                        if let Some(Token::Star) = self.peek() {
                            self.next();
                            (AggFunc::CountStar, None)
                        } else {
                            let arg = match self.next() {
                                Some(Token::Ident(s)) | Some(Token::Keyword(s)) => s,
                                other => {
                                    return Err(format!(
                                        "expected column in COUNT, got {:?}",
                                        other
                                    ))
                                }
                            };
                            (AggFunc::Count, Some(arg))
                        }
                    }
                    "SUM" => {
                        let arg = match self.next() {
                            Some(Token::Ident(s)) | Some(Token::Keyword(s)) => s,
                            other => {
                                return Err(format!("expected column in SUM, got {:?}", other))
                            }
                        };
                        (AggFunc::Sum, Some(arg))
                    }
                    "AVG" => {
                        let arg = match self.next() {
                            Some(Token::Ident(s)) | Some(Token::Keyword(s)) => s,
                            other => {
                                return Err(format!("expected column in AVG, got {:?}", other))
                            }
                        };
                        (AggFunc::Avg, Some(arg))
                    }
                    "MIN" => {
                        let arg = match self.next() {
                            Some(Token::Ident(s)) | Some(Token::Keyword(s)) => s,
                            other => {
                                return Err(format!("expected column in MIN, got {:?}", other))
                            }
                        };
                        (AggFunc::Min, Some(arg))
                    }
                    "MAX" => {
                        let arg = match self.next() {
                            Some(Token::Ident(s)) | Some(Token::Keyword(s)) => s,
                            other => {
                                return Err(format!("expected column in MAX, got {:?}", other))
                            }
                        };
                        (AggFunc::Max, Some(arg))
                    }
                    _ => unreachable!(),
                };

                if self.next() != Some(Token::CloseParen) {
                    return Err("expected ')' after aggregate arguments".into());
                }

                let mut alias = None;
                if self.check_keyword("AS") {
                    self.next();
                    match self.next() {
                        Some(Token::Ident(a)) | Some(Token::StrLiteral(a)) => alias = Some(a),
                        other => return Err(format!("expected alias after AS, got {:?}", other)),
                    }
                } else if let Some(Token::Ident(a)) = self.peek() {
                    if !self.check_keyword("FROM") && !self.check_keyword("WHERE") {
                        alias = Some(a.clone());
                        self.next();
                    }
                }

                Ok(SelectItem::Aggregate { func, arg, alias })
            }
            Some(Token::Ident(col)) => {
                let mut alias = None;
                if self.check_keyword("AS") {
                    self.next();
                    match self.next() {
                        Some(Token::Ident(a)) | Some(Token::StrLiteral(a)) => alias = Some(a),
                        other => return Err(format!("expected alias after AS, got {:?}", other)),
                    }
                } else if let Some(Token::Ident(a)) = self.peek() {
                    if !self.check_keyword("FROM") && !self.check_keyword("WHERE") {
                        alias = Some(a.clone());
                        self.next();
                    }
                }
                Ok(SelectItem::Column { name: col, alias })
            }
            other => Err(format!(
                "expected column name or function in SELECT, got {:?}",
                other
            )),
        }
    }

    fn parse_expr(&mut self) -> Result<Expr, String> {
        self.parse_or()
    }

    fn parse_or(&mut self) -> Result<Expr, String> {
        let mut left = self.parse_and()?;
        while self.check_keyword("OR") {
            self.next();
            let right = self.parse_and()?;
            left = Expr::Binary {
                left: Box::new(left),
                op: BinaryOp::Or,
                right: Box::new(right),
            };
        }
        Ok(left)
    }

    fn parse_and(&mut self) -> Result<Expr, String> {
        let mut left = self.parse_comparison()?;
        while self.check_keyword("AND") {
            self.next();
            let right = self.parse_comparison()?;
            left = Expr::Binary {
                left: Box::new(left),
                op: BinaryOp::And,
                right: Box::new(right),
            };
        }
        Ok(left)
    }

    fn parse_comparison(&mut self) -> Result<Expr, String> {
        if self.check_keyword("NOT") {
            self.next();
            let expr = self.parse_comparison()?;
            return Ok(Expr::Not(Box::new(expr)));
        }

        let left = self.parse_primary()?;

        // IS NULL / IS NOT NULL
        if self.check_keyword("IS") {
            self.next();
            if self.check_keyword("NOT") {
                self.next();
                self.expect_keyword("NULL")?;
                if let Expr::Column(col) = left {
                    return Ok(Expr::IsNotNull(col));
                }
                return Err("IS NOT NULL requires a column on the left".into());
            } else {
                self.expect_keyword("NULL")?;
                if let Expr::Column(col) = left {
                    return Ok(Expr::IsNull(col));
                }
                return Err("IS NULL requires a column on the left".into());
            }
        }

        // IN ('a', 'b')
        if self.check_keyword("IN") {
            self.next();
            if self.next() != Some(Token::OpenParen) {
                return Err("expected '(' after IN".into());
            }
            let mut list = Vec::new();
            loop {
                match self.next() {
                    Some(Token::StrLiteral(s)) => list.push(SqlValue::Text(s)),
                    Some(Token::NumLiteral(n)) => list.push(SqlValue::Number(n)),
                    other => return Err(format!("expected literal in IN list, got {:?}", other)),
                }
                if let Some(Token::Comma) = self.peek() {
                    self.next();
                } else {
                    break;
                }
            }
            if self.next() != Some(Token::CloseParen) {
                return Err("expected ')' closing IN list".into());
            }
            if let Expr::Column(col) = left {
                return Ok(Expr::InList { col, list });
            }
            return Err("IN operator requires a column on the left".into());
        }

        // LIKE / ILIKE
        if self.check_keyword("LIKE") || self.check_keyword("ILIKE") {
            let is_ilike = self.check_keyword("ILIKE");
            self.next();
            let right = self.parse_primary()?;
            return Ok(Expr::Binary {
                left: Box::new(left),
                op: if is_ilike {
                    BinaryOp::ILike
                } else {
                    BinaryOp::Like
                },
                right: Box::new(right),
            });
        }

        // Operators: =, !=, <>, <, <=, >, >=
        if let Some(Token::Op(ref op_str)) = self.peek() {
            let op = match op_str.as_str() {
                "=" => BinaryOp::Eq,
                "!=" | "<>" => BinaryOp::Neq,
                "<" => BinaryOp::Lt,
                "<=" => BinaryOp::Lte,
                ">" => BinaryOp::Gt,
                ">=" => BinaryOp::Gte,
                other => return Err(format!("unknown operator {:?}", other)),
            };
            self.next();
            let right = self.parse_primary()?;
            return Ok(Expr::Binary {
                left: Box::new(left),
                op,
                right: Box::new(right),
            });
        }

        Ok(left)
    }

    fn parse_primary(&mut self) -> Result<Expr, String> {
        match self.next() {
            Some(Token::OpenParen) => {
                let expr = self.parse_expr()?;
                if self.next() != Some(Token::CloseParen) {
                    return Err("expected ')'".into());
                }
                Ok(expr)
            }
            Some(Token::Ident(s)) => Ok(Expr::Column(s)),
            Some(Token::Keyword(k)) if k == "TRUE" => Ok(Expr::Literal(SqlValue::Bool(true))),
            Some(Token::Keyword(k)) if k == "FALSE" => Ok(Expr::Literal(SqlValue::Bool(false))),
            Some(Token::Keyword(k)) if k == "NULL" => Ok(Expr::Literal(SqlValue::Null)),
            Some(Token::StrLiteral(s)) => Ok(Expr::Literal(SqlValue::Text(s))),
            Some(Token::NumLiteral(n)) => Ok(Expr::Literal(SqlValue::Number(n))),
            other => Err(format!("expected expression value, got {:?}", other)),
        }
    }
}

pub fn parse_query(sql: &str) -> Result<Query, String> {
    let tokens = tokenize(sql)?;
    let mut parser = Parser::new(tokens);
    parser.parse_query()
}

// ---------------------------------------------------------------------------
// Execution Engine
// ---------------------------------------------------------------------------

fn resolve_col_index(col_map: &BTreeMap<String, usize>, name: &str) -> Result<usize, String> {
    let lower = name.to_lowercase();
    if let Some(&idx) = col_map.get(&lower) {
        return Ok(idx);
    }
    // Try column letter
    if let Ok(c) = ferroxl::column_index_from_string(name) {
        return Ok((c - 1) as usize);
    }
    Err(format!("column {:?} not found in sheet headers", name))
}

fn eval_expr(
    expr: &Expr,
    row: &[CellValue],
    col_map: &BTreeMap<String, usize>,
) -> Result<SqlValue, String> {
    match expr {
        Expr::Column(col) => {
            let idx = resolve_col_index(col_map, col)?;
            let cell = row.get(idx).unwrap_or(&CellValue::None);
            Ok(SqlValue::from_cell(cell))
        }
        Expr::Literal(val) => Ok(val.clone()),
        Expr::IsNull(col) => {
            let idx = resolve_col_index(col_map, col)?;
            let cell = row.get(idx).unwrap_or(&CellValue::None);
            let is_null =
                matches!(cell, CellValue::None) || values::to_display(cell).trim().is_empty();
            Ok(SqlValue::Bool(is_null))
        }
        Expr::IsNotNull(col) => {
            let idx = resolve_col_index(col_map, col)?;
            let cell = row.get(idx).unwrap_or(&CellValue::None);
            let is_null =
                matches!(cell, CellValue::None) || values::to_display(cell).trim().is_empty();
            Ok(SqlValue::Bool(!is_null))
        }
        Expr::InList { col, list } => {
            let idx = resolve_col_index(col_map, col)?;
            let cell = row.get(idx).unwrap_or(&CellValue::None);
            let cell_val = SqlValue::from_cell(cell);
            for item in list {
                if compare_values(&cell_val, BinaryOp::Eq, item) {
                    return Ok(SqlValue::Bool(true));
                }
            }
            Ok(SqlValue::Bool(false))
        }
        Expr::Not(inner) => {
            let val = eval_expr(inner, row, col_map)?;
            match val {
                SqlValue::Bool(b) => Ok(SqlValue::Bool(!b)),
                _ => Ok(SqlValue::Bool(false)),
            }
        }
        Expr::Binary { left, op, right } => {
            if *op == BinaryOp::And {
                let l = eval_expr(left, row, col_map)?;
                if !matches!(l, SqlValue::Bool(true)) {
                    return Ok(SqlValue::Bool(false));
                }
                let r = eval_expr(right, row, col_map)?;
                return Ok(SqlValue::Bool(matches!(r, SqlValue::Bool(true))));
            }
            if *op == BinaryOp::Or {
                let l = eval_expr(left, row, col_map)?;
                if matches!(l, SqlValue::Bool(true)) {
                    return Ok(SqlValue::Bool(true));
                }
                let r = eval_expr(right, row, col_map)?;
                return Ok(SqlValue::Bool(matches!(r, SqlValue::Bool(true))));
            }

            let l = eval_expr(left, row, col_map)?;
            let r = eval_expr(right, row, col_map)?;
            let res = compare_values(&l, *op, &r);
            Ok(SqlValue::Bool(res))
        }
    }
}

fn compare_values(left: &SqlValue, op: BinaryOp, right: &SqlValue) -> bool {
    match op {
        BinaryOp::Eq => {
            if let (Some(n1), Some(n2)) = (left.as_f64(), right.as_f64()) {
                (n1 - n2).abs() < 1e-9
            } else {
                left.as_str().eq_ignore_ascii_case(&right.as_str())
            }
        }
        BinaryOp::Neq => !compare_values(left, BinaryOp::Eq, right),
        BinaryOp::Lt => {
            if let (Some(n1), Some(n2)) = (left.as_f64(), right.as_f64()) {
                n1 < n2
            } else {
                left.as_str() < right.as_str()
            }
        }
        BinaryOp::Lte => {
            if let (Some(n1), Some(n2)) = (left.as_f64(), right.as_f64()) {
                n1 <= n2
            } else {
                left.as_str() <= right.as_str()
            }
        }
        BinaryOp::Gt => {
            if let (Some(n1), Some(n2)) = (left.as_f64(), right.as_f64()) {
                n1 > n2
            } else {
                left.as_str() > right.as_str()
            }
        }
        BinaryOp::Gte => {
            if let (Some(n1), Some(n2)) = (left.as_f64(), right.as_f64()) {
                n1 >= n2
            } else {
                left.as_str() >= right.as_str()
            }
        }
        BinaryOp::Like | BinaryOp::ILike => {
            let pattern = right.as_str().to_lowercase();
            let text = left.as_str().to_lowercase();
            like_match(&pattern, &text)
        }
        BinaryOp::And | BinaryOp::Or => false,
    }
}

/// Typed, collision-free key for `GROUP BY`.
#[derive(Debug, Clone)]
struct GroupKey(Vec<GroupKeyValue>);

#[derive(Debug, Clone)]
enum GroupKeyValue {
    Null,
    Bool(bool),
    Number(f64),
    Text(String),
}

impl GroupKeyValue {
    fn from_sql(value: &SqlValue) -> Self {
        match value {
            SqlValue::Null => Self::Null,
            SqlValue::Bool(b) => Self::Bool(*b),
            // Normalize -0.0 to 0.0 so they share a group.
            SqlValue::Number(n) => Self::Number(if *n == 0.0 { 0.0 } else { *n }),
            SqlValue::Text(s) => Self::Text(s.clone()),
        }
    }

    fn rank(&self) -> u8 {
        match self {
            Self::Null => 0,
            Self::Bool(_) => 1,
            Self::Number(_) => 2,
            Self::Text(_) => 3,
        }
    }
}

impl PartialEq for GroupKeyValue {
    fn eq(&self, other: &Self) -> bool {
        self.cmp(other) == std::cmp::Ordering::Equal
    }
}

impl Eq for GroupKeyValue {}

impl PartialOrd for GroupKeyValue {
    fn partial_cmp(&self, other: &Self) -> Option<std::cmp::Ordering> {
        Some(self.cmp(other))
    }
}

impl Ord for GroupKeyValue {
    fn cmp(&self, other: &Self) -> std::cmp::Ordering {
        match (self, other) {
            (Self::Null, Self::Null) => std::cmp::Ordering::Equal,
            (Self::Bool(a), Self::Bool(b)) => a.cmp(b),
            (Self::Number(a), Self::Number(b)) => a.total_cmp(b),
            (Self::Text(a), Self::Text(b)) => a.cmp(b),
            _ => self.rank().cmp(&other.rank()),
        }
    }
}

impl PartialEq for GroupKey {
    fn eq(&self, other: &Self) -> bool {
        self.0 == other.0
    }
}

impl Eq for GroupKey {}

impl PartialOrd for GroupKey {
    fn partial_cmp(&self, other: &Self) -> Option<std::cmp::Ordering> {
        Some(self.cmp(other))
    }
}

impl Ord for GroupKey {
    fn cmp(&self, other: &Self) -> std::cmp::Ordering {
        self.0.cmp(&other.0)
    }
}

/// Match SQL `LIKE` patterns supporting `%` (any sequence) and `_` (any single char).
fn like_match(pattern: &str, text: &str) -> bool {
    let p: Vec<char> = pattern.chars().collect();
    let t: Vec<char> = text.chars().collect();
    let (mut pi, mut ti) = (0usize, 0usize);
    let mut star_pi: Option<usize> = None;
    let mut star_ti = 0usize;

    while ti < t.len() {
        if pi < p.len() && (p[pi] == '_' || p[pi] == t[ti]) {
            pi += 1;
            ti += 1;
        } else if pi < p.len() && p[pi] == '%' {
            star_pi = Some(pi);
            star_ti = ti;
            pi += 1;
        } else if let Some(sp) = star_pi {
            pi = sp + 1;
            star_ti += 1;
            ti = star_ti;
        } else {
            return false;
        }
    }
    while pi < p.len() && p[pi] == '%' {
        pi += 1;
    }
    pi == p.len()
}

fn execute_sql(
    query: &Query,
    headers: &[String],
    col_map: &BTreeMap<String, usize>,
    data_rows: &[Vec<CellValue>],
) -> Result<(Vec<String>, Vec<Vec<Value>>), String> {
    // 1. Filter rows with WHERE (borrow rows instead of cloning)
    let mut filtered_rows: Vec<&Vec<CellValue>> = Vec::new();
    for row in data_rows {
        if let Some(ref where_expr) = query.where_clause {
            let res = eval_expr(where_expr, row, col_map)?;
            if matches!(res, SqlValue::Bool(true)) {
                filtered_rows.push(row);
            }
        } else {
            filtered_rows.push(row);
        }
    }

    let has_aggregates = query
        .select
        .iter()
        .any(|item| matches!(item, SelectItem::Aggregate { .. }));
    let is_grouped = !query.group_by.is_empty() || has_aggregates;

    let (out_columns, mut out_rows) = if is_grouped {
        // Grouping & Aggregates
        let mut groups: BTreeMap<GroupKey, (Vec<SqlValue>, Vec<&Vec<CellValue>>)> = BTreeMap::new();

        if query.group_by.is_empty() {
            // Whole dataset is 1 group
            groups.insert(GroupKey(Vec::new()), (vec![], filtered_rows));
        } else {
            let group_indices: Result<Vec<usize>, String> = query
                .group_by
                .iter()
                .map(|col| resolve_col_index(col_map, col))
                .collect();
            let group_indices = group_indices?;

            for row in filtered_rows {
                let key_vals: Vec<SqlValue> = group_indices
                    .iter()
                    .map(|&idx| {
                        let cell = row.get(idx).unwrap_or(&CellValue::None);
                        SqlValue::from_cell(cell)
                    })
                    .collect();
                let key = GroupKey(key_vals.iter().map(GroupKeyValue::from_sql).collect());
                groups
                    .entry(key)
                    .or_insert_with(|| (key_vals, Vec::new()))
                    .1
                    .push(row);
            }
        }

        // Build output columns
        let mut out_cols = Vec::new();
        for item in &query.select {
            match item {
                SelectItem::Star => {
                    for h in headers {
                        out_cols.push(h.clone());
                    }
                }
                SelectItem::Column { name, alias } => {
                    out_cols.push(alias.clone().unwrap_or_else(|| name.clone()));
                }
                SelectItem::Aggregate { func, arg, alias } => {
                    let default_name = match func {
                        AggFunc::CountStar => "COUNT(*)".to_string(),
                        AggFunc::Count => format!("COUNT({})", arg.as_deref().unwrap_or("")),
                        AggFunc::Sum => format!("SUM({})", arg.as_deref().unwrap_or("")),
                        AggFunc::Avg => format!("AVG({})", arg.as_deref().unwrap_or("")),
                        AggFunc::Min => format!("MIN({})", arg.as_deref().unwrap_or("")),
                        AggFunc::Max => format!("MAX({})", arg.as_deref().unwrap_or("")),
                    };
                    out_cols.push(alias.clone().unwrap_or(default_name));
                }
            }
        }

        let mut computed_rows = Vec::new();

        for (_key, (group_keys, rows_in_group)) in groups {
            let mut row_vals = Vec::new();

            for item in &query.select {
                match item {
                    SelectItem::Star => {
                        let first = rows_in_group.first();
                        for (idx, _h) in headers.iter().enumerate() {
                            let cell = first.and_then(|r| r.get(idx)).unwrap_or(&CellValue::None);
                            row_vals.push(SqlValue::from_cell(cell).to_json());
                        }
                    }
                    SelectItem::Column { name, .. } => {
                        // Check if in group keys
                        let mut val = Value::Null;
                        for (g_idx, g_col) in query.group_by.iter().enumerate() {
                            if g_col.eq_ignore_ascii_case(name) {
                                if let Some(v) = group_keys.get(g_idx) {
                                    val = v.to_json();
                                }
                                break;
                            }
                        }
                        if val.is_null() {
                            if let Ok(idx) = resolve_col_index(col_map, name) {
                                if let Some(first) = rows_in_group.first() {
                                    if let Some(cell) = first.get(idx) {
                                        val = SqlValue::from_cell(cell).to_json();
                                    }
                                }
                            }
                        }
                        row_vals.push(val);
                    }
                    SelectItem::Aggregate { func, arg, .. } => {
                        let arg_idx = match arg {
                            Some(col) => resolve_col_index(col_map, col).ok(),
                            None => None,
                        };

                        let agg_val: Value = match func {
                            AggFunc::CountStar => json!(rows_in_group.len()),
                            AggFunc::Count => {
                                let count = match arg_idx {
                                    Some(idx) => rows_in_group
                                        .iter()
                                        .filter(|r| {
                                            r.get(idx)
                                                .map(|c| !matches!(c, CellValue::None))
                                                .unwrap_or(false)
                                        })
                                        .count(),
                                    None => rows_in_group.len(),
                                };
                                json!(count)
                            }
                            AggFunc::Sum => {
                                let mut sum = 0.0;
                                if let Some(idx) = arg_idx {
                                    for r in &rows_in_group {
                                        if let Some(c) = r.get(idx) {
                                            sum += SqlValue::from_cell(c).as_f64().unwrap_or(0.0);
                                        }
                                    }
                                }
                                json!(sum)
                            }
                            AggFunc::Avg => {
                                let mut sum = 0.0;
                                let mut count = 0usize;
                                if let Some(idx) = arg_idx {
                                    for r in &rows_in_group {
                                        if let Some(c) = r.get(idx) {
                                            if let Some(n) = SqlValue::from_cell(c).as_f64() {
                                                sum += n;
                                                count += 1;
                                            }
                                        }
                                    }
                                }
                                if count > 0 {
                                    json!(sum / count as f64)
                                } else {
                                    Value::Null
                                }
                            }
                            AggFunc::Min => {
                                let mut min = None;
                                if let Some(idx) = arg_idx {
                                    for r in &rows_in_group {
                                        if let Some(c) = r.get(idx) {
                                            if let Some(n) = SqlValue::from_cell(c).as_f64() {
                                                min = Some(match min {
                                                    Some(cur) => {
                                                        if n < cur {
                                                            n
                                                        } else {
                                                            cur
                                                        }
                                                    }
                                                    None => n,
                                                });
                                            }
                                        }
                                    }
                                }
                                match min {
                                    Some(m) => json!(m),
                                    None => Value::Null,
                                }
                            }
                            AggFunc::Max => {
                                let mut max = None;
                                if let Some(idx) = arg_idx {
                                    for r in &rows_in_group {
                                        if let Some(c) = r.get(idx) {
                                            if let Some(n) = SqlValue::from_cell(c).as_f64() {
                                                max = Some(match max {
                                                    Some(cur) => {
                                                        if n > cur {
                                                            n
                                                        } else {
                                                            cur
                                                        }
                                                    }
                                                    None => n,
                                                });
                                            }
                                        }
                                    }
                                }
                                match max {
                                    Some(m) => json!(m),
                                    None => Value::Null,
                                }
                            }
                        };
                        row_vals.push(agg_val);
                    }
                }
            }
            computed_rows.push(row_vals);
        }

        (out_cols, computed_rows)
    } else {
        // Scalar projections
        let mut out_cols = Vec::new();
        let mut proj_indices = Vec::new();

        for item in &query.select {
            match item {
                SelectItem::Star => {
                    for (idx, h) in headers.iter().enumerate() {
                        out_cols.push(h.clone());
                        proj_indices.push(idx);
                    }
                }
                SelectItem::Column { name, alias } => {
                    let idx = resolve_col_index(col_map, name)?;
                    out_cols.push(alias.clone().unwrap_or_else(|| name.clone()));
                    proj_indices.push(idx);
                }
                SelectItem::Aggregate { .. } => unreachable!(),
            }
        }

        let mut projected_rows = Vec::new();
        for row in filtered_rows {
            let row_vals: Vec<Value> = proj_indices
                .iter()
                .map(|&idx| {
                    let cell = row.get(idx).unwrap_or(&CellValue::None);
                    SqlValue::from_cell(cell).to_json()
                })
                .collect();
            projected_rows.push(row_vals);
        }

        (out_cols, projected_rows)
    };

    // 2. ORDER BY
    if !query.order_by.is_empty() {
        let order_specs: Vec<(usize, bool)> = query
            .order_by
            .iter()
            .filter_map(|(col, is_asc)| {
                // Find column index in out_columns
                for (idx, h) in out_columns.iter().enumerate() {
                    if h.eq_ignore_ascii_case(col) {
                        return Some((idx, *is_asc));
                    }
                }
                // Try from col_map
                if let Ok(c_idx) = resolve_col_index(col_map, col) {
                    if c_idx < out_columns.len() {
                        return Some((c_idx, *is_asc));
                    }
                }
                None
            })
            .collect();

        out_rows.sort_by(|r1, r2| {
            for &(idx, is_asc) in &order_specs {
                let v1 = r1.get(idx).unwrap_or(&Value::Null);
                let v2 = r2.get(idx).unwrap_or(&Value::Null);

                let cmp = match (v1.as_f64(), v2.as_f64()) {
                    (Some(n1), Some(n2)) => {
                        n1.partial_cmp(&n2).unwrap_or(std::cmp::Ordering::Equal)
                    }
                    _ => v1.to_string().cmp(&v2.to_string()),
                };

                if cmp != std::cmp::Ordering::Equal {
                    return if is_asc { cmp } else { cmp.reverse() };
                }
            }
            std::cmp::Ordering::Equal
        });
    }

    // 3. OFFSET and LIMIT
    if let Some(offset) = query.offset {
        if offset < out_rows.len() {
            out_rows = out_rows.split_off(offset);
        } else {
            out_rows.clear();
        }
    }

    if let Some(limit) = query.limit {
        if limit < out_rows.len() {
            out_rows.truncate(limit);
        }
    }

    Ok((out_columns, out_rows))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_sql_tokenizer_and_parser() {
        let sql = "SELECT Narration, SUM(Amount) as Total FROM [FY] WHERE Amount > 1000 GROUP BY Narration ORDER BY Total DESC LIMIT 5";
        let q = parse_query(sql).unwrap();
        assert_eq!(q.select.len(), 2);
        assert_eq!(q.from_sheet, Some("FY".into()));
        assert_eq!(q.group_by, vec!["Narration"]);
        assert_eq!(q.order_by, vec![("Total".into(), false)]);
        assert_eq!(q.limit, Some(5));
    }

    #[test]
    fn test_sql_execution() {
        let headers = vec!["Category".into(), "Amount".into()];
        let mut col_map = BTreeMap::new();
        col_map.insert("category".into(), 0);
        col_map.insert("amount".into(), 1);

        let data = vec![
            vec![CellValue::Text("Food".into()), CellValue::Number(100.0)],
            vec![CellValue::Text("Travel".into()), CellValue::Number(250.0)],
            vec![CellValue::Text("Food".into()), CellValue::Number(150.0)],
        ];

        let sql = "SELECT Category, SUM(Amount) as Total FROM [Sheet] WHERE Amount >= 100 GROUP BY Category ORDER BY Total DESC";
        let q = parse_query(sql).unwrap();
        let (cols, rows) = execute_sql(&q, &headers, &col_map, &data).unwrap();

        assert_eq!(cols, vec!["Category", "Total"]);
        assert_eq!(rows.len(), 2);
        // Food = 250, Travel = 250
        assert_eq!(rows[0][1], json!(250.0));
        assert_eq!(rows[1][1], json!(250.0));
    }

    #[test]
    fn test_sql_query_handler() {
        let workspace = crate::testing::workspace();
        let mut wb = ferroxl::Workbook::new();
        let s = wb.active_sheet_mut().unwrap();
        s.set("A1", ferroxl::CellValue::text("Narration")).unwrap();
        s.set("B1", ferroxl::CellValue::text("Withdrawal")).unwrap();

        s.set("A2", ferroxl::CellValue::text("POONAM KAINTHLA"))
            .unwrap();
        s.set("B2", ferroxl::CellValue::Number(8000.0)).unwrap();

        s.set("A3", ferroxl::CellValue::text("SELF")).unwrap();
        s.set("B3", ferroxl::CellValue::Number(40000.0)).unwrap();

        s.set("A4", ferroxl::CellValue::text("POONAM KAINTHLA"))
            .unwrap();
        s.set("B4", ferroxl::CellValue::Number(8000.0)).unwrap();

        workspace.save(wb, "bank.xlsx").unwrap();

        let args = Args::new(&json!({
            "path": "bank.xlsx",
            "query": "SELECT Narration, SUM(Withdrawal) as Total_Paid, COUNT(*) as Cnt FROM [Sheet1] WHERE Narration LIKE '%POONAM%' GROUP BY Narration"
        }));

        let (summary, payload) = sql_query(&workspace, &args).unwrap();
        assert!(summary.contains("SQL query returned 1 row(s)"), "{summary}");
        assert_eq!(payload["rows"][0][0], json!("POONAM KAINTHLA"));
        assert_eq!(payload["rows"][0][1], json!(16000.0));
        assert_eq!(payload["rows"][0][2], json!(2));
    }

    #[test]
    fn test_sql_group_by_no_collision_and_null_vs_empty() {
        let headers = vec!["A".into(), "B".into(), "Amt".into()];
        let mut col_map = BTreeMap::new();
        col_map.insert("a".into(), 0);
        col_map.insert("b".into(), 1);
        col_map.insert("amt".into(), 2);

        let data = vec![
            vec![
                CellValue::Text("x | y".into()),
                CellValue::Text("z".into()),
                CellValue::Number(10.0),
            ],
            vec![
                CellValue::Text("x".into()),
                CellValue::Text("y | z".into()),
                CellValue::Number(20.0),
            ],
            vec![
                CellValue::None,
                CellValue::Text("k".into()),
                CellValue::Number(5.0),
            ],
            vec![
                CellValue::Text("".into()),
                CellValue::Text("k".into()),
                CellValue::Number(7.0),
            ],
        ];

        let sql = "SELECT A, B, SUM(Amt) as Total FROM [Sheet] GROUP BY A, B";
        let q = parse_query(sql).unwrap();
        let (_cols, rows) = execute_sql(&q, &headers, &col_map, &data).unwrap();
        assert_eq!(rows.len(), 4, "distinct groups must not collide");
    }

    #[test]
    fn test_sql_like_wildcards() {
        assert!(like_match("a%b", "axxxb"));
        assert!(like_match("a%b", "ab"));
        assert!(!like_match("a%b", "axxxc"));
        assert!(like_match("a_c", "abc"));
        assert!(!like_match("a_c", "abbc"));
        assert!(like_match("%foo%bar%", "123foo456bar789"));
        assert!(like_match("%%", "anything"));
    }

    #[test]
    fn test_sql_from_cell_preserves_leading_zeros_and_error_prefix() {
        assert_eq!(
            SqlValue::from_cell(&CellValue::Text("01234".into())),
            SqlValue::Text("01234".into())
        );
        assert_eq!(
            SqlValue::from_cell(&CellValue::Text("1,234.50".into())),
            SqlValue::Number(1234.5)
        );
        assert_eq!(
            SqlValue::from_cell(&CellValue::Error("#REF!".into())),
            SqlValue::Text("#REF!".into())
        );
        assert_eq!(
            SqlValue::from_cell(&CellValue::Error("DIV/0!".into())),
            SqlValue::Text("#DIV/0!".into())
        );
    }
}
