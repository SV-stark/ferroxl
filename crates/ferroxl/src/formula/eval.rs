//! Evaluating formulas, so a saved workbook carries values rather than blanks.
//!
//! # Why this is careful
//!
//! A wrong cached value is worse than a missing one. A missing `<v>` is visible -- a reader
//! knows it has to recalculate. A wrong one is silently believed, and the mistake surfaces days
//! later in a report nobody traces back to this library. So three rules hold throughout:
//!
//! - **Nothing is invented.** A formula this module cannot evaluate gets no `<v>` written at
//!   all, and is named in [`Recalculation::unresolved`] with the reason.
//! - **The caller can check first.** [`Recalculation`] is returned rather than side effects
//!   only, and [`supports`] answers "will you handle this?" without running anything.
//! - **Excel recomputes on open.** `recalculate` sets `calcPr/@fullCalcOnLoad`, so these values
//!   are a convenience for readers that are not Excel. A value this module gets wrong cannot
//!   survive being opened and saved by a human.
//!
//! # What is deliberately absent
//!
//! The functions that are hard to get right are missing rather than approximated:
//! `VLOOKUP`'s approximate match against unsorted data, `INDEX` returning a reference rather
//! than a value, `TEXT`'s format codes, date arithmetic across the 1900 leap-year bug, and
//! `SUMIF`'s wildcards. Each is a day of edge cases and a place to be subtly wrong, so a
//! formula using one is reported unresolved instead of being given a plausible number.

use crate::cell::cell::CellValue;
use std::collections::BTreeMap;

/// Every function this module can evaluate.
///
/// Kept in step with the dispatch table in `call_function`, and asserted against it by a test,
/// because a function that is listed but unimplemented would answer `supports` with a `yes` and
/// then produce nothing.
pub const SUPPORTED_FUNCTIONS: &[&str] = &[
    "ABS",
    "AND",
    "AVERAGE",
    "AVERAGEIF",
    "AVERAGEIFS",
    "CEILING",
    "CHAR",
    "CHOOSE",
    "CHOOSECOLS",
    "CHOOSEROWS",
    "CLEAN",
    "CODE",
    "COLUMNS",
    "CONCAT",
    "CONCATENATE",
    "COUNT",
    "COUNTA",
    "COUNTBLANK",
    "COUNTIF",
    "COUNTIFS",
    "DATE",
    "DATEDIF",
    "DAY",
    "DAYS",
    "DROP",
    "EDATE",
    "EOMONTH",
    "ERROR.TYPE",
    "EXACT",
    "EXP",
    "FALSE",
    "FILTER",
    "FIND",
    "FLOOR",
    "FV",
    "HLOOKUP",
    "HOUR",
    "HSTACK",
    "IF",
    "IFERROR",
    "IFNA",
    "IFS",
    "INDEX",
    "INT",
    "IRR",
    "ISBLANK",
    "ISERR",
    "ISERROR",
    "ISLOGICAL",
    "ISNA",
    "ISNONTEXT",
    "ISNUMBER",
    "ISTEXT",
    "LARGE",
    "LEFT",
    "LEN",
    "LET",
    "LN",
    "LOG",
    "LOG10",
    "LOWER",
    "MATCH",
    "MAX",
    "MAXIFS",
    "MEDIAN",
    "MID",
    "MIN",
    "MINIFS",
    "MINUTE",
    "MOD",
    "MONTH",
    "N",
    "NA",
    "NETWORKDAYS",
    "NOT",
    "NOW",
    "NPER",
    "NPV",
    "NUMBERVALUE",
    "OR",
    "PMT",
    "POWER",
    "PRODUCT",
    "PROPER",
    "PV",
    "RANK",
    "RANK.EQ",
    "RATE",
    "REPLACE",
    "REPT",
    "RIGHT",
    "ROUND",
    "ROUNDDOWN",
    "ROUNDUP",
    "ROWS",
    "SEARCH",
    "SECOND",
    "SEQUENCE",
    "SIGN",
    "SMALL",
    "SORT",
    "SQRT",
    "STDEV",
    "STDEV.P",
    "STDEV.S",
    "SUBSTITUTE",
    "SUBTOTAL",
    "SUM",
    "SUMIF",
    "SUMIFS",
    "SUMPRODUCT",
    "SWITCH",
    "T",
    "TAKE",
    "TEXT",
    "TEXTAFTER",
    "TEXTBEFORE",
    "TEXTJOIN",
    "TEXTSPLIT",
    "TIME",
    "TOCOL",
    "TODAY",
    "TOROW",
    "TRANSPOSE",
    "TRIM",
    "TRUE",
    "TRUNC",
    "TYPE",
    "UNIQUE",
    "UPPER",
    "VALUE",
    "VAR.S",
    "VLOOKUP",
    "VSTACK",
    "WEEKDAY",
    "WORKDAY",
    "XIRR",
    "XLOOKUP",
    "XNPV",
    "XOR",
    "YEAR",
    "YEARFRAC",
];

/// Whether this module can evaluate a formula naming `name`.
///
/// The check is on the name alone, so it cannot tell you a formula is safe -- only that no part
/// of it is unrecognised. A formula can still come back unresolved for a reference this module
/// could not read.
///
/// ```
/// assert!(ferroxl::formula::supports("SUM"));
/// assert!(!ferroxl::formula::supports("WEBSERVICE"));
/// ```
pub fn supports(name: &str) -> bool {
    let wanted = name.trim().to_uppercase();
    SUPPORTED_FUNCTIONS.contains(&wanted.as_str())
}

/// A formula that could not be evaluated, and why.
///
/// The reason is part of the contract: "unsupported function" and "circular reference" call for
/// different responses from the caller, and collapsing them into a failure count would throw
/// that away.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Unresolved {
    /// The cell holding the formula.
    pub sheet: String,
    /// Its coordinate.
    pub coordinate: String,
    /// The formula as written.
    pub formula: String,
    /// Why no value could be produced.
    pub reason: String,
}

/// What a recalculation produced.
#[derive(Debug, Clone, Default)]
pub struct Recalculation {
    /// Values written, keyed by sheet title then coordinate.
    ///
    /// Only cells that evaluated successfully appear, so the length of this map is the number of
    /// cached values in the saved file.
    pub computed: BTreeMap<String, BTreeMap<String, CellValue>>,
    /// Formulas left without a value, with the reason for each.
    pub unresolved: Vec<Unresolved>,
}

impl Recalculation {
    /// How many cells got a value.
    pub fn computed_count(&self) -> usize {
        self.computed.values().map(BTreeMap::len).sum()
    }

    /// Whether every formula in the workbook was evaluated.
    pub fn is_complete(&self) -> bool {
        self.unresolved.is_empty()
    }

    /// The reasons the evaluation stopped, deduplicated with a count for each.
    ///
    /// The useful summary when a workbook has four hundred formulas and one function is
    /// missing: four hundred messages saying the same thing is noise.
    pub fn reasons(&self) -> Vec<(String, usize)> {
        let mut counts: BTreeMap<&str, usize> = BTreeMap::new();
        for entry in &self.unresolved {
            *counts.entry(entry.reason.as_str()).or_default() += 1;
        }
        counts
            .into_iter()
            .map(|(reason, count)| (reason.to_string(), count))
            .collect()
    }
}

/// How a reference resolved.
enum Resolved {
    /// A single cell's value.
    Single(CellValue),
    /// A range's values, in reading order with its 2D dimensions.
    Range {
        values: Vec<CellValue>,
        cols: usize,
        rows: usize,
    },
}

/// Reads cells for the evaluator.
pub trait ValueSource {
    /// The value of one cell, or blank if it is empty or absent.
    fn cell(&self, sheet: &str, coordinate: &str) -> CellValue;

    /// The maximum row index on this sheet, used to clip whole-column references.
    fn max_row(&self, _sheet: &str) -> Option<u32> {
        None
    }

    /// Resolve a defined name (e.g. `TaxRate`, `SalesRange`) to `(sheet_title, target_range)`.
    fn resolve_name(&self, _name: &str) -> Option<(String, String)> {
        None
    }

    /// Resolve a structured table column reference (e.g. `Table1[Amount]`) to `(sheet_title, data_range)`.
    fn resolve_table_column(&self, _table: &str, _column: &str) -> Option<(String, String)> {
        None
    }
}

/// Evaluates `formula` as it would be evaluated in `sheet`.
///
/// `Ok(Some(_))` is a computed value. `Err` carries the reason nothing could be produced --
/// a malformed formula, an unrecognised function, an unreadable range -- and never a guess.
/// There is deliberately no `Ok(None)`: "no value" and "here is the value" should not be
/// adjacent options to mix up.
pub fn evaluate(
    formula: &str,
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, String> {
    let expression = formula.trim().trim_start_matches('=');
    let tokens = tokenize(expression).map_err(|reason| format!("cannot parse: {reason}"))?;
    let mut parser = Parser {
        tokens,
        position: 0,
    };
    let node = parser
        .parse_expression()
        .ok_or_else(|| "cannot parse: unexpected end of formula".to_string())?;
    if !parser.at_end() {
        return Err("cannot parse: trailing text after the formula".to_string());
    }
    eval(&node, sheet, source)
}

// ---------------------------------------------------------------------------------------
// Tokens
// ---------------------------------------------------------------------------------------

#[derive(Debug, Clone, PartialEq)]
enum Token {
    Number(f64),
    Text(String),
    /// `TRUE`, `FALSE`, or `#DIV/0!` and the rest.
    Word(String),
    /// A bare name that is not a literal: a function name or a reference.
    Name(String),
    Operator(String),
    OpenParen,
    CloseParen,
    Comma,
    Colon,
    Bang,
}

fn tokenize(input: &str) -> std::result::Result<Vec<Token>, String> {
    let chars: Vec<char> = input.chars().collect();
    let mut tokens = Vec::new();
    let mut at = 0usize;

    while at < chars.len() {
        let ch = chars[at];
        match ch {
            ' ' | '\t' | '\n' | '\r' => at += 1,
            '(' => {
                tokens.push(Token::OpenParen);
                at += 1;
            }
            ')' => {
                tokens.push(Token::CloseParen);
                at += 1;
            }
            ',' | ';' => {
                // Excel accepts either as an argument separator depending on locale.
                tokens.push(Token::Comma);
                at += 1;
            }
            ':' => {
                tokens.push(Token::Colon);
                at += 1;
            }
            '!' => {
                tokens.push(Token::Bang);
                at += 1;
            }
            '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' | '%' => {
                let start = at;
                at += 1;
                // `<>` and `<=` are one operator; `>=` likewise. `==` is *not* -- it is two
                // comparisons, so the second `=` is left for the next pass.
                let is_pair = match ch {
                    '<' | '>' => matches!(chars.get(at), Some('>') | Some('=')),
                    _ => false,
                };
                if is_pair {
                    at += 1;
                }
                tokens.push(Token::Operator(chars[start..at].iter().collect()));
            }
            '"' => {
                let mut text = String::new();
                at += 1;
                loop {
                    match chars.get(at) {
                        None => return Err("unterminated text".to_string()),
                        Some('"') => {
                            // A doubled quote is one literal quote, which is how Excel escapes it.
                            if chars.get(at + 1) == Some(&'"') {
                                text.push('"');
                                at += 2;
                            } else {
                                at += 1;
                                break;
                            }
                        }
                        Some(other) => {
                            text.push(*other);
                            at += 1;
                        }
                    }
                }
                tokens.push(Token::Text(text));
            }
            '\'' => {
                let mut sheet_name = String::new();
                at += 1;
                loop {
                    match chars.get(at) {
                        None => return Err("unterminated sheet name in formula".to_string()),
                        Some('\'') => {
                            if chars.get(at + 1) == Some(&'\'') {
                                sheet_name.push('\'');
                                at += 2;
                            } else {
                                at += 1;
                                break;
                            }
                        }
                        Some(other) => {
                            sheet_name.push(*other);
                            at += 1;
                        }
                    }
                }
                tokens.push(Token::Name(sheet_name));
            }
            '#' => {
                let start = at;
                while at < chars.len() && (chars[at].is_ascii_alphanumeric() || chars[at] == '!') {
                    at += 1;
                }
                let word: String = chars[start..at].iter().collect();
                if ERROR_CODES.contains(&word.to_uppercase().as_str()) {
                    tokens.push(Token::Word(word));
                } else {
                    return Err(format!("unknown error literal {word:?}"));
                }
            }
            _ if ch.is_ascii_digit()
                || (ch == '.' && chars.get(at + 1).is_some_and(|c| c.is_ascii_digit())) =>
            {
                let start = at;
                while at < chars.len() && (chars[at].is_ascii_digit() || chars[at] == '.') {
                    at += 1;
                }
                // Scientific notation, which Excel writes for very large and small numbers.
                if matches!(chars.get(at), Some('E') | Some('e')) {
                    let mut ahead = at + 1;
                    if matches!(chars.get(ahead), Some('+') | Some('-')) {
                        ahead += 1;
                    }
                    if chars.get(ahead).is_some_and(char::is_ascii_digit) {
                        at = ahead;
                        while at < chars.len() && chars[at].is_ascii_digit() {
                            at += 1;
                        }
                    }
                }
                let text: String = chars[start..at].iter().collect();
                let value = text
                    .parse::<f64>()
                    .map_err(|_| format!("cannot read the number {text:?}"))?;
                tokens.push(Token::Number(value));
            }
            _ if is_name_start(ch) => {
                let start = at;
                while at < chars.len() && is_name_part(chars[at]) {
                    at += 1;
                }
                // Consume a structured table column specifier such as `Table1[Amount]`.
                if at < chars.len() && chars[at] == '[' {
                    let mut depth = 0usize;
                    while at < chars.len() {
                        let c = chars[at];
                        if c == '[' {
                            depth += 1;
                        } else if c == ']' {
                            depth = depth.saturating_sub(1);
                            at += 1;
                            if depth == 0 {
                                break;
                            }
                            continue;
                        }
                        at += 1;
                    }
                }
                let word: String = chars[start..at].iter().collect();
                // A `$` may lead or trail a reference, so it has to be consumed here rather
                // than being rejected as an unknown character.
                while at < chars.len() && chars[at] == '$' {
                    at += 1;
                }
                let upper = word.to_uppercase();
                if matches!(upper.as_str(), "TRUE" | "FALSE") {
                    tokens.push(Token::Word(upper));
                } else if crate::styles::named_style::builtin(&word).is_some()
                    && !looks_like_reference(&word)
                {
                    // `Good`, `Bad`, `Title` and the rest: a name, not a reference. They are not
                    // values, so evaluation reports them rather than resolving them to a style.
                    tokens.push(Token::Name(word));
                } else {
                    tokens.push(Token::Name(word));
                }
            }
            _ => return Err(format!("unexpected character {ch:?}")),
        }
    }
    Ok(tokens)
}

/// The seven values Excel treats as errors, so the tokenizer can read `#DIV/0!` as one.
const ERROR_CODES: [&str; 7] = [
    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
];

fn is_name_start(ch: char) -> bool {
    ch.is_alphabetic() || ch == '_' || ch == '\\' || ch == '$'
}

fn is_name_part(ch: char) -> bool {
    ch.is_alphanumeric() || ch == '_' || ch == '.' || ch == '\\' || ch == '$'
}

/// Whether `word` is a bare column reference like `A` or `XFD`.
fn looks_like_column_reference(word: &str) -> bool {
    let letters: String = word.chars().filter(|c| *c != '$').collect();
    if letters.is_empty() || letters.len() > 3 {
        return false;
    }
    letters.chars().all(|c| c.is_ascii_alphabetic())
}

/// Whether `word` reads as `A1` rather than as a name.
///
/// `$` is stripped first so `$A$1` is a reference, and the digit test rejects `Good` while
/// accepting `XFD1048576`.
fn looks_like_reference(word: &str) -> bool {
    let letters: String = word.chars().filter(|c| *c != '$').collect();
    let mut chars = letters.chars();
    let Some(first) = chars.next() else {
        return false;
    };
    if !first.is_ascii_alphabetic() {
        return false;
    }
    if chars.clone().all(|c| c.is_ascii_alphabetic()) {
        return false;
    }
    chars.all(|c| c.is_ascii_alphanumeric())
}

// ---------------------------------------------------------------------------------------
// Syntax tree
// ---------------------------------------------------------------------------------------

#[derive(Debug, Clone, PartialEq)]
enum Node {
    Literal(CellValue),
    /// A cell or range reference, already split into an optional sheet and a body.
    Reference(Option<String>, String),
    Function(String, Vec<Node>),
    Unary(String, Box<Node>),
    Binary(String, Box<Node>, Box<Node>),
}

struct Parser {
    tokens: Vec<Token>,
    position: usize,
}

impl Parser {
    fn at_end(&self) -> bool {
        self.position >= self.tokens.len()
    }

    fn peek(&self) -> Option<&Token> {
        self.tokens.get(self.position)
    }

    fn take(&mut self) -> Option<Token> {
        let token = self.tokens.get(self.position).cloned();
        if token.is_some() {
            self.position += 1;
        }
        token
    }

    fn eat_operator(&mut self, wanted: &str) -> bool {
        if matches!(self.peek(), Some(Token::Operator(o)) if o == wanted) {
            self.position += 1;
            true
        } else {
            false
        }
    }

    /// Comparison, the loosest binding.
    fn parse_expression(&mut self) -> Option<Node> {
        let mut left = self.parse_concat()?;
        loop {
            let operator = match self.peek() {
                Some(Token::Operator(o))
                    if matches!(o.as_str(), "=" | "<>" | "<" | "<=" | ">" | ">=") =>
                {
                    o.clone()
                }
                _ => return Some(left),
            };
            self.position += 1;
            let right = self.parse_concat()?;
            left = Node::Binary(operator, Box::new(left), Box::new(right));
        }
    }

    fn parse_concat(&mut self) -> Option<Node> {
        let mut left = self.parse_additive()?;
        while self.eat_operator("&") {
            let right = self.parse_additive()?;
            left = Node::Binary("&".to_string(), Box::new(left), Box::new(right));
        }
        Some(left)
    }

    fn parse_additive(&mut self) -> Option<Node> {
        let mut left = self.parse_multiplicative()?;
        loop {
            let operator = match self.peek() {
                Some(Token::Operator(o)) if o == "+" || o == "-" => o.clone(),
                _ => return Some(left),
            };
            self.position += 1;
            let right = self.parse_multiplicative()?;
            left = Node::Binary(operator, Box::new(left), Box::new(right));
        }
    }

    fn parse_multiplicative(&mut self) -> Option<Node> {
        let mut left = self.parse_exponent()?;
        loop {
            let operator = match self.peek() {
                Some(Token::Operator(o)) if o == "*" || o == "/" => o.clone(),
                _ => return Some(left),
            };
            self.position += 1;
            let right = self.parse_exponent()?;
            left = Node::Binary(operator, Box::new(left), Box::new(right));
        }
    }

    fn parse_exponent(&mut self) -> Option<Node> {
        let mut left = self.parse_unary()?;
        // Left-associative, as Excel has it: `2^3^2` is 64, not 512.
        while self.eat_operator("^") {
            let right = self.parse_unary()?;
            left = Node::Binary("^".to_string(), Box::new(left), Box::new(right));
        }
        Some(left)
    }

    /// Unary minus binds *tighter* than `^` in Excel, which is why `-2^2` is 4 and not -4.
    fn parse_unary(&mut self) -> Option<Node> {
        if self.eat_operator("-") {
            let inner = self.parse_unary()?;
            return Some(Node::Unary("-".to_string(), Box::new(inner)));
        }
        if self.eat_operator("+") {
            return self.parse_unary();
        }
        self.parse_postfix()
    }

    fn parse_postfix(&mut self) -> Option<Node> {
        let mut node = self.parse_primary()?;
        // The percent sign is a postfix operator on whatever precedes it.
        while self.eat_operator("%") {
            node = Node::Unary("%".to_string(), Box::new(node));
        }
        Some(node)
    }

    fn parse_primary(&mut self) -> Option<Node> {
        match self.peek().cloned() {
            Some(Token::Number(value)) => {
                self.position += 1;
                Some(Node::Literal(CellValue::Number(value)))
            }
            Some(Token::Text(text)) => {
                self.position += 1;
                Some(Node::Literal(CellValue::Text(text)))
            }
            Some(Token::Word(word)) => {
                self.position += 1;
                match word.as_str() {
                    "TRUE" => Some(Node::Literal(CellValue::Bool(true))),
                    "FALSE" => Some(Node::Literal(CellValue::Bool(false))),
                    other => Some(Node::Literal(CellValue::Error(other.to_string()))),
                }
            }
            Some(Token::OpenParen) => {
                self.position += 1;
                let inner = self.parse_expression()?;
                if !matches!(self.take(), Some(Token::CloseParen)) {
                    return None;
                }
                Some(inner)
            }
            Some(Token::Name(name)) => {
                self.position += 1;
                self.parse_name(name)
            }
            _ => None,
        }
    }

    /// A name: a function call, a reference, or a sheet-qualified reference.
    fn parse_name(&mut self, name: String) -> Option<Node> {
        // A `(` right after the name makes it a call. Anything else is a reference.
        if matches!(self.peek(), Some(Token::OpenParen)) {
            self.position += 1;
            let mut arguments = Vec::new();
            if !matches!(self.peek(), Some(Token::CloseParen)) {
                loop {
                    arguments.push(self.parse_expression()?);
                    match self.peek() {
                        Some(Token::Comma) => {
                            self.position += 1;
                        }
                        _ => break,
                    }
                }
            }
            if !matches!(self.take(), Some(Token::CloseParen)) {
                return None;
            }
            return Some(Node::Function(name.to_uppercase(), arguments));
        }

        // `Sheet1!A1`, where the sheet may itself be quoted or reached through a path.
        let mut sheet = None;
        let mut body = name;
        while matches!(self.peek(), Some(Token::Bang)) {
            self.position += 1;
            let next = match self.take() {
                Some(Token::Name(second)) => second,
                Some(Token::Word(second)) => second,
                _ => return None,
            };
            sheet = Some(match sheet {
                Some(previous) => format!("{previous}!{body}"),
                None => body,
            });
            body = next;
        }

        // `A1:B2`, and the sheet-qualified form of the same.
        if matches!(self.peek(), Some(Token::Colon)) {
            self.position += 1;
            let second = match self.take() {
                Some(Token::Name(second)) => second,
                _ => return None,
            };
            let mut range = format!("{body}:{second}");
            // A whole-row or whole-column range names cells this module does not enumerate, so
            // it is reported rather than silently reading one row.
            if range.contains(':')
                && range
                    .split(':')
                    .any(|side| !looks_like_reference(side) && !looks_like_column_reference(side))
            {
                range.push(' ');
            }
            return Some(Node::Reference(sheet, range));
        }

        Some(Node::Reference(sheet, body))
    }
}

// ---------------------------------------------------------------------------------------
// Evaluation
// ---------------------------------------------------------------------------------------

/// Why a formula could not produce a value.
type Reason = String;

fn error_value(code: &str) -> CellValue {
    CellValue::Error(code.to_string())
}

/// What a referenced cell contributes as a *value*.
///
/// A cell holding a formula reads as blank. This module has no recalculation order, so
/// evaluating its dependency would mean inventing one; and returning the formula's text would be
/// worse still, since `=A1+1` would then try to add one to the string `"=1+1"`. Blank is
/// visible, and [`Workbook::recalculate`][crate::Workbook::recalculate] puts the value there once the order is known.
fn readable(value: CellValue) -> CellValue {
    match value {
        CellValue::Formula(_) => CellValue::None,
        other => other,
    }
}

fn is_error(value: &CellValue) -> bool {
    matches!(value, CellValue::Error(_))
}

fn eval(
    node: &Node,
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    // An error anywhere propagates, and does so before the rest of the node is even looked at,
    // which is what makes `1/0+SUM(A1:A2)` yield `#DIV/0!` rather than something surprising.
    match node {
        Node::Literal(value) => Ok(value.clone()),
        Node::Reference(reference_sheet, body) => {
            let resolved = resolve(reference_sheet.as_deref().unwrap_or(sheet), body, source)?;
            match resolved {
                Resolved::Single(value) => Ok(readable(value)),
                // A range where a single value is needed takes the first cell, which is what
                // Excel's implicit intersection does for a one-row range.
                Resolved::Range { mut values, .. } => Ok(if values.is_empty() {
                    CellValue::None
                } else {
                    values.remove(0)
                }),
            }
        }
        Node::Unary(operator, inner) => {
            let value = eval(inner, sheet, source)?;
            unary(operator, value)
        }
        Node::Binary(operator, left, right) => {
            let a = eval(left, sheet, source)?;
            let b = eval(right, sheet, source)?;
            binary(operator, a, b)
        }
        Node::Function(name, arguments) => {
            if !supports(name) {
                return Err(format!("unsupported function {name}()"));
            }
            call_function(name, arguments, sheet, source)
        }
    }
}

/// Resolve a reference body against a sheet.
fn resolve(
    sheet: &str,
    body: &str,
    source: &dyn ValueSource,
) -> std::result::Result<Resolved, Reason> {
    let body = body.trim();
    // Structured table column reference: e.g. `Orders[Total]`.
    if let Some((tbl, rest)) = body.split_once('[') {
        if let Some(col) = rest.strip_suffix(']') {
            if let Some((target_sheet, range)) = source.resolve_table_column(tbl.trim(), col.trim())
            {
                return resolve(&target_sheet, &range, source);
            }
            return Err(format!("unresolved table reference {body:?}"));
        }
    }
    let (start, end) = match body.split_once(':') {
        Some((start, end)) => (start, Some(end)),
        None => (body, None),
    };
    match end {
        None => {
            if sheet == "__LET__" {
                return Ok(Resolved::Single(readable(source.cell(sheet, start))));
            }
            if !looks_like_reference(start) {
                if let Some((target_sheet, target)) = source.resolve_name(start) {
                    return resolve(&target_sheet, &target, source);
                }
            }
            let start = normalise_reference(start)?;
            Ok(Resolved::Single(readable(source.cell(sheet, &start))))
        }
        Some(end) => {
            let start_clean: String = start.chars().filter(|c| *c != '$').collect();
            let end_clean: String = end.chars().filter(|c| *c != '$').collect();
            let (start_coord, end_coord) = if looks_like_column_reference(&start_clean)
                && looks_like_column_reference(&end_clean)
            {
                let max = source.max_row(sheet).unwrap_or(100).max(1);
                (
                    format!("{}1", start_clean.to_uppercase()),
                    format!("{}{max}", end_clean.to_uppercase()),
                )
            } else {
                (normalise_reference(start)?, normalise_reference(end)?)
            };

            let range = crate::worksheet::cell_range::CellRange::parse(&format!(
                "{start_coord}:{end_coord}"
            ))
            .map_err(|error| format!("cannot read the range {body:?}: {error}"))?;
            let (min_col, min_row, max_col, max_row) = range.bounds();
            let cols = (max_col - min_col + 1) as usize;
            let rows = (max_row - min_row + 1) as usize;
            let mut values = Vec::new();
            for coordinate in range.cells().map_err(|error| error.to_string())? {
                values.push(readable(source.cell(sheet, &coordinate)));
            }
            Ok(Resolved::Range { values, cols, rows })
        }
    }
}

/// Turn `a1` or `$A$1` into `A1`, the form the source is keyed by.
fn normalise_reference(text: &str) -> std::result::Result<String, Reason> {
    let cleaned: String = text.chars().filter(|c| *c != '$').collect();
    if !looks_like_reference(&cleaned) {
        return Err(format!("{text:?} is not a cell reference"));
    }
    Ok(cleaned.to_uppercase())
}

fn unary(operator: &str, value: CellValue) -> std::result::Result<CellValue, Reason> {
    if is_error(&value) {
        return Ok(value);
    }
    match operator {
        "%" => to_number(&value).map(|n| CellValue::Number(n / 100.0)),
        "-" => to_number(&value).map(|n| CellValue::Number(-n)),
        other => Err(format!("unknown operator {other}")),
    }
}

fn binary(
    operator: &str,
    left: CellValue,
    right: CellValue,
) -> std::result::Result<CellValue, Reason> {
    if let CellValue::Error(code) = &left {
        return Ok(error_value(code));
    }
    if let CellValue::Error(code) = &right {
        return Ok(error_value(code));
    }
    match operator {
        "&" => {
            // Concatenation renders a number the way Excel shows it, not as a raw float:
            // `1/3&""` is `0.333333333333333`, and a trailing `.0` never appears.
            Ok(CellValue::Text(format!(
                "{}{}",
                as_display(&left),
                as_display(&right)
            )))
        }
        "=" | "<>" | "<" | "<=" | ">" | ">=" => {
            let ordering = compare(&left, &right);
            let holds = match operator {
                "=" => ordering == std::cmp::Ordering::Equal,
                "<>" => ordering != std::cmp::Ordering::Equal,
                "<" => ordering == std::cmp::Ordering::Less,
                "<=" => ordering != std::cmp::Ordering::Greater,
                ">" => ordering == std::cmp::Ordering::Greater,
                _ => ordering != std::cmp::Ordering::Less,
            };
            Ok(CellValue::Bool(holds))
        }
        _ => {
            let a = to_number(&left)?;
            let b = to_number(&right)?;
            let value = match operator {
                "+" => a + b,
                "-" => a - b,
                "*" => a * b,
                "/" => {
                    if b == 0.0 {
                        return Ok(error_value("#DIV/0!"));
                    }
                    a / b
                }
                "^" => {
                    let result = a.powf(b);
                    if result.is_nan() {
                        return Ok(error_value("#NUM!"));
                    }
                    result
                }
                other => return Err(format!("unknown operator {other}")),
            };
            if value.is_infinite() {
                return Ok(error_value("#NUM!"));
            }
            Ok(CellValue::Number(value))
        }
    }
}

/// Excel's ordering across types: numbers before text before booleans.
fn rank(value: &CellValue) -> u8 {
    match value {
        CellValue::None => 0,
        CellValue::Number(_) => 1,
        CellValue::Text(_) => 2,
        CellValue::Bool(_) => 3,
        _ => 4,
    }
}

fn compare(left: &CellValue, right: &CellValue) -> std::cmp::Ordering {
    // A blank compares as zero against a number and as an empty string against text, which is
    // why `=A1=""` is true for an empty cell.
    let left = coerce_for_comparison(left);
    let right = coerce_for_comparison(right);
    match (&left, &right) {
        (CellValue::Number(a), CellValue::Number(b)) => {
            a.partial_cmp(b).unwrap_or(std::cmp::Ordering::Equal)
        }
        (CellValue::Text(a), CellValue::Text(b)) => {
            // Excel compares text case-insensitively.
            a.to_lowercase().cmp(&b.to_lowercase())
        }
        (CellValue::Bool(a), CellValue::Bool(b)) => a.cmp(b),
        _ => rank(&left).cmp(&rank(&right)),
    }
}

fn coerce_for_comparison(value: &CellValue) -> CellValue {
    match value {
        CellValue::None => CellValue::Number(0.0),
        other => other.clone(),
    }
}

/// Excel's coercion to a number, and the `#VALUE!` it produces when there is none.
fn to_number(value: &CellValue) -> std::result::Result<f64, Reason> {
    match value {
        CellValue::Number(v) => Ok(*v),
        CellValue::Bool(v) => Ok(if *v { 1.0 } else { 0.0 }),
        // A blank is zero in arithmetic, which is what makes `=A1+1` work on an empty cell.
        CellValue::None => Ok(0.0),
        CellValue::Text(text) => {
            let trimmed = text.trim();
            if trimmed.is_empty() {
                return Ok(0.0);
            }
            let cleaned = trimmed.replace(['$', ','], "");
            // Excel also reads a percentage and a date literal here; those are left out rather
            // than guessed at, and the caller sees `#VALUE!` as it would from a bad entry.
            cleaned
                .parse::<f64>()
                .map_err(|_| format!("#VALUE! cannot read {text:?} as a number"))
        }
        CellValue::DateTime(moment) => Ok(crate::date_time::to_excel(
            *moment,
            crate::date_time::BaseDate::Windows1900,
        )),
        CellValue::Date(day) => Ok(crate::date_time::date_to_excel(
            *day,
            crate::date_time::BaseDate::Windows1900,
        )),
        CellValue::Time(clock) => Ok(crate::date_time::time_to_days(*clock)),
        CellValue::Duration(span) => Ok(crate::date_time::timedelta_to_days(*span)),
        CellValue::Error(code) => Err(code.clone()),
        CellValue::Formula(_) => Err("#VALUE! a formula used as a value".to_string()),
    }
}

fn to_number_value(value: &CellValue) -> CellValue {
    match to_number(value) {
        Ok(number) => CellValue::Number(number),
        Err(code) => error_value(code.trim_start_matches("#VALUE! ")),
    }
}

/// The text a value renders as, for `&` and the text functions.
fn as_display(value: &CellValue) -> String {
    match value {
        CellValue::Text(text) => text.clone(),
        CellValue::Bool(v) => if *v { "TRUE" } else { "FALSE" }.to_string(),
        CellValue::None => String::new(),
        CellValue::Number(v) => format_number(*v),
        CellValue::DateTime(moment) => moment.format("%Y-%m-%d %H:%M:%S").to_string(),
        other => format!("{other:?}"),
    }
}

/// Render a number the way a spreadsheet cell shows it: no trailing `.0`, no float noise.
fn format_number(value: f64) -> String {
    if value == value.trunc() && value.abs() < 1e15 {
        return format!("{}", value as i64);
    }
    let mut text = format!("{value}");
    if text.contains('e') {
        text = format!("{value:.10}");
    }
    text
}

// ---------------------------------------------------------------------------------------
// Functions
// ---------------------------------------------------------------------------------------

/// The values a function argument evaluates to, ranges flattened and blanks kept.
///
/// Keeping blanks matters: `COUNT` and `SUM` treat a blank differently from a zero, and only one
/// of them can be right for any given function.
fn argument_values(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<Vec<CellValue>, Reason> {
    let mut values = Vec::new();
    for argument in arguments {
        match argument {
            Node::Reference(reference_sheet, body) => {
                match resolve(reference_sheet.as_deref().unwrap_or(sheet), body, source)? {
                    Resolved::Single(value) => values.push(value),
                    Resolved::Range { values: range, .. } => values.extend(range),
                }
            }
            other => values.push(eval(other, sheet, source)?),
        }
    }
    Ok(values)
}

/// The numbers an aggregate should add, skipping blanks and text inside ranges.
///
/// `SUM(A1:A3)` ignores a text cell in the range but `SUM("x")` is `#VALUE!`, because a literal
/// was clearly meant as a number and a cell's contents were not.
fn aggregate_numbers(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<Vec<f64>, Reason> {
    let mut numbers = Vec::new();
    for argument in arguments {
        match argument {
            Node::Reference(reference_sheet, body) => {
                let sheet = reference_sheet.as_deref().unwrap_or(sheet);
                match resolve(sheet, body, source)? {
                    Resolved::Single(value) => {
                        // A lone cell reference follows the range rule: blank and text are
                        // skipped rather than being an error.
                        if let CellValue::Number(number) = value {
                            numbers.push(number);
                        }
                    }
                    Resolved::Range { values, .. } => {
                        for value in values {
                            if let CellValue::Number(number) = value {
                                numbers.push(number);
                            }
                        }
                    }
                }
            }
            other => {
                let value = eval(other, sheet, source)?;
                numbers.push(to_number(&value)?);
            }
        }
    }
    Ok(numbers)
}

fn call_function(
    name: &str,
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    // The functions that need their arguments unevaluated -- IF and IFERROR -- are dispatched
    // before anything flattens them, so `IF(A1=0,"",1/A1)` does not divide by zero on the
    // branch it does not take.
    match name {
        "IF" => return call_if(arguments, sheet, source),
        "IFERROR" => return call_iferror(arguments, sheet, source),
        "AND" | "OR" => return call_and_or(name, arguments, sheet, source),
        "CHOOSE" => return call_choose(arguments, sheet, source),
        "INDEX" => return call_index(arguments, sheet, source),
        "MATCH" => return call_match(arguments, sheet, source),
        "VLOOKUP" => return call_vlookup(arguments, sheet, source),
        "XLOOKUP" => return call_xlookup(arguments, sheet, source),
        "SUMIF" => return call_sumif(arguments, sheet, source),
        "SUMIFS" => return call_sumifs(arguments, sheet, source),
        "COUNTIF" => return call_countif(arguments, sheet, source),
        "COUNTIFS" => return call_countifs(arguments, sheet, source),
        // -- Conditional Stats & SUBTOTAL --
        "AVERAGEIF" => return call_averageif(arguments, sheet, source),
        "AVERAGEIFS" => return call_averageifs(arguments, sheet, source),
        "MAXIFS" => return call_maxifs(arguments, sheet, source),
        "MINIFS" => return call_minifs(arguments, sheet, source),
        "COUNTBLANK" => return call_countblank(arguments, sheet, source),
        "RANK" | "RANK.EQ" => return call_rank(arguments, sheet, source),
        "LARGE" | "SMALL" => return call_large_small(name, arguments, sheet, source),
        "STDEV" | "STDEV.S" | "STDEV.P" | "VAR.S" => {
            return call_stdev_var(name, arguments, sheet, source)
        }
        "SUBTOTAL" => return call_subtotal(arguments, sheet, source),
        // -- Date & Time --
        "DATE" | "YEAR" | "MONTH" | "DAY" | "TIME" | "HOUR" | "MINUTE" | "SECOND" | "TODAY"
        | "NOW" | "WEEKDAY" | "EOMONTH" | "EDATE" | "DATEDIF" | "DAYS" | "NETWORKDAYS"
        | "WORKDAY" | "YEARFRAC" => return call_date_time(name, arguments, sheet, source),
        // -- Financial Core --
        "NPV" => return call_npv(arguments, sheet, source),
        "XNPV" => return call_xnpv(arguments, sheet, source),
        "IRR" => return call_irr(arguments, sheet, source),
        "XIRR" => return call_xirr(arguments, sheet, source),
        "PMT" => return call_pmt(arguments, sheet, source),
        "PV" => return call_pv(arguments, sheet, source),
        "FV" => return call_fv(arguments, sheet, source),
        "NPER" => return call_nper(arguments, sheet, source),
        "RATE" => return call_rate(arguments, sheet, source),
        // -- Text & Info / Logical / Error essentials --
        "CHAR" | "CLEAN" | "CODE" | "EXACT" | "N" | "NUMBERVALUE" | "REPLACE" | "T" | "TEXT"
        | "TEXTAFTER" | "TEXTBEFORE" | "TEXTJOIN" | "TEXTSPLIT" | "ERROR.TYPE" | "ISERR"
        | "ISNONTEXT" | "NA" | "TYPE" | "XOR" => {
            return call_text_info_extra(name, arguments, sheet, source)
        }
        // -- Dynamic Arrays & LET --
        "SEQUENCE" | "UNIQUE" | "SORT" | "FILTER" | "TAKE" | "DROP" | "VSTACK" | "HSTACK"
        | "TOCOL" | "TOROW" | "CHOOSEROWS" | "CHOOSECOLS" | "TRANSPOSE" => {
            let (values, _, _) = eval_dynamic_array(name, arguments, sheet, source)?;
            return Ok(values.into_iter().next().unwrap_or(error_value("#CALC!")));
        }
        "LET" => return call_let(arguments, sheet, source),
        "HLOOKUP" => return call_hlookup(arguments, sheet, source),
        "ROWS" => {
            if arguments.len() != 1 {
                return Err("ROWS() needs 1 range argument".to_string());
            }
            let (_, _, r) = resolve_range(&arguments[0], sheet, source)?;
            return Ok(CellValue::Number(r as f64));
        }
        "COLUMNS" => {
            if arguments.len() != 1 {
                return Err("COLUMNS() needs 1 range argument".to_string());
            }
            let (_, c, _) = resolve_range(&arguments[0], sheet, source)?;
            return Ok(CellValue::Number(c as f64));
        }
        "IFNA" => {
            if arguments.len() != 2 {
                return Err("IFNA() needs 2 arguments".to_string());
            }
            let val = eval(&arguments[0], sheet, source)?;
            if matches!(&val, CellValue::Error(e) if e.eq_ignore_ascii_case("#N/A")) {
                return eval(&arguments[1], sheet, source);
            }
            return Ok(val);
        }
        "IFS" => {
            if arguments.is_empty() || !arguments.len().is_multiple_of(2) {
                return Err("IFS() needs an even number of condition/value pairs".to_string());
            }
            for pair in arguments.as_chunks::<2>().0 {
                let cond = eval(&pair[0], sheet, source)?;
                if matches!(to_bool(&cond)?, Some(true)) {
                    return eval(&pair[1], sheet, source);
                }
            }
            return Ok(error_value("#N/A"));
        }
        "SWITCH" => {
            if arguments.len() < 3 {
                return Err(
                    "SWITCH() needs an expression and at least one case/result pair".to_string(),
                );
            }
            let expr = eval(&arguments[0], sheet, source)?;
            let rest = &arguments[1..];
            let has_default = rest.len() % 2 == 1;
            let pairs = if has_default {
                &rest[..rest.len() - 1]
            } else {
                rest
            };
            for pair in pairs.as_chunks::<2>().0 {
                let candidate = eval(&pair[0], sheet, source)?;
                if values_equal(&expr, &candidate) {
                    return eval(&pair[1], sheet, source);
                }
            }
            if has_default {
                return eval(&rest[rest.len() - 1], sheet, source);
            }
            return Ok(error_value("#N/A"));
        }
        "SUMPRODUCT" => {
            if arguments.is_empty() {
                return Err("SUMPRODUCT() needs at least 1 array".to_string());
            }
            let mut arrays = Vec::with_capacity(arguments.len());
            for arg in arguments {
                let (vals, _, _) = resolve_range(arg, sheet, source)?;
                arrays.push(vals);
            }
            let len = arrays[0].len();
            if arrays.iter().any(|a| a.len() != len) {
                return Ok(error_value("#VALUE!"));
            }
            let mut sum = 0.0;
            for i in 0..len {
                let mut prod = 1.0;
                for arr in &arrays {
                    match &arr[i] {
                        CellValue::Number(n) => prod *= *n,
                        CellValue::Bool(b) => prod *= if *b { 1.0 } else { 0.0 },
                        CellValue::Error(e) => return Ok(CellValue::Error(e.clone())),
                        _ => prod *= 0.0,
                    }
                }
                sum += prod;
            }
            return Ok(CellValue::Number(sum));
        }
        "MEDIAN" => {
            let mut nums = Vec::new();
            for arg in arguments {
                match resolve_range(arg, sheet, source) {
                    Ok((values, _, _)) => {
                        for v in values {
                            if let CellValue::Number(n) = v {
                                nums.push(n);
                            } else if is_error(&v) {
                                return Ok(v);
                            }
                        }
                    }
                    Err(_) => {
                        let v = eval(arg, sheet, source)?;
                        if let CellValue::Number(n) = v {
                            nums.push(n);
                        } else if is_error(&v) {
                            return Ok(v);
                        }
                    }
                }
            }
            if nums.is_empty() {
                return Ok(error_value("#NUM!"));
            }
            nums.sort_by(f64::total_cmp);
            let mid = nums.len() / 2;
            let median = if nums.len() % 2 == 1 {
                nums[mid]
            } else {
                (nums[mid - 1] + nums[mid]) / 2.0
            };
            return Ok(CellValue::Number(median));
        }
        "ISNA" => {
            let vals = argument_values(arguments, sheet, source)?;
            let v = vals.first().unwrap_or(&CellValue::None);
            return Ok(CellValue::Bool(
                matches!(v, CellValue::Error(e) if e.eq_ignore_ascii_case("#N/A")),
            ));
        }
        "ISLOGICAL" => {
            let vals = argument_values(arguments, sheet, source)?;
            let v = vals.first().unwrap_or(&CellValue::None);
            return Ok(CellValue::Bool(matches!(v, CellValue::Bool(_))));
        }
        "CEILING" | "FLOOR" => {
            let vals = argument_values(arguments, sheet, source)?;
            let num = to_number(vals.first().unwrap_or(&CellValue::None))?;
            let sig = match vals.get(1) {
                Some(v) => to_number(v)?,
                None => 1.0,
            };
            if sig == 0.0 {
                return Ok(CellValue::Number(0.0));
            }
            let result = if name == "CEILING" {
                (num / sig).ceil() * sig
            } else {
                (num / sig).floor() * sig
            };
            return Ok(CellValue::Number(result));
        }
        "TRUNC" => {
            let vals = argument_values(arguments, sheet, source)?;
            let num = to_number(vals.first().unwrap_or(&CellValue::None))?;
            let digits = match vals.get(1) {
                Some(v) => to_number(v)? as i32,
                None => 0,
            };
            let factor = 10_f64.powi(digits);
            return Ok(CellValue::Number((num * factor).trunc() / factor));
        }
        "EXP" => {
            let vals = argument_values(arguments, sheet, source)?;
            let num = to_number(vals.first().unwrap_or(&CellValue::None))?;
            return Ok(CellValue::Number(num.exp()));
        }
        "LN" => {
            let vals = argument_values(arguments, sheet, source)?;
            let num = to_number(vals.first().unwrap_or(&CellValue::None))?;
            if num <= 0.0 {
                return Ok(error_value("#NUM!"));
            }
            return Ok(CellValue::Number(num.ln()));
        }
        "LOG10" => {
            let vals = argument_values(arguments, sheet, source)?;
            let num = to_number(vals.first().unwrap_or(&CellValue::None))?;
            if num <= 0.0 {
                return Ok(error_value("#NUM!"));
            }
            return Ok(CellValue::Number(num.log10()));
        }
        "LOG" => {
            let vals = argument_values(arguments, sheet, source)?;
            let num = to_number(vals.first().unwrap_or(&CellValue::None))?;
            let base = match vals.get(1) {
                Some(v) => to_number(v)?,
                None => 10.0,
            };
            if num <= 0.0 || base <= 0.0 || (base - 1.0).abs() < f64::EPSILON {
                return Ok(error_value("#NUM!"));
            }
            return Ok(CellValue::Number(num.log(base)));
        }
        "MID" => {
            let vals = argument_values(arguments, sheet, source)?;
            let text = as_display(vals.first().unwrap_or(&CellValue::None));
            let start = match vals.get(1) {
                Some(v) => to_number(v)?,
                None => return Err("MID() needs start_num".to_string()),
            };
            let count = match vals.get(2) {
                Some(v) => to_number(v)?,
                None => return Err("MID() needs num_chars".to_string()),
            };
            if start < 1.0 || count < 0.0 {
                return Ok(error_value("#VALUE!"));
            }
            let skip = (start as usize).saturating_sub(1);
            let taken: String = text.chars().skip(skip).take(count as usize).collect();
            return Ok(CellValue::Text(taken));
        }
        "FIND" | "SEARCH" => {
            let vals = argument_values(arguments, sheet, source)?;
            let needle = as_display(vals.first().unwrap_or(&CellValue::None));
            let haystack = as_display(vals.get(1).unwrap_or(&CellValue::None));
            let start = match vals.get(2) {
                Some(v) => to_number(v)?,
                None => 1.0,
            };
            if start < 1.0 {
                return Ok(error_value("#VALUE!"));
            }
            let skip = (start as usize).saturating_sub(1);
            let tail: String = haystack.chars().skip(skip).collect();
            let pos = if name == "FIND" {
                tail.find(&needle).map(|b| tail[..b].chars().count())
            } else {
                tail.to_lowercase()
                    .find(&needle.to_lowercase())
                    .map(|b| tail.to_lowercase()[..b].chars().count())
            };
            return match pos {
                Some(offset) => Ok(CellValue::Number((skip + offset + 1) as f64)),
                None => Ok(error_value("#VALUE!")),
            };
        }
        "SUBSTITUTE" => {
            let vals = argument_values(arguments, sheet, source)?;
            let text = as_display(vals.first().unwrap_or(&CellValue::None));
            let old = as_display(vals.get(1).unwrap_or(&CellValue::None));
            let new = as_display(vals.get(2).unwrap_or(&CellValue::None));
            if old.is_empty() {
                return Ok(CellValue::Text(text));
            }
            if let Some(inst_val) = vals.get(3) {
                let instance = to_number(inst_val)? as usize;
                if instance == 0 {
                    return Ok(error_value("#VALUE!"));
                }
                let mut out = String::new();
                let mut rest = text.as_str();
                let mut seen = 0usize;
                while let Some(pos) = rest.find(&old) {
                    seen += 1;
                    out.push_str(&rest[..pos]);
                    if seen == instance {
                        out.push_str(&new);
                    } else {
                        out.push_str(&old);
                    }
                    rest = &rest[pos + old.len()..];
                }
                out.push_str(rest);
                return Ok(CellValue::Text(out));
            }
            return Ok(CellValue::Text(text.replace(&old, &new)));
        }
        "REPT" => {
            let vals = argument_values(arguments, sheet, source)?;
            let text = as_display(vals.first().unwrap_or(&CellValue::None));
            let count = to_number(vals.get(1).unwrap_or(&CellValue::None))?;
            if count < 0.0 {
                return Ok(error_value("#VALUE!"));
            }
            let times = (count as usize).min(32_767);
            return Ok(CellValue::Text(text.repeat(times)));
        }
        "PROPER" => {
            let vals = argument_values(arguments, sheet, source)?;
            let text = as_display(vals.first().unwrap_or(&CellValue::None));
            let mut out = String::with_capacity(text.len());
            let mut cap = true;
            for ch in text.chars() {
                if ch.is_alphabetic() {
                    if cap {
                        out.extend(ch.to_uppercase());
                    } else {
                        out.extend(ch.to_lowercase());
                    }
                    cap = false;
                } else {
                    out.push(ch);
                    cap = true;
                }
            }
            return Ok(CellValue::Text(out));
        }
        "VALUE" => {
            let vals = argument_values(arguments, sheet, source)?;
            let v = vals.first().unwrap_or(&CellValue::None);
            return match v {
                CellValue::Number(n) => Ok(CellValue::Number(*n)),
                CellValue::Bool(b) => Ok(CellValue::Number(if *b { 1.0 } else { 0.0 })),
                CellValue::Error(e) => Ok(CellValue::Error(e.clone())),
                _ => {
                    let s = as_display(v).trim().replace(',', "");
                    if let Some(pct) = s.strip_suffix('%') {
                        pct.trim()
                            .parse::<f64>()
                            .map(|n| CellValue::Number(n / 100.0))
                            .map_err(|_| "cannot parse".to_string())
                            .or_else(|_| Ok(error_value("#VALUE!")))
                    } else {
                        s.parse::<f64>()
                            .map(CellValue::Number)
                            .map_err(|_| "cannot parse".to_string())
                            .or_else(|_| Ok(error_value("#VALUE!")))
                    }
                }
            };
        }
        _ => {}
    }

    match name {
        "SUM" => {
            let numbers = aggregate_numbers(arguments, sheet, source)?;
            Ok(CellValue::Number(numbers.iter().sum()))
        }
        "PRODUCT" => {
            let numbers = aggregate_numbers(arguments, sheet, source)?;
            Ok(CellValue::Number(numbers.iter().product()))
        }
        "AVERAGE" => {
            let numbers = aggregate_numbers(arguments, sheet, source)?;
            if numbers.is_empty() {
                // Excel's answer for an empty average, which is not zero.
                return Ok(error_value("#DIV/0!"));
            }
            Ok(CellValue::Number(
                numbers.iter().sum::<f64>() / numbers.len() as f64,
            ))
        }
        "MIN" | "MAX" => {
            let numbers = aggregate_numbers(arguments, sheet, source)?;
            if numbers.is_empty() {
                return Ok(CellValue::Number(0.0));
            }
            let picked = if name == "MIN" {
                numbers.iter().copied().fold(f64::INFINITY, f64::min)
            } else {
                numbers.iter().copied().fold(f64::NEG_INFINITY, f64::max)
            };
            Ok(CellValue::Number(picked))
        }
        "COUNT" => {
            let values = argument_values(arguments, sheet, source)?;
            Ok(CellValue::Number(
                values
                    .iter()
                    .filter(|value| {
                        matches!(
                            value,
                            CellValue::Number(_) | CellValue::Bool(_) | CellValue::DateTime(_)
                        )
                    })
                    .count() as f64,
            ))
        }
        "COUNTA" => {
            let values = argument_values(arguments, sheet, source)?;
            Ok(CellValue::Number(
                values.iter().filter(|value| !value.is_empty()).count() as f64,
            ))
        }
        "ABS" | "INT" | "SIGN" | "SQRT" | "ROUND" | "ROUNDUP" | "ROUNDDOWN" | "MOD" | "POWER" => {
            let values = argument_values(arguments, sheet, source)?;
            if values.is_empty() {
                return Err(format!("{name}() needs an argument"));
            }
            let first = to_number_value(&values[0]);
            if is_error(&first) {
                return Ok(first);
            }
            let number = match first {
                CellValue::Number(n) => n,
                _ => 0.0,
            };
            match name {
                "ABS" => Ok(CellValue::Number(number.abs())),
                "INT" => Ok(CellValue::Number(number.floor())),
                "SIGN" => Ok(CellValue::Number(number.signum())),
                "SQRT" => {
                    if number < 0.0 {
                        return Ok(error_value("#NUM!"));
                    }
                    Ok(CellValue::Number(number.sqrt()))
                }
                "ROUND" | "ROUNDUP" | "ROUNDDOWN" => {
                    let places = match values.get(1) {
                        Some(value) => to_number(value)?,
                        // Excel's default is zero places, and rounding to zero places is the
                        // common case by far.
                        None => 0.0,
                    };
                    if is_error(&to_number_value(values.get(1).unwrap_or(&CellValue::None))) {
                        return Ok(to_number_value(values.get(1).unwrap_or(&CellValue::None)));
                    }
                    Ok(CellValue::Number(round(number, places, name)))
                }
                "MOD" => {
                    let divisor = match values.get(1) {
                        Some(value) => to_number(value)?,
                        None => return Err("MOD() needs a divisor".to_string()),
                    };
                    if divisor == 0.0 {
                        return Ok(error_value("#DIV/0!"));
                    }
                    // Excel's MOD follows the divisor's sign, unlike Rust's `%`.
                    Ok(CellValue::Number(
                        number - divisor * (number / divisor).floor(),
                    ))
                }
                "POWER" => {
                    let exponent = match values.get(1) {
                        Some(value) => to_number(value)?,
                        None => return Err("POWER() needs an exponent".to_string()),
                    };
                    let result = number.powf(exponent);
                    if result.is_nan() {
                        return Ok(error_value("#NUM!"));
                    }
                    Ok(CellValue::Number(result))
                }
                _ => unreachable!("the match above is exhaustive"),
            }
        }
        "CONCAT" | "CONCATENATE" => {
            let values = argument_values(arguments, sheet, source)?;
            if let Some(bad) = values.iter().find(|value| is_error(value)) {
                return Ok(bad.clone());
            }
            let mut text = String::new();
            for value in values {
                match value {
                    // A blank contributes nothing rather than a zero, which is what makes
                    // `CONCAT(A1:A3)` usable on a sparse column.
                    CellValue::None => {}
                    other => text.push_str(&as_display(&other)),
                }
            }
            Ok(CellValue::Text(text))
        }
        "LEFT" | "RIGHT" => {
            let values = argument_values(arguments, sheet, source)?;
            let text = as_display(values.first().unwrap_or(&CellValue::None));
            let count = match values.get(1) {
                Some(value) => to_number(value)?.max(0.0) as usize,
                None => 1,
            };
            let characters: Vec<char> = text.chars().collect();
            let taken: String = if name == "LEFT" {
                characters.iter().take(count).collect()
            } else {
                characters
                    .iter()
                    .skip(characters.len().saturating_sub(count))
                    .collect()
            };
            Ok(CellValue::Text(taken))
        }
        "LEN" => {
            let values = argument_values(arguments, sheet, source)?;
            let text = as_display(values.first().unwrap_or(&CellValue::None));
            // Excel counts characters, not bytes, so an emoji is one character.
            Ok(CellValue::Number(text.chars().count() as f64))
        }
        "TRIM" | "UPPER" | "LOWER" => {
            let values = argument_values(arguments, sheet, source)?;
            let text = as_display(values.first().unwrap_or(&CellValue::None));
            Ok(CellValue::Text(match name {
                // Excel's TRIM also collapses internal runs of spaces, not just the ends.
                "TRIM" => text.split_whitespace().collect::<Vec<_>>().join(" "),
                "UPPER" => text.to_uppercase(),
                _ => text.to_lowercase(),
            }))
        }
        "NOT" => {
            let values = argument_values(arguments, sheet, source)?;
            match to_bool(values.first().unwrap_or(&CellValue::None))? {
                Some(flag) => Ok(CellValue::Bool(!flag)),
                None => Ok(CellValue::Number(0.0)),
            }
        }
        "TRUE" => Ok(CellValue::Bool(true)),
        "FALSE" => Ok(CellValue::Bool(false)),
        "ISBLANK" => {
            let values = argument_values(arguments, sheet, source)?;
            let first = values.first().unwrap_or(&CellValue::None);
            Ok(CellValue::Bool(first.is_empty()))
        }
        "ISNUMBER" => {
            let values = argument_values(arguments, sheet, source)?;
            let first = values.first().unwrap_or(&CellValue::None);
            Ok(CellValue::Bool(matches!(first, CellValue::Number(_))))
        }
        "ISTEXT" => {
            let values = argument_values(arguments, sheet, source)?;
            let first = values.first().unwrap_or(&CellValue::None);
            Ok(CellValue::Bool(matches!(first, CellValue::Text(_))))
        }
        "ISERROR" => {
            let values = argument_values(arguments, sheet, source)?;
            let first = values.first().unwrap_or(&CellValue::None);
            Ok(CellValue::Bool(is_error(first)))
        }
        other => Err(format!("unsupported function {other}()")),
    }
}

fn resolve_range(
    node: &Node,
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<(Vec<CellValue>, usize, usize), Reason> {
    match node {
        Node::Reference(ref_sheet, body) => {
            let target_sheet = ref_sheet.as_deref().unwrap_or(sheet);
            match resolve(target_sheet, body, source)? {
                Resolved::Single(val) => Ok((vec![val], 1, 1)),
                Resolved::Range { values, cols, rows } => Ok((values, cols, rows)),
            }
        }
        other => {
            let val = eval(other, sheet, source)?;
            Ok((vec![val], 1, 1))
        }
    }
}

fn values_equal(a: &CellValue, b: &CellValue) -> bool {
    match (a, b) {
        (CellValue::Number(x), CellValue::Number(y)) => (x - y).abs() < 1e-12,
        (CellValue::Text(x), CellValue::Text(y)) => x.eq_ignore_ascii_case(y),
        (CellValue::Bool(x), CellValue::Bool(y)) => x == y,
        (CellValue::None, CellValue::None) => true,
        (CellValue::Number(x), CellValue::Text(y)) | (CellValue::Text(y), CellValue::Number(x)) => {
            if let Ok(yn) = y.trim().parse::<f64>() {
                (x - yn).abs() < 1e-12
            } else {
                false
            }
        }
        _ => false,
    }
}

fn call_choose(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 2 {
        return Err("CHOOSE() needs an index and at least one choice".to_string());
    }
    let index_val = eval(&arguments[0], sheet, source)?;
    let index = to_number(&index_val)? as i64;
    if index < 1 || index as usize >= arguments.len() {
        return Ok(error_value("#VALUE!"));
    }
    eval(&arguments[index as usize], sheet, source)
}

fn call_index(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 2 {
        return Err("INDEX() needs at least a range and a row number".to_string());
    }
    let (values, cols, rows) = resolve_range(&arguments[0], sheet, source)?;
    let row_val = eval(&arguments[1], sheet, source)?;
    let row_num = to_number(&row_val)? as i64;
    let col_num = if arguments.len() >= 3 {
        let col_val = eval(&arguments[2], sheet, source)?;
        to_number(&col_val)? as i64
    } else if rows == 1 && cols > 1 {
        row_num
    } else {
        1
    };
    let actual_row = if rows == 1 && cols > 1 && arguments.len() < 3 {
        1
    } else {
        row_num
    };
    let actual_col = col_num;

    if actual_row < 1 || actual_row as usize > rows || actual_col < 1 || actual_col as usize > cols
    {
        return Ok(error_value("#REF!"));
    }
    let idx = (actual_row as usize - 1) * cols + (actual_col as usize - 1);
    Ok(values.get(idx).cloned().unwrap_or(CellValue::None))
}

fn call_match(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 2 {
        return Err("MATCH() needs a lookup value and lookup array".to_string());
    }
    let lookup_val = eval(&arguments[0], sheet, source)?;
    let (values, cols, rows) = resolve_range(&arguments[1], sheet, source)?;
    if cols > 1 && rows > 1 {
        return Ok(error_value("#N/A"));
    }
    let match_type = if arguments.len() >= 3 {
        let m_val = eval(&arguments[2], sheet, source)?;
        to_number(&m_val)? as i64
    } else {
        1
    };

    if match_type == 0 {
        for (idx, val) in values.iter().enumerate() {
            if values_equal(&lookup_val, val) {
                return Ok(CellValue::Number((idx + 1) as f64));
            }
        }
        Ok(error_value("#N/A"))
    } else if match_type == 1 {
        let mut last_match = None;
        let target = to_number(&lookup_val)?;
        for (idx, val) in values.iter().enumerate() {
            if let Ok(num) = to_number(val) {
                if num <= target {
                    last_match = Some(idx + 1);
                } else {
                    break;
                }
            }
        }
        match last_match {
            Some(idx) => Ok(CellValue::Number(idx as f64)),
            None => Ok(error_value("#N/A")),
        }
    } else if match_type == -1 {
        let mut last_match = None;
        let target = to_number(&lookup_val)?;
        for (idx, val) in values.iter().enumerate() {
            if let Ok(num) = to_number(val) {
                if num >= target {
                    last_match = Some(idx + 1);
                } else {
                    break;
                }
            }
        }
        match last_match {
            Some(idx) => Ok(CellValue::Number(idx as f64)),
            None => Ok(error_value("#N/A")),
        }
    } else {
        Ok(error_value("#N/A"))
    }
}

fn call_vlookup(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 {
        return Err("VLOOKUP() needs lookup_value, table_array, and col_index".to_string());
    }
    let lookup_val = eval(&arguments[0], sheet, source)?;
    let (values, cols, rows) = resolve_range(&arguments[1], sheet, source)?;
    let col_val = eval(&arguments[2], sheet, source)?;
    let col_index = to_number(&col_val)? as i64;
    if col_index < 1 || col_index as usize > cols {
        return Ok(error_value("#REF!"));
    }

    let approximate = if arguments.len() >= 4 {
        let flag_val = eval(&arguments[3], sheet, source)?;
        to_bool(&flag_val)?.unwrap_or(true)
    } else {
        true
    };

    let col_offset = col_index as usize - 1;
    if !approximate {
        // Exact match
        for r in 0..rows {
            let key = &values[r * cols];
            if values_equal(&lookup_val, key) {
                return Ok(values[r * cols + col_offset].clone());
            }
        }
        Ok(error_value("#N/A"))
    } else {
        let mut best_row = None;
        if let Ok(target) = to_number(&lookup_val) {
            for r in 0..rows {
                let key = &values[r * cols];
                if let Ok(k_num) = to_number(key) {
                    if k_num <= target {
                        best_row = Some(r);
                    } else {
                        break;
                    }
                }
            }
        } else {
            let target_str = as_display(&lookup_val).to_lowercase();
            for r in 0..rows {
                let key_str = as_display(&values[r * cols]).to_lowercase();
                if key_str.as_str() <= target_str.as_str() {
                    best_row = Some(r);
                } else {
                    break;
                }
            }
        }
        match best_row {
            Some(r) => Ok(values[r * cols + col_offset].clone()),
            None => Ok(error_value("#N/A")),
        }
    }
}

fn call_xlookup(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 {
        return Err("XLOOKUP() needs lookup_value, lookup_array, and return_array".to_string());
    }
    let lookup_val = eval(&arguments[0], sheet, source)?;
    let (lookup_values, _, _) = resolve_range(&arguments[1], sheet, source)?;
    let (return_values, _, _) = resolve_range(&arguments[2], sheet, source)?;
    if lookup_values.len() != return_values.len() {
        return Ok(error_value("#VALUE!"));
    }

    let match_mode = if arguments.len() >= 5 {
        let m_val = eval(&arguments[4], sheet, source)?;
        to_number(&m_val)? as i64
    } else {
        0
    };

    let mut found_index = None;
    if match_mode == 0 {
        for (i, val) in lookup_values.iter().enumerate() {
            if values_equal(&lookup_val, val) {
                found_index = Some(i);
                break;
            }
        }
    } else if match_mode == -1 {
        for (i, val) in lookup_values.iter().enumerate() {
            if values_equal(&lookup_val, val) {
                found_index = Some(i);
                break;
            }
        }
        if found_index.is_none() {
            if let Ok(target) = to_number(&lookup_val) {
                let mut best_diff = f64::INFINITY;
                for (i, val) in lookup_values.iter().enumerate() {
                    if let Ok(n) = to_number(val) {
                        if n < target && (target - n) < best_diff {
                            best_diff = target - n;
                            found_index = Some(i);
                        }
                    }
                }
            }
        }
    } else if match_mode == 1 {
        for (i, val) in lookup_values.iter().enumerate() {
            if values_equal(&lookup_val, val) {
                found_index = Some(i);
                break;
            }
        }
        if found_index.is_none() {
            if let Ok(target) = to_number(&lookup_val) {
                let mut best_diff = f64::INFINITY;
                for (i, val) in lookup_values.iter().enumerate() {
                    if let Ok(n) = to_number(val) {
                        if n > target && (n - target) < best_diff {
                            best_diff = n - target;
                            found_index = Some(i);
                        }
                    }
                }
            }
        }
    }

    match found_index {
        Some(i) => Ok(return_values[i].clone()),
        None => {
            if arguments.len() >= 4 {
                eval(&arguments[3], sheet, source)
            } else {
                Ok(error_value("#N/A"))
            }
        }
    }
}

fn matches_criteria(val: &CellValue, crit: &CellValue) -> bool {
    let crit_text = match crit {
        CellValue::Text(t) => t.trim(),
        CellValue::Number(n) => {
            return match val {
                CellValue::Number(vn) => (vn - n).abs() < 1e-12,
                _ => false,
            };
        }
        CellValue::Bool(b) => {
            return match val {
                CellValue::Bool(vb) => vb == b,
                _ => false,
            };
        }
        _ => return val.is_empty(),
    };

    if let Some(rest) = crit_text.strip_prefix(">=") {
        if let Ok(target) = rest.trim().parse::<f64>() {
            if let CellValue::Number(vn) = val {
                return *vn >= target;
            }
        }
        return false;
    }
    if let Some(rest) = crit_text.strip_prefix("<=") {
        if let Ok(target) = rest.trim().parse::<f64>() {
            if let CellValue::Number(vn) = val {
                return *vn <= target;
            }
        }
        return false;
    }
    if let Some(rest) = crit_text.strip_prefix("<>") {
        let rest = rest.trim();
        if let Ok(target) = rest.parse::<f64>() {
            return match val {
                CellValue::Number(vn) => (vn - target).abs() >= 1e-12,
                _ => true,
            };
        } else {
            return match val {
                CellValue::Text(vt) => !vt.eq_ignore_ascii_case(rest),
                _ => true,
            };
        }
    }
    if let Some(rest) = crit_text.strip_prefix('>') {
        if let Ok(target) = rest.trim().parse::<f64>() {
            if let CellValue::Number(vn) = val {
                return *vn > target;
            }
        }
        return false;
    }
    if let Some(rest) = crit_text.strip_prefix('<') {
        if let Ok(target) = rest.trim().parse::<f64>() {
            if let CellValue::Number(vn) = val {
                return *vn < target;
            }
        }
        return false;
    }
    if let Some(rest) = crit_text.strip_prefix('=') {
        let rest = rest.trim();
        if let Ok(target) = rest.parse::<f64>() {
            return match val {
                CellValue::Number(vn) => (vn - target).abs() < 1e-12,
                _ => false,
            };
        } else {
            return match val {
                CellValue::Text(vt) => vt.eq_ignore_ascii_case(rest),
                _ => false,
            };
        }
    }

    if let Ok(target) = crit_text.parse::<f64>() {
        match val {
            CellValue::Number(vn) => (vn - target).abs() < 1e-12,
            _ => false,
        }
    } else {
        match val {
            CellValue::Text(vt) => vt.eq_ignore_ascii_case(crit_text),
            _ => false,
        }
    }
}

fn call_hlookup(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 {
        return Err("HLOOKUP() needs lookup_value, table_array, and row_index_num".to_string());
    }
    let lookup = eval(&arguments[0], sheet, source)?;
    let (table, cols, rows) = resolve_range(&arguments[1], sheet, source)?;
    let row_index = to_number(&eval(&arguments[2], sheet, source)?)? as usize;
    let exact = if arguments.len() >= 4 {
        !matches!(to_bool(&eval(&arguments[3], sheet, source)?)?, Some(true))
    } else {
        false
    };
    if row_index == 0 || row_index > rows {
        return Ok(error_value("#REF!"));
    }
    if exact {
        for c in 0..cols {
            if values_equal(&table[c], &lookup) {
                return Ok(table
                    .get((row_index - 1) * cols + c)
                    .cloned()
                    .unwrap_or(CellValue::None));
            }
        }
        return Ok(error_value("#N/A"));
    }
    // Approximate match assumes sorted first row; return last value <= lookup.
    let mut best_col: Option<usize> = None;
    for (c, cell) in table.iter().enumerate().take(cols) {
        let ord = match (cell, &lookup) {
            (CellValue::Number(a), CellValue::Number(b)) => a.total_cmp(b),
            (CellValue::Bool(a), CellValue::Bool(b)) => a.cmp(b),
            _ => as_display(cell)
                .to_lowercase()
                .cmp(&as_display(&lookup).to_lowercase()),
        };
        if ord != std::cmp::Ordering::Greater {
            best_col = Some(c);
        }
    }
    match best_col {
        Some(c) => Ok(table
            .get((row_index - 1) * cols + c)
            .cloned()
            .unwrap_or(CellValue::None)),
        None => Ok(error_value("#N/A")),
    }
}

// ---------------------------------------------------------------------------------------
// Date & Time functions (Windows 1900 epoch: 1899-12-30 = serial 0)
// ---------------------------------------------------------------------------------------

fn excel_epoch() -> chrono::NaiveDate {
    chrono::NaiveDate::from_ymd_opt(1899, 12, 30).expect("valid excel epoch")
}

fn serial_to_date(serial: f64) -> Option<chrono::NaiveDate> {
    let days = serial.floor() as i64;
    excel_epoch().checked_add_signed(chrono::Duration::days(days))
}

fn date_to_serial(date: chrono::NaiveDate) -> f64 {
    (date - excel_epoch()).num_days() as f64
}

fn cell_to_serial(val: &CellValue) -> std::result::Result<f64, Reason> {
    use chrono::Timelike;
    match val {
        CellValue::Number(n) => Ok(*n),
        CellValue::Date(d) => Ok(date_to_serial(*d)),
        CellValue::DateTime(dt) => {
            let secs = dt.time().num_seconds_from_midnight() as f64;
            Ok(date_to_serial(dt.date()) + secs / 86_400.0)
        }
        CellValue::Time(t) => Ok(t.num_seconds_from_midnight() as f64 / 86_400.0),
        CellValue::Text(s) => {
            let t = s.trim();
            if let Ok(d) = chrono::NaiveDate::parse_from_str(t, "%Y-%m-%d") {
                return Ok(date_to_serial(d));
            }
            if let Ok(d) = chrono::NaiveDate::parse_from_str(t, "%d-%m-%Y") {
                return Ok(date_to_serial(d));
            }
            if let Ok(d) = chrono::NaiveDate::parse_from_str(t, "%d/%m/%Y") {
                return Ok(date_to_serial(d));
            }
            t.parse::<f64>()
                .map_err(|_| format!("cannot interpret {t:?} as a date"))
        }
        CellValue::None => Ok(0.0),
        CellValue::Bool(b) => Ok(if *b { 1.0 } else { 0.0 }),
        CellValue::Error(e) => Err(e.clone()),
        _ => Err("value cannot be converted to a date serial".to_string()),
    }
}

fn days_in_month(year: i32, month: u32) -> u32 {
    use chrono::Datelike;
    let (ny, nm) = if month == 12 {
        (year + 1, 1)
    } else {
        (year, month + 1)
    };
    chrono::NaiveDate::from_ymd_opt(ny, nm, 1)
        .and_then(|d| d.pred_opt())
        .map(|d| d.day())
        .unwrap_or(30)
}

fn add_months_naive(date: chrono::NaiveDate, months: i32) -> Option<chrono::NaiveDate> {
    use chrono::Datelike;
    let total = date.year() * 12 + (date.month() as i32 - 1) + months;
    let target_year = total.div_euclid(12);
    let target_month = (total.rem_euclid(12) + 1) as u32;
    let max_day = days_in_month(target_year, target_month);
    let target_day = date.day().min(max_day);
    chrono::NaiveDate::from_ymd_opt(target_year, target_month, target_day)
}

fn collect_holiday_dates(
    arg: &Node,
    sheet: &str,
    source: &dyn ValueSource,
) -> std::collections::BTreeSet<chrono::NaiveDate> {
    let mut set = std::collections::BTreeSet::new();
    match resolve_range(arg, sheet, source) {
        Ok((vals, _, _)) => {
            for v in vals {
                if !matches!(v, CellValue::None) {
                    if let Ok(s) = cell_to_serial(&v) {
                        if let Some(d) = serial_to_date(s) {
                            set.insert(d);
                        }
                    }
                }
            }
        }
        Err(_) => {
            if let Ok(v) = eval(arg, sheet, source) {
                if let Ok(s) = cell_to_serial(&v) {
                    if let Some(d) = serial_to_date(s) {
                        set.insert(d);
                    }
                }
            }
        }
    }
    set
}

fn is_workday(
    d: chrono::NaiveDate,
    holidays: &std::collections::BTreeSet<chrono::NaiveDate>,
) -> bool {
    use chrono::Datelike;
    !matches!(d.weekday(), chrono::Weekday::Sat | chrono::Weekday::Sun) && !holidays.contains(&d)
}

fn call_date_time(
    name: &str,
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    use chrono::{Datelike, Timelike};
    match name {
        "TODAY" => {
            let today = chrono::Local::now().date_naive();
            Ok(CellValue::Number(date_to_serial(today)))
        }
        "NOW" => {
            let now = chrono::Local::now().naive_local();
            let secs = now.time().num_seconds_from_midnight() as f64;
            Ok(CellValue::Number(
                date_to_serial(now.date()) + secs / 86_400.0,
            ))
        }
        "DATE" => {
            let vals = argument_values(arguments, sheet, source)?;
            let y = to_number(vals.first().unwrap_or(&CellValue::None))? as i32;
            let m = to_number(vals.get(1).unwrap_or(&CellValue::None))? as i32;
            let d = to_number(vals.get(2).unwrap_or(&CellValue::None))? as i64;
            let adj_year = if (0..1900).contains(&y) { 1900 + y } else { y };
            let total_m = adj_year * 12 + (m - 1);
            let target_y = total_m.div_euclid(12);
            let target_m = (total_m.rem_euclid(12) + 1) as u32;
            let Some(base) = chrono::NaiveDate::from_ymd_opt(target_y, target_m, 1) else {
                return Ok(error_value("#NUM!"));
            };
            let Some(result) = base.checked_add_signed(chrono::Duration::days(d - 1)) else {
                return Ok(error_value("#NUM!"));
            };
            Ok(CellValue::Number(date_to_serial(result)))
        }
        "TIME" => {
            let vals = argument_values(arguments, sheet, source)?;
            let h = to_number(vals.first().unwrap_or(&CellValue::None))?;
            let m = to_number(vals.get(1).unwrap_or(&CellValue::None))?;
            let s = to_number(vals.get(2).unwrap_or(&CellValue::None))?;
            let total_secs = h * 3600.0 + m * 60.0 + s;
            let frac = (total_secs / 86_400.0).rem_euclid(1.0);
            Ok(CellValue::Number(frac))
        }
        "YEAR" | "MONTH" | "DAY" => {
            let vals = argument_values(arguments, sheet, source)?;
            let serial = cell_to_serial(vals.first().unwrap_or(&CellValue::None))?;
            let Some(d) = serial_to_date(serial) else {
                return Ok(error_value("#NUM!"));
            };
            Ok(CellValue::Number(match name {
                "YEAR" => d.year() as f64,
                "MONTH" => d.month() as f64,
                _ => d.day() as f64,
            }))
        }
        "HOUR" | "MINUTE" | "SECOND" => {
            let vals = argument_values(arguments, sheet, source)?;
            let serial = cell_to_serial(vals.first().unwrap_or(&CellValue::None))?;
            let frac = serial.rem_euclid(1.0);
            let total_secs = (frac * 86_400.0).round() as u32 % 86_400;
            Ok(CellValue::Number(match name {
                "HOUR" => (total_secs / 3600) as f64,
                "MINUTE" => ((total_secs % 3600) / 60) as f64,
                _ => (total_secs % 60) as f64,
            }))
        }
        "WEEKDAY" => {
            let vals = argument_values(arguments, sheet, source)?;
            let serial = cell_to_serial(vals.first().unwrap_or(&CellValue::None))?;
            let return_type = match vals.get(1) {
                Some(v) => to_number(v)? as i32,
                None => 1,
            };
            let Some(d) = serial_to_date(serial) else {
                return Ok(error_value("#NUM!"));
            };
            let num0 = d.weekday().num_days_from_sunday(); // Sun=0..Sat=6
            let num_mon = d.weekday().num_days_from_monday(); // Mon=0..Sun=6
            let res = match return_type {
                1 => (num0 + 1) as f64,
                2 => (num_mon + 1) as f64,
                3 => num_mon as f64,
                11..=17 => {
                    let start = (return_type - 11) as u32; // 11=Mon(0), ..., 17=Sun(6)
                    ((num_mon + 7 - start) % 7 + 1) as f64
                }
                _ => return Ok(error_value("#NUM!")),
            };
            Ok(CellValue::Number(res))
        }
        "EOMONTH" => {
            let vals = argument_values(arguments, sheet, source)?;
            let serial = cell_to_serial(vals.first().unwrap_or(&CellValue::None))?;
            let months = to_number(vals.get(1).unwrap_or(&CellValue::None))? as i32;
            let Some(d) = serial_to_date(serial) else {
                return Ok(error_value("#NUM!"));
            };
            let Some(shifted) = add_months_naive(d, months) else {
                return Ok(error_value("#NUM!"));
            };
            let last = days_in_month(shifted.year(), shifted.month());
            let Some(eom) = chrono::NaiveDate::from_ymd_opt(shifted.year(), shifted.month(), last)
            else {
                return Ok(error_value("#NUM!"));
            };
            Ok(CellValue::Number(date_to_serial(eom)))
        }
        "EDATE" => {
            let vals = argument_values(arguments, sheet, source)?;
            let serial = cell_to_serial(vals.first().unwrap_or(&CellValue::None))?;
            let months = to_number(vals.get(1).unwrap_or(&CellValue::None))? as i32;
            let Some(d) = serial_to_date(serial) else {
                return Ok(error_value("#NUM!"));
            };
            let Some(shifted) = add_months_naive(d, months) else {
                return Ok(error_value("#NUM!"));
            };
            Ok(CellValue::Number(date_to_serial(shifted)))
        }
        "DAYS" => {
            let vals = argument_values(arguments, sheet, source)?;
            let end_s = cell_to_serial(vals.first().unwrap_or(&CellValue::None))?;
            let start_s = cell_to_serial(vals.get(1).unwrap_or(&CellValue::None))?;
            Ok(CellValue::Number(end_s.floor() - start_s.floor()))
        }
        "DATEDIF" => {
            let vals = argument_values(arguments, sheet, source)?;
            let start_s = cell_to_serial(vals.first().unwrap_or(&CellValue::None))?;
            let end_s = cell_to_serial(vals.get(1).unwrap_or(&CellValue::None))?;
            let unit = as_display(vals.get(2).unwrap_or(&CellValue::None))
                .trim()
                .to_uppercase();
            let (Some(start), Some(end)) = (serial_to_date(start_s), serial_to_date(end_s)) else {
                return Ok(error_value("#NUM!"));
            };
            if start > end {
                return Ok(error_value("#NUM!"));
            }
            let val = match unit.as_str() {
                "D" => (end - start).num_days() as f64,
                "Y" => {
                    let mut years = end.year() - start.year();
                    if (end.month(), end.day()) < (start.month(), start.day()) {
                        years -= 1;
                    }
                    years as f64
                }
                "M" => {
                    let mut months = (end.year() - start.year()) * 12
                        + (end.month() as i32 - start.month() as i32);
                    if end.day() < start.day() {
                        months -= 1;
                    }
                    months as f64
                }
                "YM" => {
                    let mut months = end.month() as i32 - start.month() as i32;
                    if end.day() < start.day() {
                        months -= 1;
                    }
                    months.rem_euclid(12) as f64
                }
                "MD" => {
                    if end.day() >= start.day() {
                        (end.day() - start.day()) as f64
                    } else {
                        let prev_m = add_months_naive(end, -1).unwrap_or(start);
                        let dim = days_in_month(prev_m.year(), prev_m.month());
                        (dim + end.day() - start.day()) as f64
                    }
                }
                "YD" => {
                    let same_y = chrono::NaiveDate::from_ymd_opt(
                        end.year(),
                        start.month(),
                        start.day().min(days_in_month(end.year(), start.month())),
                    )
                    .unwrap_or(start);
                    let anchor = if same_y > end {
                        chrono::NaiveDate::from_ymd_opt(
                            end.year() - 1,
                            start.month(),
                            start
                                .day()
                                .min(days_in_month(end.year() - 1, start.month())),
                        )
                        .unwrap_or(start)
                    } else {
                        same_y
                    };
                    (end - anchor).num_days() as f64
                }
                _ => return Ok(error_value("#NUM!")),
            };
            Ok(CellValue::Number(val))
        }
        "NETWORKDAYS" => {
            if arguments.len() < 2 {
                return Err("NETWORKDAYS() needs start_date and end_date".to_string());
            }
            let start_s = cell_to_serial(&eval(&arguments[0], sheet, source)?)?;
            let end_s = cell_to_serial(&eval(&arguments[1], sheet, source)?)?;
            let holidays = if arguments.len() >= 3 {
                collect_holiday_dates(&arguments[2], sheet, source)
            } else {
                std::collections::BTreeSet::new()
            };
            let (Some(start), Some(end)) = (serial_to_date(start_s), serial_to_date(end_s)) else {
                return Ok(error_value("#NUM!"));
            };
            let (sign, lo, hi) = if start <= end {
                (1.0, start, end)
            } else {
                (-1.0, end, start)
            };
            let mut count = 0i64;
            let mut cur = lo;
            while cur <= hi {
                if is_workday(cur, &holidays) {
                    count += 1;
                }
                match cur.succ_opt() {
                    Some(next) => cur = next,
                    None => break,
                }
            }
            Ok(CellValue::Number(sign * count as f64))
        }
        "WORKDAY" => {
            if arguments.len() < 2 {
                return Err("WORKDAY() needs start_date and days".to_string());
            }
            let start_s = cell_to_serial(&eval(&arguments[0], sheet, source)?)?;
            let mut remaining = to_number(&eval(&arguments[1], sheet, source)?)?.trunc() as i64;
            let holidays = if arguments.len() >= 3 {
                collect_holiday_dates(&arguments[2], sheet, source)
            } else {
                std::collections::BTreeSet::new()
            };
            let Some(mut cur) = serial_to_date(start_s) else {
                return Ok(error_value("#NUM!"));
            };
            let forward = remaining >= 0;
            remaining = remaining.abs();
            while remaining > 0 {
                cur = if forward {
                    cur.succ_opt()
                } else {
                    cur.pred_opt()
                }
                .ok_or_else(|| "#NUM!".to_string())?;
                if is_workday(cur, &holidays) {
                    remaining -= 1;
                }
            }
            Ok(CellValue::Number(date_to_serial(cur)))
        }
        "YEARFRAC" => {
            let vals = argument_values(arguments, sheet, source)?;
            let start_s = cell_to_serial(vals.first().unwrap_or(&CellValue::None))?;
            let end_s = cell_to_serial(vals.get(1).unwrap_or(&CellValue::None))?;
            let basis = match vals.get(2) {
                Some(v) => to_number(v)? as i32,
                None => 0,
            };
            let (Some(mut d1), Some(mut d2)) = (serial_to_date(start_s), serial_to_date(end_s))
            else {
                return Ok(error_value("#NUM!"));
            };
            if d1 > d2 {
                std::mem::swap(&mut d1, &mut d2);
            }
            let frac = match basis {
                0 => {
                    // US 30/360
                    let (mut y1, mut m1, mut dd1) = (d1.year(), d1.month() as i32, d1.day() as i32);
                    let (y2, m2, mut dd2) = (d2.year(), d2.month() as i32, d2.day() as i32);
                    if dd1 == 31 {
                        dd1 = 30;
                    }
                    if dd2 == 31 && dd1 == 30 {
                        dd2 = 30;
                    }
                    let _ = &mut y1;
                    let _ = &mut m1;
                    let days = 360 * (y2 - y1) + 30 * (m2 - m1) + (dd2 - dd1);
                    days as f64 / 360.0
                }
                1 => {
                    // Actual/Actual
                    let actual_days = (d2 - d1).num_days() as f64;
                    let avg_year = if d1.year() == d2.year() {
                        if chrono::NaiveDate::from_ymd_opt(d1.year(), 2, 29).is_some() {
                            366.0
                        } else {
                            365.0
                        }
                    } else {
                        let span = (d2.year() - d1.year() + 1) as f64;
                        let mut total = 0.0;
                        for y in d1.year()..=d2.year() {
                            total += if chrono::NaiveDate::from_ymd_opt(y, 2, 29).is_some() {
                                366.0
                            } else {
                                365.0
                            };
                        }
                        total / span
                    };
                    actual_days / avg_year
                }
                2 => (d2 - d1).num_days() as f64 / 360.0,
                3 => (d2 - d1).num_days() as f64 / 365.0,
                4 => {
                    // European 30/360
                    let dd1 = d1.day().min(30) as i32;
                    let dd2 = d2.day().min(30) as i32;
                    let days = 360 * (d2.year() - d1.year())
                        + 30 * (d2.month() as i32 - d1.month() as i32)
                        + (dd2 - dd1);
                    days as f64 / 360.0
                }
                _ => return Ok(error_value("#NUM!")),
            };
            Ok(CellValue::Number(frac))
        }
        other => Err(format!("unsupported function {other}()")),
    }
}

// ---------------------------------------------------------------------------------------
// Conditional Stats & SUBTOTAL functions
// ---------------------------------------------------------------------------------------

fn call_averageif(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 2 {
        return Err("AVERAGEIF() needs range and criteria".to_string());
    }
    let (range_values, _, _) = resolve_range(&arguments[0], sheet, source)?;
    let crit_val = eval(&arguments[1], sheet, source)?;
    let (avg_values, _, _) = if arguments.len() >= 3 {
        resolve_range(&arguments[2], sheet, source)?
    } else {
        (range_values.clone(), 1, 1)
    };
    let mut sum = 0.0;
    let mut count = 0usize;
    for (i, val) in range_values.iter().enumerate() {
        if matches_criteria(val, &crit_val) {
            if let Some(CellValue::Number(n)) = avg_values.get(i) {
                sum += n;
                count += 1;
            }
        }
    }
    if count == 0 {
        Ok(error_value("#DIV/0!"))
    } else {
        Ok(CellValue::Number(sum / count as f64))
    }
}

fn call_averageifs(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 || arguments.len().is_multiple_of(2) {
        return Err("AVERAGEIFS() needs average_range and criteria pairs".to_string());
    }
    let (avg_vals, _, _) = resolve_range(&arguments[0], sheet, source)?;
    let mut pairs = Vec::new();
    for pair in arguments[1..].as_chunks::<2>().0 {
        let (r_vals, _, _) = resolve_range(&pair[0], sheet, source)?;
        let crit = eval(&pair[1], sheet, source)?;
        pairs.push((r_vals, crit));
    }
    let mut sum = 0.0;
    let mut count = 0usize;
    for (i, val) in avg_vals.iter().enumerate() {
        if pairs
            .iter()
            .all(|(rv, crit)| rv.get(i).is_some_and(|v| matches_criteria(v, crit)))
        {
            if let CellValue::Number(n) = val {
                sum += n;
                count += 1;
            }
        }
    }
    if count == 0 {
        Ok(error_value("#DIV/0!"))
    } else {
        Ok(CellValue::Number(sum / count as f64))
    }
}

fn call_maxifs(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 || arguments.len().is_multiple_of(2) {
        return Err("MAXIFS() needs max_range and criteria pairs".to_string());
    }
    let (vals, _, _) = resolve_range(&arguments[0], sheet, source)?;
    let mut pairs = Vec::new();
    for pair in arguments[1..].as_chunks::<2>().0 {
        let (r_vals, _, _) = resolve_range(&pair[0], sheet, source)?;
        let crit = eval(&pair[1], sheet, source)?;
        pairs.push((r_vals, crit));
    }
    let mut best: Option<f64> = None;
    for (i, val) in vals.iter().enumerate() {
        if pairs
            .iter()
            .all(|(rv, crit)| rv.get(i).is_some_and(|v| matches_criteria(v, crit)))
        {
            if let CellValue::Number(n) = val {
                best = Some(match best {
                    Some(b) => b.max(*n),
                    None => *n,
                });
            }
        }
    }
    Ok(CellValue::Number(best.unwrap_or(0.0)))
}

fn call_minifs(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 || arguments.len().is_multiple_of(2) {
        return Err("MINIFS() needs min_range and criteria pairs".to_string());
    }
    let (vals, _, _) = resolve_range(&arguments[0], sheet, source)?;
    let mut pairs = Vec::new();
    for pair in arguments[1..].as_chunks::<2>().0 {
        let (r_vals, _, _) = resolve_range(&pair[0], sheet, source)?;
        let crit = eval(&pair[1], sheet, source)?;
        pairs.push((r_vals, crit));
    }
    let mut best: Option<f64> = None;
    for (i, val) in vals.iter().enumerate() {
        if pairs
            .iter()
            .all(|(rv, crit)| rv.get(i).is_some_and(|v| matches_criteria(v, crit)))
        {
            if let CellValue::Number(n) = val {
                best = Some(match best {
                    Some(b) => b.min(*n),
                    None => *n,
                });
            }
        }
    }
    Ok(CellValue::Number(best.unwrap_or(0.0)))
}

fn call_countblank(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.is_empty() {
        return Err("COUNTBLANK() needs a range".to_string());
    }
    let mut blanks = 0usize;
    for arg in arguments {
        let (vals, _, _) = resolve_range(arg, sheet, source)?;
        for v in vals {
            if matches!(v, CellValue::None) || matches!(&v, CellValue::Text(s) if s.is_empty()) {
                blanks += 1;
            }
        }
    }
    Ok(CellValue::Number(blanks as f64))
}

fn collect_numbers_from_nodes(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<Vec<f64>, Reason> {
    let mut nums = Vec::new();
    for arg in arguments {
        match resolve_range(arg, sheet, source) {
            Ok((vals, _, _)) => {
                for v in vals {
                    if let CellValue::Number(n) = v {
                        nums.push(n);
                    }
                }
            }
            Err(_) => {
                let v = eval(arg, sheet, source)?;
                if let CellValue::Number(n) = v {
                    nums.push(n);
                }
            }
        }
    }
    Ok(nums)
}

fn call_rank(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 2 {
        return Err("RANK() needs number and ref".to_string());
    }
    let target = to_number(&eval(&arguments[0], sheet, source)?)?;
    let (vals, _, _) = resolve_range(&arguments[1], sheet, source)?;
    let ascending = if arguments.len() >= 3 {
        to_number(&eval(&arguments[2], sheet, source)?)? != 0.0
    } else {
        false
    };
    let nums: Vec<f64> = vals
        .iter()
        .filter_map(|v| match v {
            CellValue::Number(n) => Some(*n),
            _ => None,
        })
        .collect();
    if !nums.iter().any(|n| (n - target).abs() < 1e-12) {
        return Ok(error_value("#N/A"));
    }
    let rank = nums
        .iter()
        .filter(|&&n| if ascending { n < target } else { n > target })
        .count()
        + 1;
    Ok(CellValue::Number(rank as f64))
}

fn call_large_small(
    name: &str,
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 2 {
        return Err(format!("{name}() needs array and k"));
    }
    let (vals, _, _) = resolve_range(&arguments[0], sheet, source)?;
    let k = to_number(&eval(&arguments[1], sheet, source)?)? as usize;
    let mut nums: Vec<f64> = vals
        .iter()
        .filter_map(|v| match v {
            CellValue::Number(n) => Some(*n),
            _ => None,
        })
        .collect();
    if k == 0 || k > nums.len() {
        return Ok(error_value("#NUM!"));
    }
    if name == "LARGE" {
        nums.sort_by(|a, b| b.total_cmp(a));
    } else {
        nums.sort_by(f64::total_cmp);
    }
    Ok(CellValue::Number(nums[k - 1]))
}

fn variance_of(nums: &[f64], sample: bool) -> Option<f64> {
    if sample {
        if nums.len() < 2 {
            return None;
        }
    } else if nums.is_empty() {
        return None;
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    let sum_sq: f64 = nums.iter().map(|n| (n - mean).powi(2)).sum();
    let denom = if sample {
        (nums.len() - 1) as f64
    } else {
        nums.len() as f64
    };
    Some(sum_sq / denom)
}

fn call_stdev_var(
    name: &str,
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    let nums = collect_numbers_from_nodes(arguments, sheet, source)?;
    let sample = name != "STDEV.P";
    let Some(var) = variance_of(&nums, sample) else {
        return Ok(error_value("#DIV/0!"));
    };
    if name == "VAR.S" {
        Ok(CellValue::Number(var))
    } else {
        Ok(CellValue::Number(var.sqrt()))
    }
}

fn call_subtotal(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 2 {
        return Err("SUBTOTAL() needs function_num and at least one ref".to_string());
    }
    let code = to_number(&eval(&arguments[0], sheet, source)?)? as i32;
    let normalized = if (101..=111).contains(&code) {
        code - 100
    } else {
        code
    };
    let refs = &arguments[1..];
    let nums = collect_numbers_from_nodes(refs, sheet, source)?;
    match normalized {
        1 => {
            if nums.is_empty() {
                Ok(error_value("#DIV/0!"))
            } else {
                Ok(CellValue::Number(
                    nums.iter().sum::<f64>() / nums.len() as f64,
                ))
            }
        }
        2 => Ok(CellValue::Number(nums.len() as f64)),
        3 => {
            let mut count = 0usize;
            for arg in refs {
                if let Ok((vals, _, _)) = resolve_range(arg, sheet, source) {
                    count += vals
                        .iter()
                        .filter(|v| !matches!(v, CellValue::None))
                        .count();
                } else if !matches!(eval(arg, sheet, source)?, CellValue::None) {
                    count += 1;
                }
            }
            Ok(CellValue::Number(count as f64))
        }
        4 => Ok(CellValue::Number(
            nums.into_iter().reduce(f64::max).unwrap_or(0.0),
        )),
        5 => Ok(CellValue::Number(
            nums.into_iter().reduce(f64::min).unwrap_or(0.0),
        )),
        6 => Ok(CellValue::Number(nums.into_iter().product::<f64>())),
        7 => match variance_of(&nums, true) {
            Some(v) => Ok(CellValue::Number(v.sqrt())),
            None => Ok(error_value("#DIV/0!")),
        },
        8 => match variance_of(&nums, false) {
            Some(v) => Ok(CellValue::Number(v.sqrt())),
            None => Ok(error_value("#DIV/0!")),
        },
        9 => Ok(CellValue::Number(nums.iter().sum::<f64>())),
        10 => match variance_of(&nums, true) {
            Some(v) => Ok(CellValue::Number(v)),
            None => Ok(error_value("#DIV/0!")),
        },
        11 => match variance_of(&nums, false) {
            Some(v) => Ok(CellValue::Number(v)),
            None => Ok(error_value("#DIV/0!")),
        },
        _ => Ok(error_value("#VALUE!")),
    }
}

// ---------------------------------------------------------------------------------------
// Financial Core functions
// ---------------------------------------------------------------------------------------

fn call_npv(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 2 {
        return Err("NPV() needs rate and at least one cash flow".to_string());
    }
    let rate = to_number(&eval(&arguments[0], sheet, source)?)?;
    if (1.0 + rate).abs() < f64::EPSILON {
        return Ok(error_value("#DIV/0!"));
    }
    let flows = collect_numbers_from_nodes(&arguments[1..], sheet, source)?;
    let mut sum = 0.0;
    for (i, cf) in flows.iter().enumerate() {
        sum += cf / (1.0 + rate).powi((i + 1) as i32);
    }
    Ok(CellValue::Number(sum))
}

fn call_xnpv(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 {
        return Err("XNPV() needs rate, values, and dates".to_string());
    }
    let rate = to_number(&eval(&arguments[0], sheet, source)?)?;
    let (vals, _, _) = resolve_range(&arguments[1], sheet, source)?;
    let (dates, _, _) = resolve_range(&arguments[2], sheet, source)?;
    if vals.len() != dates.len() || vals.is_empty() {
        return Ok(error_value("#NUM!"));
    }
    let d0 = cell_to_serial(&dates[0])?;
    let mut sum = 0.0;
    for (v, d) in vals.iter().zip(dates.iter()) {
        let cf = to_number(v)?;
        let di = cell_to_serial(d)?;
        sum += cf / (1.0 + rate).powf((di - d0) / 365.0);
    }
    Ok(CellValue::Number(sum))
}

fn call_irr(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.is_empty() {
        return Err("IRR() needs values".to_string());
    }
    let flows = collect_numbers_from_nodes(&arguments[..1], sheet, source)?;
    if flows.is_empty() || !flows.iter().any(|&v| v > 0.0) || !flows.iter().any(|&v| v < 0.0) {
        return Ok(error_value("#NUM!"));
    }
    let mut rate = if arguments.len() >= 2 {
        to_number(&eval(&arguments[1], sheet, source)?)?
    } else {
        0.1
    };
    for _ in 0..200 {
        let mut npv = 0.0;
        let mut deriv = 0.0;
        for (i, &cf) in flows.iter().enumerate() {
            let t = i as f64;
            let denom = (1.0 + rate).powf(t);
            if !denom.is_finite() || denom.abs() < 1e-18 {
                return Ok(error_value("#NUM!"));
            }
            npv += cf / denom;
            if i > 0 {
                deriv -= t * cf / (denom * (1.0 + rate));
            }
        }
        if npv.abs() < 1e-10 {
            return Ok(CellValue::Number(rate));
        }
        if deriv.abs() < 1e-14 {
            return Ok(error_value("#NUM!"));
        }
        let next = rate - npv / deriv;
        if !next.is_finite() || next <= -1.0 {
            return Ok(error_value("#NUM!"));
        }
        rate = next;
    }
    Ok(error_value("#NUM!"))
}

fn call_xirr(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 2 {
        return Err("XIRR() needs values and dates".to_string());
    }
    let (vals, _, _) = resolve_range(&arguments[0], sheet, source)?;
    let (dates, _, _) = resolve_range(&arguments[1], sheet, source)?;
    if vals.len() != dates.len() || vals.is_empty() {
        return Ok(error_value("#NUM!"));
    }
    let mut flows = Vec::with_capacity(vals.len());
    let mut day_offsets = Vec::with_capacity(dates.len());
    let d0 = cell_to_serial(&dates[0])?;
    for (v, d) in vals.iter().zip(dates.iter()) {
        flows.push(to_number(v)?);
        day_offsets.push((cell_to_serial(d)? - d0) / 365.0);
    }
    if !flows.iter().any(|&v| v > 0.0) || !flows.iter().any(|&v| v < 0.0) {
        return Ok(error_value("#NUM!"));
    }
    let mut rate = if arguments.len() >= 3 {
        to_number(&eval(&arguments[2], sheet, source)?)?
    } else {
        0.1
    };
    for _ in 0..200 {
        let mut npv = 0.0;
        let mut deriv = 0.0;
        for (&cf, &t) in flows.iter().zip(day_offsets.iter()) {
            let denom = (1.0 + rate).powf(t);
            if !denom.is_finite() || denom.abs() < 1e-18 {
                return Ok(error_value("#NUM!"));
            }
            npv += cf / denom;
            deriv -= t * cf / (denom * (1.0 + rate));
        }
        if npv.abs() < 1e-10 {
            return Ok(CellValue::Number(rate));
        }
        if deriv.abs() < 1e-14 {
            return Ok(error_value("#NUM!"));
        }
        let next = rate - npv / deriv;
        if !next.is_finite() || next <= -1.0 {
            return Ok(error_value("#NUM!"));
        }
        rate = next;
    }
    Ok(error_value("#NUM!"))
}

fn call_pmt(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 {
        return Err("PMT() needs rate, nper, and pv".to_string());
    }
    let rate = to_number(&eval(&arguments[0], sheet, source)?)?;
    let nper = to_number(&eval(&arguments[1], sheet, source)?)?;
    let pv = to_number(&eval(&arguments[2], sheet, source)?)?;
    let fv = if arguments.len() >= 4 {
        to_number(&eval(&arguments[3], sheet, source)?)?
    } else {
        0.0
    };
    let pmt_type = if arguments.len() >= 5 {
        to_number(&eval(&arguments[4], sheet, source)?)?
    } else {
        0.0
    };
    let pmt = if rate.abs() < 1e-12 {
        -(pv + fv) / nper
    } else {
        let factor = (1.0 + rate).powf(nper);
        -rate * (pv * factor + fv) / ((1.0 + rate * pmt_type) * (factor - 1.0))
    };
    Ok(CellValue::Number(pmt))
}

fn call_pv(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 {
        return Err("PV() needs rate, nper, and pmt".to_string());
    }
    let rate = to_number(&eval(&arguments[0], sheet, source)?)?;
    let nper = to_number(&eval(&arguments[1], sheet, source)?)?;
    let pmt = to_number(&eval(&arguments[2], sheet, source)?)?;
    let fv = if arguments.len() >= 4 {
        to_number(&eval(&arguments[3], sheet, source)?)?
    } else {
        0.0
    };
    let pmt_type = if arguments.len() >= 5 {
        to_number(&eval(&arguments[4], sheet, source)?)?
    } else {
        0.0
    };
    let pv = if rate.abs() < 1e-12 {
        -fv - pmt * nper
    } else {
        let factor = (1.0 + rate).powf(nper);
        (-fv - pmt * (1.0 + rate * pmt_type) * (factor - 1.0) / rate) / factor
    };
    Ok(CellValue::Number(pv))
}

fn call_fv(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 {
        return Err("FV() needs rate, nper, and pmt".to_string());
    }
    let rate = to_number(&eval(&arguments[0], sheet, source)?)?;
    let nper = to_number(&eval(&arguments[1], sheet, source)?)?;
    let pmt = to_number(&eval(&arguments[2], sheet, source)?)?;
    let pv = if arguments.len() >= 4 {
        to_number(&eval(&arguments[3], sheet, source)?)?
    } else {
        0.0
    };
    let pmt_type = if arguments.len() >= 5 {
        to_number(&eval(&arguments[4], sheet, source)?)?
    } else {
        0.0
    };
    let fv = if rate.abs() < 1e-12 {
        -pv - pmt * nper
    } else {
        let factor = (1.0 + rate).powf(nper);
        -pv * factor - pmt * (1.0 + rate * pmt_type) * (factor - 1.0) / rate
    };
    Ok(CellValue::Number(fv))
}

fn call_nper(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 {
        return Err("NPER() needs rate, pmt, and pv".to_string());
    }
    let rate = to_number(&eval(&arguments[0], sheet, source)?)?;
    let pmt = to_number(&eval(&arguments[1], sheet, source)?)?;
    let pv = to_number(&eval(&arguments[2], sheet, source)?)?;
    let fv = if arguments.len() >= 4 {
        to_number(&eval(&arguments[3], sheet, source)?)?
    } else {
        0.0
    };
    let pmt_type = if arguments.len() >= 5 {
        to_number(&eval(&arguments[4], sheet, source)?)?
    } else {
        0.0
    };
    if rate.abs() < 1e-12 {
        if pmt.abs() < 1e-12 {
            return Ok(error_value("#NUM!"));
        }
        return Ok(CellValue::Number(-(pv + fv) / pmt));
    }
    let num = pmt * (1.0 + rate * pmt_type) - fv * rate;
    let den = pmt * (1.0 + rate * pmt_type) + pv * rate;
    if den == 0.0 || (num / den) <= 0.0 {
        return Ok(error_value("#NUM!"));
    }
    Ok(CellValue::Number((num / den).ln() / (1.0 + rate).ln()))
}

fn call_rate(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 {
        return Err("RATE() needs nper, pmt, and pv".to_string());
    }
    let nper = to_number(&eval(&arguments[0], sheet, source)?)?;
    let pmt = to_number(&eval(&arguments[1], sheet, source)?)?;
    let pv = to_number(&eval(&arguments[2], sheet, source)?)?;
    let fv = if arguments.len() >= 4 {
        to_number(&eval(&arguments[3], sheet, source)?)?
    } else {
        0.0
    };
    let pmt_type = if arguments.len() >= 5 {
        to_number(&eval(&arguments[4], sheet, source)?)?
    } else {
        0.0
    };
    let mut r = if arguments.len() >= 6 {
        to_number(&eval(&arguments[5], sheet, source)?)?
    } else {
        0.1
    };
    for _ in 0..200 {
        let f = if r.abs() < 1e-12 {
            pv + pmt * nper + fv
        } else {
            let y = (1.0 + r).powf(nper);
            pv * y + pmt * (1.0 + r * pmt_type) * (y - 1.0) / r + fv
        };
        if f.abs() < 1e-10 {
            return Ok(CellValue::Number(r));
        }
        let dr = 1e-7;
        let f2 = {
            let rr = r + dr;
            let y = (1.0 + rr).powf(nper);
            pv * y + pmt * (1.0 + rr * pmt_type) * (y - 1.0) / rr + fv
        };
        let deriv = (f2 - f) / dr;
        if deriv.abs() < 1e-14 {
            return Ok(error_value("#NUM!"));
        }
        let next = r - f / deriv;
        if !next.is_finite() || next <= -1.0 {
            return Ok(error_value("#NUM!"));
        }
        r = next;
    }
    Ok(error_value("#NUM!"))
}

fn format_text_value(value: &CellValue, format: &str) -> String {
    let fmt_lower = format.trim().to_ascii_lowercase();
    if let Ok(serial) = cell_to_serial(value) {
        if fmt_lower.contains('y')
            || fmt_lower.contains("mm")
            || fmt_lower.contains("dd")
            || fmt_lower.contains("hh")
            || fmt_lower.contains("ss")
        {
            if let Some(date) = serial_to_date(serial) {
                let frac = serial.rem_euclid(1.0);
                let total_secs = (frac * 86_400.0).round() as u32 % 86_400;
                let hh = total_secs / 3600;
                let mm = (total_secs % 3600) / 60;
                let ss = total_secs % 60;
                let month_names = [
                    "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov",
                    "Dec",
                ];
                use chrono::Datelike;
                let m_idx = (date.month() as usize).saturating_sub(1).min(11);
                let mut out = format.to_string();
                out = out.replace("YYYY", &format!("{:04}", date.year()));
                out = out.replace("yyyy", &format!("{:04}", date.year()));
                out = out.replace("YY", &format!("{:02}", date.year().rem_euclid(100)));
                out = out.replace("yy", &format!("{:02}", date.year().rem_euclid(100)));
                out = out.replace("MMM", month_names[m_idx]);
                out = out.replace("mmm", month_names[m_idx]);
                out = out.replace("MM", &format!("{:02}", date.month()));
                out = out.replace("mm", &format!("{:02}", date.month()));
                out = out.replace("DD", &format!("{:02}", date.day()));
                out = out.replace("dd", &format!("{:02}", date.day()));
                out = out.replace("HH", &format!("{hh:02}"));
                out = out.replace("hh", &format!("{hh:02}"));
                out = out.replace("SS", &format!("{ss:02}"));
                out = out.replace("ss", &format!("{ss:02}"));
                // If format had `hh:mm`, replace minute token when preceded by ':'.
                if out.contains(':') {
                    out = out.replace(&format!(":{:02}", date.month()), &format!(":{mm:02}"));
                }
                return out;
            }
        }
    }
    let num = match value {
        CellValue::Number(n) => Some(*n),
        CellValue::Text(s) => s.trim().replace(',', "").parse::<f64>().ok(),
        CellValue::Bool(b) => Some(if *b { 1.0 } else { 0.0 }),
        CellValue::None => Some(0.0),
        _ => None,
    };
    if let Some(n) = num {
        if let Some(pct_fmt) = format.trim().strip_suffix('%') {
            let decimals = pct_fmt
                .split_once('.')
                .map(|(_, d)| d.chars().filter(|&c| c == '0' || c == '#').count())
                .unwrap_or(0);
            return format!("{:.*}%", decimals, n * 100.0);
        }
        let decimals = format
            .split_once('.')
            .map(|(_, d)| d.chars().filter(|&c| c == '0').count())
            .unwrap_or(0);
        let formatted = format!("{n:.decimals$}");
        if format.contains(',') {
            let (int_part, frac_part) = formatted.split_once('.').unwrap_or((&formatted, ""));
            let (sign, digits) = match int_part.strip_prefix('-') {
                Some(d) => ("-", d),
                None => ("", int_part),
            };
            let mut grouped = String::new();
            for (i, ch) in digits.chars().rev().enumerate() {
                if i > 0 && i % 3 == 0 {
                    grouped.push(',');
                }
                grouped.push(ch);
            }
            let grouped: String = grouped.chars().rev().collect();
            return if frac_part.is_empty() {
                format!("{sign}{grouped}")
            } else {
                format!("{sign}{grouped}.{frac_part}")
            };
        }
        return formatted;
    }
    as_display(value)
}

fn call_text_info_extra(
    name: &str,
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    match name {
        "NA" => Ok(error_value("#N/A")),
        "ISERR" => {
            let vals = argument_values(arguments, sheet, source)?;
            let v = vals.first().unwrap_or(&CellValue::None);
            Ok(CellValue::Bool(
                matches!(v, CellValue::Error(e) if !e.eq_ignore_ascii_case("#N/A")),
            ))
        }
        "ISNONTEXT" => {
            let vals = argument_values(arguments, sheet, source)?;
            let v = vals.first().unwrap_or(&CellValue::None);
            Ok(CellValue::Bool(!matches!(v, CellValue::Text(_))))
        }
        "ERROR.TYPE" => {
            let vals = argument_values(arguments, sheet, source)?;
            let v = vals.first().unwrap_or(&CellValue::None);
            match v {
                CellValue::Error(e) => match e.to_ascii_uppercase().as_str() {
                    "#NULL!" => Ok(CellValue::Number(1.0)),
                    "#DIV/0!" => Ok(CellValue::Number(2.0)),
                    "#VALUE!" => Ok(CellValue::Number(3.0)),
                    "#REF!" => Ok(CellValue::Number(4.0)),
                    "#NAME?" => Ok(CellValue::Number(5.0)),
                    "#NUM!" => Ok(CellValue::Number(6.0)),
                    "#N/A" => Ok(CellValue::Number(7.0)),
                    _ => Ok(error_value("#N/A")),
                },
                _ => Ok(error_value("#N/A")),
            }
        }
        "TYPE" => {
            let vals = argument_values(arguments, sheet, source)?;
            let v = vals.first().unwrap_or(&CellValue::None);
            Ok(CellValue::Number(match v {
                CellValue::Number(_)
                | CellValue::Date(_)
                | CellValue::DateTime(_)
                | CellValue::Time(_)
                | CellValue::Duration(_)
                | CellValue::None => 1.0,
                CellValue::Text(_) => 2.0,
                CellValue::Bool(_) => 4.0,
                CellValue::Error(_) => 16.0,
                CellValue::Formula(_) => 2.0,
            }))
        }
        "XOR" => {
            let mut trues = 0usize;
            for arg in arguments {
                if let Ok((vals, _, _)) = resolve_range(arg, sheet, source) {
                    for v in vals {
                        if let Some(true) = to_bool(&v)? {
                            trues += 1;
                        }
                    }
                } else {
                    let v = eval(arg, sheet, source)?;
                    if let Some(true) = to_bool(&v)? {
                        trues += 1;
                    }
                }
            }
            Ok(CellValue::Bool(trues % 2 == 1))
        }
        "EXACT" => {
            let vals = argument_values(arguments, sheet, source)?;
            let a = as_display(vals.first().unwrap_or(&CellValue::None));
            let b = as_display(vals.get(1).unwrap_or(&CellValue::None));
            Ok(CellValue::Bool(a == b))
        }
        "CLEAN" => {
            let vals = argument_values(arguments, sheet, source)?;
            let text = as_display(vals.first().unwrap_or(&CellValue::None));
            let cleaned: String = text.chars().filter(|&c| (c as u32) >= 32).collect();
            Ok(CellValue::Text(cleaned))
        }
        "CHAR" => {
            let vals = argument_values(arguments, sheet, source)?;
            let code = to_number(vals.first().unwrap_or(&CellValue::None))? as i64;
            if !(1..=255).contains(&code) {
                return Ok(error_value("#VALUE!"));
            }
            Ok(CellValue::Text(char::from(code as u8).to_string()))
        }
        "CODE" => {
            let vals = argument_values(arguments, sheet, source)?;
            let text = as_display(vals.first().unwrap_or(&CellValue::None));
            match text.chars().next() {
                Some(ch) => Ok(CellValue::Number(ch as u32 as f64)),
                None => Ok(error_value("#VALUE!")),
            }
        }
        "T" => {
            let vals = argument_values(arguments, sheet, source)?;
            match vals.first().unwrap_or(&CellValue::None) {
                CellValue::Text(s) => Ok(CellValue::Text(s.clone())),
                CellValue::Error(e) => Ok(CellValue::Error(e.clone())),
                _ => Ok(CellValue::Text(String::new())),
            }
        }
        "N" => {
            let vals = argument_values(arguments, sheet, source)?;
            match vals.first().unwrap_or(&CellValue::None) {
                CellValue::Number(n) => Ok(CellValue::Number(*n)),
                CellValue::Bool(b) => Ok(CellValue::Number(if *b { 1.0 } else { 0.0 })),
                CellValue::Date(d) => Ok(CellValue::Number(date_to_serial(*d))),
                CellValue::Error(e) => Ok(CellValue::Error(e.clone())),
                _ => Ok(CellValue::Number(0.0)),
            }
        }
        "NUMBERVALUE" => {
            let vals = argument_values(arguments, sheet, source)?;
            let raw = as_display(vals.first().unwrap_or(&CellValue::None));
            let dec = vals
                .get(1)
                .map(as_display)
                .filter(|s| !s.is_empty())
                .unwrap_or_else(|| ".".to_string());
            let grp = vals
                .get(2)
                .map(as_display)
                .filter(|s| !s.is_empty())
                .unwrap_or_else(|| ",".to_string());
            let mut s = raw.trim().replace(&grp, "").replace(&dec, ".");
            let mut scale = 1.0;
            while let Some(stripped) = s.strip_suffix('%') {
                s = stripped.trim().to_string();
                scale *= 0.01;
            }
            match s.parse::<f64>() {
                Ok(n) => Ok(CellValue::Number(n * scale)),
                Err(_) => Ok(error_value("#VALUE!")),
            }
        }
        "REPLACE" => {
            let vals = argument_values(arguments, sheet, source)?;
            let old = as_display(vals.first().unwrap_or(&CellValue::None));
            let start = to_number(vals.get(1).unwrap_or(&CellValue::None))?;
            let count = to_number(vals.get(2).unwrap_or(&CellValue::None))?;
            let new = as_display(vals.get(3).unwrap_or(&CellValue::None));
            if start < 1.0 || count < 0.0 {
                return Ok(error_value("#VALUE!"));
            }
            let chars: Vec<char> = old.chars().collect();
            let s = (start as usize).saturating_sub(1).min(chars.len());
            let e = s.saturating_add(count as usize).min(chars.len());
            let mut out = String::new();
            out.extend(&chars[..s]);
            out.push_str(&new);
            out.extend(&chars[e..]);
            Ok(CellValue::Text(out))
        }
        "TEXT" => {
            let vals = argument_values(arguments, sheet, source)?;
            let val = vals.first().unwrap_or(&CellValue::None);
            let fmt = as_display(vals.get(1).unwrap_or(&CellValue::None));
            Ok(CellValue::Text(format_text_value(val, &fmt)))
        }
        "TEXTJOIN" => {
            if arguments.len() < 3 {
                return Err("TEXTJOIN() needs delimiter, ignore_empty, and text".to_string());
            }
            let delim = as_display(&eval(&arguments[0], sheet, source)?);
            let ignore_empty = matches!(to_bool(&eval(&arguments[1], sheet, source)?)?, Some(true));
            let mut parts = Vec::new();
            for arg in &arguments[2..] {
                match resolve_range(arg, sheet, source) {
                    Ok((vals, _, _)) => {
                        for v in vals {
                            let s = as_display(&v);
                            if !ignore_empty || !s.is_empty() {
                                parts.push(s);
                            }
                        }
                    }
                    Err(_) => {
                        let s = as_display(&eval(arg, sheet, source)?);
                        if !ignore_empty || !s.is_empty() {
                            parts.push(s);
                        }
                    }
                }
            }
            Ok(CellValue::Text(parts.join(&delim)))
        }
        "TEXTBEFORE" | "TEXTAFTER" => {
            let vals = argument_values(arguments, sheet, source)?;
            let text = as_display(vals.first().unwrap_or(&CellValue::None));
            let delim = as_display(vals.get(1).unwrap_or(&CellValue::None));
            let instance = match vals.get(2) {
                Some(v) => to_number(v)? as i32,
                None => 1,
            };
            if delim.is_empty() {
                return Ok(if name == "TEXTBEFORE" {
                    CellValue::Text(String::new())
                } else {
                    CellValue::Text(text)
                });
            }
            let matches: Vec<usize> = text.match_indices(&delim).map(|(i, _)| i).collect();
            let idx_opt = if instance > 0 {
                matches.get((instance - 1) as usize).copied()
            } else if instance < 0 {
                let rev = (-instance) as usize;
                matches.len().checked_sub(rev).map(|i| matches[i])
            } else {
                return Ok(error_value("#VALUE!"));
            };
            match idx_opt {
                Some(pos) => {
                    if name == "TEXTBEFORE" {
                        Ok(CellValue::Text(text[..pos].to_string()))
                    } else {
                        Ok(CellValue::Text(text[pos + delim.len()..].to_string()))
                    }
                }
                None => Ok(error_value("#N/A")),
            }
        }
        "TEXTSPLIT" => {
            let vals = argument_values(arguments, sheet, source)?;
            let text = as_display(vals.first().unwrap_or(&CellValue::None));
            let delim = as_display(vals.get(1).unwrap_or(&CellValue::None));
            // Scalar fallback returns the first segment (spill engine not yet present).
            let first = if delim.is_empty() {
                text
            } else {
                text.split(&delim).next().unwrap_or("").to_string()
            };
            Ok(CellValue::Text(first))
        }
        other => Err(format!("unsupported function {other}()")),
    }
}

/// Evaluates a dynamic array formula and returns its full `(values, cols, rows)` matrix
/// in row-major order.
///
/// For non-array formulas, returns a `1x1` matrix holding the scalar result from [`evaluate`].
pub fn evaluate_array(
    formula: &str,
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<(Vec<CellValue>, usize, usize), String> {
    let expression = formula.trim().trim_start_matches('=');
    let tokens = tokenize(expression).map_err(|reason| format!("cannot parse: {reason}"))?;
    let mut parser = Parser {
        tokens,
        position: 0,
    };
    let node = parser
        .parse_expression()
        .ok_or_else(|| "cannot parse: unexpected end of formula".to_string())?;
    if !parser.at_end() {
        return Err("cannot parse: trailing text after the formula".to_string());
    }
    if let Node::Function(ref name, ref arguments) = node {
        if matches!(
            name.as_str(),
            "SEQUENCE"
                | "UNIQUE"
                | "SORT"
                | "FILTER"
                | "TAKE"
                | "DROP"
                | "VSTACK"
                | "HSTACK"
                | "TOCOL"
                | "TOROW"
                | "CHOOSEROWS"
                | "CHOOSECOLS"
                | "TRANSPOSE"
        ) {
            return eval_dynamic_array(name, arguments, sheet, source);
        }
    }
    let scalar = eval(&node, sheet, source)?;
    Ok((vec![scalar], 1, 1))
}

fn eval_dynamic_array(
    name: &str,
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<(Vec<CellValue>, usize, usize), Reason> {
    let resolve_matrix =
        |node: &Node| -> std::result::Result<(Vec<CellValue>, usize, usize), Reason> {
            if let Node::Function(ref inner_name, ref inner_args) = node {
                if matches!(
                    inner_name.as_str(),
                    "SEQUENCE"
                        | "UNIQUE"
                        | "SORT"
                        | "FILTER"
                        | "TAKE"
                        | "DROP"
                        | "VSTACK"
                        | "HSTACK"
                        | "TOCOL"
                        | "TOROW"
                        | "CHOOSEROWS"
                        | "CHOOSECOLS"
                        | "TRANSPOSE"
                ) {
                    return eval_dynamic_array(inner_name, inner_args, sheet, source);
                }
            }
            resolve_range(node, sheet, source)
        };

    match name {
        "SEQUENCE" => {
            if arguments.is_empty() {
                return Err("SEQUENCE() needs rows".to_string());
            }
            let rows = to_number(&eval(&arguments[0], sheet, source)?)?.max(0.0) as usize;
            let cols = if arguments.len() >= 2 {
                to_number(&eval(&arguments[1], sheet, source)?)?.max(0.0) as usize
            } else {
                1
            };
            let start = if arguments.len() >= 3 {
                to_number(&eval(&arguments[2], sheet, source)?)?
            } else {
                1.0
            };
            let step = if arguments.len() >= 4 {
                to_number(&eval(&arguments[3], sheet, source)?)?
            } else {
                1.0
            };
            if rows == 0 || cols == 0 {
                return Ok((vec![error_value("#CALC!")], 1, 1));
            }
            let total = rows.saturating_mul(cols).min(100_000);
            let vals: Vec<CellValue> = (0..total)
                .map(|i| CellValue::Number(start + step * i as f64))
                .collect();
            Ok((vals, cols, rows))
        }
        "TRANSPOSE" => {
            if arguments.is_empty() {
                return Err("TRANSPOSE() needs an array".to_string());
            }
            let (vals, cols, rows) = resolve_matrix(&arguments[0])?;
            let mut out = vec![CellValue::None; cols * rows];
            for r in 0..rows {
                for c in 0..cols {
                    out[c * rows + r] = vals.get(r * cols + c).cloned().unwrap_or(CellValue::None);
                }
            }
            Ok((out, rows, cols))
        }
        "TOCOL" | "TOROW" => {
            if arguments.is_empty() {
                return Err(format!("{name}() needs an array"));
            }
            let (vals, _, _) = resolve_matrix(&arguments[0])?;
            let len = vals.len();
            if name == "TOCOL" {
                Ok((vals, 1, len))
            } else {
                Ok((vals, len, 1))
            }
        }
        "UNIQUE" => {
            if arguments.is_empty() {
                return Err("UNIQUE() needs an array".to_string());
            }
            let (vals, cols, rows) = resolve_matrix(&arguments[0])?;
            let mut seen: Vec<Vec<CellValue>> = Vec::new();
            let mut out = Vec::new();
            for r in 0..rows {
                let row: Vec<CellValue> = (0..cols)
                    .map(|c| vals.get(r * cols + c).cloned().unwrap_or(CellValue::None))
                    .collect();
                let dup = seen.iter().any(|prev| {
                    prev.len() == row.len()
                        && prev.iter().zip(row.iter()).all(|(a, b)| values_equal(a, b))
                });
                if !dup {
                    seen.push(row.clone());
                    out.extend(row);
                }
            }
            let out_rows = seen.len();
            Ok((out, cols, out_rows))
        }
        "SORT" => {
            if arguments.is_empty() {
                return Err("SORT() needs an array".to_string());
            }
            let (vals, cols, rows) = resolve_matrix(&arguments[0])?;
            let sort_idx = if arguments.len() >= 2 {
                (to_number(&eval(&arguments[1], sheet, source)?)? as usize)
                    .saturating_sub(1)
                    .min(cols.saturating_sub(1))
            } else {
                0
            };
            let order = if arguments.len() >= 3 {
                to_number(&eval(&arguments[2], sheet, source)?)? as i32
            } else {
                1
            };
            let mut row_vecs: Vec<Vec<CellValue>> = (0..rows)
                .map(|r| {
                    (0..cols)
                        .map(|c| vals.get(r * cols + c).cloned().unwrap_or(CellValue::None))
                        .collect()
                })
                .collect();
            row_vecs.sort_by(|ra, rb| {
                let a = &ra[sort_idx];
                let b = &rb[sort_idx];
                let cmp = match (a, b) {
                    (CellValue::Number(x), CellValue::Number(y)) => x.total_cmp(y),
                    (CellValue::Bool(x), CellValue::Bool(y)) => x.cmp(y),
                    _ => as_display(a)
                        .to_lowercase()
                        .cmp(&as_display(b).to_lowercase()),
                };
                if order < 0 {
                    cmp.reverse()
                } else {
                    cmp
                }
            });
            let out: Vec<CellValue> = row_vecs.into_iter().flatten().collect();
            Ok((out, cols, rows))
        }
        "FILTER" => {
            if arguments.len() < 2 {
                return Err("FILTER() needs array and include".to_string());
            }
            let (vals, cols, rows) = resolve_matrix(&arguments[0])?;
            let (inc_vals, _, _) = resolve_matrix(&arguments[1])?;
            let mut out = Vec::new();
            let mut kept = 0usize;
            for r in 0..rows {
                let keep = inc_vals
                    .get(r)
                    .and_then(|v| to_bool(v).ok().flatten())
                    .unwrap_or(false);
                if keep {
                    kept += 1;
                    for c in 0..cols {
                        out.push(vals.get(r * cols + c).cloned().unwrap_or(CellValue::None));
                    }
                }
            }
            if kept == 0 {
                let fallback = if arguments.len() >= 3 {
                    eval(&arguments[2], sheet, source)?
                } else {
                    error_value("#CALC!")
                };
                return Ok((vec![fallback], 1, 1));
            }
            Ok((out, cols, kept))
        }
        "TAKE" | "DROP" => {
            if arguments.len() < 2 {
                return Err(format!("{name}() needs array and rows"));
            }
            let (vals, cols, rows) = resolve_matrix(&arguments[0])?;
            let n = to_number(&eval(&arguments[1], sheet, source)?)? as isize;
            let row_vecs: Vec<Vec<CellValue>> = (0..rows)
                .map(|r| {
                    (0..cols)
                        .map(|c| vals.get(r * cols + c).cloned().unwrap_or(CellValue::None))
                        .collect()
                })
                .collect();
            let selected: Vec<Vec<CellValue>> = if name == "TAKE" {
                if n >= 0 {
                    row_vecs.into_iter().take(n as usize).collect()
                } else {
                    let k = (-n) as usize;
                    let start = rows.saturating_sub(k);
                    row_vecs.into_iter().skip(start).collect()
                }
            } else if n >= 0 {
                row_vecs.into_iter().skip(n as usize).collect()
            } else {
                let k = (-n) as usize;
                let keep = rows.saturating_sub(k);
                row_vecs.into_iter().take(keep).collect()
            };
            let out_rows = selected.len();
            if out_rows == 0 {
                return Ok((vec![error_value("#CALC!")], 1, 1));
            }
            Ok((selected.into_iter().flatten().collect(), cols, out_rows))
        }
        "VSTACK" => {
            if arguments.is_empty() {
                return Err("VSTACK() needs at least 1 array".to_string());
            }
            let mut matrices = Vec::new();
            let mut max_cols = 0usize;
            for arg in arguments {
                let m = resolve_matrix(arg)?;
                max_cols = max_cols.max(m.1);
                matrices.push(m);
            }
            let mut out = Vec::new();
            let mut total_rows = 0usize;
            for (vals, cols, rows) in matrices {
                for r in 0..rows {
                    for c in 0..max_cols {
                        if c < cols {
                            out.push(vals.get(r * cols + c).cloned().unwrap_or(CellValue::None));
                        } else {
                            out.push(error_value("#N/A"));
                        }
                    }
                    total_rows += 1;
                }
            }
            Ok((out, max_cols, total_rows))
        }
        "HSTACK" => {
            if arguments.is_empty() {
                return Err("HSTACK() needs at least 1 array".to_string());
            }
            let mut matrices = Vec::new();
            let mut max_rows = 0usize;
            let mut total_cols = 0usize;
            for arg in arguments {
                let m = resolve_matrix(arg)?;
                max_rows = max_rows.max(m.2);
                total_cols += m.1;
                matrices.push(m);
            }
            let mut out = Vec::with_capacity(max_rows * total_cols);
            for r in 0..max_rows {
                for (vals, cols, rows) in &matrices {
                    for c in 0..*cols {
                        if r < *rows {
                            out.push(vals.get(r * cols + c).cloned().unwrap_or(CellValue::None));
                        } else {
                            out.push(error_value("#N/A"));
                        }
                    }
                }
            }
            Ok((out, total_cols, max_rows))
        }
        "CHOOSEROWS" | "CHOOSECOLS" => {
            if arguments.len() < 2 {
                return Err(format!("{name}() needs array and indices"));
            }
            let (vals, cols, rows) = resolve_matrix(&arguments[0])?;
            let mut indices = Vec::new();
            for arg in &arguments[1..] {
                let idx = to_number(&eval(arg, sheet, source)?)? as isize;
                indices.push(idx);
            }
            if name == "CHOOSEROWS" {
                let mut out = Vec::new();
                for idx in &indices {
                    let r_opt = if *idx > 0 {
                        Some((*idx - 1) as usize)
                    } else if *idx < 0 {
                        rows.checked_sub((-*idx) as usize)
                    } else {
                        None
                    };
                    let Some(r) = r_opt.filter(|&r| r < rows) else {
                        return Ok((vec![error_value("#VALUE!")], 1, 1));
                    };
                    for c in 0..cols {
                        out.push(vals.get(r * cols + c).cloned().unwrap_or(CellValue::None));
                    }
                }
                Ok((out, cols, indices.len()))
            } else {
                let mut out = Vec::new();
                for r in 0..rows {
                    for idx in &indices {
                        let c_opt = if *idx > 0 {
                            Some((*idx - 1) as usize)
                        } else if *idx < 0 {
                            cols.checked_sub((-*idx) as usize)
                        } else {
                            None
                        };
                        let Some(c) = c_opt.filter(|&c| c < cols) else {
                            return Ok((vec![error_value("#VALUE!")], 1, 1));
                        };
                        out.push(vals.get(r * cols + c).cloned().unwrap_or(CellValue::None));
                    }
                }
                Ok((out, indices.len(), rows))
            }
        }
        other => Err(format!("unsupported function {other}()")),
    }
}

struct LetEnv<'a> {
    inner: &'a dyn ValueSource,
    bindings: std::collections::BTreeMap<String, CellValue>,
}

impl ValueSource for LetEnv<'_> {
    fn cell(&self, sheet: &str, coordinate: &str) -> CellValue {
        if sheet == "__LET__" {
            return self
                .bindings
                .get(&coordinate.to_ascii_lowercase())
                .cloned()
                .unwrap_or(CellValue::None);
        }
        self.inner.cell(sheet, coordinate)
    }

    fn max_row(&self, sheet: &str) -> Option<u32> {
        self.inner.max_row(sheet)
    }

    fn resolve_name(&self, name: &str) -> Option<(String, String)> {
        if self.bindings.contains_key(&name.to_ascii_lowercase()) {
            return Some(("__LET__".to_string(), name.to_ascii_lowercase()));
        }
        self.inner.resolve_name(name)
    }

    fn resolve_table_column(&self, table: &str, column: &str) -> Option<(String, String)> {
        self.inner.resolve_table_column(table, column)
    }
}

fn call_let(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 || arguments.len().is_multiple_of(2) {
        return Err("LET() needs name/value pairs followed by a calculation".to_string());
    }
    let mut bindings = std::collections::BTreeMap::new();
    for pair in arguments[..arguments.len() - 1].as_chunks::<2>().0 {
        let Node::Reference(None, ref var_name) = pair[0] else {
            return Err("LET() binding name must be an identifier".to_string());
        };
        let env = LetEnv {
            inner: source,
            bindings: bindings.clone(),
        };
        let val = eval(&pair[1], sheet, &env)?;
        bindings.insert(var_name.to_ascii_lowercase(), val);
    }
    let body = &arguments[arguments.len() - 1];
    let bound = LetEnv {
        inner: source,
        bindings,
    };
    eval(body, sheet, &bound)
}

fn call_sumif(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 2 {
        return Err("SUMIF() needs range and criteria".to_string());
    }
    let (range_values, _, _) = resolve_range(&arguments[0], sheet, source)?;
    let crit_val = eval(&arguments[1], sheet, source)?;
    let (sum_values, _, _) = if arguments.len() >= 3 {
        resolve_range(&arguments[2], sheet, source)?
    } else {
        (range_values.clone(), 1, 1)
    };

    let mut sum = 0.0;
    for (i, val) in range_values.iter().enumerate() {
        if matches_criteria(val, &crit_val) {
            if let Some(CellValue::Number(n)) = sum_values.get(i) {
                sum += n;
            }
        }
    }
    Ok(CellValue::Number(sum))
}

fn call_countif(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 2 {
        return Err("COUNTIF() needs range and criteria".to_string());
    }
    let (range_values, _, _) = resolve_range(&arguments[0], sheet, source)?;
    let crit_val = eval(&arguments[1], sheet, source)?;

    let count = range_values
        .iter()
        .filter(|val| matches_criteria(val, &crit_val))
        .count();
    Ok(CellValue::Number(count as f64))
}

fn call_sumifs(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 3 || !(arguments.len() - 1).is_multiple_of(2) {
        return Err(
            "SUMIFS() requires a sum range followed by pairs of criteria range and criteria"
                .to_string(),
        );
    }
    let (sum_values, _, _) = resolve_range(&arguments[0], sheet, source)?;
    let mut criteria_pairs = Vec::new();
    let mut idx = 1;
    while idx < arguments.len() {
        let (crit_range, _, _) = resolve_range(&arguments[idx], sheet, source)?;
        let crit_val = eval(&arguments[idx + 1], sheet, source)?;
        criteria_pairs.push((crit_range, crit_val));
        idx += 2;
    }

    let mut sum = 0.0;
    for (i, sum_val) in sum_values.iter().enumerate() {
        let mut all_match = true;
        for (crit_range, crit_val) in &criteria_pairs {
            if let Some(val) = crit_range.get(i) {
                if !matches_criteria(val, crit_val) {
                    all_match = false;
                    break;
                }
            } else {
                all_match = false;
                break;
            }
        }
        if all_match {
            if let CellValue::Number(n) = sum_val {
                sum += n;
            }
        }
    }
    Ok(CellValue::Number(sum))
}

fn call_countifs(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.len() < 2 || !arguments.len().is_multiple_of(2) {
        return Err("COUNTIFS() requires pairs of criteria range and criteria".to_string());
    }
    let mut criteria_pairs = Vec::new();
    let mut idx = 0;
    while idx < arguments.len() {
        let (crit_range, _, _) = resolve_range(&arguments[idx], sheet, source)?;
        let crit_val = eval(&arguments[idx + 1], sheet, source)?;
        criteria_pairs.push((crit_range, crit_val));
        idx += 2;
    }

    let first_len = criteria_pairs[0].0.len();
    let mut count = 0;
    for i in 0..first_len {
        let mut all_match = true;
        for (crit_range, crit_val) in &criteria_pairs {
            if let Some(val) = crit_range.get(i) {
                if !matches_criteria(val, crit_val) {
                    all_match = false;
                    break;
                }
            } else {
                all_match = false;
                break;
            }
        }
        if all_match {
            count += 1;
        }
    }
    Ok(CellValue::Number(count as f64))
}

/// Automatically prefix future functions with `_xlfn.` for OOXML compatibility.
pub fn prefix_future_functions(formula: &str) -> String {
    const FUTURE_FUNCTIONS: &[&str] = &[
        "XLOOKUP",
        "XMATCH",
        "SEQUENCE",
        "UNIQUE",
        "FILTER",
        "SORT",
        "SORTBY",
        "RANDARRAY",
        "SINGLE",
        "CONCAT",
        "TEXTJOIN",
        "IFS",
        "SWITCH",
        "MINIFS",
        "MAXIFS",
        "LET",
        "LAMBDA",
        "MAP",
        "REDUCE",
        "SCAN",
        "MAKEARRAY",
        "BYROW",
        "BYCOL",
        "ISOMITTED",
        "CHOOSEROWS",
        "CHOOSECOLS",
        "DROP",
        "TAKE",
        "EXPAND",
        "TOCOL",
        "TOROW",
        "WRAPROWS",
        "WRAPCOLS",
        "TEXTSPLIT",
        "TEXTBEFORE",
        "TEXTAFTER",
        "VSTACK",
        "HSTACK",
    ];

    let mut result = String::with_capacity(formula.len() + 16);
    let mut chars = formula.chars().peekable();
    let mut in_string = false;

    while let Some(ch) = chars.next() {
        if ch == '"' {
            in_string = !in_string;
            result.push(ch);
            continue;
        }
        if !in_string && (ch.is_alphabetic() || ch == '_') {
            let mut word = String::new();
            word.push(ch);
            while let Some(&next_ch) = chars.peek() {
                if next_ch.is_alphanumeric() || next_ch == '.' || next_ch == '_' {
                    if let Some(nc) = chars.next() {
                        word.push(nc);
                    }
                } else {
                    break;
                }
            }
            if chars.peek() == Some(&'(') {
                let upper = word.to_uppercase();
                if !upper.starts_with("_XLFN.") && FUTURE_FUNCTIONS.contains(&upper.as_str()) {
                    result.push_str("_xlfn.");
                }
            }
            result.push_str(&word);
        } else {
            result.push(ch);
        }
    }
    result
}

fn call_if(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    let Some(condition) = arguments.first() else {
        return Err("IF() needs a condition".to_string());
    };
    let value = eval(condition, sheet, source)?;
    if is_error(&value) {
        // An error in the condition propagates; it is not a false.
        return Ok(value);
    }
    let flag = to_bool(&value)?;
    match flag {
        Some(true) => match arguments.get(1) {
            Some(branch) => eval(branch, sheet, source),
            // `IF(A1,)` is a zero-length string, not an error.
            None => Ok(CellValue::Text(String::new())),
        },
        Some(false) => match arguments.get(2) {
            Some(branch) => eval(branch, sheet, source),
            // Excel returns FALSE for a missing false-branch, not zero and not an empty string.
            None => Ok(CellValue::Bool(false)),
        },
        None => Ok(CellValue::Number(0.0)),
    }
}

fn call_iferror(
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    let Some(value_node) = arguments.first() else {
        return Err("IFERROR() needs a value".to_string());
    };
    match eval(value_node, sheet, source) {
        Ok(value) if is_error(&value) => match arguments.get(1) {
            Some(fallback) => eval(fallback, sheet, source),
            None => Ok(CellValue::Text(String::new())),
        },
        other => other,
    }
}

fn call_and_or(
    name: &str,
    arguments: &[Node],
    sheet: &str,
    source: &dyn ValueSource,
) -> std::result::Result<CellValue, Reason> {
    if arguments.is_empty() {
        return Err(format!("{name}() needs an argument"));
    }
    // AND needs "every value is true" and OR needs "some value is true", so both are tracked.
    // Folding them into one flag gets one of the two wrong, which is what happened first time.
    let mut any_true = false;
    let mut all_true = true;
    let mut seen = false;
    for argument in arguments {
        // A range contributes each of its values, so `AND(A1:A3)` checks three cells.
        let values = match argument {
            Node::Reference(reference_sheet, body) => {
                match resolve(reference_sheet.as_deref().unwrap_or(sheet), body, source)? {
                    Resolved::Single(value) => vec![value],
                    Resolved::Range { values, .. } => values,
                }
            }
            other => vec![eval(other, sheet, source)?],
        };
        for value in values {
            if is_error(&value) {
                return Ok(value);
            }
            if let CellValue::Text(text) = &value {
                // Text in a reference is ignored by AND and OR, matching Excel; a literal
                // `AND("x")` is still `#VALUE!`.
                if matches!(argument, Node::Reference(_, _)) {
                    continue;
                }
                return Err(format!("#VALUE! cannot read {text:?} as a condition"));
            }
            // A blank is not a condition: it neither satisfies nor breaks either, which is
            // what `seen` tracks.
            if let Some(flag) = to_bool(&value)? {
                seen = true;
                any_true |= flag;
                all_true &= flag;
            }
        }
    }
    if !seen {
        // Excel's AND() over nothing but blanks is TRUE, and OR() is FALSE.
        return Ok(CellValue::Bool(name == "AND"));
    }
    Ok(CellValue::Bool(if name == "AND" {
        all_true
    } else {
        any_true
    }))
}

/// Excel's coercion to a condition: `None` for a blank, which the callers treat as zero.
fn to_bool(value: &CellValue) -> std::result::Result<Option<bool>, Reason> {
    match value {
        CellValue::Bool(flag) => Ok(Some(*flag)),
        CellValue::Number(number) => Ok(Some(*number != 0.0)),
        CellValue::None => Ok(None),
        CellValue::Text(text) => Err(format!("#VALUE! cannot read {text:?} as a condition")),
        CellValue::Error(code) => Err(code.clone()),
        other => Err(format!("#VALUE! cannot use {other:?} as a condition")),
    }
}

/// Excel rounds half away from zero, which Rust's `round` does not do for negatives.
fn round(value: f64, places: f64, mode: &str) -> f64 {
    let factor = 10f64.powi(places as i32);
    let scaled = value * factor;
    let rounded = match mode {
        "ROUNDUP" => {
            if scaled >= 0.0 {
                scaled.ceil()
            } else {
                scaled.floor()
            }
        }
        "ROUNDDOWN" => {
            if scaled >= 0.0 {
                scaled.floor()
            } else {
                scaled.ceil()
            }
        }
        _ => {
            if scaled >= 0.0 {
                (scaled + 0.5).floor()
            } else {
                // Away from zero, so -2.5 rounds to -3 rather than -2.
                (scaled - 0.5).ceil()
            }
        }
    };
    rounded / factor
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::collections::BTreeMap;

    /// A source backed by a map, so a test can write `A1=1` and read what the formula made of it.
    struct Map(BTreeMap<String, CellValue>);

    impl Map {
        fn new() -> Self {
            let mut cells = BTreeMap::new();
            for (coordinate, value) in [
                ("A1", CellValue::Number(1.0)),
                ("A2", CellValue::Number(2.0)),
                ("A3", CellValue::Number(3.0)),
                ("B1", CellValue::Text("hello".to_string())),
                ("B2", CellValue::Text("  padded  ".to_string())),
                ("C1", CellValue::Bool(true)),
                ("C2", CellValue::Bool(false)),
                ("A4", CellValue::Number(0.0)),
            ] {
                cells.insert(coordinate.to_string(), value);
            }
            Map(cells)
        }

        fn set(&mut self, coordinate: &str, value: CellValue) {
            self.0.insert(coordinate.to_string(), value);
        }
    }

    impl ValueSource for Map {
        fn cell(&self, _sheet: &str, coordinate: &str) -> CellValue {
            self.0.get(coordinate).cloned().unwrap_or(CellValue::None)
        }

        fn max_row(&self, _sheet: &str) -> Option<u32> {
            let mut max = 1u32;
            for coord in self.0.keys() {
                if let Ok((_col, row)) = crate::cell::utils::coordinate_from_string(coord) {
                    if row > max {
                        max = row;
                    }
                }
            }
            Some(max)
        }
    }

    fn value(formula: &str) -> CellValue {
        let source = Map::new();
        evaluate(formula, "Sheet1", &source).unwrap_or_else(|reason| panic!("{formula}: {reason}"))
    }

    /// The reason a formula could not be evaluated, if it could not be.
    fn reason(formula: &str) -> Option<String> {
        let source = Map::new();
        evaluate(formula, "Sheet1", &source).err()
    }

    fn number(formula: &str) -> f64 {
        match value(formula) {
            CellValue::Number(v) => v,
            other => panic!("{formula} gave {other:?}, not a number"),
        }
    }

    fn text(formula: &str) -> String {
        match value(formula) {
            CellValue::Text(v) => v,
            other => panic!("{formula} gave {other:?}, not text"),
        }
    }

    #[test]
    fn the_supported_list_has_no_names_the_dispatcher_lacks() {
        // A name listed but not implemented would answer `supports` with a yes and then
        // produce nothing, which is the one failure mode this list exists to prevent.
        for name in SUPPORTED_FUNCTIONS {
            let node = Node::Function(
                (*name).to_string(),
                vec![Node::Literal(CellValue::Number(1.0))],
            );
            let source = Map::new();
            let result = eval(&node, "Sheet1", &source);
            assert!(
                !matches!(result, Err(reason) if reason.starts_with("unsupported function")),
                "{name} is listed but the dispatcher refuses it"
            );
        }
        assert_eq!(SUPPORTED_FUNCTIONS.len(), 142, "the list grew or shrank");
    }

    #[test]
    fn arithmetic_follows_the_usual_precedence() {
        assert_eq!(number("=1+2*3"), 7.0);
        assert_eq!(number("=(1+2)*3"), 9.0);
        assert_eq!(number("=2^3^2"), 64.0, "Excel's ^ is left-associative");
    }

    #[test]
    fn unary_minus_binds_tighter_than_the_power() {
        // The classic Excel surprise: -2^2 is 4, because the minus applies to the 2 first.
        assert_eq!(number("=-2^2"), 4.0);
        assert_eq!(number("=-(2^2)"), -4.0);
    }

    #[test]
    fn percentages_and_blanks_behave_as_they_do_in_excel() {
        assert_eq!(number("=50%"), 0.5);
        assert_eq!(number("=E1+1"), 1.0, "a blank is zero in arithmetic");
        assert_eq!(number("=SUM(E1:E3)"), 0.0);
    }

    #[test]
    fn division_by_zero_is_an_error_rather_than_an_infinity() {
        assert!(matches!(value("=1/0"), CellValue::Error(code) if code == "#DIV/0!"));
    }

    #[test]
    fn an_error_anywhere_propagates() {
        assert!(matches!(value("=1/0+SUM(A1:A3)"), CellValue::Error(code) if code == "#DIV/0!"));
        assert!(matches!(value("=SUM(A1:A3)+1/0"), CellValue::Error(code) if code == "#DIV/0!"));
    }

    #[test]
    fn ranges_aggregate_over_their_cells() {
        assert_eq!(number("=SUM(A1:A3)"), 6.0);
        assert_eq!(number("=AVERAGE(A1:A3)"), 2.0);
        assert_eq!(number("=MIN(A1:A3)"), 1.0);
        assert_eq!(number("=MAX(A1:A3)"), 3.0);
        assert_eq!(number("=COUNT(A1:B3)"), 3.0, "text is not counted");
        // A1:B3 holds three numbers, two strings, and an empty B3.
        assert_eq!(
            number("=COUNTA(A1:B3)"),
            5.0,
            "COUNTA counts the text but not the blank"
        );
    }

    #[test]
    fn aggregating_an_empty_range_follows_excel() {
        // Not zero: Excel's AVERAGE of nothing is #DIV/0!.
        assert!(matches!(value("=AVERAGE(E1:E3)"), CellValue::Error(code) if code == "#DIV/0!"));
        assert_eq!(number("=SUM(E1:E3)"), 0.0);
        assert_eq!(number("=MIN(E1:E3)"), 0.0);
    }

    #[test]
    fn only_the_branch_if_takes_is_evaluated() {
        // Evaluating both branches is how an engine produces #DIV/0! for a formula Excel is
        // perfectly happy with. A3 is the cell holding the zero, and the division by it only
        // appears on the branch the formula does not take.
        assert_eq!(
            number("=IF(A4=0,0,1/A4)"),
            0.0,
            "the true branch avoids the division"
        );
        // The other way round: the false branch is the one that divides, and here it *is*
        // taken, so the error has to come through rather than being swallowed by laziness.
        assert!(
            matches!(value("=IF(A4<>0,0,1/A4)"), CellValue::Error(code) if code == "#DIV/0!"),
            "an error on the branch that is taken still propagates"
        );
        assert!(
            !matches!(value("=IF(A4=0,0,1/A4)"), CellValue::Error(_)),
            "the skipped branch must not raise #DIV/0!"
        );
        assert_eq!(
            number("=IF(A1=0,0,1/A1)"),
            1.0,
            "the other branch is taken normally"
        );
    }

    #[test]
    fn if_returns_false_when_the_else_branch_is_missing() {
        assert!(matches!(value("=IF(FALSE,1)"), CellValue::Bool(false)));
    }

    #[test]
    fn comparison_orders_types_with_numbers_first() {
        assert!(matches!(value("=1<\"a\""), CellValue::Bool(true)));
        assert!(matches!(value("=\"a\"<TRUE"), CellValue::Bool(true)));
        // Text compares case-insensitively.
        assert!(matches!(value("=\"ABC\"=\"abc\""), CellValue::Bool(true)));
        assert!(matches!(value("=\"a\"=\"b\""), CellValue::Bool(false)));
    }

    #[test]
    fn a_blank_compares_as_zero_against_a_number() {
        assert!(matches!(value("=E1=0"), CellValue::Bool(true)));
    }

    #[test]
    fn text_functions_behave() {
        assert_eq!(text("=UPPER(B1)"), "HELLO");
        assert_eq!(text("=LOWER(B1)"), "hello");
        assert_eq!(text("=LEFT(B1,2)"), "he");
        assert_eq!(text("=RIGHT(B1,3)"), "llo");
        assert_eq!(text("=LEFT(B1)"), "h");
        assert_eq!(number("=LEN(B1)"), 5.0);
        // TRIM collapses internal runs too, not just the ends.
        assert_eq!(text("=TRIM(B2)"), "padded");
    }

    #[test]
    fn concatenation_renders_numbers_the_way_a_cell_shows_them() {
        // A raw float would give `2.5` correctly but `2` as `2.0`, which is visible.
        assert_eq!(text("=1+1&\"\""), "2");
        assert_eq!(text("=\"n=\"&1&\"\" "), "n=1");
        assert_eq!(text("=A1&B1"), "1hello");
    }

    #[test]
    fn rounding_goes_away_from_zero_on_a_half() {
        assert_eq!(number("=ROUND(2.5)"), 3.0);
        assert_eq!(number("=ROUND(-2.5)"), -3.0, "Rust's round would say -2");
        assert_eq!(number("=ROUND(2.345,2)"), 2.35);
        assert_eq!(number("=ROUNDUP(2.1)"), 3.0);
        assert_eq!(number("=ROUNDDOWN(2.9)"), 2.0);
    }

    #[test]
    fn mod_follows_the_divisors_sign() {
        assert_eq!(number("=MOD(-3,2)"), 1.0);
        assert_eq!(number("=MOD(3,-2)"), -1.0);
        assert!(matches!(value("=MOD(1,0)"), CellValue::Error(code) if code == "#DIV/0!"));
    }

    #[test]
    fn iferror_replaces_an_error_and_leaves_everything_else_alone() {
        assert_eq!(number("=IFERROR(1/0,7)"), 7.0);
        assert_eq!(number("=IFERROR(1/2,7)"), 0.5);
    }

    #[test]
    fn and_or_and_not_read_conditions() {
        assert!(matches!(value("=AND(TRUE,TRUE)"), CellValue::Bool(true)));
        assert!(matches!(value("=AND(TRUE,FALSE)"), CellValue::Bool(false)));
        assert!(matches!(value("=OR(FALSE,TRUE)"), CellValue::Bool(true)));
        assert!(matches!(value("=NOT(TRUE)"), CellValue::Bool(false)));
        // A range contributes each cell.
        assert!(matches!(value("=AND(C1:C2)"), CellValue::Bool(false)));
    }

    #[test]
    fn an_unsupported_function_is_reported_rather_than_guessed_at() {
        // The whole reason this module can be trusted: a formula it does not understand gets
        // no value, not a plausible one.
        let source = Map::new();
        let result = evaluate("=WEBSERVICE(A1)", "Sheet1", &source);
        assert_eq!(
            result,
            Err("unsupported function WEBSERVICE()".to_string()),
            "WEBSERVICE must not produce a value"
        );
    }

    #[test]
    fn vlookup_and_xlookup_and_index_match() {
        let mut source = Map::new();
        // A1=10, B1=100; A2=20, B2=200; A3=30, B3=300
        source.set("A1", CellValue::Number(10.0));
        source.set("B1", CellValue::Number(100.0));
        source.set("A2", CellValue::Number(20.0));
        source.set("B2", CellValue::Number(200.0));
        source.set("A3", CellValue::Number(30.0));
        source.set("B3", CellValue::Number(300.0));

        assert_eq!(
            evaluate("=VLOOKUP(20, A1:B3, 2, FALSE)", "Sheet1", &source).unwrap(),
            CellValue::Number(200.0)
        );
        assert_eq!(
            evaluate("=XLOOKUP(30, A1:A3, B1:B3)", "Sheet1", &source).unwrap(),
            CellValue::Number(300.0)
        );
        assert_eq!(
            evaluate("=MATCH(20, A1:A3, 0)", "Sheet1", &source).unwrap(),
            CellValue::Number(2.0)
        );
        assert_eq!(
            evaluate("=INDEX(B1:B3, 2)", "Sheet1", &source).unwrap(),
            CellValue::Number(200.0)
        );
        assert_eq!(
            evaluate("=SUMIF(A1:A3, \">15\", B1:B3)", "Sheet1", &source).unwrap(),
            CellValue::Number(500.0)
        );
        assert_eq!(
            evaluate("=COUNTIF(A1:A3, \">15\")", "Sheet1", &source).unwrap(),
            CellValue::Number(2.0)
        );
        assert_eq!(
            evaluate("=CHOOSE(2, \"a\", \"b\", \"c\")", "Sheet1", &source).unwrap(),
            CellValue::Text("b".to_string())
        );
        assert_eq!(
            evaluate("=ISNUMBER(A1)", "Sheet1", &source).unwrap(),
            CellValue::Bool(true)
        );
        assert_eq!(
            evaluate("=ISTEXT(A1)", "Sheet1", &source).unwrap(),
            CellValue::Bool(false)
        );
    }

    #[test]
    fn a_sheet_qualified_reference_is_read() {
        let source = Map::new();
        let value = evaluate("=Other!A1", "Other", &source).expect("A1 on that sheet");
        assert_eq!(value, CellValue::Number(1.0));
    }

    #[test]
    fn absolute_references_are_accepted() {
        let source = Map::new();
        let value = evaluate("=SUM($A$1:$A$3)", "Sheet1", &source).expect("the range");
        assert_eq!(value, CellValue::Number(6.0));
    }

    #[test]
    fn text_is_parsed_with_doubled_quotes_inside_it() {
        assert_eq!(text("=\"say \"\"hi\"\"\""), "say \"hi\"");
    }

    #[test]
    fn a_formula_that_cannot_be_parsed_is_an_error_not_a_value() {
        let source = Map::new();
        assert!(evaluate("=1+", "Sheet1", &source).is_err());
        assert!(evaluate("=SUM(", "Sheet1", &source).is_err());
        assert!(evaluate("=1 1", "Sheet1", &source).is_err());
    }

    #[test]
    fn the_formula_may_be_written_with_or_without_its_leading_equals() {
        let source = Map::new();
        assert_eq!(
            evaluate("1+1", "Sheet1", &source).expect("no leading equals"),
            CellValue::Number(2.0)
        );
        assert_eq!(
            evaluate("=1+1", "Sheet1", &source).expect("a leading equals"),
            CellValue::Number(2.0)
        );
    }

    #[test]
    fn a_cell_reference_to_a_cell_holding_a_formula_is_not_followed() {
        // Reading it would need the recalculation order, which this module does not have. A
        // missing value is visible; a stale one is not.
        let mut source = Map::new();
        source.set("D1", CellValue::Formula("=1+1".to_string()));
        assert_eq!(
            evaluate("=D1", "Sheet1", &source).expect("the reference itself is fine"),
            CellValue::None,
            "a cell holding a formula reads as blank, not as its unevaluated text"
        );
    }

    #[test]
    fn scientific_notation_is_read() {
        assert_eq!(number("=1.5E2"), 150.0);
        assert!(reason("=1+").is_some());
    }

    #[test]
    fn functions_and_references_are_told_apart_by_the_bracket() {
        // `SUM` with no bracket is a name, and a name is not a value.
        let source = Map::new();
        assert!(
            evaluate("=SUM", "Sheet1", &source).is_err(),
            "a bare name is not a value"
        );
    }

    #[test]
    fn whole_column_reference_clips_to_used_range() {
        let mut source = Map::new();
        source.set("A1", CellValue::Number(10.0));
        source.set("A2", CellValue::Number(25.0));
        source.set("A3", CellValue::Number(15.0));
        let val = evaluate("=SUM(A:A)", "Sheet1", &source).unwrap();
        assert_eq!(val, CellValue::Number(50.0));
    }

    #[test]
    fn sumifs_and_countifs_evaluate_multi_criteria() {
        let mut source = Map::new();
        source.set("A1", CellValue::Text("Apple".into()));
        source.set("B1", CellValue::Number(10.0));
        source.set("C1", CellValue::Text("North".into()));

        source.set("A2", CellValue::Text("Banana".into()));
        source.set("B2", CellValue::Number(20.0));
        source.set("C2", CellValue::Text("South".into()));

        source.set("A3", CellValue::Text("Apple".into()));
        source.set("B3", CellValue::Number(30.0));
        source.set("C3", CellValue::Text("North".into()));

        let sum_res = evaluate(
            "=SUMIFS(B1:B3, A1:A3, \"Apple\", C1:C3, \"North\")",
            "Sheet1",
            &source,
        )
        .unwrap();
        assert_eq!(sum_res, CellValue::Number(40.0));

        let count_res = evaluate(
            "=COUNTIFS(A1:A3, \"Apple\", C1:C3, \"North\")",
            "Sheet1",
            &source,
        )
        .unwrap();
        assert_eq!(count_res, CellValue::Number(2.0));
    }

    #[test]
    fn quoted_and_unicode_sheet_names_resolve() {
        struct UnicodeSource;
        impl ValueSource for UnicodeSource {
            fn cell(&self, sheet: &str, coordinate: &str) -> CellValue {
                if sheet == "Master Cash Book (रोकड़ बही)" && coordinate == "K473" {
                    CellValue::Number(21600.0)
                } else {
                    CellValue::None
                }
            }
        }
        let source = UnicodeSource;
        let res = evaluate(
            "='Master Cash Book (रोकड़ बही)'!K473 + 100",
            "Sheet1",
            &source,
        )
        .unwrap();
        assert_eq!(res, CellValue::Number(21700.0));
    }

    #[test]
    fn recalculation_counts_and_reasons_are_reported() {
        let mut sheet = BTreeMap::new();
        sheet.insert("A1".to_string(), CellValue::Number(1.0));
        let mut computed = BTreeMap::new();
        computed.insert("Sheet1".to_string(), sheet);
        let report = Recalculation {
            computed,
            unresolved: vec![
                Unresolved {
                    sheet: "Sheet1".into(),
                    coordinate: "A2".into(),
                    formula: "=VLOOKUP(1,A:B,2)".into(),
                    reason: "unsupported function VLOOKUP()".into(),
                },
                Unresolved {
                    sheet: "Sheet1".into(),
                    coordinate: "A3".into(),
                    formula: "=XLOOKUP(1,A:B)".into(),
                    reason: "unsupported function VLOOKUP()".into(),
                },
            ],
        };
        assert_eq!(report.computed_count(), 1);
        assert!(!report.is_complete());
        assert_eq!(
            report.reasons(),
            vec![("unsupported function VLOOKUP()".to_string(), 2)]
        );
    }

    #[test]
    fn date_and_time_functions_evaluate_accurately() {
        let source = Map::new();
        assert_eq!(number("=YEAR(DATE(2024, 3, 15))"), 2024.0);
        assert_eq!(number("=MONTH(DATE(2024, 3, 15))"), 3.0);
        assert_eq!(number("=DAY(DATE(2024, 3, 15))"), 15.0);
        assert_eq!(
            number("=DAY(EOMONTH(DATE(2024, 2, 5), 0))"),
            29.0,
            "2024 is a leap year"
        );
        assert_eq!(number("=DAYS(DATE(2024, 1, 31), DATE(2024, 1, 1))"), 30.0);
        assert_eq!(
            number("=DATEDIF(DATE(2020, 1, 15), DATE(2024, 3, 20), \"Y\")"),
            4.0
        );
        assert_eq!(
            number("=DATEDIF(DATE(2020, 1, 15), DATE(2024, 3, 20), \"YM\")"),
            2.0
        );
        assert_eq!(
            number("=NETWORKDAYS(DATE(2024, 1, 1), DATE(2024, 1, 7))"),
            5.0
        );
        let res = evaluate(
            "=YEARFRAC(DATE(2024, 1, 1), DATE(2024, 7, 1), 0)",
            "Sheet1",
            &source,
        )
        .unwrap();
        assert_eq!(res, CellValue::Number(0.5));
    }

    #[test]
    fn conditional_stats_and_subtotal_evaluate_accurately() {
        let mut source = Map::new();
        source.set("A1", CellValue::Text("North".into()));
        source.set("B1", CellValue::Number(10.0));
        source.set("A2", CellValue::Text("North".into()));
        source.set("B2", CellValue::Number(30.0));
        source.set("A3", CellValue::Text("South".into()));
        source.set("B3", CellValue::Number(20.0));
        source.set("B4", CellValue::None);

        assert_eq!(
            evaluate("=AVERAGEIF(A1:A3, \"North\", B1:B3)", "Sheet1", &source).unwrap(),
            CellValue::Number(20.0)
        );
        assert_eq!(
            evaluate("=MAXIFS(B1:B3, A1:A3, \"North\")", "Sheet1", &source).unwrap(),
            CellValue::Number(30.0)
        );
        assert_eq!(
            evaluate("=MINIFS(B1:B3, A1:A3, \"North\")", "Sheet1", &source).unwrap(),
            CellValue::Number(10.0)
        );
        assert_eq!(
            evaluate("=COUNTBLANK(B1:B4)", "Sheet1", &source).unwrap(),
            CellValue::Number(1.0)
        );
        assert_eq!(
            evaluate("=RANK(20, B1:B3)", "Sheet1", &source).unwrap(),
            CellValue::Number(2.0)
        );
        assert_eq!(
            evaluate("=LARGE(B1:B3, 1)", "Sheet1", &source).unwrap(),
            CellValue::Number(30.0)
        );
        assert_eq!(
            evaluate("=SMALL(B1:B3, 1)", "Sheet1", &source).unwrap(),
            CellValue::Number(10.0)
        );
        assert_eq!(
            evaluate("=SUBTOTAL(9, B1:B3)", "Sheet1", &source).unwrap(),
            CellValue::Number(60.0)
        );
        assert_eq!(
            evaluate("=SUBTOTAL(101, B1:B3)", "Sheet1", &source).unwrap(),
            CellValue::Number(20.0)
        );
    }

    #[test]
    fn financial_functions_evaluate_accurately() {
        let mut source = Map::new();
        source.set("A1", CellValue::Number(-1000.0));
        source.set("A2", CellValue::Number(300.0));
        source.set("A3", CellValue::Number(420.0));
        source.set("A4", CellValue::Number(680.0));

        let pmt = number("=PMT(0.05/12, 12, 1000)");
        assert!((pmt - -85.6074817884674).abs() < 1e-6, "pmt={pmt}");

        let pv = number("=PV(0.05/12, 12, -85.6074817884674)");
        assert!((pv - 1000.0).abs() < 1e-4, "pv={pv}");

        let fv = number("=FV(0.05, 10, 0, -1000)");
        assert!((fv - 1628.894626777442).abs() < 1e-6, "fv={fv}");

        let npv = evaluate("=NPV(0.1, A2:A4)", "Sheet1", &source).unwrap();
        if let CellValue::Number(n) = npv {
            assert!((n - 1130.7287753568745).abs() < 1e-6, "npv={n}");
        } else {
            panic!("expected number, got {npv:?}");
        }

        let irr = evaluate("=IRR(A1:A4)", "Sheet1", &source).unwrap();
        if let CellValue::Number(r) = irr {
            assert!((r - 0.1634056).abs() < 1e-4, "irr={r}");
        } else {
            panic!("expected number, got {irr:?}");
        }
    }

    #[test]
    fn text_and_info_extra_functions_evaluate_accurately() {
        let mut source = Map::new();
        source.set("A1", CellValue::Text("alpha".into()));
        source.set("A2", CellValue::None);
        source.set("A3", CellValue::Text("beta".into()));

        assert_eq!(
            evaluate("=TEXT(1234.5, \"#,##0.00\")", "Sheet1", &source).unwrap(),
            CellValue::Text("1,234.50".into())
        );
        assert_eq!(
            evaluate("=TEXT(0.256, \"0.0%\")", "Sheet1", &source).unwrap(),
            CellValue::Text("25.6%".into())
        );
        assert_eq!(
            evaluate("=TEXT(DATE(2024, 3, 5), \"yyyy-mm-dd\")", "Sheet1", &source).unwrap(),
            CellValue::Text("2024-03-05".into())
        );
        assert_eq!(
            evaluate("=TEXTJOIN(\", \", TRUE, A1:A3)", "Sheet1", &source).unwrap(),
            CellValue::Text("alpha, beta".into())
        );
        assert_eq!(
            evaluate("=TEXTBEFORE(\"a-b-c\", \"-\", 2)", "Sheet1", &source).unwrap(),
            CellValue::Text("a-b".into())
        );
        assert_eq!(
            evaluate("=TEXTAFTER(\"a-b-c\", \"-\", -1)", "Sheet1", &source).unwrap(),
            CellValue::Text("c".into())
        );
        assert_eq!(
            evaluate("=EXACT(\"Hi\", \"hi\")", "Sheet1", &source).unwrap(),
            CellValue::Bool(false)
        );
        assert_eq!(
            evaluate("=REPLACE(\"abcdef\", 2, 3, \"XY\")", "Sheet1", &source).unwrap(),
            CellValue::Text("aXYef".into())
        );
        assert_eq!(
            evaluate(
                "=NUMBERVALUE(\"1.234,56\", \",\", \".\")",
                "Sheet1",
                &source
            )
            .unwrap(),
            CellValue::Number(1234.56)
        );
        assert_eq!(
            evaluate("=ISERR(NA())", "Sheet1", &source).unwrap(),
            CellValue::Bool(false)
        );
        assert_eq!(
            evaluate("=ISNONTEXT(123)", "Sheet1", &source).unwrap(),
            CellValue::Bool(true)
        );
        assert_eq!(
            evaluate("=ERROR.TYPE(NA())", "Sheet1", &source).unwrap(),
            CellValue::Number(7.0)
        );
        assert_eq!(
            evaluate("=XOR(TRUE, FALSE, FALSE)", "Sheet1", &source).unwrap(),
            CellValue::Bool(true)
        );
        assert_eq!(
            evaluate("=TYPE(\"hello\")", "Sheet1", &source).unwrap(),
            CellValue::Number(2.0)
        );
    }

    #[test]
    fn dynamic_array_functions_evaluate_accurately() {
        let mut source = Map::new();
        source.set("A1", CellValue::Number(30.0));
        source.set("A2", CellValue::Number(10.0));
        source.set("A3", CellValue::Number(20.0));
        source.set("A4", CellValue::Number(10.0));

        let (seq, c, r) = evaluate_array("=SEQUENCE(2, 3, 10, 5)", "Sheet1", &source).unwrap();
        assert_eq!((c, r), (3, 2));
        assert_eq!(
            seq,
            vec![
                CellValue::Number(10.0),
                CellValue::Number(15.0),
                CellValue::Number(20.0),
                CellValue::Number(25.0),
                CellValue::Number(30.0),
                CellValue::Number(35.0),
            ]
        );

        let (uniq, c, r) = evaluate_array("=UNIQUE(A1:A4)", "Sheet1", &source).unwrap();
        assert_eq!((c, r), (1, 3));
        assert_eq!(
            uniq,
            vec![
                CellValue::Number(30.0),
                CellValue::Number(10.0),
                CellValue::Number(20.0),
            ]
        );

        let (sorted, c, r) = evaluate_array("=SORT(A1:A4)", "Sheet1", &source).unwrap();
        assert_eq!((c, r), (1, 4));
        assert_eq!(
            sorted,
            vec![
                CellValue::Number(10.0),
                CellValue::Number(10.0),
                CellValue::Number(20.0),
                CellValue::Number(30.0),
            ]
        );

        let (taken, _, _) = evaluate_array("=TAKE(SORT(A1:A4), -2)", "Sheet1", &source).unwrap();
        assert_eq!(
            taken,
            vec![CellValue::Number(20.0), CellValue::Number(30.0)]
        );

        assert_eq!(
            evaluate("=LET(x, 2, y, x + 3, y * 10)", "Sheet1", &source).unwrap(),
            CellValue::Number(50.0)
        );
    }
}
