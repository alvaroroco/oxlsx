use crate::coords::{column_index_from_letters, column_letter_from_index};

const MAX_EXCEL_COL: i64 = 16_384; // XFD
const MAX_EXCEL_ROW: i64 = 1_048_576;

/// Shift relative A1 cell, column-range, and row-range references inside an
/// OOXML formula string by `(row_delta, col_delta)`.
///
/// Used when expanding Excel shared formulas (`<f t="shared" si="N"/>`) from
/// their recorded master cell to each follower cell. String literals (`"..."`),
/// quoted sheet names (`'...'!`), structured table references (`[...]`), error
/// literals (`#REF!`, `#N/A`, ...), function names (`LOG10(...)`), and numeric
/// literals (`1E2`) are left untouched. References that shift outside Excel's
/// `A1:XFD1048576` grid become `#REF!`.
pub(crate) fn translate_shared_formula(formula: &str, row_delta: i64, col_delta: i64) -> String {
    if row_delta == 0 && col_delta == 0 {
        return formula.to_string();
    }

    let bytes = formula.as_bytes();
    let len = bytes.len();
    let mut out = String::with_capacity(len + 8);
    let mut i = 0usize;

    while i < len {
        match bytes[i] {
            b'"' => {
                let start = i;
                i += 1;
                while i < len {
                    if bytes[i] == b'"' {
                        i += 1;
                        if i < len && bytes[i] == b'"' {
                            i += 1;
                            continue;
                        }
                        break;
                    }
                    i += 1;
                }
                out.push_str(&formula[start..i]);
            }
            b'\'' => {
                let start = i;
                i += 1;
                while i < len {
                    if bytes[i] == b'\'' {
                        i += 1;
                        if i < len && bytes[i] == b'\'' {
                            i += 1;
                            continue;
                        }
                        break;
                    }
                    i += 1;
                }
                if i < len && bytes[i] == b'!' {
                    i += 1;
                }
                out.push_str(&formula[start..i]);
            }
            b'[' => {
                let start = i;
                let mut depth = 0usize;
                while i < len {
                    if bytes[i] == b'[' {
                        depth += 1;
                    } else if bytes[i] == b']' {
                        depth = depth.saturating_sub(1);
                        if depth == 0 {
                            i += 1;
                            break;
                        }
                    }
                    i += 1;
                }
                out.push_str(&formula[start..i]);
            }
            b'#' => {
                let start = i;
                i += 1;
                while i < len
                    && (bytes[i].is_ascii_alphanumeric()
                        || matches!(bytes[i], b'/' | b'!' | b'?' | b'_'))
                {
                    i += 1;
                }
                out.push_str(&formula[start..i]);
            }
            _ => {
                let at_boundary = i == 0 || !is_ident_char(bytes[i - 1]);
                if at_boundary {
                    if let Some((next_i, shifted)) =
                        try_shift_cell_ref(formula, i, row_delta, col_delta)
                    {
                        out.push_str(&shifted);
                        i = next_i;
                        continue;
                    }
                    if let Some((next_i, shifted)) = try_shift_col_range(formula, i, col_delta) {
                        out.push_str(&shifted);
                        i = next_i;
                        continue;
                    }
                    if let Some((next_i, shifted)) = try_shift_row_range(formula, i, row_delta) {
                        out.push_str(&shifted);
                        i = next_i;
                        continue;
                    }
                }

                let ch = formula[i..].chars().next().expect("valid UTF-8 boundary");
                out.push(ch);
                i += ch.len_utf8();
            }
        }
    }

    out
}

fn is_ident_char(b: u8) -> bool {
    b.is_ascii_alphanumeric() || matches!(b, b'_' | b'.' | b'$')
}

fn is_ref_terminator(bytes: &[u8], end: usize) -> bool {
    if end >= bytes.len() {
        return true;
    }
    let next = bytes[end];
    next != b'(' && next != b'!' && !is_ident_char(next)
}

fn parse_col_part(formula: &str, start: usize) -> Option<(usize, bool, u32)> {
    let bytes = formula.as_bytes();
    let mut i = start;
    let abs = if i < bytes.len() && bytes[i] == b'$' {
        i += 1;
        true
    } else {
        false
    };
    let letters_start = i;
    while i < bytes.len() && bytes[i].is_ascii_alphabetic() && i - letters_start < 3 {
        i += 1;
    }
    if i == letters_start {
        return None;
    }
    if i < bytes.len() && bytes[i].is_ascii_alphabetic() {
        return None;
    }
    let col = column_index_from_letters(&formula[letters_start..i])?;
    if i64::from(col) > MAX_EXCEL_COL {
        return None;
    }
    Some((i, abs, col))
}

fn parse_row_part(formula: &str, start: usize) -> Option<(usize, bool, u32)> {
    let bytes = formula.as_bytes();
    let mut i = start;
    let abs = if i < bytes.len() && bytes[i] == b'$' {
        i += 1;
        true
    } else {
        false
    };
    let digits_start = i;
    if i >= bytes.len() || !matches!(bytes[i], b'1'..=b'9') {
        return None;
    }
    while i < bytes.len() && bytes[i].is_ascii_digit() {
        i += 1;
    }
    let row = formula[digits_start..i].parse::<u32>().ok()?;
    if i64::from(row) > MAX_EXCEL_ROW {
        return None;
    }
    Some((i, abs, row))
}

fn try_shift_cell_ref(
    formula: &str,
    start: usize,
    row_delta: i64,
    col_delta: i64,
) -> Option<(usize, String)> {
    let (after_col, abs_col, col) = parse_col_part(formula, start)?;
    let (end, abs_row, row) = parse_row_part(formula, after_col)?;
    if !is_ref_terminator(formula.as_bytes(), end) {
        return None;
    }

    let new_col = if abs_col {
        i64::from(col)
    } else {
        i64::from(col) + col_delta
    };
    let new_row = if abs_row {
        i64::from(row)
    } else {
        i64::from(row) + row_delta
    };

    if !(1..=MAX_EXCEL_COL).contains(&new_col) || !(1..=MAX_EXCEL_ROW).contains(&new_row) {
        return Some((end, "#REF!".to_string()));
    }

    let col_letters = column_letter_from_index(new_col as u32)?;
    let mut rendered = String::with_capacity(12);
    if abs_col {
        rendered.push('$');
    }
    rendered.push_str(&col_letters);
    if abs_row {
        rendered.push('$');
    }
    rendered.push_str(&new_row.to_string());
    Some((end, rendered))
}

fn try_shift_col_range(formula: &str, start: usize, col_delta: i64) -> Option<(usize, String)> {
    let bytes = formula.as_bytes();
    let (after_first, abs1, col1) = parse_col_part(formula, start)?;
    if after_first >= bytes.len() || bytes[after_first] != b':' {
        return None;
    }
    let (end, abs2, col2) = parse_col_part(formula, after_first + 1)?;
    if !is_ref_terminator(bytes, end) {
        return None;
    }

    let new_col1 = if abs1 {
        i64::from(col1)
    } else {
        i64::from(col1) + col_delta
    };
    let new_col2 = if abs2 {
        i64::from(col2)
    } else {
        i64::from(col2) + col_delta
    };

    if !(1..=MAX_EXCEL_COL).contains(&new_col1) || !(1..=MAX_EXCEL_COL).contains(&new_col2) {
        return Some((end, "#REF!".to_string()));
    }

    let c1 = column_letter_from_index(new_col1 as u32)?;
    let c2 = column_letter_from_index(new_col2 as u32)?;
    let mut rendered = String::with_capacity(10);
    if abs1 {
        rendered.push('$');
    }
    rendered.push_str(&c1);
    rendered.push(':');
    if abs2 {
        rendered.push('$');
    }
    rendered.push_str(&c2);
    Some((end, rendered))
}

fn try_shift_row_range(formula: &str, start: usize, row_delta: i64) -> Option<(usize, String)> {
    let bytes = formula.as_bytes();
    let (after_first, abs1, row1) = parse_row_part(formula, start)?;
    if after_first >= bytes.len() || bytes[after_first] != b':' {
        return None;
    }
    let (end, abs2, row2) = parse_row_part(formula, after_first + 1)?;
    if !is_ref_terminator(bytes, end) {
        return None;
    }

    let new_row1 = if abs1 {
        i64::from(row1)
    } else {
        i64::from(row1) + row_delta
    };
    let new_row2 = if abs2 {
        i64::from(row2)
    } else {
        i64::from(row2) + row_delta
    };

    if !(1..=MAX_EXCEL_ROW).contains(&new_row1) || !(1..=MAX_EXCEL_ROW).contains(&new_row2) {
        return Some((end, "#REF!".to_string()));
    }

    let mut rendered = String::with_capacity(16);
    if abs1 {
        rendered.push('$');
    }
    rendered.push_str(&new_row1.to_string());
    rendered.push(':');
    if abs2 {
        rendered.push('$');
    }
    rendered.push_str(&new_row2.to_string());
    Some((end, rendered))
}

#[cfg(test)]
mod tests {
    use super::translate_shared_formula;

    #[test]
    fn shifts_relative_and_preserves_absolute_refs() {
        assert_eq!(
            translate_shared_formula("A1+$B$1+$C1+D$1", 2, 1),
            "B3+$B$1+$C3+E$1"
        );
    }

    #[test]
    fn skips_strings_quoted_sheets_functions_scientific_numbers_and_tables() {
        assert_eq!(
            translate_shared_formula(
                r#"SUM(A1:B1)+LOG10(A1)+1E2+Table1[A1]+'My A1'!C1+Q1!D1&"A1""B1""#,
                1,
                0
            ),
            r#"SUM(A2:B2)+LOG10(A2)+1E2+Table1[A1]+'My A1'!C2+Q1!D2&"A1""B1""#
        );
    }

    #[test]
    fn shifts_column_and_row_ranges_and_handles_ref_overflow() {
        assert_eq!(
            translate_shared_formula("SUM(A:B)+SUM($1:2)", 1, 2),
            "SUM(C:D)+SUM($1:3)"
        );
        assert_eq!(translate_shared_formula("A1+B2", -1, 0), "#REF!+B1");
        assert_eq!(
            translate_shared_formula("A1+#DIV/0!", 0, -1),
            "#REF!+#DIV/0!"
        );
    }
}
