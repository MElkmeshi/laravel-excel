//! The readers `calamine` doesn't cover: PhpSpreadsheet's `Slk`, `Xml` (SpreadsheetML 2003),
//! `Gnumeric` and `Html` readers.

use std::collections::HashMap;
use std::io::Read;

use quick_xml::events::{BytesStart, Event};
use quick_xml::{Reader, XmlVersion};

use crate::coordinate::{Coordinate, string_from_column_index};
use crate::error::ExcelError;
use crate::reader::ReadSheet;
use crate::spreadsheet::Worksheet;
use crate::value::{Value, date_time_to_excel};

fn number(text: &str) -> Option<Value> {
    let text = text.trim();
    if let Ok(number) = text.parse::<i64>() {
        return Some(Value::Int(number));
    }
    text.parse::<f64>()
        .ok()
        .filter(|number| number.is_finite())
        .map(|number| {
            if number.fract() == 0.0 && number.abs() < 9.0e15 {
                Value::Int(number as i64)
            } else {
                Value::Float(number)
            }
        })
}

/// Converts an R1C1 formula, such as `R[-1]C*2` or `SUM(R1C1:R2C1)`, to A1 references relative
/// to the cell at `row`, `column`: what PhpSpreadsheet's `Slk` and `Xml` readers do.
pub(crate) fn r1c1_to_a1(formula: &str, row: u32, column: u32) -> String {
    let chars: Vec<char> = formula.chars().collect();
    let mut out = String::new();
    let mut i = 0;
    let mut quoted = false;
    // One `R...` or `C...` part: the absolute or relative index, and where it ends.
    let part = |start: usize, letter: char, base: u32| -> Option<(String, usize)> {
        if !chars.get(start)?.eq_ignore_ascii_case(&letter) {
            return None;
        }
        let mut j = start + 1;
        if chars.get(j) == Some(&'[') {
            let close = chars[j..].iter().position(|c| *c == ']')? + j;
            let offset: i64 = chars[j + 1..close].iter().collect::<String>().parse().ok()?;
            let index = i64::from(base) + offset;
            return (index >= 1).then(|| (index.to_string(), close + 1));
        }
        while j < chars.len() && chars[j].is_ascii_digit() {
            j += 1;
        }
        if j == start + 1 {
            return Some((base.to_string(), j));
        }
        let digits: String = chars[start + 1..j].iter().collect();
        Some((format!("${digits}"), j))
    };
    while i < chars.len() {
        let c = chars[i];
        if c == '"' {
            quoted = !quoted;
            out.push(c);
            i += 1;
            continue;
        }
        let boundary = i == 0 || !(chars[i - 1].is_ascii_alphanumeric() || chars[i - 1] == '_');
        if !quoted
            && boundary
            && let Some((row_text, after_row)) = part(i, 'R', row)
            && let Some((column_text, after_column)) = part(after_row, 'C', column)
            && !chars
                .get(after_column)
                .is_some_and(|c| c.is_ascii_alphabetic() || *c == '(')
        {
            let column_text = match column_text.strip_prefix('$') {
                Some(absolute) => format!("${}", string_from_column_index(absolute.parse().unwrap_or(1))),
                None => string_from_column_index(column_text.parse().unwrap_or(1)),
            };
            out.push_str(&column_text);
            out.push_str(&row_text);
            i = after_column;
            continue;
        }
        out.push(c);
        i += 1;
    }
    out
}

// ---------------------------------------------------------------------------------------------
// SYLK
// ---------------------------------------------------------------------------------------------

/// Splits a SYLK record on `;`, where `;;` is a literal semicolon.
fn sylk_fields(line: &str) -> Vec<String> {
    let mut fields = vec![String::new()];
    let mut chars = line.chars().peekable();
    while let Some(c) = chars.next() {
        if c == ';' {
            if chars.peek() == Some(&';') {
                chars.next();
                fields.last_mut().unwrap().push(';');
            } else {
                fields.push(String::new());
            }
        } else {
            fields.last_mut().unwrap().push(c);
        }
    }
    fields
}

/// PhpSpreadsheet's `Slk` reader: `C` records' values (`K`) and formulas (`E`, in R1C1).
pub(crate) fn slk(bytes: &[u8]) -> Result<ReadSheet, ExcelError> {
    let text = String::from_utf8_lossy(bytes);
    if !text.starts_with("ID;") {
        return Err(ExcelError::UnreadableFile(
            "The file is not a valid SYLK file.".to_owned(),
        ));
    }
    let mut worksheet = Worksheet::new("Worksheet");
    let mut formulas = HashMap::new();
    let (mut row, mut column) = (1u32, 1u32);
    for line in text.lines() {
        let fields = sylk_fields(line.trim_end_matches('\r'));
        if fields.first().map(String::as_str) != Some("C") && fields.first().map(String::as_str) != Some("F") {
            continue;
        }
        let mut value = None;
        let mut formula = None;
        for field in &fields[1..] {
            let Some(kind) = field.chars().next() else { continue };
            let rest = &field[kind.len_utf8()..];
            match kind {
                'Y' => row = rest.parse().unwrap_or(row),
                'X' => column = rest.parse().unwrap_or(column),
                'K' if fields[0] == "C" => {
                    value = Some(match rest.strip_prefix('"') {
                        Some(text) => Value::String(text.strip_suffix('"').unwrap_or(text).replace("\"\"", "\"")),
                        None => match rest {
                            "TRUE" => Value::Bool(true),
                            "FALSE" => Value::Bool(false),
                            _ if rest.starts_with('#') => Value::Error(rest.to_owned()),
                            _ => number(rest).unwrap_or_else(|| Value::String(rest.to_owned())),
                        },
                    });
                }
                'E' if fields[0] == "C" => formula = Some(r1c1_to_a1(rest, row, column)),
                _ => {}
            }
        }
        if fields[0] != "C" {
            continue;
        }
        let coordinate = Coordinate::new(column, row);
        if let Some(formula) = formula {
            formulas.insert((row, column), formula.clone());
            worksheet.set_value_at(coordinate, value.unwrap_or(Value::Formula(formula)));
        } else if let Some(value) = value {
            worksheet.set_value_at(coordinate, value);
        }
    }
    Ok(ReadSheet::from_parts(worksheet, formulas))
}

// ---------------------------------------------------------------------------------------------
// SpreadsheetML 2003 and Gnumeric
// ---------------------------------------------------------------------------------------------

/// A sheet being read: its values and its formulas.
type SheetParts = (Worksheet, HashMap<(u32, u32), String>);

fn local_name(name: &str) -> &str {
    name.rsplit(':').next().unwrap_or(name)
}

fn attr(element: &BytesStart<'_>, name: &str) -> Option<String> {
    element.attributes().flatten().find_map(|attribute| {
        let key: &str = attribute.key.as_ref();
        (local_name(key) == name)
            .then(|| {
                attribute
                    .normalized_value(XmlVersion::Implicit1_0)
                    .ok()
                    .map(|value| value.into_owned())
            })
            .flatten()
    })
}

/// An ISO date and time, such as `2024-03-05T14:07:09.000`, as an Excel serial number.
fn iso_date(text: &str) -> Option<f64> {
    use laravel::time::civil::{Date, Time};
    let (date, time) = text.split_once('T').unwrap_or((text, "00:00:00"));
    let mut date_parts = date.split('-');
    let date = Date::new(
        date_parts.next()?.parse().ok()?,
        date_parts.next()?.parse().ok()?,
        date_parts.next()?.parse().ok()?,
    )
    .ok()?;
    let mut time_parts = time.split(':');
    let hour: i8 = time_parts.next()?.parse().ok()?;
    let minute: i8 = time_parts.next().unwrap_or("0").parse().ok()?;
    let second: f64 = time_parts.next().unwrap_or("0").parse().ok()?;
    let time = Time::new(hour, minute, second.trunc() as i8, 0).ok()?;
    Some(date_time_to_excel(date.to_datetime(time)))
}

/// PhpSpreadsheet's `Xml` reader: each `<Worksheet>`'s `<Row>`/`<Cell>`/`<Data>`, with
/// `ss:Index` gaps and `ss:Formula` in R1C1.
pub(crate) fn spreadsheet_ml(bytes: &[u8]) -> Result<Vec<ReadSheet>, ExcelError> {
    let mut reader = Reader::from_reader(bytes);
    let mut buffer = Vec::new();
    let mut sheets = Vec::new();
    let mut current: Option<SheetParts> = None;
    let (mut row, mut column) = (0u32, 0u32);
    let mut cell_formula: Option<String> = None;
    let mut data_type: Option<String> = None;
    let mut text = String::new();
    loop {
        let event = reader
            .read_event_into(&mut buffer)
            .map_err(|error| ExcelError::UnreadableFile(error.to_string()))?;
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let empty = matches!(event, Event::Empty(_));
                match local_name(element.name().as_ref()) {
                    "Worksheet" => {
                        let name = attr(element, "Name").unwrap_or_else(|| format!("Sheet{}", sheets.len() + 1));
                        current = Some((Worksheet::new(name), HashMap::new()));
                        row = 0;
                    }
                    "Row" => {
                        row = attr(element, "Index")
                            .and_then(|index| index.parse().ok())
                            .unwrap_or(row + 1);
                        column = 0;
                    }
                    "Cell" => {
                        column = attr(element, "Index")
                            .and_then(|index| index.parse().ok())
                            .unwrap_or(column + 1);
                        cell_formula = attr(element, "Formula");
                        if empty && let (Some((_, formulas)), Some(formula)) = (current.as_mut(), cell_formula.take()) {
                            let formula = r1c1_to_a1(formula.trim_start_matches('='), row, column);
                            formulas.insert((row, column), formula);
                        }
                    }
                    "Data" => {
                        data_type = Some(attr(element, "Type").unwrap_or_else(|| "String".to_owned()));
                        text.clear();
                    }
                    _ => {}
                }
            }
            Event::Text(ref content) if data_type.is_some() => {
                text.push_str(&content.xml_content(XmlVersion::Implicit1_0))
            }
            Event::GeneralRef(ref reference) if data_type.is_some() => {
                text.push_str(&crate::html::decode_entities(&format!("&{};", &**reference)));
            }
            Event::End(ref element) => match local_name(element.name().as_ref()) {
                "Data" => {
                    let value = match data_type.take().as_deref() {
                        Some("Number") => number(&text).unwrap_or(Value::Null),
                        Some("Boolean") => Value::Bool(text.trim() == "1"),
                        Some("DateTime") => iso_date(text.trim()).map_or(Value::Null, Value::Float),
                        Some("Error") => Value::Error(text.clone()),
                        _ => Value::String(text.clone()),
                    };
                    if let Some((worksheet, _)) = current.as_mut() {
                        worksheet.set_value_at(Coordinate::new(column, row), value);
                    }
                }
                "Cell" => {
                    if let (Some((worksheet, formulas)), Some(formula)) = (current.as_mut(), cell_formula.take()) {
                        let formula = r1c1_to_a1(formula.trim_start_matches('='), row, column);
                        let coordinate = Coordinate::new(column, row);
                        if !worksheet.cell_exists(coordinate) {
                            worksheet.set_value_at(coordinate, Value::Formula(formula.clone()));
                        }
                        formulas.insert((row, column), formula);
                    }
                }
                "Worksheet" => {
                    if let Some((worksheet, formulas)) = current.take() {
                        sheets.push(ReadSheet::from_parts(worksheet, formulas));
                    }
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }
    if sheets.is_empty() {
        return Err(ExcelError::UnreadableFile(
            "The file is not a valid SpreadsheetML file.".to_owned(),
        ));
    }
    Ok(sheets)
}

/// PhpSpreadsheet's `Gnumeric` reader: the gzipped XML's `<gnm:Sheet>`s and their `<gnm:Cell>`s
/// (`Row`/`Col` from 0, `ValueType`, expressions starting with `=`, shared `ExprID` formulas).
pub(crate) fn gnumeric(bytes: &[u8]) -> Result<Vec<ReadSheet>, ExcelError> {
    let mut xml = Vec::new();
    if bytes.starts_with(&[0x1F, 0x8B]) {
        flate2::read::GzDecoder::new(bytes)
            .read_to_end(&mut xml)
            .map_err(|error| ExcelError::UnreadableFile(error.to_string()))?;
    } else {
        xml = bytes.to_vec();
    }
    let mut reader = Reader::from_reader(xml.as_slice());
    let mut buffer = Vec::new();
    let mut sheets = Vec::new();
    let mut current: Option<SheetParts> = None;
    let mut in_name = false;
    let mut cell: Option<(u32, u32, Option<String>, Option<String>)> = None;
    let mut shared: HashMap<String, (String, u32, u32)> = HashMap::new();
    let mut text = String::new();
    loop {
        let event = reader
            .read_event_into(&mut buffer)
            .map_err(|error| ExcelError::UnreadableFile(error.to_string()))?;
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let empty = matches!(event, Event::Empty(_));
                match local_name(element.name().as_ref()) {
                    "Sheet" => current = Some((Worksheet::new(format!("Sheet{}", sheets.len() + 1)), HashMap::new())),
                    "Name" if current.is_some() && cell.is_none() => {
                        in_name = true;
                        text.clear();
                    }
                    "Cell" => {
                        let row = attr(element, "Row")
                            .and_then(|row| row.parse::<u32>().ok())
                            .unwrap_or(0)
                            + 1;
                        let column = attr(element, "Col")
                            .and_then(|col| col.parse::<u32>().ok())
                            .unwrap_or(0)
                            + 1;
                        cell = Some((row, column, attr(element, "ValueType"), attr(element, "ExprID")));
                        text.clear();
                        if empty {
                            finish_gnumeric_cell(&mut current, &mut cell, &mut shared, &text);
                        }
                    }
                    _ => {}
                }
            }
            Event::Text(ref content) if in_name || cell.is_some() => {
                text.push_str(&content.xml_content(XmlVersion::Implicit1_0));
            }
            Event::GeneralRef(ref reference) if in_name || cell.is_some() => {
                text.push_str(&crate::html::decode_entities(&format!("&{};", &**reference)));
            }
            Event::End(ref element) => match local_name(element.name().as_ref()) {
                "Name" if in_name => {
                    in_name = false;
                    if let Some((worksheet, _)) = current.as_mut() {
                        worksheet.set_title(text.clone());
                    }
                }
                "Cell" => finish_gnumeric_cell(&mut current, &mut cell, &mut shared, &text),
                "Sheet" => {
                    if let Some((worksheet, formulas)) = current.take() {
                        sheets.push(ReadSheet::from_parts(worksheet, formulas));
                    }
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }
    if sheets.is_empty() {
        return Err(ExcelError::UnreadableFile(
            "The file is not a valid Gnumeric file.".to_owned(),
        ));
    }
    Ok(sheets)
}

type GnumericCell = Option<(u32, u32, Option<String>, Option<String>)>;

fn finish_gnumeric_cell(
    current: &mut Option<SheetParts>,
    cell: &mut GnumericCell,
    shared: &mut HashMap<String, (String, u32, u32)>,
    text: &str,
) {
    let (Some((worksheet, formulas)), Some((row, column, value_type, expression))) = (current.as_mut(), cell.take())
    else {
        return;
    };
    let coordinate = Coordinate::new(column, row);
    let formula = match (&value_type, text.strip_prefix('=')) {
        (None, Some(formula)) => {
            if let Some(id) = &expression {
                shared.insert(id.clone(), (formula.to_owned(), row, column));
            }
            Some(formula.to_owned())
        }
        (None, None) if text.is_empty() => {
            expression
                .as_ref()
                .and_then(|id| shared.get(id))
                .map(|(formula, origin_row, origin_column)| {
                    shift_references(
                        formula,
                        i64::from(row) - i64::from(*origin_row),
                        i64::from(column) - i64::from(*origin_column),
                    )
                })
        }
        _ => None,
    };
    if let Some(formula) = formula {
        formulas.insert((row, column), formula.clone());
        worksheet.set_value_at(coordinate, Value::Formula(formula));
        return;
    }
    let value = match value_type.as_deref() {
        Some("10") => Value::Null,
        Some("20") => Value::Bool(text.eq_ignore_ascii_case("TRUE")),
        Some("30" | "40") => number(text).unwrap_or(Value::Null),
        Some("50") => Value::Error(text.to_owned()),
        _ => Value::String(text.to_owned()),
    };
    worksheet.set_value_at(coordinate, value);
}

/// Moves a formula's relative A1 references by `rows` and `columns`, as a shared formula is
/// adjusted for each cell that uses it.
fn shift_references(formula: &str, rows: i64, columns: i64) -> String {
    use crate::coordinate::column_index_from_string;
    let chars: Vec<char> = formula.chars().collect();
    let mut out = String::new();
    let mut i = 0;
    let mut quoted = false;
    while i < chars.len() {
        let c = chars[i];
        if c == '"' {
            quoted = !quoted;
        }
        let boundary = i == 0 || !(chars[i - 1].is_ascii_alphanumeric() || chars[i - 1] == '_');
        if !quoted && boundary && (c == '$' || c.is_ascii_alphabetic()) {
            let mut j = i;
            let column_absolute = chars[j] == '$';
            if column_absolute {
                j += 1;
            }
            let letters_start = j;
            while j < chars.len() && chars[j].is_ascii_alphabetic() {
                j += 1;
            }
            let letters: String = chars[letters_start..j].iter().collect();
            let row_absolute = chars.get(j) == Some(&'$');
            if row_absolute {
                j += 1;
            }
            let digits_start = j;
            while j < chars.len() && chars[j].is_ascii_digit() {
                j += 1;
            }
            let digits: String = chars[digits_start..j].iter().collect();
            let is_reference = !letters.is_empty()
                && letters.len() <= 3
                && !digits.is_empty()
                && !chars.get(j).is_some_and(|c| c.is_ascii_alphanumeric() || *c == '(');
            if is_reference && let Ok(column) = column_index_from_string(&letters) {
                let column = if column_absolute {
                    i64::from(column)
                } else {
                    i64::from(column) + columns
                };
                let row: i64 = digits.parse().unwrap_or(1);
                let row = if row_absolute { row } else { row + rows };
                if column >= 1 && row >= 1 {
                    if column_absolute {
                        out.push('$');
                    }
                    out.push_str(&string_from_column_index(column as u32));
                    if row_absolute {
                        out.push('$');
                    }
                    out.push_str(&row.to_string());
                    i = j;
                    continue;
                }
            }
            let word: String = chars[i..j.max(i + 1)].iter().collect();
            out.push_str(&word);
            i = j.max(i + 1);
            continue;
        }
        out.push(c);
        i += 1;
    }
    out
}

// ---------------------------------------------------------------------------------------------
// HTML
// ---------------------------------------------------------------------------------------------

/// PhpSpreadsheet's `Html` reader: the tables' rows as one sheet, values through the default
/// binder.
pub(crate) fn html(bytes: &[u8]) -> ReadSheet {
    let mut worksheet = Worksheet::new("Worksheet");
    crate::html::load(&String::from_utf8_lossy(bytes), &mut worksheet);
    ReadSheet::from_parts(worksheet, HashMap::new())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn r1c1_becomes_a1() {
        assert_eq!(r1c1_to_a1("RC[-1]*2", 3, 2), "A3*2");
        assert_eq!(r1c1_to_a1("SUM(R1C1:R[-1]C)", 4, 1), "SUM($A$1:A3)");
        assert_eq!(r1c1_to_a1("\"RC\"&R2C3", 1, 1), "\"RC\"&$C$2");
    }

    #[test]
    fn reads_sylk() {
        let sheet =
            slk(b"ID;PWXL\r\nC;Y1;X1;K\"Name\"\r\nC;X2;K12\r\nC;Y2;X1;K\"a;;b\"\r\nC;X2;K24;ER[-1]C*2\r\nE\r\n")
                .unwrap();
        assert_eq!(sheet.value(Coordinate::new(1, 1), false), Value::from("Name"));
        assert_eq!(sheet.value(Coordinate::new(2, 1), false), Value::Int(12));
        assert_eq!(sheet.value(Coordinate::new(1, 2), false), Value::from("a;b"));
        assert_eq!(sheet.value(Coordinate::new(2, 2), false), Value::from("=B1*2"));
        assert_eq!(sheet.value(Coordinate::new(2, 2), true), Value::Int(24));
    }

    #[test]
    fn reads_spreadsheet_ml() {
        let xml = br#"<?xml version="1.0"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Worksheet ss:Name="People"><Table>
  <Row><Cell><Data ss:Type="String">Name</Data></Cell><Cell><Data ss:Type="Number">1.5</Data></Cell></Row>
  <Row ss:Index="3"><Cell ss:Index="2" ss:Formula="=R[-2]C*2"><Data ss:Type="Number">3</Data></Cell>
   <Cell><Data ss:Type="Boolean">1</Data></Cell><Cell><Data ss:Type="DateTime">2024-03-05T00:00:00.000</Data></Cell></Row>
 </Table></Worksheet>
</Workbook>"#;
        let sheets = spreadsheet_ml(xml).unwrap();
        let sheet = &sheets[0];
        assert_eq!(sheet.name(), "People");
        assert_eq!(sheet.value(Coordinate::new(2, 1), false), Value::Float(1.5));
        assert_eq!(sheet.value(Coordinate::new(2, 3), false), Value::from("=B1*2"));
        assert_eq!(sheet.value(Coordinate::new(2, 3), true), Value::Int(3));
        assert_eq!(sheet.value(Coordinate::new(3, 3), false), Value::Bool(true));
        assert_eq!(sheet.value(Coordinate::new(4, 3), false), Value::Float(45356.0));
    }

    #[test]
    fn reads_gnumeric() {
        use std::io::Write;
        let xml = br#"<?xml version="1.0"?>
<gnm:Workbook xmlns:gnm="http://www.gnumeric.org/v10.dtd"><gnm:Sheets><gnm:Sheet>
 <gnm:Name>Data</gnm:Name><gnm:Cells>
  <gnm:Cell Row="0" Col="0" ValueType="60">Name</gnm:Cell>
  <gnm:Cell Row="0" Col="1" ValueType="40">2.5</gnm:Cell>
  <gnm:Cell Row="1" Col="1" ExprID="1">=B1*2</gnm:Cell>
  <gnm:Cell Row="2" Col="1" ExprID="1"/>
  <gnm:Cell Row="1" Col="0" ValueType="20">TRUE</gnm:Cell>
 </gnm:Cells></gnm:Sheet></gnm:Sheets></gnm:Workbook>"#;
        let mut encoder = flate2::write::GzEncoder::new(Vec::new(), flate2::Compression::default());
        encoder.write_all(xml).unwrap();
        let sheets = gnumeric(&encoder.finish().unwrap()).unwrap();
        let sheet = &sheets[0];
        assert_eq!(sheet.name(), "Data");
        assert_eq!(sheet.value(Coordinate::new(1, 1), false), Value::from("Name"));
        assert_eq!(sheet.value(Coordinate::new(2, 1), false), Value::Float(2.5));
        assert_eq!(sheet.value(Coordinate::new(2, 2), false), Value::from("=B1*2"));
        assert_eq!(sheet.value(Coordinate::new(2, 3), false), Value::from("=B2*2"));
        assert_eq!(sheet.value(Coordinate::new(1, 2), false), Value::Bool(true));
        assert_eq!(shift_references("SUM($A$1:B2)+C3", 1, 1), "SUM($A$1:C3)+D4");
    }
}
