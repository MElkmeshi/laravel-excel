//! Writes a workbook to a file format: PhpSpreadsheet's writers.
//!
//! XLSX is written by `rust_xlsxwriter`, ODS by `spreadsheet-ods`, and CSV by this crate, with
//! the settings of PhpSpreadsheet's CSV writer.

use std::collections::BTreeMap;

use rust_xlsxwriter::{
    Color, DocProperties, FilterCondition, FilterCriteria, Format, FormatAlign, FormatBorder, FormatUnderline, Formula,
    Image, Note, Url, Workbook, Worksheet as XlsxWorksheet,
};

use crate::config::CsvExportSettings;
use crate::coordinate::{CellRange, Coordinate};
use crate::error::ExcelError;
use crate::excel::Type;
use crate::spreadsheet::{Spreadsheet, Worksheet};
use crate::style::{BorderStyle, Horizontal, Style, Vertical, rgb};
use crate::value::{Value, format_float};

fn write_error(error: impl std::fmt::Display) -> ExcelError {
    ExcelError::Write(error.to_string())
}

/// Writes the workbook as `kind`.
pub(crate) fn write(
    spreadsheet: &Spreadsheet,
    kind: Type,
    csv: &CsvExportSettings,
    pre_calculate_formulas: bool,
) -> Result<Vec<u8>, ExcelError> {
    if pre_calculate_formulas {
        return Err(ExcelError::UnsupportedType(
            "pre-calculated formulas (WithPreCalculateFormulas / pre_calculate_formulas)".to_owned(),
            "writing",
        ));
    }
    match kind {
        Type::Xlsx => xlsx(spreadsheet),
        Type::Csv | Type::Tsv => Ok(self::csv(spreadsheet, csv)),
        Type::Ods => ods(spreadsheet),
        Type::Html => Ok(crate::html_writer::html(spreadsheet)?.into_bytes()),
        Type::Dompdf | Type::Mpdf | Type::Tcpdf => crate::html_writer::pdf(spreadsheet),
        other => Err(ExcelError::UnsupportedType(other.to_string(), "writing")),
    }
}

// ---------------------------------------------------------------------------------------------
// CSV
// ---------------------------------------------------------------------------------------------

/// PhpSpreadsheet's CSV writer: the first sheet, every value as its text.
pub(crate) fn csv(spreadsheet: &Spreadsheet, settings: &CsvExportSettings) -> Vec<u8> {
    let mut settings = settings.clone();
    if settings.excel_compatibility {
        settings.use_bom = true;
        settings.include_separator_line = true;
        settings.enclosure = "\"".to_owned();
        settings.delimiter = ";".to_owned();
        settings.line_ending = "\r\n".to_owned();
    }

    let mut text = String::new();
    if settings.include_separator_line {
        text.push_str("sep=");
        text.push_str(&settings.delimiter);
        text.push_str(&settings.line_ending);
    }

    if let Some(sheet) = spreadsheet.sheet(0)
        && sheet.cells().next().is_some()
    {
        for (_, values) in sheet.rows(
            1,
            Some(sheet.highest_data_row()),
            Some(sheet.highest_data_column_index()),
        ) {
            let line: Vec<String> = values
                .iter()
                .map(|value| enclose(&value.to_text(), &settings))
                .collect();
            text.push_str(&line.join(&settings.delimiter));
            text.push_str(&settings.line_ending);
        }
    }

    let mut bytes = Vec::new();
    let encoding = settings.output_encoding.trim();
    if encoding.is_empty() || encoding.eq_ignore_ascii_case("utf-8") || encoding.eq_ignore_ascii_case("utf8") {
        if settings.use_bom {
            bytes.extend_from_slice(b"\xEF\xBB\xBF");
        }
        bytes.extend_from_slice(text.as_bytes());
        return bytes;
    }
    match encoding_rs::Encoding::for_label(encoding.as_bytes()) {
        Some(encoding) => {
            let (encoded, _, _) = encoding.encode(&text);
            bytes.extend_from_slice(&encoded);
        }
        None => bytes.extend_from_slice(text.as_bytes()),
    }
    bytes
}

/// Encloses a field like PhpSpreadsheet's CSV writer: always when the enclosure is set, and only
/// when needed when it's empty.
fn enclose(field: &str, settings: &CsvExportSettings) -> String {
    let enclosure = &settings.enclosure;
    if enclosure.is_empty() {
        return field.to_owned();
    }
    format!(
        "{enclosure}{}{enclosure}",
        field.replace(enclosure.as_str(), &enclosure.repeat(2))
    )
}

// ---------------------------------------------------------------------------------------------
// XLSX
// ---------------------------------------------------------------------------------------------

fn xlsx_color(color: &str) -> Option<Color> {
    rgb(color).map(Color::RGB)
}

fn border(style: BorderStyle) -> FormatBorder {
    match style {
        BorderStyle::None => FormatBorder::None,
        BorderStyle::Thin => FormatBorder::Thin,
        BorderStyle::Medium => FormatBorder::Medium,
        BorderStyle::Thick => FormatBorder::Thick,
        BorderStyle::Dashed => FormatBorder::Dashed,
        BorderStyle::Dotted => FormatBorder::Dotted,
        BorderStyle::Double => FormatBorder::Double,
        BorderStyle::Hair => FormatBorder::Hair,
        BorderStyle::MediumDashed => FormatBorder::MediumDashed,
        BorderStyle::DashDot => FormatBorder::DashDot,
        BorderStyle::MediumDashDot => FormatBorder::MediumDashDot,
        BorderStyle::DashDotDot => FormatBorder::DashDotDot,
        BorderStyle::MediumDashDotDot => FormatBorder::MediumDashDotDot,
        BorderStyle::SlantDashDot => FormatBorder::SlantDashDot,
    }
}

fn format(style: &Style) -> Format {
    let mut format = Format::new();
    let font = &style.font;
    if font.bold == Some(true) {
        format = format.set_bold();
    }
    if font.italic == Some(true) {
        format = format.set_italic();
    }
    if font.underline == Some(true) {
        format = format.set_underline(FormatUnderline::Single);
    }
    if font.strikethrough == Some(true) {
        format = format.set_font_strikethrough();
    }
    if let Some(size) = font.size {
        format = format.set_font_size(size);
    }
    if let Some(name) = &font.name {
        format = format.set_font_name(name);
    }
    if let Some(color) = font.color.as_deref().and_then(xlsx_color) {
        format = format.set_font_color(color);
    }
    if let Some(color) = style.fill.as_deref().and_then(xlsx_color) {
        format = format.set_background_color(color);
    }
    if let Some(number_format) = &style.number_format {
        format = format.set_num_format(number_format);
    }
    let alignment = &style.alignment;
    if let Some(horizontal) = alignment.horizontal {
        format = format.set_align(match horizontal {
            Horizontal::General => FormatAlign::General,
            Horizontal::Left => FormatAlign::Left,
            Horizontal::Right => FormatAlign::Right,
            Horizontal::Center => FormatAlign::Center,
            Horizontal::CenterContinuous => FormatAlign::CenterAcross,
            Horizontal::Justify => FormatAlign::Justify,
            Horizontal::Fill => FormatAlign::Fill,
            Horizontal::Distributed => FormatAlign::Distributed,
        });
    }
    if let Some(vertical) = alignment.vertical {
        format = format.set_align(match vertical {
            Vertical::Bottom => FormatAlign::Bottom,
            Vertical::Top => FormatAlign::Top,
            Vertical::Center => FormatAlign::VerticalCenter,
            Vertical::Justify => FormatAlign::VerticalJustify,
            Vertical::Distributed => FormatAlign::VerticalDistributed,
        });
    }
    if alignment.wrap_text == Some(true) {
        format = format.set_text_wrap();
    }
    if let Some(indent) = alignment.indent {
        format = format.set_indent(indent);
    }
    if let Some(rotation) = alignment.text_rotation {
        format = format.set_rotation(rotation);
    }
    let borders = &style.borders;
    if let Some(top) = &borders.top {
        format = format.set_border_top(border(top.style));
        if let Some(color) = top.color.as_deref().and_then(xlsx_color) {
            format = format.set_border_top_color(color);
        }
    }
    if let Some(bottom) = &borders.bottom {
        format = format.set_border_bottom(border(bottom.style));
        if let Some(color) = bottom.color.as_deref().and_then(xlsx_color) {
            format = format.set_border_bottom_color(color);
        }
    }
    if let Some(left) = &borders.left {
        format = format.set_border_left(border(left.style));
        if let Some(color) = left.color.as_deref().and_then(xlsx_color) {
            format = format.set_border_left_color(color);
        }
    }
    if let Some(right) = &borders.right {
        format = format.set_border_right(border(right.style));
        if let Some(color) = right.color.as_deref().and_then(xlsx_color) {
            format = format.set_border_right_color(color);
        }
    }
    format
}

fn zero(coordinate: Coordinate) -> (u32, u16) {
    (coordinate.row - 1, (coordinate.column - 1) as u16)
}

fn range_bounds(range: &str, sheet: &Worksheet) -> Result<(u32, u16, u32, u16), ExcelError> {
    let (start, end) = match CellRange::parse(range)? {
        CellRange::Cells(start, end) => (start, end),
        CellRange::Columns(first, last) => (Coordinate::new(first, 1), Coordinate::new(last, sheet.highest_row())),
        CellRange::Rows(first, last) => (
            Coordinate::new(1, first),
            Coordinate::new(sheet.highest_column_index(), last),
        ),
    };
    let (first_row, first_col) = zero(start);
    let (last_row, last_col) = zero(end);
    Ok((first_row, first_col, last_row, last_col))
}

/// An estimate of the width of a column's widest value in pixels, for auto-sized columns, as
/// PhpSpreadsheet's approximate auto-size estimates it from the text's length.
fn autosize_width(sheet: &Worksheet, column: u32) -> u32 {
    let longest = sheet
        .cells()
        .filter(|(coordinate, _)| coordinate.column == column)
        .map(|(_, cell)| {
            let text = match &cell.value {
                Value::Float(value) => format_float(*value),
                other => other.to_text(),
            };
            let bold = cell.style.font.bold == Some(true);
            let size = cell.style.font.size.unwrap_or(11.0);
            let chars = text.lines().map(|line| line.chars().count()).max().unwrap_or(0) as f64;
            let factor = size / 11.0 * if bold { 1.1 } else { 1.0 };
            (chars * 7.0 * factor) as u32
        })
        .max()
        .unwrap_or(0);
    longest + 10
}

fn xlsx(spreadsheet: &Spreadsheet) -> Result<Vec<u8>, ExcelError> {
    let mut workbook = Workbook::new();
    let properties = &spreadsheet.properties;
    let mut doc = DocProperties::new();
    if let Some(title) = &properties.title {
        doc = doc.set_title(title);
    }
    if let Some(subject) = &properties.subject {
        doc = doc.set_subject(subject);
    }
    if let Some(creator) = &properties.creator {
        doc = doc.set_author(creator);
    }
    if let Some(manager) = &properties.manager {
        doc = doc.set_manager(manager);
    }
    if let Some(company) = &properties.company {
        doc = doc.set_company(company);
    }
    if let Some(category) = &properties.category {
        doc = doc.set_category(category);
    }
    if let Some(keywords) = &properties.keywords {
        doc = doc.set_keywords(keywords);
    }
    if let Some(description) = &properties.description {
        doc = doc.set_comment(description);
    }
    workbook.set_properties(&doc);

    let default_style = &spreadsheet.default_style;
    for (index, sheet) in spreadsheet.sheets().iter().enumerate() {
        let worksheet = workbook.add_worksheet();
        worksheet.set_name(sheet.title()).map_err(write_error)?;
        if index == 0 {
            worksheet.set_active(true);
        }
        write_xlsx_sheet(worksheet, sheet, default_style)?;
    }
    if spreadsheet.sheet_count() == 0 {
        return Err(ExcelError::NoSheetsFound);
    }
    let bytes = workbook.save_to_buffer().map_err(write_error)?;
    let collapsed: Vec<(usize, Vec<u32>)> = spreadsheet
        .sheets()
        .iter()
        .enumerate()
        .map(|(index, sheet)| {
            let columns = sheet
                .column_dimensions()
                .iter()
                .filter(|(_, dimension)| dimension.collapsed)
                .map(|(column, _)| *column)
                .collect::<Vec<_>>();
            (index, columns)
        })
        .filter(|(_, columns)| !columns.is_empty())
        .collect();
    if collapsed.is_empty() {
        return Ok(bytes);
    }
    mark_collapsed(&bytes, &collapsed)
}

/// Adds `collapsed="1"` to the `<col>` elements of collapsed columns: PhpSpreadsheet's
/// `setCollapsed(true)`, which `rust_xlsxwriter` only writes next to an outline group.
fn mark_collapsed(bytes: &[u8], collapsed: &[(usize, Vec<u32>)]) -> Result<Vec<u8>, ExcelError> {
    use std::io::{Read, Write};

    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).map_err(write_error)?;
    let mut output = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    for index in 0..archive.len() {
        let mut file = archive.by_index(index).map_err(write_error)?;
        let name = file.name().map_err(write_error)?.into_owned();
        let mut content = Vec::new();
        file.read_to_end(&mut content).map_err(write_error)?;
        if let Some((_, columns)) = collapsed
            .iter()
            .find(|(sheet, _)| name == format!("xl/worksheets/sheet{}.xml", sheet + 1))
        {
            let mut xml = String::from_utf8(content).map_err(write_error)?;
            let mut search = 0;
            while let Some(found) = xml[search..].find("<col ") {
                let start = search + found;
                let end = start + xml[start..].find('>').unwrap_or(0);
                let element = &xml[start..end];
                let number = |name: &str| -> Option<u32> {
                    let at = element.find(&format!(" {name}=\""))? + name.len() + 3;
                    element[at..].split('"').next()?.parse().ok()
                };
                if let (Some(min), Some(max)) = (number("min"), number("max"))
                    && columns.iter().any(|column| (min..=max).contains(column))
                    && !element.contains("collapsed=")
                {
                    xml.insert_str(start + 5, "collapsed=\"1\" ");
                }
                search = end.max(start + 1);
            }
            content = xml.into_bytes();
        }
        output.start_file(name, options).map_err(write_error)?;
        output.write_all(&content).map_err(write_error)?;
    }
    Ok(output.finish().map_err(write_error)?.into_inner())
}

fn write_xlsx_sheet(worksheet: &mut XlsxWorksheet, sheet: &Worksheet, default_style: &Style) -> Result<(), ExcelError> {
    if !default_style.is_empty() {
        worksheet
            .set_column_range_format(0, 16_383, &format(default_style))
            .map_err(write_error)?;
    }
    for (column, style) in sheet.column_styles() {
        let style = default_style.merged(style);
        worksheet
            .set_column_format((column - 1) as u16, &format(&style))
            .map_err(write_error)?;
    }
    for (row, style) in sheet.row_styles() {
        let style = default_style.merged(style);
        worksheet
            .set_row_format(row - 1, &format(&style))
            .map_err(write_error)?;
    }

    let mut formats: BTreeMap<String, Format> = BTreeMap::new();
    for (coordinate, cell) in sheet.cells() {
        let style = default_style.merged(&sheet.effective_style(coordinate));
        let key = serde_json::to_string(&style).unwrap_or_default();
        let format = formats.entry(key).or_insert_with(|| format(&style)).clone();
        let (row, column) = zero(coordinate);
        match &cell.value {
            Value::Null => {
                if !style.is_empty() {
                    worksheet.write_blank(row, column, &format).map_err(write_error)?;
                }
            }
            Value::Bool(value) => {
                worksheet
                    .write_boolean_with_format(row, column, *value, &format)
                    .map_err(write_error)?;
            }
            Value::Int(value) => {
                worksheet
                    .write_number_with_format(row, column, *value as f64, &format)
                    .map_err(write_error)?;
            }
            Value::Float(value) => {
                worksheet
                    .write_number_with_format(row, column, *value, &format)
                    .map_err(write_error)?;
            }
            Value::String(value) => match sheet.rich_text(coordinate) {
                Some(runs) if runs.iter().any(|run| !run.text.is_empty()) => {
                    let formats: Vec<Format> = runs.iter().map(|run| run_format(&style, run)).collect();
                    let segments: Vec<(&Format, &str)> = runs
                        .iter()
                        .zip(&formats)
                        .filter(|(run, _)| !run.text.is_empty())
                        .map(|(run, format)| (format, run.text.as_str()))
                        .collect();
                    worksheet
                        .write_rich_string_with_format(row, column, &segments, &format)
                        .map_err(write_error)?;
                }
                _ => {
                    worksheet
                        .write_string_with_format(row, column, value, &format)
                        .map_err(write_error)?;
                }
            },
            Value::Array(_) => {
                worksheet
                    .write_string_with_format(row, column, cell.value.to_text(), &format)
                    .map_err(write_error)?;
            }
            Value::Formula(formula) => {
                worksheet
                    .write_formula_with_format(row, column, Formula::new(format!("={formula}")), &format)
                    .map_err(write_error)?;
            }
            Value::Error(error) => {
                worksheet
                    .write_formula_with_format(row, column, Formula::new(format!("={error}")), &format)
                    .map_err(write_error)?;
            }
        }
    }

    for (reference, link) in sheet.hyperlinks() {
        let coordinate = Coordinate::parse(reference)?;
        let style = default_style.merged(&sheet.effective_style(coordinate));
        let (row, column) = zero(coordinate);
        let text = sheet.value_at(coordinate).to_text();
        let text = if text.is_empty() { link.url.clone() } else { text };
        let url = match link.url.strip_prefix("sheet://") {
            Some(location) => format!("internal:{location}"),
            None => link.url.clone(),
        };
        let mut url = Url::new(url).set_text(text);
        if let Some(tooltip) = &link.tooltip {
            url = url.set_tip(tooltip);
        }
        worksheet
            .write_url_with_format(row, column, url, &format(&style))
            .map_err(write_error)?;
    }
    for (reference, comment) in sheet.comments() {
        let (row, column) = zero(Coordinate::parse(reference)?);
        let mut note = Note::new(&comment.text).add_author_prefix(false);
        if let Some(author) = &comment.author {
            note = note.set_author(author);
        }
        if let Some(width) = comment.width {
            note = note.set_width(width);
        }
        if let Some(height) = comment.height {
            note = note.set_height(height);
        }
        if let Some(color) = comment.fill_color.as_deref().and_then(xlsx_color) {
            note = note.set_background_color(color);
        }
        note = note.set_visible(comment.visible);
        worksheet.insert_note(row, column, &note).map_err(write_error)?;
    }

    for (column, dimension) in sheet.column_dimensions() {
        let col = (column - 1) as u16;
        if dimension.hidden {
            worksheet.set_column_hidden(col).map_err(write_error)?;
        }
        if dimension.collapsed && dimension.width.is_none() && !dimension.auto_size && !dimension.hidden {
            // A `<col>` element to carry the flag.
            worksheet.set_column_width(col, 8.43).map_err(write_error)?;
        }
        if let Some(width) = dimension.width {
            worksheet.set_column_width(col, width).map_err(write_error)?;
        } else if dimension.auto_size {
            worksheet
                .set_column_autofit_width(col, autosize_width(sheet, *column))
                .map_err(write_error)?;
        }
    }
    for (row, height) in sheet.row_heights() {
        worksheet.set_row_height(row - 1, *height).map_err(write_error)?;
    }

    for range in sheet.merges() {
        let (first_row, first_col, last_row, last_col) = range_bounds(range, sheet)?;
        let start = Coordinate::new(u32::from(first_col) + 1, first_row + 1);
        let style = default_style.merged(&sheet.effective_style(start));
        let text = match sheet.value_at(start) {
            Value::Null => String::new(),
            other => other.to_text(),
        };
        worksheet
            .merge_range(first_row, first_col, last_row, last_col, &text, &format(&style))
            .map_err(write_error)?;
        // A merged range holds its first cell's value with its type, not only its text.
        if let Value::Int(_) | Value::Float(_) | Value::Bool(_) | Value::Formula(_) = sheet.value_at(start) {
            let value = sheet.value_at(start).clone();
            let format = format(&style);
            match value {
                Value::Int(number) => {
                    worksheet
                        .write_number_with_format(first_row, first_col, number as f64, &format)
                        .map_err(write_error)?;
                }
                Value::Float(number) => {
                    worksheet
                        .write_number_with_format(first_row, first_col, number, &format)
                        .map_err(write_error)?;
                }
                Value::Bool(value) => {
                    worksheet
                        .write_boolean_with_format(first_row, first_col, value, &format)
                        .map_err(write_error)?;
                }
                Value::Formula(formula) => {
                    worksheet
                        .write_formula_with_format(first_row, first_col, Formula::new(format!("={formula}")), &format)
                        .map_err(write_error)?;
                }
                _ => {}
            }
        }
    }

    if let Some(pane) = sheet.frozen_pane() {
        let (row, column) = zero(Coordinate::parse(pane)?);
        worksheet.set_freeze_panes(row, column).map_err(write_error)?;
    }
    if let Some(color) = sheet.tab_color().and_then(xlsx_color) {
        worksheet.set_tab_color(color);
    }
    match sheet.protection() {
        Some(Some(password)) => {
            worksheet.protect_with_password(password);
        }
        Some(None) => {
            worksheet.protect();
        }
        None => {}
    }
    if !sheet.page_breaks().is_empty() {
        worksheet.set_page_breaks(sheet.page_breaks()).map_err(write_error)?;
    }
    if let Some(area) = sheet.print_area() {
        let (first_row, first_col, last_row, last_col) = range_bounds(area, sheet)?;
        worksheet
            .set_print_area(first_row, first_col, last_row, last_col)
            .map_err(write_error)?;
    }
    if let Some(filter) = sheet.auto_filter() {
        let (first_row, first_col, last_row, last_col) = range_bounds(filter, sheet)?;
        worksheet
            .autofilter(first_row, first_col, last_row, last_col)
            .map_err(write_error)?;
        for (column, filter) in sheet.column_filters() {
            if let Some(condition) = filter_condition(filter)? {
                worksheet
                    .filter_column((column - 1) as u16, &condition)
                    .map_err(write_error)?;
            }
        }
    }
    for chart in sheet.charts() {
        let (row, column, _, _) = chart_box(sheet, chart)?;
        worksheet
            .insert_chart(row, column, &xlsx_chart(sheet, chart))
            .map_err(write_error)?;
    }
    for drawing in sheet.drawings() {
        let mut image = match &drawing.content {
            Some(content) => Image::new_from_buffer(content).map_err(write_error)?,
            None => Image::new(&drawing.path).map_err(write_error)?,
        };
        if let Some(width) = drawing.width {
            let original = image.width();
            if original > 0.0 {
                let scale = f64::from(width) / original;
                image = image.set_scale_height(scale).set_scale_width(scale);
            }
        } else if let Some(height) = drawing.height {
            let original = image.height();
            if original > 0.0 {
                let scale = f64::from(height) / original;
                image = image.set_scale_height(scale).set_scale_width(scale);
            }
        }
        if let Some(description) = drawing.description.as_ref().or(drawing.name.as_ref()) {
            image = image.set_alt_text(description);
        }
        let (row, column) = zero(Coordinate::parse(&drawing.coordinates)?);
        worksheet
            .insert_image_with_offset(row, column, &image, drawing.offset_x, drawing.offset_y)
            .map_err(write_error)?;
    }
    Ok(())
}

/// A range on the chart's sheet, such as `B2:B5`, as `'Sheet'!$B$2:$B$5`.
fn chart_range(sheet: &Worksheet, range: &str) -> String {
    if range.contains('!') {
        return range.to_owned();
    }
    let absolute: String = range
        .split(':')
        .map(|part| match Coordinate::parse(part) {
            Ok(coordinate) => format!("${}${}", coordinate.column_letter(), coordinate.row),
            Err(_) => part.to_owned(),
        })
        .collect::<Vec<_>>()
        .join(":");
    format!("'{}'!{absolute}", sheet.title().replace('\'', "''"))
}

/// The chart's top left cell, and its size in pixels from the cells it covers.
fn chart_box(sheet: &Worksheet, chart: &crate::spreadsheet::Chart) -> Result<(u32, u16, u32, u32), ExcelError> {
    let start = Coordinate::parse(&chart.top_left)?;
    let end = Coordinate::parse(&chart.bottom_right)?;
    let width: f64 = (start.column..end.column.max(start.column + 1))
        .map(|column| {
            sheet
                .column_dimensions()
                .get(&column)
                .and_then(|dimension| dimension.width)
                .map_or(64.0, |width| (width * 7.0 + 5.0).round())
        })
        .sum();
    let height: f64 = (start.row..end.row.max(start.row + 1))
        .map(|row| {
            sheet
                .row_heights()
                .get(&row)
                .map_or(20.0, |points| (points * 4.0 / 3.0).round())
        })
        .sum();
    let (row, column) = zero(start);
    Ok((row, column, width as u32, height as u32))
}

fn xlsx_chart(sheet: &Worksheet, chart: &crate::spreadsheet::Chart) -> rust_xlsxwriter::Chart {
    use crate::spreadsheet::ChartType;
    use rust_xlsxwriter::{Chart as XlsxChart, ChartLegendPosition};

    let mut xlsx = match chart.kind {
        ChartType::Area => XlsxChart::new_area(),
        ChartType::Bar => XlsxChart::new_bar(),
        ChartType::Column => XlsxChart::new_column(),
        ChartType::Doughnut => XlsxChart::new_doughnut(),
        ChartType::Line => XlsxChart::new_line(),
        ChartType::Pie => XlsxChart::new_pie(),
        ChartType::Radar => XlsxChart::new_radar(),
        ChartType::Scatter => XlsxChart::new_scatter(),
        ChartType::Stock => XlsxChart::new_stock(),
    };
    xlsx.set_name(&chart.name);
    for series in &chart.series {
        let added = xlsx.add_series();
        added.set_values(chart_range(sheet, &series.values).as_str());
        if let Some(categories) = &series.categories {
            added.set_categories(chart_range(sheet, categories).as_str());
        }
        if let Some(name) = &series.name {
            if Coordinate::parse(name).is_ok() || name.contains('!') {
                added.set_name(chart_range(sheet, name).as_str());
            } else {
                added.set_name(name.as_str());
            }
        }
    }
    match &chart.title {
        Some(title) => {
            xlsx.title().set_name(title.as_str());
        }
        None => {
            xlsx.title().set_hidden();
        }
    }
    if let Some(title) = &chart.x_axis_title {
        xlsx.x_axis().set_name(title.as_str());
    }
    if let Some(title) = &chart.y_axis_title {
        xlsx.y_axis().set_name(title.as_str());
    }
    match chart.legend.as_deref() {
        None => {
            xlsx.legend().set_hidden();
        }
        Some(position) => {
            let position = match position {
                "l" => ChartLegendPosition::Left,
                "t" => ChartLegendPosition::Top,
                "b" => ChartLegendPosition::Bottom,
                "tr" => ChartLegendPosition::TopRight,
                _ => ChartLegendPosition::Right,
            };
            xlsx.legend().set_position(position);
        }
    }
    let (_, _, width, height) = chart_box(sheet, chart).unwrap_or((0, 0, 480, 288));
    xlsx.set_width(width).set_height(height);
    xlsx
}

/// One rich text run's format: the cell's style with the run's font on top.
fn run_format(cell: &Style, run: &crate::spreadsheet::TextRun) -> Format {
    let mut format = format(&cell.merged(&run.style));
    if run.superscript {
        format = format.set_font_script(rust_xlsxwriter::FormatScript::Superscript);
    } else if run.subscript {
        format = format.set_font_script(rust_xlsxwriter::FormatScript::Subscript);
    }
    format
}

/// A column's auto filter: PhpSpreadsheet's `filters` (a list of values, `equal` rules) and
/// `customFilters` (comparisons, joined with `or` as `FilterColumn` does by default).
fn filter_condition(filter: &crate::spreadsheet::ColumnFilter) -> Result<Option<FilterCondition>, ExcelError> {
    if filter.rules.is_empty() {
        return Ok(None);
    }
    let mut condition = FilterCondition::new();
    match filter.filter_type.as_str() {
        "filters" => {
            for (_, value) in &filter.rules {
                condition = if value.is_empty() {
                    condition.add_list_blanks_filter()
                } else {
                    condition.add_list_filter(value.as_str())
                };
            }
        }
        "customFilters" => {
            for (operator, value) in &filter.rules {
                let criteria = match operator.as_str() {
                    "equal" => FilterCriteria::EqualTo,
                    "notEqual" => FilterCriteria::NotEqualTo,
                    "greaterThan" => FilterCriteria::GreaterThan,
                    "greaterThanOrEqual" => FilterCriteria::GreaterThanOrEqualTo,
                    "lessThan" => FilterCriteria::LessThan,
                    "lessThanOrEqual" => FilterCriteria::LessThanOrEqualTo,
                    other => {
                        return Err(ExcelError::UnsupportedType(
                            format!("the filter rule {other}"),
                            "writing",
                        ));
                    }
                };
                condition = match value.parse::<f64>() {
                    Ok(number) => condition.add_custom_filter(criteria, number),
                    Err(_) => condition.add_custom_filter(criteria, value.as_str()),
                };
            }
            if filter.rules.len() > 1 {
                condition = condition.add_custom_boolean_or();
            }
        }
        other => {
            return Err(ExcelError::UnsupportedType(
                format!("the {other} auto filter"),
                "writing",
            ));
        }
    }
    Ok(Some(condition))
}

// ---------------------------------------------------------------------------------------------
// ODS
// ---------------------------------------------------------------------------------------------

/// Converts an Excel formula's references to OpenFormula's, such as `SUM(A1:B2)` to
/// `of:=SUM([.A1:.B2])`.
fn open_formula(formula: &str) -> String {
    let chars: Vec<char> = formula.chars().collect();
    // The end of a reference such as `A1` or `$B$2` that starts at `start`, if one does.
    let reference_end = |start: usize| -> Option<usize> {
        let mut j = start;
        if chars.get(j) == Some(&'$') {
            j += 1;
        }
        let letters = j;
        while j < chars.len() && chars[j].is_ascii_alphabetic() {
            j += 1;
        }
        if j == letters || j - letters > 3 {
            return None;
        }
        if chars.get(j) == Some(&'$') {
            j += 1;
        }
        let digits = j;
        while j < chars.len() && chars[j].is_ascii_digit() {
            j += 1;
        }
        if j == digits {
            return None;
        }
        let next = chars.get(j);
        if next.is_some_and(|c| c.is_ascii_alphanumeric() || *c == '(' || *c == '_' || *c == '!') {
            return None;
        }
        Some(j)
    };

    let mut out = String::from("of:=");
    let mut i = 0;
    let mut in_string = false;
    while i < chars.len() {
        let c = chars[i];
        if c == '"' {
            in_string = !in_string;
            out.push(c);
            i += 1;
            continue;
        }
        let boundary = i == 0 || !(chars[i - 1].is_ascii_alphanumeric() || chars[i - 1] == '_' || chars[i - 1] == '.');
        if !in_string && boundary && (c.is_ascii_alphabetic() || c == '$') {
            if let Some(end) = reference_end(i) {
                let first: String = chars[i..end].iter().collect();
                if chars.get(end) == Some(&':')
                    && let Some(second_end) = reference_end(end + 1)
                {
                    let second: String = chars[end + 1..second_end].iter().collect();
                    out.push_str(&format!("[.{first}:.{second}]"));
                    i = second_end;
                } else {
                    out.push_str(&format!("[.{first}]"));
                    i = end;
                }
                continue;
            }
            // A function or name: copy the whole word.
            while i < chars.len()
                && (chars[i].is_ascii_alphanumeric() || chars[i] == '_' || chars[i] == '.' || chars[i] == '$')
            {
                out.push(chars[i]);
                i += 1;
            }
            continue;
        }
        out.push(if c == ',' && !in_string { ';' } else { c });
        i += 1;
    }
    out
}

fn ods(spreadsheet: &Spreadsheet) -> Result<Vec<u8>, ExcelError> {
    use spreadsheet_ods::color::Rgb;
    use spreadsheet_ods::{CellStyle, Length, Sheet, WorkBook};

    if spreadsheet.sheet_count() == 0 {
        return Err(ExcelError::NoSheetsFound);
    }
    let mut book = WorkBook::new_empty();
    let mut styles: BTreeMap<String, spreadsheet_ods::CellStyleRef> = BTreeMap::new();
    for sheet in spreadsheet.sheets() {
        let mut ods_sheet = Sheet::new(sheet.title());
        for (coordinate, cell) in sheet.cells() {
            let (row, column) = (coordinate.row - 1, coordinate.column - 1);
            match &cell.value {
                Value::Null => {}
                Value::Bool(value) => ods_sheet.set_value(row, column, *value),
                Value::Int(value) => ods_sheet.set_value(row, column, *value as f64),
                Value::Float(value) => ods_sheet.set_value(row, column, *value),
                Value::String(value) | Value::Error(value) => ods_sheet.set_value(row, column, value.as_str()),
                Value::Array(_) => ods_sheet.set_value(row, column, cell.value.to_text()),
                Value::Formula(formula) => ods_sheet.set_formula(row, column, open_formula(formula)),
            }
            let style = spreadsheet.default_style.merged(&sheet.effective_style(coordinate));
            let font = &style.font;
            if font.bold.is_some() || font.italic.is_some() || font.color.is_some() || style.fill.is_some() {
                let key = serde_json::to_string(&style).unwrap_or_default();
                let reference = match styles.get(&key) {
                    Some(reference) => reference.clone(),
                    None => {
                        let mut cell_style = CellStyle::new_empty();
                        if font.bold == Some(true) {
                            cell_style.set_font_bold();
                        }
                        if font.italic == Some(true) {
                            cell_style.set_font_italic();
                        }
                        if let Some(color) = font.color.as_deref().and_then(rgb) {
                            cell_style.set_color(Rgb::new((color >> 16) as u8, (color >> 8) as u8, color as u8));
                        }
                        if let Some(color) = style.fill.as_deref().and_then(rgb) {
                            cell_style.set_background_color(Rgb::new(
                                (color >> 16) as u8,
                                (color >> 8) as u8,
                                color as u8,
                            ));
                        }
                        let reference = book.add_cellstyle(cell_style);
                        styles.insert(key, reference.clone());
                        reference
                    }
                };
                ods_sheet.set_cellstyle(row, column, &reference);
            }
        }
        for (column, dimension) in sheet.column_dimensions() {
            if let Some(width) = dimension.width {
                // Excel widths are in characters of about 7 pixels; ODS widths are lengths.
                ods_sheet.set_col_width(column - 1, Length::Pt(width * 5.25));
            }
        }
        book.push_sheet(ods_sheet);
    }
    spreadsheet_ods::write_ods_buf(&mut book, Vec::new()).map_err(write_error)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn formulas_convert_to_open_formula() {
        assert_eq!(open_formula("SUM(A1:B2)"), "of:=SUM([.A1:.B2])");
        assert_eq!(open_formula("A1+$B$2"), "of:=[.A1]+[.$B$2]");
        assert_eq!(open_formula("IF(A1>0,\"a,b\",B1)"), "of:=IF([.A1]>0;\"a,b\";[.B1])");
    }

    #[test]
    fn csv_encloses_every_field_by_default() {
        let mut spreadsheet = Spreadsheet::new();
        spreadsheet.create_sheet(None);
        let sheet = spreadsheet.sheet_mut(0).unwrap();
        sheet.set("A1", "a\"b").unwrap();
        sheet.set("B1", 1.5).unwrap();
        sheet.set("A2", true).unwrap();
        let csv = String::from_utf8(csv(&spreadsheet, &CsvExportSettings::default())).unwrap();
        assert_eq!(csv, "\"a\"\"b\",\"1.5\"\n\"TRUE\",\"\"\n");
    }
}
