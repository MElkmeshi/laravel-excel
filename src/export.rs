//! Exports: the `Export` interface, and Laravel Excel's `Writer` and `Sheet` for exporting.

use futures_util::future::BoxFuture;
use futures_util::{StreamExt, TryStreamExt};

use crate::columns::{ColumnCollection, PendingImage, WriteContext};
use crate::concerns::{
    FromArray, FromCollection, FromGenerator, FromIterator, FromQuery, FromView, ShouldQueue, WithBackgroundColor,
    WithColumnFormatting, WithColumnWidths, WithCustomChunkSize, WithCustomCsvSettings, WithCustomStartCell,
    WithDefaultStyles, WithDrawings, WithEvents, WithFreezePane, WithMultipleSheets, WithPageBreaks, WithPrintArea,
    WithProperties, WithSheetProtection, WithStyles, WithTabColor, WithTitle,
};
use crate::config::{ExcelConfig, ValueBinderKind};
use crate::coordinate::{Coordinate, column_index_from_string, string_from_column_index};
use crate::error::ExcelError;
use crate::events::{AfterSheet, BeforeExport, BeforeSheet, BeforeWriting, GlobalListeners};
use crate::row::{IntoRows, Row};
use crate::spreadsheet::{Drawing, Spreadsheet, Worksheet};
use crate::style::Style;
use crate::value::{DefaultValueBinder, StringValueBinder, Value, ValueBinder};

/// An export: `Maatwebsite\Excel\Concerns\Export`.
///
/// Don't implement it yourself: implement the concerns and declare them with
/// [`export!`](crate::export), which implements this trait.
pub trait Export: Send + Sync {
    #[doc(hidden)]
    fn __concerns(&self) -> ExportConcerns<'_>;

    #[doc(hidden)]
    fn __write<'a>(
        &'a self,
        sheet: &'a mut SheetWriter<'_>,
        window: Option<(u64, u64)>,
    ) -> BoxFuture<'a, laravel::Result<()>>;

    #[doc(hidden)]
    fn __count(&self) -> BoxFuture<'_, laravel::Result<Option<u64>>> {
        Box::pin(async { Ok(None) })
    }

    #[doc(hidden)]
    fn __queue_payload(&self) -> Option<laravel::Result<(&'static str, serde_json::Value)>> {
        None
    }
    #[doc(hidden)]
    fn __type_name(&self) -> &'static str;

    #[doc(hidden)]
    fn __snapshot(&self) -> Option<std::sync::Arc<dyn std::any::Any + Send + Sync>> {
        None
    }
}

/// Which `From*` concern a sheet reads its rows from.
#[doc(hidden)]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum Source {
    #[default]
    None,
    Collection,
    Array,
    Iterator,
    Generator,
    Query,
    Scout,
}

type Headings<'a> = Box<dyn Fn() -> laravel::Result<Vec<Row>> + Send + Sync + 'a>;

/// The concerns an export declares: what PHP finds with `instanceof`.
#[doc(hidden)]
#[derive(Default)]
pub struct ExportConcerns<'a> {
    pub source: Source,
    pub headings: Option<Headings<'a>>,
    pub view: Option<&'a (dyn FromView + Sync)>,
    pub column_formatting: Option<&'a (dyn WithColumnFormatting + Sync)>,
    pub should_auto_size: bool,
    pub title: Option<&'a (dyn WithTitle + Sync)>,
    pub multiple_sheets: Option<&'a (dyn WithMultipleSheets + Sync)>,
    pub styles: Option<&'a (dyn WithStyles + Sync)>,
    pub events: Option<&'a (dyn WithEvents + Sync)>,
    pub start_cell: Option<&'a (dyn WithCustomStartCell + Sync)>,
    pub strict_null_comparison: bool,
    pub properties: Option<&'a (dyn WithProperties + Sync)>,
    pub column_widths: Option<&'a (dyn WithColumnWidths + Sync)>,
    pub freeze_pane: Option<&'a (dyn WithFreezePane + Sync)>,
    pub tab_color: Option<&'a (dyn WithTabColor + Sync)>,
    pub sheet_protection: Option<&'a (dyn WithSheetProtection + Sync)>,
    pub page_breaks: Option<&'a (dyn WithPageBreaks + Sync)>,
    pub print_area: Option<&'a (dyn WithPrintArea + Sync)>,
    pub drawings: Option<&'a (dyn WithDrawings + Sync)>,
    pub default_styles: Option<&'a (dyn WithDefaultStyles + Sync)>,
    pub background_color: Option<&'a (dyn WithBackgroundColor + Sync)>,
    pub value_binder: Option<&'a (dyn ValueBinder + Sync)>,
    pub csv_settings: Option<&'a (dyn WithCustomCsvSettings + Sync)>,
    pub chunk_size: Option<&'a (dyn WithCustomChunkSize + Sync)>,
    pub pre_calculate_formulas: bool,
    pub should_queue: Option<&'a (dyn ShouldQueue + Sync)>,
    pub should_batch: bool,
    pub mapping: bool,
    pub template: Option<&'a (dyn crate::concerns::WithExportTemplate + Sync)>,
    pub charts: Option<&'a (dyn crate::concerns::WithCharts + Sync)>,
    pub columns: Option<&'a (dyn crate::concerns::WithColumns + Sync)>,
}

/// What an export runs with: the configuration and the global listeners.
#[derive(Clone)]
pub(crate) struct ExportContext {
    pub config: ExcelConfig,
    pub listeners: GlobalListeners,
}

impl ExportContext {
    pub(crate) async fn current() -> Self {
        Self {
            config: crate::config::current(),
            listeners: crate::excel::global_listeners().await,
        }
    }

    fn default_binder(&self) -> &'static (dyn ValueBinder + Sync) {
        match self.config.value_binder {
            ValueBinderKind::Default => &DefaultValueBinder,
            ValueBinderKind::String => &StringValueBinder,
            ValueBinderKind::Advanced => &crate::value::AdvancedValueBinder,
        }
    }
}

/// Writes rows into one sheet: Laravel Excel's `Sheet`, while exporting.
pub struct SheetWriter<'a> {
    worksheet: &'a mut Worksheet,
    binder: &'a (dyn ValueBinder + Sync),
    start_cell: Option<Coordinate>,
    strict_null_comparison: bool,
    chunk_size: u64,
    columns: Option<(ColumnCollection, u32)>,
    images: Vec<PendingImage>,
}

impl SheetWriter<'_> {
    /// The sheet being written: the delegate.
    pub fn worksheet(&mut self) -> &mut Worksheet {
        self.worksheet
    }

    /// Appends rows below the existing ones, starting at the start cell's column: `append()`.
    /// With `WithColumns`, each row is written through the columns: `appendRowsWithColumns()`.
    pub fn append(&mut self, rows: Vec<Row>) -> laravel::Result<()> {
        if let Some((columns, heading_row)) = &self.columns {
            let mut row_number = self.worksheet.highest_row().max(*heading_row);
            let mut context = WriteContext {
                binder: self.binder,
                images: &mut self.images,
            };
            for row in &rows {
                row_number += 1;
                columns.write_row(self.worksheet, row_number, row, &mut context)?;
            }
            return Ok(());
        }
        append(
            self.worksheet,
            self.binder,
            rows,
            self.start_cell,
            self.strict_null_comparison,
        );
        Ok(())
    }

    /// Converts and appends data: `appendRows()`.
    pub fn append_rows<R: IntoRows>(&mut self, items: impl IntoIterator<Item = R>) -> laravel::Result<()> {
        let mut rows = Vec::new();
        for item in items {
            rows.extend(item.into_rows()?);
            if rows.len() >= 1000 {
                self.append(std::mem::take(&mut rows))?;
            }
        }
        if !rows.is_empty() {
            self.append(rows)?;
        }
        Ok(())
    }

    /// The chunk size of a `FromQuery` export.
    pub fn chunk_size(&self) -> u64 {
        self.chunk_size
    }
}

/// PHP's loose `$value != null`: without strict null comparison, `fromArray()` skips `null`, `""`,
/// `0` and `false`.
fn loosely_null(value: &Value) -> bool {
    match value {
        Value::Null => true,
        Value::String(text) => text.is_empty(),
        Value::Int(number) => *number == 0,
        Value::Float(number) => *number == 0.0,
        Value::Bool(value) => !value,
        Value::Formula(_) | Value::Error(_) => false,
        Value::Array(values) => values.is_empty(),
    }
}

pub(crate) fn append(
    worksheet: &mut Worksheet,
    binder: &(dyn ValueBinder + Sync),
    rows: Vec<Row>,
    start_cell: Option<Coordinate>,
    strict_null_comparison: bool,
) {
    let mut start = start_cell.unwrap_or(Coordinate::new(1, 1));
    if worksheet.cell_exists(start) {
        start = Coordinate::new(start.column, worksheet.highest_row() + 1);
    }
    for (offset, row) in rows.into_iter().enumerate() {
        let row_number = start.row + offset as u32;
        for (column_offset, value) in row.into_values().into_iter().enumerate() {
            let skip = if strict_null_comparison {
                value.is_null()
            } else {
                loosely_null(&value)
            };
            if skip {
                continue;
            }
            let coordinate = Coordinate::new(start.column + column_offset as u32, row_number);
            let (value, format) = binder.bind_value_with_format(coordinate, value);
            worksheet.set_value_at(coordinate, value);
            if let Some(format) = format {
                let _ = worksheet.set_number_format(&coordinate.to_string(), &format);
            }
        }
    }
}

/// Builds a workbook from an export: Laravel Excel's `Writer::export()`.
pub(crate) async fn build(export: &dyn Export, context: &ExportContext) -> laravel::Result<Spreadsheet> {
    let mut spreadsheet = open(export, context)?;
    let concerns = export.__concerns();
    let parent_binder = concerns.value_binder;
    let has_template = concerns.template.is_some();
    match concerns.multiple_sheets {
        Some(multiple) => {
            let sheets = multiple.sheets().exports();
            drop(concerns);
            for (position, sheet) in sheets.iter().enumerate() {
                let index = sheet_for_export(&mut spreadsheet, position, has_template);
                export_sheet(&mut spreadsheet, index, sheet.as_ref(), parent_binder, context, None).await?;
            }
        }
        None => {
            drop(concerns);
            let index = sheet_for_export(&mut spreadsheet, 0, has_template);
            export_sheet(&mut spreadsheet, index, export, parent_binder, context, None).await?;
        }
    }
    Ok(spreadsheet)
}

/// `Writer::getSheetForExport()`: the template's sheet at `position`, or a new sheet.
pub(crate) fn sheet_for_export(spreadsheet: &mut Spreadsheet, position: usize, has_template: bool) -> usize {
    if has_template && position < spreadsheet.sheet_count() {
        position
    } else {
        spreadsheet.create_sheet(None)
    }
}

/// Creates the workbook with its properties and default style, and raises `BeforeExport`:
/// `Writer::open()`.
pub(crate) fn open(export: &dyn Export, context: &ExportContext) -> laravel::Result<Spreadsheet> {
    let concerns = export.__concerns();
    let mut spreadsheet = match concerns.template {
        Some(template) => {
            let path = std::path::PathBuf::from(template.export_template());
            let path = if path.is_absolute() {
                path
            } else {
                laravel::config().app.base_path.join(path)
            };
            let bytes = std::fs::read(&path)?;
            let name = path.to_string_lossy().into_owned();
            let kind = crate::excel::detect_strict(&name, None, &context.config)?;
            crate::reader::load_template(&bytes, kind)?
        }
        None => Spreadsheet::new(),
    };

    let mut properties = context.config.exports.properties.clone();
    if let Some(with_properties) = concerns.properties {
        properties.apply(&with_properties.properties());
    }
    if let Some(title) = concerns.title {
        properties.apply(&crate::spreadsheet::Properties {
            title: Some(title.title()),
            ..Default::default()
        });
    }
    spreadsheet.properties = properties;

    if let Some(background) = concerns.background_color {
        spreadsheet
            .default_style
            .apply(&Style::new().background(background.background_color()));
    }
    if let Some(default_styles) = concerns.default_styles {
        spreadsheet.default_style.apply(&default_styles.default_styles());
    }

    for listener in &context.listeners.before_export {
        listener(&mut BeforeExport {
            spreadsheet: &mut spreadsheet,
        })?;
    }
    if let Some(events) = concerns.events {
        events.before_export(&mut BeforeExport {
            spreadsheet: &mut spreadsheet,
        })?;
    }
    Ok(spreadsheet)
}

/// Raises `BeforeWriting` before the workbook is written: the first half of `Writer::write()`.
pub(crate) fn before_writing(
    export: &dyn Export,
    spreadsheet: &mut Spreadsheet,
    context: &ExportContext,
) -> laravel::Result<()> {
    for listener in &context.listeners.before_writing {
        listener(&mut BeforeWriting { spreadsheet })?;
    }
    if let Some(events) = export.__concerns().events {
        events.before_writing(&mut BeforeWriting { spreadsheet })?;
    }
    Ok(())
}

fn start_cell(concerns: &ExportConcerns<'_>) -> laravel::Result<Option<Coordinate>> {
    concerns
        .start_cell
        .map(|start| Coordinate::parse(&start.start_cell()))
        .transpose()
        .map_err(Into::into)
}

/// Exports one sheet: `Sheet::export()`, or with `window` only the rows of one queued chunk.
pub(crate) async fn export_sheet(
    spreadsheet: &mut Spreadsheet,
    index: usize,
    sheet_export: &dyn Export,
    parent_binder: Option<&(dyn ValueBinder + Sync)>,
    context: &ExportContext,
    window: Option<(u64, u64)>,
) -> laravel::Result<()> {
    open_sheet(spreadsheet, index, sheet_export, parent_binder, context)?;
    write_sheet(spreadsheet, index, sheet_export, parent_binder, context, window).await?;
    close_sheet(spreadsheet, index, sheet_export, context)
}

/// `Sheet::open()`: `BeforeSheet`, the title, and the headings.
pub(crate) fn open_sheet(
    spreadsheet: &mut Spreadsheet,
    index: usize,
    sheet_export: &dyn Export,
    parent_binder: Option<&(dyn ValueBinder + Sync)>,
    context: &ExportContext,
) -> laravel::Result<()> {
    let concerns = sheet_export.__concerns();
    let binder = concerns
        .value_binder
        .or(parent_binder)
        .unwrap_or_else(|| context.default_binder());

    if let Some(title) = concerns.title {
        let title = sheet_title(&title.title());
        if spreadsheet
            .sheets()
            .iter()
            .enumerate()
            .any(|(other, sheet)| other != index && sheet.title().eq_ignore_ascii_case(&title))
        {
            return Err(ExcelError::Write(format!(
                "Workbook already contains a worksheet named '{title}'. Rename this worksheet first."
            ))
            .into());
        }
        let worksheet = spreadsheet.sheet_mut(index).expect("the sheet exists");
        worksheet.set_title(title);
    }

    let worksheet = spreadsheet.sheet_mut(index).expect("the sheet exists");
    for listener in &context.listeners.before_sheet {
        listener(&mut BeforeSheet { sheet: worksheet })?;
    }
    if let Some(events) = concerns.events {
        events.before_sheet(&mut BeforeSheet { sheet: worksheet })?;
    }

    if concerns.view.is_some() && concerns.source != Source::None {
        return Err(ExcelError::QueryOrCollectionAndView.into());
    }

    if let Some((columns, heading_row)) = sheet_columns(&concerns)? {
        if columns.has_multiple() {
            return Err(ExcelError::MultipleColumnsOnExport.into());
        }
        columns.write_headings(worksheet, heading_row);
    } else if concerns.view.is_none()
        && let Some(headings) = &concerns.headings
    {
        let rows = headings()?;
        let strict = concerns.strict_null_comparison || context.config.exports.strict_null_comparison;
        append(worksheet, binder, rows, start_cell(&concerns)?, strict);
    }
    Ok(())
}

/// Writes the sheet's rows from its source: the handler's `handle()`.
pub(crate) async fn write_sheet(
    spreadsheet: &mut Spreadsheet,
    index: usize,
    sheet_export: &dyn Export,
    parent_binder: Option<&(dyn ValueBinder + Sync)>,
    context: &ExportContext,
    window: Option<(u64, u64)>,
) -> laravel::Result<()> {
    let concerns = sheet_export.__concerns();
    if let Some(view) = concerns.view {
        let html = view.view().render()?.into_string();
        let worksheet = spreadsheet.sheet_mut(index).expect("the sheet exists");
        crate::html::load(&html, worksheet);
        return Ok(());
    }
    let binder = concerns
        .value_binder
        .or(parent_binder)
        .unwrap_or_else(|| context.default_binder());
    let mut writer = SheetWriter {
        worksheet: spreadsheet.sheet_mut(index).expect("the sheet exists"),
        binder,
        start_cell: start_cell(&concerns)?,
        strict_null_comparison: concerns.strict_null_comparison || context.config.exports.strict_null_comparison,
        chunk_size: concerns
            .chunk_size
            .map_or(context.config.chunk_size, |chunk| chunk.chunk_size()),
        columns: sheet_columns(&concerns)?,
        images: Vec::new(),
    };
    drop(concerns);
    sheet_export.__write(&mut writer, window).await?;
    let images = std::mem::take(&mut writer.images);
    place_images(writer.worksheet, images).await
}

/// The sheet's `WithColumns`, placed after the start cell, and the heading row: `columnsFor()`
/// and `headingRowFor()`. Fails on the concerns columns can't be combined with.
fn sheet_columns(concerns: &ExportConcerns<'_>) -> laravel::Result<Option<(ColumnCollection, u32)>> {
    let Some(with_columns) = concerns.columns else {
        return Ok(None);
    };
    if concerns.headings.is_some() {
        return Err(ExcelError::ColumnsAndHeadings.into());
    }
    if concerns.mapping {
        return Err(ExcelError::ColumnsAndMapping.into());
    }
    let start = start_cell(concerns)?.unwrap_or(Coordinate::new(1, 1));
    let columns = ColumnCollection::make(
        with_columns.columns(),
        None,
        start.column - 1,
        false,
        concerns.strict_null_comparison,
    )?;
    Ok(Some((columns, start.row)))
}

/// Reads each `Image` column's file from its disk and places it: `Image::writeValue()`. A file
/// that doesn't exist is skipped, as `realpath()` failing is.
async fn place_images(worksheet: &mut Worksheet, images: Vec<PendingImage>) -> laravel::Result<()> {
    for image in images {
        let disk = match &image.disk {
            Some(name) => laravel::storage::disk(name)?,
            None => laravel::storage::default_disk()?,
        };
        if !disk.exists(&image.path).await.unwrap_or(false) {
            continue;
        }
        let content = disk.get(&image.path).await?;
        let mut drawing = Drawing::new(image.path.clone())
            .coordinates(image.coordinate.to_string())
            .content(content.to_vec());
        if let Some(height) = image.height {
            drawing = drawing.height(height as u32);
            worksheet.set_row_height(image.coordinate.row, height);
        }
        if let Some(width) = image.width {
            drawing = drawing.width(width as u32);
        }
        worksheet.add_drawing(drawing);
    }
    Ok(())
}

/// `Sheet::close()`: formats, sizes, styles, and `AfterSheet`.
pub(crate) fn close_sheet(
    spreadsheet: &mut Spreadsheet,
    index: usize,
    sheet_export: &dyn Export,
    context: &ExportContext,
) -> laravel::Result<()> {
    let concerns = sheet_export.__concerns();
    let worksheet = spreadsheet.sheet_mut(index).expect("the sheet exists");

    if let Some((columns, heading_row)) = sheet_columns(&concerns)? {
        columns.after_writing(worksheet, heading_row)?;
    }

    if let Some(charts) = concerns.charts {
        for chart in charts.charts() {
            worksheet.add_chart(chart);
        }
    }

    if let Some(drawings) = concerns.drawings {
        for drawing in drawings.drawings() {
            worksheet.add_drawing(drawing);
        }
    }

    if let Some(formatting) = concerns.column_formatting {
        for (column, format) in formatting.column_formats() {
            let range = if column.contains(':') {
                column.to_owned()
            } else {
                format!("{column}1:{column}{}", worksheet.highest_row())
            };
            worksheet.set_number_format(&range, format)?;
        }
    }

    if concerns.should_auto_size {
        for column in 1..=worksheet.highest_column_index() {
            let letter = string_from_column_index(column);
            let dimension = worksheet.column_dimension(&letter)?;
            if dimension.width.is_none() {
                dimension.auto_size = true;
            }
        }
    }

    if let Some(freeze) = concerns.freeze_pane {
        worksheet.freeze_pane(&freeze.freeze_pane())?;
    }

    if let Some(tab_color) = concerns.tab_color {
        worksheet.set_tab_color(tab_color.tab_color());
    }

    if let Some(protection) = concerns.sheet_protection {
        worksheet.protect(protection.sheet_protection());
    }

    if let Some(breaks) = concerns.page_breaks {
        for row in breaks.page_breaks() {
            worksheet.set_row_break(row);
        }
    }

    if let Some(print_area) = concerns.print_area {
        worksheet.set_print_area(&print_area.print_area())?;
    }

    if let Some(widths) = concerns.column_widths {
        for (column, width) in widths.column_widths() {
            column_index_from_string(column)?;
            worksheet.set_column_width(column, width)?;
        }
    }

    if let Some(styles) = concerns.styles {
        for (range, style) in styles.styles(worksheet) {
            let range = match range.parse::<u32>() {
                Ok(row) => format!("A{row}:{}{row}", worksheet.highest_column_in_row(row)),
                Err(_) => range,
            };
            worksheet.apply_style(&range, &style)?;
        }
    }

    for listener in &context.listeners.after_sheet {
        listener(&mut AfterSheet { sheet: worksheet })?;
    }
    if let Some(events) = concerns.events {
        events.after_sheet(&mut AfterSheet { sheet: worksheet })?;
    }
    Ok(())
}

/// Removes the characters a sheet title can't hold and cuts it to 31 characters.
fn sheet_title(title: &str) -> String {
    title
        .chars()
        .filter(|c| !['*', ':', '/', '\\', '?', '[', ']'].contains(c))
        .take(31)
        .collect()
}

// ---------------------------------------------------------------------------------------------
// The handlers that `export!` calls: `FromCollectionHandler`, `FromQueryHandler`, ...
// ---------------------------------------------------------------------------------------------

#[doc(hidden)]
pub async fn write_collection<E, F, R>(export: &E, sheet: &mut SheetWriter<'_>, map: F) -> laravel::Result<()>
where
    E: FromCollection + Sync,
    F: Fn(E::Row) -> R + Send,
    R: IntoRows,
{
    let rows = export.collection().await?;
    sheet.append_rows(rows.into_iter().map(map))
}

#[doc(hidden)]
pub async fn write_array<E, F, R>(export: &E, sheet: &mut SheetWriter<'_>, map: F) -> laravel::Result<()>
where
    E: FromArray + Sync,
    F: Fn(E::Row) -> R + Send,
    R: IntoRows,
{
    sheet.append_rows(export.array().into_iter().map(map))
}

#[doc(hidden)]
pub async fn write_iterator<E, F, R>(export: &E, sheet: &mut SheetWriter<'_>, map: F) -> laravel::Result<()>
where
    E: FromIterator + Sync,
    F: Fn(E::Row) -> R + Send,
    R: IntoRows,
{
    sheet.append_rows(export.iterator().map(map))
}

#[doc(hidden)]
pub async fn write_generator<E, F, R>(export: &E, sheet: &mut SheetWriter<'_>, map: F) -> laravel::Result<()>
where
    E: FromGenerator + Sync,
    F: Fn(E::Row) -> R + Send,
    R: IntoRows,
{
    let mut stream = std::pin::pin!(export.generator().chunks(1000));
    while let Some(chunk) = stream.next().await {
        let rows = chunk.into_iter().collect::<laravel::Result<Vec<_>>>()?;
        sheet.append_rows(rows.into_iter().map(&map))?;
    }
    Ok(())
}

fn ordered<M: laravel::model::Model>(query: laravel::db::Builder<M>) -> laravel::db::Builder<M> {
    query.order_by(laravel::db::Expr::from(M::META.key))
}

#[doc(hidden)]
pub async fn write_query<E, F, R>(
    export: &E,
    sheet: &mut SheetWriter<'_>,
    window: Option<(u64, u64)>,
    map: F,
) -> laravel::Result<()>
where
    E: FromQuery + Sync,
    F: Fn(E::Model) -> R + Send,
    R: IntoRows,
{
    let query = ordered(export.query());
    match window {
        Some((offset, limit)) => {
            let models = query.offset(offset).limit(limit).get().await?;
            sheet.append_rows(models.into_iter().map(map))
        }
        None => {
            let mut pages = query.chunk(sheet.chunk_size().max(1));
            while let Some(models) = pages.try_next().await? {
                sheet.append_rows(models.into_iter().map(&map))?;
            }
            Ok(())
        }
    }
}

#[doc(hidden)]
#[cfg(feature = "scout")]
pub async fn write_scout<E, F, R>(export: &E, sheet: &mut SheetWriter<'_>, map: F) -> laravel::Result<()>
where
    E: crate::concerns::FromScout + Sync,
    F: Fn(E::Model) -> R + Send,
    R: IntoRows,
{
    let scout = export.scout();
    let chunk_size = sheet.chunk_size().max(1);
    let first = scout.paginate(chunk_size).page(1).await?;
    let last_page = first.last_page();
    sheet.append_rows(first.into_items().into_iter().map(&map))?;
    for page in 2..=last_page {
        let items = scout.paginate(chunk_size).page(page).await?.into_items();
        sheet.append_rows(items.into_iter().map(&map))?;
    }
    Ok(())
}

#[doc(hidden)]
pub async fn count_query<E: FromQuery + Sync>(export: &E) -> laravel::Result<u64> {
    export.query().count().await
}
