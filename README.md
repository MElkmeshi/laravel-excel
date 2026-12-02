# Laravel Excel for Laravel Rust

Excel (XLSX), CSV and ODS exports and imports for [Laravel Rust](https://github.com/laravel/rust-framework): a port of [Laravel Excel](https://github.com/SpartnerNL/Laravel-Excel) (`maatwebsite/excel`) **4.0.7**.

> This is a community port maintained by Rivervo. It is not an official package of Spartner (formerly Maatwebsite). The original package is MIT licensed, © Spartner; see `LICENSE.md`.

## Installation

```shell
cargo add laravel-excel
```

Register the provider in `src/app.rs`:

```rust
Application::configure()
    .with_providers(|providers| {
        providers.add(laravel_excel::ExcelServiceProvider::new());
    })
```

There are no migrations. Queued exports and imports use your queue's tables. The only environment variable is `EXCEL_CHUNK_SIZE` (default `1000`). Every other setting of `config/excel.php` lives in `laravel_excel::ExcelConfig`, which you change in `with_config`:

```rust
.with_config(|config, _| {
    config.section_mut::<laravel_excel::ExcelConfig>().exports.csv.delimiter = ";".into();
})
```

The crate needs a database driver. Applications usually enable one on `laravel-rust`; otherwise enable this crate's `sqlite`, `postgres` or `mysql` feature.

### Libraries used

- [`rust_xlsxwriter`](https://crates.io/crates/rust_xlsxwriter) writes XLSX. It's pure Rust, actively maintained, and supports the formats, styles, merges, freeze panes, protection, print settings and images Laravel Excel uses.
- [`calamine`](https://crates.io/crates/calamine) reads XLSX, XLS and ODS. It's the standard pure-Rust reader, fast, and gives both the stored values and the formulas.
- [`csv`](https://crates.io/crates/csv) reads CSV, and [`encoding_rs`](https://crates.io/crates/encoding_rs) handles input and output encodings. This crate writes CSV itself, so the output matches PhpSpreadsheet's CSV writer.
- [`spreadsheet-ods`](https://crates.io/crates/spreadsheet-ods) writes ODS.

## Exports

An export is a struct that implements the *concerns*: the PHP interfaces, as traits. Declare the concerns with `export!`, which does what PHP's `instanceof` checks do:

```rust
use laravel_excel::concerns::*;
use laravel_excel::Excel;

pub struct UsersExport;

impl FromQuery for UsersExport {
    type Model = User;

    fn query(&self) -> laravel::db::Builder<User> {
        User::query()
    }
}

impl WithHeadings for UsersExport {
    fn headings(&self) -> impl IntoRows {
        ["#", "Name", "Email"]
    }
}

impl WithMapping<User> for UsersExport {
    fn map(&self, user: User) -> impl IntoRows {
        (user.id, user.name, user.email)
    }
}

impl ShouldAutoSize for UsersExport {}

laravel_excel::export!(UsersExport: FromQuery, WithHeadings, WithMapping, ShouldAutoSize);

pub async fn export() -> laravel::Result<laravel::http::Download> {
    Excel::download(&UsersExport, "users.xlsx").await
}
```

Every listed concern must be implemented, including marker concerns such as `ShouldAutoSize`.

- `Excel::download(&export, "users.xlsx")` returns a `Download`. Add `.writer_type(Type::Csv)` or `.headers([..])` to change the type or headers.
- `Excel::store(&export, "users.xlsx")` writes to the default disk. Add `.disk("s3")` for another disk. An export with `ShouldQueue` is queued.
- `Excel::queue(&export, "users.xlsx")` queues the export.
- `Excel::raw(&export, Type::Xlsx)` returns the bytes.
- The `Exportable` trait adds `export.download(..)`, `.store(..)`, `.queue(..)` and `.raw(..)`, with default file names, paths, disks and types.

Rows are anything that implements `Serialize`. A struct or model becomes one row of its fields (like `attributesToArray()`). A tuple, array or `Vec` of values becomes one row. A list of lists becomes several rows.

**Sources:** `FromCollection` (async), `FromArray`, `FromIterator`, `FromGenerator` (a `Stream`), `FromQuery` (read in chunks), and `FromView` (an HTML table rendered from a view).

**Concerns:** `WithHeadings`, `WithMapping`, `WithColumnFormatting` (see `laravel_excel::number_format`), `ShouldAutoSize`, `WithTitle`, `WithMultipleSheets` (returns `Sheets`), `WithStyles` (`Style` builder), `WithEvents`, `WithCustomStartCell`, `WithStrictNullComparison`, `WithProperties`, `WithColumnWidths`, `WithFreezePane`, `WithTabColor`, `WithSheetProtection`, `WithPageBreaks`, `WithPrintArea`, `WithDrawings`, `WithDefaultStyles`, `WithBackgroundColor`, `WithCustomValueBinder`, `WithCustomCsvSettings`, `WithCustomChunkSize`, `WithCustomQuerySize`, `ShouldQueue`, `ShouldBatch`.

**Queued exports:** list `ShouldQueue` (so `store()` queues the export) or `Queueable` (so only `queue()` does). The export must derive `Serialize` and `Deserialize`. The jobs run in order: open, append (one job per `FromQuery` chunk), close and store. Between jobs, the workbook is kept as a temporary file in `excel.temporary_files`.

**Formats:** XLSX, CSV, TSV and ODS are written. XLSX, XLS, ODS, CSV and TSV are read.

## Imports

```rust
use laravel::model::{IntoRow, row};
use laravel_excel::concerns::*;

pub struct UsersImport;

impl ToModel for UsersImport {
    type Model = User;

    fn model(&self, row: Row) -> impl IntoIterator<Item = impl IntoRow<User>> {
        Some(row!(User { name: row["name"].to_text(), email: row["email"].to_text(), password: "secret" }))
    }
}

impl WithHeadingRow for UsersImport {}
impl WithBatchInserts for UsersImport {
    fn batch_size(&self) -> usize { 1000 }
}

laravel_excel::import!(UsersImport: ToModel, WithHeadingRow, WithBatchInserts);

Excel::import(&UsersImport, "users.xlsx").await?;              // default disk, or the local file
Excel::import(&UsersImport, &request_file).disk("s3").await?;  // an UploadedFile also works
let sheets = Excel::to_array(&UsersImport, "users.xlsx").await?; // sheets[0] is a Vec<Row>
```

A `Row` holds values under headings or positions (`row["email"]`, `row[0]`), knows its `row_number()`, and can `deserialize::<T>()` into a struct.

**Destinations:** `ToModel` (without batch inserts, each row is created with hooks and events; with batch inserts, rows are inserted in bulk), `ToCollection`, `ToArray` and `OnEachRow`.

**Concerns:** `WithHeadingRow` (with `HeadingRowFormatter`: `slug`, `none`, or your own via `extend`), `WithGroupedHeadingRow`, `WithStartRow`, `WithLimit`, `WithColumnLimit`, `WithMappedCells`, `WithMapping`, `WithBatchInserts`, `WithChunkReading`, `WithUpserts`, `WithUpsertColumns`, `WithValidation` (framework `Rules`; failures stop the import with a `ValidationException` that answers `422`), `SkipsOnFailure` (keep failures with `Failures`), `SkipsOnError` (keep errors with `Errors`), `SkipsEmptyRows` (with `is_empty_when`), `SkipsUnknownSheets`, `WithMultipleSheets`, `WithCalculatedFormulas`, `WithCustomCsvSettings`, `WithCustomValueBinder`, `WithEvents`, `ShouldQueue` (needs `WithChunkReading`), `ShouldBatch`, `ShouldQueueWithoutChain`, `RemembersRowNumber`, `RemembersChunkOffset`.

`HeadingRowImport::new(1).to_array(Some("users.xlsx".into()))` reads the headings. The cell middleware `trim_cell_value()` and `convert_empty_cell_values_to_null()` live in `ExcelConfig::imports.cell_middleware`. An import runs in a database transaction (`excel.transactions`).

## Events

`WithEvents` methods: `before_export`, `before_writing`, `before_sheet`, `after_sheet`, `before_import`, `after_import`, `after_batch`, `after_chunk`, `import_failed`. Events give mutable access to the `Spreadsheet` or `Worksheet`, so you can set values, styles, merges, auto filters and so on. To listen to every export and import (`Writer::listen`), use `ExcelServiceProvider::new().on_after_sheet(|event| ..)` and the other `on_*` methods.

## Testing

```rust
let excel = Excel::fake().await;
app.get("/users/export").await.assert_ok();
excel.assert_downloaded("users.xlsx");
excel.assert_downloaded_with("users.xlsx", |export: &UsersExport| export.year == 2026); // needs Clone
excel.assert_stored("users.xlsx", Some("s3"));
excel.assert_queued("users.xlsx", None);
excel.assert_imported("users.xlsx", None);
excel.assert_exported_in_raw::<UsersExport>();
excel.match_by_regex();
```

## Commands

`make:export Name [--model User] [--query]` and `make:import Name [--model User]` write files to `src/exports` and `src/imports`.

## Differences from PHP

- Concerns are traits declared with `export!`/`import!` instead of `implements`. `WithEvents` uses methods (as `RegistersEventListeners` does), not `registerEvents()` arrays.
- `ShouldQueue`'s queue and connection come from `on_queue()`/`on_connection()`. A queued export or import must implement `Serialize`/`Deserialize`. `Excel::queue` needs `Queueable` or `ShouldQueue` in `export!`.
- In a queued export, a `FromCollection`, `FromArray`, `FromIterator`, `FromGenerator` or `FromView` sheet is read in one job inside the worker, instead of being split into chunk jobs carrying the data.
- Non-queued `WithChunkReading` reads the file once and processes it in chunks, each in its own transaction, with `AfterChunk` raised for each chunk.
- `ToArray` and `ToCollection` both receive `Vec<Row>`. `Excel::to_array` and `to_collection` return the same `SheetRows`.
- Dates are imported as Excel serial numbers, as in PHP. Convert them with `excel_to_date_time`. Date values in exports become `Y-m-d H:i:s` text, like PhpSpreadsheet's binder. Use `date_time_to_excel` with a date number format for real dates.
- Formulas are never calculated. With `WithCalculatedFormulas`, you get the result stored in the file (CSV formulas stay as text). `WithPreCalculateFormulas` and `pre_calculate_formulas = true` return an error.
- `WithUpserts` without `WithUpsertColumns` updates every model column except the key, `created_at` and `unique_by`. PHP updates only the columns the row sets, which this port can't see.
- `WithMappedCells` gives `ToArray`/`ToCollection` a list with the one mapped row.
- `ToModel` uses `laravel::model::__insert`, `__upsert` and `IntoRow::__into_row`, which are hidden but public APIs of `laravel-rust` 0.1.4.
- Value binders: the default binder and the string binder are available. `ExcelConfig.value_binder` is an enum, not a class name.
- ShouldAutoSize estimates column widths from the text length, as PhpSpreadsheet's approximate mode does.
- The ODS writer keeps values, formulas (converted to OpenFormula), bold/italic/colors and column widths. Other styles are XLSX only.
- XLSX properties: there is no `lastModifiedBy` in rust_xlsxwriter, so it isn't written. `description` is written as the comment.
- `Excel::fake()` is async and returns a handle. Callback assertions need the export or import to be `Clone`. `assertQueuedWithChain` isn't ported; use the framework's `queue::fake()`.
- The config keys `cache.*`, `imports.read_only` and `csv.test_auto_detect` have no effect: there is no PhpSpreadsheet cell cache, and the readers never read styles.

## Not yet ported (planned for 0.2)

- `WithColumns` and the typed columns (`Text`, `Number`, `Decimal`, `Price`, `Date`, `Boolean`, `Formula`, `RichText`, `Hyperlink`, `Image`, ...), the 4.0 headline feature.
- `FromScout`, `WithCharts`, `WithExportTemplate`, `WithReadFilter`, `WithFormatData`, `WithProgressBar`, `WithSkipDuplicates` (the framework has no model-level insert-or-ignore), `PersistRelations`, `HasReferencesToOtherSheets`, `WithConditionalSheets` as a trait (use `Sheets::only`).
- Custom sheet source handlers (`excel.exports.source_handlers`), `AdvancedValueBinder`, disk options for `store`, macros.
- Writers: HTML, PDF, XLS, SLK, XML and Gnumeric. Readers: SLK, XML, Gnumeric and HTML.
- `customValidationMessages`/`customValidationAttributes`/`withValidator` as separate methods: put labels and messages on `Rules` instead.
- Most of the PHP test suite: the core concerns are covered by 40+ integration tests.

## License

MIT. See `LICENSE.md`.
