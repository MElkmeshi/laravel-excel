mod common;

use common::{User, create_user};
use futures_util::Stream;
use laravel::http::Download;
use laravel::testing::prelude::*;
use laravel_excel::concerns::*;
use laravel_excel::events::{AfterSheet, BeforeExport, BeforeWriting};
use laravel_excel::spreadsheet::{Properties, Worksheet};
use laravel_excel::style::{Horizontal, number_format};
use laravel_excel::{
    CsvExportSettings, Excel, ExcelError, ExcelServiceProvider, Exportable, Style, Type, coordinate::Coordinate,
};
use serde::{Deserialize, Serialize};

/// An import without concerns, to read back what an export wrote.
struct Plain;

laravel_excel::import!(Plain:);

fn rows(sheet: &[Row]) -> Vec<Vec<Value>> {
    sheet.iter().map(|row| row.values().cloned().collect()).collect()
}

fn text(values: &[&str]) -> Vec<Value> {
    values.iter().map(|value| Value::from(*value)).collect()
}

async fn read_back(path: &str) -> laravel::Result<laravel_excel::SheetRows> {
    Excel::to_array(&Plain, path).await
}

// ---------------------------------------------------------------------------------------------
// FromCollection, WithHeadings, WithMapping
// ---------------------------------------------------------------------------------------------

#[derive(Clone, Serialize)]
struct Person {
    name: String,
    email: String,
}

#[derive(Clone)]
struct PeopleExport {
    people: Vec<Person>,
}

impl PeopleExport {
    fn new() -> Self {
        Self {
            people: vec![
                Person {
                    name: "Patrick Brouwers".into(),
                    email: "patrick@maatwebsite.nl".into(),
                },
                Person {
                    name: "Taylor Otwell".into(),
                    email: "taylor@laravel.com".into(),
                },
            ],
        }
    }
}

impl FromCollection for PeopleExport {
    type Row = Person;

    async fn collection(&self) -> laravel::Result<Vec<Person>> {
        Ok(self.people.clone())
    }
}

impl WithHeadings for PeopleExport {
    fn headings(&self) -> impl IntoRows {
        ["Name", "Email"]
    }
}

impl ShouldAutoSize for PeopleExport {}

impl Exportable for PeopleExport {
    fn file_name(&self) -> Option<String> {
        Some("people.xlsx".into())
    }
}

laravel_excel::export!(PeopleExport: FromCollection, WithHeadings, ShouldAutoSize);

#[laravel::test(app = common::create)]
async fn can_store_a_collection_export_and_read_it_back(_app: Application) -> laravel::Result<()> {
    let disk = common::disk().await?;

    assert!(Excel::store(&PeopleExport::new(), "people.xlsx").await?);

    disk.assert_exists("people.xlsx").await;
    let sheets = read_back("people.xlsx").await?;
    assert_eq!(
        rows(&sheets[0]),
        [
            text(&["Name", "Email"]),
            text(&["Patrick Brouwers", "patrick@maatwebsite.nl"]),
            text(&["Taylor Otwell", "taylor@laravel.com"]),
        ]
    );
    Ok(())
}

#[laravel::test(app = common::create)]
async fn can_store_csv_ods_and_tsv(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    Excel::store(&PeopleExport::new(), "people.csv").await?;
    assert_eq!(
        String::from_utf8(common::stored("people.csv").await?)?,
        "\"Name\",\"Email\"\n\"Patrick Brouwers\",\"patrick@maatwebsite.nl\"\n\"Taylor Otwell\",\"taylor@laravel.com\"\n"
    );

    Excel::store(&PeopleExport::new(), "people.tsv").await?;
    assert!(String::from_utf8(common::stored("people.tsv").await?)?.starts_with("\"Name\"\t\"Email\"\n"));

    Excel::store(&PeopleExport::new(), "people.ods").await?;
    let sheets = read_back("people.ods").await?;
    assert_eq!(rows(&sheets[0])[2], text(&["Taylor Otwell", "taylor@laravel.com"]));
    Ok(())
}

#[laravel::test(app = common::create)]
async fn an_unknown_extension_needs_a_writer_type(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let error = Excel::store(&PeopleExport::new(), "people").await.unwrap_err();
    assert_eq!(error.downcast_ref::<ExcelError>(), Some(&ExcelError::NoTypeDetected));

    Excel::store(&PeopleExport::new(), "people")
        .writer_type(Type::Csv)
        .await?;
    assert!(String::from_utf8(common::stored("people").await?)?.starts_with("\"Name\""));

    let error = Excel::store(&PeopleExport::new(), "people.xls").await.unwrap_err();
    assert!(error.to_string().contains("Xls format isn't supported for writing"));
    Ok(())
}

pub async fn download_people() -> laravel::Result<Download> {
    Excel::download(&PeopleExport::new(), "people.xlsx")
        .headers([("X-Export", "people")])
        .await
}

pub async fn download_people_by_default() -> laravel::Result<Download> {
    PeopleExport::new().download(None).await
}

fn with_routes() -> Application {
    common::configure()
        .with_routing(|routing, _| {
            routing.web(|route| {
                route.get("/people", download_people);
                route.get("/people-default", download_people_by_default);
            });
        })
        .create()
}

#[laravel::test(app = with_routes)]
async fn can_download_an_export(app: Application) -> laravel::Result<()> {
    let response = app.get("/people").await;
    response.assert_ok();
    let disposition = response.header("content-disposition").expect("a download");
    assert!(disposition.contains("attachment"));
    assert!(disposition.contains("people.xlsx"));
    assert_eq!(response.header("x-export"), Some("people"));
    assert_eq!(
        response.header("content-type"),
        Some("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    );

    app.get("/people-default").await.assert_ok();
    Ok(())
}

#[laravel::test(app = common::create)]
async fn exportable_needs_a_file_name(_app: Application) {
    struct Unnamed;
    impl FromArray for Unnamed {
        type Row = Vec<i32>;

        fn array(&self) -> Vec<Vec<i32>> {
            vec![vec![1]]
        }
    }
    impl Exportable for Unnamed {}
    laravel_excel::export!(Unnamed: FromArray);

    let error = Unnamed.download(None).await.unwrap_err();
    assert_eq!(error.downcast_ref::<ExcelError>(), Some(&ExcelError::NoFilenameGiven));
    let error = Unnamed.store(None).await.unwrap_err();
    assert_eq!(
        error.downcast_ref::<ExcelError>(),
        Some(&ExcelError::NoExportFilePathGiven)
    );
}

struct MappedExport;

impl FromArray for MappedExport {
    type Row = (u32, &'static str);

    fn array(&self) -> Vec<(u32, &'static str)> {
        vec![(1, "a"), (2, "b")]
    }
}

impl WithMapping<(u32, &'static str)> for MappedExport {
    fn map(&self, (id, name): (u32, &'static str)) -> impl IntoRows {
        // Several rows for one item, like returning an array of arrays in PHP.
        vec![
            vec![Value::from(id), Value::from(name.to_uppercase())],
            vec![Value::Null, Value::from("-")],
        ]
    }
}

laravel_excel::export!(MappedExport: FromArray, WithMapping);

#[laravel::test(app = common::create)]
async fn mapping_can_return_several_rows(_app: Application) -> laravel::Result<()> {
    let csv = String::from_utf8(Excel::raw(&MappedExport, Type::Csv).await?)?;
    assert_eq!(csv, "\"1\",\"A\"\n\"\",\"-\"\n\"2\",\"B\"\n\"\",\"-\"\n");
    Ok(())
}

// ---------------------------------------------------------------------------------------------
// Values: strict null comparison, value binders, start cell
// ---------------------------------------------------------------------------------------------

struct ZeroExport;

impl FromArray for ZeroExport {
    type Row = Vec<Value>;

    fn array(&self) -> Vec<Vec<Value>> {
        vec![vec![
            Value::Int(0),
            Value::Null,
            Value::from(""),
            Value::from("0123"),
            Value::from("=1+1"),
        ]]
    }
}

laravel_excel::export!(ZeroExport: FromArray);

struct StrictZeroExport;

impl FromArray for StrictZeroExport {
    type Row = Vec<Value>;

    fn array(&self) -> Vec<Vec<Value>> {
        ZeroExport.array()
    }
}

impl WithStrictNullComparison for StrictZeroExport {}

laravel_excel::export!(StrictZeroExport: FromArray, WithStrictNullComparison);

#[laravel::test(app = common::create)]
async fn zeros_are_skipped_without_strict_null_comparison(_app: Application) -> laravel::Result<()> {
    let csv = String::from_utf8(Excel::raw(&ZeroExport, Type::Csv).await?)?;
    assert_eq!(csv, "\"\",\"\",\"\",\"0123\",\"=1+1\"\n");

    let csv = String::from_utf8(Excel::raw(&StrictZeroExport, Type::Csv).await?)?;
    assert_eq!(csv, "\"0\",\"\",\"\",\"0123\",\"=1+1\"\n");
    Ok(())
}

struct StartCellExport;

impl FromArray for StartCellExport {
    type Row = [&'static str; 2];

    fn array(&self) -> Vec<[&'static str; 2]> {
        vec![["a", "b"], ["c", "d"]]
    }
}

impl WithHeadings for StartCellExport {
    fn headings(&self) -> impl IntoRows {
        ["One", "Two"]
    }
}

impl WithCustomStartCell for StartCellExport {
    fn start_cell(&self) -> String {
        "B2".into()
    }
}

impl WithEvents for StartCellExport {
    fn before_writing(&self, event: &mut BeforeWriting<'_>) -> laravel::Result<()> {
        let sheet = event.spreadsheet.sheet(0).expect("a sheet");
        assert_eq!(sheet.get("B2")?, &Value::from("One"));
        assert_eq!(sheet.get("C3")?, &Value::from("b"));
        assert_eq!(sheet.get("B4")?, &Value::from("c"));
        assert!(!sheet.cell_exists(Coordinate::new(1, 1)));
        Ok(())
    }
}

laravel_excel::export!(StartCellExport: FromArray, WithHeadings, WithCustomStartCell, WithEvents);

#[laravel::test(app = common::create)]
async fn rows_start_at_the_custom_start_cell(_app: Application) -> laravel::Result<()> {
    Excel::raw(&StartCellExport, Type::Xlsx).await?;
    Ok(())
}

struct TextBinderExport;

impl FromArray for TextBinderExport {
    type Row = [&'static str; 2];

    fn array(&self) -> Vec<[&'static str; 2]> {
        vec![["12", "0012"]]
    }
}

impl ValueBinder for TextBinderExport {
    fn bind_value(&self, cell: Coordinate, value: Value) -> Value {
        if cell.column == 2 {
            return laravel_excel::StringValueBinder.bind_value(cell, value);
        }
        laravel_excel::DefaultValueBinder.bind_value(cell, value)
    }
}

impl WithCustomValueBinder for TextBinderExport {}

impl WithEvents for TextBinderExport {
    fn after_sheet(&self, event: &mut AfterSheet<'_>) -> laravel::Result<()> {
        assert_eq!(event.sheet.get("A1")?, &Value::Int(12));
        assert_eq!(event.sheet.get("B1")?, &Value::from("0012"));
        Ok(())
    }
}

laravel_excel::export!(TextBinderExport: FromArray, WithCustomValueBinder, WithEvents);

#[laravel::test(app = common::create)]
async fn a_custom_value_binder_decides_the_types(_app: Application) -> laravel::Result<()> {
    Excel::raw(&TextBinderExport, Type::Xlsx).await?;
    Ok(())
}

// ---------------------------------------------------------------------------------------------
// CSV settings
// ---------------------------------------------------------------------------------------------

struct CsvExport {
    settings: CsvExportSettings,
}

impl FromArray for CsvExport {
    type Row = [&'static str; 2];

    fn array(&self) -> Vec<[&'static str; 2]> {
        vec![["A1", "€ŠšŽžŒœŸ"], ["A2", "åßàèòìù"]]
    }
}

impl WithCustomCsvSettings for CsvExport {
    fn csv_settings(&self) -> CsvExportSettings {
        self.settings.clone()
    }
}

laravel_excel::export!(CsvExport: FromArray, WithCustomCsvSettings);

#[laravel::test(app = common::create)]
async fn can_store_csv_export_with_custom_settings(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let export = CsvExport {
        settings: CsvExportSettings {
            delimiter: ";".into(),
            enclosure: String::new(),
            use_bom: true,
            include_separator_line: true,
            ..Default::default()
        },
    };

    Excel::store(&export, "custom-csv.csv").await?;

    let contents = common::stored("custom-csv.csv").await?;
    assert!(contents.starts_with(b"\xEF\xBB\xBF"));
    let contents = String::from_utf8(contents[3..].to_vec())?;
    assert_eq!(contents, "sep=;\nA1;€ŠšŽžŒœŸ\nA2;åßàèòìù\n");
    Ok(())
}

#[laravel::test(app = common::create)]
async fn can_store_csv_export_with_custom_encoding(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let export = CsvExport {
        settings: CsvExportSettings {
            delimiter: ";".into(),
            enclosure: String::new(),
            include_separator_line: true,
            output_encoding: "ISO-8859-15".into(),
            ..Default::default()
        },
    };

    Excel::store(&export, "custom-csv-iso.csv").await?;

    let contents = common::stored("custom-csv-iso.csv").await?;
    assert!(std::str::from_utf8(&contents).is_err());
    let (decoded, _, errors) = laravel_excel_test_encoding::decode(&contents);
    assert!(!errors);
    assert_eq!(decoded, "sep=;\nA1;€ŠšŽžŒœŸ\nA2;åßàèòìù\n");
    Ok(())
}

mod laravel_excel_test_encoding {
    /// Decodes ISO-8859-15 by hand, since the tests don't depend on an encoding crate.
    pub fn decode(bytes: &[u8]) -> (String, (), bool) {
        let text = bytes
            .iter()
            .map(|byte| match byte {
                0xA4 => '€',
                0xA6 => 'Š',
                0xA8 => 'š',
                0xB4 => 'Ž',
                0xB8 => 'ž',
                0xBC => 'Œ',
                0xBD => 'œ',
                0xBE => 'Ÿ',
                other => char::from(*other),
            })
            .collect();
        (text, (), false)
    }
}

#[laravel::test(app = common::create)]
async fn excel_compatibility_uses_semicolons_and_a_bom(_app: Application) -> laravel::Result<()> {
    let export = CsvExport {
        settings: CsvExportSettings {
            excel_compatibility: true,
            ..Default::default()
        },
    };
    let contents = Excel::raw(&export, Type::Csv).await?;
    assert!(contents.starts_with(b"\xEF\xBB\xBFsep=;\r\n\"A1\";"));
    Ok(())
}

// ---------------------------------------------------------------------------------------------
// Sheets, styles, events
// ---------------------------------------------------------------------------------------------

struct InvoicesSheet {
    month: u32,
}

impl FromArray for InvoicesSheet {
    type Row = Vec<u32>;

    fn array(&self) -> Vec<Vec<u32>> {
        vec![vec![self.month, 100], vec![self.month, 200]]
    }
}

impl WithTitle for InvoicesSheet {
    fn title(&self) -> String {
        format!("Month: {}", self.month)
    }
}

laravel_excel::export!(InvoicesSheet: FromArray, WithTitle);

struct InvoicesExport;

impl WithMultipleSheets for InvoicesExport {
    fn sheets(&self) -> Sheets {
        (1..=3).fold(Sheets::new(), |sheets, month| sheets.sheet(InvoicesSheet { month }))
    }
}

impl WithProperties for InvoicesExport {
    fn properties(&self) -> Properties {
        Properties {
            creator: Some("Patrick Brouwers".into()),
            ..Default::default()
        }
    }
}

impl WithEvents for InvoicesExport {
    fn before_export(&self, event: &mut BeforeExport<'_>) -> laravel::Result<()> {
        assert_eq!(
            event.spreadsheet.properties.creator.as_deref(),
            Some("Patrick Brouwers")
        );
        Ok(())
    }

    fn before_writing(&self, event: &mut BeforeWriting<'_>) -> laravel::Result<()> {
        let titles: Vec<&str> = event.spreadsheet.sheets().iter().map(Worksheet::title).collect();
        assert_eq!(titles, ["Month 1", "Month 2", "Month 3"]);
        Ok(())
    }
}

laravel_excel::export!(InvoicesExport: WithMultipleSheets, WithProperties, WithEvents);

#[laravel::test(app = common::create)]
async fn can_export_multiple_sheets(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    Excel::store(&InvoicesExport, "invoices.xlsx").await?;

    let sheets = read_back("invoices.xlsx").await?;
    assert_eq!(sheets.len(), 3);
    assert_eq!(
        rows(&sheets[2]),
        [
            vec![Value::Int(3), Value::Int(100)],
            vec![Value::Int(3), Value::Int(200)]
        ]
    );
    Ok(())
}

struct StyledExport;

impl FromArray for StyledExport {
    type Row = (&'static str, f64);

    fn array(&self) -> Vec<(&'static str, f64)> {
        vec![("a", 1.5), ("b", 2.25)]
    }
}

impl WithHeadings for StyledExport {
    fn headings(&self) -> impl IntoRows {
        ["Name", "Amount"]
    }
}

impl WithColumnFormatting for StyledExport {
    fn column_formats(&self) -> Vec<(&str, &str)> {
        vec![("B", number_format::FORMAT_NUMBER_00)]
    }
}

impl WithStyles for StyledExport {
    fn styles(&self, sheet: &mut Worksheet) -> Vec<(String, Style)> {
        sheet.merge_cells("D1:E1").unwrap();
        vec![
            ("1".into(), Style::new().bold()),
            ("A2".into(), Style::new().italic().horizontal(Horizontal::Center)),
        ]
    }
}

impl WithColumnWidths for StyledExport {
    fn column_widths(&self) -> Vec<(&str, f64)> {
        vec![("A", 55.0)]
    }
}

impl ShouldAutoSize for StyledExport {}

impl WithFreezePane for StyledExport {
    fn freeze_pane(&self) -> String {
        "A2".into()
    }
}

impl WithTabColor for StyledExport {
    fn tab_color(&self) -> String {
        "FF0000".into()
    }
}

impl WithSheetProtection for StyledExport {
    fn sheet_protection(&self) -> Option<String> {
        Some("secret".into())
    }
}

impl WithPageBreaks for StyledExport {
    fn page_breaks(&self) -> Vec<u32> {
        vec![2]
    }
}

impl WithPrintArea for StyledExport {
    fn print_area(&self) -> String {
        "A1:B3".into()
    }
}

impl WithBackgroundColor for StyledExport {
    fn background_color(&self) -> String {
        "EEEEEE".into()
    }
}

impl WithEvents for StyledExport {
    fn after_sheet(&self, event: &mut AfterSheet<'_>) -> laravel::Result<()> {
        let sheet = &mut *event.sheet;
        assert_eq!(sheet.effective_style(Coordinate::new(1, 1)).font.bold, Some(true));
        assert_eq!(sheet.effective_style(Coordinate::new(2, 1)).font.bold, Some(true));
        assert_eq!(sheet.effective_style(Coordinate::new(1, 2)).font.italic, Some(true));
        assert_eq!(
            sheet.effective_style(Coordinate::new(2, 3)).number_format.as_deref(),
            Some("0.00")
        );
        assert_eq!(sheet.column_dimension("A")?.width, Some(55.0));
        assert!(!sheet.column_dimension("A")?.auto_size);
        assert!(sheet.column_dimension("B")?.auto_size);
        assert_eq!(sheet.frozen_pane(), Some("A2"));
        assert_eq!(sheet.tab_color(), Some("FF0000"));
        assert_eq!(sheet.protection(), Some(Some("secret")));
        assert_eq!(sheet.page_breaks(), [2]);
        assert_eq!(sheet.print_area(), Some("A1:B3"));
        sheet.set_auto_filter("A1:B3")?;
        Ok(())
    }
}

laravel_excel::export!(
    StyledExport: FromArray,
    WithHeadings,
    WithColumnFormatting,
    WithStyles,
    WithColumnWidths,
    ShouldAutoSize,
    WithFreezePane,
    WithTabColor,
    WithSheetProtection,
    WithPageBreaks,
    WithPrintArea,
    WithBackgroundColor,
    WithEvents,
);

#[laravel::test(app = common::create)]
async fn sheets_get_their_formats_styles_and_settings(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    Excel::store(&StyledExport, "styled.xlsx").await?;
    Excel::store(&StyledExport, "styled.ods").await?;

    let sheets = read_back("styled.xlsx").await?;
    assert_eq!(rows(&sheets[0])[1], [Value::from("a"), Value::Float(1.5)]);
    Ok(())
}

fn with_listener() -> Application {
    common::configure_with(ExcelServiceProvider::new().on_after_sheet(|event| {
        event.sheet.set("Z1", "listened")?;
        Ok(())
    }))
    .create()
}

#[laravel::test(app = with_listener)]
async fn global_listeners_run_for_every_export(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    Excel::store(&PeopleExport::new(), "people.xlsx").await?;

    let sheets = read_back("people.xlsx").await?;
    assert_eq!(sheets[0][0].values().last(), Some(&Value::from("listened")));
    Ok(())
}

// ---------------------------------------------------------------------------------------------
// FromQuery, FromIterator, FromGenerator, queued exports
// ---------------------------------------------------------------------------------------------

#[derive(Clone, Default, Serialize, Deserialize)]
struct UsersExport {
    chunk_size: Option<u64>,
}

impl FromQuery for UsersExport {
    type Model = User;

    fn query(&self) -> laravel::db::Builder<User> {
        User::query()
    }
}

impl WithMapping<User> for UsersExport {
    fn map(&self, user: User) -> impl IntoRows {
        (user.id, user.name, user.email)
    }
}

impl WithCustomChunkSize for UsersExport {
    fn chunk_size(&self) -> u64 {
        self.chunk_size.unwrap_or(1000)
    }
}

impl ShouldQueue for UsersExport {}

laravel_excel::export!(UsersExport: FromQuery, WithMapping, WithCustomChunkSize, Queueable);

#[derive(Clone, Default, Serialize, Deserialize)]
struct QueuedUsersExport;

impl FromQuery for QueuedUsersExport {
    type Model = User;

    fn query(&self) -> laravel::db::Builder<User> {
        User::query()
    }
}

impl WithMapping<User> for QueuedUsersExport {
    fn map(&self, user: User) -> impl IntoRows {
        [user.name, user.email]
    }
}

impl WithHeadings for QueuedUsersExport {
    fn headings(&self) -> impl IntoRows {
        ["Name", "Email"]
    }
}

impl WithCustomChunkSize for QueuedUsersExport {
    fn chunk_size(&self) -> u64 {
        2
    }
}

impl ShouldQueue for QueuedUsersExport {}

laravel_excel::export!(
    QueuedUsersExport: FromQuery,
    WithMapping,
    WithHeadings,
    WithCustomChunkSize,
    ShouldQueue,
);

async fn seed_users() -> laravel::Result<()> {
    for index in 1..=5 {
        create_user(&format!("User {index}"), &format!("user{index}@example.com")).await?;
    }
    Ok(())
}

#[laravel::test(app = common::create)]
async fn can_export_from_a_query_in_chunks(_app: Application) -> laravel::Result<()> {
    seed_users().await?;

    let export = UsersExport { chunk_size: Some(2) };
    let csv = String::from_utf8(Excel::raw(&export, Type::Csv).await?)?;

    let lines: Vec<&str> = csv.lines().collect();
    assert_eq!(lines.len(), 5);
    assert_eq!(lines[0], "\"1\",\"User 1\",\"user1@example.com\"");
    assert_eq!(lines[4], "\"5\",\"User 5\",\"user5@example.com\"");
    Ok(())
}

#[laravel::test(app = common::create)]
async fn can_queue_an_export(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    seed_users().await?;

    // `Queueable` lets `queue()` queue the export; the tests' `sync` connection runs it now.
    let queued = Excel::queue(&UsersExport { chunk_size: Some(2) }, "queued.xlsx").await?;
    assert!(matches!(queued, laravel_excel::Queued::Chain(_)));
    let sheets = read_back("queued.xlsx").await?;
    assert_eq!(sheets[0].len(), 5);

    // `ShouldQueue` makes `store()` queue it.
    assert!(Excel::store(&QueuedUsersExport, "store-queued.csv").await?);
    let csv = String::from_utf8(common::stored("store-queued.csv").await?)?;
    assert_eq!(csv.lines().count(), 6);
    assert!(csv.starts_with("\"Name\",\"Email\"\n\"User 1\""));
    Ok(())
}

#[laravel::test(app = common::create)]
async fn queueing_needs_a_queueable_export(_app: Application) -> laravel::Result<()> {
    let error = Excel::queue(&PeopleExport::new(), "people.xlsx").await.unwrap_err();
    assert!(matches!(
        error.downcast_ref::<ExcelError>(),
        Some(ExcelError::NotRegistered { kind: "export", .. })
    ));
    Ok(())
}

struct CountingExport;

impl FromIterator for CountingExport {
    type Row = [u32; 2];

    fn iterator(&self) -> impl Iterator<Item = [u32; 2]> + Send {
        (1..=3).map(|n| [n, n * n])
    }
}

laravel_excel::export!(CountingExport: FromIterator);

struct StreamingExport;

impl FromGenerator for StreamingExport {
    type Row = (String,);

    fn generator(&self) -> impl Stream<Item = laravel::Result<(String,)>> + Send {
        futures_util::stream::iter((1..=3).map(|n| Ok((format!("row {n}"),))))
    }
}

laravel_excel::export!(StreamingExport: FromGenerator);

#[laravel::test(app = common::create)]
async fn can_export_iterators_and_streams(_app: Application) -> laravel::Result<()> {
    let csv = String::from_utf8(Excel::raw(&CountingExport, Type::Csv).await?)?;
    assert_eq!(csv, "\"1\",\"1\"\n\"2\",\"4\"\n\"3\",\"9\"\n");

    let csv = String::from_utf8(Excel::raw(&StreamingExport, Type::Csv).await?)?;
    assert_eq!(csv, "\"row 1\"\n\"row 2\"\n\"row 3\"\n");
    Ok(())
}

// ---------------------------------------------------------------------------------------------
// FromView
// ---------------------------------------------------------------------------------------------

struct ViewExport;

impl FromView for ViewExport {
    fn view(&self) -> laravel::view::View {
        laravel::view::view(
            "tests::users",
            laravel::view::data! { users => vec![("Patrick", "patrick@maatwebsite.nl"), ("Taylor", "taylor@laravel.com")] },
        )
    }
}

laravel_excel::export!(ViewExport: FromView);

struct ConflictingExport;

impl FromView for ConflictingExport {
    fn view(&self) -> laravel::view::View {
        ViewExport.view()
    }
}

impl FromArray for ConflictingExport {
    type Row = Vec<i32>;

    fn array(&self) -> Vec<Vec<i32>> {
        Vec::new()
    }
}

laravel_excel::export!(ConflictingExport: FromView, FromArray);

#[laravel::test(app = common::create)]
async fn can_export_a_view(_app: Application) -> laravel::Result<()> {
    let csv = String::from_utf8(Excel::raw(&ViewExport, Type::Csv).await?)?;
    assert_eq!(
        csv,
        "\"Name\",\"Email\"\n\"Patrick\",\"patrick@maatwebsite.nl\"\n\"Taylor\",\"taylor@laravel.com\"\n"
    );

    let error = Excel::raw(&ConflictingExport, Type::Csv).await.unwrap_err();
    assert_eq!(
        error.downcast_ref::<ExcelError>(),
        Some(&ExcelError::QueryOrCollectionAndView)
    );
    Ok(())
}

#[laravel::test(app = common::create)]
async fn make_export_refuses_an_invalid_name(app: Application) {
    app.command("make:export Users-Export").await.assert_failed();
    app.command("make:import 'Users Import'").await.assert_failed();
}
