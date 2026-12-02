mod common;

use std::sync::Mutex;
use std::sync::atomic::{AtomicUsize, Ordering};

use common::{Group, User, create_user};
use laravel::model::{IntoRow, row};
use laravel::storage;
use laravel::testing::prelude::*;
use laravel::validation::{Rule, Rules};
use laravel_excel::concerns::*;
use laravel_excel::events::AfterChunk;
use laravel_excel::{
    Excel, ExcelError, Failure, Failures, HeadingRowImport, Importable, SheetKey, ValidationException,
};
use serde::{Deserialize, Serialize};

fn values(row: &Row) -> Vec<Value> {
    row.values().cloned().collect()
}

fn text(values: &[&str]) -> Vec<Value> {
    values.iter().map(|value| Value::from(*value)).collect()
}

// ---------------------------------------------------------------------------------------------
// ToModel
// ---------------------------------------------------------------------------------------------

#[derive(Default)]
struct UsersImport;

impl ToModel for UsersImport {
    type Model = User;

    fn model(&self, row: Row) -> impl IntoIterator<Item = impl IntoRow<User>> {
        Some(row!(User {
            name: row[0].to_text(),
            email: row[1].to_text(),
            password: "secret",
        }))
    }
}

impl Importable for UsersImport {}

laravel_excel::import!(UsersImport: ToModel);

#[laravel::test(app = common::create)]
async fn can_import_each_row_to_model(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    UsersImport.import(Some("import-users.xlsx".into())).await?;

    let users = User::query().order_by(User::id).get().await?;
    assert_eq!(users.len(), 2);
    assert_eq!(users[0].name, "Patrick Brouwers");
    assert_eq!(users[0].email, "patrick@maatwebsite.nl");
    assert_eq!(users[1].name, "Taylor Otwell");
    assert_eq!(users[1].email, "taylor@laravel.com");
    Ok(())
}

#[laravel::test(app = common::create)]
async fn importing_without_a_file_path_fails(_app: Application) {
    let error = UsersImport.import(None).await.unwrap_err();
    assert_eq!(
        error.downcast_ref::<ExcelError>(),
        Some(&ExcelError::NoImportFilePathGiven)
    );
}

#[laravel::test(app = common::create)]
async fn a_missing_file_fails(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let error = Excel::import(&UsersImport, "missing.xlsx").await.unwrap_err();
    assert_eq!(
        error.to_string(),
        "File [missing.xlsx] does not exist and can therefore not be imported."
    );
    Ok(())
}

struct HeadingUsersImport {
    heading_row: u32,
}

impl ToModel for HeadingUsersImport {
    type Model = User;

    fn model(&self, row: Row) -> impl IntoIterator<Item = impl IntoRow<User>> {
        Some(row!(User {
            name: row["name"].to_text(),
            email: row["email"].to_text(),
            password: "secret",
        }))
    }
}

impl WithHeadingRow for HeadingUsersImport {
    fn heading_row(&self) -> u32 {
        self.heading_row
    }
}

laravel_excel::import!(HeadingUsersImport: ToModel, WithHeadingRow);

#[laravel::test(app = common::create)]
async fn can_import_each_row_to_model_with_heading_row(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    Excel::import(
        &HeadingUsersImport { heading_row: 1 },
        "import-users-with-headings.xlsx",
    )
    .await?;

    let names: Vec<String> = User::query().order_by(User::id).pluck(User::name).await?;
    assert_eq!(names, ["Patrick Brouwers", "Taylor Otwell"]);
    Ok(())
}

#[laravel::test(app = common::create)]
async fn a_failed_import_rolls_back_its_transaction(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    create_user("Taylor Otwell", "taylor@laravel.com").await?;

    // The second row's email already exists, so the whole import rolls back.
    let _ = Excel::import(
        &HeadingUsersImport { heading_row: 1 },
        "import-users-with-headings.xlsx",
    )
    .await
    .unwrap_err();

    assert_eq!(User::query().count().await?, 1);
    Ok(())
}

struct DifferentHeadingRowImport;

impl ToModel for DifferentHeadingRowImport {
    type Model = User;

    fn model(&self, row: Row) -> impl IntoIterator<Item = impl IntoRow<User>> {
        Some(row!(User {
            name: row["name"].to_text(),
            email: row["email"].to_text(),
            password: "secret",
        }))
    }
}

impl WithHeadingRow for DifferentHeadingRowImport {
    fn heading_row(&self) -> u32 {
        4
    }
}

laravel_excel::import!(DifferentHeadingRowImport: ToModel, WithHeadingRow);

#[laravel::test(app = common::create)]
async fn can_import_with_a_different_heading_row(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    Excel::import(
        &DifferentHeadingRowImport,
        "import-users-with-different-heading-row.xlsx",
    )
    .await?;

    let emails: Vec<String> = User::query().order_by(User::id).pluck(User::email).await?;
    assert_eq!(emails, ["patrick@maatwebsite.nl", "taylor@laravel.com"]);
    Ok(())
}

struct GroupsImport {
    batch: usize,
}

impl ToModel for GroupsImport {
    type Model = Group;

    fn model(&self, row: Row) -> impl IntoIterator<Item = impl IntoRow<Group>> {
        Some(row!(Group { name: row[0].to_text() }))
    }
}

impl WithBatchInserts for GroupsImport {
    fn batch_size(&self) -> usize {
        self.batch
    }
}

laravel_excel::import!(GroupsImport: ToModel, WithBatchInserts);

#[laravel::test(app = common::create)]
async fn can_import_to_model_in_batches(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    Excel::import(&GroupsImport { batch: 1000 }, "import-batches.xlsx").await?;

    assert_eq!(Group::query().count().await?, 5000);
    Ok(())
}

// ---------------------------------------------------------------------------------------------
// ToArray, ToCollection, OnEachRow
// ---------------------------------------------------------------------------------------------

#[derive(Default)]
struct ArrayImport {
    rows: Mutex<Vec<Vec<Row>>>,
}

impl ToArray for ArrayImport {
    async fn array(&self, rows: Vec<Row>) -> laravel::Result<()> {
        self.rows.lock().unwrap().push(rows);
        Ok(())
    }
}

laravel_excel::import!(ArrayImport: ToArray);

#[laravel::test(app = common::create)]
async fn can_import_to_array(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let import = ArrayImport::default();

    Excel::import(&import, "import.xlsx").await?;

    let sheets = import.rows.into_inner().unwrap();
    assert_eq!(sheets.len(), 1);
    assert_eq!(
        sheets[0].iter().map(values).collect::<Vec<_>>(),
        [text(&["test", "test"]), text(&["test", "test"])]
    );
    assert_eq!(sheets[0][1].row_number(), 2);
    Ok(())
}

#[derive(Default)]
struct HeadingArrayImport {
    rows: Mutex<Vec<Row>>,
}

impl ToArray for HeadingArrayImport {
    async fn array(&self, rows: Vec<Row>) -> laravel::Result<()> {
        self.rows.lock().unwrap().extend(rows);
        Ok(())
    }
}

impl WithHeadingRow for HeadingArrayImport {}

laravel_excel::import!(HeadingArrayImport: ToArray, WithHeadingRow);

#[derive(Debug, PartialEq, Deserialize)]
struct UserRow {
    name: String,
    email: String,
}

#[laravel::test(app = common::create)]
async fn can_import_to_array_with_heading_row(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let import = HeadingArrayImport::default();

    Excel::import(&import, "import-users-with-headings.xlsx").await?;

    let rows = import.rows.into_inner().unwrap();
    let users: Vec<UserRow> = rows.iter().map(Row::deserialize).collect::<laravel::Result<_>>()?;
    assert_eq!(
        users,
        [
            UserRow {
                name: "Patrick Brouwers".into(),
                email: "patrick@maatwebsite.nl".into(),
            },
            UserRow {
                name: "Taylor Otwell".into(),
                email: "taylor@laravel.com".into(),
            },
        ]
    );
    Ok(())
}

#[laravel::test(app = common::create)]
async fn can_import_empty_rows_with_header(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let import = HeadingArrayImport::default();

    Excel::import(&import, "import-empty-users-with-headings.xlsx").await?;

    assert!(import.rows.into_inner().unwrap().is_empty());
    Ok(())
}

#[derive(Default)]
struct EachRowImport {
    called: AtomicUsize,
}

impl OnEachRow for EachRowImport {
    async fn on_row(&self, row: Row) -> laravel::Result<()> {
        assert_eq!(values(&row), text(&["test", "test"]));
        assert_eq!(row[0], Value::from("test"));
        self.called.fetch_add(1, Ordering::SeqCst);
        Ok(())
    }
}

laravel_excel::import!(EachRowImport: OnEachRow);

#[laravel::test(app = common::create)]
async fn can_import_each_row_individually(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let import = EachRowImport::default();

    Excel::import(&import, "import.xlsx").await?;

    assert_eq!(import.called.load(Ordering::SeqCst), 2);
    Ok(())
}

#[derive(Default)]
struct EmptyRowsImport {
    rows: Mutex<Vec<Row>>,
}

impl ToCollection for EmptyRowsImport {
    async fn collection(&self, rows: Vec<Row>) -> laravel::Result<()> {
        self.rows.lock().unwrap().extend(rows);
        Ok(())
    }
}

impl SkipsEmptyRows for EmptyRowsImport {}

laravel_excel::import!(EmptyRowsImport: ToCollection, SkipsEmptyRows);

#[laravel::test(app = common::create)]
async fn skips_empty_rows(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let import = EmptyRowsImport::default();

    Excel::import(&import, "import-empty-rows.xlsx").await?;

    let rows = import.rows.into_inner().unwrap();
    assert_eq!(
        rows.iter().map(values).collect::<Vec<_>>(),
        [
            text(&["Test1", "Test2"]),
            text(&["Test3", "Test4"]),
            text(&["Test5", "Test6"])
        ]
    );
    Ok(())
}

#[derive(Default)]
struct GroupedImport {
    rows: Mutex<Vec<Row>>,
}

impl ToArray for GroupedImport {
    async fn array(&self, rows: Vec<Row>) -> laravel::Result<()> {
        self.rows.lock().unwrap().extend(rows);
        Ok(())
    }
}

impl WithHeadingRow for GroupedImport {}
impl WithGroupedHeadingRow for GroupedImport {}

laravel_excel::import!(GroupedImport: ToArray, WithGroupedHeadingRow);

#[laravel::test(app = common::create)]
async fn can_import_grouped_headers(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let import = GroupedImport::default();

    Excel::import(&import, "import-users-with-grouped-headers.xlsx").await?;

    let rows = import.rows.into_inner().unwrap();
    assert_eq!(rows.len(), 1);
    assert_eq!(rows[0]["name"], Value::from("Patrick Brouwers"));
    assert_eq!(rows[0]["email"], Value::from("patrick@maatwebsite.nl"));
    assert_eq!(rows[0]["options"], Value::Array(text(&["laravel", "excel"])));
    Ok(())
}

// ---------------------------------------------------------------------------------------------
// Formulas, mapped cells, limits
// ---------------------------------------------------------------------------------------------

#[derive(Default)]
struct FormulasImport {
    rows: Mutex<Vec<Row>>,
}

impl ToArray for FormulasImport {
    async fn array(&self, rows: Vec<Row>) -> laravel::Result<()> {
        self.rows.lock().unwrap().extend(rows);
        Ok(())
    }
}

laravel_excel::import!(FormulasImport: ToArray);

#[derive(Default)]
struct CalculatedFormulasImport {
    rows: Mutex<Vec<Row>>,
}

impl ToArray for CalculatedFormulasImport {
    async fn array(&self, rows: Vec<Row>) -> laravel::Result<()> {
        self.rows.lock().unwrap().extend(rows);
        Ok(())
    }
}

impl WithCalculatedFormulas for CalculatedFormulasImport {}

laravel_excel::import!(CalculatedFormulasImport: ToArray, WithCalculatedFormulas);

#[laravel::test(app = common::create)]
async fn formulas_are_read_as_formulas_unless_calculated(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    let import = FormulasImport::default();
    Excel::import(&import, "import-formulas.xlsx").await?;
    assert_eq!(import.rows.into_inner().unwrap()[0][0], Value::from("=1+1"));

    let import = CalculatedFormulasImport::default();
    Excel::import(&import, "import-formulas.xlsx").await?;
    assert_eq!(import.rows.into_inner().unwrap()[0][0], Value::Int(2));
    Ok(())
}

#[derive(Default)]
struct MappedCellsImport {
    rows: Mutex<Vec<Row>>,
}

impl ToArray for MappedCellsImport {
    async fn array(&self, rows: Vec<Row>) -> laravel::Result<()> {
        self.rows.lock().unwrap().extend(rows);
        Ok(())
    }
}

impl WithMappedCells for MappedCellsImport {
    fn mapping(&self) -> Vec<(&str, &str)> {
        vec![("name", "B1"), ("email", "B2")]
    }
}

laravel_excel::import!(MappedCellsImport: ToArray, WithMappedCells);

#[laravel::test(app = common::create)]
async fn can_import_with_references_to_cells(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let import = MappedCellsImport::default();

    Excel::import(&import, "mapped-import.xlsx").await?;

    let rows = import.rows.into_inner().unwrap();
    assert_eq!(rows.len(), 1);
    assert_eq!(rows[0]["name"], Value::from("Patrick Brouwers"));
    assert_eq!(rows[0]["email"], Value::from("patrick@maatwebsite.nl"));
    Ok(())
}

struct LimitedImport;

impl WithStartRow for LimitedImport {
    fn start_row(&self) -> u32 {
        2
    }
}

impl WithLimit for LimitedImport {
    fn limit(&self) -> u32 {
        1
    }
}

laravel_excel::import!(LimitedImport: WithStartRow, WithLimit);

#[laravel::test(app = common::create)]
async fn start_row_and_limit_choose_the_rows(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    let sheets = Excel::to_array(&LimitedImport, "import-users.xlsx").await?;

    assert_eq!(sheets.len(), 1);
    assert_eq!(sheets[0].len(), 1);
    assert_eq!(values(&sheets[0][0]), text(&["Taylor Otwell", "taylor@laravel.com"]));
    Ok(())
}

#[laravel::test(app = common::create)]
async fn heading_row_import_reads_the_formatted_headings(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    let headings = HeadingRowImport::default()
        .to_array(Some("import-users-with-headings.xlsx".into()))
        .await?;
    assert_eq!(values(&headings[0][0]), text(&["name", "email"]));

    // CSV delimiters are detected...
    let headings = HeadingRowImport::default()
        .to_array(Some("csv-with-other-delimiter.csv".into()))
        .await?;
    assert_eq!(values(&headings[0][0]), text(&["a1", "b1"]));
    let headings = HeadingRowImport::default()
        .to_array(Some("csv-with-comma.csv".into()))
        .await?;
    assert_eq!(values(&headings[0][0]), text(&["a1", "b1"]));
    Ok(())
}

#[laravel::test(app = common::create)]
async fn can_read_tsv_files(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    let headings = HeadingRowImport::default()
        .to_array(Some("import-titles.tsv".into()))
        .await?;
    assert_eq!(
        values(&headings[0][0])[..3],
        text(&["tconst", "titletype", "primarytitle"])
    );
    Ok(())
}

struct CsvSettingsImport;

impl WithCustomCsvSettings for CsvSettingsImport {
    fn csv_import_settings(&self) -> laravel_excel::CsvImportSettings {
        laravel_excel::CsvImportSettings {
            delimiter: Some(";".into()),
            enclosure: String::new(),
            input_encoding: "UTF-8".into(),
            ..Default::default()
        }
    }
}

laravel_excel::import!(CsvSettingsImport: WithCustomCsvSettings);

#[laravel::test(app = common::create)]
async fn can_read_csv_with_custom_settings(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    let sheets = Excel::to_array(&CsvSettingsImport, "csv-with-other-delimiter.csv").await?;

    assert_eq!(
        sheets[0].iter().map(values).collect::<Vec<_>>(),
        [text(&["A1", "B1"]), text(&["A2", "B2"])]
    );
    Ok(())
}

// ---------------------------------------------------------------------------------------------
// Validation
// ---------------------------------------------------------------------------------------------

#[derive(Default)]
struct ValidatedImport {
    failures: Failures,
    skips: bool,
}

impl ToModel for ValidatedImport {
    type Model = User;

    fn model(&self, row: Row) -> impl IntoIterator<Item = impl IntoRow<User>> {
        Some(row!(User {
            name: row["name"].to_text(),
            email: row["email"].to_text(),
            password: "secret",
        }))
    }
}

impl WithHeadingRow for ValidatedImport {}

impl WithValidation for ValidatedImport {
    fn rules(&self) -> Rules {
        Rules::new().field("email", [Rule::required(), Rule::email()])
    }
}

impl SkipsOnFailure for ValidatedImport {
    fn on_failure(&self, failures: Vec<Failure>) {
        assert!(self.skips);
        self.failures.on_failure(failures);
    }
}

laravel_excel::import!(ValidatedImport: ToModel, WithHeadingRow, WithValidation, SkipsOnFailure);

#[derive(Default)]
struct StrictImport;

impl ToModel for StrictImport {
    type Model = User;

    fn model(&self, row: Row) -> impl IntoIterator<Item = impl IntoRow<User>> {
        Some(row!(User {
            name: row["name"].to_text(),
            email: row["email"].to_text(),
            password: "secret",
        }))
    }
}

impl WithHeadingRow for StrictImport {}

impl WithValidation for StrictImport {
    fn rules(&self) -> Rules {
        Rules::new().field("email", [Rule::required(), Rule::email()])
    }
}

laravel_excel::import!(StrictImport: ToModel, WithHeadingRow, WithValidation);

const INVALID_USERS: &str = "name,email\nPatrick,patrick@maatwebsite.nl\nTaylor,not-an-email\n";

#[laravel::test(app = common::create)]
async fn invalid_rows_stop_the_import(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    storage::put("users.csv", INVALID_USERS).await?;

    let error = Excel::import(&StrictImport, "users.csv").await.unwrap_err();

    let exception = error
        .downcast_ref::<ValidationException>()
        .expect("a validation exception");
    assert_eq!(exception.failures().len(), 1);
    assert_eq!(exception.failures()[0].row(), 3);
    assert_eq!(exception.failures()[0].attribute(), "email");
    assert_eq!(User::query().count().await?, 0);
    Ok(())
}

#[laravel::test(app = common::create)]
async fn skips_on_failure_keeps_the_valid_rows(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    storage::put("users.csv", INVALID_USERS).await?;
    let import = ValidatedImport {
        skips: true,
        ..Default::default()
    };

    Excel::import(&import, "users.csv").await?;

    let failures = import.failures.failures();
    assert_eq!(failures.len(), 1);
    assert_eq!(failures[0].row(), 3);
    assert_eq!(failures[0].values()["email"], Value::from("not-an-email"));
    let emails: Vec<String> = User::query().pluck(User::email).await?;
    assert_eq!(emails, ["patrick@maatwebsite.nl"]);
    Ok(())
}

// ---------------------------------------------------------------------------------------------
// Upserts, chunks, multiple sheets
// ---------------------------------------------------------------------------------------------

struct UpsertImport;

impl ToModel for UpsertImport {
    type Model = User;

    fn model(&self, row: Row) -> impl IntoIterator<Item = impl IntoRow<User>> {
        Some(row!(User {
            name: row[0].to_text(),
            email: row[1].to_text(),
            password: "secret",
        }))
    }
}

impl WithUpserts for UpsertImport {
    fn unique_by(&self) -> Vec<&'static str> {
        vec!["email"]
    }
}

impl WithUpsertColumns for UpsertImport {
    fn upsert_columns(&self) -> Vec<&'static str> {
        vec!["name"]
    }
}

laravel_excel::import!(UpsertImport: ToModel, WithUpserts, WithUpsertColumns);

#[laravel::test(app = common::create)]
async fn upserts_update_existing_rows(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    create_user("Someone else", "patrick@maatwebsite.nl").await?;

    Excel::import(&UpsertImport, "import-users.xlsx").await?;

    let users = User::query().order_by(User::id).get().await?;
    assert_eq!(users.len(), 2);
    assert_eq!(users[0].name, "Patrick Brouwers");
    assert_eq!(users[1].email, "taylor@laravel.com");
    Ok(())
}

#[derive(Default, Serialize, Deserialize)]
struct ChunkedGroupsImport {
    #[serde(skip)]
    chunks: Mutex<Vec<u32>>,
}

impl ToModel for ChunkedGroupsImport {
    type Model = Group;

    fn model(&self, row: Row) -> impl IntoIterator<Item = impl IntoRow<Group>> {
        Some(row!(Group { name: row[0].to_text() }))
    }
}

impl WithChunkReading for ChunkedGroupsImport {
    fn chunk_size(&self) -> u32 {
        1000
    }
}

impl WithBatchInserts for ChunkedGroupsImport {
    fn batch_size(&self) -> usize {
        500
    }
}

impl WithEvents for ChunkedGroupsImport {
    fn after_chunk(&self, event: &AfterChunk) -> laravel::Result<()> {
        self.chunks.lock().unwrap().push(event.start_row);
        Ok(())
    }
}

laravel_excel::import!(ChunkedGroupsImport: ToModel, WithChunkReading, WithBatchInserts, WithEvents);

#[laravel::test(app = common::create)]
async fn can_import_in_chunks(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let import = ChunkedGroupsImport::default();

    Excel::import(&import, "import-batches.xlsx").await?;

    assert_eq!(Group::query().count().await?, 5000);
    assert_eq!(*import.chunks.lock().unwrap(), [1, 1001, 2001, 3001, 4001]);
    Ok(())
}

#[derive(Default, Serialize, Deserialize)]
struct QueuedGroupsImport;

impl ToModel for QueuedGroupsImport {
    type Model = Group;

    fn model(&self, row: Row) -> impl IntoIterator<Item = impl IntoRow<Group>> {
        Some(row!(Group { name: row[0].to_text() }))
    }
}

impl WithChunkReading for QueuedGroupsImport {
    fn chunk_size(&self) -> u32 {
        2000
    }
}

impl ShouldQueue for QueuedGroupsImport {}

impl Importable for QueuedGroupsImport {}

laravel_excel::import!(QueuedGroupsImport: ToModel, WithChunkReading, ShouldQueue);

#[laravel::test(app = common::create)]
async fn can_queue_an_import_in_chunks(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;

    let queued = QueuedGroupsImport.queue(Some("import-batches.xlsx".into())).await?;

    assert!(matches!(queued, laravel_excel::Queued::Chain(_)));
    // Tests run the `sync` queue connection, so the chain has run.
    assert_eq!(Group::query().count().await?, 5000);
    Ok(())
}

#[laravel::test(app = common::create)]
async fn queueing_needs_chunk_reading(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let error = UsersImport.queue(Some("import-users.xlsx".into())).await.unwrap_err();
    assert_eq!(error.downcast_ref::<ExcelError>(), Some(&ExcelError::NotQueueable));
    Ok(())
}

#[derive(Default)]
struct SheetRowsImport {
    rows: Mutex<Vec<Vec<Value>>>,
}

impl ToArray for SheetRowsImport {
    async fn array(&self, rows: Vec<Row>) -> laravel::Result<()> {
        self.rows.lock().unwrap().extend(rows.iter().map(values));
        Ok(())
    }
}

laravel_excel::import!(SheetRowsImport: ToArray);

struct MultipleSheetsImport {
    sheets: Vec<(SheetKey, bool)>,
    skips: bool,
    unknown: Mutex<Vec<SheetKey>>,
}

impl WithMultipleSheets for MultipleSheetsImport {
    fn sheets(&self) -> Sheets {
        self.sheets.iter().fold(Sheets::new(), |sheets, (key, _)| match key {
            SheetKey::Index(index) => sheets.at(*index, SheetRowsImport::default()),
            SheetKey::Name(name) => sheets.named(name.clone(), SheetRowsImport::default()),
        })
    }
}

impl SkipsUnknownSheets for MultipleSheetsImport {
    fn on_unknown_sheet(&self, sheet: &SheetKey) {
        assert!(self.skips);
        self.unknown.lock().unwrap().push(sheet.clone());
    }
}

laravel_excel::import!(MultipleSheetsImport: WithMultipleSheets, SkipsUnknownSheets);

#[laravel::test(app = common::create)]
async fn can_read_multiple_sheets_by_index_and_name(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let import = MultipleSheetsImport {
        sheets: vec![(SheetKey::Index(0), true), (SheetKey::Name("Sheet2".into()), true)],
        skips: false,
        unknown: Mutex::default(),
    };

    let sheets = Excel::to_array(&import, "import-multiple-sheets.xlsx").await?;

    assert_eq!(
        sheets[0].iter().map(values).collect::<Vec<_>>(),
        [text(&["1.A1", "1.B1"]), text(&["1.A2", "1.B2"])]
    );
    assert_eq!(
        sheets[&SheetKey::Name("Sheet2".into())]
            .iter()
            .map(values)
            .collect::<Vec<_>>(),
        [text(&["2.A1", "2.B1"]), text(&["2.A2", "2.B2"])]
    );
    Ok(())
}

#[laravel::test(app = common::create)]
async fn unknown_sheets_fail_or_are_skipped(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let import = MultipleSheetsImport {
        sheets: vec![(SheetKey::Index(9999), true)],
        skips: false,
        unknown: Mutex::default(),
    };
    // `SkipsUnknownSheets` is declared, so the sheet is skipped and reported.
    let import = MultipleSheetsImport { skips: true, ..import };
    Excel::import(&import, "import-multiple-sheets.xlsx").await?;
    assert_eq!(*import.unknown.lock().unwrap(), [SheetKey::Index(9999)]);
    Ok(())
}

struct StrictSheetsImport;

impl WithMultipleSheets for StrictSheetsImport {
    fn sheets(&self) -> Sheets {
        Sheets::new().named("Some Random Sheet Name", SheetRowsImport::default())
    }
}

laravel_excel::import!(StrictSheetsImport: WithMultipleSheets);

#[laravel::test(app = common::create)]
async fn an_unknown_sheet_name_fails(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let error = Excel::import(&StrictSheetsImport, "import-multiple-sheets.xlsx")
        .await
        .unwrap_err();
    assert_eq!(
        error.to_string(),
        "Your requested sheet name [Some Random Sheet Name] is out of bounds."
    );
    Ok(())
}

struct LabelledImport;

impl ToModel for LabelledImport {
    type Model = User;

    fn model(&self, row: Row) -> impl IntoIterator<Item = impl IntoRow<User>> {
        Some(row!(User {
            name: row["name"].to_text(),
            email: row["email"].to_text(),
            password: "secret",
        }))
    }
}

impl WithHeadingRow for LabelledImport {}

impl WithValidation for LabelledImport {
    fn rules(&self) -> Rules {
        Rules::new().field("email", [Rule::required(), Rule::email()])
    }

    fn custom_validation_attributes(&self) -> Vec<(String, String)> {
        vec![("email".into(), "e-mail address".into())]
    }
}

laravel_excel::import!(LabelledImport: ToModel, WithHeadingRow, WithValidation);

#[laravel::test(app = common::create)]
async fn custom_attributes_name_the_failures(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    storage::put("users.csv", INVALID_USERS).await?;
    let error = Excel::import(&LabelledImport, "users.csv").await.unwrap_err();
    let exception = error
        .downcast_ref::<ValidationException>()
        .expect("a validation exception");
    let failure = &exception.failures()[0];
    assert_eq!(failure.attribute(), "e-mail address");
    assert!(failure.errors()[0].contains("e-mail address"), "{:?}", failure.errors());
    Ok(())
}
