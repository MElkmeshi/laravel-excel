mod common;

use std::sync::Mutex;

use common::{User, create_user};
use laravel::model::{IntoRow, row};
use laravel::testing::prelude::*;
use laravel_excel::concerns::*;
use laravel_excel::{Excel, SheetKey};

fn values(row: &Row) -> Vec<Value> {
    row.values().cloned().collect()
}

// WithSkipDuplicates ------------------------------------------------------------------------------

struct SkipDuplicatesImport;

impl ToModel for SkipDuplicatesImport {
    type Model = User;

    fn model(&self, row: Row) -> impl IntoIterator<Item = impl IntoRow<User>> {
        Some(row!(User {
            name: row[0].to_text(),
            email: row[1].to_text(),
            password: "secret",
        }))
    }
}

impl WithSkipDuplicates for SkipDuplicatesImport {}

laravel_excel::import!(SkipDuplicatesImport: ToModel, WithSkipDuplicates);

#[laravel::test(app = common::create)]
async fn duplicates_are_skipped(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    create_user("Existing", "patrick@maatwebsite.nl").await?;
    Excel::import(&SkipDuplicatesImport, "import-users.xlsx").await?;
    let users = User::query().order_by("id").get().await?;
    assert_eq!(
        users.len(),
        2,
        "{:?}",
        users.iter().map(|user| &user.email).collect::<Vec<_>>()
    );
    assert_eq!(users[0].name, "Existing");
    assert_eq!(users[1].email, "taylor@laravel.com");
    Ok(())
}

// WithReadFilter ----------------------------------------------------------------------------------

#[derive(Default)]
struct FilteredImport {
    rows: Mutex<Vec<Vec<Value>>>,
}

impl ToArray for FilteredImport {
    async fn array(&self, rows: Vec<Row>) -> laravel::Result<()> {
        self.rows.lock().unwrap().extend(rows.iter().map(values));
        Ok(())
    }
}

impl WithReadFilter for FilteredImport {
    fn read_cell(&self, column: &str, row: u32, _worksheet_name: &str) -> bool {
        column == "A" && row == 2
    }
}

laravel_excel::import!(FilteredImport: ToArray, WithReadFilter);

#[laravel::test(app = common::create)]
async fn the_read_filter_decides_which_cells_are_read(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let import = FilteredImport::default();
    Excel::import(&import, "import-users.xlsx").await?;
    assert_eq!(
        *import.rows.lock().unwrap(),
        [vec![Value::Null], vec![Value::from("Taylor Otwell")]]
    );
    Ok(())
}

// WithConditionalSheets ---------------------------------------------------------------------------

#[derive(Default)]
struct SheetRows {
    rows: Mutex<Vec<Vec<Value>>>,
}

impl ToArray for SheetRows {
    async fn array(&self, rows: Vec<Row>) -> laravel::Result<()> {
        self.rows.lock().unwrap().extend(rows.iter().map(values));
        Ok(())
    }
}

laravel_excel::import!(SheetRows: ToArray);

struct ConditionalImport {
    only: Vec<SheetKey>,
}

impl WithConditionalSheets for ConditionalImport {
    fn conditional_sheets(&self) -> Sheets {
        Sheets::new()
            .named("Sheet1", SheetRows::default())
            .named("Sheet2", SheetRows::default())
    }

    fn selected_sheets(&self) -> Vec<SheetKey> {
        self.only.clone()
    }
}

laravel_excel::import!(ConditionalImport: WithConditionalSheets);

#[laravel::test(app = common::create)]
async fn only_the_selected_sheets_are_read(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let import = ConditionalImport {
        only: vec![SheetKey::Name("Sheet2".into())],
    };
    let sheets = Excel::to_array(&import, "import-multiple-sheets.xlsx").await?;
    assert_eq!(sheets.len(), 1);
    assert_eq!(
        values(&sheets[&SheetKey::Name("Sheet2".into())][0])[0],
        Value::from("2.A1")
    );
    Ok(())
}

// WithProgressBar ---------------------------------------------------------------------------------

#[derive(Default)]
struct ProgressImport {
    calls: Mutex<Vec<String>>,
}

impl ToArray for ProgressImport {
    async fn array(&self, _rows: Vec<Row>) -> laravel::Result<()> {
        Ok(())
    }
}

impl WithProgressBar for ProgressImport {
    fn progress_start(&self, total: u64) {
        self.calls.lock().unwrap().push(format!("start {total}"));
    }

    fn progress_advance(&self, step: u64) {
        self.calls.lock().unwrap().push(format!("advance {step}"));
    }

    fn progress_finish(&self) {
        self.calls.lock().unwrap().push("finish".into());
    }
}

laravel_excel::import!(ProgressImport: ToArray, WithProgressBar);

#[laravel::test(app = common::create)]
async fn the_progress_bar_follows_the_rows(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let import = ProgressImport::default();
    Excel::import(&import, "import-users.xlsx").await?;
    assert_eq!(
        *import.calls.lock().unwrap(),
        ["start 2", "advance 1", "advance 1", "finish"]
    );
    Ok(())
}
