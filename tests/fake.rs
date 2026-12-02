mod common;

use laravel::http::Download;
use laravel::testing::prelude::*;
use laravel_excel::concerns::*;
use laravel_excel::{Excel, Queued, Type};
use serde::{Deserialize, Serialize};

#[derive(Clone)]
struct UsersExport {
    year: u32,
}

impl FromArray for UsersExport {
    type Row = [u32; 1];

    fn array(&self) -> Vec<[u32; 1]> {
        vec![[self.year]]
    }
}

laravel_excel::export!(UsersExport: FromArray);

#[derive(Clone, Serialize, Deserialize)]
struct QueuedExport;

impl FromArray for QueuedExport {
    type Row = [u32; 1];

    fn array(&self) -> Vec<[u32; 1]> {
        vec![[1]]
    }
}

impl ShouldQueue for QueuedExport {}

laravel_excel::export!(QueuedExport: FromArray, ShouldQueue);

#[derive(Clone)]
struct UsersImport {
    source: &'static str,
}

impl ToArray for UsersImport {
    async fn array(&self, _rows: Vec<Row>) -> laravel::Result<()> {
        panic!("a faked import doesn't read the file");
    }
}

laravel_excel::import!(UsersImport: ToArray);

#[derive(Clone, Serialize, Deserialize)]
struct QueuedImport;

impl ToArray for QueuedImport {
    async fn array(&self, _rows: Vec<Row>) -> laravel::Result<()> {
        Ok(())
    }
}

impl WithChunkReading for QueuedImport {
    fn chunk_size(&self) -> u32 {
        100
    }
}

impl ShouldQueue for QueuedImport {}

laravel_excel::import!(QueuedImport: ToArray, WithChunkReading, ShouldQueue);

pub async fn download() -> laravel::Result<Download> {
    Excel::download(&UsersExport { year: 2026 }, "users.xlsx").await
}

fn with_routes() -> Application {
    common::configure()
        .with_routing(|routing, _| {
            routing.web(|route| {
                route.get("/users/export", download);
            });
        })
        .create()
}

#[laravel::test(app = with_routes)]
async fn can_assert_against_a_fake_downloaded_export(app: Application) {
    let excel = Excel::fake().await;

    app.get("/users/export").await.assert_ok();

    excel.assert_downloaded("users.xlsx");
    excel.assert_downloaded_with("users.xlsx", |export: &UsersExport| export.year == 2026);
}

#[laravel::test(app = common::create)]
#[should_panic(expected = "invoices.xlsx is not downloaded")]
async fn a_missing_download_fails_the_assertion(_app: Application) {
    let excel = Excel::fake().await;
    excel.assert_downloaded("invoices.xlsx");
}

#[laravel::test(app = common::create)]
async fn can_assert_against_a_fake_stored_export(_app: Application) -> laravel::Result<()> {
    let disk = laravel::storage::fake("local")?;
    let excel = Excel::fake().await;

    assert!(Excel::store(&UsersExport { year: 2026 }, "users.xlsx").await?);
    assert!(Excel::store(&UsersExport { year: 2025 }, "old.xlsx").disk("s3").await?);

    excel.assert_stored("users.xlsx", None);
    excel.assert_stored("old.xlsx", Some("s3"));
    excel.assert_stored_with("users.xlsx", None, |export: &UsersExport| export.year == 2026);
    disk.assert_missing("users.xlsx").await;
    Ok(())
}

#[laravel::test(app = common::create)]
async fn can_match_file_names_by_regex(_app: Application) -> laravel::Result<()> {
    let excel = Excel::fake().await;

    Excel::store(&UsersExport { year: 2026 }, "export-2026-01-01.csv").await?;

    excel.match_by_regex();
    excel.assert_stored(r"/\w{6}-\d{4}-\d{2}-\d{2}\.csv/", None);
    excel.do_not_match_by_regex();
    excel.assert_stored("export-2026-01-01.csv", None);
    Ok(())
}

#[laravel::test(app = common::create)]
async fn can_assert_against_a_fake_queued_export(_app: Application) -> laravel::Result<()> {
    let excel = Excel::fake().await;

    let queued = Excel::queue(&QueuedExport, "queued.xlsx").await?;
    assert!(matches!(queued, Queued::Faked));
    // An export with `ShouldQueue` is queued by `store()` too.
    assert!(Excel::store(&QueuedExport, "stored.xlsx").disk("s3").await?);

    excel.assert_queued("queued.xlsx", None);
    excel.assert_stored("queued.xlsx", None);
    excel.assert_queued("stored.xlsx", Some("s3"));
    Ok(())
}

#[laravel::test(app = common::create)]
async fn can_assert_against_a_fake_raw_export(_app: Application) -> laravel::Result<()> {
    let excel = Excel::fake().await;

    assert_eq!(
        Excel::raw(&UsersExport { year: 2026 }, Type::Xlsx).await?,
        b"RAW-CONTENTS"
    );

    excel.assert_exported_in_raw::<UsersExport>();
    excel.assert_exported_in_raw_with(|export: &UsersExport| export.year == 2026);
    Ok(())
}

#[laravel::test(app = common::create)]
async fn can_assert_against_a_fake_import(_app: Application) -> laravel::Result<()> {
    let excel = Excel::fake().await;

    Excel::import(&UsersImport { source: "upload" }, "users.xlsx").await?;
    assert!(
        Excel::to_array(&UsersImport { source: "array" }, "rows.xlsx")
            .disk("s3")
            .await?
            .is_empty()
    );
    let queued = Excel::import(&QueuedImport, "queued.xlsx").await?;
    assert!(matches!(queued, Some(Queued::Faked)));

    excel.assert_imported("users.xlsx", None);
    excel.assert_imported_with("users.xlsx", None, |import: &UsersImport| import.source == "upload");
    excel.assert_imported("rows.xlsx", Some("s3"));
    excel.assert_queued("queued.xlsx", None);
    excel.assert_imported("queued.xlsx", None);
    Ok(())
}

#[laravel::test(app = common::create)]
async fn dropping_the_fake_restores_excel(_app: Application) -> laravel::Result<()> {
    let _disk = laravel::storage::fake("local")?;
    {
        let _excel = Excel::fake().await;
        Excel::store(&UsersExport { year: 2026 }, "faked.csv").await?;
    }

    Excel::store(&UsersExport { year: 2026 }, "real.csv").await?;

    assert!(!laravel::storage::exists("faked.csv").await?);
    assert_eq!(common::stored("real.csv").await?, b"\"2026\"\n");
    Ok(())
}
