#![allow(dead_code)]

use laravel::foundation::ApplicationBuilder;
use laravel::model::model;
use laravel::storage::{self, FakeDisk};
use laravel::testing::prelude::*;
use laravel::time::Timestamp;
use laravel_excel::ExcelServiceProvider;

laravel::db::migrations!(pub(crate) fn test_migrations = "tests/database/migrations");

#[model]
pub struct User {
    pub id: i64,
    pub name: String,
    pub email: String,
    pub password: String,
    pub created_at: Option<Timestamp>,
    pub updated_at: Option<Timestamp>,
}

pub fn configure() -> ApplicationBuilder {
    configure_with(ExcelServiceProvider::new())
}

pub fn configure_with(provider: ExcelServiceProvider) -> ApplicationBuilder {
    Application::configure()
        .for_testing(env!("CARGO_MANIFEST_DIR"))
        .with_envs([("DATABASE_URL", "sqlite::memory:")])
        .with_providers(|providers| {
            providers.add(provider);
        })
        .with_migrations(test_migrations())
        .with_views(|views, _| {
            views.namespace("tests", laravel::embed!("tests/views"));
        })
        .refresh_database()
}

pub fn create() -> Application {
    configure().create()
}

/// Fakes the default disk and puts the fixtures from `tests/data` on it, like the PHP suite's
/// `Data/Disks/Local` disk.
pub async fn disk() -> laravel::Result<FakeDisk> {
    let disk = storage::fake("local")?;
    let directory = concat!(env!("CARGO_MANIFEST_DIR"), "/tests/data");
    for entry in std::fs::read_dir(directory)? {
        let entry = entry?;
        let name = entry.file_name().to_string_lossy().into_owned();
        storage::put(&name, std::fs::read(entry.path())?).await?;
    }
    Ok(disk)
}

pub async fn stored(path: &str) -> laravel::Result<Vec<u8>> {
    Ok(storage::get_with_limit(path, u64::MAX).await?.to_vec())
}

pub async fn create_user(name: &str, email: &str) -> laravel::Result<User> {
    laravel::model::create!(User {
        name: name,
        email: email,
        password: "secret",
    })
    .await
}

#[model]
pub struct Group {
    pub id: i64,
    pub name: String,
    pub created_at: Option<Timestamp>,
    pub updated_at: Option<Timestamp>,
}
