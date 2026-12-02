//! Laravel Excel's service provider, and the helpers PHP ships as traits and classes:
//! `SkipsFailures`, `SkipsErrors` and `HeadingRowImport`.

use std::sync::{Arc, Mutex, PoisonError};

use laravel::config::{Config, Env};
use laravel::container::Registrar;
use laravel::foundation::ServiceProvider;

use crate::concerns::{WithLimit, WithMapping, WithStartRow};
use crate::error::Failure;
use crate::events::{
    AfterBatch, AfterChunk, AfterImport, AfterSheet, BeforeExport, BeforeImport, BeforeSheet, BeforeWriting,
    GlobalListeners,
};
use crate::excel::{ExcelState, Importable};
use crate::import::HeadingRowFormatter;
use crate::row::{IntoRows, Key, Row};
use crate::value::Value;

/// Registers Laravel Excel's configuration, the `Excel` facade's state, and its queued jobs.
///
/// ```ignore
/// Application::configure()
///     .with_providers(|providers| {
///         providers.add(laravel_excel::ExcelServiceProvider::new());
///     })
/// ```
///
/// Listeners for every export and import, like `Writer::listen()` and `Sheet::listen()` in PHP,
/// are registered here:
///
/// ```ignore
/// ExcelServiceProvider::new().on_after_sheet(|event| {
///     event.sheet.set_tab_color("FF0000");
///     Ok(())
/// })
/// ```
#[derive(Clone, Default)]
pub struct ExcelServiceProvider {
    listeners: GlobalListeners,
}

impl ExcelServiceProvider {
    /// The provider, without global listeners.
    pub fn new() -> Self {
        Self::default()
    }

    /// Listens to `BeforeExport` for every export.
    pub fn on_before_export(
        mut self,
        listener: impl Fn(&mut BeforeExport<'_>) -> laravel::Result<()> + Send + Sync + 'static,
    ) -> Self {
        self.listeners.before_export.push(Arc::new(listener));
        self
    }

    /// Listens to `BeforeWriting` for every export.
    pub fn on_before_writing(
        mut self,
        listener: impl Fn(&mut BeforeWriting<'_>) -> laravel::Result<()> + Send + Sync + 'static,
    ) -> Self {
        self.listeners.before_writing.push(Arc::new(listener));
        self
    }

    /// Listens to `BeforeSheet` for every sheet exported or imported.
    pub fn on_before_sheet(
        mut self,
        listener: impl Fn(&mut BeforeSheet<'_>) -> laravel::Result<()> + Send + Sync + 'static,
    ) -> Self {
        self.listeners.before_sheet.push(Arc::new(listener));
        self
    }

    /// Listens to `AfterSheet` for every sheet exported or imported.
    pub fn on_after_sheet(
        mut self,
        listener: impl Fn(&mut AfterSheet<'_>) -> laravel::Result<()> + Send + Sync + 'static,
    ) -> Self {
        self.listeners.after_sheet.push(Arc::new(listener));
        self
    }

    /// Listens to `BeforeImport` for every import.
    pub fn on_before_import(
        mut self,
        listener: impl Fn(&mut BeforeImport<'_>) -> laravel::Result<()> + Send + Sync + 'static,
    ) -> Self {
        self.listeners.before_import.push(Arc::new(listener));
        self
    }

    /// Listens to `AfterImport` for every import.
    pub fn on_after_import(
        mut self,
        listener: impl Fn(&mut AfterImport<'_>) -> laravel::Result<()> + Send + Sync + 'static,
    ) -> Self {
        self.listeners.after_import.push(Arc::new(listener));
        self
    }

    /// Listens to `AfterBatch` for every `ToModel` import.
    pub fn on_after_batch(
        mut self,
        listener: impl Fn(&mut AfterBatch) -> laravel::Result<()> + Send + Sync + 'static,
    ) -> Self {
        self.listeners.after_batch.push(Arc::new(listener));
        self
    }

    /// Listens to `AfterChunk` for every `WithChunkReading` import.
    pub fn on_after_chunk(
        mut self,
        listener: impl Fn(&mut AfterChunk) -> laravel::Result<()> + Send + Sync + 'static,
    ) -> Self {
        self.listeners.after_chunk.push(Arc::new(listener));
        self
    }

    /// Listens to `ImportFailed` for every import.
    pub fn on_import_failed(mut self, listener: impl Fn(&laravel::Error) + Send + Sync + 'static) -> Self {
        self.listeners.import_failed.push(Arc::new(listener));
        self
    }
}

impl ServiceProvider for ExcelServiceProvider {
    fn config(&self, config: &mut Config, env: &Env) {
        config.discover(env!("CARGO_CRATE_NAME"), env);
    }

    fn register(&self, app: &mut Registrar) {
        app.instance(ExcelState {
            listeners: self.listeners.clone(),
            fake: Arc::default(),
        });
        app.discover(env!("CARGO_CRATE_NAME"));
    }
}

/// Keeps the failures of a `SkipsOnFailure` import: PHP's `SkipsFailures` trait.
///
/// ```ignore
/// pub struct UsersImport {
///     failures: Failures,
/// }
///
/// impl SkipsOnFailure for UsersImport {
///     fn on_failure(&self, failures: Vec<Failure>) {
///         self.failures.on_failure(failures);
///     }
/// }
/// ```
#[derive(Debug, Clone, Default)]
pub struct Failures(Arc<Mutex<Vec<Failure>>>);

impl Failures {
    /// Keeps the failures.
    pub fn on_failure(&self, failures: Vec<Failure>) {
        self.0.lock().unwrap_or_else(PoisonError::into_inner).extend(failures);
    }

    /// The failures so far: `failures()`.
    pub fn failures(&self) -> Vec<Failure> {
        self.0.lock().unwrap_or_else(PoisonError::into_inner).clone()
    }
}

impl serde::Serialize for Failures {
    fn serialize<S: serde::Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        serializer.serialize_unit()
    }
}

impl<'de> serde::Deserialize<'de> for Failures {
    fn deserialize<D: serde::Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        serde::de::IgnoredAny::deserialize(deserializer)?;
        Ok(Self::default())
    }
}

/// Keeps the errors of a `SkipsOnError` import: PHP's `SkipsErrors` trait.
#[derive(Debug, Clone, Default)]
pub struct Errors(Arc<Mutex<Vec<String>>>);

impl Errors {
    /// Keeps the error's message.
    pub fn on_error(&self, error: laravel::Error) {
        self.0
            .lock()
            .unwrap_or_else(PoisonError::into_inner)
            .push(error.to_string());
    }

    /// The messages of the errors so far: `errors()`.
    pub fn errors(&self) -> Vec<String> {
        self.0.lock().unwrap_or_else(PoisonError::into_inner).clone()
    }
}

impl serde::Serialize for Errors {
    fn serialize<S: serde::Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        serializer.serialize_unit()
    }
}

impl<'de> serde::Deserialize<'de> for Errors {
    fn deserialize<D: serde::Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        serde::de::IgnoredAny::deserialize(deserializer)?;
        Ok(Self::default())
    }
}

/// Reads the heading row of each sheet, formatted: `Maatwebsite\Excel\HeadingRowImport`.
///
/// ```ignore
/// let headings = HeadingRowImport::new(1).to_array(Some("users.xlsx".into())).await?;
/// ```
#[derive(Debug, Clone, Copy)]
pub struct HeadingRowImport {
    heading_row: u32,
}

impl HeadingRowImport {
    /// Reads row `heading_row`.
    pub fn new(heading_row: u32) -> Self {
        Self { heading_row }
    }
}

impl Default for HeadingRowImport {
    fn default() -> Self {
        Self::new(1)
    }
}

impl WithStartRow for HeadingRowImport {
    fn start_row(&self) -> u32 {
        self.heading_row
    }
}

impl WithLimit for HeadingRowImport {
    fn limit(&self) -> u32 {
        1
    }
}

impl WithMapping<Row> for HeadingRowImport {
    fn map(&self, row: Row) -> impl IntoRows {
        let values: Vec<Value> = row.into_values();
        let keys = HeadingRowFormatter::format(&values);
        Row::from_values(keys.into_iter().map(|key| match key {
            Key::Index(index) => Value::from(index),
            Key::Name(name) => Value::String(name),
        }))
    }
}

impl Importable for HeadingRowImport {}

crate::import!(HeadingRowImport: WithStartRow, WithLimit, WithMapping);
