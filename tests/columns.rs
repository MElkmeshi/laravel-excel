mod common;

use laravel::testing::prelude::*;
use laravel_excel::columns::{
    Boolean, Column, Date, DateTime, Decimal, EmptyCell, FILTER_TYPE_CUSTOM, Formula, Hyperlink, Image, Number,
    Percentage, Price, RichText, Text,
};
use laravel_excel::concerns::*;
use laravel_excel::events::AfterSheet;
use laravel_excel::style::Style;
use laravel_excel::{Excel, ExcelError, Type, coordinate::Coordinate};
use serde::Serialize;

#[derive(Clone, Serialize)]
struct Order {
    id: i64,
    name: String,
    total: String,
    discount: f64,
    created_at: String,
    paid: String,
    site: String,
    note: Option<String>,
}

fn orders() -> Vec<Order> {
    vec![
        Order {
            id: 1,
            name: "Patrick".into(),
            total: "12.5".into(),
            discount: 10.0,
            created_at: "2024-03-05 14:07:09".into(),
            paid: "yes".into(),
            site: "https://laravel.com".into(),
            note: Some("<b>bold</b> text".into()),
        },
        Order {
            id: 2,
            name: "Taylor".into(),
            total: "7".into(),
            discount: 25.0,
            created_at: "2024-12-31".into(),
            paid: "0".into(),
            site: "https://rivervo.com".into(),
            note: None,
        },
    ]
}

fn order_columns() -> Vec<Column> {
    vec![
        Number::make("ID").attribute("id"),
        Text::make("Name").bold().comment("Customer", Some("Rivervo")),
        Decimal::make("Total"),
        Percentage::make("Discount").from_whole_numbers(),
        DateTime::make("Created At"),
        Boolean::make("Paid").auto_filter(),
        Hyperlink::make("Site").tooltip("Open"),
        RichText::make("Note"),
        Formula::make("Double").value(|_| Value::from("=C2*2")),
        EmptyCell::make(None),
        Column::make("Name again").attribute("name").width(30.0).hide(),
    ]
}

struct OrdersExport;

impl FromArray for OrdersExport {
    type Row = Order;

    fn array(&self) -> Vec<Order> {
        orders()
    }
}

impl WithColumns for OrdersExport {
    fn columns(&self) -> Vec<Column> {
        order_columns()
    }
}

impl WithEvents for OrdersExport {
    fn after_sheet(&self, event: &mut AfterSheet<'_>) -> laravel::Result<()> {
        let sheet = &mut *event.sheet;
        // Headings from the titles.
        assert_eq!(sheet.get("A1")?, &Value::from("ID"));
        assert_eq!(sheet.get("E1")?, &Value::from("Created At"));
        assert_eq!(sheet.get("J1")?, &Value::from(""));
        // Typed values.
        assert_eq!(sheet.get("A2")?, &Value::Int(1));
        assert_eq!(sheet.get("C2")?, &Value::Float(12.5));
        assert_eq!(sheet.get("D3")?, &Value::Float(0.25));
        assert_eq!(sheet.get("F2")?, &Value::Bool(true));
        assert_eq!(sheet.get("F3")?, &Value::Bool(false));
        assert_eq!(sheet.get("I2")?, &Value::Formula("C2*2".into()));
        assert!(sheet.get("J2")?.is_null());
        assert_eq!(sheet.get("K3")?, &Value::from("Taylor"));
        let created = sheet.get("E2")?.as_f64().unwrap();
        assert!((created - 45356.588298611).abs() < 1e-6, "{created}");
        // Formats and styles on the data rows only.
        let a1 = sheet.effective_style(Coordinate::new(1, 1));
        let a2 = sheet.effective_style(Coordinate::new(1, 2));
        assert_eq!(a1.number_format, None);
        assert_eq!(a2.number_format.as_deref(), Some("0"));
        assert_eq!(
            sheet.effective_style(Coordinate::new(4, 3)).number_format.as_deref(),
            Some("0%")
        );
        assert_eq!(sheet.effective_style(Coordinate::new(2, 2)).font.bold, Some(true));
        assert_eq!(sheet.effective_style(Coordinate::new(2, 1)).font.bold, None);
        // Links, comments, rich text, dimensions and the filter.
        let link = sheet.hyperlink(Coordinate::new(7, 2)).expect("a link");
        assert_eq!(link.url, "https://laravel.com");
        assert_eq!(link.tooltip.as_deref(), Some("Open"));
        let comment = sheet.comment(Coordinate::new(2, 3)).expect("a comment");
        assert_eq!(comment.text, "Customer");
        assert_eq!(comment.author.as_deref(), Some("Rivervo"));
        assert!(sheet.comment(Coordinate::new(2, 1)).is_none());
        let runs = sheet.rich_text(Coordinate::new(8, 2)).expect("rich text");
        assert_eq!(runs[0].text, "bold");
        assert_eq!(runs[0].style.font.bold, Some(true));
        assert_eq!(sheet.column_dimensions()[&11].width, Some(30.0));
        assert!(sheet.column_dimensions()[&11].hidden);
        assert_eq!(sheet.auto_filter(), Some("F1:F3"));
        Ok(())
    }
}

laravel_excel::export!(OrdersExport: FromArray, WithColumns, WithEvents);

struct OrdersImport;

impl WithColumns for OrdersImport {
    fn columns(&self) -> Vec<Column> {
        vec![
            Number::make("ID").attribute("id"),
            Text::make("Name"),
            Decimal::make("Total"),
            Percentage::make("Discount").from_whole_numbers(),
            Date::make("Created At"),
            Boolean::make("Paid"),
            Hyperlink::make("Site").key("url").read_url(),
            RichText::make("Note"),
            Formula::make("Double"),
            Text::make("Missing").nullable(),
        ]
    }
}

impl WithHeadingRow for OrdersImport {}

laravel_excel::import!(OrdersImport: WithColumns, WithHeadingRow);

#[laravel::test(app = common::create)]
async fn columns_write_typed_values_and_read_them_back(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    Excel::store(&OrdersExport, "orders.xlsx").await?;

    let sheets = Excel::to_array(&OrdersImport, "orders.xlsx").await?;
    let first = &sheets[0][0];
    assert_eq!(first["missing"], Value::Null);
    assert_eq!(first["id"], Value::Int(1));
    assert_eq!(first["name"], Value::from("Patrick"));
    assert_eq!(first["total"], Value::Float(12.5));
    assert_eq!(first["discount"], Value::Float(10.0));
    assert_eq!(first["created_at"], Value::from("2024-03-05 00:00:00"));
    assert_eq!(first["paid"], Value::Bool(true));
    assert_eq!(first["url"], Value::from("https://laravel.com"));
    assert_eq!(
        first["note"],
        Value::from(
            "<span style=\"font-weight:bold; color:#000000; font-family:'Calibri'; font-size:11pt\">bold</span>\
             <span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\"> text</span>"
        )
    );
    assert_eq!(first["double"], Value::from("=C2*2"));
    // The unmatched column comes first, as `null`.
    assert_eq!(first.keys().next().map(ToString::to_string).as_deref(), Some("missing"));
    let second = &sheets[0][1];
    assert_eq!(second["paid"], Value::Bool(false));
    assert_eq!(second["discount"], Value::Float(25.0));
    Ok(())
}

// ---------------------------------------------------------------------------------------------
// Positions, start cell, conflicts
// ---------------------------------------------------------------------------------------------

struct PlacedExport;

impl FromArray for PlacedExport {
    type Row = Order;

    fn array(&self) -> Vec<Order> {
        orders()
    }
}

impl WithColumns for PlacedExport {
    fn columns(&self) -> Vec<Column> {
        vec![
            Text::make("Name"),
            Price::make("Total").in_euros().at("F"),
            Number::make("ID")
                .attribute("id")
                .auto_filter_with([("greaterThan", vec!["1"])], FILTER_TYPE_CUSTOM),
        ]
    }
}

impl WithCustomStartCell for PlacedExport {
    fn start_cell(&self) -> String {
        "B3".into()
    }
}

impl WithEvents for PlacedExport {
    fn after_sheet(&self, event: &mut AfterSheet<'_>) -> laravel::Result<()> {
        let sheet = &*event.sheet;
        assert_eq!(sheet.get("B3")?, &Value::from("Name"));
        assert_eq!(sheet.get("D3")?, &Value::from("ID"));
        assert_eq!(sheet.get("F3")?, &Value::from("Total"));
        assert_eq!(sheet.get("B4")?, &Value::from("Patrick"));
        assert_eq!(sheet.get("F5")?, &Value::Int(7));
        assert!(sheet.get("A1")?.is_null());
        assert_eq!(sheet.auto_filter(), Some("D3:D5"));
        assert_eq!(
            sheet.column_filters()[&4].rules,
            [("greaterThan".to_owned(), "1".to_owned())]
        );
        Ok(())
    }
}

laravel_excel::export!(PlacedExport: FromArray, WithColumns, WithCustomStartCell, WithEvents);

#[laravel::test(app = common::create)]
async fn positional_columns_follow_the_start_cell_and_letters_are_absolute(_app: Application) -> laravel::Result<()> {
    let bytes = Excel::raw(&PlacedExport, Type::Xlsx).await?;
    assert!(!bytes.is_empty());
    Ok(())
}

struct HeadingsConflict;

impl FromArray for HeadingsConflict {
    type Row = [i64; 1];

    fn array(&self) -> Vec<[i64; 1]> {
        vec![[1]]
    }
}

impl WithColumns for HeadingsConflict {
    fn columns(&self) -> Vec<Column> {
        vec![Number::make("A")]
    }
}

impl WithHeadings for HeadingsConflict {
    fn headings(&self) -> impl IntoRows {
        ["A"]
    }
}

laravel_excel::export!(HeadingsConflict: FromArray, WithColumns, WithHeadings);

struct Collision;

impl FromArray for Collision {
    type Row = [i64; 1];

    fn array(&self) -> Vec<[i64; 1]> {
        vec![[1]]
    }
}

impl WithColumns for Collision {
    fn columns(&self) -> Vec<Column> {
        vec![Number::make("A"), Number::make("B").at("A")]
    }
}

laravel_excel::export!(Collision: FromArray, WithColumns);

struct MultipleOnExport;

impl FromArray for MultipleOnExport {
    type Row = [i64; 1];

    fn array(&self) -> Vec<[i64; 1]> {
        vec![[1]]
    }
}

impl WithColumns for MultipleOnExport {
    fn columns(&self) -> Vec<Column> {
        vec![Column::multiple([Number::make("A"), Text::make("B")])]
    }
}

laravel_excel::export!(MultipleOnExport: FromArray, WithColumns);

fn excel_error(error: laravel::Error) -> ExcelError {
    error.downcast_ref::<ExcelError>().cloned().expect("an ExcelError")
}

#[laravel::test(app = common::create)]
async fn columns_refuse_the_concerns_they_replace(_app: Application) -> laravel::Result<()> {
    let error = Excel::raw(&HeadingsConflict, Type::Xlsx).await.unwrap_err();
    assert_eq!(excel_error(error), ExcelError::ColumnsAndHeadings);
    let error = Excel::raw(&Collision, Type::Xlsx).await.unwrap_err();
    assert_eq!(excel_error(error), ExcelError::ColumnCollision("A".into()));
    let error = Excel::raw(&MultipleOnExport, Type::Xlsx).await.unwrap_err();
    assert_eq!(excel_error(error), ExcelError::MultipleColumnsOnExport);
    Ok(())
}

// ---------------------------------------------------------------------------------------------
// Images, multiple columns, WithFormatData
// ---------------------------------------------------------------------------------------------

/// A 1×1 PNG.
const PNG: &[u8] = &[
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52, 0x00, 0x00, 0x00,
    0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0D, 0x49,
    0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0xF8, 0xCF, 0xC0, 0xF0, 0x1F, 0x00, 0x05, 0x00, 0x01, 0xFF, 0x89, 0x99, 0x3D,
    0x1D, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
];

#[derive(Clone, Serialize)]
struct Photo {
    name: &'static str,
    photo: &'static str,
}

struct PhotosExport;

impl FromArray for PhotosExport {
    type Row = Photo;

    fn array(&self) -> Vec<Photo> {
        vec![
            Photo {
                name: "Logo",
                photo: "images/logo.png",
            },
            Photo {
                name: "Missing",
                photo: "images/missing.png",
            },
        ]
    }
}

impl WithColumns for PhotosExport {
    fn columns(&self) -> Vec<Column> {
        vec![Text::make("Name"), Image::make("Photo").height(40.0)]
    }
}

laravel_excel::export!(PhotosExport: FromArray, WithColumns);

struct PhotosImport;

impl WithColumns for PhotosImport {
    fn columns(&self) -> Vec<Column> {
        vec![
            Column::multiple([
                Text::make("Name"),
                Text::make("Label")
                    .key("label")
                    .read_using(|value, cell| Value::from(format!("{}@{cell}", value.to_text()))),
            ]),
            Image::make("Photo"),
        ]
    }
}

impl WithStartRow for PhotosImport {
    fn start_row(&self) -> u32 {
        2
    }
}

laravel_excel::import!(PhotosImport: WithColumns, WithStartRow);

#[laravel::test(app = common::create)]
async fn images_come_from_the_disk_and_read_back_as_their_content(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    laravel::storage::put("images/logo.png", PNG.to_vec()).await?;
    Excel::store(&PhotosExport, "photos.xlsx").await?;

    let sheets = Excel::to_array(&PhotosImport, "photos.xlsx").await?;
    let first = &sheets[0][0];
    assert_eq!(first["name"], Value::from("Logo"));
    assert_eq!(first["label"], Value::from("Logo@A2"));
    let image = first.image("photo").expect("the image");
    assert_eq!(image.content(), PNG);
    assert_eq!(image.extension(), "png");
    assert_eq!(image.coordinates(), "B2");
    // The missing file is skipped.
    assert_eq!(sheets[0][1]["photo"], Value::Null);
    assert!(sheets[0][1].image("photo").is_none());
    Ok(())
}

struct FormattedExport;

impl FromArray for FormattedExport {
    type Row = [f64; 2];

    fn array(&self) -> Vec<[f64; 2]> {
        vec![[45356.0, 1234.5]]
    }
}

impl WithColumnFormatting for FormattedExport {
    fn column_formats(&self) -> Vec<(&str, &str)> {
        vec![("A", "dd/mm/yyyy"), ("B", "#,##0.00")]
    }
}

laravel_excel::export!(FormattedExport: FromArray, WithColumnFormatting);

struct FormatDataImport;

impl WithFormatData for FormatDataImport {}

laravel_excel::import!(FormatDataImport: WithFormatData);

#[laravel::test(app = common::create)]
async fn format_data_reads_values_as_the_cells_show_them(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    Excel::store(&FormattedExport, "formatted.xlsx").await?;
    let sheets = Excel::to_array(&FormatDataImport, "formatted.xlsx").await?;
    assert_eq!(sheets[0][0][0], Value::from("05/03/2024"));
    assert_eq!(sheets[0][0][1], Value::from("1,234.50"));
    Ok(())
}

#[test]
fn styles_merge_instead_of_replacing() {
    let column = Text::make("Name").bold().style(Style::new().italic());
    assert_eq!(column.get_key(), "name");
    assert_eq!(Text::make("Full Name").get_key(), "full_name");
    assert_eq!(Text::make("Full Name").key("name").heading_key(), "full_name");
    assert!(!EmptyCell::make(None).is_readable());
}

struct OutlineExport;

impl FromArray for OutlineExport {
    type Row = Order;

    fn array(&self) -> Vec<Order> {
        orders()
    }
}

impl WithColumns for OutlineExport {
    fn columns(&self) -> Vec<Column> {
        vec![
            Text::make("Name").collapse().comment("Customer", Some("Rivervo")),
            Hyperlink::make("Site").attribute("site"),
            Boolean::make("Paid").auto_filter_with([("equal", vec!["TRUE"])], "filters"),
        ]
    }
}

laravel_excel::export!(OutlineExport: FromArray, WithColumns);

fn part(bytes: &[u8], name: &str) -> String {
    use std::io::Read;
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut text = String::new();
    archive.by_name(name).unwrap().read_to_string(&mut text).unwrap();
    text
}

#[laravel::test(app = common::create)]
async fn the_file_holds_collapsed_columns_links_comments_and_filters(_app: Application) -> laravel::Result<()> {
    let bytes = Excel::raw(&OutlineExport, Type::Xlsx).await?;
    let sheet = part(&bytes, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains("collapsed=\"1\""), "{sheet}");
    assert!(sheet.contains("<hyperlink ref=\"B2\""), "{sheet}");
    assert!(sheet.contains("<autoFilter ref=\"C1:C3\""), "{sheet}");
    assert!(sheet.contains("val=\"TRUE\""), "{sheet}");
    let comments = part(&bytes, "xl/comments1.xml");
    assert!(
        comments.contains("Customer") && comments.contains("Rivervo"),
        "{comments}"
    );
    Ok(())
}

// ---------------------------------------------------------------------------------------------
// Other writers and readers
// ---------------------------------------------------------------------------------------------

struct Plain;

laravel_excel::import!(Plain:);

#[laravel::test(app = common::create)]
async fn html_is_written_and_other_formats_are_read(_app: Application) -> laravel::Result<()> {
    let _disk = common::disk().await?;
    let html = String::from_utf8(Excel::raw(&OutlineExport, Type::Html).await?)?;
    assert!(
        html.contains("<td style=\"font-weight:bold;\">Name</td>") || html.contains(">Name</td>"),
        "{html}"
    );
    assert!(html.contains("<a href=\"https://laravel.com\""), "{html}");
    assert!(
        html.contains("<col style=\"display:none\">") || html.contains("<col>"),
        "{html}"
    );

    laravel::storage::put("people.html", html.into_bytes()).await?;
    let sheets = Excel::to_array(&Plain, "people.html").await?;
    assert_eq!(sheets[0][1][0], Value::from("Patrick"));

    laravel::storage::put(
        "people.slk",
        b"ID;PWXL\nC;Y1;X1;K\"Name\"\nC;Y2;X1;K\"Taylor\"\nC;X2;K3\nE\n".to_vec(),
    )
    .await?;
    let sheets = Excel::to_array(&Plain, "people.slk").await?;
    assert_eq!(sheets[0][1][0], Value::from("Taylor"));
    assert_eq!(sheets[0][1][1], Value::Int(3));
    Ok(())
}

struct ChartExport;

impl FromArray for ChartExport {
    type Row = (&'static str, i64);

    fn array(&self) -> Vec<(&'static str, i64)> {
        vec![("Q1", 10), ("Q2", 20), ("Q3", 15)]
    }
}

impl WithCharts for ChartExport {
    fn charts(&self) -> Vec<laravel_excel::Chart> {
        vec![
            laravel_excel::Chart::new("sales", laravel_excel::ChartType::Column)
                .title("Sales")
                .series(Some("Sales"), Some("A1:A3"), "B1:B3")
                .axis_titles(Some("Quarter"), Some("Amount"))
                .position("D2", "K15"),
        ]
    }
}

laravel_excel::export!(ChartExport: FromArray, WithCharts);

#[laravel::test(app = common::create)]
async fn charts_are_written(_app: Application) -> laravel::Result<()> {
    let bytes = Excel::raw(&ChartExport, Type::Xlsx).await?;
    let chart = part(&bytes, "xl/charts/chart1.xml");
    assert!(chart.contains("<c:barChart>") && chart.contains("$B$1:$B$3"), "{chart}");
    assert!(chart.contains("Sales") && chart.contains("Quarter"), "{chart}");
    Ok(())
}

// A template made by an export with styles, then filled by another export.
struct TemplateSource;

impl FromArray for TemplateSource {
    type Row = [&'static str; 2];

    fn array(&self) -> Vec<[&'static str; 2]> {
        vec![["Invoice", ""], ["Item", "Amount"]]
    }
}

impl WithStyles for TemplateSource {
    fn styles(&self, _sheet: &mut laravel_excel::Worksheet) -> Vec<(String, Style)> {
        vec![("A1".into(), Style::new().bold().font_size(16.0).background("FFFF00"))]
    }
}

impl WithColumnWidths for TemplateSource {
    fn column_widths(&self) -> Vec<(&str, f64)> {
        vec![("A", 40.0)]
    }
}

laravel_excel::export!(TemplateSource: FromArray, WithStyles, WithColumnWidths);

struct FromTemplate {
    path: String,
}

impl FromArray for FromTemplate {
    type Row = (&'static str, i64);

    fn array(&self) -> Vec<(&'static str, i64)> {
        vec![("Hosting", 12)]
    }
}

impl WithExportTemplate for FromTemplate {
    fn export_template(&self) -> String {
        self.path.clone()
    }
}

impl WithEvents for FromTemplate {
    fn after_sheet(&self, event: &mut AfterSheet<'_>) -> laravel::Result<()> {
        let sheet = &*event.sheet;
        assert_eq!(sheet.get("A1")?, &Value::from("Invoice"));
        assert_eq!(sheet.get("A3")?, &Value::from("Hosting"));
        assert_eq!(sheet.get("B3")?, &Value::Int(12));
        let style = sheet.effective_style(Coordinate::new(1, 1));
        assert_eq!(style.font.bold, Some(true));
        assert_eq!(style.font.size, Some(16.0));
        assert_eq!(style.fill.as_deref(), Some("FFFF00"));
        // Excel stores the width with its padding: 40.7109375 for 40.
        let width = sheet.column_dimensions()[&1].width.unwrap_or_default();
        assert!((40.0..41.0).contains(&width), "{width}");
        Ok(())
    }
}

laravel_excel::export!(FromTemplate: FromArray, WithExportTemplate, WithEvents);

#[laravel::test(app = common::create)]
async fn exports_fill_a_template(_app: Application) -> laravel::Result<()> {
    let bytes = Excel::raw(&TemplateSource, Type::Xlsx).await?;
    let path = std::env::temp_dir().join(format!("excel-template-{}.xlsx", std::process::id()));
    std::fs::write(&path, bytes)?;
    let export = FromTemplate {
        path: path.to_string_lossy().into_owned(),
    };
    let result = Excel::raw(&export, Type::Xlsx).await;
    let _ = std::fs::remove_file(&path);
    assert!(!result?.is_empty());
    Ok(())
}
