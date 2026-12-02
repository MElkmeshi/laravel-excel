# Changelog

All notable changes to this package are documented here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow [Semantic Versioning](https://semver.org/).

## Unreleased

## 0.2.1 — 2026-12-02

- HTML writer: links with a scheme other than `http`, `https`, `file`, `ftp`, `mailto` or `s3` (such as `javascript:`) are written as text, font names are escaped as CSS, colors that aren't hex are left out, and style attributes are escaped, as PhpSpreadsheet's HTML writer does.

## 0.2.0 — 2026-12-02

- `WithColumns` and the typed columns of Laravel Excel 4: `Column`, `Text`, `Number`, `Decimal`, `Price`, `Percentage`, `Date`, `DateTime`, `Time`, `Boolean`, `Formula`, `Hyperlink`, `RichText`, `Image`, `Enum`, `EmptyCell` and `Column::multiple`, with styles, sizes, comments, filters, casts and heading matching.
- Concerns: `FromScout` (`scout` feature), `WithCharts`, `WithExportTemplate`, `WithFormatData`, `WithReadFilter`, `WithSkipDuplicates`, `WithProgressBar`, `WithConditionalSheets`, `HasReferencesToOtherSheets`, `WithStrictNullComparison` on imports, and `custom_validation_attributes` on `WithValidation`.
- `AdvancedValueBinder` (and `ValueBinderKind::Advanced`); value binders can set a number format.
- Writers: HTML, and PDF through laravel-pdf (`pdf` feature). Readers: SLK, SpreadsheetML 2003 (XML), Gnumeric and HTML.
- XLSX: links, comments, rich text, hidden and collapsed columns, column filters and charts are written; styles, number formats, rich text, links, images, widths, heights and merges are read when needed.
- Number formats are applied to values (`number_format::format_value`), as `NumberFormat::toFormattedString()` does.
- `SheetWriter::append` returns a `Result`.

## 0.1.1 — 2026-12-02

- Fix a broken link in the events documentation.

## 0.1.0 — 2026-12-02

First release.
