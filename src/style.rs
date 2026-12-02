//! Cell styles: the subset of PhpSpreadsheet's `Style::applyFromArray()` that Laravel Excel's
//! `WithStyles`, `WithDefaultStyles`, `WithBackgroundColor` and `WithColumnFormatting` use.

use serde::{Deserialize, Serialize};

/// A style to apply to cells, rows or columns. Every unset part leaves the cell's current style
/// alone, as `applyFromArray()` does.
///
/// ```
/// use laravel_excel::style::{Horizontal, Style};
///
/// let heading = Style::new().bold().font_size(14.0).background("FFFF00").horizontal(Horizontal::Center);
/// ```
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
pub struct Style {
    /// The font.
    #[serde(default)]
    pub font: Font,
    /// The solid fill color, as `RRGGBB` or `AARRGGBB` hex.
    #[serde(default)]
    pub fill: Option<String>,
    /// The alignment.
    #[serde(default)]
    pub alignment: Alignment,
    /// The borders.
    #[serde(default)]
    pub borders: Borders,
    /// The number format code, such as `0.00` or `dd/mm/yyyy`.
    #[serde(default)]
    pub number_format: Option<String>,
}

/// A style's font.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
pub struct Font {
    /// Bold text.
    pub bold: Option<bool>,
    /// Italic text.
    pub italic: Option<bool>,
    /// Underlined text.
    pub underline: Option<bool>,
    /// Struck through text.
    pub strikethrough: Option<bool>,
    /// The font size in points.
    pub size: Option<f64>,
    /// The font name, such as `Arial`.
    pub name: Option<String>,
    /// The font color, as `RRGGBB` or `AARRGGBB` hex.
    pub color: Option<String>,
}

/// Horizontal alignment: PhpSpreadsheet's `Alignment::HORIZONTAL_*`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum Horizontal {
    /// `general`.
    General,
    /// `left`.
    Left,
    /// `right`.
    Right,
    /// `center`.
    Center,
    /// `centerContinuous`.
    CenterContinuous,
    /// `justify`.
    Justify,
    /// `fill`.
    Fill,
    /// `distributed`.
    Distributed,
}

/// Vertical alignment: PhpSpreadsheet's `Alignment::VERTICAL_*`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum Vertical {
    /// `bottom`.
    Bottom,
    /// `top`.
    Top,
    /// `center`.
    Center,
    /// `justify`.
    Justify,
    /// `distributed`.
    Distributed,
}

/// A style's alignment.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
pub struct Alignment {
    /// Horizontal alignment.
    pub horizontal: Option<Horizontal>,
    /// Vertical alignment.
    pub vertical: Option<Vertical>,
    /// Wrap the text.
    pub wrap_text: Option<bool>,
    /// The indent level.
    pub indent: Option<u8>,
    /// The text rotation in degrees, from -90 to 90.
    pub text_rotation: Option<i16>,
}

/// A border's line style: PhpSpreadsheet's `Border::BORDER_*`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum BorderStyle {
    /// `none`.
    None,
    /// `thin`.
    Thin,
    /// `medium`.
    Medium,
    /// `thick`.
    Thick,
    /// `dashed`.
    Dashed,
    /// `dotted`.
    Dotted,
    /// `double`.
    Double,
    /// `hair`.
    Hair,
    /// `mediumDashed`.
    MediumDashed,
    /// `dashDot`.
    DashDot,
    /// `mediumDashDot`.
    MediumDashDot,
    /// `dashDotDot`.
    DashDotDot,
    /// `mediumDashDotDot`.
    MediumDashDotDot,
    /// `slantDashDot`.
    SlantDashDot,
}

/// One border of a cell.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Border {
    /// The line style.
    pub style: BorderStyle,
    /// The color, as `RRGGBB` hex, or black.
    pub color: Option<String>,
}

/// A cell's borders.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
pub struct Borders {
    /// The top border.
    pub top: Option<Border>,
    /// The bottom border.
    pub bottom: Option<Border>,
    /// The left border.
    pub left: Option<Border>,
    /// The right border.
    pub right: Option<Border>,
}

macro_rules! merge {
    ($target:expr, $source:expr, $($field:ident),*) => {
        $(
            if $source.$field.is_some() {
                $target.$field = $source.$field.clone();
            }
        )*
    };
}

impl Style {
    /// An empty style, which changes nothing.
    pub fn new() -> Self {
        Self::default()
    }

    /// Whether the style changes nothing.
    pub fn is_empty(&self) -> bool {
        *self == Self::default()
    }

    /// Applies `other` on top of this style: the parts `other` sets replace this style's.
    pub fn apply(&mut self, other: &Style) {
        merge!(
            self.font,
            other.font,
            bold,
            italic,
            underline,
            strikethrough,
            size,
            name,
            color
        );
        merge!(self, other, fill, number_format);
        merge!(
            self.alignment,
            other.alignment,
            horizontal,
            vertical,
            wrap_text,
            indent,
            text_rotation
        );
        merge!(self.borders, other.borders, top, bottom, left, right);
    }

    /// This style with `other` applied on top.
    pub fn merged(&self, other: &Style) -> Style {
        let mut style = self.clone();
        style.apply(other);
        style
    }

    /// Bold text: `['font' => ['bold' => true]]`.
    pub fn bold(mut self) -> Self {
        self.font.bold = Some(true);
        self
    }

    /// Italic text.
    pub fn italic(mut self) -> Self {
        self.font.italic = Some(true);
        self
    }

    /// Underlined text.
    pub fn underline(mut self) -> Self {
        self.font.underline = Some(true);
        self
    }

    /// Struck through text.
    pub fn strikethrough(mut self) -> Self {
        self.font.strikethrough = Some(true);
        self
    }

    /// The font size in points.
    pub fn font_size(mut self, size: f64) -> Self {
        self.font.size = Some(size);
        self
    }

    /// The font name.
    pub fn font_name(mut self, name: impl Into<String>) -> Self {
        self.font.name = Some(name.into());
        self
    }

    /// The font color, as `RRGGBB` or `AARRGGBB` hex.
    pub fn font_color(mut self, color: impl Into<String>) -> Self {
        self.font.color = Some(color.into());
        self
    }

    /// A solid background color, as `RRGGBB` or `AARRGGBB` hex:
    /// `['fill' => ['fillType' => 'solid', 'startColor' => ['argb' => ..]]]`.
    pub fn background(mut self, color: impl Into<String>) -> Self {
        self.fill = Some(color.into());
        self
    }

    /// Horizontal alignment.
    pub fn horizontal(mut self, horizontal: Horizontal) -> Self {
        self.alignment.horizontal = Some(horizontal);
        self
    }

    /// Vertical alignment.
    pub fn vertical(mut self, vertical: Vertical) -> Self {
        self.alignment.vertical = Some(vertical);
        self
    }

    /// Wraps the text.
    pub fn wrap_text(mut self) -> Self {
        self.alignment.wrap_text = Some(true);
        self
    }

    /// The indent level.
    pub fn indent(mut self, indent: u8) -> Self {
        self.alignment.indent = Some(indent);
        self
    }

    /// Rotates the text, in degrees from -90 to 90.
    pub fn text_rotation(mut self, degrees: i16) -> Self {
        self.alignment.text_rotation = Some(degrees);
        self
    }

    /// The same border on all four sides: `['borders' => ['allBorders' => [..]]]`.
    pub fn border(mut self, style: BorderStyle) -> Self {
        let border = Some(Border { style, color: None });
        self.borders = Borders {
            top: border.clone(),
            bottom: border.clone(),
            left: border.clone(),
            right: border,
        };
        self
    }

    /// The same colored border on all four sides.
    pub fn border_with_color(mut self, style: BorderStyle, color: impl Into<String>) -> Self {
        let border = Some(Border {
            style,
            color: Some(color.into()),
        });
        self.borders = Borders {
            top: border.clone(),
            bottom: border.clone(),
            left: border.clone(),
            right: border,
        };
        self
    }

    /// The top border.
    pub fn border_top(mut self, style: BorderStyle) -> Self {
        self.borders.top = Some(Border { style, color: None });
        self
    }

    /// The bottom border.
    pub fn border_bottom(mut self, style: BorderStyle) -> Self {
        self.borders.bottom = Some(Border { style, color: None });
        self
    }

    /// The left border.
    pub fn border_left(mut self, style: BorderStyle) -> Self {
        self.borders.left = Some(Border { style, color: None });
        self
    }

    /// The right border.
    pub fn border_right(mut self, style: BorderStyle) -> Self {
        self.borders.right = Some(Border { style, color: None });
        self
    }

    /// The number format code: `['numberFormat' => ['formatCode' => ..]]`.
    pub fn number_format(mut self, format: impl Into<String>) -> Self {
        self.number_format = Some(format.into());
        self
    }
}

/// Normalizes a hex color to `RRGGBB`, dropping a leading `#` and an alpha channel.
pub(crate) fn rgb(color: &str) -> Option<u32> {
    let hex = color.trim().trim_start_matches('#');
    let hex = if hex.len() == 8 { &hex[2..] } else { hex };
    if hex.len() != 6 {
        return None;
    }
    u32::from_str_radix(hex, 16).ok()
}

/// Number format codes: the `NumberFormat::FORMAT_*` constants of PhpSpreadsheet.
pub mod number_format {
    pub use crate::number_formatter::format_value;

    /// `NumberFormat::FORMAT_GENERAL`.
    pub const FORMAT_GENERAL: &str = "General";
    /// `NumberFormat::FORMAT_TEXT`.
    pub const FORMAT_TEXT: &str = "@";
    /// `NumberFormat::FORMAT_NUMBER`.
    pub const FORMAT_NUMBER: &str = "0";
    /// `NumberFormat::FORMAT_NUMBER_0`.
    pub const FORMAT_NUMBER_0: &str = "0.0";
    /// `NumberFormat::FORMAT_NUMBER_00`.
    pub const FORMAT_NUMBER_00: &str = "0.00";
    /// `NumberFormat::FORMAT_NUMBER_COMMA_SEPARATED1`.
    pub const FORMAT_NUMBER_COMMA_SEPARATED1: &str = "#,##0.00";
    /// `NumberFormat::FORMAT_NUMBER_COMMA_SEPARATED2`.
    pub const FORMAT_NUMBER_COMMA_SEPARATED2: &str = "#,##0.00_-";
    /// `NumberFormat::FORMAT_PERCENTAGE`.
    pub const FORMAT_PERCENTAGE: &str = "0%";
    /// `NumberFormat::FORMAT_PERCENTAGE_0`.
    pub const FORMAT_PERCENTAGE_0: &str = "0.0%";
    /// `NumberFormat::FORMAT_PERCENTAGE_00`.
    pub const FORMAT_PERCENTAGE_00: &str = "0.00%";
    /// `NumberFormat::FORMAT_DATE_YYYYMMDD`.
    pub const FORMAT_DATE_YYYYMMDD: &str = "yyyy-mm-dd";
    /// `NumberFormat::FORMAT_DATE_DDMMYYYY`.
    pub const FORMAT_DATE_DDMMYYYY: &str = "dd/mm/yyyy";
    /// `NumberFormat::FORMAT_DATE_DMYSLASH`.
    pub const FORMAT_DATE_DMYSLASH: &str = "d/m/yy";
    /// `NumberFormat::FORMAT_DATE_DMYMINUS`.
    pub const FORMAT_DATE_DMYMINUS: &str = "d-m-yy";
    /// `NumberFormat::FORMAT_DATE_DMMINUS`.
    pub const FORMAT_DATE_DMMINUS: &str = "d-m";
    /// `NumberFormat::FORMAT_DATE_MYMINUS`.
    pub const FORMAT_DATE_MYMINUS: &str = "m-yy";
    /// `NumberFormat::FORMAT_DATE_XLSX14`.
    pub const FORMAT_DATE_XLSX14: &str = "mm-dd-yy";
    /// `NumberFormat::FORMAT_DATE_XLSX15`.
    pub const FORMAT_DATE_XLSX15: &str = "d-mmm-yy";
    /// `NumberFormat::FORMAT_DATE_XLSX16`.
    pub const FORMAT_DATE_XLSX16: &str = "d-mmm";
    /// `NumberFormat::FORMAT_DATE_XLSX17`.
    pub const FORMAT_DATE_XLSX17: &str = "mmm-yy";
    /// `NumberFormat::FORMAT_DATE_XLSX22`.
    pub const FORMAT_DATE_XLSX22: &str = "m/d/yy h:mm";
    /// `NumberFormat::FORMAT_DATE_DATETIME`.
    pub const FORMAT_DATE_DATETIME: &str = "d/m/yy h:mm";
    /// `NumberFormat::FORMAT_DATE_TIME1`.
    pub const FORMAT_DATE_TIME1: &str = "h:mm AM/PM";
    /// `NumberFormat::FORMAT_DATE_TIME2`.
    pub const FORMAT_DATE_TIME2: &str = "h:mm:ss AM/PM";
    /// `NumberFormat::FORMAT_DATE_TIME3`.
    pub const FORMAT_DATE_TIME3: &str = "h:mm";
    /// `NumberFormat::FORMAT_DATE_TIME4`.
    pub const FORMAT_DATE_TIME4: &str = "h:mm:ss";
    /// `NumberFormat::FORMAT_DATE_TIME5`.
    pub const FORMAT_DATE_TIME5: &str = "mm:ss";
    /// `NumberFormat::FORMAT_DATE_TIME6`.
    pub const FORMAT_DATE_TIME6: &str = "h:mm:ss";
    /// `NumberFormat::FORMAT_DATE_TIME8`.
    pub const FORMAT_DATE_TIME8: &str = "h:mm:ss;@";
    /// `NumberFormat::FORMAT_DATE_YYYYMMDDSLASH`.
    pub const FORMAT_DATE_YYYYMMDDSLASH: &str = "yyyy/mm/dd;@";
}
