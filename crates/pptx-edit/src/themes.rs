//! The deck's theme: its colour and font schemes, applied from a built-in set or another deck.

use std::collections::{BTreeMap, HashMap};
use std::sync::Arc;

use ooxml_drawingml::{ColorValue, Theme, resolve_color_value_to_hex_with_theme};
use pptx_parse::{PptxPackage, ThemeWrite};
use serde::{Deserialize, Serialize};
use yrs::types::Attrs;
use yrs::types::text::YChange;
use yrs::{Any, Map, MapRef, ReadTxn, Text, Transact, TransactionMut, WriteTxn};

use crate::deck::{map_string, required_map};
use crate::story::{COLOR_SCHEME, out_len};
use crate::{DeckSession, EditCtx, EditError, EditResult, STORIES, SlideSnapshot, THEMES};

/// The colour slots of a theme, in the order a scheme lists them.
pub const THEME_COLOR_SLOTS: [&str; 12] = [
    "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];
/// The most UTF-16 units of a theme's name or of a typeface.
pub const MAX_THEME_NAME_UNITS: usize = 128;

const NAME: &str = "name";
const MAJOR: &str = "font:major";
const MINOR: &str = "font:minor";

fn color_key(slot: &str) -> String {
    format!("color:{slot}")
}

/// A theme's headings and body typefaces.
#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ThemeFonts {
    pub major: String,
    pub minor: String,
}

/// A theme's name, its twelve colours as `#RRGGBB` by slot, and its fonts.
#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ThemeDefinition {
    pub name: String,
    pub colors: BTreeMap<String, String>,
    pub fonts: ThemeFonts,
}

/// A theme shipped with the editor, and the colours a picker previews it with.
#[derive(Clone, Debug, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct BuiltinTheme {
    pub id: &'static str,
    #[serde(flatten)]
    pub theme: ThemeDefinition,
    /// Background, text and the first four accents, as `#RRGGBB`.
    pub preview: Vec<String>,
}

/// The deck's theme as its first master uses it.
#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DeckTheme {
    pub part_path: String,
    #[serde(flatten)]
    pub theme: ThemeDefinition,
}

#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ThemeReceipt {
    pub changed: bool,
    pub theme: ThemeDefinition,
}

/// Headings or body.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ThemeFontSlot {
    Major,
    Minor,
}

pub(crate) fn theme_error(message: impl Into<String>) -> EditError {
    EditError::InvalidTheme(message.into())
}

fn check_text(value: &str, what: &str) -> EditResult<()> {
    if value.trim().is_empty() {
        return Err(theme_error(format!("a theme's {what} cannot be empty")));
    }
    if value.encode_utf16().count() > MAX_THEME_NAME_UNITS {
        return Err(theme_error(format!(
            "a theme's {what} exceeds {MAX_THEME_NAME_UNITS} characters"
        )));
    }
    crate::model::validate_xml_text(value)
}

/// `#RRGGBB` or `RRGGBB` as `RRGGBB` in capitals.
pub(crate) fn normalized_color(value: &str) -> EditResult<String> {
    let hex = value.strip_prefix('#').unwrap_or(value);
    if hex.len() == 6 && hex.bytes().all(|byte| byte.is_ascii_hexdigit()) {
        Ok(hex.to_ascii_uppercase())
    } else {
        Err(theme_error(format!("{value:?} is not a #RRGGBB colour")))
    }
}

fn check_slot(slot: &str) -> EditResult<()> {
    if THEME_COLOR_SLOTS.contains(&slot) {
        Ok(())
    } else {
        Err(theme_error(format!("{slot:?} is not a theme colour")))
    }
}

impl ThemeDefinition {
    /// Checks the name, every slot and the fonts, and writes colours as `#RRGGBB` in capitals.
    pub fn normalized(&self) -> EditResult<Self> {
        check_text(&self.name, "name")?;
        check_text(&self.fonts.major, "heading font")?;
        check_text(&self.fonts.minor, "body font")?;
        if self.colors.len() != THEME_COLOR_SLOTS.len() {
            return Err(theme_error(format!(
                "a theme names all {} colours: {}",
                THEME_COLOR_SLOTS.len(),
                THEME_COLOR_SLOTS.join(", ")
            )));
        }
        let mut colors = BTreeMap::new();
        for (slot, color) in &self.colors {
            check_slot(slot)?;
            colors.insert(slot.clone(), format!("#{}", normalized_color(color)?));
        }
        Ok(Self {
            name: self.name.clone(),
            colors,
            fonts: self.fonts.clone(),
        })
    }

    fn of(theme: &Theme) -> Self {
        Self {
            name: theme.name.clone(),
            colors: THEME_COLOR_SLOTS
                .iter()
                .map(|slot| {
                    let hex = theme.color_scheme.get(slot).unwrap_or("000000");
                    (
                        (*slot).to_owned(),
                        format!("#{}", hex.trim_start_matches('#').to_ascii_uppercase()),
                    )
                })
                .collect(),
            fonts: ThemeFonts {
                major: theme.font_scheme.major_font.latin.clone(),
                minor: theme.font_scheme.minor_font.latin.clone(),
            },
        }
    }
}

struct Builtin {
    id: &'static str,
    name: &'static str,
    major: &'static str,
    minor: &'static str,
    colors: [&'static str; 12],
}

const BUILTINS: [Builtin; 8] = [
    Builtin {
        id: "classic",
        name: "Classic",
        major: "Calibri Light",
        minor: "Calibri",
        colors: [
            "1F2328", "FFFFFF", "2F3E57", "EEF1F5", "2F6FDE", "E0752D", "8A94A6", "F2B632",
            "3A9AD9", "4CA36A", "2F6FDE", "7A4FB5",
        ],
    },
    Builtin {
        id: "slate",
        name: "Slate",
        major: "Segoe UI Semibold",
        minor: "Segoe UI",
        colors: [
            "0F172A", "FFFFFF", "1E293B", "E2E8F0", "0EA5A4", "6366F1", "F59E0B", "EF4444",
            "22C55E", "64748B", "0EA5A4", "6366F1",
        ],
    },
    Builtin {
        id: "ocean",
        name: "Ocean",
        major: "Arial",
        minor: "Arial",
        colors: [
            "0B2545", "FFFFFF", "13315C", "E6F0FA", "1B6CA8", "1FA2B8", "45C4B0", "8DA9C4",
            "F28C38", "5C6F82", "1B6CA8", "6C4AB6",
        ],
    },
    Builtin {
        id: "forest",
        name: "Forest",
        major: "Georgia",
        minor: "Calibri",
        colors: [
            "1E2A22", "FFFFFF", "2D4A35", "EEF2EA", "2E7D4F", "8BAA3C", "C9A227", "B5652E",
            "4E8FA3", "6B705C", "2E7D4F", "8C5E9E",
        ],
    },
    Builtin {
        id: "sunset",
        name: "Sunset",
        major: "Cambria",
        minor: "Calibri",
        colors: [
            "2B1B17", "FFFFFF", "5A2A27", "FBF1EA", "E4572E", "F3A712", "D1495B", "8F5E99",
            "29335C", "A89F91", "C2410C", "8F5E99",
        ],
    },
    Builtin {
        id: "berry",
        name: "Berry",
        major: "Segoe UI Semibold",
        minor: "Segoe UI",
        colors: [
            "26131F", "FFFFFF", "4A1D3F", "F6EEF3", "A4246A", "E45A84", "F29E4C", "5E60CE",
            "48BFE3", "7D6B7D", "A4246A", "5E60CE",
        ],
    },
    Builtin {
        id: "paper",
        name: "Paper",
        major: "Georgia",
        minor: "Georgia",
        colors: [
            "2A2622", "FFFDF8", "4A433B", "F3EDE2", "9C6B3C", "3F6E8C", "B23A48", "6A8D73",
            "D9A441", "7C7468", "3F6E8C", "9C6B3C",
        ],
    },
    Builtin {
        id: "graphite",
        name: "Graphite",
        major: "Arial",
        minor: "Arial",
        colors: [
            "111111", "FFFFFF", "3A3A3A", "EDEDED", "0A84FF", "5E5E5E", "8E8E8E", "B5B5B5",
            "FF9F0A", "30D158", "0A84FF", "8E8E8E",
        ],
    },
];

/// The themes the editor ships, in the order a picker lists them.
pub fn builtin_themes() -> Vec<BuiltinTheme> {
    BUILTINS
        .iter()
        .map(|builtin| {
            let colors: BTreeMap<String, String> = THEME_COLOR_SLOTS
                .iter()
                .zip(builtin.colors)
                .map(|(slot, hex)| ((*slot).to_owned(), format!("#{hex}")))
                .collect();
            let preview = ["lt1", "dk1", "accent1", "accent2", "accent3", "accent4"]
                .iter()
                .map(|slot| colors[*slot].clone())
                .collect();
            BuiltinTheme {
                id: builtin.id,
                theme: ThemeDefinition {
                    name: builtin.name.to_owned(),
                    colors,
                    fonts: ThemeFonts {
                        major: builtin.major.to_owned(),
                        minor: builtin.minor.to_owned(),
                    },
                },
                preview,
            }
        })
        .collect()
}

/// The built-in theme `id`.
pub fn builtin_theme(id: &str) -> EditResult<ThemeDefinition> {
    builtin_themes()
        .into_iter()
        .find(|theme| theme.id == id)
        .map(|theme| theme.theme)
        .ok_or_else(|| theme_error(format!("no built-in theme is {id:?}")))
}

/// The theme of a deck or template's first master, from its bytes.
pub fn theme_from_file(bytes: &[u8]) -> EditResult<ThemeDefinition> {
    let package =
        pptx_parse::parse_pptx(bytes).map_err(|error| EditError::Parse(error.to_string()))?;
    let theme = package
        .masters
        .iter()
        .find_map(|master| master.theme_part_path.as_deref())
        .and_then(|path| package.themes.iter().find(|theme| theme.part_path == path))
        .or_else(|| package.themes.first())
        .ok_or_else(|| theme_error("the file has no theme"))?;
    ThemeDefinition::of(&theme.theme).normalized()
}

/// What edits set on one theme part.
#[derive(Clone, Debug, Default, Eq, PartialEq)]
pub(crate) struct ThemeOverride {
    pub name: Option<String>,
    /// `RRGGBB` by slot.
    pub colors: BTreeMap<String, String>,
    pub major: Option<String>,
    pub minor: Option<String>,
}

/// The root key of one field of a theme part, so each field merges on its own.
fn field_key(part: &str, field: &str) -> String {
    format!("{part}#{field}")
}

impl ThemeOverride {
    fn set(&mut self, field: &str, value: String) {
        match field {
            NAME => self.name = Some(value),
            MAJOR => self.major = Some(value),
            MINOR => self.minor = Some(value),
            _ => {
                if let Some(slot) = field.strip_prefix("color:")
                    && THEME_COLOR_SLOTS.contains(&slot)
                    && let Ok(color) = normalized_color(&value)
                {
                    self.colors.insert(slot.to_owned(), color);
                }
            }
        }
    }

    fn apply(&self, theme: &mut Theme) {
        if let Some(name) = &self.name {
            theme.name.clone_from(name);
        }
        for (slot, color) in &self.colors {
            theme.color_scheme.set(slot, color.clone());
        }
        if let Some(major) = &self.major {
            theme.font_scheme.major_font.latin.clone_from(major);
        }
        if let Some(minor) = &self.minor {
            theme.font_scheme.minor_font.latin.clone_from(minor);
        }
    }

    fn is_empty(&self) -> bool {
        *self == Self::default()
    }
}

/// What edits set on the theme parts, by part path.
pub(crate) fn live_overrides<T: ReadTxn>(txn: &T) -> BTreeMap<String, ThemeOverride> {
    let Some(themes) = txn.get_map(THEMES) else {
        return BTreeMap::new();
    };
    let mut overrides: BTreeMap<String, ThemeOverride> = BTreeMap::new();
    for key in themes.keys(txn) {
        let (Some((part, field)), Some(value)) =
            (key.rsplit_once('#'), map_string(&themes, txn, key))
        else {
            continue;
        };
        if !value.is_empty() {
            overrides
                .entry(part.to_owned())
                .or_default()
                .set(field, value);
        }
    }
    overrides.retain(|_, entry| !entry.is_empty());
    overrides
}

/// Puts the overrides into `package`'s parsed themes; true when one applied.
pub(crate) fn apply_overrides(
    package: &mut PptxPackage,
    overrides: &BTreeMap<String, ThemeOverride>,
) -> bool {
    let mut applied = false;
    for part in &mut package.themes {
        if let Some(entry) = overrides.get(&part.part_path) {
            entry.apply(&mut part.theme);
            applied = true;
        }
    }
    applied
}

pub(crate) fn theme_writes(overrides: &BTreeMap<String, ThemeOverride>) -> Vec<ThemeWrite> {
    overrides
        .iter()
        .map(|(part_path, entry)| ThemeWrite {
            part_path: part_path.clone(),
            name: entry.name.clone(),
            colors: entry.colors.clone(),
            major: entry.major.clone(),
            minor: entry.minor.clone(),
        })
        .collect()
}

/// The theme parts the deck's masters use, in master order.
fn theme_parts(package: &PptxPackage) -> Vec<String> {
    let mut parts: Vec<String> = Vec::new();
    for path in package
        .masters
        .iter()
        .filter_map(|master| master.theme_part_path.clone())
    {
        if !parts.contains(&path) && package.themes.iter().any(|theme| theme.part_path == path) {
            parts.push(path);
        }
    }
    if parts.is_empty()
        && let Some(theme) = package.themes.first()
    {
        parts.push(theme.part_path.clone());
    }
    parts
}

/// One change to the deck's theme: a whole theme, or one colour, font or name.
#[derive(Default)]
struct ThemeChange {
    name: Option<String>,
    colors: Vec<(String, String)>,
    major: Option<String>,
    minor: Option<String>,
}

impl ThemeChange {
    fn whole(theme: &ThemeDefinition) -> EditResult<Self> {
        let theme = theme.normalized()?;
        Ok(Self {
            name: Some(theme.name),
            colors: theme
                .colors
                .into_iter()
                .map(|(slot, color)| (slot, color.trim_start_matches('#').to_owned()))
                .collect(),
            major: Some(theme.fonts.major),
            minor: Some(theme.fonts.minor),
        })
    }

    fn apply(&self, theme: &mut Theme) {
        if let Some(name) = &self.name {
            theme.name.clone_from(name);
        }
        for (slot, color) in &self.colors {
            theme.color_scheme.set(slot, color.clone());
        }
        if let Some(major) = &self.major {
            theme.font_scheme.major_font.latin.clone_from(major);
        }
        if let Some(minor) = &self.minor {
            theme.font_scheme.minor_font.latin.clone_from(minor);
        }
    }

    fn write(&self, txn: &mut TransactionMut<'_>, themes: &MapRef, part: &str) {
        if let Some(name) = &self.name {
            themes.insert(txn, field_key(part, NAME), name.as_str());
        }
        for (slot, color) in &self.colors {
            themes.insert(txn, field_key(part, &color_key(slot)), color.as_str());
        }
        if let Some(major) = &self.major {
            themes.insert(txn, field_key(part, MAJOR), major.as_str());
        }
        if let Some(minor) = &self.minor {
            themes.insert(txn, field_key(part, MINOR), minor.as_str());
        }
    }
}

/// Every story the deck draws, with the slide part and layout its theme resolves through.
fn story_scopes(
    slides: &[SlideSnapshot],
    masters: &[(SlideSnapshot, Option<String>, Option<String>)],
) -> Vec<(String, Option<String>, Option<String>)> {
    fn collect(shapes: &[crate::ShapeSnapshot], ids: &mut Vec<String>) {
        for shape in shapes {
            ids.extend(shape.text_stories.iter().map(|story| story.id.clone()));
            collect(&shape.children, ids);
        }
    }
    let mut scopes = Vec::new();
    for slide in slides {
        let mut ids = Vec::new();
        collect(&slide.shapes, &mut ids);
        scopes.extend(ids.into_iter().map(|id| {
            (
                id,
                slide.source_part_path.clone(),
                slide.layout_part_path.clone(),
            )
        }));
    }
    for (master, slide_part, layout) in masters {
        let mut ids = Vec::new();
        collect(&master.shapes, &mut ids);
        scopes.extend(
            ids.into_iter()
                .map(|id| (id, slide_part.clone(), layout.clone())),
        );
    }
    scopes
}

/// Rewrites the colour of every run that takes it from the theme to what `package`'s themes
/// resolve it to.
fn recolor_runs(
    txn: &mut TransactionMut<'_>,
    package: &PptxPackage,
    scopes: &[(String, Option<String>, Option<String>)],
) -> EditResult<()> {
    let stories = required_map(txn, STORIES)?;
    let mut themes: HashMap<(Option<String>, Option<String>), Theme> = HashMap::new();
    for (story_id, slide_part, layout) in scopes {
        let key = crate::table::storage_key(txn, story_id)?;
        let Some(text) = stories
            .get(txn, &key)
            .and_then(|value| value.cast::<yrs::TextRef>().ok())
        else {
            continue;
        };
        let theme = themes
            .entry((slide_part.clone(), layout.clone()))
            .or_insert_with(|| {
                pptx_parse::slide_theme(package, slide_part.as_deref(), layout.as_deref())
            })
            .clone();
        let mut offset = 0;
        let mut writes = Vec::new();
        for diff in text.diff(txn, YChange::identity) {
            let length = out_len(&diff.insert);
            if let Some(attrs) = diff.attributes.as_deref()
                && let Some(Any::String(scheme)) = attrs.get(COLOR_SCHEME)
                && let Ok(color) = serde_json::from_str::<ColorValue>(scheme)
                && let Some(hex) = resolve_color_value_to_hex_with_theme(Some(&color), Some(&theme))
            {
                let current = match attrs.get("color") {
                    Some(Any::String(value)) => Some(value.to_string()),
                    _ => None,
                };
                if current.as_deref().map(str::to_ascii_uppercase) != Some(hex.to_ascii_uppercase())
                {
                    writes.push((offset, length, hex));
                }
            }
            offset += length;
        }
        for (start, length, hex) in writes {
            text.format(
                txn,
                start,
                length,
                Attrs::from([(Arc::from("color"), Any::from(hex))]),
            );
        }
    }
    Ok(())
}

impl DeckSession {
    /// The deck's theme as its first master uses it, with what edits set.
    pub fn theme(&self) -> EditResult<DeckTheme> {
        let parts = theme_parts(&self.package);
        let part_path = parts
            .first()
            .cloned()
            .ok_or_else(|| theme_error("the deck has no theme"))?;
        let mut theme = self
            .package
            .themes
            .iter()
            .find(|theme| theme.part_path == part_path)
            .map(|part| part.theme.clone())
            .unwrap_or_default();
        if let Some(entry) = live_overrides(&self.doc.transact()).get(&part_path) {
            entry.apply(&mut theme);
        }
        Ok(DeckTheme {
            part_path,
            theme: ThemeDefinition::of(&theme),
        })
    }

    /// Gives every master of the deck `theme`'s colours, fonts and name as one change: shapes and
    /// text that take theirs from the theme follow.
    pub fn apply_theme(
        &self,
        context: &EditCtx,
        theme: &ThemeDefinition,
    ) -> EditResult<ThemeReceipt> {
        let change = ThemeChange::whole(theme)?;
        self.change_theme(context, change)
    }

    /// Applies the built-in theme `id`.
    pub fn apply_builtin_theme(&self, context: &EditCtx, id: &str) -> EditResult<ThemeReceipt> {
        self.apply_theme(context, &builtin_theme(id)?)
    }

    /// Sets one colour of the deck's theme.
    pub fn set_theme_color(
        &self,
        context: &EditCtx,
        slot: &str,
        color: &str,
    ) -> EditResult<ThemeReceipt> {
        check_slot(slot)?;
        let color = normalized_color(color)?;
        self.change_theme(
            context,
            ThemeChange {
                colors: vec![(slot.to_owned(), color)],
                ..ThemeChange::default()
            },
        )
    }

    /// Sets the deck theme's heading or body typeface.
    pub fn set_theme_font(
        &self,
        context: &EditCtx,
        slot: ThemeFontSlot,
        typeface: &str,
    ) -> EditResult<ThemeReceipt> {
        check_text(typeface, "font")?;
        let typeface = Some(typeface.to_owned());
        self.change_theme(
            context,
            match slot {
                ThemeFontSlot::Major => ThemeChange {
                    major: typeface,
                    ..ThemeChange::default()
                },
                ThemeFontSlot::Minor => ThemeChange {
                    minor: typeface,
                    ..ThemeChange::default()
                },
            },
        )
    }

    fn change_theme(&self, context: &EditCtx, change: ThemeChange) -> EditResult<ThemeReceipt> {
        let parts = theme_parts(&self.package);
        if parts.is_empty() {
            return Err(theme_error("the deck has no theme"));
        }
        let before = self.theme()?;
        let mut after = self.render_package().as_ref().clone();
        for part in &mut after.themes {
            if parts.contains(&part.part_path) {
                change.apply(&mut part.theme);
            }
        }
        let theme = ThemeDefinition::of(
            &after
                .themes
                .iter()
                .find(|part| part.part_path == before.part_path)
                .map(|part| part.theme.clone())
                .unwrap_or_default(),
        );
        if theme == before.theme {
            return Ok(ThemeReceipt {
                changed: false,
                theme,
            });
        }
        let slides = self.snapshot()?.slides;
        let masters = if self.masters_materialized() {
            let snapshots = self.master_snapshots(&self.package)?;
            crate::masters::master_view(&self.package)
                .into_iter()
                .zip(snapshots)
                .map(|((_, layout), snapshot)| (snapshot, None, layout))
                .collect()
        } else {
            Vec::new()
        };
        let scopes = story_scopes(&slides, &masters);
        self.with_undo_capture(|| {
            let mut txn = self.transact_for(context);
            let themes = txn.get_or_insert_map(THEMES);
            for part in &parts {
                change.write(&mut txn, &themes, part);
            }
            recolor_runs(&mut txn, &after, &scopes)
        })?;
        Ok(ThemeReceipt {
            changed: true,
            theme,
        })
    }
}
