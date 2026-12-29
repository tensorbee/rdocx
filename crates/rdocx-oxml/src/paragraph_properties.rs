//! Paragraph properties (`CT_PPr`).

use quick_xml::escape::escape;
use quick_xml::events::{BytesEnd, BytesStart, Event};
use quick_xml::{Reader, Writer, XmlVersion};

use crate::borders::{CT_PBdr, CT_Tabs};
use crate::document::CT_SectPr;
use crate::error::Result;
use crate::namespace::{W_NS, matches_local_name};
use crate::numbering::{
    local_namespace_overrides, merged_owner_bindings, namespace_binding, namespace_bindings,
    split_namespace_binding, typed_leaf_value,
};
use crate::properties::{
    CT_Shd, get_word_val_attr, is_word_attribute, is_word_element,
    modeled_attribute_carrier_occurrence, parse_integer_measurement, parse_word_toggle,
    raw_is_modeled_attribute_carrier, raw_occurrence, record_modeled_toggle_candidate,
    remove_redundant_modeled_toggle_candidate, replay_modeled_toggle_raw,
    toggle_element_is_explicitly_empty, toggle_has_unsupported_attributes, word_prefixes_at,
    write_cnf_style_source,
};
use crate::raw_xml::{capture_element, capture_empty_element};

use crate::revision::CT_Revision;
use crate::run_properties::CT_RPr;
use crate::shared::{ST_Jc, ST_OnOff};
use crate::units::Twips;

/// Scalar facts shared by ordinary empty-property parsing and source admission.
/// These retain the existing signed measurement and unsigned integer decoders.
#[derive(Clone, Copy)]
pub(crate) enum ParagraphMeasurement {
    Before(Option<i32>),
    After(Option<i32>),
    BeforeLines(Option<i32>),
    AfterLines(Option<i32>),
    Line(Option<i32>),
    Left(Option<i32>),
    Right(Option<i32>),
    Start(Option<i32>),
    End(Option<i32>),
    FirstLine(Option<i32>),
    Hanging(Option<i32>),
    LeftChars(Option<i32>),
    RightChars(Option<i32>),
    StartChars(Option<i32>),
    EndChars(Option<i32>),
    FirstLineChars(Option<i32>),
    HangingChars(Option<i32>),
    Division(Option<u32>),
    Outline(Option<u32>),
    FrameLines(Option<u32>),
    FrameWidth(Option<i32>),
    FrameHeight(Option<i32>),
    FrameVerticalSpace(Option<i32>),
    FrameHorizontalSpace(Option<i32>),
    FrameX(Option<i32>),
    FrameY(Option<i32>),
}

impl ParagraphMeasurement {
    pub(crate) fn for_names(element: &[u8], attribute: &[u8]) -> Option<Self> {
        Some(match (element, attribute) {
            (b"spacing", b"before") => Self::Before(None),
            (b"spacing", b"after") => Self::After(None),
            (b"spacing", b"beforeLines") => Self::BeforeLines(None),
            (b"spacing", b"afterLines") => Self::AfterLines(None),
            (b"spacing", b"line") => Self::Line(None),
            (b"ind", b"left") => Self::Left(None),
            (b"ind", b"right") => Self::Right(None),
            (b"ind", b"start") => Self::Start(None),
            (b"ind", b"end") => Self::End(None),
            (b"ind", b"firstLine") => Self::FirstLine(None),
            (b"ind", b"hanging") => Self::Hanging(None),
            (b"ind", b"leftChars") => Self::LeftChars(None),
            (b"ind", b"rightChars") => Self::RightChars(None),
            (b"ind", b"startChars") => Self::StartChars(None),
            (b"ind", b"endChars") => Self::EndChars(None),
            (b"ind", b"firstLineChars") => Self::FirstLineChars(None),
            (b"ind", b"hangingChars") => Self::HangingChars(None),
            (b"divId", b"val") => Self::Division(None),
            (b"outlineLvl", b"val") => Self::Outline(None),
            (b"framePr", b"lines") => Self::FrameLines(None),
            (b"framePr", b"w") => Self::FrameWidth(None),
            (b"framePr", b"h") => Self::FrameHeight(None),
            (b"framePr", b"vSpace") => Self::FrameVerticalSpace(None),
            (b"framePr", b"hSpace") => Self::FrameHorizontalSpace(None),
            (b"framePr", b"x") => Self::FrameX(None),
            (b"framePr", b"y") => Self::FrameY(None),
            _ => return None,
        })
    }

    pub(crate) fn decode(
        self,
        element: &[u8],
        attribute: &[u8],
        value: Option<&str>,
    ) -> Result<Self> {
        let measurement = || {
            value
                .map(|value| parse_integer_measurement(element, attribute, value))
                .transpose()
        };
        let integer = || value.map(str::parse).transpose();
        Ok(match self {
            Self::Before(_) => Self::Before(measurement()?),
            Self::After(_) => Self::After(measurement()?),
            Self::BeforeLines(_) => Self::BeforeLines(measurement()?),
            Self::AfterLines(_) => Self::AfterLines(measurement()?),
            Self::Line(_) => Self::Line(measurement()?),
            Self::Left(_) => Self::Left(measurement()?),
            Self::Right(_) => Self::Right(measurement()?),
            Self::Start(_) => Self::Start(measurement()?),
            Self::End(_) => Self::End(measurement()?),
            Self::FirstLine(_) => Self::FirstLine(measurement()?),
            Self::Hanging(_) => Self::Hanging(measurement()?),
            Self::LeftChars(_) => Self::LeftChars(measurement()?),
            Self::RightChars(_) => Self::RightChars(measurement()?),
            Self::StartChars(_) => Self::StartChars(measurement()?),
            Self::EndChars(_) => Self::EndChars(measurement()?),
            Self::FirstLineChars(_) => Self::FirstLineChars(measurement()?),
            Self::HangingChars(_) => Self::HangingChars(measurement()?),
            Self::Division(_) => Self::Division(integer()?),
            Self::Outline(_) => Self::Outline(integer()?),
            Self::FrameLines(_) => Self::FrameLines(integer()?),
            Self::FrameWidth(_) => Self::FrameWidth(measurement()?),
            Self::FrameHeight(_) => Self::FrameHeight(measurement()?),
            Self::FrameVerticalSpace(_) => Self::FrameVerticalSpace(measurement()?),
            Self::FrameHorizontalSpace(_) => Self::FrameHorizontalSpace(measurement()?),
            Self::FrameX(_) => Self::FrameX(measurement()?),
            Self::FrameY(_) => Self::FrameY(measurement()?),
        })
    }

    fn apply_frame(self, frame: &mut CT_FramePr) {
        match self {
            Self::FrameLines(Some(value)) => frame.lines = Some(value),
            Self::FrameWidth(Some(value)) => frame.w = Some(Twips(value)),
            Self::FrameHeight(Some(value)) => frame.h = Some(Twips(value)),
            Self::FrameVerticalSpace(Some(value)) => frame.v_space = Some(Twips(value)),
            Self::FrameHorizontalSpace(Some(value)) => frame.h_space = Some(Twips(value)),
            Self::FrameX(Some(value)) => frame.x = Some(Twips(value)),
            Self::FrameY(Some(value)) => frame.y = Some(Twips(value)),
            _ => {}
        }
    }

    fn apply(self, properties: &mut CT_PPr) {
        match self {
            Self::Before(Some(value)) => properties.space_before = Some(Twips(value)),
            Self::After(Some(value)) => properties.space_after = Some(Twips(value)),
            Self::BeforeLines(Some(value)) => {
                properties.grid_units_mut().before_lines = Some(value);
            }
            Self::AfterLines(Some(value)) => {
                properties.grid_units_mut().after_lines = Some(value);
            }
            Self::Line(Some(value)) => properties.line_spacing = Some(Twips(value)),
            Self::Left(Some(value)) => properties.ind_left = Some(Twips(value)),
            Self::Right(Some(value)) => properties.ind_right = Some(Twips(value)),
            Self::Start(Some(value)) => properties.ind_start = Some(Twips(value)),
            Self::End(Some(value)) => properties.ind_end = Some(Twips(value)),
            Self::FirstLine(Some(value)) => properties.ind_first_line = Some(Twips(value)),
            Self::Hanging(Some(value)) => properties.ind_hanging = Some(Twips(value)),
            Self::LeftChars(Some(value)) => {
                properties.grid_units_mut().left_chars = Some(value);
            }
            Self::RightChars(Some(value)) => {
                properties.grid_units_mut().right_chars = Some(value);
            }
            Self::StartChars(Some(value)) => {
                properties.grid_units_mut().start_chars = Some(value);
            }
            Self::EndChars(Some(value)) => {
                properties.grid_units_mut().end_chars = Some(value);
            }
            Self::FirstLineChars(Some(value)) => {
                properties.grid_units_mut().first_line_chars = Some(value);
            }
            Self::HangingChars(Some(value)) => {
                properties.grid_units_mut().hanging_chars = Some(value);
            }
            Self::Division(Some(value)) => properties.div_id = Some(value),
            Self::Outline(Some(value)) => properties.outline_lvl = Some(value),
            _ => {}
        }
    }
}

/// `CT_FramePr` — Text frame placement for a paragraph (`w:framePr`).
///
/// Every member is an attribute. A value outside its `ST_*` enumeration stays
/// a `String` so a producer token survives unchanged.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CT_FramePr {
    /// Drop cap placement (@w:dropCap): "none", "drop", "margin".
    pub drop_cap: Option<String>,
    /// Drop cap height in lines (@w:lines).
    pub lines: Option<u32>,
    /// Frame width in twips (@w:w).
    pub w: Option<Twips>,
    /// Frame height in twips (@w:h).
    pub h: Option<Twips>,
    /// Vertical distance from the surrounding text in twips (@w:vSpace).
    pub v_space: Option<Twips>,
    /// Horizontal distance from the surrounding text in twips (@w:hSpace).
    pub h_space: Option<Twips>,
    /// Text wrapping around the frame (@w:wrap).
    pub wrap: Option<String>,
    /// Horizontal anchor (@w:hAnchor): "margin", "page", "text".
    pub h_anchor: Option<String>,
    /// Vertical anchor (@w:vAnchor): "margin", "page", "text".
    pub v_anchor: Option<String>,
    /// Absolute horizontal position in twips (@w:x).
    pub x: Option<Twips>,
    /// Relative horizontal alignment (@w:xAlign).
    pub x_align: Option<String>,
    /// Absolute vertical position in twips (@w:y).
    pub y: Option<Twips>,
    /// Relative vertical alignment (@w:yAlign).
    pub y_align: Option<String>,
    /// Frame height rule (@w:hRule): "auto", "atLeast", "exact".
    pub h_rule: Option<String>,
    /// Whether the frame stays with the paragraph it anchors (@w:anchorLock).
    pub anchor_lock: Option<bool>,
    /// Attributes this type does not model, in source order.
    ///
    /// Names and values keep their stored spelling, and they are written back
    /// ahead of the modeled attributes so typing `w:framePr` drops nothing.
    /// The value is serialized verbatim, so a caller storing one itself is
    /// storing attribute-value syntax and owns the escaping.
    pub extra_attributes: Vec<(String, String)>,
}

impl CT_FramePr {
    /// Merge explicitly specified attributes from `other` onto `self`.
    ///
    /// `w:x`/`w:xAlign` and `w:y`/`w:yAlign` are mutually exclusive axis
    /// position pairs, so setting one clears an inherited sibling when the
    /// incoming layer omits the sibling.
    pub fn merge_from(&mut self, other: &CT_FramePr) {
        if other.drop_cap.is_some() {
            self.drop_cap.clone_from(&other.drop_cap);
        }
        if other.lines.is_some() {
            self.lines = other.lines;
        }
        if other.w.is_some() {
            self.w = other.w;
        }
        if other.h.is_some() {
            self.h = other.h;
        }
        if other.v_space.is_some() {
            self.v_space = other.v_space;
        }
        if other.h_space.is_some() {
            self.h_space = other.h_space;
        }
        if other.wrap.is_some() {
            self.wrap.clone_from(&other.wrap);
        }
        if other.h_anchor.is_some() {
            self.h_anchor.clone_from(&other.h_anchor);
        }
        if other.v_anchor.is_some() {
            self.v_anchor.clone_from(&other.v_anchor);
        }
        if other.x.is_some() || other.x_align.is_some() {
            self.x = other.x;
            self.x_align.clone_from(&other.x_align);
        }
        if other.y.is_some() || other.y_align.is_some() {
            self.y = other.y;
            self.y_align.clone_from(&other.y_align);
        }
        if other.h_rule.is_some() {
            self.h_rule.clone_from(&other.h_rule);
        }
        if other.anchor_lock.is_some() {
            self.anchor_lock = other.anchor_lock;
        }
        for (name, value) in &other.extra_attributes {
            if let Some((_, existing)) = self
                .extra_attributes
                .iter_mut()
                .find(|(existing_name, _)| existing_name == name)
            {
                existing.clone_from(value);
            } else {
                self.extra_attributes.push((name.clone(), value.clone()));
            }
        }
    }

    fn from_xml_attrs_with_prefixes(e: &BytesStart, word_prefixes: &[String]) -> Result<Self> {
        let mut frame = CT_FramePr::default();
        for attribute in e.attributes() {
            let attribute = attribute?;
            let key = attribute.key.as_ref();
            let value = std::str::from_utf8(&attribute.value)?;
            let local = attribute.key.local_name();
            if is_word_attribute(key, local.as_ref(), word_prefixes)
                && let Some(measurement) =
                    ParagraphMeasurement::for_names(b"framePr", local.as_ref())
            {
                measurement
                    .decode(e.name().as_ref(), key, Some(value))?
                    .apply_frame(&mut frame);
            } else if is_word_attribute(key, b"dropCap", word_prefixes) {
                frame.drop_cap = Some(value.to_owned());
            } else if is_word_attribute(key, b"wrap", word_prefixes) {
                frame.wrap = Some(value.to_owned());
            } else if is_word_attribute(key, b"hAnchor", word_prefixes) {
                frame.h_anchor = Some(value.to_owned());
            } else if is_word_attribute(key, b"vAnchor", word_prefixes) {
                frame.v_anchor = Some(value.to_owned());
            } else if is_word_attribute(key, b"xAlign", word_prefixes) {
                frame.x_align = Some(value.to_owned());
            } else if is_word_attribute(key, b"yAlign", word_prefixes) {
                frame.y_align = Some(value.to_owned());
            } else if is_word_attribute(key, b"hRule", word_prefixes) {
                frame.h_rule = Some(value.to_owned());
            } else if is_word_attribute(key, b"anchorLock", word_prefixes) {
                frame.anchor_lock = Some(ST_OnOff::from_str_or_default(Some(value)).is_on());
            } else {
                frame
                    .extra_attributes
                    .push((std::str::from_utf8(key)?.to_owned(), value.to_owned()));
            }
        }
        Ok(frame)
    }

    fn to_xml<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        let mut buf = itoa::Buffer::new();
        let mut e = crate::text::FieldXmlStart::new("w:framePr", emission)?;
        if role == crate::text::XmlWriteRole::Source || crate::text::scoped_property_names(role) {
            for (name, value) in &self.extra_attributes {
                e.push_raw(name, value)?;
            }
        }
        let word_prefix = if role == crate::text::XmlWriteRole::Source
            || crate::text::scoped_property_names(role)
        {
            e.qualify(&[], role, source_context)?
        } else {
            "w".to_owned()
        };
        if role != crate::text::XmlWriteRole::Source && !crate::text::scoped_property_names(role) {
            for (name, value) in &self.extra_attributes {
                e.push_raw(name, value)?;
            }
        }
        if let Some(ref drop_cap) = self.drop_cap {
            e.push_word(&word_prefix, "dropCap", drop_cap.as_str())?;
        }
        if let Some(lines) = self.lines {
            e.push_word(&word_prefix, "lines", buf.format(lines))?;
        }
        if let Some(w) = self.w {
            e.push_word(&word_prefix, "w", buf.format(w.0))?;
        }
        if let Some(h) = self.h {
            e.push_word(&word_prefix, "h", buf.format(h.0))?;
        }
        if let Some(v_space) = self.v_space {
            e.push_word(&word_prefix, "vSpace", buf.format(v_space.0))?;
        }
        if let Some(h_space) = self.h_space {
            e.push_word(&word_prefix, "hSpace", buf.format(h_space.0))?;
        }
        if let Some(ref wrap) = self.wrap {
            e.push_word(&word_prefix, "wrap", wrap.as_str())?;
        }
        if let Some(ref h_anchor) = self.h_anchor {
            e.push_word(&word_prefix, "hAnchor", h_anchor.as_str())?;
        }
        if let Some(ref v_anchor) = self.v_anchor {
            e.push_word(&word_prefix, "vAnchor", v_anchor.as_str())?;
        }
        if let Some(x) = self.x {
            e.push_word(&word_prefix, "x", buf.format(x.0))?;
        }
        if let Some(ref x_align) = self.x_align {
            e.push_word(&word_prefix, "xAlign", x_align.as_str())?;
        }
        if let Some(y) = self.y {
            e.push_word(&word_prefix, "y", buf.format(y.0))?;
        }
        if let Some(ref y_align) = self.y_align {
            e.push_word(&word_prefix, "yAlign", y_align.as_str())?;
        }
        if let Some(ref h_rule) = self.h_rule {
            e.push_word(&word_prefix, "hRule", h_rule.as_str())?;
        }
        if let Some(anchor_lock) = self.anchor_lock {
            e.push_word(
                &word_prefix,
                "anchorLock",
                if anchor_lock { "1" } else { "0" },
            )?;
        }
        if crate::text::scoped_property_names(role) {
            let destination = crate::text::emitted_bindings();
            crate::text::check_retained_property_attributes(
                e.element(),
                &self.extra_attributes,
                source_context.unwrap_or(&[]),
                &destination.genuine_bindings_for(&[]),
            )?;
        }
        e.write(writer, true)?;
        Ok(())
    }
}

/// Document-grid line and character units carried on `w:spacing` and `w:ind`.
///
/// Boxed on `CT_PPr` so paragraphs without East Asian grid units pay only one
/// pointer on the stack.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct CT_ParagraphGridUnits {
    /// Space before paragraph in hundredths of a line (`spacing/@w:beforeLines`).
    pub before_lines: Option<i32>,
    /// Space after paragraph in hundredths of a line (`spacing/@w:afterLines`).
    pub after_lines: Option<i32>,
    /// Left indent in hundredths of a character (`ind/@w:leftChars`).
    pub left_chars: Option<i32>,
    /// Right indent in hundredths of a character (`ind/@w:rightChars`).
    pub right_chars: Option<i32>,
    /// Logical leading indent in hundredths of a character (`ind/@w:startChars`).
    pub start_chars: Option<i32>,
    /// Logical trailing indent in hundredths of a character (`ind/@w:endChars`).
    pub end_chars: Option<i32>,
    /// First-line indent in hundredths of a character (`ind/@w:firstLineChars`).
    pub first_line_chars: Option<i32>,
    /// Hanging indent in hundredths of a character (`ind/@w:hangingChars`).
    pub hanging_chars: Option<i32>,
}

impl CT_ParagraphGridUnits {
    pub fn has_spacing(&self) -> bool {
        self.before_lines.is_some() || self.after_lines.is_some()
    }

    pub fn has_ind(&self) -> bool {
        self.left_chars.is_some()
            || self.right_chars.is_some()
            || self.start_chars.is_some()
            || self.end_chars.is_some()
            || self.first_line_chars.is_some()
            || self.hanging_chars.is_some()
    }

    pub fn is_empty(&self) -> bool {
        !self.has_spacing() && !self.has_ind()
    }
}

/// `CT_PPr` — Paragraph properties.
#[derive(Debug, Default, PartialEq)]
#[cfg_attr(not(debug_assertions), derive(Clone))]
pub struct CT_PPr {
    /// Paragraph style ID (pStyle)
    pub style_id: Option<String>,
    /// Justification (jc)
    pub jc: Option<ST_Jc>,
    /// Space before paragraph in twips (spacing/@w:before)
    pub space_before: Option<Twips>,
    /// Space after paragraph in twips (spacing/@w:after)
    pub space_after: Option<Twips>,
    /// Line spacing in twips (spacing/@w:line)
    pub line_spacing: Option<Twips>,
    /// Line spacing rule (spacing/@w:lineRule): "auto", "exact", "atLeast"
    pub line_rule: Option<String>,
    /// Space before auto-spacing (spacing/@w:beforeAutospacing)
    pub before_autospacing: Option<bool>,
    /// Space after auto-spacing (spacing/@w:afterAutospacing)
    pub after_autospacing: Option<bool>,
    /// Left indentation in twips (ind/@w:left)
    pub ind_left: Option<Twips>,
    /// Right indentation in twips (ind/@w:right)
    pub ind_right: Option<Twips>,
    /// Logical leading-edge indentation in twips (ind/@w:start).
    pub ind_start: Option<Twips>,
    /// Logical trailing-edge indentation in twips (ind/@w:end).
    pub ind_end: Option<Twips>,
    /// First line indent in twips (ind/@w:firstLine)
    pub ind_first_line: Option<Twips>,
    /// Hanging indent in twips (ind/@w:hanging)
    pub ind_hanging: Option<Twips>,
    /// East Asian grid-unit spacing (`beforeLines`/`afterLines`) and character indents (`*Chars`).
    pub grid_units: Option<Box<CT_ParagraphGridUnits>>,
    /// Keep with next paragraph (keepNext)
    pub keep_next: Option<bool>,
    /// Keep lines together (keepLines)
    pub keep_lines: Option<bool>,
    /// Page break before (pageBreakBefore)
    pub page_break_before: Option<bool>,
    /// Widow/orphan control (widowControl)
    pub widow_control: Option<bool>,
    /// Suppress auto-hyphens (suppressAutoHyphens)
    pub suppress_auto_hyphens: Option<bool>,
    /// East Asian line-breaking rules (kinsoku), schema slot 12.
    ///
    /// The six East Asian line-breaking policy toggles are modeled and
    /// authored here. Their effect on break opportunities and inter-script
    /// spacing is named as the remaining boundary on DOCX-033.
    pub kinsoku: Option<bool>,
    /// Break Latin words only at a break opportunity (wordWrap), slot 13.
    pub word_wrap: Option<bool>,
    /// Let trailing punctuation hang past the measure (overflowPunct), slot 14.
    pub overflow_punct: Option<bool>,
    /// Compress punctuation at the start of a line (topLinePunct), slot 15.
    pub top_line_punct: Option<bool>,
    /// Auto space between East Asian and Latin text (autoSpaceDE), slot 16.
    pub auto_space_de: Option<bool>,
    /// Auto space between East Asian text and digits (autoSpaceDN), slot 17.
    pub auto_space_dn: Option<bool>,
    /// Snap line advance to the section character grid (snapToGrid), slot 20.
    pub snap_to_grid: Option<bool>,
    /// Paragraph base direction (bidi).
    pub bidi: Option<bool>,
    /// Text frame placement (framePr).
    ///
    /// Boxed because a frame is rare and `CT_FramePr` is large next to the
    /// rest of this struct, which sits on the stack in recursive callers.
    pub frame: Option<Box<CT_FramePr>>,
    /// Suppress line numbering for this paragraph (suppressLineNumbers)
    pub suppress_line_numbers: Option<bool>,
    /// Adjust right indentation for a document grid (adjustRightInd)
    pub adjust_right_ind: Option<bool>,
    /// Drop the space between paragraphs of the same style (contextualSpacing)
    pub contextual_spacing: Option<bool>,
    /// Swap inside and outside indentation on facing pages (mirrorIndents)
    pub mirror_indents: Option<bool>,
    /// Suppress overlap with a neighbouring frame (suppressOverlap)
    pub suppress_overlap: Option<bool>,
    /// Paragraph text flow (textDirection/@w:val), e.g. "lrTb" or "tbRlV".
    pub text_direction: Option<String>,
    /// Vertical character alignment on a line (textAlignment/@w:val).
    pub text_alignment: Option<String>,
    /// Text box tight wrap mode (textboxTightWrap/@w:val).
    pub textbox_tight_wrap: Option<String>,
    /// Web settings division this paragraph belongs to (divId/@w:val).
    pub div_id: Option<u32>,
    /// `w:cnfStyle` — which conditional parts of a table style this paragraph
    /// selects, as the twelve-bit string the schema uses.
    ///
    /// The row and cell selectors on `CT_TrPr` and `CT_TcPr` carry the same
    /// shape. A paragraph inside a styled table adds its own selection to
    /// theirs.
    pub cnf_style: Option<String>,
    /// Outline level 0-8 (outlineLvl)
    pub outline_lvl: Option<u32>,
    /// Paragraph borders (pBdr).
    ///
    /// Boxed for the same reason as [`CT_PPr::frame`]. Six typed edges are
    /// large next to the rest of this struct.
    pub borders: Option<Box<CT_PBdr>>,
    /// Tab stops (tabs)
    pub tabs: Option<CT_Tabs>,
    /// Paragraph shading (shd)
    /// Paragraph shading (shd).
    ///
    /// Boxed because `CT_Shd` now models its six theme attributes, and the
    /// paragraph property struct has no stack budget to spare. Same reason as
    /// `CT_PPr::borders`.
    pub shading: Option<Box<CT_Shd>>,
    /// Run properties for the paragraph mark (rPr)
    pub rpr: Option<CT_RPr>,
    /// Numbering level (numPr/ilvl)
    pub num_ilvl: Option<u32>,
    /// Original value and XML carrier for `w:numPr/w:ilvl`.
    #[doc(hidden)]
    pub num_ilvl_raw: Option<(Option<u32>, Vec<u8>, Vec<String>)>,
    /// Numbering ID (numPr/numId)
    pub num_id: Option<u32>,
    /// Original value and XML carrier for `w:numPr/w:numId`.
    #[doc(hidden)]
    pub num_id_raw: Option<(Option<u32>, Vec<u8>, Vec<String>)>,
    /// Unmodelled attributes and namespace declarations from `w:numPr`.
    #[doc(hidden)]
    pub num_pr_extra_attributes: Vec<(String, String)>,
    /// Unmodelled children retained at their schema-child boundary in `w:numPr`.
    #[doc(hidden)]
    pub num_pr_extra_xml: Vec<(usize, usize, Vec<u8>)>,
    /// Section properties embedded in paragraph (section break)
    pub sect_pr: Option<CT_SectPr>,
    /// Tracked insertion of the numbering properties.
    pub numbering_revision: Option<CT_Revision>,
    /// Malformed or foreign numbering markers retained inside `w:numPr`.
    pub numbering_revision_xml: Vec<Vec<u8>>,
    /// Schema boundaries and source ordinals for retained numbering markers.
    #[doc(hidden)]
    pub numbering_revision_xml_positions: Vec<(usize, usize)>,
    /// Schema boundary and source ordinal for the typed numbering marker.
    #[doc(hidden)]
    pub numbering_revision_position: Option<(usize, usize)>,
    /// Prior paragraph properties from the schema-final `w:pPrChange`.
    pub change: Option<CT_Revision>,
    /// Malformed tracked-change elements retained without a typed projection.
    pub revision_xml: Vec<Vec<u8>>,
    /// Schema slots and occurrences for retained raw children.
    #[doc(hidden)]
    pub revision_xml_positions: Vec<(u8, usize)>,
}

#[cfg(debug_assertions)]
impl Clone for CT_PPr {
    fn clone(&self) -> Self {
        crate::document::note_model_clone(6, false, 0, 0);
        let cloned = Self {
            style_id: self.style_id.clone(),
            jc: self.jc,
            space_before: self.space_before,
            space_after: self.space_after,
            line_spacing: self.line_spacing,
            line_rule: self.line_rule.clone(),
            before_autospacing: self.before_autospacing,
            after_autospacing: self.after_autospacing,
            ind_left: self.ind_left,
            ind_right: self.ind_right,
            ind_start: self.ind_start,
            ind_end: self.ind_end,
            ind_first_line: self.ind_first_line,
            ind_hanging: self.ind_hanging,
            grid_units: self.grid_units.clone(),
            keep_next: self.keep_next,
            keep_lines: self.keep_lines,
            page_break_before: self.page_break_before,
            widow_control: self.widow_control,
            suppress_auto_hyphens: self.suppress_auto_hyphens,
            kinsoku: self.kinsoku,
            word_wrap: self.word_wrap,
            overflow_punct: self.overflow_punct,
            top_line_punct: self.top_line_punct,
            auto_space_de: self.auto_space_de,
            auto_space_dn: self.auto_space_dn,
            snap_to_grid: self.snap_to_grid,
            bidi: self.bidi,
            frame: self.frame.clone(),
            suppress_line_numbers: self.suppress_line_numbers,
            adjust_right_ind: self.adjust_right_ind,
            contextual_spacing: self.contextual_spacing,
            mirror_indents: self.mirror_indents,
            suppress_overlap: self.suppress_overlap,
            text_direction: self.text_direction.clone(),
            text_alignment: self.text_alignment.clone(),
            textbox_tight_wrap: self.textbox_tight_wrap.clone(),
            div_id: self.div_id,
            cnf_style: self.cnf_style.clone(),
            outline_lvl: self.outline_lvl,
            borders: self.borders.clone(),
            tabs: self.tabs.clone(),
            shading: self.shading.clone(),
            rpr: self.rpr.clone(),
            num_ilvl: self.num_ilvl,
            num_ilvl_raw: self.num_ilvl_raw.clone(),
            num_id: self.num_id,
            num_id_raw: self.num_id_raw.clone(),
            num_pr_extra_attributes: self.num_pr_extra_attributes.clone(),
            num_pr_extra_xml: self.num_pr_extra_xml.clone(),
            sect_pr: self.sect_pr.clone(),
            numbering_revision: self.numbering_revision.clone(),
            numbering_revision_xml: self.numbering_revision_xml.clone(),
            numbering_revision_xml_positions: self.numbering_revision_xml_positions.clone(),
            numbering_revision_position: self.numbering_revision_position,
            change: self.change.clone(),
            revision_xml: self.revision_xml.clone(),
            revision_xml_positions: self.revision_xml_positions.clone(),
        };
        crate::document::note_model_clone(6, true, 0, 0);
        cloned
    }
}

const PPR_STYLE_SLOT: u8 = 0;
const PPR_KEEP_NEXT_SLOT: u8 = 1;
const PPR_KEEP_LINES_SLOT: u8 = 2;
const PPR_PAGE_BREAK_SLOT: u8 = 3;
const PPR_FRAME_SLOT: u8 = 4;
const PPR_WIDOW_SLOT: u8 = 5;
const PPR_NUM_SLOT: u8 = 6;
const PPR_SUPPRESS_LINE_NUMBERS_SLOT: u8 = 7;
const PPR_BORDER_SLOT: u8 = 8;
const PPR_SHADING_SLOT: u8 = 9;
const PPR_TABS_SLOT: u8 = 10;
const PPR_SUPPRESS_HYPHENS_SLOT: u8 = 11;
const PPR_KINSOKU_SLOT: u8 = 12;
const PPR_WORD_WRAP_SLOT: u8 = 13;
const PPR_OVERFLOW_PUNCT_SLOT: u8 = 14;
const PPR_TOP_LINE_PUNCT_SLOT: u8 = 15;
const PPR_AUTO_SPACE_DE_SLOT: u8 = 16;
const PPR_AUTO_SPACE_DN_SLOT: u8 = 17;
const PPR_BIDI_SLOT: u8 = 18;
const PPR_ADJUST_RIGHT_IND_SLOT: u8 = 19;
const PPR_SNAP_TO_GRID_SLOT: u8 = 20;
const PPR_SPACING_SLOT: u8 = 21;
const PPR_INDENT_SLOT: u8 = 22;
const PPR_CONTEXTUAL_SPACING_SLOT: u8 = 23;
const PPR_MIRROR_INDENTS_SLOT: u8 = 24;
const PPR_SUPPRESS_OVERLAP_SLOT: u8 = 25;
const PPR_JUSTIFICATION_SLOT: u8 = 26;
const PPR_TEXT_DIRECTION_SLOT: u8 = 27;
const PPR_TEXT_ALIGNMENT_SLOT: u8 = 28;
const PPR_TEXTBOX_TIGHT_WRAP_SLOT: u8 = 29;
const PPR_OUTLINE_SLOT: u8 = 30;
const PPR_DIV_ID_SLOT: u8 = 31;
const PPR_CNF_STYLE_SLOT: u8 = 32;
const PPR_RUN_PROPERTIES_SLOT: u8 = 33;
const PPR_SECTION_SLOT: u8 = 34;
const PPR_CHANGE_SLOT: u8 = 35;
const PPR_END_SLOT: u8 = 36;

/// A single contiguous generated attribute interval carried by a real merge.
pub(crate) struct PropertyOpeningCopy {
    input: std::ops::Range<usize>,
    pub(crate) output: std::ops::Range<usize>,
}

impl PropertyOpeningCopy {
    fn new(input: std::ops::Range<usize>) -> Self {
        Self {
            input,
            output: 0..0,
        }
    }

    pub(crate) fn copied(&mut self, range: std::ops::Range<usize>, output_start: usize) {
        if !self.input.is_empty() && range.start <= self.input.start && self.input.end <= range.end
        {
            self.output = (output_start + self.input.start - range.start)
                ..(output_start + self.input.end - range.start);
        }
    }
}

/// Only the property parser and performing clone may bind these raw allocations.
#[derive(Clone)]
pub(crate) struct PropertyChildNamespace {
    address: usize,
    slot: usize,
    pub(crate) inserted: std::ops::Range<usize>,
}

type PropertyReadBindings<'a> = (&'a [(String, String)], Option<&'a [(String, String)]>);

impl PropertyChildNamespace {
    pub(crate) fn member<'p>(&self, paragraph: &'p crate::text::CT_P) -> Option<&'p Vec<u8>> {
        let raw = paragraph.properties.as_ref()?.revision_xml.get(self.slot)?;
        (raw.as_ptr().addr() == self.address).then_some(raw)
    }

    pub(crate) fn rebind_clone(
        &mut self,
        old: &crate::text::CT_P,
        new: &crate::text::CT_P,
    ) -> bool {
        if self.member(old).is_none() {
            return false;
        }
        self.bind_copied_member(new)
    }

    pub(crate) fn bind_copied_member(&mut self, new: &crate::text::CT_P) -> bool {
        let Some(raw) = new
            .properties
            .as_ref()
            .and_then(|ppr| ppr.revision_xml.get(self.slot))
        else {
            return false;
        };
        self.address = raw.as_ptr().addr();
        true
    }
}

#[derive(Default)]
pub(crate) struct PropertyChildSources {
    pub(crate) rows: Vec<PropertyChildNamespace>,
    pub(crate) pending: Option<std::io::ErrorKind>,
}

impl PropertyChildSources {
    fn close(
        opening: &BytesStart<'_>,
        raw: &[u8],
        bindings: &[(String, String)],
        observation: Option<&mut Self>,
    ) -> Result<Vec<u8>> {
        let Some(observation) = observation else {
            return crate::text::raw_with_external_bindings(raw, bindings);
        };
        let mut inserted = 0..0;
        let (closed, _, _) = crate::text::raw_with_external_bindings_observed(
            raw,
            bindings,
            None,
            None,
            None,
            Some(&mut inserted),
        )?;
        // The entered branches keep the produced Vec through pending/positioned
        // insertion. A modeled carrier can be removed only in final cleanup.
        let holds_declaration = !inserted.is_empty()
            || opening
                .attributes()
                .with_checks(false)
                .flatten()
                .any(|attribute| {
                    let key = attribute.key.as_ref();
                    key == b"xmlns" || key.starts_with(b"xmlns:")
                });
        if observation.pending.is_none() && holds_declaration {
            if observation.rows.try_reserve(1).is_err() {
                observation.pending = Some(std::io::ErrorKind::OutOfMemory);
            } else {
                observation.rows.push(PropertyChildNamespace {
                    address: closed.as_ptr().addr(),
                    slot: usize::MAX,
                    inserted,
                });
            }
        }
        Ok(closed)
    }

    fn finish(&mut self, properties: &CT_PPr) {
        self.rows.sort_unstable_by_key(|row| row.address);
        for (slot, raw) in properties.revision_xml.iter().enumerate() {
            if let Ok(index) = self
                .rows
                .binary_search_by_key(&raw.as_ptr().addr(), |row| row.address)
            {
                self.rows[index].slot = slot;
            }
        }
        self.rows.retain(|row| row.slot != usize::MAX);
        self.rows.sort_unstable_by_key(|row| row.slot);
    }
}

fn record_ppr_modeled(
    ppr: &mut CT_PPr,
    pending_raw: &mut Vec<Vec<u8>>,
    occurrences: &mut [usize],
    slot: u8,
) {
    let occurrence = occurrences[slot as usize];
    for raw in pending_raw.drain(..) {
        ppr.revision_xml.push(raw);
        ppr.revision_xml_positions.push((slot, occurrence));
    }
    occurrences[slot as usize] += 1;
}

fn record_ppr_raw_at(ppr: &mut CT_PPr, raw: Vec<u8>, slot: u8, occurrence: usize) {
    ppr.revision_xml.push(raw);
    ppr.revision_xml_positions.push((slot, occurrence));
}

fn flush_ppr_raw(ppr: &mut CT_PPr, pending_raw: &mut Vec<Vec<u8>>, slot: u8) {
    for raw in pending_raw.drain(..) {
        ppr.revision_xml.push(raw);
        ppr.revision_xml_positions.push((slot, 0));
    }
}

fn typed_num_pr_scope(
    word_prefixes: &[String],
    owner_bindings: &[(String, String)],
) -> Vec<String> {
    let mut scope = word_prefixes.to_vec();
    for binding in word_prefixes
        .iter()
        .filter(|prefix| !prefix.starts_with('\0'))
        .map(|prefix| namespace_binding(prefix, W_NS))
        .chain(
            owner_bindings
                .iter()
                .map(|(prefix, namespace)| namespace_binding(prefix, namespace)),
        )
    {
        if !scope.contains(&binding) {
            scope.push(binding);
        }
    }
    scope
}

type PreservedNumPrRoot = (
    Vec<(String, String)>,
    Vec<(String, String)>,
    Vec<(String, String)>,
);

fn preserved_num_pr_root_attributes(
    root: &BytesStart<'_>,
    word_prefixes: &[String],
    owner_bindings: &[(String, String)],
) -> Result<PreservedNumPrRoot> {
    let mut attributes = root
        .attributes()
        .map(|attribute| {
            let attribute = attribute?;
            Ok((
                std::str::from_utf8(attribute.key.as_ref())?.to_owned(),
                std::str::from_utf8(attribute.value.as_ref())?.to_owned(),
                attribute
                    .decoded_and_normalized_value(XmlVersion::Implicit1_0, root.decoder())?
                    .into_owned(),
            ))
        })
        .collect::<Result<Vec<_>>>()?;
    let local_bindings = attributes
        .iter()
        .filter_map(|(name, _, namespace)| {
            if name == "xmlns" {
                Some((String::new(), namespace.clone()))
            } else {
                name.strip_prefix("xmlns:")
                    .map(|prefix| (prefix.to_owned(), namespace.clone()))
            }
        })
        .collect::<Vec<_>>();
    attributes.retain(|(name, _, value)| name != "xmlns:w" || value != W_NS);
    let typed_root_scope = typed_num_pr_scope(word_prefixes, owner_bindings);
    let all_bindings = namespace_bindings(&typed_root_scope);
    let root_attribute_prefixes = attributes
        .iter()
        .filter_map(|(name, _, _)| {
            let (prefix, _) = name.split_once(':')?;
            (prefix != "xmlns").then_some(prefix.to_owned())
        })
        .collect::<Vec<_>>();
    for prefix in root_attribute_prefixes {
        let declaration = format!("xmlns:{prefix}");
        if attributes.iter().any(|(name, _, _)| name == &declaration) {
            continue;
        }
        if let Some((_, namespace)) = all_bindings
            .iter()
            .find(|(candidate, _)| candidate == &prefix)
        {
            attributes.push((
                declaration,
                escape(namespace).into_owned(),
                namespace.clone(),
            ));
        }
    }
    Ok((
        attributes
            .into_iter()
            .map(|(name, raw_value, _)| (name, raw_value))
            .collect(),
        local_bindings,
        all_bindings,
    ))
}

fn num_pr_leaf_is_plain(raw: &[u8], word_prefixes: &[String]) -> Result<bool> {
    num_pr_leaf_is_plain_observed(raw, word_prefixes, None)
}

fn num_pr_leaf_is_plain_observed(
    raw: &[u8],
    word_prefixes: &[String],
    mut styles: Option<&mut crate::styles::StylesNumberingLeafObservation<'_>>,
) -> Result<bool> {
    if let Some(observer) = styles.as_deref_mut() {
        observer.completed = None;
    }
    styles = styles.filter(|observer| observer.active());
    let mut reader = Reader::from_reader(raw);
    let mut buffer = Vec::new();
    let mut original = None;
    let mut root_start = None;
    let mut depth = 0usize;
    let mut closed = false;
    let mut qualified = true;
    loop {
        let event_start = usize::try_from(reader.buffer_position()).ok();
        let event = match reader.read_event_into(&mut buffer) {
            Ok(event) => event,
            Err(error) if original.is_none() => return Err(error.into()),
            Err(_) => {
                qualified = false;
                break;
            }
        };
        match event {
            Event::Empty(element) if original.is_none() => {
                let (requires_raw, actual) = crate::numbering::typed_leaf_requires_raw_observed(
                    &element,
                    word_prefixes,
                    false,
                    styles.as_deref_mut(),
                )?;
                original = Some(!requires_raw);
                if styles.as_ref().is_none_or(|observer| !observer.active()) {
                    return Ok(!requires_raw);
                }
                qualified &= actual;
                root_start = event_start;
                closed = true;
                if let Some(observer) = styles.as_deref_mut() {
                    observer.completed = event_start
                        .zip(usize::try_from(reader.buffer_position()).ok())
                        .map(|(start, end)| start..end);
                }
            }
            Event::Start(element) if original.is_none() => {
                let (requires_raw, actual) = crate::numbering::typed_leaf_requires_raw_observed(
                    &element,
                    word_prefixes,
                    true,
                    styles.as_deref_mut(),
                )?;
                original = Some(!requires_raw);
                if styles.as_ref().is_none_or(|observer| !observer.active()) {
                    return Ok(!requires_raw);
                }
                qualified &= actual;
                root_start = event_start;
                depth = 1;
            }
            Event::Eof => {
                if !closed {
                    qualified = false;
                }
                break;
            }
            event if original.is_some() && !closed => match event {
                Event::Start(_) => {
                    if let Some(next) = depth.checked_add(1) {
                        depth = next;
                    } else {
                        qualified = false;
                        if let Some(observer) = styles.as_deref_mut() {
                            observer.writer.layer.invalid_coordinates();
                        }
                    }
                }
                Event::End(_) => {
                    if let Some(next) = depth.checked_sub(1) {
                        depth = next;
                    } else {
                        qualified = false;
                        if let Some(observer) = styles.as_deref_mut() {
                            observer.writer.layer.invalid_coordinates();
                        }
                    }
                    if depth == 0 {
                        closed = true;
                        if let Some(observer) = styles.as_deref_mut() {
                            observer.completed = root_start
                                .zip(usize::try_from(reader.buffer_position()).ok())
                                .map(|(start, end)| start..end);
                        }
                    }
                }
                _ => {}
            },
            Event::Comment(_) | Event::PI(_) => {}
            Event::Text(text) if text.as_ref().iter().all(u8::is_ascii_whitespace) => {}
            _ => qualified = false,
        }
        buffer.clear();
    }
    if let Some(observer) = styles {
        if !qualified || !closed {
            observer.completed = None;
        } else if observer.completed.is_none() {
            observer.writer.layer.invalid_coordinates();
        }
    }
    Ok(original.unwrap_or(false))
}

// Only the complete-frame Publication path needs a final prepared image.
// Source and ordinary legacy calls retain their existing direct writer path.
fn write_num_pr_transformed_leaf<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    word_prefixes: &[String],
    value: Option<&str>,
    context: &crate::text::PropertyReplayContext<'_>,
    mut styles: Option<&mut crate::styles::StylesNumberingLeafObservation<'_>>,
) -> Result<()> {
    if let Some(observer) = styles.as_deref_mut() {
        observer.completed = None;
    }
    if !context.scoped_publication() {
        return crate::numbering::write_typed_leaf_raw_observed_in(
            writer,
            raw,
            word_prefixes,
            value,
            "w",
            context.emission,
            styles,
        );
    }
    let mut pending_range = None;
    let produced = if let Some(emission) = context.emission {
        let (record, _outer) = emission.new_source_record_output();
        let mut prepared = Writer::new(record);
        crate::numbering::write_typed_leaf_raw_in(
            &mut prepared,
            raw,
            word_prefixes,
            value,
            "w",
            Some(emission),
        )?;
        prepared.into_inner().into_mapped_parts().0
    } else if let Some(observer) = styles.as_deref_mut() {
        let position = std::cell::Cell::new(0);
        let mut prepared = Writer::new(crate::styles::StylesWriteOutput {
            bytes: Vec::new(),
            position: &position,
        });
        let mut local = crate::styles::StylesNumberingLeafObservation {
            writer: crate::styles::StylesWriterObservation {
                position: &position,
                layer: &mut *observer.writer.layer,
            },
            slot: observer.slot,
            current: observer.current,
            parent_frame: observer.parent_frame,
            completed: None,
        };
        crate::numbering::write_typed_leaf_raw_observed_in(
            &mut prepared,
            raw,
            word_prefixes,
            value,
            "w",
            None,
            Some(&mut local),
        )?;
        pending_range = local.completed.take();
        prepared.into_inner().bytes
    } else {
        let mut prepared = Writer::new(Vec::new());
        crate::numbering::write_typed_leaf_raw_in(
            &mut prepared,
            raw,
            word_prefixes,
            value,
            "w",
            None,
        )?;
        prepared.into_inner()
    };
    let mut reader = Reader::from_reader(produced.as_slice());
    let _produced_root_scope = loop {
        match reader.read_event()? {
            Event::Start(root) | Event::Empty(root) => {
                break Some(crate::text::emitted_binding_scope(&root, false, false)?);
            }
            Event::Eof => break None,
            _ => {}
        }
    };
    // A newly generated declaration must not retarget a retained MC/XSI value
    // that was genuinely unbound in the original leaf.
    context.check_raw(raw)?;
    context.check_raw(&produced)?;
    let _transport = context
        .emission
        .map(|emission| emission.prepaid_xml_transport(&produced))
        .transpose()?;
    let output_start = styles
        .as_ref()
        .map(|observer| observer.writer.position.get());
    writer.get_mut().write_all(&produced)?;
    if let (Some(observer), Some(start)) = (styles, output_start) {
        let had_range = pending_range.is_some();
        observer.completed = pending_range
            .and_then(|range| Some(range.start.checked_add(start)?..range.end.checked_add(start)?));
        if had_range && observer.completed.is_none() {
            observer.writer.layer.invalid_coordinates();
        }
    }
    Ok(())
}

fn write_num_pr_leaf<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    word_prefixes: &[String],
    original: Option<u32>,
    current: Option<u32>,
    context: &crate::text::PropertyReplayContext<'_>,
    mut styles: Option<&mut crate::styles::StylesNumberingLeafObservation<'_>>,
) -> Result<()> {
    let mut decimal = itoa::Buffer::new();
    if current == original {
        if let Some(current) = current
            && num_pr_leaf_is_plain_observed(raw, word_prefixes, styles.as_deref_mut())?
        {
            write_num_pr_transformed_leaf(
                writer,
                raw,
                word_prefixes,
                Some(decimal.format(current)),
                context,
                styles.as_deref_mut(),
            )?;
        } else {
            let start = styles
                .as_ref()
                .map(|observer| observer.writer.position.get());
            context.write_raw(writer, raw, None)?;
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), start) {
                let end = observer.writer.position.get();
                let input = observer.completed.take();
                if context.foreign_word_namespace.is_none() {
                    let written_len = end.checked_sub(start);
                    let delta = if written_len == Some(raw.len()) {
                        Some(0)
                    } else if let Some(actual_len) = written_len
                        && actual_len < raw.len()
                        && crate::text::without_publication_redundant_declarations(
                            raw,
                            context.role,
                        )
                        .ok()
                        .is_some_and(|stripped| stripped.len() == actual_len)
                    {
                        raw.len().checked_sub(actual_len)
                    } else {
                        None
                    };
                    if let Some(delta) = delta {
                        let had_range = input.is_some();
                        observer.completed = input.and_then(|range| {
                            let adjusted_end = range.end.checked_sub(delta)?;
                            if range.start >= adjusted_end {
                                return None;
                            }
                            Some(range.start.checked_add(start)?..adjusted_end.checked_add(start)?)
                        });
                        if had_range && observer.completed.is_none() {
                            observer.writer.layer.invalid_coordinates();
                        }
                    } else {
                        observer.writer.layer.invalid_coordinates();
                    }
                }
            }
        }
    } else if current.is_none() && num_pr_leaf_is_plain(raw, word_prefixes)? {
        return Ok(());
    } else {
        let value = current.map(|value| decimal.format(value) as &str);
        write_num_pr_transformed_leaf(
            writer,
            raw,
            word_prefixes,
            value,
            context,
            styles.as_deref_mut(),
        )?;
    }
    if let Some(observer) = styles {
        observer.commit(0, observer.writer.position.get());
    }
    Ok(())
}

fn raw_is_num_pr_leaf(raw: &[u8], word_prefixes: &[String], local: &[u8]) -> Result<bool> {
    let mut reader = Reader::from_reader(raw);
    let mut buffer = Vec::new();
    loop {
        match reader.read_event_into(&mut buffer)? {
            Event::Empty(element) | Event::Start(element) => {
                return Ok(is_word_element(
                    element.name().as_ref(),
                    local,
                    word_prefixes,
                ));
            }
            Event::Eof => return Ok(false),
            _ => {}
        }
        buffer.clear();
    }
}

fn write_num_pr_extras<W: std::io::Write>(
    writer: &mut Writer<W>,
    extras: &[(usize, usize, Vec<u8>)],
    boundary: usize,
    scrub_local: Option<(&[u8], &[String])>,
    context: &crate::text::PropertyReplayContext<'_>,
) -> Result<()> {
    for (_, _, raw) in extras.iter().filter(|(at, _, _)| *at == boundary) {
        if let Some((local, word_prefixes)) = scrub_local
            && raw_is_num_pr_leaf(raw, word_prefixes, local)?
        {
            if !num_pr_leaf_is_plain(raw, word_prefixes)? {
                write_num_pr_transformed_leaf(writer, raw, word_prefixes, None, context, None)?;
            }
        } else {
            context.write_raw(writer, raw, None)?;
        }
    }
    Ok(())
}

#[allow(non_snake_case)]
impl CT_PPr {
    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        Self::from_xml_with_prefixes(reader, &["w".to_string()])
    }

    pub(crate) fn from_xml_with_prefixes(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
    ) -> Result<Self> {
        Self::from_xml_with_prefixes_and_owner_bindings(reader, word_prefixes, &[])
    }

    pub(crate) fn from_xml_with_prefixes_and_owner_bindings(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
    ) -> Result<Self> {
        Self::from_xml_with_property_observation(reader, word_prefixes, owner_bindings, None, None)
    }

    pub(crate) fn from_xml_with_property_observation(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        consumer_bindings: Option<&[(String, String)]>,
        ordinary: Option<&mut Option<std::ops::Range<usize>>>,
    ) -> Result<Self> {
        Self::from_xml_with_styles_observation(
            reader,
            word_prefixes,
            owner_bindings,
            consumer_bindings,
            ordinary,
            None,
        )
    }

    pub(crate) fn from_xml_with_styles_observation(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        consumer_bindings: Option<&[(String, String)]>,
        ordinary: Option<&mut Option<std::ops::Range<usize>>>,
        styles: Option<&mut crate::styles::StylesLayerObservation>,
    ) -> Result<Self> {
        Self::from_xml_with_reference_order(
            reader,
            word_prefixes,
            owner_bindings,
            consumer_bindings,
            ordinary,
            styles,
            None,
        )
    }

    pub(crate) fn from_xml_with_reference_order(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        consumer_bindings: Option<&[(String, String)]>,
        ordinary: Option<&mut Option<std::ops::Range<usize>>>,
        styles: Option<&mut crate::styles::StylesLayerObservation>,
        reference_order: Option<&mut Option<crate::document::SectionReferenceOrder>>,
    ) -> Result<Self> {
        Self::from_xml_with_property_sources(
            reader,
            word_prefixes,
            (owner_bindings, consumer_bindings),
            ordinary,
            styles,
            reference_order,
            None,
            None,
            None,
            None,
        )
    }

    #[expect(
        clippy::too_many_arguments,
        reason = "Scoped source, styles, section, lexical and numeric observations are independently optional"
    )]
    pub(crate) fn from_xml_with_property_sources(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        bindings: PropertyReadBindings<'_>,
        mut ordinary: Option<&mut Option<std::ops::Range<usize>>>,
        mut styles: Option<&mut crate::styles::StylesLayerObservation>,
        mut reference_order: Option<&mut Option<crate::document::SectionReferenceOrder>>,
        mut sources: Option<&mut PropertyChildSources>,
        lexical: Option<&crate::document::OrdinaryCapturedProperty<'_>>,
        tab_positions: Option<&crate::borders::TabPositionFacts>,
        mut tab_position_output: Option<&mut crate::borders::TabPositionFacts>,
    ) -> Result<Self> {
        #[cfg(debug_assertions)]
        let kernel_observation = crate::document::enter_body_kernel_work(9);
        let observed_result = (|| {
            let (owner_bindings, consumer_bindings) = bindings;
            if let Some(output) = &mut ordinary {
                **output = None;
            }
            let mut selected_style = None;
            let word_bindings = word_prefixes
                .iter()
                .filter(|prefix| !prefix.contains('\0'))
                .map(|prefix| (prefix.clone(), W_NS.to_owned()))
                .collect::<Vec<_>>();
            let tabs_bindings = merged_owner_bindings(&word_bindings, owner_bindings);
            let mut ppr = CT_PPr::default();
            let mut change_raw_index = 0usize;
            let mut numbering_change_raw_index = 0usize;
            let mut pending_raw = Vec::new();
            let mut occurrences = [0usize; PPR_END_SLOT as usize + 1];
            let mut toggle_carrier_required = [false; PPR_END_SLOT as usize + 1];
            let mut jc_carrier_required = false;
            let retained_owner = owner_bindings
                .iter()
                .map(|(p, u)| (p.as_str(), u.as_str()))
                .collect::<Vec<_>>();
            let mut buf = Vec::new();

            loop {
                let before = lexical.map(|_| *reader.get_ref());
                let event_start = (ordinary.is_some() || styles.is_some())
                    .then(|| usize::try_from(reader.buffer_position()).ok())
                    .flatten();
                let mut styles_slot = None;
                let mut styles_assigned = false;
                match reader.read_event_into(&mut buf) {
                    Ok(Event::Start(ref e)) => {
                        let name = e.name();
                        let prefixes = word_prefixes_at(e, word_prefixes)?;
                        if let Some(slot) = ppr_modeled_slot(name.as_ref(), &prefixes) {
                            record_ppr_modeled(&mut ppr, &mut pending_raw, &mut occurrences, slot);
                            styles_slot = Some(slot);
                        }
                        if is_word_element(name.as_ref(), b"rPr", &prefixes) {
                            let original_body = *reader.get_ref();
                            let raw = capture_element(reader, e)?;
                            let frame = styles.as_deref_mut().map(|observation| {
                                observation.begin_property(
                                    crate::styles::StylesLayerFamily::Paragraph,
                                    PPR_RUN_PROPERTIES_SLOT,
                                    occurrences[PPR_RUN_PROPERTIES_SLOT as usize] - 1,
                                    event_start.unwrap_or(usize::MAX)
                                        ..usize::try_from(reader.buffer_position())
                                            .unwrap_or(usize::MAX),
                                    true,
                                )
                            });
                            let observed_lexical =
                                lexical.zip(before).and_then(|(lexical, before)| {
                                    lexical.capture(
                                        crate::document::CursorReadPosition::from_slice(reader),
                                        before,
                                        &raw,
                                    )
                                });
                            let parsed = crate::numbering::parse_scoped_rpr_with_styles_observation(
                                &raw,
                                word_prefixes,
                                owner_bindings,
                                consumer_bindings,
                                None,
                                styles.as_deref_mut(),
                                observed_lexical.as_ref(),
                            );
                            if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame)
                            {
                                let copied = original_body
                                    .len()
                                    .checked_sub(reader.get_ref().len())
                                    .and_then(|length| original_body.get(..length));
                                if let Some(copied) = copied {
                                    observation.finish_captured_property(
                                        frame,
                                        &raw,
                                        copied,
                                        parsed.is_ok(),
                                    );
                                } else {
                                    observation.finish_captured_property(frame, &raw, &[], false);
                                }
                            }
                            ppr.rpr = Some(parsed?);
                            if let Some(lexical) = lexical {
                                lexical.accepted.set(
                                    observed_lexical
                                        .as_ref()
                                        .zip(before)
                                        .and_then(|(observed, before)| observed.finish(before)),
                                );
                            }
                        } else if is_word_element(name.as_ref(), b"numPr", &prefixes) {
                            let local_bindings = local_namespace_overrides(e, word_prefixes)?;
                            let num_pr_bindings =
                                merged_owner_bindings(owner_bindings, &local_bindings);
                            let frame = styles.as_deref_mut().map(|observation| {
                                let start = event_start.unwrap_or(usize::MAX);
                                observation.begin_property(
                                    crate::styles::StylesLayerFamily::Paragraph,
                                    PPR_NUM_SLOT,
                                    occurrences[PPR_NUM_SLOT as usize] - 1,
                                    start..start.saturating_add(1),
                                    false,
                                )
                            });
                            let parsed = Self::parse_num_pr(
                                reader,
                                e,
                                &mut ppr,
                                &prefixes,
                                &num_pr_bindings,
                                &mut numbering_change_raw_index,
                                styles.as_deref_mut(),
                            );
                            if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame)
                            {
                                observation.finish_property(
                                    frame,
                                    usize::try_from(reader.buffer_position()).ok(),
                                    parsed.is_ok(),
                                    false,
                                );
                            }
                            parsed?;
                            if let Some(consumer) = consumer_bindings {
                                crate::properties::close_property_attribute_scope(
                                    e,
                                    owner_bindings,
                                    consumer,
                                    &mut ppr.num_pr_extra_attributes,
                                )?;
                            }
                        } else if is_word_element(name.as_ref(), b"pBdr", &prefixes) {
                            let original_body = *reader.get_ref();
                            let trim_start = reader.config().trim_text_start;
                            let trim_end = reader.config().trim_text_end;
                            reader.config_mut().trim_text(false);
                            let captured = capture_element(reader, e);
                            reader.config_mut().trim_text_start = trim_start;
                            reader.config_mut().trim_text_end = trim_end;
                            let raw = PropertyChildSources::close(
                                e,
                                &captured?,
                                &tabs_bindings,
                                sources.as_deref_mut(),
                            )?;
                            let occurrence = occurrences[PPR_BORDER_SLOT as usize] - 1;
                            let frame = styles.as_deref_mut().map(|observation| {
                                observation.begin_property(
                                    crate::styles::StylesLayerFamily::Paragraph,
                                    PPR_BORDER_SLOT,
                                    occurrence,
                                    event_start.unwrap_or(usize::MAX)
                                        ..usize::try_from(reader.buffer_position())
                                            .unwrap_or(usize::MAX),
                                    true,
                                )
                            });
                            let parsed = CT_PBdr::from_source_xml_with_styles_observation(
                                &raw,
                                styles.as_deref_mut(),
                            );
                            if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame)
                            {
                                let copied = original_body
                                    .len()
                                    .checked_sub(reader.get_ref().len())
                                    .and_then(|length| original_body.get(..length));
                                if let Some(copied) = copied {
                                    observation.finish_captured_property(
                                        frame,
                                        &raw,
                                        copied,
                                        parsed.is_ok(),
                                    );
                                } else {
                                    observation.finish_captured_property(frame, &raw, &[], false);
                                }
                            }
                            ppr.borders = Some(Box::new(parsed?));
                            // The captured field frame already owns this successful
                            // assignment. Do not replace its epoch after its children.
                            let occurrence = occurrences[PPR_BORDER_SLOT as usize] - 1;
                            record_ppr_raw_at(
                                &mut ppr,
                                raw,
                                PPR_BORDER_SLOT,
                                modeled_attribute_carrier_occurrence(occurrence),
                            );
                        } else if is_word_element(name.as_ref(), b"tabs", &prefixes) {
                            let original_body = *reader.get_ref();
                            let raw = PropertyChildSources::close(
                                e,
                                &capture_element(reader, e)?,
                                &tabs_bindings,
                                sources.as_deref_mut(),
                            )?;
                            let occurrence = occurrences[PPR_TABS_SLOT as usize] - 1;
                            let frame = styles.as_deref_mut().map(|observation| {
                                observation.begin_property(
                                    crate::styles::StylesLayerFamily::Paragraph,
                                    PPR_TABS_SLOT,
                                    occurrence,
                                    event_start.unwrap_or(usize::MAX)
                                        ..usize::try_from(reader.buffer_position())
                                            .unwrap_or(usize::MAX),
                                    true,
                                )
                            });
                            let parsed = CT_Tabs::from_source_xml_with_styles_observation(
                                &raw,
                                styles.as_deref_mut(),
                                tab_positions,
                                tab_position_output.as_deref_mut(),
                            );
                            if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame)
                            {
                                let copied = original_body
                                    .len()
                                    .checked_sub(reader.get_ref().len())
                                    .and_then(|length| original_body.get(..length));
                                if let Some(copied) = copied {
                                    observation.finish_captured_property(
                                        frame,
                                        &raw,
                                        copied,
                                        parsed.is_ok(),
                                    );
                                } else {
                                    observation.finish_captured_property(frame, &raw, &[], false);
                                }
                            }
                            ppr.tabs = Some(parsed?);
                            // The captured field frame already owns this successful
                            // assignment. Do not replace its epoch after its children.
                            let occurrence = occurrences[PPR_TABS_SLOT as usize] - 1;
                            record_ppr_raw_at(
                                &mut ppr,
                                raw,
                                PPR_TABS_SLOT,
                                modeled_attribute_carrier_occurrence(occurrence),
                            );
                        } else if is_word_element(name.as_ref(), b"sectPr", &prefixes) {
                            let local_bindings = local_namespace_overrides(e, word_prefixes)?;
                            let sect_pr_bindings =
                                merged_owner_bindings(owner_bindings, &local_bindings);
                            let mut sect_pr_prefixes = prefixes.to_vec();
                            for (prefix, namespace) in &sect_pr_bindings {
                                sect_pr_prefixes.retain(|candidate| {
                                    candidate != prefix
                                        && split_namespace_binding(candidate)
                                            .is_none_or(|(candidate, _)| candidate != prefix)
                                });
                                sect_pr_prefixes.push(namespace_binding(prefix, namespace));
                                if crate::namespace::is_word_namespace_str(namespace) {
                                    sect_pr_prefixes.push(prefix.clone());
                                }
                            }
                            let frames = styles.as_deref_mut().map(|observation| {
                                let start = event_start.unwrap_or(usize::MAX);
                                let paragraph_frame = observation.begin_property(
                                    crate::styles::StylesLayerFamily::Paragraph,
                                    PPR_SECTION_SLOT,
                                    occurrences[PPR_SECTION_SLOT as usize] - 1,
                                    start..start.saturating_add(1),
                                    false,
                                );
                                let section_frame = observation.begin_property(
                                    crate::styles::StylesLayerFamily::Section,
                                    u8::MAX,
                                    0,
                                    start..start.saturating_add(1),
                                    false,
                                );
                                (paragraph_frame, section_frame)
                            });
                            let parsed = CT_SectPr::from_xml_with_reference_order(
                                reader,
                                &sect_pr_prefixes,
                                &sect_pr_bindings,
                                Some(e),
                                consumer_bindings,
                                styles.as_deref_mut(),
                                reference_order.as_deref_mut(),
                            );
                            if let (Some(observation), Some((paragraph_frame, section_frame))) =
                                (styles.as_deref_mut(), frames)
                            {
                                let end = usize::try_from(reader.buffer_position()).ok();
                                observation.finish_property(
                                    section_frame,
                                    end,
                                    parsed.is_ok(),
                                    false,
                                );
                                observation.finish_property(
                                    paragraph_frame,
                                    end,
                                    parsed.is_ok(),
                                    false,
                                );
                            }
                            ppr.sect_pr = Some(parsed?);
                        } else if is_word_element(name.as_ref(), b"pPrChange", &prefixes) {
                            let raw = crate::text::raw_with_external_bindings(
                                &capture_element(reader, e)?,
                                owner_bindings,
                            )?;
                            if let Some(revision) = CT_Revision::from_raw(raw.clone(), &prefixes) {
                                if let Some(previous) = ppr.change.replace(revision) {
                                    ppr.revision_xml
                                        .insert(change_raw_index, previous.into_raw_xml());
                                    ppr.revision_xml_positions
                                        .insert(change_raw_index, (PPR_CHANGE_SLOT, 0));
                                }
                                change_raw_index = ppr.revision_xml.len();
                            } else {
                                record_ppr_raw_at(&mut ppr, raw, PPR_CHANGE_SLOT, 0);
                            }
                        } else if matches_local_name(name.as_ref(), b"pPrChange") {
                            let raw = PropertyChildSources::close(
                                e,
                                &capture_element(reader, e)?,
                                owner_bindings,
                                sources.as_deref_mut(),
                            )?;
                            pending_raw.push(raw);
                        } else if let Some(slot) = ppr_toggle_slot(name.as_ref(), &prefixes) {
                            let captured = capture_element(reader, e)?;
                            let raw = PropertyChildSources::close(
                                e,
                                &captured,
                                owner_bindings,
                                sources.as_deref_mut(),
                            )?;
                            if toggle_element_is_explicitly_empty(&captured)? {
                                let value = parse_word_toggle(e, &prefixes)?;
                                if let Some(field) = ppr_toggle_field_mut(&mut ppr, slot) {
                                    *field = Some(value);
                                    styles_assigned = true;
                                }
                                toggle_carrier_required[slot as usize] =
                                    toggle_has_unsupported_attributes(e, &prefixes)?;
                                record_modeled_toggle_candidate(
                                    &mut ppr.revision_xml,
                                    &mut ppr.revision_xml_positions,
                                    raw,
                                    slot,
                                    occurrences[slot as usize] - 1,
                                );
                            } else {
                                let occurrence = occurrences[slot as usize] - 1;
                                record_ppr_raw_at(&mut ppr, raw, slot, occurrence);
                            }
                        } else {
                            let raw = PropertyChildSources::close(
                                e,
                                &capture_element(reader, e)?,
                                owner_bindings,
                                sources.as_deref_mut(),
                            )?;
                            if let Some(slot) = ppr_schema_slot(name.as_ref(), &prefixes) {
                                let occurrence = if slot == PPR_JUSTIFICATION_SLOT {
                                    crate::properties::ordinary_word_jc_occurrence(0)
                                } else {
                                    0
                                };
                                record_ppr_raw_at(&mut ppr, raw, slot, occurrence);
                            } else {
                                pending_raw.push(raw);
                            }
                        }
                    }
                    Ok(Event::Empty(ref e)) => {
                        let name = e.name();
                        let prefixes = word_prefixes_at(e, word_prefixes)?;
                        if let Some(slot) = ppr_modeled_slot(name.as_ref(), &prefixes) {
                            record_ppr_modeled(&mut ppr, &mut pending_raw, &mut occurrences, slot);
                            styles_slot = Some(slot);
                        }
                        if is_word_element(name.as_ref(), b"pBdr", &prefixes) {
                            let raw = PropertyChildSources::close(
                                e,
                                &capture_empty_element(e)?,
                                &tabs_bindings,
                                sources.as_deref_mut(),
                            )?;
                            let occurrence = occurrences[PPR_BORDER_SLOT as usize] - 1;
                            let frame = styles.as_deref_mut().map(|observation| {
                                observation.begin_property(
                                    crate::styles::StylesLayerFamily::Paragraph,
                                    PPR_BORDER_SLOT,
                                    occurrence,
                                    event_start.unwrap_or(usize::MAX)
                                        ..usize::try_from(reader.buffer_position())
                                            .unwrap_or(usize::MAX),
                                    true,
                                )
                            });
                            let parsed = CT_PBdr::from_source_xml_with_styles_observation(
                                &raw,
                                styles.as_deref_mut(),
                            );
                            if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame)
                            {
                                observation.finish_captured_property(
                                    frame,
                                    &raw,
                                    &[],
                                    parsed.is_ok(),
                                );
                            }
                            ppr.borders = Some(Box::new(parsed?));
                            let occurrence = occurrences[PPR_BORDER_SLOT as usize] - 1;
                            record_ppr_raw_at(
                                &mut ppr,
                                raw,
                                PPR_BORDER_SLOT,
                                modeled_attribute_carrier_occurrence(occurrence),
                            );
                        } else if is_word_element(name.as_ref(), b"tabs", &prefixes) {
                            let raw = PropertyChildSources::close(
                                e,
                                &capture_empty_element(e)?,
                                &tabs_bindings,
                                sources.as_deref_mut(),
                            )?;
                            let occurrence = occurrences[PPR_TABS_SLOT as usize] - 1;
                            let frame = styles.as_deref_mut().map(|observation| {
                                observation.begin_property(
                                    crate::styles::StylesLayerFamily::Paragraph,
                                    PPR_TABS_SLOT,
                                    occurrence,
                                    event_start.unwrap_or(usize::MAX)
                                        ..usize::try_from(reader.buffer_position())
                                            .unwrap_or(usize::MAX),
                                    true,
                                )
                            });
                            let parsed = CT_Tabs::from_source_xml_with_styles_observation(
                                &raw,
                                styles.as_deref_mut(),
                                tab_positions,
                                tab_position_output.as_deref_mut(),
                            );
                            if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame)
                            {
                                observation.finish_captured_property(
                                    frame,
                                    &raw,
                                    &[],
                                    parsed.is_ok(),
                                );
                            }
                            ppr.tabs = Some(parsed?);
                            let occurrence = occurrences[PPR_TABS_SLOT as usize] - 1;
                            record_ppr_raw_at(
                                &mut ppr,
                                raw,
                                PPR_TABS_SLOT,
                                modeled_attribute_carrier_occurrence(occurrence),
                            );
                        } else if is_word_element(name.as_ref(), b"pStyle", &prefixes) {
                            ppr.style_id = get_word_val_attr(e, &prefixes)?;
                            styles_assigned = true;
                            // Only the last selected style assignment survives.
                            // Decoder failure exits before any observation escapes.
                            selected_style =
                                event_start.map(|start| start..reader.buffer_position() as usize);
                        } else if is_word_element(name.as_ref(), b"jc", &prefixes) {
                            let retained = empty_justification_retention_preflight(
                                e,
                                &prefixes,
                                &retained_owner,
                            )?;
                            if let Some(value) = retained.assignment {
                                ppr.jc = value;
                                styles_assigned = true;
                            }
                            let raw = crate::text::materialize_empty_property_retention(
                                e,
                                &retained_owner,
                                &retained.closure,
                            );
                            if retained.assignment.flatten().is_some() {
                                jc_carrier_required = retained.carrier_required;
                                record_modeled_toggle_candidate(
                                    &mut ppr.revision_xml,
                                    &mut ppr.revision_xml_positions,
                                    raw,
                                    PPR_JUSTIFICATION_SLOT,
                                    occurrences[PPR_JUSTIFICATION_SLOT as usize] - 1,
                                );
                            } else {
                                if retained.assignment.is_some() {
                                    for position in &mut ppr.revision_xml_positions {
                                        if position.0 == PPR_JUSTIFICATION_SLOT
                                            && !replay_modeled_toggle_raw(*position, false)
                                        {
                                            position.1 =
                                                crate::properties::ordinary_word_jc_occurrence(
                                                    raw_occurrence(*position),
                                                );
                                        }
                                    }
                                    jc_carrier_required = false;
                                }
                                record_ppr_raw_at(
                                    &mut ppr,
                                    raw,
                                    PPR_JUSTIFICATION_SLOT,
                                    crate::properties::ordinary_word_jc_occurrence(
                                        occurrences[PPR_JUSTIFICATION_SLOT as usize] - 1,
                                    ),
                                );
                            }
                        } else if is_word_element(name.as_ref(), b"spacing", &prefixes)
                            || is_word_element(name.as_ref(), b"ind", &prefixes)
                        {
                            for attr in e.attributes() {
                                let attr = attr?;
                                let key = attr.key.as_ref();
                                let val_str = std::str::from_utf8(&attr.value)?;
                                let local = attr.key.local_name();
                                if is_word_attribute(key, local.as_ref(), &prefixes)
                                    && let Some(measurement) = ParagraphMeasurement::for_names(
                                        e.local_name().as_ref(),
                                        local.as_ref(),
                                    )
                                {
                                    measurement
                                        .decode(name.as_ref(), key, Some(val_str))?
                                        .apply(&mut ppr);
                                    styles_assigned = true;
                                } else if is_word_element(name.as_ref(), b"spacing", &prefixes) {
                                    if is_word_attribute(key, b"lineRule", &prefixes) {
                                        ppr.line_rule = Some(val_str.to_string());
                                        styles_assigned = true;
                                    } else if is_word_attribute(
                                        key,
                                        b"beforeAutospacing",
                                        &prefixes,
                                    ) {
                                        ppr.before_autospacing = Some(matches!(
                                            val_str.trim().to_ascii_lowercase().as_str(),
                                            "1" | "true" | "on"
                                        ));
                                        styles_assigned = true;
                                    } else if is_word_attribute(key, b"afterAutospacing", &prefixes)
                                    {
                                        ppr.after_autospacing = Some(matches!(
                                            val_str.trim().to_ascii_lowercase().as_str(),
                                            "1" | "true" | "on"
                                        ));
                                        styles_assigned = true;
                                    }
                                }
                            }
                        } else if is_word_element(name.as_ref(), b"keepNext", &prefixes) {
                            ppr.keep_next = Some(parse_word_toggle(e, &prefixes)?);
                            styles_assigned = true;
                        } else if is_word_element(name.as_ref(), b"keepLines", &prefixes) {
                            ppr.keep_lines = Some(parse_word_toggle(e, &prefixes)?);
                            styles_assigned = true;
                        } else if is_word_element(name.as_ref(), b"pageBreakBefore", &prefixes) {
                            ppr.page_break_before = Some(parse_word_toggle(e, &prefixes)?);
                            styles_assigned = true;
                        } else if is_word_element(name.as_ref(), b"widowControl", &prefixes) {
                            ppr.widow_control = Some(parse_word_toggle(e, &prefixes)?);
                            styles_assigned = true;
                        } else if is_word_element(name.as_ref(), b"suppressAutoHyphens", &prefixes)
                        {
                            ppr.suppress_auto_hyphens = Some(parse_word_toggle(e, &prefixes)?);
                            styles_assigned = true;
                        } else if let Some(slot) = ppr_toggle_slot(name.as_ref(), &prefixes) {
                            let value = parse_word_toggle(e, &prefixes)?;
                            if let Some(field) = ppr_toggle_field_mut(&mut ppr, slot) {
                                *field = Some(value);
                                styles_assigned = true;
                            }
                            toggle_carrier_required[slot as usize] =
                                toggle_has_unsupported_attributes(e, &prefixes)?;
                            let raw = PropertyChildSources::close(
                                e,
                                &capture_empty_element(e)?,
                                owner_bindings,
                                sources.as_deref_mut(),
                            )?;
                            record_modeled_toggle_candidate(
                                &mut ppr.revision_xml,
                                &mut ppr.revision_xml_positions,
                                raw,
                                slot,
                                occurrences[slot as usize] - 1,
                            );
                        } else if is_word_element(name.as_ref(), b"framePr", &prefixes) {
                            let mut frame = CT_FramePr::from_xml_attrs_with_prefixes(e, &prefixes)?;
                            if let Some(consumer) = consumer_bindings {
                                crate::properties::close_property_attribute_scope(
                                    e,
                                    owner_bindings,
                                    consumer,
                                    &mut frame.extra_attributes,
                                )?;
                            }
                            ppr.frame = Some(Box::new(frame));
                            styles_assigned = true;
                        } else if is_word_element(name.as_ref(), b"textDirection", &prefixes) {
                            ppr.text_direction = get_word_val_attr(e, &prefixes)?;
                            styles_assigned = true;
                        } else if is_word_element(name.as_ref(), b"textAlignment", &prefixes) {
                            ppr.text_alignment = get_word_val_attr(e, &prefixes)?;
                            styles_assigned = true;
                        } else if is_word_element(name.as_ref(), b"textboxTightWrap", &prefixes) {
                            ppr.textbox_tight_wrap = get_word_val_attr(e, &prefixes)?;
                            styles_assigned = true;
                        } else if is_word_element(name.as_ref(), b"divId", &prefixes) {
                            let value = get_word_val_attr(e, &prefixes)?;
                            ParagraphMeasurement::Division(None)
                                .decode(name.as_ref(), b"w:val", value.as_deref())?
                                .apply(&mut ppr);
                            styles_assigned = true;
                        } else if is_word_element(name.as_ref(), b"cnfStyle", &prefixes) {
                            // `CT_Cnf` carries a per-region attribute form beside
                            // `w:val`. The source element is retained as an
                            // attribute carrier when it holds anything but `w:val`,
                            // so that form survives being modeled, the same way the
                            // modeled toggles keep theirs.
                            let value = get_word_val_attr(e, &prefixes)?;
                            if value.is_none() || toggle_has_unsupported_attributes(e, &prefixes)? {
                                let raw = PropertyChildSources::close(
                                    e,
                                    &capture_empty_element(e)?,
                                    owner_bindings,
                                    sources.as_deref_mut(),
                                )?;
                                let occurrence = occurrences[PPR_CNF_STYLE_SLOT as usize] - 1;
                                if value.is_some() {
                                    record_modeled_toggle_candidate(
                                        &mut ppr.revision_xml,
                                        &mut ppr.revision_xml_positions,
                                        raw,
                                        PPR_CNF_STYLE_SLOT,
                                        occurrence,
                                    );
                                } else {
                                    // Without `w:val` there is nothing to model, so
                                    // the element stays raw at its own slot.
                                    record_ppr_raw_at(
                                        &mut ppr,
                                        raw,
                                        PPR_CNF_STYLE_SLOT,
                                        occurrence,
                                    );
                                }
                            }
                            if value.is_some() {
                                ppr.cnf_style = value;
                                styles_assigned = true;
                            }
                        } else if is_word_element(name.as_ref(), b"outlineLvl", &prefixes) {
                            let value = get_word_val_attr(e, &prefixes)?;
                            ParagraphMeasurement::Outline(None)
                                .decode(name.as_ref(), b"w:val", value.as_deref())?
                                .apply(&mut ppr);
                            styles_assigned = true;
                        } else if is_word_element(name.as_ref(), b"shd", &prefixes) {
                            ppr.shading = Some(Box::new(CT_Shd::from_xml_attrs(e)?));
                            styles_assigned = true;
                            if let Some(consumer) = consumer_bindings {
                                crate::properties::close_property_attribute_scope(
                                    e,
                                    owner_bindings,
                                    consumer,
                                    &mut ppr
                                        .shading
                                        .as_mut()
                                        .expect("selected shading")
                                        .extra_attributes,
                                )?;
                            }
                        } else if is_word_element(name.as_ref(), b"numPr", &prefixes) {
                            ppr.num_pr_extra_attributes =
                                preserved_num_pr_root_attributes(e, &prefixes, owner_bindings)?.0;
                            styles_assigned = true;
                            if let Some(consumer) = consumer_bindings {
                                crate::properties::close_property_attribute_scope(
                                    e,
                                    owner_bindings,
                                    consumer,
                                    &mut ppr.num_pr_extra_attributes,
                                )?;
                            }
                        } else if is_word_element(name.as_ref(), b"rPr", &prefixes)
                            && e.attributes().next().is_none()
                        {
                            let inserted = ppr.rpr.is_none();
                            ppr.rpr.get_or_insert_default();
                            styles_assigned |= inserted;
                        } else if is_word_element(name.as_ref(), b"pPrChange", &prefixes) {
                            let raw = crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                owner_bindings,
                            )?;
                            if let Some(revision) = CT_Revision::from_raw(raw.clone(), &prefixes) {
                                if let Some(previous) = ppr.change.replace(revision) {
                                    ppr.revision_xml
                                        .insert(change_raw_index, previous.into_raw_xml());
                                    ppr.revision_xml_positions
                                        .insert(change_raw_index, (PPR_CHANGE_SLOT, 0));
                                }
                                change_raw_index = ppr.revision_xml.len();
                            } else {
                                record_ppr_raw_at(&mut ppr, raw, PPR_CHANGE_SLOT, 0);
                            }
                        } else if matches_local_name(name.as_ref(), b"pPrChange") {
                            pending_raw.push(PropertyChildSources::close(
                                e,
                                &capture_empty_element(e)?,
                                owner_bindings,
                                sources.as_deref_mut(),
                            )?);
                        } else {
                            let raw = PropertyChildSources::close(
                                e,
                                &capture_empty_element(e)?,
                                owner_bindings,
                                sources.as_deref_mut(),
                            )?;
                            if let Some(slot) = ppr_schema_slot(name.as_ref(), &prefixes) {
                                record_ppr_raw_at(&mut ppr, raw, slot, 0);
                            } else {
                                pending_raw.push(raw);
                            }
                        }
                    }
                    Ok(Event::End(ref e))
                        if is_word_element(e.name().as_ref(), b"pPr", word_prefixes) =>
                    {
                        break;
                    }
                    Ok(Event::Eof) => break,
                    Err(e) => return Err(e.into()),
                    _ => {}
                }
                if styles_assigned && let Some(observation) = styles.as_deref_mut() {
                    if let (Some(slot), Some(start), Ok(end)) = (
                        styles_slot,
                        event_start,
                        usize::try_from(reader.buffer_position()),
                    ) {
                        if let Some(occurrence) = occurrences[slot as usize].checked_sub(1) {
                            observation.assigned(
                                crate::styles::StylesLayerFamily::Paragraph,
                                slot,
                                occurrence,
                                None,
                                start..end,
                                crate::styles::StylesSelection::Selected,
                            );
                        } else {
                            observation.invalid_coordinates();
                        }
                    } else {
                        observation.invalid_coordinates();
                    }
                }
                buf.clear();
            }

            flush_ppr_raw(&mut ppr, &mut pending_raw, PPR_END_SLOT);
            for (_, slot) in PPR_MODELED_TOGGLES {
                remove_redundant_modeled_toggle_candidate(
                    &mut ppr.revision_xml,
                    &mut ppr.revision_xml_positions,
                    slot,
                    toggle_carrier_required[slot as usize],
                );
            }

            remove_redundant_modeled_toggle_candidate(
                &mut ppr.revision_xml,
                &mut ppr.revision_xml_positions,
                PPR_JUSTIFICATION_SLOT,
                jc_carrier_required,
            );

            if let Some(output) = ordinary {
                *output = selected_style;
            }
            if let Some(sources) = sources {
                sources.finish(&ppr);
            }
            Ok(ppr)
        })();
        #[cfg(debug_assertions)]
        crate::document::leave_body_kernel_work(9, kernel_observation, observed_result.is_ok());
        observed_result
    }

    fn parse_num_pr(
        reader: &mut Reader<&[u8]>,
        root: &BytesStart<'_>,
        ppr: &mut CT_PPr,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        change_raw_index: &mut usize,
        mut styles: Option<&mut crate::styles::StylesLayerObservation>,
    ) -> Result<()> {
        let (attributes, local_bindings, all_bindings) =
            preserved_num_pr_root_attributes(root, word_prefixes, owner_bindings)?;
        ppr.num_pr_extra_attributes = attributes;
        let child_external_bindings = all_bindings
            .iter()
            .filter(|binding| {
                !local_bindings.contains(binding) && !(binding.0 == "w" && binding.1 == W_NS)
            })
            .cloned()
            .collect::<Vec<_>>();
        let mut buf = Vec::new();
        let mut boundary = 0usize;
        let mut source_ordinal = 0usize;
        loop {
            let styles_start = usize::try_from(reader.buffer_position()).ok();
            let mut styles_assignment = None;
            match reader.read_event_into(&mut buf) {
                Ok(Event::Empty(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes)?;
                    let typed_scope = typed_num_pr_scope(&prefixes, owner_bindings);
                    if is_word_element(name.as_ref(), b"ilvl", &prefixes) {
                        let parsed =
                            typed_leaf_value(e, &prefixes)?.and_then(|value| value.parse().ok());
                        let raw = crate::text::raw_with_external_bindings(
                            &capture_empty_element(e)?,
                            &child_external_bindings,
                        )?;
                        if let Some((_, previous, _)) =
                            ppr.num_ilvl_raw.replace((parsed, raw, typed_scope))
                        {
                            ppr.num_pr_extra_xml.push((0, source_ordinal, previous));
                        }
                        ppr.num_ilvl = parsed;
                        styles_assignment = Some((0, parsed.is_some()));
                        boundary = 1;
                    } else if is_word_element(name.as_ref(), b"numId", &prefixes) {
                        let parsed =
                            typed_leaf_value(e, &prefixes)?.and_then(|value| value.parse().ok());
                        let raw = crate::text::raw_with_external_bindings(
                            &capture_empty_element(e)?,
                            &child_external_bindings,
                        )?;
                        if let Some((_, previous, _)) =
                            ppr.num_id_raw.replace((parsed, raw, typed_scope))
                        {
                            ppr.num_pr_extra_xml.push((1, source_ordinal, previous));
                        }
                        ppr.num_id = parsed;
                        styles_assignment = Some((1, parsed.is_some()));
                        boundary = 2;
                    } else if is_word_element(name.as_ref(), b"numberingChange", &prefixes) {
                        ppr.num_pr_extra_xml.push((
                            3,
                            source_ordinal,
                            crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                &child_external_bindings,
                            )?,
                        ));
                        boundary = 3;
                    } else if is_word_element(name.as_ref(), b"ins", &prefixes) {
                        let raw = crate::text::raw_with_external_bindings(
                            &capture_empty_element(e)?,
                            &child_external_bindings,
                        )?;
                        if let Some(revision) = CT_Revision::from_raw(raw.clone(), &prefixes) {
                            if let Some(previous) = ppr.numbering_revision.replace(revision) {
                                ppr.numbering_revision_xml
                                    .insert(*change_raw_index, previous.into_raw_xml());
                                ppr.numbering_revision_xml_positions.insert(
                                    *change_raw_index,
                                    ppr.numbering_revision_position
                                        .unwrap_or((3, source_ordinal)),
                                );
                            }
                            *change_raw_index = ppr.numbering_revision_xml.len();
                            ppr.numbering_revision_position =
                                Some((if boundary < 4 { 3 } else { 4 }, source_ordinal));
                        } else {
                            ppr.numbering_revision_xml.push(raw);
                            ppr.numbering_revision_xml_positions
                                .push((if boundary < 4 { 3 } else { 4 }, source_ordinal));
                        }
                        boundary = 4;
                    } else if matches_local_name(name.as_ref(), b"ins") {
                        ppr.numbering_revision_xml
                            .push(crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                &child_external_bindings,
                            )?);
                        ppr.numbering_revision_xml_positions
                            .push((if boundary < 4 { 3 } else { 4 }, source_ordinal));
                        boundary = 4;
                    } else {
                        ppr.num_pr_extra_xml.push((
                            boundary,
                            source_ordinal,
                            crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                &child_external_bindings,
                            )?,
                        ));
                    }
                }
                Ok(Event::Start(ref e)) => {
                    let prefixes = word_prefixes_at(e, word_prefixes)?;
                    let typed_scope = typed_num_pr_scope(&prefixes, owner_bindings);
                    if is_word_element(e.name().as_ref(), b"ilvl", &prefixes) {
                        let parsed =
                            typed_leaf_value(e, &prefixes)?.and_then(|value| value.parse().ok());
                        let raw = crate::text::raw_with_external_bindings(
                            &capture_element(reader, e)?,
                            &child_external_bindings,
                        )?;
                        if let Some((_, previous, _)) =
                            ppr.num_ilvl_raw.replace((parsed, raw, typed_scope))
                        {
                            ppr.num_pr_extra_xml.push((0, source_ordinal, previous));
                        }
                        ppr.num_ilvl = parsed;
                        styles_assignment = Some((0, parsed.is_some()));
                        boundary = 1;
                    } else if is_word_element(e.name().as_ref(), b"numId", &prefixes) {
                        let parsed =
                            typed_leaf_value(e, &prefixes)?.and_then(|value| value.parse().ok());
                        let raw = crate::text::raw_with_external_bindings(
                            &capture_element(reader, e)?,
                            &child_external_bindings,
                        )?;
                        if let Some((_, previous, _)) =
                            ppr.num_id_raw.replace((parsed, raw, typed_scope))
                        {
                            ppr.num_pr_extra_xml.push((1, source_ordinal, previous));
                        }
                        ppr.num_id = parsed;
                        styles_assignment = Some((1, parsed.is_some()));
                        boundary = 2;
                    } else if is_word_element(e.name().as_ref(), b"numberingChange", &prefixes) {
                        ppr.num_pr_extra_xml.push((
                            3,
                            source_ordinal,
                            crate::text::raw_with_external_bindings(
                                &capture_element(reader, e)?,
                                &child_external_bindings,
                            )?,
                        ));
                        boundary = 3;
                    } else if is_word_element(e.name().as_ref(), b"ins", &prefixes) {
                        let raw = crate::text::raw_with_external_bindings(
                            &capture_element(reader, e)?,
                            &child_external_bindings,
                        )?;
                        if let Some(revision) = CT_Revision::from_raw(raw.clone(), &prefixes) {
                            if let Some(previous) = ppr.numbering_revision.replace(revision) {
                                ppr.numbering_revision_xml
                                    .insert(*change_raw_index, previous.into_raw_xml());
                                ppr.numbering_revision_xml_positions.insert(
                                    *change_raw_index,
                                    ppr.numbering_revision_position
                                        .unwrap_or((3, source_ordinal)),
                                );
                            }
                            *change_raw_index = ppr.numbering_revision_xml.len();
                            ppr.numbering_revision_position =
                                Some((if boundary < 4 { 3 } else { 4 }, source_ordinal));
                        } else {
                            ppr.numbering_revision_xml.push(raw);
                            ppr.numbering_revision_xml_positions
                                .push((if boundary < 4 { 3 } else { 4 }, source_ordinal));
                        }
                        boundary = 4;
                    } else if matches_local_name(e.name().as_ref(), b"ins") {
                        ppr.numbering_revision_xml
                            .push(crate::text::raw_with_external_bindings(
                                &capture_element(reader, e)?,
                                &child_external_bindings,
                            )?);
                        ppr.numbering_revision_xml_positions
                            .push((if boundary < 4 { 3 } else { 4 }, source_ordinal));
                        boundary = 4;
                    } else {
                        ppr.num_pr_extra_xml.push((
                            boundary,
                            source_ordinal,
                            crate::text::raw_with_external_bindings(
                                &capture_element(reader, e)?,
                                &child_external_bindings,
                            )?,
                        ));
                    }
                }
                Ok(Event::End(ref e))
                    if is_word_element(e.name().as_ref(), b"numPr", word_prefixes) =>
                {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            if let (Some(observation), Some((slot, selected))) =
                (styles.as_deref_mut(), styles_assignment)
            {
                if let (Some(start), Ok(end)) =
                    (styles_start, usize::try_from(reader.buffer_position()))
                {
                    observation.assigned(
                        crate::styles::StylesLayerFamily::Numbering,
                        slot,
                        source_ordinal,
                        None,
                        start..end,
                        if selected {
                            crate::styles::StylesSelection::Selected
                        } else {
                            crate::styles::StylesSelection::Cleared
                        },
                    );
                } else {
                    observation.invalid_coordinates();
                }
            }
            source_ordinal += 1;
            buf.clear();
        }
        Ok(())
    }

    fn modeled_source_index(&self, slot: u8) -> Option<usize> {
        self.revision_xml_positions
            .iter()
            .enumerate()
            .rev()
            .find_map(|(index, position)| {
                (position.0 == slot && raw_is_modeled_attribute_carrier(*position)).then_some(index)
            })
    }

    /// The selected tabs container, carrying its actual inherited namespaces.
    pub fn tab_source(&self) -> Option<&[u8]> {
        self.revision_xml
            .get(self.modeled_source_index(PPR_TABS_SLOT)?)
            .map(Vec::as_slice)
    }

    /// Whether retained property children only carry the modeled borders.
    #[doc(hidden)]
    pub fn has_only_modeled_border_sources(&self) -> bool {
        self.borders.is_some()
            && self.revision_xml.len() == self.revision_xml_positions.len()
            && self.revision_xml_positions.iter().all(|&position| {
                position.0 == PPR_BORDER_SLOT && raw_is_modeled_attribute_carrier(position)
            })
    }

    /// Stage an occurrence-aware tabs source merge before native publication.
    pub fn refresh_tabs_source(&mut self, forced_occurrence: Option<usize>) -> Result<()> {
        let Some(index) = self.modeled_source_index(PPR_TABS_SLOT) else {
            return Ok(());
        };
        let raw = crate::numbering::merge_tabs_source(
            &self.revision_xml[index],
            self.tabs.as_ref(),
            forced_occurrence,
        )?;
        let tabs = CT_Tabs::from_source_xml(&raw)?;
        self.revision_xml[index] = raw;
        self.tabs = (!tabs.tabs.is_empty()).then_some(tabs);
        Ok(())
    }

    pub(crate) fn replace_observed_tabs(
        &mut self,
        tabs: Option<CT_Tabs>,
        forced_occurrence: Option<usize>,
        rows: &mut [PropertyChildNamespace],
    ) -> Result<()> {
        let Some(slot) = self.modeled_source_index(PPR_TABS_SLOT) else {
            self.tabs = tabs;
            return Ok(());
        };
        let original = &self.revision_xml[slot];
        let origin = rows
            .iter_mut()
            .find(|row| row.slot == slot && row.address == original.as_ptr().addr());
        let mut copied = origin
            .as_ref()
            .map(|row| PropertyOpeningCopy::new(row.inserted.clone()));
        let merged = crate::numbering::merge_tabs_source_observed_with_copy(
            original,
            tabs.as_ref(),
            forced_occurrence,
            None,
            None,
            copied.as_mut(),
        )?;
        let parsed = CT_Tabs::from_source_xml(&merged)?;
        if let (Some(origin), Some(copied)) = (origin, copied) {
            origin.address = merged.as_ptr().addr();
            origin.inserted = copied.output;
        }
        self.revision_xml[slot] = merged;
        self.tabs = (!parsed.tabs.is_empty()).then_some(parsed);
        Ok(())
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_role(writer, crate::text::XmlWriteRole::Publication, None)
    }

    pub(crate) fn write_xml_role<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
    ) -> Result<()> {
        self.write_xml_role_in(writer, role, source_context, None)
    }

    pub(crate) fn write_xml_role_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        self.write_xml_role_core(writer, role, source_context, emission, true, None)
    }

    pub(crate) fn write_xml_role_core<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        positioned: bool,
        styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    ) -> Result<()> {
        self.write_xml_role_with_property_sources(
            writer,
            (role, source_context),
            emission,
            positioned,
            styles,
            None,
            None,
        )
    }

    #[expect(
        clippy::too_many_arguments,
        reason = "The ordinary property writer borrows different source and emitted property observers"
    )]
    pub(crate) fn write_xml_role_with_property_sources<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        binding_context: (crate::text::XmlWriteRole, Option<&[(&str, &str)]>),
        emission: Option<&crate::text::FieldXmlEmission>,
        positioned: bool,
        mut styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
        sources: Option<&[PropertyChildNamespace]>,
        lexical: Option<&crate::document::OrdinaryBodyWrite<'_>>,
    ) -> Result<()> {
        #[cfg(debug_assertions)]
        let kernel_observation = crate::document::enter_body_kernel_work(11);
        let observed_result = (|| {
            let (role, source_context) = binding_context;
            if self.is_empty_in(positioned) {
                return Ok(());
            }

            if positioned
                && !self.revision_xml.is_empty()
                && self.revision_xml_positions.len() == self.revision_xml.len()
            {
                let generated = if let Some(emission) = emission {
                    let (output, _outer) = emission.new_source_record_output();
                    let mut generated = Writer::new(output);
                    self.write_modeled_record(
                        &mut generated,
                        role,
                        source_context,
                        Some(emission),
                        None,
                    )?;
                    generated.into_inner().into_mapped_parts().0
                } else if let Some(observer) = styles.as_deref_mut() {
                    let position = std::cell::Cell::new(0);
                    let mut generated = Writer::new(crate::styles::StylesWriteOutput {
                        bytes: Vec::new(),
                        position: &position,
                    });
                    let mut local = crate::styles::StylesWriterObservation {
                        position: &position,
                        layer: &mut *observer.layer,
                    };
                    self.write_modeled_record(
                        &mut generated,
                        role,
                        source_context,
                        emission,
                        Some(&mut local),
                    )?;
                    generated.into_inner().bytes
                } else {
                    let mut generated = Writer::new(Vec::new());
                    self.write_modeled_record(&mut generated, role, source_context, None, None)?;
                    generated.into_inner()
                };
                return write_ppr_with_positioned_raw(
                    writer,
                    &generated,
                    self,
                    &crate::text::PropertyReplayContext {
                        role,
                        original: source_context,
                        foreign_word_namespace: None,
                        emission,
                        capture: None,
                    },
                    styles.as_deref_mut(),
                    sources,
                );
            }

            let styles_root = styles.as_deref_mut().map(|observer| {
                let start = observer.position.get();
                observer.layer.begin_property(
                    crate::styles::StylesLayerFamily::Paragraph,
                    u8::MAX,
                    0,
                    start..start.saturating_add(1),
                    false,
                )
            });
            let mut buf = itoa::Buffer::new();
            let mut start = crate::text::FieldXmlStart::new("w:pPr", emission)?;
            let scoped = crate::text::scoped_property_names(role);
            let shadowed_word = role == crate::text::XmlWriteRole::Publication
                && !scoped
                && crate::text::emitted_bindings().has_foreign_word_binding();
            if shadowed_word {
                start.restore_word_binding()?;
            }
            let word_prefix = if role == crate::text::XmlWriteRole::Source || scoped {
                start.qualify(&[], role, source_context)?
            } else {
                "w".to_owned()
            };
            let _property_scope = (shadowed_word || scoped)
                .then(|| crate::text::emitted_binding_scope(start.element(), false, false))
                .transpose()?;
            self.check_justification_replacement()?;
            start.write(writer, false)?;

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(ref style_id) = self.style_id {
                let mut e = crate::text::FieldXmlStart::word(&word_prefix, "pStyle", emission)?;
                e.push_word(&word_prefix, "val", style_id.as_str())?;
                e.write(writer, true)?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_STYLE_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(keep_next) = self.keep_next {
                crate::run_properties::write_word_toggle(
                    writer,
                    "keepNext",
                    keep_next,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_KEEP_NEXT_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }
            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(keep_lines) = self.keep_lines {
                crate::run_properties::write_word_toggle(
                    writer,
                    "keepLines",
                    keep_lines,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_KEEP_LINES_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }
            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(page_break) = self.page_break_before {
                crate::run_properties::write_word_toggle(
                    writer,
                    "pageBreakBefore",
                    page_break,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_PAGE_BREAK_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }
            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(ref frame) = self.frame {
                frame.to_xml(writer, role, source_context, emission)?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_FRAME_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }
            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(widow) = self.widow_control {
                crate::run_properties::write_word_toggle(
                    writer,
                    "widowControl",
                    widow,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_WIDOW_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            // numPr
            let ilvl_raw_retained = match &self.num_ilvl_raw {
                Some((original, raw, prefixes)) => {
                    self.num_ilvl == *original
                        || self.num_ilvl.is_some()
                        || !num_pr_leaf_is_plain(raw, prefixes)?
                }
                None => false,
            };
            let num_id_raw_retained = match &self.num_id_raw {
                Some((original, raw, prefixes)) => {
                    self.num_id == *original
                        || self.num_id.is_some()
                        || !num_pr_leaf_is_plain(raw, prefixes)?
                }
                None => false,
            };
            if self.num_id.is_some()
                || self.num_ilvl.is_some()
                || num_id_raw_retained
                || ilvl_raw_retained
                || !self.num_pr_extra_attributes.is_empty()
                || !self.num_pr_extra_xml.is_empty()
                || self.numbering_revision.is_some()
                || !self.numbering_revision_xml.is_empty()
            {
                let styles_frame = styles.as_deref_mut().map(|observer| {
                    let start = observer.position.get();
                    observer.layer.begin_property(
                        crate::styles::StylesLayerFamily::Paragraph,
                        PPR_NUM_SLOT,
                        0,
                        start..start.saturating_add(1),
                        false,
                    )
                });

                let mut num_pr = crate::text::FieldXmlStart::word(&word_prefix, "numPr", emission)?;
                for (name, value) in &self.num_pr_extra_attributes {
                    if role != crate::text::XmlWriteRole::Source
                        && !scoped
                        && name == "xmlns:w"
                        && value != W_NS
                    {
                        return Err(crate::error::OxmlError::InvalidValue(
                            "w:numPr shadows the Word namespace".to_owned(),
                        ));
                    }
                    num_pr.push_raw(name, value)?;
                }
                let retained_declarations = if scoped {
                    Some(crate::text::raw_namespace_declarations(
                        num_pr.element(),
                        None,
                    )?)
                } else {
                    None
                };
                let original = retained_declarations.as_ref().map(|declarations| {
                    let mut original = source_context.unwrap_or(&[]).to_vec();
                    for (prefix, uri) in declarations {
                        original.retain(|(known, _)| *known != prefix);
                        original.push((prefix, uri));
                    }
                    original
                });
                let context = crate::text::PropertyReplayContext {
                    role,
                    original: if scoped {
                        original.as_deref()
                    } else if role == crate::text::XmlWriteRole::Source {
                        source_context
                    } else {
                        None
                    },
                    foreign_word_namespace: None,
                    emission,
                    capture: None,
                };
                let word_prefix = if role == crate::text::XmlWriteRole::Source || scoped {
                    num_pr.qualify(&[], role, source_context)?
                } else {
                    word_prefix.clone()
                };
                // The numPr start can declare producer aliases that its retained
                // and typed revision children rely on. Register those facts for
                // the nested writers instead of redeclaring them per child.
                let _num_pr_scope = if role == crate::text::XmlWriteRole::Publication {
                    Some(crate::text::emitted_binding_scope(
                        num_pr.element(),
                        false,
                        false,
                    )?)
                } else {
                    None
                };
                let scoped_attributes = crate::text::scoped_property_names(role);
                let styles_parent = styles.is_some()
                    && role == crate::text::XmlWriteRole::Publication
                    && _num_pr_scope.is_some();
                let destination =
                    (scoped_attributes || styles_parent).then(crate::text::emitted_bindings);
                if scoped_attributes && let Some(destination) = destination.as_ref() {
                    crate::text::check_retained_property_attributes(
                        num_pr.element(),
                        &self.num_pr_extra_attributes,
                        source_context.unwrap_or(&[]),
                        &destination.genuine_bindings_for(&[]),
                    )?;
                }
                num_pr.write(writer, false)?;
                let ilvl_scrub = self
                    .num_ilvl_raw
                    .as_ref()
                    .and_then(|(original, _, prefixes)| {
                        (original.is_some() && self.num_ilvl.is_none())
                            .then_some((b"ilvl".as_slice(), prefixes.as_slice()))
                    });
                write_num_pr_extras(writer, &self.num_pr_extra_xml, 0, ilvl_scrub, &context)?;
                if let Some((original, raw, prefixes)) = &self.num_ilvl_raw {
                    let mut leaf =
                        styles
                            .as_deref_mut()
                            .zip(destination.as_ref())
                            .map(|(observer, frame)| {
                                crate::styles::StylesNumberingLeafObservation {
                                    writer: crate::styles::StylesWriterObservation {
                                        position: observer.position,
                                        layer: &mut *observer.layer,
                                    },
                                    slot: 0,
                                    current: self.num_ilvl,
                                    parent_frame: frame,
                                    completed: None,
                                }
                            });
                    write_num_pr_leaf(
                        writer,
                        raw,
                        prefixes,
                        *original,
                        self.num_ilvl,
                        &context,
                        leaf.as_mut(),
                    )?;
                } else if let Some(ilvl) = self.num_ilvl {
                    let styles_start = styles.as_ref().map(|observer| observer.position.get());
                    let mut e = crate::text::FieldXmlStart::word(&word_prefix, "ilvl", emission)?;
                    e.push_word(&word_prefix, "val", buf.format(ilvl))?;
                    e.write(writer, true)?;
                    if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                        observer.layer.emitted(
                            crate::styles::StylesLayerFamily::Numbering,
                            0,
                            None,
                            start,
                            observer.position.get(),
                        );
                    }
                }
                let num_id_scrub = self
                    .num_id_raw
                    .as_ref()
                    .and_then(|(original, _, prefixes)| {
                        (original.is_some() && self.num_id.is_none())
                            .then_some((b"numId".as_slice(), prefixes.as_slice()))
                    });
                write_num_pr_extras(writer, &self.num_pr_extra_xml, 1, num_id_scrub, &context)?;
                if let Some((original, raw, prefixes)) = &self.num_id_raw {
                    let mut leaf =
                        styles
                            .as_deref_mut()
                            .zip(destination.as_ref())
                            .map(|(observer, frame)| {
                                crate::styles::StylesNumberingLeafObservation {
                                    writer: crate::styles::StylesWriterObservation {
                                        position: observer.position,
                                        layer: &mut *observer.layer,
                                    },
                                    slot: 1,
                                    current: self.num_id,
                                    parent_frame: frame,
                                    completed: None,
                                }
                            });
                    write_num_pr_leaf(
                        writer,
                        raw,
                        prefixes,
                        *original,
                        self.num_id,
                        &context,
                        leaf.as_mut(),
                    )?;
                } else if let Some(num_id) = self.num_id {
                    let styles_start = styles.as_ref().map(|observer| observer.position.get());
                    let mut e = crate::text::FieldXmlStart::word(&word_prefix, "numId", emission)?;
                    e.push_word(&word_prefix, "val", buf.format(num_id))?;
                    e.write(writer, true)?;
                    if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                        observer.layer.emitted(
                            crate::styles::StylesLayerFamily::Numbering,
                            1,
                            None,
                            start,
                            observer.position.get(),
                        );
                    }
                }
                write_num_pr_extras(writer, &self.num_pr_extra_xml, 2, None, &context)?;
                enum Tail<'a> {
                    Raw(&'a [u8]),
                    Extra(&'a [u8]),
                    Revision(&'a CT_Revision),
                }
                let mut tail = Vec::<((usize, usize, usize), Tail<'_>)>::new();
                for (index, raw) in self.numbering_revision_xml.iter().enumerate() {
                    let position = self
                        .numbering_revision_xml_positions
                        .get(index)
                        .copied()
                        .unwrap_or((3, index));
                    tail.push(((position.0, position.1, index), Tail::Raw(raw)));
                }
                for (index, (boundary, ordinal, raw)) in self
                    .num_pr_extra_xml
                    .iter()
                    .enumerate()
                    .filter(|(_, (boundary, _, _))| *boundary >= 3)
                {
                    tail.push(((*boundary, *ordinal, index), Tail::Extra(raw)));
                }
                if let Some(revision) = &self.numbering_revision {
                    let position = self.numbering_revision_position.unwrap_or((3, usize::MAX));
                    tail.push((
                        (position.0, position.1, usize::MAX),
                        Tail::Revision(revision),
                    ));
                }
                tail.sort_by_key(|(position, _)| *position);
                for (_, child) in tail {
                    match child {
                        Tail::Raw(raw) | Tail::Extra(raw) => {
                            context.write_raw(writer, raw, None)?
                        }
                        Tail::Revision(revision) => revision.write_xml_with_role_override(
                            writer,
                            None,
                            role,
                            source_context,
                            emission,
                        )?,
                    }
                }
                if let Some(emission) = emission {
                    emission.write_word_end(writer, &word_prefix, "numPr")?;
                } else {
                    writer
                        .write_event(Event::End(BytesEnd::new(format!("{word_prefix}:numPr"))))?;
                }

                if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_frame) {
                    observer.layer.finish_property(
                        frame,
                        Some(observer.position.get()),
                        true,
                        true,
                    );
                }
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(suppress) = self.suppress_line_numbers {
                crate::run_properties::write_word_toggle(
                    writer,
                    "suppressLineNumbers",
                    suppress,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_SUPPRESS_LINE_NUMBERS_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            // pBdr
            if let Some(ref borders) = self.borders
                && (positioned || self.modeled_source_index(PPR_BORDER_SLOT).is_none())
                && !borders.is_empty()
            {
                let styles_frame = styles.as_deref_mut().map(|observer| {
                    let start = observer.position.get();
                    observer.layer.begin_property(
                        crate::styles::StylesLayerFamily::Paragraph,
                        PPR_BORDER_SLOT,
                        0,
                        start..start.saturating_add(1),
                        false,
                    )
                });

                borders.write_xml_role_observed(
                    writer,
                    role,
                    source_context,
                    emission,
                    styles.as_deref_mut(),
                )?;

                if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_frame) {
                    observer.layer.finish_property(
                        frame,
                        Some(observer.position.get()),
                        true,
                        true,
                    );
                }
            }

            // shd
            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(ref shd) = self.shading {
                if role == crate::text::XmlWriteRole::Source {
                    shd.write_xml_in(writer, "shd", role, source_context, emission)?;
                } else {
                    shd.write_xml_in(writer, "w:shd", role, source_context, emission)?;
                }
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_SHADING_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            // tabs
            if let Some(ref tabs) = self.tabs
                && (positioned || self.modeled_source_index(PPR_TABS_SLOT).is_none())
            {
                let styles_frame = styles.as_deref_mut().map(|observer| {
                    let start = observer.position.get();
                    observer.layer.begin_property(
                        crate::styles::StylesLayerFamily::Paragraph,
                        PPR_TABS_SLOT,
                        0,
                        start..start.saturating_add(1),
                        false,
                    )
                });

                tabs.write_xml_role_observed(
                    writer,
                    role,
                    source_context,
                    emission,
                    styles.as_deref_mut(),
                )?;

                if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_frame) {
                    observer.layer.finish_property(
                        frame,
                        Some(observer.position.get()),
                        true,
                        true,
                    );
                }
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(suppress) = self.suppress_auto_hyphens {
                crate::run_properties::write_word_toggle(
                    writer,
                    "suppressAutoHyphens",
                    suppress,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_SUPPRESS_HYPHENS_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(kinsoku) = self.kinsoku {
                crate::run_properties::write_word_toggle(
                    writer,
                    "kinsoku",
                    kinsoku,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_KINSOKU_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(word_wrap) = self.word_wrap {
                crate::run_properties::write_word_toggle(
                    writer,
                    "wordWrap",
                    word_wrap,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_WORD_WRAP_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(overflow_punct) = self.overflow_punct {
                crate::run_properties::write_word_toggle(
                    writer,
                    "overflowPunct",
                    overflow_punct,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_OVERFLOW_PUNCT_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(top_line_punct) = self.top_line_punct {
                crate::run_properties::write_word_toggle(
                    writer,
                    "topLinePunct",
                    top_line_punct,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_TOP_LINE_PUNCT_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(auto_space_de) = self.auto_space_de {
                crate::run_properties::write_word_toggle(
                    writer,
                    "autoSpaceDE",
                    auto_space_de,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_AUTO_SPACE_DE_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(auto_space_dn) = self.auto_space_dn {
                crate::run_properties::write_word_toggle(
                    writer,
                    "autoSpaceDN",
                    auto_space_dn,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_AUTO_SPACE_DN_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(bidi) = self.bidi {
                crate::run_properties::write_word_toggle(
                    writer,
                    "bidi",
                    bidi,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_BIDI_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(adjust) = self.adjust_right_ind {
                crate::run_properties::write_word_toggle(
                    writer,
                    "adjustRightInd",
                    adjust,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_ADJUST_RIGHT_IND_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(snap_to_grid) = self.snap_to_grid {
                crate::run_properties::write_word_toggle(
                    writer,
                    "snapToGrid",
                    snap_to_grid,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_SNAP_TO_GRID_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            // spacing
            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            let grid_has_spacing = self
                .grid_units
                .as_deref()
                .is_some_and(CT_ParagraphGridUnits::has_spacing);
            if self.space_before.is_some()
                || self.space_after.is_some()
                || self.line_spacing.is_some()
                || self.before_autospacing.is_some()
                || self.after_autospacing.is_some()
                || grid_has_spacing
            {
                let mut e = crate::text::FieldXmlStart::word(&word_prefix, "spacing", emission)?;
                if let Some(before) = self.space_before {
                    e.push_word(&word_prefix, "before", buf.format(before.0))?;
                }
                if let Some(before_lines) = self.grid_units.as_deref().and_then(|g| g.before_lines)
                {
                    e.push_word(&word_prefix, "beforeLines", buf.format(before_lines))?;
                }
                if let Some(after) = self.space_after {
                    e.push_word(&word_prefix, "after", buf.format(after.0))?;
                }
                if let Some(after_lines) = self.grid_units.as_deref().and_then(|g| g.after_lines) {
                    e.push_word(&word_prefix, "afterLines", buf.format(after_lines))?;
                }
                if let Some(line) = self.line_spacing {
                    e.push_word(&word_prefix, "line", buf.format(line.0))?;
                }
                if let Some(ref rule) = self.line_rule {
                    e.push_word(&word_prefix, "lineRule", rule.as_str())?;
                }
                if let Some(ba) = self.before_autospacing {
                    e.push_word(
                        &word_prefix,
                        "beforeAutospacing",
                        if ba { "1" } else { "0" },
                    )?;
                }
                if let Some(aa) = self.after_autospacing {
                    e.push_word(&word_prefix, "afterAutospacing", if aa { "1" } else { "0" })?;
                }
                e.write(writer, true)?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_SPACING_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            // ind
            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            let grid_has_ind = self
                .grid_units
                .as_deref()
                .is_some_and(CT_ParagraphGridUnits::has_ind);
            if self.ind_left.is_some()
                || self.ind_right.is_some()
                || self.ind_start.is_some()
                || self.ind_end.is_some()
                || self.ind_first_line.is_some()
                || self.ind_hanging.is_some()
                || grid_has_ind
            {
                let mut e = crate::text::FieldXmlStart::word(&word_prefix, "ind", emission)?;
                if let Some(left) = self.ind_left {
                    e.push_word(&word_prefix, "left", buf.format(left.0))?;
                }
                if let Some(left_chars) = self.grid_units.as_deref().and_then(|g| g.left_chars) {
                    e.push_word(&word_prefix, "leftChars", buf.format(left_chars))?;
                }
                if let Some(right) = self.ind_right {
                    e.push_word(&word_prefix, "right", buf.format(right.0))?;
                }
                if let Some(right_chars) = self.grid_units.as_deref().and_then(|g| g.right_chars) {
                    e.push_word(&word_prefix, "rightChars", buf.format(right_chars))?;
                }
                if let Some(start) = self.ind_start {
                    e.push_word(&word_prefix, "start", buf.format(start.0))?;
                }
                if let Some(start_chars) = self.grid_units.as_deref().and_then(|g| g.start_chars) {
                    e.push_word(&word_prefix, "startChars", buf.format(start_chars))?;
                }
                if let Some(end) = self.ind_end {
                    e.push_word(&word_prefix, "end", buf.format(end.0))?;
                }
                if let Some(end_chars) = self.grid_units.as_deref().and_then(|g| g.end_chars) {
                    e.push_word(&word_prefix, "endChars", buf.format(end_chars))?;
                }
                if let Some(fl) = self.ind_first_line {
                    e.push_word(&word_prefix, "firstLine", buf.format(fl.0))?;
                }
                if let Some(fl_chars) = self.grid_units.as_deref().and_then(|g| g.first_line_chars)
                {
                    e.push_word(&word_prefix, "firstLineChars", buf.format(fl_chars))?;
                }
                if let Some(hang) = self.ind_hanging {
                    e.push_word(&word_prefix, "hanging", buf.format(hang.0))?;
                }
                if let Some(hang_chars) = self.grid_units.as_deref().and_then(|g| g.hanging_chars) {
                    e.push_word(&word_prefix, "hangingChars", buf.format(hang_chars))?;
                }
                e.write(writer, true)?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_INDENT_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(contextual) = self.contextual_spacing {
                crate::run_properties::write_word_toggle(
                    writer,
                    "contextualSpacing",
                    contextual,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_CONTEXTUAL_SPACING_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }
            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(mirror) = self.mirror_indents {
                crate::run_properties::write_word_toggle(
                    writer,
                    "mirrorIndents",
                    mirror,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_MIRROR_INDENTS_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }
            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(overlap) = self.suppress_overlap {
                crate::run_properties::write_word_toggle(
                    writer,
                    "suppressOverlap",
                    overlap,
                    role,
                    source_context,
                    emission,
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_SUPPRESS_OVERLAP_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(jc) = self.jc {
                write_justification(
                    writer,
                    &word_prefix,
                    jc,
                    &crate::text::PropertyReplayContext {
                        role,
                        original: source_context,
                        foreign_word_namespace: None,
                        emission,
                        capture: None,
                    },
                    &[],
                )?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_JUSTIFICATION_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(ref direction) = self.text_direction {
                let mut e =
                    crate::text::FieldXmlStart::word(&word_prefix, "textDirection", emission)?;
                e.push_word(&word_prefix, "val", direction.as_str())?;
                e.write(writer, true)?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_TEXT_DIRECTION_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }
            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(ref alignment) = self.text_alignment {
                let mut e =
                    crate::text::FieldXmlStart::word(&word_prefix, "textAlignment", emission)?;
                e.push_word(&word_prefix, "val", alignment.as_str())?;
                e.write(writer, true)?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_TEXT_ALIGNMENT_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }
            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(ref tight_wrap) = self.textbox_tight_wrap {
                let mut e =
                    crate::text::FieldXmlStart::word(&word_prefix, "textboxTightWrap", emission)?;
                e.push_word(&word_prefix, "val", tight_wrap.as_str())?;
                e.write(writer, true)?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_TEXTBOX_TIGHT_WRAP_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(lvl) = self.outline_lvl {
                let mut e = crate::text::FieldXmlStart::word(&word_prefix, "outlineLvl", emission)?;
                e.push_word(&word_prefix, "val", buf.format(lvl))?;
                e.write(writer, true)?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_OUTLINE_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(div_id) = self.div_id {
                let mut e = crate::text::FieldXmlStart::word(&word_prefix, "divId", emission)?;
                e.push_word(&word_prefix, "val", buf.format(div_id))?;
                e.write(writer, true)?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_DIV_ID_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            if let Some(ref cnf_style) = self.cnf_style {
                let mut e = crate::text::FieldXmlStart::word(&word_prefix, "cnfStyle", emission)?;
                e.push_word(&word_prefix, "val", cnf_style.as_str())?;
                e.write(writer, true)?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_CNF_STYLE_SLOT,
                    None,
                    start,
                    observer.position.get(),
                );
            }

            if let Some(ref rpr) = self.rpr {
                let styles_frame = styles.as_deref_mut().map(|observer| {
                    let start = observer.position.get();
                    observer.layer.begin_property(
                        crate::styles::StylesLayerFamily::Paragraph,
                        PPR_RUN_PROPERTIES_SLOT,
                        0,
                        start..start.saturating_add(1),
                        false,
                    )
                });

                if let Some(observer) = styles.as_deref_mut() {
                    rpr.write_xml_role_core(
                        writer,
                        &crate::text::PropertyReplayContext {
                            role,
                            original: source_context,
                            foreign_word_namespace: None,
                            emission,
                            capture: None,
                        },
                        crate::run_properties::RPrWriteMode::ParagraphMark,
                        Some(observer),
                        lexical,
                    )?;
                } else {
                    rpr.write_paragraph_mark_xml_role(
                        writer,
                        None,
                        role,
                        source_context,
                        emission,
                        lexical,
                    )?;
                }

                if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_frame) {
                    observer.layer.finish_property(
                        frame,
                        Some(observer.position.get()),
                        true,
                        true,
                    );
                }
            }

            if let Some(ref sect) = self.sect_pr {
                let styles_frame = styles.as_deref_mut().map(|observer| {
                    let start = observer.position.get();
                    observer.layer.begin_property(
                        crate::styles::StylesLayerFamily::Paragraph,
                        PPR_SECTION_SLOT,
                        0,
                        start..start.saturating_add(1),
                        false,
                    )
                });

                sect.write_xml_role_observed(
                    writer,
                    role,
                    source_context,
                    emission,
                    styles.as_deref_mut(),
                    lexical,
                )?;

                if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_frame) {
                    observer.layer.finish_property(
                        frame,
                        Some(observer.position.get()),
                        true,
                        true,
                    );
                }
            }

            if positioned {
                let context = crate::text::PropertyReplayContext {
                    role,
                    original: source_context,
                    foreign_word_namespace: None,
                    emission,
                    capture: None,
                };
                for (index, raw) in self.revision_xml.iter().enumerate() {
                    context.write_ppr_child(
                        writer,
                        raw,
                        property_child_generated(sources, index, raw),
                    )?;
                }
            }
            if let Some(change) = &self.change {
                change.write_xml_with_role_override(
                    writer,
                    None,
                    role,
                    source_context,
                    emission,
                )?;
            }

            if let Some(emission) = emission {
                emission.write_word_end(writer, &word_prefix, "pPr")?;
            } else {
                writer.write_event(Event::End(BytesEnd::new(format!("{word_prefix}:pPr"))))?;
            }
            if let (Some(observer), Some(root)) = (styles, styles_root) {
                observer
                    .layer
                    .finish_property(root, Some(observer.position.get()), true, true);
            }
            Ok(())
        })();
        #[cfg(debug_assertions)]
        crate::document::leave_body_kernel_work(11, kernel_observation, observed_result.is_ok());
        observed_result
    }

    fn check_justification_replacement(&self) -> Result<()> {
        if self.jc.is_some()
            && self.revision_xml_positions.iter().any(|position| {
                position.0 == PPR_JUSTIFICATION_SLOT
                    && crate::properties::raw_is_ordinary_word_jc(*position)
            })
        {
            return Err(crate::error::OxmlError::InvalidValue(
                "unmodeled imported paragraph justification cannot be replaced".into(),
            ));
        }
        Ok(())
    }

    fn write_modeled_record<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        mut styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    ) -> Result<()> {
        if self.is_empty_in(false) {
            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            let mut start = crate::text::FieldXmlStart::new("w:pPr", emission)?;
            if role == crate::text::XmlWriteRole::Publication
                && crate::text::emitted_bindings().has_foreign_word_binding()
            {
                start.restore_word_binding()?;
            }
            if role == crate::text::XmlWriteRole::Source || crate::text::scoped_property_names(role)
            {
                start.qualify(&[], role, source_context)?;
            }
            let name = std::str::from_utf8(start.element().name().as_ref())?.to_owned();
            start.write(writer, false)?;
            if let Some(emission) = emission {
                emission.write_end_name(writer, &name)?;
            } else {
                writer.write_event(Event::End(BytesEnd::new(&name)))?;
            }
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Paragraph,
                    u8::MAX,
                    None,
                    start,
                    observer.position.get(),
                );
            }
            Ok(())
        } else {
            self.write_xml_role_core(writer, role, source_context, emission, false, styles)
        }
    }

    fn is_empty_in(&self, positioned: bool) -> bool {
        self.style_id.is_none()
            && self.jc.is_none()
            && self.space_before.is_none()
            && self.space_after.is_none()
            && self.line_spacing.is_none()
            && self.before_autospacing.is_none()
            && self.after_autospacing.is_none()
            && self.ind_left.is_none()
            && self.ind_right.is_none()
            && self.ind_start.is_none()
            && self.ind_end.is_none()
            && self.ind_first_line.is_none()
            && self.ind_hanging.is_none()
            && self
                .grid_units
                .as_deref()
                .is_none_or(CT_ParagraphGridUnits::is_empty)
            && self.keep_next.is_none()
            && self.keep_lines.is_none()
            && self.page_break_before.is_none()
            && self.widow_control.is_none()
            && self.suppress_auto_hyphens.is_none()
            && self.kinsoku.is_none()
            && self.word_wrap.is_none()
            && self.overflow_punct.is_none()
            && self.top_line_punct.is_none()
            && self.auto_space_de.is_none()
            && self.auto_space_dn.is_none()
            && self.snap_to_grid.is_none()
            && self.bidi.is_none()
            && self.frame.is_none()
            && self.suppress_line_numbers.is_none()
            && self.adjust_right_ind.is_none()
            && self.contextual_spacing.is_none()
            && self.mirror_indents.is_none()
            && self.suppress_overlap.is_none()
            && self.text_direction.is_none()
            && self.text_alignment.is_none()
            && self.textbox_tight_wrap.is_none()
            && self.div_id.is_none()
            && self.cnf_style.is_none()
            && self.outline_lvl.is_none()
            && (self.borders.is_none()
                || (!positioned && self.modeled_source_index(PPR_BORDER_SLOT).is_some()))
            && (self.tabs.is_none()
                || (!positioned && self.modeled_source_index(PPR_TABS_SLOT).is_some()))
            && self.shading.is_none()
            && self.rpr.is_none()
            && self.num_id.is_none()
            && self.num_ilvl.is_none()
            && self.num_id_raw.is_none()
            && self.num_ilvl_raw.is_none()
            && self.num_pr_extra_attributes.is_empty()
            && self.num_pr_extra_xml.is_empty()
            && self.sect_pr.is_none()
            && self.numbering_revision.is_none()
            && self.numbering_revision_xml.is_empty()
            && self.change.is_none()
            && (!positioned || self.revision_xml.is_empty())
    }

    /// Merge another CT_PPr into this one (non-None fields override).
    /// Used for style inheritance.
    pub fn merge_from(&mut self, other: &CT_PPr) {
        if other.style_id.is_some() {
            self.style_id = other.style_id.clone();
        }
        if other.jc.is_some() {
            self.jc = other.jc;
        }
        let other_grid = other.grid_units.as_deref();
        if other.space_before.is_some() || other_grid.and_then(|g| g.before_lines).is_some() {
            self.space_before = other.space_before;
            if let Some(lines) = other_grid.and_then(|g| g.before_lines) {
                self.grid_units_mut().before_lines = Some(lines);
            } else if let Some(grid) = self.grid_units.as_deref_mut() {
                grid.before_lines = None;
            }
        }
        if other.space_after.is_some() || other_grid.and_then(|g| g.after_lines).is_some() {
            self.space_after = other.space_after;
            if let Some(lines) = other_grid.and_then(|g| g.after_lines) {
                self.grid_units_mut().after_lines = Some(lines);
            } else if let Some(grid) = self.grid_units.as_deref_mut() {
                grid.after_lines = None;
            }
        }
        if other.line_spacing.is_some() {
            self.line_spacing = other.line_spacing;
        }
        if other.line_rule.is_some() {
            self.line_rule = other.line_rule.clone();
        }
        if other.before_autospacing.is_some() {
            self.before_autospacing = other.before_autospacing;
        }
        if other.after_autospacing.is_some() {
            self.after_autospacing = other.after_autospacing;
        }
        // `w:left`/`w:leftChars` and `w:start`/`w:startChars` are one coupled
        // indent property, so a layer setting one clears the inherited peer.
        let other_lc = other_grid.and_then(|g| g.left_chars);
        let other_sc = other_grid.and_then(|g| g.start_chars);
        if other.ind_left.is_some()
            || other.ind_start.is_some()
            || other_lc.is_some()
            || other_sc.is_some()
        {
            self.ind_left = other.ind_left;
            self.ind_start = other.ind_start;
            if other_lc.is_some() || other_sc.is_some() {
                let grid = self.grid_units_mut();
                grid.left_chars = other_lc;
                grid.start_chars = other_sc;
            } else if let Some(grid) = self.grid_units.as_deref_mut() {
                grid.left_chars = None;
                grid.start_chars = None;
            }
        }
        let other_rc = other_grid.and_then(|g| g.right_chars);
        let other_ec = other_grid.and_then(|g| g.end_chars);
        if other.ind_right.is_some()
            || other.ind_end.is_some()
            || other_rc.is_some()
            || other_ec.is_some()
        {
            self.ind_right = other.ind_right;
            self.ind_end = other.ind_end;
            if other_rc.is_some() || other_ec.is_some() {
                let grid = self.grid_units_mut();
                grid.right_chars = other_rc;
                grid.end_chars = other_ec;
            } else if let Some(grid) = self.grid_units.as_deref_mut() {
                grid.right_chars = None;
                grid.end_chars = None;
            }
        }
        // `w:firstLine`, `w:hanging`, `w:firstLineChars`, and `w:hangingChars`
        // are one property, the first-line indent, so a level setting any replaces all.
        let other_fl_chars = other_grid.and_then(|g| g.first_line_chars);
        let other_hang_chars = other_grid.and_then(|g| g.hanging_chars);
        if other.ind_first_line.is_some()
            || other.ind_hanging.is_some()
            || other_fl_chars.is_some()
            || other_hang_chars.is_some()
        {
            self.ind_first_line = other.ind_first_line;
            self.ind_hanging = other.ind_hanging;
            if other_fl_chars.is_some() || other_hang_chars.is_some() {
                let grid = self.grid_units_mut();
                grid.first_line_chars = other_fl_chars;
                grid.hanging_chars = other_hang_chars;
            } else if let Some(grid) = self.grid_units.as_deref_mut() {
                grid.first_line_chars = None;
                grid.hanging_chars = None;
            }
        }
        if self
            .grid_units
            .as_deref()
            .is_some_and(CT_ParagraphGridUnits::is_empty)
        {
            self.grid_units = None;
        }
        if other.keep_next.is_some() {
            self.keep_next = other.keep_next;
        }
        if other.keep_lines.is_some() {
            self.keep_lines = other.keep_lines;
        }
        if other.page_break_before.is_some() {
            self.page_break_before = other.page_break_before;
        }
        if other.widow_control.is_some() {
            self.widow_control = other.widow_control;
        }
        if other.suppress_auto_hyphens.is_some() {
            self.suppress_auto_hyphens = other.suppress_auto_hyphens;
        }
        if other.kinsoku.is_some() {
            self.kinsoku = other.kinsoku;
        }
        if other.word_wrap.is_some() {
            self.word_wrap = other.word_wrap;
        }
        if other.overflow_punct.is_some() {
            self.overflow_punct = other.overflow_punct;
        }
        if other.top_line_punct.is_some() {
            self.top_line_punct = other.top_line_punct;
        }
        if other.auto_space_de.is_some() {
            self.auto_space_de = other.auto_space_de;
        }
        if other.auto_space_dn.is_some() {
            self.auto_space_dn = other.auto_space_dn;
        }
        if other.snap_to_grid.is_some() {
            self.snap_to_grid = other.snap_to_grid;
        }
        if other.bidi.is_some() {
            self.bidi = other.bidi;
        }
        if let Some(other_frame) = other.frame.as_deref() {
            match self.frame.as_deref_mut() {
                Some(existing) => existing.merge_from(other_frame),
                None => self.frame = Some(Box::new(other_frame.clone())),
            }
        }
        if other.suppress_line_numbers.is_some() {
            self.suppress_line_numbers = other.suppress_line_numbers;
        }
        if other.adjust_right_ind.is_some() {
            self.adjust_right_ind = other.adjust_right_ind;
        }
        if other.contextual_spacing.is_some() {
            self.contextual_spacing = other.contextual_spacing;
        }
        if other.mirror_indents.is_some() {
            self.mirror_indents = other.mirror_indents;
        }
        if other.suppress_overlap.is_some() {
            self.suppress_overlap = other.suppress_overlap;
        }
        if other.text_direction.is_some() {
            self.text_direction = other.text_direction.clone();
        }
        if other.text_alignment.is_some() {
            self.text_alignment = other.text_alignment.clone();
        }
        if other.textbox_tight_wrap.is_some() {
            self.textbox_tight_wrap = other.textbox_tight_wrap.clone();
        }
        if other.div_id.is_some() {
            self.div_id = other.div_id;
        }
        if other.cnf_style.is_some() {
            self.cnf_style.clone_from(&other.cnf_style);
        }
        if other.outline_lvl.is_some() {
            self.outline_lvl = other.outline_lvl;
        }
        if let Some(ref other_borders) = other.borders {
            match self.borders.as_mut() {
                Some(existing) => existing.merge_from(other_borders),
                None => self.borders = Some(other_borders.clone()),
            }
        }
        if other.tabs.is_some() {
            self.tabs = other.tabs.clone();
        }
        for (slot, overrides) in [
            (PPR_BORDER_SLOT, other.borders.is_some()),
            (PPR_TABS_SLOT, other.tabs.is_some()),
        ] {
            if !overrides {
                continue;
            }
            // A source occurrence belongs to the overriding container, never the old owner.
            let retained = self
                .revision_xml_positions
                .iter()
                .enumerate()
                .filter_map(|(index, position)| {
                    (!(position.0 == slot && raw_is_modeled_attribute_carrier(*position)))
                        .then_some(index)
                })
                .collect::<Vec<_>>();
            self.revision_xml = retained
                .iter()
                .map(|index| self.revision_xml[*index].clone())
                .collect();
            self.revision_xml_positions = retained
                .iter()
                .map(|index| self.revision_xml_positions[*index])
                .collect();
            for (raw, position) in other.revision_xml.iter().zip(&other.revision_xml_positions) {
                if position.0 == slot && raw_is_modeled_attribute_carrier(*position) {
                    self.revision_xml.push(raw.clone());
                    self.revision_xml_positions.push(*position);
                }
            }
        }
        if other.shading.is_some() {
            self.shading = other.shading.clone();
        }
        if other.num_ilvl.is_some() {
            self.num_ilvl = other.num_ilvl;
        }
        if other.num_id.is_some() {
            self.num_id = other.num_id;
        }
    }
}

enum JustificationEqualitySource {
    Plain,
    RedundantCarrier(usize),
}

impl CT_PPr {
    /// Return a mutable reference to the boxed East Asian grid-unit fields,
    /// allocating them on first write.
    pub fn grid_units_mut(&mut self) -> &mut CT_ParagraphGridUnits {
        self.grid_units
            .get_or_insert_with(|| Box::new(CT_ParagraphGridUnits::default()))
    }

    /// Compare properties after proving only the retained paragraph-mark bold spelling differs.
    ///
    /// Each XML input is the unique direct bold event from the physical mark properties, with
    /// its actual parent bindings. The caller separately proves whole-owner source equality.
    #[doc(hidden)]
    pub fn protected_bold_spelling_equality(
        &self,
        other: &Self,
        sources: [(&str, &[(String, String)]); 2],
    ) -> Result<Option<[usize; 2]>> {
        let (Some(mark), Some(other_mark)) = (&self.rpr, &other.rpr) else {
            return Ok(None);
        };
        let Some((slot, other_slot)) = mark.protected_bold_spelling_indices(other_mark, sources)?
        else {
            return Ok(None);
        };
        let mut projected = self.clone();
        let Some(projected_mark) = &mut projected.rpr else {
            return Ok(None);
        };
        projected_mark.revision_xml[slot].clone_from(&other_mark.revision_xml[other_slot]);
        Ok((&projected == other).then_some([slot, other_slot]))
    }

    /// Compare properties with one proven redundant retained justification carrier omitted.
    ///
    /// The inputs are the unique physical direct justification elements and their
    /// effective parent bindings. The caller separately proves whole-owner source
    /// equality. The projected properties never leave this predicate.
    #[doc(hidden)]
    pub fn equal_with_redundant_justification_carrier(
        &self,
        other: &Self,
        sources: [(&str, &[(String, String)]); 2],
    ) -> Result<bool> {
        use JustificationEqualitySource::{Plain, RedundantCarrier};

        let [left, right] = sources;
        let (carrier_owner, plain_owner, index) = match (
            self.justification_equality_source(left)?,
            other.justification_equality_source(right)?,
        ) {
            (Some(RedundantCarrier(index)), Some(Plain)) => (self, other, index),
            (Some(Plain), Some(RedundantCarrier(index))) => (other, self, index),
            _ => return Ok(false),
        };
        let mut projected = carrier_owner.clone();
        projected.revision_xml.remove(index);
        projected.revision_xml_positions.remove(index);
        Ok(&projected == plain_owner)
    }

    fn justification_equality_source(
        &self,
        (xml, bindings): (&str, &[(String, String)]),
    ) -> Result<Option<JustificationEqualitySource>> {
        use JustificationEqualitySource::{Plain, RedundantCarrier};

        let Some(value) = self.jc else {
            return Ok(None);
        };
        if self.revision_xml.len() != self.revision_xml_positions.len() {
            return Ok(None);
        }
        let mut reader = Reader::from_str(xml);
        let Event::Empty(element) = reader.read_event()? else {
            return Ok(None);
        };
        if element.name().as_ref() != b"w:jc" || !matches!(reader.read_event()?, Event::Eof) {
            return Ok(None);
        }

        let mut has_value = false;
        let mut has_declaration = false;
        for attribute in element.attributes() {
            let attribute = attribute?;
            match attribute.key.as_ref() {
                b"w:val" if attribute.value.as_ref() == value.to_str().as_bytes() => {
                    has_value = true;
                }
                name if name.strip_prefix(b"xmlns:").is_some_and(|p| !p.is_empty())
                    && !has_declaration =>
                {
                    has_declaration = true;
                }
                _ => return Ok(None),
            }
        }

        let owner = bindings
            .iter()
            .map(|(name, uri)| (name.strip_prefix("xmlns:").unwrap_or(""), uri.as_str()))
            .collect::<Vec<_>>();
        let scope = owner
            .iter()
            .map(|(prefix, uri)| namespace_binding(prefix, uri))
            .collect::<Vec<_>>();
        if !has_value || !local_namespace_overrides(&element, &scope)?.is_empty() {
            return Ok(None);
        }
        let prefixes = crate::numbering::property_scalar_prefixes(&element, &owner, None)?;
        let retained = empty_justification_retention_preflight(&element, &prefixes, &owner)?;
        if retained.assignment != Some(Some(value)) || has_declaration != retained.carrier_required
        {
            return Ok(None);
        }

        let mut stored = self
            .revision_xml_positions
            .iter()
            .enumerate()
            .filter(|(_, (slot, _))| *slot == PPR_JUSTIFICATION_SLOT);
        Ok(match (stored.next(), stored.next(), has_declaration) {
            (None, None, false) => Some(Plain),
            (Some((index, (_, occurrence))), None, true)
                if *occurrence == modeled_attribute_carrier_occurrence(0)
                    && self.revision_xml[index]
                        == crate::text::materialize_empty_property_retention(
                            &element,
                            &owner,
                            &retained.closure,
                        ) =>
            {
                Some(RedundantCarrier(index))
            }
            _ => None,
        })
    }
}

pub(crate) struct EmptyJustificationRetention {
    assignment: Option<Option<ST_Jc>>,
    carrier_required: bool,
    closure: crate::text::EmptyPropertyRetentionPlan,
}

pub(crate) fn empty_justification_retention_preflight(
    element: &BytesStart<'_>,
    prefixes: &[String],
    owner: &[(&str, &str)],
) -> Result<EmptyJustificationRetention> {
    let value = get_word_val_attr(element, prefixes)?;
    let assignment = value.as_deref().map(|value| ST_Jc::from_str(value).ok());
    let carrier_required = if assignment.flatten().is_some() {
        toggle_has_unsupported_attributes(element, prefixes)?
    } else {
        false
    };
    let closure = crate::text::plan_empty_property_retention(element, owner)?;
    Ok(EmptyJustificationRetention {
        assignment,
        carrier_required,
        closure,
    })
}

fn write_justification<W: std::io::Write>(
    writer: &mut Writer<W>,
    prefix: &str,
    value: ST_Jc,
    context: &crate::text::PropertyReplayContext<'_>,
    retained: &[(String, String)],
) -> Result<()> {
    if retained.is_empty() {
        let mut start = crate::text::FieldXmlStart::word(prefix, "jc", context.emission)?;
        start.push_word(prefix, "val", value.to_str())?;
        return start.write(writer, true);
    }
    let mut start = crate::text::FieldXmlStart::new("w:jc", context.emission)?;
    for (name, value) in retained {
        start.push_raw(name, value)?;
    }
    let prefix = start.qualify(&[], context.role, context.original)?;
    start.push_word(&prefix, "val", value.to_str())?;
    let snapshot = crate::text::emitted_bindings();
    let destination = if context.role == crate::text::XmlWriteRole::Source {
        context.original.unwrap_or(&[]).to_vec()
    } else {
        snapshot.genuine_bindings_for(&[])
    };
    crate::text::check_retained_property_attributes(
        start.element(),
        retained,
        context.original.unwrap_or(&[]),
        &destination,
    )?;
    start.write(writer, true)
}

// None is the unobserved legacy writer. An observed missing member has no
// authority to remove any declaration held by this raw.
fn property_child_generated(
    sources: Option<&[PropertyChildNamespace]>,
    index: usize,
    raw: &[u8],
) -> Option<std::ops::Range<usize>> {
    let rows = sources?;
    Some(
        rows.binary_search_by_key(&index, |row| row.slot)
            .ok()
            .map(|i| &rows[i])
            .filter(|row| row.address == raw.as_ptr().addr())
            .map_or(0..0, |row| row.inserted.clone()),
    )
}

fn write_ppr_with_positioned_raw<W: std::io::Write>(
    writer: &mut Writer<W>,
    generated: &[u8],
    ppr: &CT_PPr,
    context: &crate::text::PropertyReplayContext<'_>,
    mut styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    sources: Option<&[PropertyChildNamespace]>,
) -> Result<()> {
    let owner = styles.as_deref_mut().and_then(|observer| {
        observer
            .layer
            .emission_replay_owner(crate::styles::StylesLayerFamily::Paragraph, generated.len())
    });
    let styles_parent = styles
        .as_deref_mut()
        .map(|observer| observer.layer.resume_emission_parent(owner));
    let mut styles_root_start = None;
    let emission = context.emission;
    let mut raw_order = (0..ppr.revision_xml.len())
        .filter(|index| {
            let position = ppr.revision_xml_positions[*index];
            (position.0 == PPR_CNF_STYLE_SLOT && ppr.cnf_style.is_none())
                || (matches!(position.0, PPR_TABS_SLOT | PPR_BORDER_SLOT)
                    && raw_is_modeled_attribute_carrier(position))
                || replay_modeled_toggle_raw(position, ppr_modeled_toggle_present(ppr, position.0))
        })
        .collect::<Vec<_>>();
    raw_order.sort_by_key(|index| {
        let (slot, occurrence) = effective_ppr_raw_position(ppr, *index);
        (slot, occurrence, *index)
    });
    let mut raw_index = 0usize;
    let mut occurrences = [0usize; PPR_END_SLOT as usize + 1];
    let mut reader = Reader::from_reader(generated);
    reader.config_mut().trim_text(false);
    let mut inside = false;
    let mut root_scope = None;
    let mut root_word_prefixes = Vec::new();
    loop {
        let event_start = reader.buffer_position() as usize;
        match reader.read_event()? {
            Event::Start(element) if !inside => {
                styles_root_start = styles.as_ref().map(|observer| observer.position.get());
                inside = true;
                if context.scoped_publication()
                    || (context.role == crate::text::XmlWriteRole::Publication
                        && crate::text::emitted_bindings().is_active())
                {
                    root_scope = Some(crate::text::emitted_binding_scope(&element, false, false)?);
                }
                let snapshot = crate::text::emitted_bindings();
                let bindings = if context.role == crate::text::XmlWriteRole::Source {
                    context.original.unwrap_or(&[]).to_vec()
                } else if crate::text::scoped_property_names(context.role) {
                    snapshot.genuine_bindings_for(&[])
                } else {
                    // Preserve the existing ordinary Publication binding view.
                    snapshot.bindings()
                };
                root_word_prefixes =
                    crate::numbering::property_scalar_prefixes(&element, &bindings, None)?;
                if let Some(emission) = emission {
                    emission.write_copy(
                        writer,
                        &generated[event_start..reader.buffer_position() as usize],
                    )?;
                } else {
                    writer.write_event(Event::Start(element))?;
                }
            }
            Event::Start(element) => {
                let slot = ppr_slot_for_name(element.local_name().as_ref());
                write_ppr_raw_before(
                    writer,
                    ppr,
                    (&raw_order, &mut raw_index),
                    (slot, occurrences[slot as usize]),
                    context,
                    styles.as_deref_mut(),
                    sources,
                )?;
                let end = crate::text::generated_subtree_end(&mut reader, element.name().as_ref())?;
                let styles_start = styles.as_ref().map(|observer| observer.position.get());
                if let Some(emission) = emission {
                    emission.write_copy(writer, &generated[event_start..end])?;
                } else {
                    writer.get_mut().write_all(&generated[event_start..end])?;
                }
                if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                    observer.layer.stage_emitted_piece(
                        owner,
                        event_start..end,
                        start..observer.position.get(),
                        true,
                    );
                }
                occurrences[slot as usize] += 1;
            }
            Event::Empty(element) => {
                let slot = ppr_slot_for_name(element.local_name().as_ref());
                write_ppr_raw_before(
                    writer,
                    ppr,
                    (&raw_order, &mut raw_index),
                    (slot, occurrences[slot as usize]),
                    context,
                    styles.as_deref_mut(),
                    sources,
                )?;
                let styles_start = styles.as_ref().map(|observer| observer.position.get());
                if slot == PPR_CNF_STYLE_SLOT
                    && let Some(index) = ppr.modeled_source_index(PPR_CNF_STYLE_SLOT)
                {
                    write_cnf_style_source(
                        writer,
                        &ppr.revision_xml[index],
                        ppr.cnf_style.as_deref(),
                        context,
                        crate::styles::StylesLayerFamily::Paragraph,
                        false,
                    )?;
                } else {
                    let attributes = crate::properties::modeled_toggle_attributes(
                        &ppr.revision_xml,
                        &ppr.revision_xml_positions,
                        slot,
                    )?;
                    if !attributes.is_empty() {
                        let local = element.local_name();
                        let mut lexical = BytesStart::new("toggle");
                        for (name, value) in &attributes {
                            crate::text::push_attribute_value(
                                &mut lexical,
                                name.as_ref(),
                                value.as_ref(),
                            );
                        }
                        let retained = lexical
                            .attributes()
                            .map(|attribute| {
                                let attribute = attribute?;
                                Ok((
                                    std::str::from_utf8(attribute.key.as_ref())?.to_owned(),
                                    std::str::from_utf8(&attribute.value)?.to_owned(),
                                ))
                            })
                            .collect::<Result<Vec<_>>>()?;
                        if slot == PPR_JUSTIFICATION_SLOT {
                            let value = ppr.jc.expect("generated selected justification");
                            let name = element.name();
                            let prefix = std::str::from_utf8(name.as_ref())?
                                .split_once(':')
                                .map_or("", |(prefix, _)| prefix);
                            write_justification(writer, prefix, value, context, &retained)?;
                        } else {
                            let event_prefixes = crate::numbering::word_prefixes_at(
                                &element,
                                &root_word_prefixes,
                                None,
                            )?;
                            let value = parse_word_toggle(&element, &event_prefixes)?;
                            crate::run_properties::write_word_toggle(
                                writer,
                                std::str::from_utf8(local.as_ref())?,
                                value,
                                context.role,
                                context.original,
                                emission,
                                &retained,
                            )?;
                        }
                    } else {
                        let mut element =
                            crate::text::FieldXmlStart::from_start(element, emission)?;
                        for (name, value) in attributes {
                            element.push(&name, &value)?;
                        }
                        element.write(writer, true)?;
                    }
                }
                if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                    if let Ok(end) = usize::try_from(reader.buffer_position()) {
                        observer.layer.stage_emitted_piece(
                            owner,
                            event_start..end,
                            start..observer.position.get(),
                            false,
                        );
                    } else {
                        observer.layer.invalid_coordinates();
                    }
                }
                occurrences[slot as usize] += 1;
            }
            Event::End(element) if inside => {
                write_ppr_raw_before(
                    writer,
                    ppr,
                    (&raw_order, &mut raw_index),
                    (PPR_END_SLOT, 0),
                    context,
                    styles.as_deref_mut(),
                    sources,
                )?;
                while let Some(index) = raw_order.get(raw_index).copied() {
                    context.write_ppr_child(
                        writer,
                        &ppr.revision_xml[index],
                        property_child_generated(sources, index, &ppr.revision_xml[index]),
                    )?;
                    raw_index += 1;
                }
                if let Some(emission) = emission {
                    emission.write_copy(
                        writer,
                        &generated[event_start..reader.buffer_position() as usize],
                    )?;
                } else {
                    writer.write_event(Event::End(element))?;
                }
                if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_root_start) {
                    let end = observer.position.get();
                    observer.layer.stage_emitted_piece(
                        owner,
                        0..generated.len(),
                        start..end,
                        false,
                    );
                    observer.layer.finish_emitted_replay(owner, start..end);
                }
                if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_parent) {
                    observer.layer.finish_property(frame, None, true, false);
                }
                drop(root_scope);
                return Ok(());
            }
            Event::Eof => {
                if let Some(observer) = styles.as_deref_mut() {
                    observer.layer.decline();
                }
                return Ok(());
            }
            event => {
                if let Some(emission) = emission {
                    emission.write_copy(
                        writer,
                        &generated[event_start..reader.buffer_position() as usize],
                    )?;
                } else {
                    writer.write_event(event)?;
                }
            }
        }
    }
}

fn write_ppr_raw_before<W: std::io::Write>(
    writer: &mut Writer<W>,
    ppr: &CT_PPr,
    cursor: (&[usize], &mut usize),
    before: (u8, usize),
    context: &crate::text::PropertyReplayContext<'_>,
    mut styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    sources: Option<&[PropertyChildNamespace]>,
) -> Result<()> {
    let (raw_order, raw_index) = cursor;
    let role = context.role;
    let emission = context.emission;
    while let Some(index) = raw_order.get(*raw_index).copied() {
        let position = effective_ppr_raw_position(ppr, index);
        if position > before {
            break;
        }
        if ppr.revision_xml_positions[index].0 == PPR_CNF_STYLE_SLOT
            && ppr.cnf_style.is_none()
            && !replay_modeled_toggle_raw(ppr.revision_xml_positions[index], false)
        {
            // No generated cnfStyle event exists after a clear. Only actual
            // selected/duplicate scalar carriers lose their owned Word val.
            // Raw-only named or expanded source remains on ordinary replay.
            write_cnf_style_source(
                writer,
                &ppr.revision_xml[index],
                None,
                context,
                crate::styles::StylesLayerFamily::Paragraph,
                false,
            )?;
            if let Some(observer) = styles.as_deref_mut() {
                // This output has no modeled assignment to associate with the
                // generated record. Keep the real raw write and decline proof.
                observer.layer.decline();
            }
        } else if ppr.revision_xml_positions[index].0 == PPR_BORDER_SLOT
            && raw_is_modeled_attribute_carrier(ppr.revision_xml_positions[index])
        {
            let selected_index = ppr.modeled_source_index(PPR_BORDER_SLOT).unwrap();
            let selected_nonempty = selected_index == index
                && ppr
                    .borders
                    .as_ref()
                    .is_some_and(|borders| !borders.is_empty());
            let mut selected_styles = if selected_nonempty {
                styles.as_deref_mut()
            } else {
                None
            };
            let frame = selected_styles.as_mut().map(|observer| {
                let start = observer.position.get();
                observer.layer.begin_property(
                    crate::styles::StylesLayerFamily::Paragraph,
                    PPR_BORDER_SLOT,
                    0,
                    start..start.saturating_add(1),
                    false,
                )
            });
            let result: Result<()> = (|| {
                let mut copied = property_child_generated(sources, index, &ppr.revision_xml[index])
                    .map(PropertyOpeningCopy::new);
                let merged = CT_PBdr::merge_source_with_opening(
                    &ppr.revision_xml[index],
                    &ppr.revision_xml[selected_index],
                    ppr.borders.as_deref(),
                    selected_index == index,
                    emission,
                    selected_styles.as_deref_mut(),
                    copied.as_mut(),
                )?;
                context.check_raw(&merged)?;
                let raw = if let Some(copied) = copied {
                    crate::text::place_observed_property(&merged, copied.output, role)?
                } else {
                    crate::text::without_publication_word_declaration(&merged, role)?
                };
                let _transport = emission
                    .map(|emission| emission.prepaid_xml_transport(&raw))
                    .transpose()?;
                let styles_start = selected_styles
                    .as_ref()
                    .map(|observer| observer.position.get());
                writer.get_mut().write_all(&raw)?;
                if let (Some(observer), Some(start)) = (selected_styles.as_mut(), styles_start) {
                    observer.layer.stage_emitted_opening_copy(
                        crate::styles::StylesLayerFamily::ParagraphBorders,
                        frame.as_ref(),
                        &merged,
                        &raw,
                        start..observer.position.get(),
                    );
                }
                Ok(())
            })();
            if let (Some(observer), Some(frame)) = (selected_styles, frame) {
                observer.layer.finish_property(
                    frame,
                    Some(observer.position.get()),
                    result.is_ok(),
                    true,
                );
            }
            result?;
        } else if ppr.revision_xml_positions[index].0 == PPR_TABS_SLOT
            && raw_is_modeled_attribute_carrier(ppr.revision_xml_positions[index])
        {
            if ppr.modeled_source_index(PPR_TABS_SLOT) == Some(index) || ppr.tabs.is_none() {
                let mut copied = property_child_generated(sources, index, &ppr.revision_xml[index])
                    .map(PropertyOpeningCopy::new);
                let merged = crate::numbering::merge_tabs_source_observed_with_copy(
                    &ppr.revision_xml[index],
                    ppr.tabs.as_ref(),
                    None,
                    emission,
                    if ppr.tabs.as_ref().is_some_and(|tabs| !tabs.tabs.is_empty()) {
                        styles.as_deref_mut()
                    } else {
                        None
                    },
                    copied.as_mut(),
                )?;
                context.check_raw(&merged)?;
                let raw = if let Some(copied) = copied {
                    crate::text::place_observed_property(&merged, copied.output, role)?
                } else {
                    crate::text::without_publication_word_declaration(&merged, role)?
                };
                let _transport = emission
                    .map(|emission| emission.prepaid_xml_transport(&raw))
                    .transpose()?;
                let styles_start = styles.as_ref().map(|observer| observer.position.get());
                writer.get_mut().write_all(&raw)?;
                if ppr.tabs.as_ref().is_some_and(|tabs| !tabs.tabs.is_empty())
                    && let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start)
                {
                    observer.layer.stage_emitted_opening_copy(
                        crate::styles::StylesLayerFamily::Tabs,
                        None,
                        &merged,
                        &raw,
                        start..observer.position.get(),
                    );
                }
            } else {
                context.write_ppr_child(
                    writer,
                    &ppr.revision_xml[index],
                    property_child_generated(sources, index, &ppr.revision_xml[index]),
                )?;
            }
        } else {
            context.write_ppr_child(
                writer,
                &ppr.revision_xml[index],
                property_child_generated(sources, index, &ppr.revision_xml[index]),
            )?;
        }
        *raw_index += 1;
    }
    Ok(())
}

fn effective_ppr_raw_position(ppr: &CT_PPr, index: usize) -> (u8, usize) {
    let mut position = ppr.revision_xml_positions[index];
    position.1 = raw_occurrence(position);
    if (matches!(position.0, PPR_JUSTIFICATION_SLOT | PPR_CNF_STYLE_SLOT)
        || PPR_MODELED_TOGGLES
            .iter()
            .any(|(_, slot)| *slot == position.0))
        && let Some((carrier_index, carrier_occurrence)) = ppr
            .revision_xml_positions
            .iter()
            .enumerate()
            .find(|candidate| {
                candidate.1.0 == position.0 && raw_is_modeled_attribute_carrier(*candidate.1)
            })
            .map(|(carrier_index, candidate)| (carrier_index, raw_occurrence(*candidate)))
    {
        position.1 = usize::from(
            position.1 > carrier_occurrence
                || (position.1 == carrier_occurrence && index > carrier_index),
        );
    }
    if ppr.change.is_some() && position.0 >= PPR_CHANGE_SLOT {
        (PPR_CHANGE_SLOT, 0)
    } else {
        position
    }
}

fn ppr_slot_for_name(local: &[u8]) -> u8 {
    match local {
        b"pStyle" => PPR_STYLE_SLOT,
        b"keepNext" => PPR_KEEP_NEXT_SLOT,
        b"keepLines" => PPR_KEEP_LINES_SLOT,
        b"pageBreakBefore" => PPR_PAGE_BREAK_SLOT,
        b"framePr" => PPR_FRAME_SLOT,
        b"widowControl" => PPR_WIDOW_SLOT,
        b"numPr" => PPR_NUM_SLOT,
        b"suppressLineNumbers" => PPR_SUPPRESS_LINE_NUMBERS_SLOT,
        b"pBdr" => PPR_BORDER_SLOT,
        b"shd" => PPR_SHADING_SLOT,
        b"tabs" => PPR_TABS_SLOT,
        b"suppressAutoHyphens" => PPR_SUPPRESS_HYPHENS_SLOT,
        b"kinsoku" => PPR_KINSOKU_SLOT,
        b"wordWrap" => PPR_WORD_WRAP_SLOT,
        b"overflowPunct" => PPR_OVERFLOW_PUNCT_SLOT,
        b"topLinePunct" => PPR_TOP_LINE_PUNCT_SLOT,
        b"autoSpaceDE" => PPR_AUTO_SPACE_DE_SLOT,
        b"autoSpaceDN" => PPR_AUTO_SPACE_DN_SLOT,
        b"bidi" => PPR_BIDI_SLOT,
        b"adjustRightInd" => PPR_ADJUST_RIGHT_IND_SLOT,
        b"snapToGrid" => PPR_SNAP_TO_GRID_SLOT,
        b"spacing" => PPR_SPACING_SLOT,
        b"ind" => PPR_INDENT_SLOT,
        b"contextualSpacing" => PPR_CONTEXTUAL_SPACING_SLOT,
        b"mirrorIndents" => PPR_MIRROR_INDENTS_SLOT,
        b"suppressOverlap" => PPR_SUPPRESS_OVERLAP_SLOT,
        b"jc" => PPR_JUSTIFICATION_SLOT,
        b"textDirection" => PPR_TEXT_DIRECTION_SLOT,
        b"textAlignment" => PPR_TEXT_ALIGNMENT_SLOT,
        b"textboxTightWrap" => PPR_TEXTBOX_TIGHT_WRAP_SLOT,
        b"outlineLvl" => PPR_OUTLINE_SLOT,
        b"divId" => PPR_DIV_ID_SLOT,
        b"cnfStyle" => PPR_CNF_STYLE_SLOT,
        b"rPr" => PPR_RUN_PROPERTIES_SLOT,
        b"sectPr" => PPR_SECTION_SLOT,
        b"pPrChange" => PPR_CHANGE_SLOT,
        _ => PPR_END_SLOT,
    }
}

/// Validate known leaf attributes only for checked owner replacement.
/// Ordinary source parsing retains its permissive preservation contract.
pub(crate) fn validate_checked_property_child(
    element: &BytesStart<'_>,
    prefixes: &[String],
) -> Result<()> {
    let local = element.local_name();
    let name = local.as_ref();
    let value = get_word_val_attr(element, prefixes)?;
    if matches!(
        name,
        b"keepNext"
            | b"keepLines"
            | b"pageBreakBefore"
            | b"widowControl"
            | b"suppressLineNumbers"
            | b"suppressAutoHyphens"
            | b"kinsoku"
            | b"wordWrap"
            | b"overflowPunct"
            | b"topLinePunct"
            | b"autoSpaceDE"
            | b"autoSpaceDN"
            | b"bidi"
            | b"adjustRightInd"
            | b"snapToGrid"
            | b"contextualSpacing"
            | b"mirrorIndents"
            | b"suppressOverlap"
    ) {
        if value
            .as_deref()
            .is_some_and(|value| !matches!(value, "true" | "false" | "on" | "off" | "1" | "0"))
        {
            return Err(crate::error::OxmlError::InvalidValue(
                "element XML paragraph toggle has an invalid Word boolean".into(),
            ));
        }
    } else if matches!(
        name,
        b"pStyle"
            | b"jc"
            | b"outlineLvl"
            | b"divId"
            | b"cnfStyle"
            | b"textDirection"
            | b"textAlignment"
            | b"textboxTightWrap"
    ) {
        let value = value.as_ref().ok_or_else(|| {
            crate::error::OxmlError::InvalidValue(format!(
                "element XML {} requires w:val",
                String::from_utf8_lossy(name)
            ))
        })?;
        let valid = match name {
            b"jc" => ST_Jc::from_str(value).is_ok(),
            b"outlineLvl" | b"divId" => value.parse::<u32>().is_ok(),
            b"cnfStyle" => {
                value.len() == 12 && value.bytes().all(|byte| matches!(byte, b'0' | b'1'))
            }
            b"textDirection" => matches!(
                value.as_str(),
                "lrTb" | "tbRl" | "btLr" | "lrTbV" | "tbRlV" | "tbLrV"
            ),
            b"textAlignment" => matches!(
                value.as_str(),
                "top" | "center" | "baseline" | "bottom" | "auto"
            ),
            b"textboxTightWrap" => matches!(
                value.as_str(),
                "none" | "allLines" | "firstAndLastLine" | "firstLineOnly" | "lastLineOnly"
            ),
            _ => !value.is_empty(),
        };
        if !valid {
            return Err(crate::error::OxmlError::InvalidValue(format!(
                "element XML {} has an invalid w:val",
                String::from_utf8_lossy(name)
            )));
        }
    }
    if name == b"spacing" {
        for attribute in element.attributes() {
            let attribute = attribute?;
            let key = attribute.key.as_ref();
            let value = attribute.decoded_and_normalized_value(
                quick_xml::XmlVersion::Implicit1_0,
                element.decoder(),
            )?;
            let valid = if is_word_attribute(key, b"lineRule", prefixes) {
                matches!(value.as_ref(), "auto" | "exact" | "atLeast")
            } else if is_word_attribute(key, b"beforeAutospacing", prefixes)
                || is_word_attribute(key, b"afterAutospacing", prefixes)
            {
                crate::numbering::parse_on_off_token(value.as_ref()).is_some()
            } else {
                true
            };
            if !valid {
                return Err(crate::error::OxmlError::InvalidValue(
                    "element XML spacing has an invalid modeled attribute".into(),
                ));
            }
        }
    }
    if matches!(name, b"ilvl" | b"numId") {
        let value = value.as_ref().ok_or_else(|| {
            crate::error::OxmlError::InvalidValue(
                "element XML numbering property requires w:val".into(),
            )
        })?;
        let number = value.parse::<u32>().map_err(|_| {
            crate::error::OxmlError::InvalidValue(
                "element XML numbering property has an invalid integer".into(),
            )
        })?;
        if name == b"ilvl" && number > 8 {
            return Err(crate::error::OxmlError::InvalidValue(
                "element XML numbering level above eight is unsupported".into(),
            ));
        }
    }
    Ok(())
}

pub(crate) fn ppr_schema_slot(name: &[u8], word_prefixes: &[String]) -> Option<u8> {
    let local = name.rsplit(|byte| *byte == b':').next().unwrap_or(name);
    let slot = ppr_slot_for_name(local);
    (slot != PPR_END_SLOT && is_word_element(name, local, word_prefixes)).then_some(slot)
}

fn ppr_modeled_slot(name: &[u8], word_prefixes: &[String]) -> Option<u8> {
    let local = name.rsplit(|byte| *byte == b':').next().unwrap_or(name);
    if !is_word_element(name, local, word_prefixes) {
        return None;
    }
    matches!(
        local,
        b"pStyle"
            | b"keepNext"
            | b"keepLines"
            | b"pageBreakBefore"
            | b"framePr"
            | b"widowControl"
            | b"numPr"
            | b"suppressLineNumbers"
            | b"pBdr"
            | b"shd"
            | b"tabs"
            | b"suppressAutoHyphens"
            | b"kinsoku"
            | b"wordWrap"
            | b"overflowPunct"
            | b"topLinePunct"
            | b"autoSpaceDE"
            | b"autoSpaceDN"
            | b"snapToGrid"
            | b"bidi"
            | b"adjustRightInd"
            | b"spacing"
            | b"ind"
            | b"contextualSpacing"
            | b"mirrorIndents"
            | b"suppressOverlap"
            | b"jc"
            | b"textDirection"
            | b"textAlignment"
            | b"textboxTightWrap"
            | b"outlineLvl"
            | b"divId"
            | b"cnfStyle"
            | b"rPr"
            | b"sectPr"
            | b"pPrChange"
    )
    .then(|| ppr_slot_for_name(local))
}

/// The `w:pPr` toggles that retain their source element as an attribute
/// carrier, so an unowned attribute survives being modeled.
const PPR_MODELED_TOGGLES: [(&[u8], u8); 13] = [
    (b"kinsoku", PPR_KINSOKU_SLOT),
    (b"wordWrap", PPR_WORD_WRAP_SLOT),
    (b"overflowPunct", PPR_OVERFLOW_PUNCT_SLOT),
    (b"topLinePunct", PPR_TOP_LINE_PUNCT_SLOT),
    (b"autoSpaceDE", PPR_AUTO_SPACE_DE_SLOT),
    (b"autoSpaceDN", PPR_AUTO_SPACE_DN_SLOT),
    (b"snapToGrid", PPR_SNAP_TO_GRID_SLOT),
    (b"bidi", PPR_BIDI_SLOT),
    (b"suppressLineNumbers", PPR_SUPPRESS_LINE_NUMBERS_SLOT),
    (b"adjustRightInd", PPR_ADJUST_RIGHT_IND_SLOT),
    (b"contextualSpacing", PPR_CONTEXTUAL_SPACING_SLOT),
    (b"mirrorIndents", PPR_MIRROR_INDENTS_SLOT),
    (b"suppressOverlap", PPR_SUPPRESS_OVERLAP_SLOT),
];

/// The schema slot of a modeled `w:pPr` toggle, or `None` for any other
/// element name.
fn ppr_toggle_slot(name: &[u8], word_prefixes: &[String]) -> Option<u8> {
    let local = name.rsplit(|byte| *byte == b':').next().unwrap_or(name);
    if !is_word_element(name, local, word_prefixes) {
        return None;
    }
    PPR_MODELED_TOGGLES
        .iter()
        .find(|(candidate, _)| *candidate == local)
        .map(|(_, slot)| *slot)
}

fn ppr_toggle_field_mut(ppr: &mut CT_PPr, slot: u8) -> Option<&mut Option<bool>> {
    match slot {
        PPR_KINSOKU_SLOT => Some(&mut ppr.kinsoku),
        PPR_WORD_WRAP_SLOT => Some(&mut ppr.word_wrap),
        PPR_OVERFLOW_PUNCT_SLOT => Some(&mut ppr.overflow_punct),
        PPR_TOP_LINE_PUNCT_SLOT => Some(&mut ppr.top_line_punct),
        PPR_AUTO_SPACE_DE_SLOT => Some(&mut ppr.auto_space_de),
        PPR_AUTO_SPACE_DN_SLOT => Some(&mut ppr.auto_space_dn),
        PPR_SNAP_TO_GRID_SLOT => Some(&mut ppr.snap_to_grid),
        PPR_BIDI_SLOT => Some(&mut ppr.bidi),
        PPR_SUPPRESS_LINE_NUMBERS_SLOT => Some(&mut ppr.suppress_line_numbers),
        PPR_ADJUST_RIGHT_IND_SLOT => Some(&mut ppr.adjust_right_ind),
        PPR_CONTEXTUAL_SPACING_SLOT => Some(&mut ppr.contextual_spacing),
        PPR_MIRROR_INDENTS_SLOT => Some(&mut ppr.mirror_indents),
        PPR_SUPPRESS_OVERLAP_SLOT => Some(&mut ppr.suppress_overlap),
        _ => None,
    }
}

/// Whether the modeled toggle at `slot` still has a value, which decides
/// whether a retained duplicate carrier replays. A slot that is not a modeled
/// toggle is always present, so every other retained child is unaffected.
fn ppr_modeled_toggle_present(ppr: &CT_PPr, slot: u8) -> bool {
    match slot {
        PPR_JUSTIFICATION_SLOT => ppr.jc.is_some(),
        PPR_KINSOKU_SLOT => ppr.kinsoku.is_some(),
        PPR_WORD_WRAP_SLOT => ppr.word_wrap.is_some(),
        PPR_OVERFLOW_PUNCT_SLOT => ppr.overflow_punct.is_some(),
        PPR_TOP_LINE_PUNCT_SLOT => ppr.top_line_punct.is_some(),
        PPR_AUTO_SPACE_DE_SLOT => ppr.auto_space_de.is_some(),
        PPR_AUTO_SPACE_DN_SLOT => ppr.auto_space_dn.is_some(),
        PPR_SNAP_TO_GRID_SLOT => ppr.snap_to_grid.is_some(),
        PPR_BIDI_SLOT => ppr.bidi.is_some(),
        PPR_SUPPRESS_LINE_NUMBERS_SLOT => ppr.suppress_line_numbers.is_some(),
        PPR_ADJUST_RIGHT_IND_SLOT => ppr.adjust_right_ind.is_some(),
        PPR_CONTEXTUAL_SPACING_SLOT => ppr.contextual_spacing.is_some(),
        PPR_MIRROR_INDENTS_SLOT => ppr.mirror_indents.is_some(),
        PPR_SUPPRESS_OVERLAP_SLOT => ppr.suppress_overlap.is_some(),
        PPR_CNF_STYLE_SLOT => ppr.cnf_style.is_some(),
        _ => true,
    }
}

/// Attribute ownership of the actual paragraph-property reader, not validator admission.
pub(crate) fn source_modeled_attributes(
    parent: &[u8],
    local: &[u8],
) -> Option<&'static [&'static [u8]]> {
    if parent != b"pPr" {
        return None;
    }
    ppr_modeled_slot(local, &[String::new()])?;
    let shared =
        crate::numbering::property_attributes(crate::numbering::PropertyKind::Paragraph, local);
    Some(match local {
        b"framePr" => &[
            b"dropCap",
            b"lines",
            b"w",
            b"h",
            b"vSpace",
            b"hSpace",
            b"wrap",
            b"hAnchor",
            b"vAnchor",
            b"x",
            b"xAlign",
            b"y",
            b"yAlign",
            b"hRule",
            b"anchorLock",
        ],
        b"shd" => crate::properties::source_shading_attributes(),
        b"numPr" | b"pBdr" | b"tabs" | b"rPr" | b"sectPr" | b"pPrChange" => &[],
        _ if !shared.is_empty() => shared,
        // Remaining modeled paragraph leaves are the current scalar/toggle fields.
        _ => &[b"val"],
    })
}

/// Permissive readers can discard unsupported values even for a recognized key.
pub(crate) fn source_value_is_modeled(
    parent: &[u8],
    local: &[u8],
    key: &[u8],
    value: &str,
) -> bool {
    if parent == b"numPr" && key == b"val" && matches!(local, b"ilvl" | b"numId") {
        return value.parse::<u32>().is_ok();
    }
    if parent != b"pPr" {
        return true;
    }
    if key == b"val" {
        if local == b"jc" {
            return ST_Jc::from_str(value).is_ok();
        }
        if local == b"outlineLvl" {
            return value.parse::<u32>().is_ok();
        }
        if ppr_toggle_slot(local, &[String::new()]).is_some()
            || matches!(
                local,
                b"keepNext"
                    | b"keepLines"
                    | b"pageBreakBefore"
                    | b"widowControl"
                    | b"suppressAutoHyphens"
            )
        {
            return crate::numbering::parse_on_off_token(value).is_some();
        }
    }
    if local == b"spacing" && matches!(key, b"beforeAutospacing" | b"afterAutospacing") {
        return crate::numbering::parse_on_off_token(value).is_some();
    }
    true
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::shared::ST_Border;

    fn try_parse_ppr(xml: &str) -> Result<CT_PPr> {
        let full = format!("<w:pPr>{xml}</w:pPr>");
        let mut reader = Reader::from_str(&full);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) if matches_local_name(e.name().as_ref(), b"pPr") => break,
                _ => {}
            }
            buf.clear();
        }
        CT_PPr::from_xml(&mut reader)
    }

    fn parse_ppr(xml: &str) -> CT_PPr {
        try_parse_ppr(xml).unwrap()
    }

    #[test]
    fn protected_justification_equality_uses_only_the_physical_redundant_carrier() {
        let bindings = [
            ("xmlns:w".to_owned(), W_NS.to_owned()),
            ("xmlns:v".to_owned(), "urn:producer".to_owned()),
        ];
        let owner = [
            ("w".to_owned(), W_NS.to_owned()),
            ("v".to_owned(), "urn:producer".to_owned()),
        ];
        let parse = |child: &str| {
            let xml = format!("<w:pPr>{child}</w:pPr>");
            let mut reader = Reader::from_str(&xml);
            assert!(matches!(reader.read_event().unwrap(), Event::Start(_)));
            CT_PPr::from_xml_with_prefixes_and_owner_bindings(
                &mut reader,
                &["w".to_owned()],
                &owner,
            )
            .unwrap()
        };
        let plain_xml = r#"<w:jc w:val="left"/>"#;
        let redundant_xml = r#"<w:jc xmlns:v="urn:producer" w:val="left"/>"#;
        let plain = parse(plain_xml);
        let redundant = parse(redundant_xml);
        let checked = |other: &CT_PPr, xml| {
            plain
                .equal_with_redundant_justification_carrier(
                    other,
                    [(plain_xml, &bindings), (xml, &bindings)],
                )
                .unwrap()
        };
        assert_ne!(plain, redundant);
        assert!(checked(&redundant, redundant_xml));
        assert_eq!(
            redundant.revision_xml[0],
            format!(r#"<w:jc xmlns:v="urn:producer" w:val="left" xmlns:w="{W_NS}"/>"#).as_bytes()
        );
        let shadowed = r#"<w:jc xmlns:v="urn:changed" w:val="left"/>"#;
        let foreign = r#"<w:jc xmlns:v="urn:producer" w:val="left" v:note="left"/>"#;
        assert!(!checked(&parse(shadowed), shadowed));
        assert!(!checked(&parse(foreign), foreign));
        assert!(!checked(&redundant, plain_xml));
    }

    #[test]
    fn protected_mark_bold_equality_preserves_every_other_carrier_byte() {
        let bindings = [
            ("xmlns:w".to_owned(), W_NS.to_owned()),
            ("xmlns:v".to_owned(), "urn:producer".to_owned()),
        ];
        let owner = [
            ("w".to_owned(), W_NS.to_owned()),
            ("v".to_owned(), "urn:producer".to_owned()),
        ];
        let parse = |bold: &str| {
            let xml = format!("<w:pPr><w:rPr>{bold}</w:rPr></w:pPr>");
            let mut reader = Reader::from_str(&xml);
            assert!(matches!(reader.read_event().unwrap(), Event::Start(_)));
            CT_PPr::from_xml_with_prefixes_and_owner_bindings(
                &mut reader,
                &["w".to_owned()],
                &owner,
            )
            .unwrap()
        };
        let explicit = r#"<w:b w:val="true" w:unknown="word" v:note="producer"/>"#;
        let implicit = r#"<w:b w:unknown="word" v:note="producer"/>"#;
        let left = parse(explicit);
        let right = parse(implicit);
        assert_ne!(left, right);
        let checked = |right: &CT_PPr, xml| {
            left.protected_bold_spelling_equality(right, [(explicit, &bindings), (xml, &bindings)])
                .unwrap()
                .is_some()
        };
        assert!(checked(&right, implicit));
        assert!(!checked(&right, explicit));
        for changed in [
            r#"<w:b w:unknown="changed" v:note="producer"/>"#,
            r#"<w:b w:unknown="word" v:note="changed"/>"#,
            r#"<w:b w:val="false" w:unknown="word" v:note="producer"/>"#,
        ] {
            assert!(!checked(&parse(changed), changed));
        }
        assert_ne!(left, right);
    }

    #[test]
    fn cnf_style_scalar_carrier_writer_modes() {
        use crate::text::XmlWriteRole;
        const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let mut root = BytesStart::new("w:document");
        root.push_attribute(("xmlns:w", W));
        let _scope = crate::text::emitted_binding_scope(&root, false, false).unwrap();
        let sources = [
            r#"<w:cnfStyle w:val='100000000001' xmlns:x='urn:producer' x:keep='a&#38;b'/>"#,
            r#"<q:cnfStyle xmlns:q='http://schemas.openxmlformats.org/wordprocessingml/2006/main' q:val='100000000001' xmlns:x='urn:producer' x:keep='a&#38;b'/>"#,
        ];
        for source in sources {
            for role in [XmlWriteRole::Publication, XmlWriteRole::Source] {
                for value in ["100000000001", "010000001000"] {
                    let mut ppr = parse_ppr(source);
                    assert_eq!(ppr.cnf_style.as_deref(), Some("100000000001"));
                    ppr.cnf_style = Some(value.to_owned());
                    let mut writer = Writer::new(Vec::new());
                    ppr.write_xml_role(&mut writer, role, Some(&[("w", W)]))
                        .unwrap();
                    let bytes = writer.into_inner();
                    let text = std::str::from_utf8(&bytes).unwrap();
                    let mut reader = Reader::from_reader(bytes.as_slice());
                    assert!(matches!(reader.read_event().unwrap(), Event::Start(_)));
                    let reopened = CT_PPr::from_xml(&mut reader).unwrap();
                    assert_eq!(reopened.cnf_style.as_deref(), Some(value), "{text}");
                    assert!(text.contains("x:keep='a&#38;b'"), "{text}");
                    assert!(text.contains("xmlns:x='urn:producer'"), "{text}");
                    assert_eq!(text.matches("cnfStyle").count(), 1, "{text}");
                }
            }
        }
    }

    #[test]
    fn cnf_style_scalar_set_and_clear_keep_nonowned_payload() {
        use crate::text::XmlWriteRole;
        const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let mut root = BytesStart::new("w:document");
        root.push_attribute(("xmlns:w", W));
        let _scope = crate::text::emitted_binding_scope(&root, false, false).unwrap();
        let source = concat!(
            "<w:cnfStyle w:val='100000000000' xmlns:x='urn:producer' x:first='kept'/>",
            "<w:cnfStyle w:val='000000000001' xmlns:x='urn:producer' x:last='kept'/>",
        );
        for role in [XmlWriteRole::Publication, XmlWriteRole::Source] {
            let mut ppr = parse_ppr(source);
            assert_eq!(ppr.cnf_style.as_deref(), Some("000000000001"));
            ppr.cnf_style = None;
            let mut writer = Writer::new(Vec::new());
            ppr.write_xml_role(&mut writer, role, Some(&[("w", W)]))
                .unwrap();
            let bytes = writer.into_inner();
            let text = std::str::from_utf8(&bytes).unwrap();
            assert!(text.contains("x:first='kept'"), "{text}");
            assert!(text.contains("x:last='kept'"), "{text}");
            assert_eq!(text.matches("cnfStyle").count(), 2, "{text}");
            let mut reader = Reader::from_reader(bytes.as_slice());
            assert!(matches!(reader.read_event().unwrap(), Event::Start(_)));
            let reopened = CT_PPr::from_xml(&mut reader).unwrap();
            assert_eq!(reopened.cnf_style, None, "{text}");
        }
    }

    #[test]
    fn cnf_style_scalar_splice_keeps_actual_quota_and_namespace_refusal() {
        use crate::text::{Field, PropertyReplayContext, WordOperationWork, XmlWriteRole};
        const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let ppr =
            parse_ppr("<w:cnfStyle w:val='100000000001' xmlns:x='urn:producer' x:keep='a&#38;b'/>");
        let index = ppr.modeled_source_index(PPR_CNF_STYLE_SLOT).unwrap();
        let raw = &ppr.revision_xml[index];
        let field = Field::new("PAGE", "1");
        let work = WordOperationWork::model_fields(vec![&field]).unwrap();
        let emission = work.field_xml_emission();
        let bindings = [("w", W)];
        let context = PropertyReplayContext {
            capture: None,
            role: XmlWriteRole::Source,
            original: Some(&bindings),
            foreign_word_namespace: None,
            emission: Some(&emission),
        };
        let mut output = Writer::new(Vec::new());
        let oversized = "&".repeat(100_000);
        assert!(
            write_cnf_style_source(
                &mut output,
                raw,
                Some(&oversized),
                &context,
                crate::styles::StylesLayerFamily::Paragraph,
                false
            )
            .is_err()
        );
        assert!(output.into_inner().is_empty());
        assert!(work.resource_refused());

        let mut destination = BytesStart::new("w:document");
        destination.push_attribute(("xmlns:w", W));
        destination.push_attribute(("xmlns:x", "urn:changed"));
        let _scope = crate::text::emitted_binding_scope(&destination, false, false).unwrap();
        // The actual retained carrier declares x locally, so it overrides the
        // changed outer binding and remains a genuine successful partner.
        let context = PropertyReplayContext {
            capture: None,
            role: XmlWriteRole::Publication,
            original: Some(&bindings),
            foreign_word_namespace: None,
            emission: None,
        };
        let mut output = Writer::new(Vec::new());
        write_cnf_style_source(
            &mut output,
            raw,
            None,
            &context,
            crate::styles::StylesLayerFamily::Paragraph,
            false,
        )
        .unwrap();
        let output = output.into_inner();
        assert!(
            std::str::from_utf8(&output)
                .unwrap()
                .contains("x:keep='a&#38;b'")
        );
        // Remove only the test's local closure, then give the real original
        // frame its binding. Scoped publication must refuse foreign replay.
        let external = std::str::from_utf8(raw)
            .unwrap()
            .replace(" xmlns:x='urn:producer'", "");
        let original = [("w", W), ("x", "urn:producer")];
        let context = PropertyReplayContext {
            original: Some(&original),
            ..context
        };
        let mut refused = Writer::new(Vec::new());
        assert!(
            write_cnf_style_source(
                &mut refused,
                external.as_bytes(),
                None,
                &context,
                crate::styles::StylesLayerFamily::Paragraph,
                false
            )
            .is_err()
        );
        assert!(refused.into_inner().is_empty());
    }

    #[test]
    fn cnf_style_scalar_styles_observer_preserves_some_and_clear() {
        use crate::styles::CT_Styles;
        const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let xml = format!(
            "<w:styles xmlns:w='{W}'><w:style w:type='paragraph' w:styleId='Selector'><w:pPr><w:cnfStyle w:val='100000000001' xmlns:x='urn:producer' x:keep='a&#38;b'/></w:pPr></w:style></w:styles>"
        );
        for value in [Some("100000000001"), Some("010000001000"), None] {
            let mut model = CT_Styles::from_xml(xml.as_bytes()).unwrap();
            model.styles[0].ppr.as_mut().unwrap().cnf_style = value.map(str::to_owned);
            let plan = model.full_publication_plan().unwrap();
            let output = plan.conservative_xml();
            let text = std::str::from_utf8(output).unwrap().to_owned();
            assert!(text.contains("x:keep='a&#38;b'"), "{text}");
            assert_eq!(text.matches("cnfStyle").count(), 1, "{text}");
            if value.is_none() {
                assert!(!text.contains("w:val="), "{text}");
            }
            let reopened = CT_Styles::from_xml(output).unwrap();
            assert_eq!(
                reopened.styles[0]
                    .ppr
                    .as_ref()
                    .unwrap()
                    .cnf_style
                    .as_deref(),
                value
            );
            // The real observer's namespace qualification may conservatively
            // decline a cleared raw carrier. Its output remains the writer's
            // actual bytes, not a fabricated generated None assignment.
            let (selected, _qualification) = plan.into_namespace_plan(None);
            assert_eq!(selected, text.as_bytes());
        }
    }

    #[test]
    fn cnf_style_scalar_branch_does_not_change_toggle_neighbors() {
        let ppr = parse_ppr(concat!(
            "<w:keepNext w:val='0' xmlns:x='urn:producer' x:keep='yes'/>",
            "<w:jc w:val='center'/>",
            "<w:cnfStyle w:val='100000000001'/>",
        ));
        let mut writer = Writer::new(Vec::new());
        ppr.to_xml(&mut writer).unwrap();
        let bytes = writer.into_inner();
        let mut reader = Reader::from_reader(bytes.as_slice());
        assert!(matches!(reader.read_event().unwrap(), Event::Start(_)));
        let reopened = CT_PPr::from_xml(&mut reader).unwrap();
        assert_eq!(reopened.keep_next, Some(false));
        assert_eq!(reopened.jc, Some(ST_Jc::Center));
        assert_eq!(reopened.cnf_style.as_deref(), Some("100000000001"));
    }

    #[test]
    fn cnf_style_scalar_payload_keeps_order_and_context() {
        use crate::text::XmlWriteRole;
        const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let mut root = BytesStart::new("w:document");
        root.push_attribute(("xmlns:w", W));
        let _scope = crate::text::emitted_binding_scope(&root, false, false).unwrap();
        let source = concat!(
            "<w:cnfStyle w:firstRow='1'/>",
            "<w:cnfStyle w:val='010000001000' xmlns:x='urn:producer'>",
            "<!--keep--><?keep data?><x:opaque x:keep='a&#38;b'/>",
            "</w:cnfStyle>",
        );
        for role in [XmlWriteRole::Publication, XmlWriteRole::Source] {
            let ppr = parse_ppr(source);
            assert_eq!(ppr.cnf_style, None, "expanded and named-only stay raw");
            let mut writer = Writer::new(Vec::new());
            ppr.write_xml_role(&mut writer, role, Some(&[("w", W)]))
                .unwrap();
            let bytes = writer.into_inner();
            let text = std::str::from_utf8(&bytes).unwrap();
            assert!(text.contains("w:firstRow='1'"), "{text}");
            assert!(
                text.contains("<!--keep--><?keep data?><x:opaque x:keep='a&#38;b'/>"),
                "{text}"
            );
            assert!(
                text.find("w:firstRow").unwrap() < text.find("x:opaque").unwrap(),
                "{text}"
            );
            let mut reader = Reader::from_reader(bytes.as_slice());
            assert!(matches!(reader.read_event().unwrap(), Event::Start(_)));
            let reopened = CT_PPr::from_xml(&mut reader).unwrap();
            assert_eq!(reopened.cnf_style, None, "{text}");
        }
    }

    #[test]
    fn section_relationship_scope_from_paragraph_properties() {
        use crate::styles::CT_Styles;

        const REL: &str =
            "xmlns:rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'";
        let cases = [
            (
                "section_local",
                "",
                "",
                REL,
                "<q:headerReference q:type='default' rel:id='h1'/><q:footerReference q:type='first' rel:id='f1'/>",
                vec![("default", "h1")],
                vec![("first", "f1")],
            ),
            (
                "ancestor_many",
                REL,
                "",
                "",
                "<q:headerReference q:type='even' rel:id='h2'/><q:headerReference q:type='default' rel:id='h1'/><q:headerReference q:type='first' rel:id='h3'/><q:footerReference q:type='first' rel:id='f3'/><q:footerReference q:type='even' rel:id='f2'/><q:footerReference q:type='default' rel:id='f1'/>",
                vec![("even", "h2"), ("default", "h1"), ("first", "h3")],
                vec![("first", "f3"), ("even", "f2"), ("default", "f1")],
            ),
            (
                "ppr_inherited",
                "",
                REL,
                "",
                "<q:headerReference q:type='first' rel:id='h1'/>",
                vec![("first", "h1")],
                vec![],
            ),
            (
                "child_override",
                "xmlns:rel='urn:foreign'",
                "",
                "",
                "<q:headerReference xmlns:rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships' q:type='even' rel:id='h1'/><q:footerReference q:type='default' rel:id='decoy'/>",
                vec![("even", "h1")],
                vec![],
            ),
            (
                "child_shadow_restores",
                REL,
                "",
                "",
                "<q:headerReference xmlns:rel='urn:foreign' q:type='default' rel:id='decoy'/><q:headerReference q:type='first' rel:id='h1'/><q:footerReference q:type='even' rel:id='f1'/>",
                vec![("first", "h1")],
                vec![("even", "f1")],
            ),
            (
                "missing_binding",
                "",
                "",
                "",
                "<q:headerReference q:type='default' r:id='decoy'/>",
                vec![],
                vec![],
            ),
            (
                "foreign_binding",
                "xmlns:r='urn:foreign'",
                "",
                "",
                "<q:headerReference q:type='default' r:id='decoy'/><q:footerReference q:type='first' r:id='decoy'/>",
                vec![],
                vec![],
            ),
            (
                "unqualified_and_default",
                "",
                "",
                "xmlns='http://schemas.openxmlformats.org/officeDocument/2006/relationships'",
                "<q:headerReference q:type='default' id='decoy'/><q:footerReference q:type='even' id='decoy'/>",
                vec![],
                vec![],
            ),
            (
                "foreign_word_elements",
                REL,
                "",
                "",
                "<w:headerReference w:type='default' rel:id='decoy'/><q:headerReference q:type='default' rel:id='h1'/><w:footerReference w:type='even' rel:id='decoy'/>",
                vec![("default", "h1")],
                vec![],
            ),
            ("absent", "", "", "", "", vec![], vec![]),
        ];
        let mut visited = Vec::new();
        let mut epoch_observations = 0;
        let mut strict_refusals = 0;
        for (label, ancestor, ppr_scope, section_scope, children, headers, footers) in cases {
            let root_scope = format!("xmlns:q='{W_NS}' xmlns:w='urn:foreign' {ancestor}");
            let section_xml = format!("<q:sectPr {section_scope}>{children}</q:sectPr>");
            for placement in ["defaults", "style", "document", "direct", "body"] {
                let mut section = match placement {
                    "defaults" | "style" => {
                        // Named Style admits canonical w/r at its boundary.
                        // Restore the original effective section scope below it.
                        let style_scope = root_scope
                            .replace("xmlns:w='urn:foreign'", &format!("xmlns:w='{W_NS}'"))
                            .replace("xmlns:r='urn:foreign'", "");
                        let foreign_r = if ancestor == "xmlns:r='urn:foreign'" {
                            ancestor
                        } else {
                            ""
                        };
                        let ppr = if placement == "defaults" {
                            format!("<q:pPr {ppr_scope}>{section_xml}</q:pPr>")
                        } else {
                            format!(
                                "<q:pPr xmlns:w='urn:foreign' {foreign_r} {ppr_scope}>{section_xml}</q:pPr>"
                            )
                        };
                        let (container_scope, content) = if placement == "defaults" {
                            (
                                &root_scope,
                                format!(
                                    "<q:docDefaults><q:pPrDefault>{ppr}</q:pPrDefault></q:docDefaults>"
                                ),
                            )
                        } else {
                            (
                                &style_scope,
                                format!(
                                    "<q:style q:type='paragraph' q:styleId='Scope'>{ppr}</q:style>"
                                ),
                            )
                        };
                        let styles = CT_Styles::from_xml(
                            format!("<q:styles {container_scope}>{content}</q:styles>").as_bytes(),
                        )
                        .unwrap();
                        if placement == "defaults" {
                            styles.doc_defaults.unwrap().ppr.unwrap().sect_pr.unwrap()
                        } else {
                            styles
                                .styles
                                .into_iter()
                                .find(|style| style.style_id == "Scope")
                                .unwrap()
                                .ppr
                                .unwrap()
                                .sect_pr
                                .unwrap()
                        }
                    }
                    "document" | "body" => {
                        let content = if placement == "document" {
                            format!("<q:p><q:pPr {ppr_scope}>{section_xml}</q:pPr></q:p>")
                        } else {
                            format!("<q:sectPr {ppr_scope} {section_scope}>{children}</q:sectPr>")
                        };
                        let document = crate::document::CT_Document::from_xml(
                            format!(
                                "<q:document {root_scope}><q:body>{content}</q:body></q:document>"
                            )
                            .as_bytes(),
                        )
                        .unwrap();
                        if placement == "document" {
                            document
                                .body
                                .content
                                .iter()
                                .find_map(|item| match item.as_ref() {
                                    crate::document::BodyContent::Paragraph(paragraph) => paragraph
                                        .properties
                                        .as_ref()
                                        .and_then(|ppr| ppr.sect_pr.clone()),
                                    _ => None,
                                })
                                .unwrap()
                        } else {
                            document.body.sect_pr.unwrap()
                        }
                    }
                    _ => {
                        let fragment = format!(
                            "<q:sectPr {root_scope} {ppr_scope} {section_scope}>{children}</q:sectPr>"
                        );
                        let parsed = CT_SectPr::from_xml_fragment_checked(fragment.as_bytes());
                        let expected_error = match label {
                            "missing_binding" => Some(
                                r#"element XML: InvalidNamespace("unbound namespace prefix r")"#,
                            ),
                            "child_override"
                            | "child_shadow_restores"
                            | "foreign_binding"
                            | "unqualified_and_default" => Some(
                                "element XML section reference has unsupported or invalid owner attributes",
                            ),
                            _ => None,
                        };
                        if let Some(expected_error) = expected_error {
                            let error = parsed.expect_err(&format!(
                                "{label}/{placement}: strict refusal required, fragment={fragment}"
                            ));
                            assert!(
                                matches!(error, crate::OxmlError::InvalidValue(ref message) if message == expected_error),
                                "{label}/{placement}: {error}, fragment={fragment}"
                            );
                            strict_refusals += 1;
                            epoch_observations += 1;
                            visited.push(format!("{label}/{placement}"));
                            continue;
                        }
                        parsed.unwrap_or_else(|error| {
                            panic!("{label}/{placement}: {error}, fragment={fragment}")
                        })
                    }
                };
                for epoch in ["imported", "ordinary_reopen"] {
                    assert_eq!(
                        section
                            .header_refs
                            .iter()
                            .map(|reference| (
                                reference.hdr_ftr_type.to_str(),
                                reference.rel_id.as_str()
                            ))
                            .collect::<Vec<_>>(),
                        headers,
                        "{label}/{placement}/{epoch} headers"
                    );
                    assert_eq!(
                        section
                            .footer_refs
                            .iter()
                            .map(|reference| (
                                reference.hdr_ftr_type.to_str(),
                                reference.rel_id.as_str()
                            ))
                            .collect::<Vec<_>>(),
                        footers,
                        "{label}/{placement}/{epoch} footers"
                    );
                    epoch_observations += 1;
                    if epoch == "imported" {
                        let mut writer = Writer::new(Vec::new());
                        section.to_xml(&mut writer).unwrap();
                        let output_scope = root_scope
                            .replace("xmlns:w='urn:foreign'", &format!("xmlns:w='{W_NS}'"))
                            .replace("xmlns:r='urn:foreign'", "");
                        let output = format!(
                            "<q:document {output_scope} xmlns:r='{}'><q:body>{}</q:body></q:document>",
                            crate::namespace::R_NS,
                            String::from_utf8(writer.into_inner()).unwrap()
                        );
                        section = crate::document::CT_Document::from_xml(output.as_bytes())
                            .unwrap()
                            .body
                            .sect_pr
                            .unwrap();
                    }
                }
                visited.push(format!("{label}/{placement}"));
            }
        }
        assert_eq!(visited.len(), 50);
        assert_eq!(epoch_observations, 95);
        assert_eq!(strict_refusals, 5);
        let mut admission_controls = 0;
        for (prefix, root_scope) in [
            ("w", format!("xmlns:q='{W_NS}' xmlns:w='urn:foreign'")),
            (
                "r",
                format!("xmlns:q='{W_NS}' xmlns:w='{W_NS}' xmlns:r='urn:foreign'"),
            ),
        ] {
            let source = format!(
                "<q:styles {root_scope}><q:style q:type='paragraph' q:styleId='Scope'><q:pPr><q:sectPr xmlns:rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'><q:headerReference q:type='default' rel:id='h1'/><q:footerReference q:type='first' rel:id='f1'/></q:sectPr></q:pPr></q:style></q:styles>"
            );
            let error = CT_Styles::from_xml(source.as_bytes()).unwrap_err();
            assert!(
                matches!(error, crate::OxmlError::InvalidValue(ref message) if message == &format!("xmlns:{prefix} conflicts with the fixed style writer namespace")),
                "{prefix}: {error}"
            );
            admission_controls += 1;
        }
        assert_eq!(admission_controls, 2);
        println!(
            "F399_SCOPE cases=10 consumers=5 logical_cells=50 typed_cells=45 strict_refusals=5 reference_observations=95 admission_controls=2 import_inputs=52 extracted_section_reopens=45"
        );
    }

    #[test]
    fn section_relationship_scope_preserves_opaque_bytes_and_reader_errors() {
        let opaque = "<x:opaque x:flag='raw&#x20;value'><x:child/></x:opaque>";
        let change = "<q:sectPrChange q:id='5' q:author='A'><q:sectPr><q:pgSz q:w='12000'/></q:sectPr></q:sectPrChange>";
        let closed_change = format!(
            "<q:sectPrChange q:id='5' q:author='A' xmlns:q=\"{W_NS}\"><q:sectPr><q:pgSz q:w='12000'/></q:sectPr></q:sectPrChange>"
        );
        let section = format!(
            "<q:sectPr xmlns:rel='http://schemas.openxmlformats.org/officeDocument/2006/relation&#115;hips' xmlns:x='urn:opaque' x:flag='a&amp;b'><q:headerReference q:type='first' rel:id='h1'/><q:footerReference q:type='even' rel:id='f1'/>{opaque}{change}</q:sectPr>"
        );
        let source = format!(
            "<q:document xmlns:q='{W_NS}'><q:body><q:p><q:pPr>{section}</q:pPr></q:p><q:sectPr/></q:body></q:document>"
        );
        let mut document = crate::document::CT_Document::from_xml(source.as_bytes()).unwrap();
        for epoch in ["imported", "ordinary_reopen"] {
            let section = document
                .body
                .content
                .iter()
                .find_map(|item| match item.as_ref() {
                    crate::document::BodyContent::Paragraph(paragraph) => paragraph
                        .properties
                        .as_ref()
                        .and_then(|ppr| ppr.sect_pr.as_ref()),
                    _ => None,
                })
                .unwrap();
            assert_eq!(section.header_refs.len(), 1, "{epoch}");
            assert_eq!(section.header_refs[0].rel_id, "h1", "{epoch}");
            assert_eq!(section.footer_refs.len(), 1, "{epoch}");
            assert_eq!(section.footer_refs[0].rel_id, "f1", "{epoch}");
            let output = document.to_xml().unwrap();
            let text = std::str::from_utf8(&output).unwrap();
            assert!(text.contains(opaque), "{epoch}: {text}");
            assert!(text.contains(change), "{epoch}: {text}");
            assert!(!text.contains(&closed_change), "{epoch}: {text}");
            assert!(text.contains("a&amp;b"), "{epoch}: {text}");
            const RELATIONSHIPS: &[u8] =
                b"http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            let mut published = quick_xml::NsReader::from_reader(output.as_slice());
            let mut references = Vec::new();
            loop {
                let (namespace, event) = published.read_resolved_event().unwrap();
                match event {
                    Event::Start(element) | Event::Empty(element) => {
                        if !matches!(namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == W_NS.as_bytes())
                        {
                            continue;
                        }
                        let name = match element.local_name().as_ref() {
                            b"headerReference" => "headerReference",
                            b"footerReference" => "footerReference",
                            _ => continue,
                        };
                        let mut reference_type = None;
                        let mut id = None;
                        for attribute in element.attributes() {
                            let attribute = attribute.unwrap();
                            let (namespace, local) =
                                published.resolver().resolve_attribute(attribute.key);
                            if matches!(&namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == W_NS.as_bytes())
                                && local.as_ref() == b"type"
                            {
                                reference_type = Some(
                                    attribute
                                        .decoded_and_normalized_value(
                                            XmlVersion::Implicit1_0,
                                            element.decoder(),
                                        )
                                        .unwrap()
                                        .into_owned(),
                                );
                            }
                            if matches!(&namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == RELATIONSHIPS)
                                && local.as_ref() == b"id"
                            {
                                id = Some(
                                    attribute
                                        .decoded_and_normalized_value(
                                            XmlVersion::Implicit1_0,
                                            element.decoder(),
                                        )
                                        .unwrap()
                                        .into_owned(),
                                );
                            }
                        }
                        references.push((name, reference_type, id));
                    }
                    Event::Eof => break,
                    _ => {}
                }
            }
            assert_eq!(
                references,
                [
                    (
                        "headerReference",
                        Some("first".to_owned()),
                        Some("h1".to_owned())
                    ),
                    (
                        "footerReference",
                        Some("even".to_owned()),
                        Some("f1".to_owned())
                    ),
                ],
                "{epoch}: actual published relationship authority"
            );
            document = crate::document::CT_Document::from_xml(&output).unwrap();
        }
        for (label, declarations, children) in [
            (
                "declaration_before_numeric",
                "xmlns:rel='&missing;'",
                "<q:pgSz q:w='not-a-number'/>",
            ),
            (
                "duplicate_declaration",
                "xmlns:rel='urn:a' xmlns:rel='urn:b'",
                "",
            ),
            (
                "numeric",
                "xmlns:rel='urn:foreign'",
                "<q:pgSz q:w='not-a-number'/>",
            ),
        ] {
            let fragment =
                format!("<q:sectPr xmlns:q='{W_NS}' {declarations}>{children}</q:sectPr>");
            let direct = CT_SectPr::from_xml_fragment_checked(fragment.as_bytes()).unwrap_err();
            let source = format!(
                "<q:document xmlns:q='{W_NS}'><q:body><q:p><q:pPr>{fragment}</q:pPr></q:p></q:body></q:document>"
            );
            let paragraph = crate::document::CT_Document::from_xml(source.as_bytes()).unwrap_err();
            if label == "numeric" {
                assert!(
                    matches!(direct, crate::OxmlError::InvalidValue(ref message) if message == "element XML section property has an invalid modeled value"),
                    "{label}: checked {direct}"
                );
                assert!(
                    matches!(paragraph, crate::OxmlError::InvalidValue(ref message) if message == r#"q:pgSz/@q:w "not-a-number" is not an integer measurement"#),
                    "{label}: ordinary {paragraph}"
                );
            } else {
                assert_eq!(
                    paragraph.to_string(),
                    direct.to_string(),
                    "{label}: first reader error"
                );
            }
        }
        println!(
            "F399_PRESERVATION epochs=2 opaque=true change=true raw_attributes=true error_controls=3"
        );
    }

    #[test]
    fn fx200_tabs_exact_alignment_leader_vocabulary_survives_two_round_trips() {
        let alignments = [
            "left", "center", "right", "decimal", "bar", "clear", "num", "list", "start", "end",
        ];
        let leaders = ["none", "dot", "hyphen", "underscore", "heavy", "middleDot"];
        let xml = format!(
            "<w:tabs>{}</w:tabs>",
            alignments
                .iter()
                .enumerate()
                .map(|(index, alignment)| format!(
                    "<w:tab w:val='{alignment}' w:pos='{}' w:leader='{}'/>",
                    index as i32 * 100,
                    leaders[index % leaders.len()]
                ))
                .collect::<String>()
        );
        let mut ppr = parse_ppr(&xml);
        for _ in 0..2 {
            for (index, expected) in alignments.iter().enumerate() {
                let (alignment, leader) =
                    CT_Tabs::source_tokens(ppr.tab_source().unwrap(), index).unwrap();
                assert_eq!(alignment.to_str(), *expected);
                assert_eq!(leader.unwrap().to_str(), leaders[index % leaders.len()]);
            }
            let mut writer = Writer::new(Vec::new());
            ppr.to_xml(&mut writer).unwrap();
            let raw = writer.into_inner();
            let mut reader = Reader::from_reader(raw.as_slice());
            reader.read_event().unwrap();
            ppr = CT_PPr::from_xml(&mut reader).unwrap();
        }
    }

    #[test]
    fn fx200_tabs_projection_distinguishes_absent_unknown_and_foreign_leaders() {
        let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let raw = format!(
            "<q:tabs xmlns:q='{word}' xmlns:f='urn:foreign'><q:tab q:val='left' q:pos='1'/><q:tab q:val='left' q:pos='1' q:leader='future'/><f:tab q:val='right' q:pos='2'/><q:tab q:val='left' q:pos='3' f:leader='future'/></q:tabs>"
        );
        let parsed = CT_Tabs::from_source_xml(raw.as_bytes()).unwrap();
        assert_eq!(parsed.tabs.len(), 3);
        assert_eq!(CT_Tabs::source_tokens(raw.as_bytes(), 0).unwrap().1, None);
        assert!(CT_Tabs::source_tokens(raw.as_bytes(), 1).is_err());
        assert_eq!(CT_Tabs::source_tokens(raw.as_bytes(), 2).unwrap().1, None);
        let unchanged =
            crate::numbering::merge_tabs_source(raw.as_bytes(), Some(&parsed), None).unwrap();
        assert_eq!(unchanged, raw.as_bytes());
        let duplicate = format!(
            "<q:tabs xmlns:q='{word}' xmlns:a='{word}'><q:tab q:val='left' a:val='right' q:pos='1'/></q:tabs>"
        );
        assert!(CT_Tabs::source_tokens(duplicate.as_bytes(), 0).is_err());
        let rebound = "<q:tabs xmlns:q='urn:foreign'><q:tab q:val='left' q:pos='1'/></q:tabs>";
        assert!(CT_Tabs::from_source_xml(rebound.as_bytes()).is_err());
    }

    #[test]
    fn fx200_overriding_tabs_carries_its_own_source_occurrences() {
        let mut inherited =
            parse_ppr("<w:tabs><w:tab w:val='futureInherited' w:pos='100'/></w:tabs>");
        let overriding = parse_ppr("<w:tabs><w:tab w:val='end' w:pos='200'/></w:tabs>");
        inherited.merge_from(&overriding);
        assert_eq!(
            CT_Tabs::source_tokens(inherited.tab_source().unwrap(), 0)
                .unwrap()
                .0,
            crate::shared::ST_TabJc::End
        );
        let mut writer = Writer::new(Vec::new());
        inherited.to_xml(&mut writer).unwrap();
        let saved = String::from_utf8(writer.into_inner()).unwrap();
        assert!(!saved.contains("futureInherited"));
        assert!(saved.contains("end"));
    }

    #[test]
    fn parse_basic_ppr() {
        let ppr = parse_ppr(r#"<w:pStyle w:val="Heading1"/><w:jc w:val="center"/>"#);
        assert_eq!(ppr.style_id, Some("Heading1".to_string()));
        assert_eq!(ppr.jc, Some(ST_Jc::Center));
    }

    #[test]
    fn paragraph_scalar_decoding_keeps_signed_measurements_and_unsigned_ids_distinct() {
        let signed = parse_ppr(
            r#"<w:spacing w:before="-0.5" w:after="1.5" w:line="2147483647"/><w:ind w:left="-2147483648" w:firstLine="-0.5"/>"#,
        );
        assert_eq!(signed.space_before, Some(Twips(-1)));
        assert_eq!(signed.space_after, Some(Twips(2)));
        assert_eq!(signed.line_spacing, Some(Twips(i32::MAX)));
        assert_eq!(signed.ind_left, Some(Twips(i32::MIN)));
        assert_eq!(signed.ind_first_line, Some(Twips(-1)));
        for child in [
            r#"<w:spacing w:before="2147483647.5"/>"#,
            r#"<w:ind w:left="-2147483648.5"/>"#,
        ] {
            assert!(try_parse_ppr(child).is_err(), "{child}");
        }
        let ids = parse_ppr(r#"<w:divId w:val="4294967295"/><w:outlineLvl w:val="0"/>"#);
        assert_eq!(ids.div_id, Some(u32::MAX));
        assert_eq!(ids.outline_lvl, Some(0));
        for element in ["divId", "outlineLvl"] {
            for value in ["-1", "1.0", "4294967296"] {
                assert!(try_parse_ppr(&format!(r#"<w:{element} w:val="{value}"/>"#)).is_err());
            }
        }
        let missing = parse_ppr(
            r#"<w:spacing w:before="7"/><w:spacing/><w:divId w:val="8"/><w:divId/><w:outlineLvl w:val="9"/><w:outlineLvl/>"#,
        );
        assert_eq!(missing.space_before, Some(Twips(7)));
        assert_eq!(missing.div_id, Some(8));
        assert_eq!(missing.outline_lvl, Some(9));
    }

    #[test]
    fn parse_spacing() {
        let ppr = parse_ppr(r#"<w:spacing w:before="240" w:after="120" w:line="360"/>"#);
        assert_eq!(ppr.space_before, Some(Twips(240)));
        assert_eq!(ppr.space_after, Some(Twips(120)));
        assert_eq!(ppr.line_spacing, Some(Twips(360)));
    }

    #[test]
    fn fractional_line_spacing_rounds_exactly_to_nearest_twip() {
        for (value, expected) in [
            ("257.1432", 257),
            ("320.00879999999995", 320),
            ("342.8616", 343),
            ("+1.5", 2),
            ("-1.5", -2),
            ("0.499999999999999999999999999999999999", 0),
            ("0.500000000000000000000000000000000000", 1),
            ("-0.499999999999999999999999999999999999", 0),
            ("-0.500000000000000000000000000000000000", -1),
            ("2147483646.5", i32::MAX),
            ("-2147483647.5", i32::MIN),
            ("2147483647.0", i32::MAX),
            ("-2147483648.0", i32::MIN),
        ] {
            let ppr = parse_ppr(&format!(r#"<w:spacing w:line="{value}"/>"#));
            assert_eq!(ppr.line_spacing, Some(Twips(expected)), "{value}");
        }
    }

    #[test]
    fn invalid_fractional_line_spacing_remains_rejected() {
        for value in [
            "NaN",
            "inf",
            "-inf",
            "1e3",
            ".5",
            "1.",
            "1.2.3",
            "2147483647.0000000000000000000000000000001",
            "-2147483648.0000000000000000000000000000001",
            "2147483648.0",
            "-2147483649.0",
        ] {
            assert!(
                try_parse_ppr(&format!(r#"<w:spacing w:line="{value}"/>"#)).is_err(),
                "accepted invalid line spacing {value}"
            );
        }
    }

    #[test]
    fn fractional_line_spacing_accepts_aliases_and_writes_canonical_siblings() {
        let xml = r#"<x:pPr xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><x:spacing x:before="120" x:after="240" x:line="342.8616" x:lineRule="auto" x:beforeAutospacing="false" x:afterAutospacing="true"/></x:pPr>"#;
        let ppr = crate::numbering::parse_scoped_ppr(xml.as_bytes(), &["x".to_owned()]).unwrap();
        assert_eq!(ppr.space_before, Some(Twips(120)));
        assert_eq!(ppr.space_after, Some(Twips(240)));
        assert_eq!(ppr.line_spacing, Some(Twips(343)));
        assert_eq!(ppr.line_rule.as_deref(), Some("auto"));
        assert_eq!(ppr.before_autospacing, Some(false));
        assert_eq!(ppr.after_autospacing, Some(true));

        let mut output = Vec::new();
        ppr.to_xml(&mut Writer::new(&mut output)).unwrap();
        assert_eq!(
            String::from_utf8(output).unwrap(),
            r#"<w:pPr><w:spacing w:before="120" w:after="240" w:line="343" w:lineRule="auto" w:beforeAutospacing="0" w:afterAutospacing="1"/></w:pPr>"#
        );
    }

    #[test]
    fn parse_borders() {
        let ppr = parse_ppr(
            r#"<w:pBdr><w:top w:val="single" w:sz="4" w:space="1" w:color="000000"/><w:bottom w:val="double" w:sz="6"/></w:pBdr>"#,
        );
        let borders = ppr.borders.unwrap();
        assert_eq!(borders.top.as_ref().unwrap().val, ST_Border::Single);
        assert_eq!(borders.top.as_ref().unwrap().sz, Some(4));
        assert_eq!(borders.bottom.as_ref().unwrap().val, ST_Border::Double);
        assert!(borders.left.is_none());
    }

    #[test]
    fn parse_tabs() {
        let ppr = parse_ppr(
            r#"<w:tabs><w:tab w:val="left" w:pos="720"/><w:tab w:val="right" w:pos="8640" w:leader="dot"/></w:tabs>"#,
        );
        let tabs = ppr.tabs.unwrap();
        assert_eq!(tabs.tabs.len(), 2);
        assert_eq!(tabs.tabs[0].pos, Twips(720));
        assert_eq!(tabs.tabs[1].leader, Some(crate::shared::ST_TabLeader::Dot));
    }

    #[test]
    fn canonical_ppr_ignores_foreign_same_local_containers() {
        let xml = r#"<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:ext="urn:producer"><w:tabs><ext:tab ext:val="right" ext:pos="100"/><w:tab w:val="left" w:pos="720"/></w:tabs><ext:tabs><ext:tab ext:val="right" ext:pos="99"/></ext:tabs><ext:rPr><ext:b/></ext:rPr></w:pPr>"#;
        let mut reader = Reader::from_str(xml);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(_)) => break,
                Ok(Event::Eof) => panic!("missing pPr start"),
                _ => {}
            }
            buf.clear();
        }
        let ppr = CT_PPr::from_xml(&mut reader).unwrap();
        let tabs = ppr.tabs.unwrap();
        assert_eq!(tabs.tabs.len(), 1);
        assert_eq!(tabs.tabs[0].pos, Twips(720));
        assert_eq!(tabs.tabs[0].source_occurrence, Some(0));
        assert!(ppr.rpr.is_none());
    }

    #[test]
    fn parse_shading() {
        let ppr = parse_ppr(r#"<w:shd w:val="clear" w:fill="FFFF00"/>"#);
        let shd = ppr.shading.unwrap();
        assert_eq!(shd.val, "clear");
        assert_eq!(shd.fill, Some("FFFF00".to_string()));
    }

    fn write_ppr(ppr: &CT_PPr) -> String {
        let mut output = Vec::new();
        ppr.to_xml(&mut Writer::new(&mut output)).unwrap();
        String::from_utf8(output).unwrap()
    }

    fn assert_token_order(output: &str, tokens: &[&str]) {
        let positions = tokens
            .iter()
            .map(|token| {
                output
                    .find(token)
                    .unwrap_or_else(|| panic!("missing {token}: {output}"))
            })
            .collect::<Vec<_>>();
        assert!(
            positions.windows(2).all(|pair| pair[0] < pair[1]),
            "{output}"
        );
    }

    #[test]
    fn frame_properties_round_trip_every_modeled_attribute() {
        let source = concat!(
            r#"<w:framePr xmlns:ext="urn:producer" ext:first="kept" w:dropCap="drop" w:lines="3""#,
            r#" w:w="2880" w:h="1440" w:vSpace="120" w:hSpace="240" w:wrap="around""#,
            r#" w:hAnchor="margin" w:vAnchor="text" w:x="720" w:xAlign="center" w:y="360""#,
            r#" w:yAlign="top" w:hRule="exact" w:anchorLock="1" ext:last="kept"/>"#,
        );
        let ppr = parse_ppr(source);
        let frame = *ppr.frame.clone().expect("a typed w:framePr");
        assert_eq!(frame.drop_cap.as_deref(), Some("drop"));
        assert_eq!(frame.lines, Some(3));
        assert_eq!(frame.w, Some(Twips(2880)));
        assert_eq!(frame.h, Some(Twips(1440)));
        assert_eq!(frame.v_space, Some(Twips(120)));
        assert_eq!(frame.h_space, Some(Twips(240)));
        assert_eq!(frame.wrap.as_deref(), Some("around"));
        assert_eq!(frame.h_anchor.as_deref(), Some("margin"));
        assert_eq!(frame.v_anchor.as_deref(), Some("text"));
        assert_eq!(frame.x, Some(Twips(720)));
        assert_eq!(frame.x_align.as_deref(), Some("center"));
        assert_eq!(frame.y, Some(Twips(360)));
        assert_eq!(frame.y_align.as_deref(), Some("top"));
        assert_eq!(frame.h_rule.as_deref(), Some("exact"));
        assert_eq!(frame.anchor_lock, Some(true));
        assert_eq!(
            frame.extra_attributes,
            vec![
                ("xmlns:ext".to_owned(), "urn:producer".to_owned()),
                ("ext:first".to_owned(), "kept".to_owned()),
                ("ext:last".to_owned(), "kept".to_owned()),
            ]
        );

        let output = write_ppr(&ppr);
        assert_eq!(
            output,
            concat!(
                r#"<w:pPr><w:framePr xmlns:ext="urn:producer" ext:first="kept" ext:last="kept""#,
                r#" w:dropCap="drop" w:lines="3" w:w="2880" w:h="1440" w:vSpace="120""#,
                r#" w:hSpace="240" w:wrap="around" w:hAnchor="margin" w:vAnchor="text""#,
                r#" w:x="720" w:xAlign="center" w:y="360" w:yAlign="top" w:hRule="exact""#,
                r#" w:anchorLock="1"/></w:pPr>"#,
            )
        );

        let reopened = parse_ppr(
            output
                .strip_prefix("<w:pPr>")
                .unwrap()
                .strip_suffix("</w:pPr>")
                .unwrap(),
        );
        assert_eq!(reopened.frame, ppr.frame);
        assert_eq!(write_ppr(&reopened), output);
    }

    #[test]
    fn modeled_paragraph_children_serialize_in_schema_sequence_order() {
        let mut ppr = parse_ppr(
            r#"<w:kinsoku/><w:snapToGrid/><w:cnfStyle w:val="100000000000"/><w:autoSpaceDE/>"#,
        );
        ppr.frame = Some(Box::new(CT_FramePr {
            w: Some(Twips(2880)),
            ..Default::default()
        }));
        ppr.suppress_line_numbers = Some(true);
        ppr.adjust_right_ind = Some(true);
        ppr.contextual_spacing = Some(true);
        ppr.mirror_indents = Some(true);
        ppr.suppress_overlap = Some(true);
        ppr.jc = Some(ST_Jc::Center);
        ppr.text_direction = Some("tbRlV".to_owned());
        ppr.text_alignment = Some("center".to_owned());
        ppr.textbox_tight_wrap = Some("firstAndLastLine".to_owned());
        ppr.outline_lvl = Some(2);
        ppr.div_id = Some(7);

        assert_token_order(
            &write_ppr(&ppr),
            &[
                "<w:framePr",
                "<w:suppressLineNumbers",
                "<w:kinsoku",
                "<w:autoSpaceDE",
                "<w:adjustRightInd",
                "<w:snapToGrid",
                "<w:contextualSpacing",
                "<w:mirrorIndents",
                "<w:suppressOverlap",
                "<w:jc",
                "<w:textDirection",
                "<w:textAlignment",
                "<w:textboxTightWrap",
                "<w:outlineLvl",
                "<w:divId",
                "<w:cnfStyle",
            ],
        );
    }

    #[test]
    fn newly_modeled_paragraph_toggles_replay_their_source_carrier() {
        for (local, slot) in PPR_MODELED_TOGGLES {
            assert_eq!(
                ppr_modeled_slot(local, &[String::new()]),
                Some(slot),
                "a carrier toggle that is not a modeled slot underflows its occurrence"
            );
        }

        for element in [
            "suppressLineNumbers",
            "adjustRightInd",
            "contextualSpacing",
            "mirrorIndents",
            "suppressOverlap",
        ] {
            let ppr = parse_ppr(&format!(
                r#"<w:{element} xmlns:x="urn:producer" x:flag="kept"/>"#
            ));
            let value = match element {
                "suppressLineNumbers" => ppr.suppress_line_numbers,
                "adjustRightInd" => ppr.adjust_right_ind,
                "contextualSpacing" => ppr.contextual_spacing,
                "mirrorIndents" => ppr.mirror_indents,
                _ => ppr.suppress_overlap,
            };
            assert_eq!(value, Some(true), "{element}");

            let output = write_ppr(&ppr);
            assert_eq!(
                output,
                format!(r#"<w:pPr><w:{element} xmlns:x="urn:producer" x:flag="kept"/></w:pPr>"#),
                "{element}"
            );

            let reopened = parse_ppr(
                output
                    .strip_prefix("<w:pPr>")
                    .unwrap()
                    .strip_suffix("</w:pPr>")
                    .unwrap(),
            );
            assert_eq!(write_ppr(&reopened), output, "{element}");
        }
    }

    #[test]
    fn paragraph_property_parsing_accepts_alias_and_foreign_namespaces() {
        let xml = format!(
            concat!(
                r#"<x:pPr xmlns:x="{}" xmlns:ext="urn:producer"><x:framePr x:w="1440"/>"#,
                r#"<x:suppressLineNumbers/><x:contextualSpacing x:val="0"/>"#,
                r#"<x:textDirection x:val="tbRlV"/><x:textAlignment x:val="center"/>"#,
                r#"<x:textboxTightWrap x:val="lastLineOnly"/><x:divId x:val="9"/>"#,
                r#"<ext:contextualSpacing/><ext:textDirection ext:val="lrTb"/></x:pPr>"#,
            ),
            W_NS
        );
        let ppr = crate::numbering::parse_scoped_ppr(xml.as_bytes(), &["x".to_owned()]).unwrap();
        assert_eq!(
            ppr.frame.as_ref().and_then(|frame| frame.w),
            Some(Twips(1440))
        );
        assert_eq!(ppr.suppress_line_numbers, Some(true));
        assert_eq!(ppr.contextual_spacing, Some(false));
        assert_eq!(ppr.text_direction.as_deref(), Some("tbRlV"));
        assert_eq!(ppr.text_alignment.as_deref(), Some("center"));
        assert_eq!(ppr.textbox_tight_wrap.as_deref(), Some("lastLineOnly"));
        assert_eq!(ppr.div_id, Some(9));

        let output = write_ppr(&ppr);
        assert!(
            output.contains(r#"<ext:contextualSpacing xmlns:ext="urn:producer"/>"#),
            "{output}"
        );
        assert!(
            output.contains(r#"<ext:textDirection ext:val="lrTb" xmlns:ext="urn:producer"/>"#),
            "{output}"
        );
        assert!(output.contains(r#"<w:framePr w:w="1440"/>"#), "{output}");
    }

    #[test]
    fn merge_ppr() {
        let mut base = CT_PPr {
            jc: Some(ST_Jc::Left),
            space_after: Some(Twips(200)),
            ..Default::default()
        };
        let override_ppr = CT_PPr {
            jc: Some(ST_Jc::Center),
            space_before: Some(Twips(120)),
            ..Default::default()
        };
        base.merge_from(&override_ppr);
        assert_eq!(base.jc, Some(ST_Jc::Center)); // overridden
        assert_eq!(base.space_after, Some(Twips(200))); // kept
        assert_eq!(base.space_before, Some(Twips(120))); // added
    }

    #[test]
    fn extended_num_pr_payload_survives_value_overlay_and_unlink() {
        let mut ppr = parse_ppr(
            r#"<w:numPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:ext="urn:producer" ext:root="kept"><ext:before/><w:ilvl w:val="2" ext:leaf="level"><ext:level-child/></w:ilvl><ext:between/><w:numId w:val="7" ext:leaf="id"><ext:id-child/></w:numId><ext:after/></w:numPr>"#,
        );
        assert_eq!((ppr.num_id, ppr.num_ilvl), (Some(7), Some(2)));
        ppr.num_id = Some(9);
        ppr.num_ilvl = Some(1);
        let mut output = Vec::new();
        ppr.to_xml(&mut Writer::new(&mut output)).unwrap();
        let output = String::from_utf8(output).unwrap();
        assert_eq!(
            output,
            r#"<w:pPr><w:numPr xmlns:ext="urn:producer" ext:root="kept"><ext:before/><w:ilvl w:val="1" ext:leaf="level"><ext:level-child/></w:ilvl><ext:between/><w:numId w:val="9" ext:leaf="id"><ext:id-child/></w:numId><ext:after/></w:numPr></w:pPr>"#
        );
        for retained in [
            r#"ext:root="kept""#,
            "<ext:before/>",
            r#"ext:leaf="level""#,
            "<ext:level-child/>",
            "<ext:between/>",
            r#"ext:leaf="id""#,
            "<ext:id-child/>",
            "<ext:after/>",
        ] {
            assert!(output.contains(retained), "{output}");
        }
        assert!(output.contains(r#"w:val="1""#), "{output}");
        assert!(output.contains(r#"w:val="9""#), "{output}");
        assert!(output.find("<w:ilvl").unwrap() < output.find("<w:numId").unwrap());

        ppr.num_id = None;
        ppr.num_ilvl = None;
        let mut cleared = Vec::new();
        ppr.to_xml(&mut Writer::new(&mut cleared)).unwrap();
        let cleared = String::from_utf8(cleared).unwrap();
        assert_eq!(
            cleared,
            r#"<w:pPr><w:numPr xmlns:ext="urn:producer" ext:root="kept"><ext:before/><w:ilvl ext:leaf="level"><ext:level-child/></w:ilvl><ext:between/><w:numId ext:leaf="id"><ext:id-child/></w:numId><ext:after/></w:numPr></w:pPr>"#
        );
    }

    #[test]
    fn self_closing_num_pr_root_attributes_retain_inherited_bindings() {
        let raw = br#"<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:ext="urn:a&amp;b"><w:numPr ext:root="kept"/></w:pPr>"#;
        let ppr = crate::numbering::parse_scoped_ppr(raw, &["w".to_owned()]).unwrap();
        let mut output = Vec::new();
        ppr.to_xml(&mut Writer::new(&mut output)).unwrap();
        assert_eq!(
            String::from_utf8(output).unwrap(),
            r#"<w:pPr><w:numPr ext:root="kept" xmlns:ext="urn:a&amp;b"></w:numPr></w:pPr>"#
        );
    }

    #[test]
    fn num_pr_alias_duplicates_and_malformed_values_remain_ordered() {
        let mut ppr = parse_ppr(
            r#"<q:numPr xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:ext="urn:producer"><q:ilvl q:val="1" ext:mark="first"/><q:ilvl q:val="2"/><ext:between/><q:numId q:val="bad"/></q:numPr>"#,
        );
        assert_eq!(ppr.num_ilvl, Some(2));
        assert_eq!(ppr.num_id, None);

        let mut unchanged = Vec::new();
        ppr.to_xml(&mut Writer::new(&mut unchanged)).unwrap();
        let unchanged = String::from_utf8(unchanged).unwrap();
        let first = unchanged.find(r#"q:val="1" ext:mark="first""#).unwrap();
        let second = unchanged.find(r#"q:val="2""#).unwrap();
        let between = unchanged.find("<ext:between/>").unwrap();
        let malformed = unchanged.find(r#"q:val="bad""#).unwrap();
        assert!(first < second && second < between && between < malformed);

        ppr.num_ilvl = Some(3);
        ppr.num_id = Some(9);
        let mut changed = Vec::new();
        ppr.to_xml(&mut Writer::new(&mut changed)).unwrap();
        let changed = String::from_utf8(changed).unwrap();
        assert!(changed.contains(r#"q:val="1" ext:mark="first""#));
        assert!(changed.contains(r#"q:val="3""#));
        assert!(changed.contains(r#"q:val="9""#));
        assert!(!changed.contains(r#"q:val="bad""#));
    }

    #[test]
    fn foreign_num_pr_lookalikes_remain_untyped() {
        let ppr = parse_ppr(
            r#"<q:numPr xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:ext="urn:producer"><ext:ilvl ext:val="4"/><ext:numId ext:val="8"/></q:numPr>"#,
        );
        assert_eq!((ppr.num_id, ppr.num_ilvl), (None, None));
        let mut output = Vec::new();
        ppr.to_xml(&mut Writer::new(&mut output)).unwrap();
        let output = String::from_utf8(output).unwrap();
        assert!(output.contains(r#"<ext:ilvl ext:val="4"/>"#));
        assert!(output.contains(r#"<ext:numId ext:val="8"/>"#));
    }

    #[test]
    fn a_foreign_w_binding_on_num_pr_fails_closed() {
        let ppr = parse_ppr(
            r#"<q:numPr xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w="urn:producer"><q:numId q:val="7"/></q:numPr>"#,
        );
        let error = ppr
            .to_xml(&mut Writer::new(Vec::new()))
            .expect_err("a fixed w:numPr cannot retain a foreign w binding");
        assert!(error.to_string().contains("shadows the Word namespace"));
    }

    #[test]
    fn plain_num_pr_disappears_after_values_are_cleared() {
        let mut ppr = parse_ppr(r#"<w:numPr><w:ilvl w:val="2"/><w:numId w:val="7"/></w:numPr>"#);
        ppr.num_id = None;
        ppr.num_ilvl = None;
        let mut output = Vec::new();
        ppr.to_xml(&mut Writer::new(&mut output)).unwrap();
        let output = String::from_utf8(output).unwrap();
        assert!(!output.contains("numPr"), "{output}");
    }

    #[test]
    fn num_pr_revision_and_producer_children_keep_total_source_order() {
        let source = r#"<w:numPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:producer"><w:ins w:id="501" w:author="Ada"/><x:a/><x:ins x:mark="foreign"/><x:b/><w:ins w:id="502" w:author="Ada"/><x:c/></w:numPr>"#;
        let write = |ppr: &CT_PPr| {
            let mut output = Vec::new();
            ppr.to_xml(&mut Writer::new(&mut output)).unwrap();
            String::from_utf8(output).unwrap()
        };
        let assert_order = |output: &str, tokens: &[&str]| {
            let positions = tokens
                .iter()
                .map(|token| {
                    output
                        .find(token)
                        .unwrap_or_else(|| panic!("missing {token}: {output}"))
                })
                .collect::<Vec<_>>();
            assert!(
                positions.windows(2).all(|pair| pair[0] < pair[1]),
                "{output}"
            );
        };

        let mut ppr = parse_ppr(source);
        assert!(ppr.numbering_revision.is_some(), "{ppr:?}");
        let output = write(&ppr);
        assert_order(
            &output,
            &[
                r#"w:id="501""#,
                "<x:a",
                r#"x:mark="foreign""#,
                "<x:b",
                r#"w:id="502""#,
                "<x:c",
            ],
        );

        let reopened =
            parse_ppr(&output[output.find('>').unwrap() + 1..output.rfind("</w:pPr>").unwrap()]);
        assert_order(
            &write(&reopened),
            &[
                r#"w:id="501""#,
                "<x:a",
                r#"x:mark="foreign""#,
                "<x:b",
                r#"w:id="502""#,
                "<x:c",
            ],
        );

        ppr.numbering_revision = None;
        let cleared = write(&ppr);
        assert!(!cleared.contains(r#"w:id="502""#), "{cleared}");
        assert_order(
            &cleared,
            &[
                r#"w:id="501""#,
                "<x:a",
                r#"x:mark="foreign""#,
                "<x:b",
                "<x:c",
            ],
        );
    }

    #[test]
    fn authored_num_pr_values_precede_a_retained_numbering_change() {
        let mut ppr = parse_ppr(
            r#"<w:numPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:numberingChange w:id="9" w:author="Ada"><w:original w:val="kept"/></w:numberingChange></w:numPr>"#,
        );
        ppr.num_ilvl = Some(2);
        ppr.num_id = Some(7);
        let mut output = Vec::new();
        ppr.to_xml(&mut Writer::new(&mut output)).unwrap();
        let output = String::from_utf8(output).unwrap();
        let ilvl = output.find("<w:ilvl").unwrap();
        let num_id = output.find("<w:numId").unwrap();
        let change = output.find("<w:numberingChange").unwrap();
        assert!(ilvl < num_id && num_id < change, "{output}");
        assert!(output.contains(r#"<w:original w:val="kept"/>"#), "{output}");
    }

    #[test]
    fn fx200_ordinary_border_source_preserves_root_siblings_and_retained_edge_body() {
        let source = format!(
            r#"<w:pPr xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:f"><q:pBdr f:root='&#65;'><q:top q:val='single' f:gone='yes'/><q:bottom q:val='single' f:stay='&#66;'><f:stay>  body  </f:stay></q:bottom><!--keep--><f:opaque>  sibling  </f:opaque><f:top f:val='foreign'/></q:pBdr><w:keepNext/></w:pPr>"#
        );
        let mut ppr =
            crate::numbering::parse_scoped_ppr(source.as_bytes(), &["w".to_owned()]).unwrap();
        let borders = ppr.borders.as_mut().unwrap();
        borders.top = None;
        borders.bottom.as_mut().unwrap().val = crate::shared::ST_Border::Double;
        let mut saved_writer = Writer::new(Vec::new());
        ppr.to_xml(&mut saved_writer).unwrap();
        let saved = saved_writer.into_inner();
        let text = std::str::from_utf8(&saved).unwrap();
        assert!(!text.contains("<q:top"));
        for exact in [
            "f:root='&#65;'",
            "f:stay='&#66;'",
            "<f:stay>  body  </f:stay>",
            "<!--keep-->",
            "<f:opaque>  sibling  </f:opaque>",
            "<f:top f:val='foreign'/>",
        ] {
            assert!(text.contains(exact), "{text}");
        }
        let reopened = crate::numbering::parse_scoped_ppr(&saved, &["w".to_owned()]).unwrap();
        let borders = reopened.borders.as_ref().unwrap();
        assert!(borders.top.is_none());
        assert_eq!(
            borders.bottom.as_ref().unwrap().val,
            crate::shared::ST_Border::Double
        );
        assert_eq!(reopened.keep_next, Some(true));
        let mut repeated = Writer::new(Vec::new());
        reopened.to_xml(&mut repeated).unwrap();
        assert_eq!(repeated.into_inner(), saved);
    }

    #[test]
    fn fx200_ordinary_duplicate_border_clear_removes_owned_edges_and_keeps_opaque_containers() {
        let source = format!(
            r#"<w:pPr xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:f"><q:pBdr f:first='yes'><q:top q:val='single'/><f:first/></q:pBdr><q:pBdr f:last='yes'><q:start q:val='double'/><q:left q:val='single'/><q:bottom q:val='single'/><f:last/></q:pBdr></w:pPr>"#
        );
        for all in [false, true] {
            let mut ppr =
                crate::numbering::parse_scoped_ppr(source.as_bytes(), &["w".to_owned()]).unwrap();
            if all {
                ppr.borders = None;
            } else {
                ppr.borders.as_mut().unwrap().left = None;
            }
            let mut writer = Writer::new(Vec::new());
            ppr.to_xml(&mut writer).unwrap();
            let saved = writer.into_inner();
            let text = std::str::from_utf8(&saved).unwrap();
            for exact in ["f:first='yes'", "<f:first/>", "f:last='yes'", "<f:last/>"] {
                assert!(text.contains(exact), "{text}");
            }
            assert!(!text.contains("<q:start") && !text.contains("<q:left"));
            if all {
                assert!(!text.contains("<q:top") && !text.contains("<q:bottom"));
            }
            let reopened = crate::numbering::parse_scoped_ppr(&saved, &["w".to_owned()]).unwrap();
            let borders = reopened.borders.as_ref().unwrap();
            assert!(borders.left.is_none());
            assert_eq!(borders.bottom.is_some(), !all);
            let mut repeat = Writer::new(Vec::new());
            reopened.to_xml(&mut repeat).unwrap();
            assert_eq!(repeat.into_inner(), saved);
        }
    }

    #[test]
    fn fx200_imported_missing_val_border_is_unchanged_on_unrelated_paragraph_edit() {
        let source = format!(
            r#"<w:pPr xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:f"><q:pBdr f:root='&#65;'><q:top f:opaque='&#66;'><f:payload>  keep  </f:payload></q:top></q:pBdr></w:pPr>"#
        );
        let mut ppr =
            crate::numbering::parse_scoped_ppr(source.as_bytes(), &["w".to_owned()]).unwrap();
        ppr.keep_next = Some(true);
        let mut writer = Writer::new(Vec::new());
        ppr.to_xml(&mut writer).unwrap();
        let saved = writer.into_inner();
        let text = std::str::from_utf8(&saved).unwrap();
        assert!(
            text.contains("<q:top f:opaque='&#66;'><f:payload>  keep  </f:payload></q:top>"),
            "{text}"
        );
        let reopened = crate::numbering::parse_scoped_ppr(&saved, &["w".to_owned()]).unwrap();
        let mut repeat = Writer::new(Vec::new());
        reopened.to_xml(&mut repeat).unwrap();
        assert_eq!(repeat.into_inner(), saved);
    }
    #[test]
    fn fx200_border_source_merge_from_uses_overriding_owner_instead_of_prior_owner() {
        let source = |name: &str, edge: &str| {
            format!(
                r#"<w:pPr xmlns:w="{W_NS}" xmlns:f="urn:f"><w:pBdr f:owner='{name}'><w:{edge} w:val='single'/><f:payload owner='{name}'/></w:pBdr></w:pPr>"#
            )
        };
        let mut base =
            crate::numbering::parse_scoped_ppr(source("base", "top").as_bytes(), &["w".to_owned()])
                .unwrap();
        let overriding = crate::numbering::parse_scoped_ppr(
            source("override", "bottom").as_bytes(),
            &["w".to_owned()],
        )
        .unwrap();
        base.merge_from(&overriding);
        let mut writer = Writer::new(Vec::new());
        base.to_xml(&mut writer).unwrap();
        let saved = writer.into_inner();
        let text = std::str::from_utf8(&saved).unwrap();
        assert!(
            text.contains("f:owner='override'") && text.contains("<f:payload owner='override'/>")
        );
        assert!(!text.contains("f:owner='base'"));
        assert!(!text.contains("<f:payload owner='base'/>"));
        let reopened = crate::numbering::parse_scoped_ppr(&saved, &["w".to_owned()]).unwrap();
        let borders = reopened.borders.as_ref().unwrap();
        // The modeled top edge remains inherited. The overriding owner supplies the raw XML.
        assert_eq!(
            borders.top.as_ref().map(|edge| edge.val),
            Some(crate::shared::ST_Border::Single)
        );
        assert_eq!(
            borders.bottom.as_ref().map(|edge| edge.val),
            Some(crate::shared::ST_Border::Single)
        );
        let mut repeated = Writer::new(Vec::new());
        reopened.to_xml(&mut repeated).unwrap();
        assert_eq!(repeated.into_inner(), saved);
    }

    #[test]
    fn issue433_first_line_and_hanging_merge_as_one_property() {
        // A derived level that sets either attribute replaces both, so the
        // absent sibling clears instead of leaking from the base.
        let hanging = parse_ppr(r#"<w:ind w:left="720" w:hanging="720"/>"#);
        let mut first_line = CT_PPr::default();
        first_line.merge_from(&hanging);
        assert_eq!(first_line.ind_hanging, Some(Twips(720)));
        assert_eq!(first_line.ind_first_line, None);

        let derived = CT_PPr {
            ind_left: Some(Twips(0)),
            ind_first_line: Some(Twips(0)),
            ..CT_PPr::default()
        };
        first_line.merge_from(&derived);
        assert_eq!(first_line.ind_first_line, Some(Twips(0)));
        assert_eq!(first_line.ind_hanging, None);

        let hanging_only = CT_PPr {
            ind_left: Some(Twips(0)),
            ind_hanging: Some(Twips(0)),
            ..CT_PPr::default()
        };
        let mut inherited_first_line = parse_ppr(r#"<w:ind w:left="0" w:firstLine="360"/>"#);
        inherited_first_line.merge_from(&hanging_only);
        assert_eq!(inherited_first_line.ind_first_line, None);
        assert_eq!(inherited_first_line.ind_hanging, Some(Twips(0)));

        // A merge that sets neither leaves the inherited pair untouched.
        let untouched = parse_ppr(r#"<w:ind w:left="360"/>"#);
        inherited_first_line.merge_from(&untouched);
        assert_eq!(inherited_first_line.ind_hanging, Some(Twips(0)));
        assert_eq!(inherited_first_line.ind_first_line, None);
    }

    #[test]
    fn issue433_both_first_line_attributes_survive_and_unknown_xml_is_preserved() {
        let mut ppr = parse_ppr(
            r#"<w:ind w:left="0" w:firstLine="240" w:hanging="360"/><w:unknownChild w:val="keep"/>"#,
        );
        assert_eq!(ppr.ind_first_line, Some(Twips(240)));
        assert_eq!(ppr.ind_hanging, Some(Twips(360)));
        // A later layer that sets only one half of the pair replaces both.
        let derived = CT_PPr {
            ind_hanging: Some(Twips(360)),
            ..CT_PPr::default()
        };
        ppr.merge_from(&derived);
        assert_eq!(ppr.ind_first_line, None);
        assert_eq!(ppr.ind_hanging, Some(Twips(360)));
        let mut writer = Writer::new(Vec::new());
        ppr.to_xml(&mut writer).unwrap();
        let saved = writer.into_inner();
        let text = std::str::from_utf8(&saved).unwrap();
        assert!(text.contains(r#"w:hanging="360""#), "{text}");
        assert!(!text.contains(r#"w:firstLine"#), "{text}");
        // The unmodelled child beside `w:ind` is replayed byte for byte.
        assert!(text.contains(r#"<w:unknownChild w:val="keep"/>"#), "{text}");
        let reopened = crate::numbering::parse_scoped_ppr(&saved, &["w".to_owned()]).unwrap();
        assert_eq!(reopened.ind_first_line, None);
        assert_eq!(reopened.ind_hanging, Some(Twips(360)));
    }
    #[test]
    fn paragraph_mark_revision_order_survives_roles_aliases_raw_gaps_and_reopen() {
        use crate::text::{CT_P, XmlWriteRole};
        const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        fn word_children(xml: &str) -> Vec<String> {
            let mut reader = Reader::from_str(xml);
            reader.config_mut().trim_text(false);
            let mut scopes = vec![vec!["w".to_owned(), "q".to_owned()]];
            let mut depth = 0;
            let mut rpr_depth = None;
            let mut result = Vec::new();
            loop {
                match reader.read_event().unwrap() {
                    Event::Start(e) => {
                        let prefixes = word_prefixes_at(&e, scopes.last().unwrap())
                            .unwrap()
                            .into_owned();
                        if rpr_depth == Some(depth)
                            && is_word_element(
                                e.name().as_ref(),
                                e.local_name().as_ref(),
                                &prefixes,
                            )
                        {
                            result
                                .push(String::from_utf8(e.local_name().as_ref().to_vec()).unwrap());
                        }
                        if rpr_depth.is_none()
                            && is_word_element(e.name().as_ref(), b"rPr", &prefixes)
                        {
                            rpr_depth = Some(depth + 1);
                        }
                        scopes.push(prefixes);
                        depth += 1;
                    }
                    Event::Empty(e) => {
                        let prefixes = word_prefixes_at(&e, scopes.last().unwrap())
                            .unwrap()
                            .into_owned();
                        if rpr_depth == Some(depth)
                            && is_word_element(
                                e.name().as_ref(),
                                e.local_name().as_ref(),
                                &prefixes,
                            )
                        {
                            result
                                .push(String::from_utf8(e.local_name().as_ref().to_vec()).unwrap());
                        }
                    }
                    Event::End(_) => {
                        depth -= 1;
                        scopes.pop();
                    }
                    Event::Eof => break,
                    _ => {}
                }
            }
            result
        }
        let context = [
            ("xmlns:w", WORD),
            ("xmlns:q", WORD),
            ("xmlns:x", "urn:opaque"),
        ];
        fn qualified_change_payload(
            raw: &[u8],
            actual_parent: &[String],
        ) -> (Vec<u8>, String, String) {
            let mut reader = Reader::from_reader(raw);
            let Event::Start(root) = reader.read_event().unwrap() else {
                panic!("actual paired change root")
            };
            let prefixes = word_prefixes_at(&root, actual_parent).unwrap().into_owned();
            assert!(is_word_element(
                root.name().as_ref(),
                b"rPrChange",
                &prefixes
            ));
            let mut ids = Vec::new();
            let mut authors = Vec::new();
            for attribute in root.attributes() {
                let attribute = attribute.unwrap();
                if is_word_attribute(attribute.key.as_ref(), b"id", &prefixes) {
                    ids.push(
                        crate::properties::attribute_text(&attribute, root.decoder()).unwrap(),
                    );
                }
                if is_word_attribute(attribute.key.as_ref(), b"author", &prefixes) {
                    authors.push(
                        crate::properties::attribute_text(&attribute, root.decoder()).unwrap(),
                    );
                }
            }
            assert_eq!(ids, vec!["9"]);
            assert_eq!(authors, vec!["A"]);
            let start = reader.buffer_position() as usize;
            let mut depth = 1;
            let end = loop {
                let position = reader.buffer_position() as usize;
                match reader.read_event().unwrap() {
                    Event::Start(_) => depth += 1,
                    Event::End(_) => {
                        depth -= 1;
                        if depth == 0 {
                            break position;
                        }
                    }
                    Event::Eof => panic!("complete actual change payload"),
                    _ => {}
                }
            };
            (raw[start..end].to_vec(), ids.remove(0), authors.remove(0))
        }
        // Inherited-q closure is a separate semantic-root/exact-inner-payload
        // observation, not the locally closed whole-record byte control below.
        let inherited = format!(
            "<w:p xmlns:w='{WORD}' xmlns:q='{WORD}'><w:pPr><q:rPr><q:i/><q:rPrChange q:id='9' q:author='A'><q:rPr><q:b/></q:rPr></q:rPrChange></q:rPr></w:pPr><w:r><w:t>tail</w:t></w:r></w:p>"
        );
        let inherited_paragraph = CT_P::from_xml_fragment_checked(inherited.as_bytes()).unwrap();
        let actual_parent = vec!["w".to_owned(), "q".to_owned()];
        let before_change = inherited_paragraph
            .properties
            .as_ref()
            .unwrap()
            .rpr
            .as_ref()
            .unwrap()
            .change
            .as_ref()
            .unwrap();
        let before_payload = qualified_change_payload(before_change.retained_xml(), &actual_parent);
        assert_eq!(before_payload.0, b"<q:rPr><q:b/></q:rPr>");
        for role in [XmlWriteRole::Publication, XmlWriteRole::Source] {
            let mut writer = Writer::new(Vec::new());
            inherited_paragraph
                .properties
                .as_ref()
                .unwrap()
                .write_xml_role(&mut writer, role, Some(&context))
                .unwrap();
            let output = String::from_utf8(writer.into_inner()).unwrap();
            let wrapped = format!(
                "<w:p xmlns:w='{WORD}' xmlns:q='{WORD}'>{output}<w:r><w:t>tail</w:t></w:r></w:p>"
            );
            let reopened = CT_P::from_xml_fragment_checked(wrapped.as_bytes()).unwrap();
            let after_change = reopened
                .properties
                .as_ref()
                .unwrap()
                .rpr
                .as_ref()
                .unwrap()
                .change
                .as_ref()
                .unwrap();
            assert_eq!(
                qualified_change_payload(after_change.retained_xml(), &actual_parent),
                before_payload
            );
            assert_eq!(reopened.text(), "tail");
            println!(
                "F397_Q980_INHERITED source_role={} qualified_root_and_attributes_exact_inner_payload=true",
                role == XmlWriteRole::Source
            );
        }
        let mut completed = 0;
        for count in [0, 1, 2] {
            for paired in [false, true] {
                for prefix in ["w", "q"] {
                    for raw in [false, true] {
                        let marker = |kind: &str, id: usize| {
                            let opening =
                                format!("<{prefix}:{kind} {prefix}:id='{id}' {prefix}:author='A'");
                            if paired {
                                format!("{opening}></{prefix}:{kind}>")
                            } else {
                                format!("{opening}/>")
                            }
                        };
                        let mut markers = String::new();
                        if count > 0 {
                            markers.push_str(&marker("ins", 3));
                        }
                        if count > 1 {
                            markers.push_str(&marker("del", 0));
                        }
                        let before = if raw {
                            "<x:before x:lex='A&amp;B'/><x:ins x:id='7'/>"
                        } else {
                            ""
                        };
                        let after = if raw {
                            "<x:after xmlns:w='urn:shadow'><w:i/></x:after><w:moveFrom w:id='12' w:author='A'/>"
                        } else {
                            ""
                        };
                        let change = format!(
                            "<{prefix}:rPrChange xmlns:{prefix}='{WORD}' {prefix}:id='9' {prefix}:author='A'><{prefix}:rPr><{prefix}:b/></{prefix}:rPr></{prefix}:rPrChange>"
                        );
                        let xml = format!(
                            "<w:p xmlns:w='{WORD}' xmlns:q='{WORD}' xmlns:x='urn:opaque'><w:pPr><{prefix}:rPr>{markers}{before}<{prefix}:b/><{prefix}:i/>{after}{change}</{prefix}:rPr></w:pPr><w:r><w:t>tail</w:t></w:r></w:p>"
                        );
                        let paragraph = CT_P::from_xml_fragment_checked(xml.as_bytes()).unwrap();
                        let properties = paragraph.properties.as_ref().unwrap();
                        let rpr = properties.rpr.as_ref().unwrap();
                        assert_eq!(rpr.revision_markers.len(), count);
                        assert_eq!((rpr.bold, rpr.italic), (Some(true), Some(true)));
                        assert!(rpr.change.is_some());
                        if raw {
                            assert!(!rpr.revision_xml.is_empty());
                            assert_eq!(rpr.revision_xml.len(), rpr.revision_xml_positions.len());
                        } else {
                            assert!(rpr.revision_xml.is_empty());
                        }
                        for role in [XmlWriteRole::Publication, XmlWriteRole::Source] {
                            let mut writer = Writer::new(Vec::new());
                            properties
                                .write_xml_role(&mut writer, role, Some(&context))
                                .unwrap();
                            let output = String::from_utf8(writer.into_inner()).unwrap();
                            let names = word_children(&output);
                            let mut expected = Vec::new();
                            if count > 0 {
                                expected.push("ins".to_owned());
                            }
                            if count > 1 {
                                expected.push("del".to_owned());
                            }
                            expected.extend(["b".to_owned(), "i".to_owned()]);
                            // Word move markers remain opaque, not repaired typed ins/del.
                            if raw {
                                expected.push("moveFrom".to_owned());
                            }
                            expected.push("rPrChange".to_owned());
                            println!(
                                "F397_Q973_ORDER count={count} paired={paired} prefix={prefix} raw={raw} source_role={} actual={names:?}",
                                role == XmlWriteRole::Source
                            );
                            assert_eq!(
                                names, expected,
                                "paragraph mark requires marker-first order: {output}"
                            );
                            let mut previous = 0;
                            for fragment in &rpr.revision_xml {
                                let fragment = std::str::from_utf8(fragment).unwrap();
                                let at = output
                                    .find(fragment)
                                    .expect("exact opaque raw member retained");
                                assert!(at >= previous, "opaque member order retained");
                                previous = at + fragment.len();
                            }
                            let wrapped = format!(
                                "<w:p xmlns:w='{WORD}' xmlns:q='{WORD}' xmlns:x='urn:opaque'>{output}<w:r><w:t>tail</w:t></w:r></w:p>"
                            );
                            let reopened =
                                CT_P::from_xml_fragment_checked(wrapped.as_bytes()).unwrap();
                            let reopened_rpr =
                                reopened.properties.as_ref().unwrap().rpr.as_ref().unwrap();
                            assert_eq!(reopened_rpr.revision_markers.len(), count);
                            assert_eq!(
                                (reopened_rpr.bold, reopened_rpr.italic),
                                (Some(true), Some(true))
                            );
                            assert_eq!(reopened.text(), "tail");
                            assert_eq!(
                                reopened_rpr.change.as_ref().unwrap().retained_xml(),
                                rpr.change.as_ref().unwrap().retained_xml()
                            );
                            completed += 1;
                        }
                    }
                }
            }
        }
        assert_eq!(completed, 48);
    }

    #[test]
    fn fx395_justification_owned_scalar_and_unmodeled_edit_refusal() {
        let mut selected = parse_ppr(r#"<w:jc xmlns:x="urn:kept" w:val="left" x:flag="kept"/>"#);
        assert_eq!(selected.jc, Some(ST_Jc::Left));
        assert!(
            selected
                .revision_xml_positions
                .iter()
                .any(|position| crate::properties::raw_is_modeled_attribute_carrier(*position))
        );
        selected.jc = Some(ST_Jc::Center);
        let output = write_ppr(&selected);
        assert_eq!(output.matches("x:flag=\"kept\"").count(), 1);
        assert_eq!(output.matches(":jc").count(), 1);
        assert_eq!(
            parse_ppr(
                output
                    .strip_prefix("<w:pPr>")
                    .unwrap()
                    .strip_suffix("</w:pPr>")
                    .unwrap()
            )
            .jc,
            Some(ST_Jc::Center)
        );
        selected.jc = None;
        assert!(!write_ppr(&selected).contains("x:flag"));
        for raw in [
            r#"<w:jc x:flag="missing" xmlns:x="urn:kept"/>"#,
            r#"<w:jc w:val="future"/>"#,
            r#"<w:jc xmlns:x="urn:foreign" x:val="center"/>"#,
            r#"<w:jc><x:child xmlns:x="urn:kept"/></w:jc>"#,
        ] {
            let mut imported = parse_ppr(raw);
            assert_eq!(imported.jc, None, "unmodeled import {raw}");
            assert!(!imported.revision_xml.is_empty(), "imported custody {raw}");
            let unchanged = write_ppr(&imported);
            assert!(
                unchanged.contains(":jc"),
                "unmodeled owner survives: {unchanged}"
            );
            imported.jc = Some(ST_Jc::Center);
            for role in [
                crate::text::XmlWriteRole::Source,
                crate::text::XmlWriteRole::Publication,
            ] {
                let mut bytes = b"sentinel".to_vec();
                let before = bytes.clone();
                let error = imported
                    .write_xml_role(
                        &mut Writer::new(&mut bytes),
                        role,
                        Some(&[("w", crate::namespace::W_NS)]),
                    )
                    .unwrap_err();
                match error {
                    crate::error::OxmlError::InvalidValue(message) => assert_eq!(
                        message,
                        "unmodeled imported paragraph justification cannot be replaced"
                    ),
                    other => panic!("wrong refusal for {raw}: {other:?}"),
                }
                assert_eq!(bytes, before, "direct writer atomic refusal {raw}");
            }
        }
    }

    #[test]
    fn fx395_justification_duplicates_clear_and_foreign_value_keep_their_owners() {
        let mut properties = parse_ppr(
            r#"<w:jc xmlns:x="urn:kept" x:flag="first" w:val="left"/><w:jc xmlns:x="urn:kept" x:flag="last" w:val="right"/><x:jc xmlns:x="urn:foreign" x:flag="opaque"/>"#,
        );
        assert_eq!(properties.jc, Some(ST_Jc::Right));
        properties.jc = Some(ST_Jc::Center);
        let output = write_ppr(&properties);
        assert!(output.find("first").unwrap() < output.find("last").unwrap());
        assert_eq!(output.matches("x:flag=\"first\"").count(), 1);
        assert_eq!(output.matches("x:flag=\"last\"").count(), 1);
        let reopened =
            crate::numbering::parse_scoped_ppr(output.as_bytes(), &["w".to_owned()]).unwrap();
        assert_eq!(reopened.jc, Some(ST_Jc::Center));
        properties.jc = None;
        let cleared = write_ppr(&properties);
        assert!(!cleared.contains("first"));
        assert!(!cleared.contains("last"));
        assert!(cleared.contains("opaque"));
        let mut foreign =
            parse_ppr(r#"<w:jc xmlns:x="urn:foreign" w:val="left" x:val="foreign"/>"#);
        foreign.jc = Some(ST_Jc::Right);
        let output = write_ppr(&foreign);
        assert_eq!(output.matches("x:val=\"foreign\"").count(), 1);
        assert_eq!(
            crate::numbering::parse_scoped_ppr(output.as_bytes(), &["w".to_owned()])
                .unwrap()
                .jc,
            Some(ST_Jc::Right)
        );
        let imported = parse_ppr(r#"<w:jc w:val="left"/><w:jc w:val="future"/>"#);
        assert_eq!(imported.jc, None);
        let output = write_ppr(&imported);
        assert!(output.find("left").unwrap() < output.find("future").unwrap());
        assert_eq!(
            crate::numbering::parse_scoped_ppr(output.as_bytes(), &["w".to_owned()])
                .unwrap()
                .jc,
            None
        );
    }

    #[test]
    fn fx395_jc_identity_keeps_placement_anchors_and_foreign_same_local_owners() {
        let properties = parse_ppr(
            r#"<x:before xmlns:x="urn:foreign"/><x:jc xmlns:x="urn:foreign" x:val="opaque"/><w:jc w:val="center"/><x:after xmlns:x="urn:foreign"/>"#,
        );
        assert_eq!(properties.jc, Some(ST_Jc::Center));
        assert!(
            properties
                .revision_xml_positions
                .iter()
                .any(|position| position.0 == PPR_JUSTIFICATION_SLOT
                    && !raw_is_modeled_attribute_carrier(*position))
        );
        assert!(
            !properties
                .revision_xml_positions
                .iter()
                .any(|position| crate::properties::raw_is_ordinary_word_jc(*position))
        );
        let before = properties.clone();
        for role in [
            crate::text::XmlWriteRole::Source,
            crate::text::XmlWriteRole::Publication,
        ] {
            let mut bytes = b"SENTINEL".to_vec();
            properties
                .write_xml_role(&mut Writer::new(&mut bytes), role, Some(&[("w", W_NS)]))
                .unwrap();
            assert!(bytes.starts_with(b"SENTINEL"));
            let output = std::str::from_utf8(&bytes[b"SENTINEL".len()..]).unwrap();
            assert!(output.find("x:before").unwrap() < output.find("x:jc").unwrap());
            assert!(output.find("x:jc").unwrap() < output.find("w:jc").unwrap());
            assert!(output.find("w:jc").unwrap() < output.find("x:after").unwrap());
            assert_eq!(output.matches("x:val=\"opaque\"").count(), 1);
            assert_eq!(
                crate::numbering::parse_scoped_ppr(output.as_bytes(), &["w".to_owned()])
                    .unwrap()
                    .jc,
                Some(ST_Jc::Center)
            );
            assert_eq!(properties, before);
        }
        let imported = parse_ppr(
            r#"<x:before xmlns:x="urn:foreign"/><w:jc w:val="left"/><w:jc w:val="future"/>"#,
        );
        assert_eq!(imported.jc, None);
        assert_eq!(
            imported
                .revision_xml_positions
                .iter()
                .filter(|position| crate::properties::raw_is_ordinary_word_jc(**position))
                .count(),
            2
        );
        assert!(
            imported
                .revision_xml_positions
                .iter()
                .any(|position| position.0 == PPR_JUSTIFICATION_SLOT
                    && !crate::properties::raw_is_ordinary_word_jc(*position))
        );
    }

    #[test]
    fn fx395_direct_ppr_publication_keeps_generated_false_with_original_context_without_frame() {
        use crate::text::{CT_P, XmlWriteRole};
        let word = W_NS;
        let input = format!(
            r#"<w:p xmlns:w="{word}" xmlns:x="urn:outer"><w:pPr><w:contextualSpacing xmlns:x="urn:foreign" w:val="0" x:flag="kept"/></w:pPr><w:r><w:t>D</w:t></w:r><w:smartTag><w:r><w:t>frame</w:t></w:r></w:smartTag></w:p>"#
        );
        let paragraph = CT_P::from_xml_fragment(input.as_bytes()).unwrap();
        let properties = paragraph.properties.as_ref().unwrap();
        assert_eq!(properties.contextual_spacing, Some(false));
        assert!(!properties.revision_xml.is_empty());
        assert_eq!(
            properties.revision_xml.len(),
            properties.revision_xml_positions.len()
        );
        assert!(
            paragraph
                .extra_xml
                .iter()
                .filter(|(position, raw)| !CT_P::raw_is_root_attributes(*position, raw))
                .any(|(_, raw)| paragraph.raw_run_wrapper_content_in(raw).is_some())
        );
        let before = paragraph.clone();
        let original = [("w", word), ("x", "urn:outer")];
        let mut observations = Vec::new();
        for label in ["Source", "ordinaryPublication", "paragraphPublication"] {
            assert!(crate::text::emitted_bindings().paragraph_frame().is_none());
            assert!(!crate::text::scoped_property_names(
                XmlWriteRole::Publication
            ));
            let mut bytes = Vec::new();
            let output = if label == "paragraphPublication" {
                paragraph.to_xml(&mut Writer::new(&mut bytes)).unwrap();
                String::from_utf8(bytes).unwrap()
            } else {
                let role = if label == "Source" {
                    XmlWriteRole::Source
                } else {
                    XmlWriteRole::Publication
                };
                properties
                    .write_xml_role(&mut Writer::new(&mut bytes), role, Some(&original))
                    .unwrap();
                format!(
                    r#"<w:p xmlns:w="{word}" xmlns:x="urn:outer">{}</w:p>"#,
                    std::str::from_utf8(&bytes).unwrap()
                )
            };
            assert!(crate::text::emitted_bindings().paragraph_frame().is_none());
            let mut reader = quick_xml::NsReader::from_str(&output);
            let mut values = Vec::new();
            let mut flags = 0;
            loop {
                let (namespace, event) = reader.read_resolved_event().unwrap();
                match event {
                    Event::Start(element) | Event::Empty(element) => {
                        if matches!(namespace,quick_xml::name::ResolveResult::Bound(ns) if ns.as_ref()==word.as_bytes())
                            && element.local_name().as_ref() == b"contextualSpacing"
                        {
                            for attribute in element.attributes() {
                                let attribute = attribute.unwrap();
                                let (uri, local) =
                                    reader.resolver().resolve_attribute(attribute.key);
                                if matches!(&uri,quick_xml::name::ResolveResult::Bound(ns) if ns.as_ref()==word.as_bytes())
                                    && local.as_ref() == b"val"
                                {
                                    values.push(
                                        attribute
                                            .decoded_and_normalized_value(
                                                XmlVersion::Implicit1_0,
                                                element.decoder(),
                                            )
                                            .unwrap()
                                            .into_owned(),
                                    );
                                }
                                if local.as_ref() == b"flag" {
                                    assert!(
                                        matches!(&uri,quick_xml::name::ResolveResult::Bound(ns) if ns.as_ref()==b"urn:foreign")
                                    );
                                    assert_eq!(attribute.value.as_ref(), b"kept");
                                    flags += 1;
                                }
                            }
                        }
                    }
                    Event::Eof => break,
                    _ => {}
                }
            }
            assert_eq!(values.len(), 1);
            assert_eq!(
                flags, 1,
                "actual property-local x shadow must not become parent urn:outer"
            );
            let reopened = CT_P::from_xml_fragment(output.as_bytes()).unwrap();
            let reopened_value = reopened.properties.as_ref().unwrap().contextual_spacing;
            assert_eq!(reopened_value, Some(values[0].as_str() == "true"));
            assert_eq!(paragraph, before);
            eprintln!(
                "F395_NAMING_POLICY label={label} noAmbientFrame/actualParsedPPr/retainedForeignShadow/qualifiedValue/reopen/noMutation qualified value={:?} reopened={reopened_value:?}",
                values
            );
            observations.push((label, values, reopened_value));
        }
        for (label, values, reopened_value) in observations {
            assert_eq!(values, ["false"], "generated scalar naming policy {label}");
            assert_eq!(
                reopened_value,
                Some(false),
                "current false survives {label}"
            );
        }
    }

    #[test]
    fn styles_publication_tracks_num_id_coordinates_after_redundant_xmlns_omission() {
        let word = crate::namespace::W_NS;
        let styles_xml = format!(
            r#"<w:styles xmlns:w="{word}" xmlns:f="urn:fragment"><w:style w:type="paragraph" w:styleId="ImportedNumberStyle" f:owner="same"><w:name w:val="Imported"/><w:pPr f:keep="same"><w:numPr><w:numId w:val="9" f:keep="A"><f:payload value="kept&#32;exact"><w:numId w:val="9"/></f:payload></w:numId></w:numPr></w:pPr></w:style></w:styles>"#
        );
        let styles = crate::styles::CT_Styles::from_xml(styles_xml.as_bytes()).unwrap();
        let written = styles.to_xml().unwrap();
        let text = String::from_utf8(written).unwrap();
        assert_eq!(
            text.matches(r#"xmlns:f="urn:fragment""#).count(),
            1,
            "{text}"
        );
        assert!(text.contains(r#"<w:numId w:val="9" f:keep="A">"#), "{text}");
        let reopened = crate::styles::CT_Styles::from_xml(text.as_bytes()).unwrap();
        assert_eq!(reopened.styles.len(), 1);
        assert_eq!(reopened.styles[0].ppr.as_ref().unwrap().num_id, Some(9));
    }

    #[test]
    fn fx534_frame_pr_merge_from_preserves_inherited_anchors_and_clears_exclusive_axis() {
        let mut base = CT_FramePr {
            w: Some(Twips(4605)),
            h: Some(Twips(2592)),
            h_space: Some(Twips(181)),
            wrap: Some("notBeside".to_owned()),
            h_anchor: Some("page".to_owned()),
            v_anchor: Some("page".to_owned()),
            x_align: Some("right".to_owned()),
            y: Some(Twips(1445)),
            anchor_lock: Some(true),
            extra_attributes: vec![("w:custom".to_owned(), "keep".to_owned())],
            ..Default::default()
        };
        let overlay = CT_FramePr {
            w: Some(Twips(3751)),
            h: Some(Twips(2821)),
            x: Some(Twips(7088)),
            y_align: Some("top".to_owned()),
            extra_attributes: vec![("w:other".to_owned(), "add".to_owned())],
            ..Default::default()
        };
        base.merge_from(&overlay);

        assert_eq!(base.w, Some(Twips(3751)));
        assert_eq!(base.h, Some(Twips(2821)));
        assert_eq!(base.h_space, Some(Twips(181)));
        assert_eq!(base.wrap.as_deref(), Some("notBeside"));
        assert_eq!(base.h_anchor.as_deref(), Some("page"));
        assert_eq!(base.v_anchor.as_deref(), Some("page"));
        assert_eq!(base.anchor_lock, Some(true));
        // Mutually exclusive x/xAlign and y/yAlign clear inherited siblings.
        assert_eq!(base.x, Some(Twips(7088)));
        assert_eq!(base.x_align, None);
        assert_eq!(base.y, None);
        assert_eq!(base.y_align.as_deref(), Some("top"));
        assert_eq!(base.extra_attributes.len(), 2);
    }

    #[test]
    fn fx554_grid_units_parse_merge_and_round_trip() {
        let xml = r#"<w:spacing w:before="180" w:beforeLines="50" w:after="360" w:afterLines="100"/><w:ind w:left="240" w:leftChars="100" w:right="120" w:rightChars="50" w:startChars="25" w:endChars="75" w:firstLine="240" w:firstLineChars="200"/>"#;
        let parsed = parse_ppr(xml);
        assert!(!parsed.is_empty_in(false));
        let g = parsed.grid_units.as_deref().expect("grid_units parsed");
        assert_eq!(g.before_lines, Some(50));
        assert_eq!(g.after_lines, Some(100));
        assert_eq!(g.left_chars, Some(100));
        assert_eq!(g.right_chars, Some(50));
        assert_eq!(g.start_chars, Some(25));
        assert_eq!(g.end_chars, Some(75));
        assert_eq!(g.first_line_chars, Some(200));
        assert_eq!(g.hanging_chars, None);

        // Round-trip serialization preserves all 8 attributes.
        let serialized = write_ppr(&parsed);
        let inner = serialized
            .strip_prefix("<w:pPr>")
            .and_then(|s| s.strip_suffix("</w:pPr>"))
            .unwrap_or(&serialized);
        let round_tripped = parse_ppr(inner);
        assert_eq!(round_tripped.grid_units, parsed.grid_units);

        // Style merge replaces paired firstLineChars/hangingChars cleanly.
        let mut merged = parsed.clone();
        let child = parse_ppr(r#"<w:spacing w:beforeLines="0"/><w:ind w:hangingChars="150"/>"#);
        merged.merge_from(&child);
        let mg = merged.grid_units.as_deref().unwrap();
        assert_eq!(mg.before_lines, Some(0));
        assert_eq!(mg.after_lines, Some(100));
        assert_eq!(mg.first_line_chars, None);
        assert_eq!(mg.hanging_chars, Some(150));

        // Grid-only <w:spacing> or <w:ind> is not considered empty and emits XML.
        let only_lines = parse_ppr(r#"<w:spacing w:beforeLines="50"/>"#);
        assert!(!only_lines.is_empty_in(false));
        let s2 = write_ppr(&only_lines);
        assert!(s2.contains("beforeLines=\"50\""), "{s2}");
    }

    #[test]
    fn fx556_autospacing_accepts_st_on_off_values() {
        let on_ppr = parse_ppr(r#"<w:spacing w:beforeAutospacing="on" w:afterAutospacing="ON"/>"#);
        assert_eq!(on_ppr.before_autospacing, Some(true));
        assert_eq!(on_ppr.after_autospacing, Some(true));

        let off_ppr =
            parse_ppr(r#"<w:spacing w:beforeAutospacing="off" w:afterAutospacing="false"/>"#);
        assert_eq!(off_ppr.before_autospacing, Some(false));
        assert_eq!(off_ppr.after_autospacing, Some(false));

        // Checked XML admission and source modeling also accept ST_OnOff "on".
        let checked = crate::text::CT_P::from_xml_fragment_checked(
            br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:spacing w:beforeAutospacing="on" w:afterAutospacing="on"/></w:pPr></w:p>"#,
        )
        .expect("checked paragraph must admit beforeAutospacing/afterAutospacing=\"on\"");
        let cppr = checked.properties.as_ref().expect("pPr");
        assert_eq!(cppr.before_autospacing, Some(true));
        assert_eq!(cppr.after_autospacing, Some(true));
    }

    #[test]
    fn fx557_indent_start_left_mutual_clearing_and_per_edge_pbdr_merge() {
        // 1. Layer setting w:start clears inherited w:left/w:leftChars and vice versa.
        let mut base =
            parse_ppr(r#"<w:ind w:left="720" w:leftChars="100" w:right="360" w:rightChars="50"/>"#);
        let start_override = parse_ppr(r#"<w:ind w:start="240" w:end="120"/>"#);
        base.merge_from(&start_override);
        assert_eq!(base.ind_left, None);
        assert_eq!(base.ind_start, Some(Twips(240)));
        assert_eq!(base.ind_right, None);
        assert_eq!(base.ind_end, Some(Twips(120)));
        assert!(base.grid_units.is_none());

        let left_override = parse_ppr(r#"<w:ind w:left="480"/>"#);
        base.merge_from(&left_override);
        assert_eq!(base.ind_left, Some(Twips(480)));
        assert_eq!(base.ind_start, None);
        assert_eq!(base.ind_end, Some(Twips(120)));

        // 2. Per-edge CT_PBdr merge keeps inherited edges not overridden by child layer.
        let mut styled = parse_ppr(
            r#"<w:pBdr><w:top w:val="single" w:sz="4" w:color="FF0000"/><w:left w:val="single" w:sz="8" w:color="00FF00"/></w:pBdr>"#,
        );
        let direct = parse_ppr(
            r#"<w:pBdr><w:bottom w:val="double" w:sz="6" w:color="0000FF"/><w:top w:val="none"/></w:pBdr>"#,
        );
        styled.merge_from(&direct);
        let bdr = styled.borders.as_deref().expect("merged borders");
        assert_eq!(
            bdr.top.as_ref().map(|e| e.val),
            Some(crate::shared::ST_Border::None),
            "overridden top edge must update to none"
        );
        assert_eq!(
            bdr.left.as_ref().and_then(|e| e.color.as_deref()),
            Some("00FF00"),
            "non-overridden left edge from style must survive direct bottom/top override"
        );
        assert_eq!(
            bdr.bottom.as_ref().map(|e| e.val),
            Some(crate::shared::ST_Border::Double),
            "direct bottom edge must be added"
        );
    }
}
