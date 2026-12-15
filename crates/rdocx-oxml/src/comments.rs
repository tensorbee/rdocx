//! Word comment elements: `CT_Comments` and `CT_Comment`.

use std::io::Write;

use quick_xml::events::{BytesDecl, BytesEnd, BytesStart, Event};
use quick_xml::{Reader, Writer, XmlVersion};

use crate::error::{OxmlError, Result};
use crate::namespace::{W_NS, matches_local_name};
use crate::numbering::word_prefixes_at;
use crate::properties::is_word_element;
use crate::raw_xml::{capture_element, capture_empty_element};
use crate::text::{CT_P, declare_w14_on_part_root, push_attribute_value};

const W14_NS: &str = "http://schemas.microsoft.com/office/word/2010/wordml";

/// One entry in a Word comments part.
#[derive(Debug, Clone, PartialEq)]
pub struct CT_Comment {
    pub id: i32,
    pub author: Option<String>,
    pub date: Option<String>,
    pub initials: Option<String>,
    pub paragraphs: Vec<CT_P>,
    /// `w14:paraId` values aligned with `paragraphs`.
    pub paragraph_ids: Vec<Option<String>>,
    /// Unmodelled attributes, including producer namespace declarations.
    pub extra_attributes: Vec<(String, String)>,
    /// Unmodelled children retained at paragraph boundaries.
    pub extra_xml: Vec<(usize, Vec<u8>)>,
}

/// The typed contents of `word/comments.xml`.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct CT_Comments {
    pub comments: Vec<CT_Comment>,
    /// Namespace declarations and compatibility attributes from the root.
    pub root_attributes: Vec<(String, String)>,
    /// Unmodelled root children retained at comment boundaries.
    pub extra_xml: Vec<(usize, Vec<u8>)>,
}

#[derive(Default)]
pub(crate) struct CommentsReadFacts {
    pub(crate) comments: Vec<CommentReadFacts>,
    pub(crate) raws: Vec<Option<crate::document::WordSourceMap>>,
}

#[derive(Default)]
pub(crate) struct CommentReadFacts {
    pub(crate) paragraphs: Vec<(usize, crate::text::WordBlockSourceMaps)>,
    pub(crate) raws: Vec<Option<crate::document::WordSourceMap>>,
}

impl CT_Comments {
    pub fn new() -> Self {
        Self::default()
    }

    /// Parse a complete comments part.
    pub fn from_xml(xml: &[u8]) -> Result<Self> {
        Self::from_xml_in(xml, None)
    }

    #[doc(hidden)]
    pub fn from_xml_with_body_work(
        xml: &[u8],
        capture: &crate::document::ParseCaptureWork<'_>,
    ) -> Result<Self> {
        Self::from_xml_in(xml, Some(capture))
    }

    fn from_xml_in(
        xml: &[u8],
        inherited: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> Result<Self> {
        let admitted = crate::document::admit_reader_source(
            xml,
            crate::document::WordSourceReader::Part(crate::document::PartReaderKind::Comments),
        )?;
        let initial = if inherited.is_none() {
            admitted.body_capture()
        } else {
            None
        };
        let capture = inherited.or(initial.as_ref()).ok_or_else(|| {
            crate::OxmlError::InvalidValue("Body raw namespace accounting state unavailable".into())
        })?;
        let mut context = crate::document::WordParseContext {
            body_lexicals: None,
            namespace_read: None,
            cursor: Some(admitted.controls_for(xml)),
            capture: Some(capture),
        };
        let parsed = Self::from_xml_with_read_output(xml, &mut context, None)?;
        capture.admit_namespace(0)?;
        if let Some(initial) = &initial {
            initial.finish()?;
        }
        Ok(parsed)
    }

    pub(crate) fn from_xml_with_read_output(
        xml: &[u8],
        context: &mut crate::document::WordParseContext<'_, '_>,
        read_output: Option<&mut CommentsReadFacts>,
    ) -> Result<Self> {
        let mut pending = CommentsReadFacts::default();
        let mut reader = Reader::from_reader(xml);
        reader.config_mut().trim_text(true);
        let mut comments = Vec::new();
        let mut root_attributes = Vec::new();
        let mut extra_xml = Vec::new();
        let mut word_prefixes = Vec::new();
        let mut w14_prefixes = Vec::new();
        let mut saw_root = false;
        let mut buf = Vec::new();

        loop {
            let event_start = reader.buffer_position();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref element)) => {
                    let prefixes = word_prefixes_at(element, &word_prefixes, None)?;
                    let name = element.name();
                    if is_word_element(name.as_ref(), b"comments", &prefixes) {
                        root_attributes = capture_attributes(element, &[], &prefixes)?;
                        word_prefixes = prefixes.into_owned();
                        w14_prefixes = namespace_prefixes_at(element, &w14_prefixes, W14_NS)?;
                        saw_root = true;
                    } else if is_word_element(name.as_ref(), b"comment", &prefixes) {
                        let mut child_read = CommentReadFacts::default();
                        let comment = parse_comment(
                            &mut reader,
                            element,
                            &prefixes,
                            &w14_prefixes,
                            context,
                            read_output.as_ref().map(|_| &mut child_read),
                        )?;
                        comments.push(comment);
                        if read_output.is_some() {
                            pending.comments.push(child_read);
                        }
                    } else if saw_root {
                        let (raw, map) = if read_output.is_some() {
                            let (raw, input) = if let Some(cursor) = context.cursor.as_ref() {
                                cursor.capture_element(&mut reader, element, event_start)?
                            } else {
                                (capture_element(&mut reader, element)?, None)
                            };
                            (raw, input.map(|input| input.projection_parts().0.clone()))
                        } else {
                            (capture_element(&mut reader, element)?, None)
                        };
                        extra_xml.push((comments.len(), raw));
                        if read_output.is_some() {
                            pending.raws.push(map);
                        }
                    } else {
                        reader.read_to_end_into(name, &mut Vec::new())?;
                    }
                }
                Ok(Event::Empty(ref element)) => {
                    let prefixes = word_prefixes_at(element, &word_prefixes, None)?;
                    let name = element.name();
                    if is_word_element(name.as_ref(), b"comments", &prefixes) {
                        root_attributes = capture_attributes(element, &[], &prefixes)?;
                        w14_prefixes = namespace_prefixes_at(element, &w14_prefixes, W14_NS)?;
                        saw_root = true;
                    } else if is_word_element(name.as_ref(), b"comment", &prefixes) {
                        comments.push(parse_empty_comment(element, &prefixes)?);
                        if read_output.is_some() {
                            pending.comments.push(CommentReadFacts::default());
                        }
                    } else if saw_root {
                        let raw = capture_empty_element(element)?;
                        if read_output.is_some() {
                            pending.raws.push(
                                context
                                    .cursor
                                    .as_ref()
                                    .and_then(|cursor| {
                                        cursor.field_input(
                                            crate::document::CursorReadPosition::from_slice(
                                                &reader,
                                            ),
                                            event_start..reader.buffer_position(),
                                            &raw,
                                        )
                                    })
                                    .map(|input| input.projection_parts().0.clone()),
                            );
                        }
                        extra_xml.push((comments.len(), raw));
                    }
                }
                Ok(Event::Eof) => break,
                Err(error) => return Err(error.into()),
                _ => {}
            }
            buf.clear();
        }

        if !saw_root {
            return Err(OxmlError::MissingElement("comments root".to_owned()));
        }
        if let Some(capture) = context.capture {
            capture.admit_namespace(0)?;
        }
        if let Some(output) = read_output {
            *output = pending;
        }
        Ok(Self {
            comments,
            root_attributes,
            extra_xml,
        })
    }

    /// Serialize with fixed WordprocessingML prefixes and schema child order.
    pub fn to_xml(&self) -> Result<Vec<u8>> {
        self.to_xml_using(None)
    }

    #[doc(hidden)]
    pub fn to_xml_with_body_work(
        &self,
        capture: &crate::document::ParseCaptureWork<'_>,
    ) -> Result<Vec<u8>> {
        self.to_xml_using(Some(capture))
    }

    fn to_xml_using(
        &self,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> Result<Vec<u8>> {
        self.validate_writer()?;
        let mut writer = Writer::new(Vec::new());
        self.write_xml_in(&mut writer, None, capture)?;
        let mut xml = writer.into_inner();
        if let Some(capture) = capture {
            crate::text::declare_w14_on_part_root_with_body_work(&mut xml, capture)?;
        } else {
            declare_w14_on_part_root(&mut xml)?;
        }
        if let Some(capture) = capture {
            capture.admit_namespace(0)?;
        }
        Ok(xml)
    }

    pub(crate) fn validate_writer(&self) -> Result<()> {
        validate_writer_bindings(&self.root_attributes, "comments root")?;
        for (comment_index, comment) in self.comments.iter().enumerate() {
            validate_writer_bindings(
                &comment.extra_attributes,
                &format!("comment {comment_index}"),
            )?;
            for (paragraph_index, paragraph) in comment.paragraphs.iter().enumerate() {
                for (position, raw) in &paragraph.extra_xml {
                    if CT_P::raw_is_root_attributes(*position, raw) {
                        let mut reader = Reader::from_reader(raw.as_slice());
                        loop {
                            match reader.read_event()? {
                                Event::Start(start) | Event::Empty(start) => {
                                    validate_writer_bindings(
                                        &capture_attributes(&start, &[], &[])?,
                                        &format!(
                                            "comment {comment_index} paragraph {paragraph_index}"
                                        ),
                                    )?;
                                    break;
                                }
                                Event::Eof => break,
                                _ => {}
                            }
                        }
                    }
                }
                paragraph.validate_resource_limits()?;
            }
        }
        Ok(())
    }

    pub(crate) fn write_xml_in<W: Write>(
        &self,
        writer: &mut Writer<W>,
        mut work: Option<&mut crate::text::WordOperationWork>,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> Result<()> {
        if let Some(work) = work.as_deref_mut() {
            let mut fields = Vec::new();
            for comment in &self.comments {
                for paragraph in &comment.paragraphs {
                    fields.extend(paragraph.writer_field_roots());
                    fields.extend(
                        crate::text::ordered_normalization_children(paragraph)?
                            .into_iter()
                            .map(|(field, _)| field),
                    );
                }
            }
            work.register_original_fields(fields)?;
        }
        writer.write_event(Event::Decl(BytesDecl::new(
            "1.0",
            Some("UTF-8"),
            Some("yes"),
        )))?;

        // Retained root attributes keep their source order. The fixed `w` and
        // `w14` declarations are added ahead of them only when the source
        // lacks them, so a producer declaration listed in `mc:Ignorable`
        // stays on the root whether or not a paragraph id still uses it.
        let declared = |name: &str| {
            self.root_attributes
                .iter()
                .any(|(candidate, _)| candidate == name)
        };
        let mut root = BytesStart::new("w:comments");
        if !declared("xmlns:w") {
            root.push_attribute(("xmlns:w", W_NS));
        }
        if !declared("xmlns:w14")
            && self
                .comments
                .iter()
                .any(|comment| comment.paragraph_ids.iter().any(Option::is_some))
        {
            root.push_attribute(("xmlns:w14", W14_NS));
        }
        push_preserved_attributes(&mut root, &self.root_attributes);
        let _binding_scope = crate::text::emitted_root_binding_scope(&root, 0, true)?;
        writer.write_event(Event::Start(root))?;

        write_raw_at(writer, &self.extra_xml, 0)?;
        for (index, comment) in self.comments.iter().enumerate() {
            write_comment(writer, comment, work.as_deref_mut(), capture)?;
            write_raw_at(writer, &self.extra_xml, index + 1)?;
        }
        writer.write_event(Event::End(BytesEnd::new("w:comments")))?;
        Ok(())
    }
}

fn parse_comment(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    prefixes: &[String],
    inherited_w14_prefixes: &[String],
    context: &mut crate::document::WordParseContext<'_, '_>,
    mut read_output: Option<&mut CommentReadFacts>,
) -> Result<CT_Comment> {
    let (id, author, date, initials, extra_attributes) = comment_attributes(start, prefixes)?;
    let mut paragraphs = Vec::new();
    let mut paragraph_ids = Vec::new();
    let mut extra_xml = Vec::new();
    let w14_prefixes = namespace_prefixes_at(start, inherited_w14_prefixes, W14_NS)?;
    let mut buf = Vec::new();

    loop {
        let event_start = reader.buffer_position();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref element)) => {
                let child_prefixes = word_prefixes_at(element, prefixes, None)?;
                if is_word_element(element.name().as_ref(), b"p", &child_prefixes) {
                    let child_w14_prefixes = namespace_prefixes_at(element, &w14_prefixes, W14_NS)?;
                    paragraph_ids.push(namespace_attribute(
                        element,
                        b"paraId",
                        &child_w14_prefixes,
                    )?);
                    let mut extras = Vec::new();
                    let mut texts = Vec::new();
                    let mut maps = crate::text::WordBlockSourceMaps::default();
                    let paragraph = CT_P::from_xml_with_read_output(
                        reader,
                        &child_prefixes,
                        Some(element),
                        Some(crate::document::WordParseContext::paragraph_inputs(
                            &mut *context,
                        )),
                        crate::text::WordParagraphReadOutput {
                            extra_maps: read_output.as_ref().map(|_| &mut extras),
                            text_facts: read_output.as_ref().map(|_| &mut texts),
                            nested_maps: read_output.as_ref().map(|_| &mut maps),
                            ..Default::default()
                        },
                    )?;
                    if let Some(output) = read_output.as_deref_mut() {
                        maps.paragraph(extras);
                        maps.word_texts.push((
                            Vec::new(),
                            context
                                .cursor
                                .as_ref()
                                .and_then(|cursor| cursor.paragraph_word_facts(reader, texts)),
                        ));
                        output.paragraphs.push((paragraphs.len(), maps));
                    }
                    paragraphs.push(paragraph);
                } else {
                    let (raw, map) = if read_output.is_some() {
                        let (raw, input) = if let Some(cursor) = context.cursor.as_ref() {
                            cursor.capture_element(reader, element, event_start)?
                        } else {
                            (capture_element(reader, element)?, None)
                        };
                        (raw, input.map(|input| input.projection_parts().0.clone()))
                    } else {
                        (capture_element(reader, element)?, None)
                    };
                    extra_xml.push((paragraphs.len(), raw));
                    if let Some(output) = read_output.as_deref_mut() {
                        output.raws.push(map);
                    }
                }
            }
            Ok(Event::Empty(ref element)) => {
                let child_prefixes = word_prefixes_at(element, prefixes, None)?;
                if is_word_element(element.name().as_ref(), b"p", &child_prefixes) {
                    let child_w14_prefixes = namespace_prefixes_at(element, &w14_prefixes, W14_NS)?;
                    paragraph_ids.push(namespace_attribute(
                        element,
                        b"paraId",
                        &child_w14_prefixes,
                    )?);
                    paragraphs.push(CT_P::from_empty_root(element, &child_prefixes)?);
                } else {
                    let raw = capture_empty_element(element)?;
                    if let Some(output) = read_output.as_deref_mut() {
                        output.raws.push(
                            context
                                .cursor
                                .as_ref()
                                .and_then(|cursor| {
                                    cursor.field_input(
                                        crate::document::CursorReadPosition::from_slice(reader),
                                        event_start..reader.buffer_position(),
                                        &raw,
                                    )
                                })
                                .map(|input| input.projection_parts().0.clone()),
                        );
                    }
                    extra_xml.push((paragraphs.len(), raw));
                }
            }
            Ok(Event::End(ref element))
                if matches_local_name(element.name().as_ref(), b"comment") =>
            {
                break;
            }
            Ok(Event::Eof) => break,
            Err(error) => return Err(error.into()),
            _ => {}
        }
        buf.clear();
    }

    Ok(CT_Comment {
        id,
        author,
        date,
        initials,
        paragraphs,
        paragraph_ids,
        extra_attributes,
        extra_xml,
    })
}

fn parse_empty_comment(start: &BytesStart<'_>, prefixes: &[String]) -> Result<CT_Comment> {
    let (id, author, date, initials, extra_attributes) = comment_attributes(start, prefixes)?;
    Ok(CT_Comment {
        id,
        author,
        date,
        initials,
        paragraphs: Vec::new(),
        paragraph_ids: Vec::new(),
        extra_attributes,
        extra_xml: Vec::new(),
    })
}

type CommentAttributes = (
    i32,
    Option<String>,
    Option<String>,
    Option<String>,
    Vec<(String, String)>,
);

fn comment_attributes(start: &BytesStart<'_>, prefixes: &[String]) -> Result<CommentAttributes> {
    let prefixes = word_prefixes_at(start, prefixes, None)?;
    let id = required_i32_attribute(start, b"id", &prefixes)?;
    let author = word_attribute(start, b"author", &prefixes)?;
    let date = word_attribute(start, b"date", &prefixes)?;
    let initials = word_attribute(start, b"initials", &prefixes)?;
    let extra_attributes =
        capture_attributes(start, &[b"id", b"author", b"date", b"initials"], &prefixes)?;
    Ok((id, author, date, initials, extra_attributes))
}

fn required_i32_attribute(
    start: &BytesStart<'_>,
    local: &[u8],
    prefixes: &[String],
) -> Result<i32> {
    let value = word_attribute(start, local, prefixes)?.ok_or_else(|| {
        OxmlError::MissingElement(format!(
            "comment {} attribute",
            String::from_utf8_lossy(local)
        ))
    })?;
    value.parse().map_err(OxmlError::from)
}

fn word_attribute(
    start: &BytesStart<'_>,
    local: &[u8],
    prefixes: &[String],
) -> Result<Option<String>> {
    for attribute in start.attributes() {
        let attribute = attribute?;
        if is_word_attribute(attribute.key.as_ref(), local, prefixes) {
            return Ok(Some(
                attribute
                    .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())?
                    .into_owned(),
            ));
        }
    }
    Ok(None)
}

fn is_word_attribute(key: &[u8], local: &[u8], prefixes: &[String]) -> bool {
    let Some(separator) = key.iter().position(|byte| *byte == b':') else {
        return false;
    };
    key.get(separator + 1..) == Some(local)
        && prefixes
            .iter()
            .any(|prefix| prefix.as_bytes() == &key[..separator])
}

fn capture_attributes(
    start: &BytesStart<'_>,
    modelled: &[&[u8]],
    prefixes: &[String],
) -> Result<Vec<(String, String)>> {
    let mut attributes = Vec::new();
    for attribute in start.attributes() {
        let attribute = attribute?;
        if modelled
            .iter()
            .any(|local| is_word_attribute(attribute.key.as_ref(), local, prefixes))
        {
            continue;
        }
        let name = std::str::from_utf8(attribute.key.as_ref())?.to_owned();
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())?
            .into_owned();
        attributes.push((name, value));
    }
    Ok(attributes)
}

fn write_comment<W: Write>(
    writer: &mut Writer<W>,
    comment: &CT_Comment,
    mut work: Option<&mut crate::text::WordOperationWork>,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> Result<()> {
    let mut start = BytesStart::new("w:comment");
    if let Some(author) = &comment.author {
        push_attribute_value(&mut start, "w:author", author.as_str());
    }
    if let Some(date) = &comment.date {
        push_attribute_value(&mut start, "w:date", date.as_str());
    }
    if let Some(initials) = &comment.initials {
        push_attribute_value(&mut start, "w:initials", initials.as_str());
    }
    let mut id = itoa::Buffer::new();
    start.push_attribute(("w:id", id.format(comment.id)));
    push_preserved_attributes(&mut start, &comment.extra_attributes);
    let _comment_scope = crate::text::emitted_binding_scope(&start, false, false)?;
    writer.write_event(Event::Start(start))?;

    write_raw_at(writer, &comment.extra_xml, 0)?;
    for (index, paragraph) in comment.paragraphs.iter().enumerate() {
        let para_id = comment.paragraph_ids.get(index).and_then(Option::as_deref);
        if let Some(work) = work.as_deref_mut() {
            paragraph.write_xml_core_in(
                writer,
                para_id,
                &crate::text::PropertyReplayContext {
                    role: crate::text::XmlWriteRole::Publication,
                    original: None,
                    foreign_word_namespace: None,
                    emission: None,
                    capture,
                },
                work,
                None,
            )?;
        } else if let Some(capture) = capture {
            let mut word =
                crate::text::WordOperationWork::model_fields(paragraph.writer_field_roots())?;
            paragraph.write_xml_core_in(
                writer,
                para_id,
                &crate::text::PropertyReplayContext {
                    role: crate::text::XmlWriteRole::Publication,
                    original: None,
                    foreign_word_namespace: None,
                    emission: None,
                    capture: Some(capture),
                },
                &mut word,
                None,
            )?;
        } else {
            paragraph.to_xml_with_para_id(writer, para_id)?;
        }
        write_raw_at(writer, &comment.extra_xml, index + 1)?;
    }
    writer.write_event(Event::End(BytesEnd::new("w:comment")))?;
    Ok(())
}

fn validate_writer_bindings(attributes: &[(String, String)], location: &str) -> Result<()> {
    for (name, value) in attributes {
        let required = match name.as_str() {
            "xmlns:w" => W_NS,
            "xmlns:w14" => W14_NS,
            _ => continue,
        };
        if !oxml_core::xml::is_same_ooxml_namespace_str(value, required) {
            return Err(OxmlError::InvalidValue(format!(
                "{location}: fixed writer prefix {} has foreign namespace {value}",
                name.trim_start_matches("xmlns:")
            )));
        }
    }
    Ok(())
}

fn push_preserved_attributes(start: &mut BytesStart<'_>, attributes: &[(String, String)]) {
    for (name, value) in attributes {
        push_attribute_value(start, name.as_str(), value.as_str());
    }
}

fn namespace_prefixes_at(
    start: &BytesStart<'_>,
    inherited: &[String],
    namespace: &str,
) -> Result<Vec<String>> {
    let mut prefixes = inherited.to_vec();
    for attribute in start.attributes() {
        let attribute = attribute?;
        let name = attribute.key.as_ref();
        let prefix = if name == b"xmlns" {
            b"".as_slice()
        } else if let Some(prefix) = name.strip_prefix(b"xmlns:") {
            prefix
        } else {
            continue;
        };
        let prefix = std::str::from_utf8(prefix)?.to_owned();
        prefixes.retain(|candidate| candidate != &prefix);
        let value =
            attribute.decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())?;
        if oxml_core::xml::is_same_ooxml_namespace_str(value.as_ref(), namespace) {
            prefixes.push(prefix);
        }
    }
    Ok(prefixes)
}

fn namespace_attribute(
    start: &BytesStart<'_>,
    local: &[u8],
    prefixes: &[String],
) -> Result<Option<String>> {
    for attribute in start.attributes() {
        let attribute = attribute?;
        let key = attribute.key.as_ref();
        let Some(separator) = key.iter().position(|byte| *byte == b':') else {
            continue;
        };
        if key.get(separator + 1..) == Some(local)
            && prefixes
                .iter()
                .any(|prefix| prefix.as_bytes() == &key[..separator])
        {
            return Ok(Some(
                attribute
                    .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())?
                    .into_owned(),
            ));
        }
    }
    Ok(None)
}

fn write_raw_at<W: Write>(
    writer: &mut Writer<W>,
    extra_xml: &[(usize, Vec<u8>)],
    position: usize,
) -> Result<()> {
    for (at, raw) in extra_xml {
        if *at == position {
            writer.get_mut().write_all(raw)?;
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {

    #[test]
    fn f382_comment_namespace_publication_paths() {
        const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        fn raw_ids(xml: &[u8]) -> Vec<String> {
            let mut reader = quick_xml::NsReader::from_reader(xml);
            let mut buffer = Vec::new();
            let mut result = Vec::new();
            loop {
                match reader.read_event_into(&mut buffer).unwrap() {
                    quick_xml::events::Event::Start(element)
                    | quick_xml::events::Event::Empty(element)
                        if element.local_name().as_ref() == b"hyperlink" =>
                    {
                        for attribute in element.attributes().map(|a| a.unwrap()) {
                            let (namespace, local) =
                                reader.resolver().resolve_attribute(attribute.key);
                            if local.as_ref() == b"id"
                                && matches!(namespace, quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(uri)) if uri == R.as_bytes())
                            {
                                result.push(
                                    attribute
                                        .decoded_and_normalized_value(
                                            quick_xml::XmlVersion::Implicit1_0,
                                            element.decoder(),
                                        )
                                        .unwrap()
                                        .into_owned(),
                                );
                            }
                        }
                    }
                    quick_xml::events::Event::Eof => break,
                    _ => {}
                }
                buffer.clear();
            }
            result
        }
        fn shared_publishers() {
            const W: &str = crate::namespace::W_NS;
            const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            // Each occupied prefix is actually used by a preserved root attribute.
            // A namespace-only declaration may legitimately be omitted by RootAttributePlan.
            let paragraph_xml = format!(
                r#"<w:p xmlns:w="{W}" xmlns:r="urn:F382-r-shadow" xmlns:rr="{R}" xmlns:rdocxR="urn:F382-r0" xmlns:rdocxR1="urn:F382-r1" xmlns:rdocxW="urn:F382-w0" xmlns:rdocxW1="urn:F382-w1" w:rsidR="01020304" r:kept="keep-r" rdocxR:kept="keep-r0" rdocxR1:kept="keep-r1" rdocxW:kept="keep-w0" rdocxW1:kept="keep-w1"><q:hyperlink xmlns:q="{W}" xmlns:w="urn:F382-word-shadow" rr:id="rIdFirst"><q:r><q:t>first</q:t></q:r></q:hyperlink><w:hyperlink rr:id="rIdSibling"><w:r><w:t>sibling</w:t></w:r></w:hyperlink></w:p>"#
            );
            let paragraph = crate::text::CT_P::from_xml_fragment(paragraph_xml.as_bytes()).unwrap();
            assert_eq!(paragraph.hyperlinks.len(), 2);
            assert_eq!(paragraph.hyperlinks[0].rel_id.as_deref(), Some("rIdFirst"));
            assert_eq!(
                paragraph.hyperlinks[1].rel_id.as_deref(),
                Some("rIdSibling")
            );
            assert_eq!(paragraph.text(), "firstsibling");
            let mut writer = quick_xml::Writer::new(Vec::new());
            let mut root = quick_xml::events::BytesStart::new("publisher");
            root.push_attribute(("xmlns:w", W));
            writer
                .write_event(quick_xml::events::Event::Start(root.clone()))
                .unwrap();
            {
                let _scope = crate::text::emitted_root_binding_scope(&root, 0, false).unwrap();
                paragraph.to_xml(&mut writer).unwrap();
            }
            writer
                .write_event(quick_xml::events::Event::End(
                    quick_xml::events::BytesEnd::new("publisher"),
                ))
                .unwrap();
            let standalone = writer.into_inner();
            let body = crate::document::CT_Document::from_xml(
                format!(
                    r#"<w:document xmlns:w="{W}"><w:body>{paragraph_xml}</w:body></w:document>"#
                )
                .as_bytes(),
            )
            .unwrap()
            .to_xml()
            .unwrap();
            let table = crate::document::CT_Document::from_xml(
                format!(r#"<w:document xmlns:w="{W}"><w:body><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{paragraph_xml}</w:tc></w:tr></w:tbl></w:body></w:document>"#).as_bytes()
            ).unwrap().to_xml().unwrap();
            let header = crate::header_footer::CT_HdrFtr::from_xml(
                format!(r#"<w:hdr xmlns:w="{W}">{paragraph_xml}</w:hdr>"#).as_bytes(),
            )
            .unwrap()
            .to_xml_header()
            .unwrap();
            let footer = crate::header_footer::CT_HdrFtr::from_xml(
                format!(r#"<w:ftr xmlns:w="{W}">{paragraph_xml}</w:ftr>"#).as_bytes(),
            )
            .unwrap()
            .to_xml_footer()
            .unwrap();
            let footnote = crate::footnotes::CT_Footnotes::from_xml(
                format!(r#"<w:footnotes xmlns:w="{W}"><w:footnote w:id="2">{paragraph_xml}</w:footnote></w:footnotes>"#).as_bytes()
            ).unwrap().to_xml_footnotes().unwrap();
            let endnote = crate::footnotes::CT_Footnotes::from_xml(
                format!(r#"<w:endnotes xmlns:w="{W}"><w:endnote w:id="2">{paragraph_xml}</w:endnote></w:endnotes>"#).as_bytes()
            ).unwrap().to_xml_endnotes().unwrap();
            for (label, output) in [
                ("standalone", standalone),
                ("body", body),
                ("table", table),
                ("header", header),
                ("footer", footer),
                ("footnote", footnote),
                ("endnote", endnote),
            ] {
                oxml_core::xml::validate_strict_xml_1_0(&output).unwrap();
                let mut reader = quick_xml::NsReader::from_reader(output.as_slice());
                let mut buffer = Vec::new();
                let mut starts = Vec::new();
                let mut ends = Vec::new();
                let mut ids = Vec::new();
                let mut text = String::new();
                let mut opaque = Vec::new();
                loop {
                    match reader.read_event_into(&mut buffer).unwrap() {
                        quick_xml::events::Event::Start(element)
                        | quick_xml::events::Event::Empty(element) => {
                            let (namespace, local) =
                                reader.resolver().resolve_element(element.name());
                            let word = matches!(namespace, quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(uri)) if uri == W.as_bytes());
                            let hyperlink = word && local.as_ref() == b"hyperlink";
                            if hyperlink {
                                starts.push(
                                    String::from_utf8(element.name().as_ref().to_vec()).unwrap(),
                                );
                            }
                            for attribute in
                                element.attributes().map(|attribute| attribute.unwrap())
                            {
                                let (namespace, local) =
                                    reader.resolver().resolve_attribute(attribute.key);
                                let value = attribute
                                    .decoded_and_normalized_value(
                                        quick_xml::XmlVersion::Implicit1_0,
                                        element.decoder(),
                                    )
                                    .unwrap()
                                    .into_owned();
                                if hyperlink && local.as_ref() == b"id" {
                                    assert!(
                                        matches!(namespace, quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(uri)) if uri == R.as_bytes()),
                                        "{label} actual Relationship id namespace"
                                    );
                                    ids.push((
                                        String::from_utf8(attribute.key.as_ref().to_vec()).unwrap(),
                                        value.clone(),
                                    ));
                                }
                                if word
                                    && element.local_name().as_ref() == b"p"
                                    && local.as_ref() == b"kept"
                                {
                                    let quick_xml::name::ResolveResult::Bound(
                                        quick_xml::name::Namespace(uri),
                                    ) = namespace
                                    else {
                                        panic!("{label} opaque attribute lost binding");
                                    };
                                    opaque.push((String::from_utf8(uri.to_vec()).unwrap(), value));
                                }
                            }
                        }
                        quick_xml::events::Event::End(element)
                            if element.local_name().as_ref() == b"hyperlink" =>
                        {
                            let (namespace, _) = reader.resolver().resolve_element(element.name());
                            assert!(
                                matches!(namespace, quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(uri)) if uri == W.as_bytes()),
                                "{label} actual close namespace"
                            );
                            ends.push(String::from_utf8(element.name().as_ref().to_vec()).unwrap());
                        }
                        quick_xml::events::Event::Text(value) => {
                            text.push_str(&value.decode().unwrap())
                        }
                        quick_xml::events::Event::Eof => break,
                        _ => {}
                    }
                    buffer.clear();
                }
                assert_eq!(
                    starts,
                    ["rdocxW2:hyperlink", "w:hyperlink"],
                    "{label} collision and following sibling scope"
                );
                assert_eq!(ends, starts, "{label} retained exact start/end plan");
                assert_eq!(
                    ids,
                    [
                        ("rdocxR2:id".into(), "rIdFirst".into()),
                        ("rdocxR2:id".into(), "rIdSibling".into())
                    ],
                    "{label} qualified own ids"
                );
                assert_eq!(text, "firstsibling", "{label} actual scalar/order");
                opaque.sort();
                let mut expected = vec![
                    ("urn:F382-r-shadow".into(), "keep-r".into()),
                    ("urn:F382-r0".into(), "keep-r0".into()),
                    ("urn:F382-r1".into(), "keep-r1".into()),
                    ("urn:F382-w0".into(), "keep-w0".into()),
                    ("urn:F382-w1".into(), "keep-w1".into()),
                ];
                expected.sort();
                assert_eq!(opaque, expected, "{label} real root attribute bindings");
                println!("F382 subcase L-NONEMPTY publisher {label} PASS");
            }
        }
        let mut failures = Vec::new();
        let rows = [
            (
                "L-ROOT",
                format!(r#"xmlns:r="{R}""#),
                String::new(),
                String::new(),
                "r",
                "<w:r><w:t>one</w:t></w:r>",
                true,
            ),
            (
                "L-LOCAL",
                String::new(),
                String::new(),
                format!(r#"xmlns:r="{R}""#),
                "r",
                "<w:r><w:t>one</w:t></w:r>",
                true,
            ),
            (
                "L-ALIAS",
                format!(r#"xmlns:rr="{R}" xmlns:r="urn:foreign""#),
                String::new(),
                String::new(),
                "rr",
                "<w:r><w:t>one</w:t></w:r>",
                true,
            ),
            (
                "L-SHADOW",
                format!(r#"xmlns:r="{R}""#),
                "xmlns:r=\"urn:foreign\"".into(),
                format!(r#"xmlns:rr="{R}""#),
                "rr",
                "<w:r><w:t>one</w:t></w:r>",
                true,
            ),
            (
                "L-FOREIGN",
                "xmlns:r=\"urn:foreign\"".into(),
                String::new(),
                String::new(),
                "r",
                "<w:r><w:t>one</w:t></w:r>",
                false,
            ),
            (
                "L-EMPTY",
                format!(r#"xmlns:r="{R}""#),
                String::new(),
                String::new(),
                "r",
                "",
                true,
            ),
            (
                "L-NONEMPTY",
                format!(r#"xmlns:r="{R}""#),
                String::new(),
                String::new(),
                "r",
                "<w:r><w:t>one</w:t></w:r><w:r><w:t>two</w:t></w:r>",
                true,
            ),
            (
                "L-PRESERVED",
                format!(r#"xmlns:r="{R}" xmlns:x="urn:opaque""#),
                String::new(),
                String::new(),
                "r",
                "<w:ins w:id='7' w:author='F382'><w:r><w:t>revision</w:t></w:r></w:ins><x:opaque x:value='kept'/>",
                true,
            ),
        ];
        for (label, root, comment, hyperlink, prefix, payload, qualified) in rows {
            let observation = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
                let raw = format!(
                    r#"<w:comments xmlns:w="{}" {root}><w:comment w:id="1" {comment}><w:p><w:hyperlink {hyperlink} {prefix}:id="rIdF382" w:tooltip="F382">{payload}</w:hyperlink><w:r><w:t>outside</w:t></w:r></w:p></w:comment></w:comments>"#,
                    crate::namespace::W_NS
                );
                let mut parsed = super::CT_Comments::from_xml(raw.as_bytes()).unwrap();
                if label == "L-EMPTY" {
                    assert!(
                        parsed.comments[0].paragraphs[0].hyperlinks.is_empty(),
                        "zero-run source stays in the actual raw carrier"
                    );
                    assert_eq!(raw_ids(raw.as_bytes()), ["rIdF382"]);
                    let paragraph = &mut parsed.comments[0].paragraphs[0];
                    assert!(
                        paragraph
                            .extra_xml
                            .iter()
                            .any(|(_, raw)| String::from_utf8_lossy(raw).contains("hyperlink"))
                    );
                    let boundary = paragraph.runs.len();
                    paragraph.hyperlinks.push(crate::text::HyperlinkSpan {
                        rel_id: Some("rIdModeledEmpty".into()),
                        anchor: None,
                        tooltip: None,
                        doc_location: None,
                        run_start: boundary,
                        run_end: boundary,
                        extra_attributes: Vec::new(),
                        extra_xml: Vec::new(),
                        preserved_raw_before: None,
                    });
                    let output = parsed.to_xml().unwrap();
                    println!("F382 {label} XML {}", String::from_utf8_lossy(&output));
                    assert_eq!(raw_ids(&output), ["rIdF382", "rIdModeledEmpty"]);
                    let again = super::CT_Comments::from_xml(&output).unwrap();
                    assert_eq!(again.comments[0].paragraphs[0].text(), "outside");
                    println!("F382 {label} PASS");
                    return;
                }
                assert_eq!(
                    parsed.comments[0].paragraphs[0].hyperlinks.len(),
                    1,
                    "{label} admitted hyperlink"
                );
                assert_eq!(
                    parsed.comments[0].paragraphs[0].hyperlinks[0]
                        .rel_id
                        .as_deref(),
                    qualified.then_some("rIdF382"),
                    "{label} input qualified premise"
                );
                let output = parsed.to_xml().unwrap();
                println!("F382 {label} XML {}", String::from_utf8_lossy(&output));
                let again = super::CT_Comments::from_xml(&output).unwrap();
                assert_eq!(
                    again.comments[0].paragraphs[0].hyperlinks.len(),
                    1,
                    "{label} output hyperlink"
                );
                assert_eq!(
                    again.comments[0].paragraphs[0].hyperlinks[0]
                        .rel_id
                        .as_deref(),
                    qualified.then_some("rIdF382"),
                    "{label} qualified id survives publication"
                );
                assert_eq!(
                    again.comments[0].paragraphs[0].text(),
                    parsed.comments[0].paragraphs[0].text(),
                    "{label} scalar/order unchanged"
                );
                if label == "L-NONEMPTY" {
                    shared_publishers();
                }
                if label == "L-PRESERVED" {
                    assert!(
                        parsed.comments[0].paragraphs[0].hyperlinks[0]
                            .preserved_raw_before
                            .is_some()
                    );
                    assert!(
                        String::from_utf8_lossy(&output).contains("<x:opaque x:value='kept'/>")
                    );
                }
                if !qualified {
                    assert!(String::from_utf8_lossy(&output).contains("r:id=\"rIdF382\""));
                }
                if label == "L-ALIAS" {
                    assert_eq!(raw.matches(" xmlns:r=\"urn:foreign\"").count(), 1);
                    let alias_only = raw.replacen(" xmlns:r=\"urn:foreign\"", "", 1);
                    let missing_preferred =
                        super::CT_Comments::from_xml(alias_only.as_bytes()).unwrap();
                    assert!(
                        !missing_preferred
                            .root_attributes
                            .iter()
                            .any(|(name, _)| name == "xmlns:r")
                    );
                    assert_eq!(
                        missing_preferred.comments[0].paragraphs[0].hyperlinks[0]
                            .rel_id
                            .as_deref(),
                        Some("rIdF382")
                    );
                    let output = missing_preferred.to_xml().unwrap();
                    println!(
                        "F382 subcase L-ALIAS missing-preferred XML {}",
                        String::from_utf8_lossy(&output)
                    );
                    let again = super::CT_Comments::from_xml(&output).unwrap();
                    let hyperlink = &again.comments[0].paragraphs[0].hyperlinks[0];
                    assert_eq!(hyperlink.rel_id.as_deref(), Some("rIdF382"));
                    assert!(
                        hyperlink
                            .extra_attributes
                            .iter()
                            .any(|(name, uri)| name == "xmlns:r" && uri == R),
                        "actually absent preferred r receives its own emitted declaration"
                    );
                    assert_eq!(
                        again.comments[0].paragraphs[0].text(),
                        missing_preferred.comments[0].paragraphs[0].text()
                    );
                    println!("F382 subcase L-ALIAS missing-preferred PASS");
                }
                println!("F382 {label} PASS");
            }));
            if observation.is_err() {
                failures.push(label);
            }
        }
        let emission = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            let raw = format!(
                r#"<w:p xmlns:w="{}" xmlns:r="urn:foreign" xmlns:rdocxR="urn:occupied0" xmlns:rdocxR1="urn:occupied1" xmlns:rdocxW="urn:word-occupied0" xmlns:rdocxW1="urn:word-occupied1"><q:hyperlink xmlns:w="urn:word-shadow" xmlns:q="{}" xmlns:rr="{R}" rr:id="rIdF382"><q:r><q:t>field-emission</q:t></q:r></q:hyperlink><w:r><w:t>tail</w:t></w:r></w:p>"#,
                crate::namespace::W_NS,
                crate::namespace::W_NS
            );
            let paragraph = crate::text::CT_P::from_xml_fragment(raw.as_bytes()).unwrap();
            assert_eq!(paragraph.hyperlinks[0].rel_id.as_deref(), Some("rIdF382"));
            let mut work =
                crate::text::WordOperationWork::model_fields(paragraph.writer_field_roots())
                    .unwrap();
            let emission = work.field_xml_emission();
            let mut writer = quick_xml::Writer::new(Vec::new());
            let mut root = quick_xml::events::BytesStart::new("w:comments");
            root.push_attribute(("xmlns:w", crate::namespace::W_NS));
            root.push_attribute(("xmlns:r", "urn:foreign"));
            root.push_attribute(("xmlns:rdocxR", "urn:occupied0"));
            root.push_attribute(("xmlns:rdocxR1", "urn:occupied1"));
            root.push_attribute(("xmlns:rdocxW", "urn:word-occupied0"));
            root.push_attribute(("xmlns:rdocxW1", "urn:word-occupied1"));
            writer
                .write_event(quick_xml::events::Event::Start(root.clone()))
                .unwrap();
            let _scope = crate::text::emitted_root_binding_scope(&root, 0, false).unwrap();
            let mut comment = quick_xml::events::BytesStart::new("w:comment");
            comment.push_attribute(("w:id", "1"));
            writer
                .write_event(quick_xml::events::Event::Start(comment))
                .unwrap();
            paragraph
                .write_xml_core_in(
                    &mut writer,
                    None,
                    &crate::text::PropertyReplayContext {
                        role: crate::text::XmlWriteRole::Publication,
                        original: None,
                        foreign_word_namespace: None,
                        emission: Some(&emission),
                        capture: None,
                    },
                    &mut work,
                    None,
                )
                .unwrap();
            writer
                .write_event(quick_xml::events::Event::End(
                    quick_xml::events::BytesEnd::new("w:comment"),
                ))
                .unwrap();
            writer
                .write_event(quick_xml::events::Event::End(
                    quick_xml::events::BytesEnd::new("w:comments"),
                ))
                .unwrap();
            let output = writer.into_inner();
            println!("F382 L-EMISSION XML {}", String::from_utf8_lossy(&output));
            oxml_core::xml::validate_strict_xml_1_0(&output).unwrap();
            let again_comments = super::CT_Comments::from_xml(&output).unwrap();
            let again = &again_comments.comments[0].paragraphs[0];
            assert_eq!(again.hyperlinks[0].rel_id.as_deref(), Some("rIdF382"));
            assert_eq!(again.text(), paragraph.text());
            assert!(
                String::from_utf8_lossy(&output).contains("rdocxR2:id=\"rIdF382\""),
                "inherited fallback slots remain occupied"
            );
            assert!(
                String::from_utf8_lossy(&output).contains("<rdocxW2:hyperlink "),
                "actual inherited Word fallback slots stay occupied"
            );
            assert!(
                String::from_utf8_lossy(&output).contains("</rdocxW2:hyperlink>"),
                "the qualified Word close uses the same W2 start plan"
            );
            println!("F382 L-EMISSION PASS");
        }));
        if emission.is_err() {
            failures.push("L-EMISSION");
        }
        let restoration = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            struct RefusingWriter;
            impl std::io::Write for RefusingWriter {
                fn write(&mut self, _: &[u8]) -> std::io::Result<usize> {
                    Err(std::io::Error::other("F382 ordinary writer refusal"))
                }
                fn flush(&mut self) -> std::io::Result<()> {
                    Ok(())
                }
            }
            struct UnwindingWriter;
            impl std::io::Write for UnwindingWriter {
                fn write(&mut self, _: &[u8]) -> std::io::Result<usize> {
                    panic!("F382 ordinary writer unwind")
                }
                fn flush(&mut self) -> std::io::Result<()> {
                    Ok(())
                }
            }
            let mut parent = quick_xml::events::BytesStart::new("host");
            parent.push_attribute(("xmlns:r", "urn:parent"));
            let mut physical_parent = quick_xml::Writer::new(Vec::new());
            physical_parent
                .write_event(quick_xml::events::Event::Start(parent.clone()))
                .unwrap();
            let _parent = crate::text::emitted_binding_scope(&parent, true, false).unwrap();
            let before = crate::text::emitted_bindings()
                .bindings()
                .into_iter()
                .map(|(a, b)| (a.to_owned(), b.to_owned()))
                .collect::<Vec<_>>();
            let parsed = super::CT_Comments::from_xml(format!(r#"<w:comments xmlns:w="{}"><w:comment w:id="1" xmlns:r="{R}"><w:p/></w:comment></w:comments>"#, crate::namespace::W_NS).as_bytes()).unwrap();
            let comment = &parsed.comments[0];
            super::write_comment(&mut quick_xml::Writer::new(Vec::new()), comment, None, None)
                .unwrap();
            assert!(
                super::write_comment(
                    &mut quick_xml::Writer::new(RefusingWriter),
                    comment,
                    None,
                    None
                )
                .is_err()
            );
            assert!(
                std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| super::write_comment(
                    &mut quick_xml::Writer::new(UnwindingWriter),
                    comment,
                    None,
                    None
                )))
                .is_err()
            );
            let after = crate::text::emitted_bindings()
                .bindings()
                .into_iter()
                .map(|(a, b)| (a.to_owned(), b.to_owned()))
                .collect::<Vec<_>>();
            assert_eq!(
                before, after,
                "actual emitted scope restored after success, Err and unwind"
            );
            println!("F382 L-RESTORE PASS");
        }));
        if restoration.is_err() {
            failures.push("L-RESTORE");
        }
        assert!(failures.is_empty(), "F382 lower failed rows: {failures:?}");
    }
    #[test]
    fn issue434_comments_root_refuses_foreign_canonical_bindings() {
        for (prefix, namespace) in [("w", crate::namespace::W_NS), ("w14", super::W14_NS)] {
            let raw = format!(
                r#"<d:comments xmlns:d="{}" xmlns:x="{}" xmlns:{prefix}="urn:producer"><d:comment d:id="0"><d:p x:paraId="12345678"><d:r><d:t>x</d:t></d:r></d:p></d:comment><{prefix}:opaque/></d:comments>"#,
                crate::namespace::W_NS,
                namespace
            );
            let comments = super::CT_Comments::from_xml(raw.as_bytes()).unwrap();
            assert!(
                comments.to_xml().is_err(),
                "must not rebind foreign canonical {prefix}"
            );
        }
    }

    #[test]
    fn issue434_comments_owned_destinations_refuse_foreign_original_bindings() {
        for inner in [
            r#"<d:comment xmlns:w="urn:producer" d:id="0"><d:p><d:r><d:t>x</d:t></d:r></d:p></d:comment>"#,
            r#"<d:comment d:id="0"><d:p xmlns:w14="urn:producer" w14:opaque="keep" x:paraId="12345678"><d:r><d:t>x</d:t></d:r></d:p></d:comment>"#,
        ] {
            let raw = format!(
                r#"<d:comments xmlns:d="{}" xmlns:x="{}">{inner}</d:comments>"#,
                crate::namespace::W_NS,
                super::W14_NS
            );
            let comments = super::CT_Comments::from_xml(raw.as_bytes()).unwrap();
            assert!(
                comments.to_xml().is_err(),
                "must inspect original owned destination: {inner}"
            );
        }
    }

    #[test]
    fn issue434_comments_valid_aliases_and_unused_local_declarations_stay_supported() {
        let raw = format!(
            r#"<d:comments xmlns:d="{}" xmlns:x="{}" xmlns:producer="urn:producer"><d:comment d:id="0"><d:p xmlns:w14="urn:unused" x:paraId="12345678"><d:r><d:t>x</d:t></d:r></d:p><producer:opaque/></d:comment></d:comments>"#,
            crate::namespace::W_NS,
            super::W14_NS
        );
        let comments = super::CT_Comments::from_xml(raw.as_bytes()).unwrap();
        let output = comments.to_xml().unwrap();
        let again = super::CT_Comments::from_xml(&output).unwrap();
        assert_eq!(
            again.comments[0].paragraph_ids,
            [Some("12345678".to_owned())]
        );
        assert_eq!(again.comments[0].paragraphs[0].text(), "x");
        let output = String::from_utf8(output).unwrap();
        assert!(output.contains("<producer:opaque"));
        assert!(output.contains("urn:producer"));
        assert!(
            !output.contains("Ignorable"),
            "ordinary serialization must not author MC"
        );
        assert!(!output.contains("annotationRef"));
    }

    use super::*;

    #[test]
    fn comments_accept_aliases_and_write_fixed_prefixes_in_schema_order() {
        let xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<x:comments xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:ext="urn:producer" ext:root="kept"><ext:before/><x:comment ext:item="kept" x:id="7" x:author="Ada" x:date="2026-08-17T10:00:00Z" x:initials="AL"><ext:beforeParagraph/><x:p><x:r><x:t>Review this</x:t></x:r></x:p><ext:afterParagraph/></x:comment><ext:after/></x:comments>"#;

        let comments = CT_Comments::from_xml(xml).expect("aliased comments should parse");
        assert_eq!(comments.comments.len(), 1);
        assert_eq!(comments.comments[0].id, 7);
        assert_eq!(comments.comments[0].author.as_deref(), Some("Ada"));
        assert_eq!(comments.comments[0].initials.as_deref(), Some("AL"));
        assert_eq!(comments.comments[0].paragraphs[0].text(), "Review this");

        let output = String::from_utf8(comments.to_xml().expect("comments should serialize"))
            .expect("comments XML should be UTF-8");
        assert!(output.contains("<w:comments"));
        assert!(output.contains(
            r#"<w:comment w:author="Ada" w:date="2026-08-17T10:00:00Z" w:initials="AL" w:id="7""#
        ));
        assert!(output.contains("<ext:beforeParagraph/><w:p>"));
        assert!(output.contains("</w:p><ext:afterParagraph/>"));
        assert!(output.contains("<ext:before/><w:comment"));
        assert!(output.contains("</w:comment><ext:after/>"));
        assert!(output.contains(r#"ext:root="kept""#));
        assert!(output.contains(r#"ext:item="kept""#));
    }

    #[test]
    fn a_retained_text_identity_stays_bound_without_a_paragraph_identity() {
        // The root declares `w14` for an authored paragraph identity only, so
        // a paragraph that carries `w14:textId` alone relies on the check of
        // the written part.
        let xml = br#"<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:comment w:id="1"><w:p w14:textId="5E6F7A8B"><w:r><w:t>thread</w:t></w:r></w:p></w:comment></w:comments>"#;
        let comments = CT_Comments::from_xml(xml).unwrap();
        let output = comments.to_xml().unwrap();
        let reparsed = CT_Comments::from_xml(&output)
            .unwrap_or_else(|error| panic!("{error}: {}", String::from_utf8_lossy(&output)));
        assert_eq!(reparsed.to_xml().unwrap(), output);
    }

    #[test]
    fn malformed_comment_id_is_rejected() {
        let xml = br#"<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="not-a-number"><w:p/></w:comment></w:comments>"#;
        assert!(CT_Comments::from_xml(xml).is_err());
    }

    #[test]
    fn paragraph_ids_follow_the_bound_extension_namespace() {
        let xml = br#"<x:comments xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:p14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:ext="urn:producer"><x:comment x:id="1"><x:p p14:paraId="0000000A" ext:paraId="foreign"><x:r><x:t>thread</x:t></x:r></x:p></x:comment></x:comments>"#;
        let comments = CT_Comments::from_xml(xml).unwrap();
        assert_eq!(
            comments.comments[0].paragraph_ids[0].as_deref(),
            Some("0000000A")
        );
        let output = String::from_utf8(comments.to_xml().unwrap()).unwrap();
        assert!(output.contains("w14:paraId=\"0000000A\""));
        assert!(!output.contains("w14:paraId=\"foreign\""));
    }

    /// #160: an empty Word comments root that lists `w14` in `mc:Ignorable`
    /// lost the `w14` declaration once a comment without a paragraph id was
    /// written into it, and the kept declarations moved behind `xmlns:w`.
    #[test]
    fn rewritten_root_keeps_its_declarations_in_source_order() {
        let comment = |para_id: Option<&str>| {
            let mut paragraph = CT_P::new();
            paragraph.add_run("note");
            CT_Comment {
                id: 0,
                author: Some("Ada".to_owned()),
                date: None,
                initials: None,
                paragraphs: vec![paragraph],
                paragraph_ids: vec![para_id.map(str::to_owned)],
                extra_attributes: Vec::new(),
                extra_xml: Vec::new(),
            }
        };
        let word_root = concat!(
            r#"<w:comments xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
            r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
            r#"xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" "#,
            r#"mc:Ignorable="w14 w15">"#,
        );
        let mut comments = CT_Comments::from_xml(word_root.replace('>', "/>").as_bytes()).unwrap();
        comments.comments.push(comment(None));
        let output = String::from_utf8(comments.to_xml().unwrap()).unwrap();
        assert!(
            output.contains(&format!("{word_root}<w:comment ")),
            "{output}"
        );

        // Declarations the serializer needs and the source lacks come first.
        let aliased_root = concat!(
            r#"<comments xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
            r#"xmlns:p14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
            r#"mc:Ignorable="p14"/>"#,
        );
        let mut comments = CT_Comments::from_xml(aliased_root.as_bytes()).unwrap();
        comments.comments.push(comment(Some("0000000A")));
        let output = String::from_utf8(comments.to_xml().unwrap()).unwrap();
        let expected = concat!(
            r#"<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
            r#"xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
            r#"xmlns:p14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
            r#"mc:Ignorable="p14"><w:comment "#,
        );
        assert!(output.contains(expected), "{output}");
    }
}
