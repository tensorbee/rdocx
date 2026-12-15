//! Raw XML capture utilities for preserving unknown elements during round-trip.

use quick_xml::events::{BytesStart, Event};
use quick_xml::{Reader, Writer};
use std::ops::Range;

use crate::error::Result;

/// Capture a full XML subtree (from after the start tag through the matching end tag)
/// and return it as raw bytes. The returned bytes include the start tag, all children,
/// and the end tag.
pub fn capture_element<R: std::io::BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
) -> Result<Vec<u8>> {
    Ok(capture_element_in(reader, start, None, None)?.0)
}

/// Capture with numeric copy ranges from this same live reader input.
/// Unmapped output gaps are generated. Unproved modes preserve capture behavior
/// and return no transcript rather than creating a new parsing refusal.
#[doc(hidden)]
#[allow(clippy::type_complexity)] // Exact approved transport tuple, no public type.
pub fn capture_element_with_source_ranges(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    input: &[u8],
    opening: Range<usize>,
) -> Result<(Vec<u8>, Option<Vec<(Range<usize>, Range<usize>)>>)> {
    let ranges = CaptureSourceRanges::begin(reader, start, input, opening, None);
    capture_element_in(reader, start, ranges, Some(|input| *input))
}

/// Capture the original bytes even when an optional source-range allocation fails.
#[doc(hidden)]
#[allow(clippy::type_complexity)] // Keep the original capture error outside optional metadata.
pub fn capture_element_with_deferred_source_ranges(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    input: &[u8],
    opening: Range<usize>,
) -> Result<(
    Vec<u8>,
    std::io::Result<Option<Vec<(Range<usize>, Range<usize>)>>>,
)> {
    let refusal = std::cell::Cell::new(None);
    let ranges = CaptureSourceRanges::begin(reader, start, input, opening, Some(&refusal));
    let (bytes, ranges) = capture_element_in(reader, start, ranges, Some(|input| *input))?;
    Ok((
        bytes,
        match refusal.get() {
            Some(kind) => Err(std::io::Error::from(kind)),
            None => Ok(ranges),
        },
    ))
}

struct CaptureSourceRanges<'a> {
    input: &'a [u8],
    refusal: Option<&'a std::cell::Cell<Option<std::io::ErrorKind>>>,
    reader_offset: usize,
    trim_start: bool,
    trim_end: bool,
    pieces: Vec<(Range<usize>, Range<usize>)>,
}

impl<'a> CaptureSourceRanges<'a> {
    fn position(&self, consumed: u64, remaining: &[u8]) -> Option<usize> {
        let consumed = usize::try_from(consumed).ok()?;
        let position = consumed.checked_add(self.reader_offset)?;
        (self.input.len().checked_sub(position) == Some(remaining.len())
            && (self.input.as_ptr() as usize).checked_add(position)
                == Some(remaining.as_ptr() as usize))
        .then_some(position)
    }

    fn begin(
        reader: &Reader<&[u8]>,
        start: &BytesStart<'_>,
        input: &'a [u8],
        opening: Range<usize>,
        refusal: Option<&'a std::cell::Cell<Option<std::io::ErrorKind>>>,
    ) -> Option<Self> {
        let config = reader.config();
        if config.expand_empty_elements {
            return None;
        }
        // Reader initialization can remove a BOM without adding it to the
        // logical buffer_position. Prove its exact displacement in this input.
        let physical = input.len().checked_sub(reader.get_ref().len())?;
        let offset = physical.checked_sub(usize::try_from(reader.buffer_position()).ok()?)?;
        if offset != 0 && !(offset == 3 && input.starts_with(b"\xef\xbb\xbf")) {
            return None;
        }
        let mut ranges = Self {
            input,
            refusal,
            reader_offset: offset,
            trim_start: config.trim_text_start,
            trim_end: config.trim_text_end,
            pieces: Vec::new(),
        };
        if ranges.position(reader.buffer_position(), reader.get_ref())? != opening.end
            || opening.start > opening.end
            || !ranges.record(&Event::Start(start.borrow()), opening, 0)
        {
            return None;
        }
        Some(ranges)
    }

    fn push(&mut self, source: Range<usize>, output: Range<usize>) {
        if source.is_empty() {
            return;
        }
        if let Some((previous_source, previous_output)) = self.pieces.last_mut()
            && previous_source.end == source.start
            && previous_output.end == output.start
        {
            previous_source.end = source.end;
            previous_output.end = output.end;
        } else {
            if let Some(refusal) = self.refusal {
                if refusal.get().is_some() {
                    return;
                }
                if self.pieces.try_reserve(1).is_err() {
                    refusal.set(Some(std::io::ErrorKind::OutOfMemory));
                    return;
                }
            }
            self.pieces.push((source, output));
        }
    }

    fn record(&mut self, event: &Event<'_>, mut source: Range<usize>, output: usize) -> bool {
        let Some(mut raw) = self.input.get(source.clone()) else {
            return false;
        };
        let payload: &[u8] = event;
        let whitespace = |byte: &u8| matches!(byte, b' ' | b'\t' | b'\r' | b'\n');
        // QuickXML physically skips leading whitespace before dispatch. One
        // consumed window may therefore include that prefix and the next tag.
        if self.trim_start {
            let skipped = raw.iter().take_while(|byte| whitespace(byte)).count();
            source.start += skipped;
            raw = &raw[skipped..];
        }
        match event {
            Event::Eof => true,
            Event::Text(_) => {
                let end = if self.trim_end {
                    raw.iter()
                        .rposition(|byte| !whitespace(byte))
                        .map_or(0, |at| at + 1)
                } else {
                    raw.len()
                };
                if raw.get(..end) != Some(payload) {
                    return false;
                }
                let Some(produced_end) = output.checked_add(payload.len()) else {
                    return false;
                };
                self.push(source.start..source.start + end, output..produced_end);
                true
            }
            Event::End(_) => {
                let Some(name_end) = 2usize.checked_add(payload.len()) else {
                    return false;
                };
                if raw.len() <= name_end
                    || !raw.starts_with(b"</")
                    || !raw.ends_with(b">")
                    || raw.get(2..name_end) != Some(payload)
                    || !raw[name_end..raw.len() - 1]
                        .iter()
                        .all(|byte| matches!(byte, b' ' | b'\t' | b'\r' | b'\n'))
                {
                    return false;
                }
                let Some(end) = output.checked_add(name_end) else {
                    return false;
                };
                self.push(source.start..source.start + name_end, output..end);
                self.push(source.end - 1..source.end, end..end + 1);
                true
            }
            Event::DocType(_) => {
                let Some(start) = raw.len().checked_sub(payload.len() + 1) else {
                    return false;
                };
                if !raw.ends_with(b">") || raw.get(start..raw.len() - 1) != Some(payload) {
                    return false;
                }
                let Some(at) = output.checked_add(10) else {
                    return false;
                };
                self.push(source.start + start..source.end - 1, at..at + payload.len());
                self.push(
                    source.end - 1..source.end,
                    at + payload.len()..at + payload.len() + 1,
                );
                true
            }
            _ => {
                let (prefix, suffix): (&[u8], &[u8]) = match event {
                    Event::Start(_) => (b"<", b">"),
                    Event::Empty(_) => (b"<", b"/>"),

                    Event::CData(_) => (b"<![CDATA[", b"]]>"),
                    Event::Comment(_) => (b"<!--", b"-->"),
                    Event::PI(_) | Event::Decl(_) => (b"<?", b"?>"),
                    Event::GeneralRef(_) => (b"&", b";"),
                    Event::Text(_) | Event::End(_) | Event::DocType(_) | Event::Eof => {
                        return false;
                    }
                };
                let Some(length) = prefix
                    .len()
                    .checked_add(payload.len())
                    .and_then(|length| length.checked_add(suffix.len()))
                else {
                    return false;
                };
                if raw.len() != length
                    || !raw.starts_with(prefix)
                    || !raw.ends_with(suffix)
                    || raw.get(prefix.len()..length - suffix.len()) != Some(payload)
                {
                    return false;
                }
                let Some(end) = output.checked_add(length) else {
                    return false;
                };
                self.push(source, output..end);
                true
            }
        }
    }
}

#[allow(clippy::type_complexity)] // Same concrete plain/mapped capture result.
fn capture_element_in<R: std::io::BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
    mut ranges: Option<CaptureSourceRanges<'_>>,
    remaining: Option<fn(&R) -> &[u8]>,
) -> Result<(Vec<u8>, Option<Vec<(Range<usize>, Range<usize>)>>)> {
    let mut output = Vec::new();
    if let Some(hint) = start.len().checked_add(2) {
        let _ = output.try_reserve(hint);
    }
    let mut writer = Writer::new(output);

    // Write the start tag
    let emitted = Event::Start(start.borrow());
    #[cfg(test)]
    tests::observe_capture_payload(start.as_ref(), &emitted);
    writer.write_event(emitted)?;

    // Track nesting depth for the tag name
    let tag_name = start.name().as_ref().to_vec();
    let mut depth = 1u32;
    let mut buf = Vec::new();

    let position = |ranges: &CaptureSourceRanges<'_>, reader: &Reader<R>| {
        ranges.position(reader.buffer_position(), remaining?(reader.get_ref()))
    };
    loop {
        let before = ranges.as_ref().and_then(|ranges| position(ranges, reader));
        let event = reader.read_event_into(&mut buf);
        if let Some(current) = ranges.as_mut() {
            let proved = if let (Some(before), Ok(event), Some(after)) =
                (before, event.as_ref(), position(current, reader))
            {
                current.record(event, before..after, writer.get_ref().len())
            } else {
                false
            };
            if !proved {
                ranges = None;
            }
        }
        match event {
            Ok(Event::Start(ref e)) => {
                if e.name().as_ref() == tag_name {
                    depth += 1;
                }
                let emitted = Event::Start(e.borrow());
                #[cfg(test)]
                tests::observe_capture_payload(e.as_ref(), &emitted);
                writer.write_event(emitted)?;
            }
            Ok(Event::End(ref e)) => {
                if e.name().as_ref() == tag_name {
                    depth -= 1;
                }
                let emitted = Event::End(e.borrow());
                #[cfg(test)]
                tests::observe_capture_payload(e.as_ref(), &emitted);
                writer.write_event(emitted)?;
                if depth == 0 {
                    break;
                }
            }
            Ok(Event::Empty(ref e)) => {
                let emitted = Event::Empty(e.borrow());
                #[cfg(test)]
                tests::observe_capture_payload(e.as_ref(), &emitted);
                writer.write_event(emitted)?;
            }
            Ok(Event::Text(ref e)) => {
                let emitted = Event::Text(e.borrow());
                #[cfg(test)]
                tests::observe_capture_payload(e.as_ref(), &emitted);
                writer.write_event(emitted)?;
            }
            Ok(Event::CData(ref e)) => {
                let emitted = Event::CData(e.borrow());
                #[cfg(test)]
                tests::observe_capture_payload(e.as_ref(), &emitted);
                writer.write_event(emitted)?;
            }
            Ok(Event::Comment(ref e)) => {
                let emitted = Event::Comment(e.borrow());
                #[cfg(test)]
                tests::observe_capture_payload(e.as_ref(), &emitted);
                writer.write_event(emitted)?;
            }
            Ok(Event::PI(ref e)) => {
                let emitted = Event::PI(e.borrow());
                #[cfg(test)]
                tests::observe_capture_payload(e.as_ref(), &emitted);
                writer.write_event(emitted)?;
            }
            Ok(Event::Decl(ref e)) => {
                let emitted = Event::Decl(e.borrow());
                #[cfg(test)]
                tests::observe_capture_payload(e.as_ref(), &emitted);
                writer.write_event(emitted)?;
            }
            Ok(Event::DocType(ref e)) => {
                let emitted = Event::DocType(e.borrow());
                #[cfg(test)]
                tests::observe_capture_payload(e.as_ref(), &emitted);
                writer.write_event(emitted)?;
            }
            // Entity references are their own event since quick-xml 0.41;
            // re-emit them verbatim so captured markup round-trips unchanged.
            Ok(Event::GeneralRef(ref e)) => {
                let emitted = Event::GeneralRef(e.borrow());
                #[cfg(test)]
                tests::observe_capture_payload(e.as_ref(), &emitted);
                writer.write_event(emitted)?;
            }
            Ok(Event::Eof) => break,
            Err(e) => return Err(e.into()),
        }
        buf.clear();
    }

    Ok((writer.into_inner(), ranges.map(|ranges| ranges.pieces)))
}

/// Capture an empty (self-closing) element as raw bytes.
pub fn capture_empty_element(e: &BytesStart) -> Result<Vec<u8>> {
    let mut writer = Writer::new(Vec::new());
    writer.write_event(Event::Empty(e.to_owned()))?;
    Ok(writer.into_inner())
}

#[cfg(test)]
mod tests {
    use super::*;

    thread_local! {
        static CAPTURE_COPIES: std::cell::RefCell<Option<Vec<usize>>> = const {
            std::cell::RefCell::new(None)
        };
    }

    pub(super) fn observe_capture_payload(original: &[u8], emitted: &Event<'_>) {
        let written: &[u8] = emitted;
        CAPTURE_COPIES.with(|slot| {
            if let Some(copies) = slot.borrow_mut().as_mut() {
                copies.push(if original.as_ptr() == written.as_ptr() {
                    0
                } else {
                    written.len()
                });
            }
        });
    }

    #[test]
    fn fx303_borrowed_events_keep_capture_transcript() {
        let expected = "<r xmlns:q='urn:q'><q:item a='é'/>Text&amp;&#65;<![CDATA[μ]]><!--kept--><?pi kept?><r>nested</r></r>";
        let mut all_copies = Vec::new();
        for bom in [false, true] {
            for trim in [false, true] {
                let xml =
                    format!("{}{}tail", if bom { "\u{feff}" } else { "" }, expected).into_bytes();
                let mut reader = Reader::from_reader(xml.as_slice());
                reader.config_mut().trim_text(trim);
                let start = match reader.read_event().unwrap() {
                    Event::Start(start) => start,
                    other => panic!("{other:?}"),
                };
                let opening_end = reader.buffer_position() as usize + usize::from(bom) * 3;
                CAPTURE_COPIES.with(|slot| *slot.borrow_mut() = Some(Vec::new()));
                let (captured, ranges) = capture_element_with_source_ranges(
                    &mut reader,
                    &start,
                    &xml,
                    usize::from(bom) * 3..opening_end,
                )
                .unwrap();
                let copies = CAPTURE_COPIES.with(|slot| slot.borrow_mut().take().unwrap());
                assert_eq!(captured, expected.as_bytes());
                let ranges = ranges.expect("actual same input must retain its source transcript");
                assert!(!ranges.is_empty());
                for (source, output) in ranges {
                    assert_eq!(&xml[source], &captured[output]);
                }
                assert!(
                    matches!(reader.read_event().unwrap(), Event::Text(text) if text.as_ref() == b"tail")
                );
                assert!(copies.len() >= 10);
                all_copies.extend(copies);
            }
        }
        // EOF keeps the existing partial result instead of introducing a refusal.
        let mut reader = Reader::from_reader(b"<r><x/>partial".as_slice());
        let Event::Start(start) = reader.read_event().unwrap() else {
            panic!("opening tag")
        };
        assert_eq!(
            capture_element(&mut reader, &start).unwrap(),
            b"<r><x/>partial"
        );
        let mut reader = Reader::from_reader(b"<r><x></r>".as_slice());
        let Event::Start(start) = reader.read_event().unwrap() else {
            panic!("opening tag")
        };
        assert!(
            capture_element(&mut reader, &start)
                .unwrap_err()
                .to_string()
                .contains("expected")
        );
        eprintln!("F303 exact semantics complete before copied-byte gate");
        assert_eq!(
            all_copies.iter().sum::<usize>(),
            0,
            "capture must emit the actual borrowed event payload"
        );
    }

    #[test]
    fn mapped_capture_preserves_all_event_bytes_and_normalized_copy_ranges() {
        let xml = b"<?xml version=\"1.0\"?><root><!doctype   sample><item value='one'/><!--note--><![CDATA[cdata]]><?pi kept?>line\r\n&amp;&#65;<root>nested</root ></root >tail";
        let mut plain = Reader::from_reader(xml.as_slice());
        let mut mapped = Reader::from_reader(xml.as_slice());
        let (root, opening) = loop {
            let before = mapped.buffer_position() as usize;
            if let Event::Start(root) = mapped.read_event().unwrap() {
                break (root, before);
            }
        };
        let plain_root = loop {
            if let Event::Start(root) = plain.read_event().unwrap() {
                break root;
            }
        };
        let end = mapped.buffer_position() as usize;
        let (output, pieces) =
            super::capture_element_with_source_ranges(&mut mapped, &root, xml, opening..end)
                .unwrap();
        assert_eq!(
            output,
            super::capture_element(&mut plain, &plain_root).unwrap()
        );
        assert_eq!(output, b"<root><!DOCTYPE sample><item value='one'/><!--note--><![CDATA[cdata]]><?pi kept?>line\r\n&amp;&#65;<root>nested</root></root>");
        assert_eq!(mapped.buffer_position(), plain.buffer_position());
        assert_eq!(*mapped.get_ref(), b"tail");
        let pieces = pieces.expect("default same-input capture is proved");
        assert!(pieces.len() >= 3);
        for (source, produced) in &pieces {
            assert_eq!(&xml[source.clone()], &output[produced.clone()]);
        }
        assert!(
            pieces
                .windows(2)
                .all(|pair| pair[0].0.end <= pair[1].0.start && pair[0].1.end <= pair[1].1.start)
        );
        let keyword = output
            .windows(10)
            .position(|bytes| bytes == b"<!DOCTYPE ")
            .unwrap();
        assert!(
            pieces
                .iter()
                .all(|(_, range)| range.end <= keyword || range.start >= keyword + 10)
        );
        assert!(pieces.iter().any(|(source, _)| {
            xml[source.clone()]
                .windows(6)
                .any(|bytes| bytes == b"sample")
        }));
    }

    #[test]
    fn mapped_capture_trim_windows_preserve_skipped_and_payload_whitespace_policy() {
        for (start, end) in [(false, false), (true, false), (false, true), (true, true)] {
            for xml in [
                b"<root> \n <item/> \t </root>tail".as_slice(),
                b"<root> a &amp; b <![CDATA[ kept ]]>&#65; </root>",
                b"<root>   ",
                b"<root>   </root>",
            ] {
                let mut plain = Reader::from_reader(xml);
                let mut mapped = Reader::from_reader(xml);
                for reader in [&mut plain, &mut mapped] {
                    reader.config_mut().trim_text_start = start;
                    reader.config_mut().trim_text_end = end;
                }
                let Event::Start(root) = mapped.read_event().unwrap() else {
                    unreachable!()
                };
                let Event::Start(old_root) = plain.read_event().unwrap() else {
                    unreachable!()
                };
                let opening_end = mapped.buffer_position() as usize;
                let (actual, pieces) = super::capture_element_with_source_ranges(
                    &mut mapped,
                    &root,
                    xml,
                    0..opening_end,
                )
                .unwrap();
                assert_eq!(
                    actual,
                    super::capture_element(&mut plain, &old_root).unwrap()
                );
                assert_eq!(mapped.buffer_position(), plain.buffer_position());
                for (source, output) in pieces.expect("actual0.41 trimmed windows") {
                    assert_eq!(&xml[source], &actual[output]);
                }
            }
        }
    }

    #[test]
    fn mapped_capture_unknown_modes_and_wrong_backing_keep_plain_results() {
        let xml = b"<root>  left <item/> right  </root>tail";
        for mode in 0..4 {
            let mut plain = Reader::from_reader(xml.as_slice());
            let mut mapped = Reader::from_reader(xml.as_slice());
            if mode == 0 {
                plain.config_mut().trim_text(true);
                mapped.config_mut().trim_text(true);
            }
            if mode == 1 {
                plain.config_mut().expand_empty_elements = true;
                mapped.config_mut().expand_empty_elements = true;
            }
            let Event::Start(root) = mapped.read_event().unwrap() else {
                unreachable!()
            };
            let Event::Start(old_root) = plain.read_event().unwrap() else {
                unreachable!()
            };
            let end = mapped.buffer_position() as usize;
            let copied = xml.to_vec();
            let input = if mode == 2 {
                copied.as_slice()
            } else {
                xml.as_slice()
            };
            let opening = if mode == 3 { 1..end } else { 0..end };
            let (output, ranges) =
                super::capture_element_with_source_ranges(&mut mapped, &root, input, opening)
                    .unwrap();
            assert_eq!(
                output,
                super::capture_element(&mut plain, &old_root).unwrap()
            );
            if mode == 0 {
                assert!(ranges.is_some(), "proved trim mode");
            } else {
                assert!(ranges.is_none(), "mode {mode}");
            }
            assert_eq!(mapped.buffer_position(), plain.buffer_position());
        }
    }

    #[test]
    fn mapped_capture_preserves_eof_errors_depth_and_bom_coordinates() {
        for xml in [
            b"<root><root/>unfinished".as_slice(),
            b"<root><item></root>",
            b"<root>&unfinished",
            b"<root><root>nested</root></root>after",
        ] {
            let mut plain = Reader::from_reader(xml);
            let mut mapped = Reader::from_reader(xml);
            let Event::Start(root) = mapped.read_event().unwrap() else {
                unreachable!()
            };
            let Event::Start(old_root) = plain.read_event().unwrap() else {
                unreachable!()
            };
            let end = mapped.buffer_position() as usize;
            let actual = super::capture_element_with_source_ranges(&mut mapped, &root, xml, 0..end);
            let expected = super::capture_element(&mut plain, &old_root);
            match (actual, expected) {
                (Ok((actual, _)), Ok(expected)) => assert_eq!(actual, expected),
                (Err(actual), Err(expected)) => {
                    assert_eq!(actual.to_string(), expected.to_string())
                }
                (actual, expected) => {
                    panic!("capture result mismatch: {actual:?} versus {expected:?}")
                }
            }
            assert_eq!(mapped.buffer_position(), plain.buffer_position());
        }
        let xml = b"\xef\xbb\xbf<root>input</root>";
        let mut reader = Reader::from_reader(xml.as_slice());
        let Event::Start(root) = reader.read_event().unwrap() else {
            unreachable!()
        };
        let end = reader.buffer_position() as usize + 3;
        let (output, ranges) =
            super::capture_element_with_source_ranges(&mut reader, &root, xml, 3..end).unwrap();
        assert_eq!(output, b"<root>input</root>");
        for (source, produced) in ranges.expect("explicit actual BOM displacement") {
            assert_eq!(&xml[source], &output[produced]);
        }
    }

    #[test]
    fn capture_simple_element() {
        let xml = r#"<root><child>text</child><sibling/></root>"#;
        let mut reader = Reader::from_str(xml);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();

        // Read past <root>
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) if e.name().as_ref() == b"child" => {
                    let captured = capture_element(&mut reader, e).unwrap();
                    let s = String::from_utf8(captured).unwrap();
                    assert!(s.contains("<child>"));
                    assert!(s.contains("text"));
                    assert!(s.contains("</child>"));
                    return;
                }
                _ => {}
            }
            buf.clear();
        }
    }

    #[test]
    fn capture_empty() {
        let xml = r#"<item attr="val"/>"#;
        let mut reader = Reader::from_str(xml);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();

        loop {
            if let Ok(Event::Empty(ref e)) = reader.read_event_into(&mut buf) {
                let captured = capture_empty_element(e).unwrap();
                let s = String::from_utf8(captured).unwrap();
                assert!(s.contains("item"));
                assert!(s.contains("attr"));
                return;
            }
            buf.clear();
        }
    }

    #[test]
    fn capture_nested_element() {
        let xml = r#"<outer><inner><deep>data</deep></inner></outer>"#;
        let mut reader = Reader::from_str(xml);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) if e.name().as_ref() == b"outer" => {
                    let captured = capture_element(&mut reader, e).unwrap();
                    let s = String::from_utf8(captured).unwrap();
                    assert!(s.contains("<outer>"));
                    assert!(s.contains("<inner>"));
                    assert!(s.contains("<deep>"));
                    assert!(s.contains("data"));
                    assert!(s.contains("</deep>"));
                    assert!(s.contains("</inner>"));
                    assert!(s.contains("</outer>"));
                    return;
                }
                _ => {}
            }
            buf.clear();
        }
    }

    #[test]
    fn unmodelled_subtree_is_preserved_byte_for_byte() {
        let xml = br#"<root><x:item x:id="7"><x:child>one &amp; two</x:child><!--note--></x:item></root>"#;
        let mut reader = Reader::from_reader(xml.as_slice());
        let mut buf = Vec::new();

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) if e.name().as_ref() == b"x:item" => {
                    assert_eq!(
                        capture_element(&mut reader, e).unwrap(),
                        br#"<x:item x:id="7"><x:child>one &amp; two</x:child><!--note--></x:item>"#
                    );
                    return;
                }
                Ok(Event::Eof) => panic!("no unmodelled subtree"),
                _ => {}
            }
            buf.clear();
        }
    }
}
