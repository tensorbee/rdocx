//! OPC Package reader and writer for ZIP-based OOXML packages.

use std::borrow::Cow;
#[cfg(debug_assertions)]
use std::cell::Cell;
use std::collections::{HashMap, HashSet};
use std::io::{Read, Seek, SeekFrom, Write};
use std::path::{Path, PathBuf};
use std::sync::Arc;

use zip::ZipWriter;
use zip::read::ZipArchive;
use zip::write::SimpleFileOptions;

use crate::content_types::ContentTypes;
use crate::error::{OpcError, Result};
use crate::relationship::{Relationships, rel_types};

#[cfg(debug_assertions)]
#[derive(Default)]
struct PackageWorkObservation {
    active: bool,
    generation: u64,
    rows: [[u64; 4]; 8],
    totals: [u64; 4],
    invalid: bool,
}
#[cfg(debug_assertions)]
std::thread_local! {
    static PACKAGE_WORK_OBSERVATION: std::cell::RefCell<PackageWorkObservation> = std::cell::RefCell::new(PackageWorkObservation::default());
}
#[cfg(debug_assertions)]
pub(crate) fn enter_package_work(row: usize, extent: usize) -> Option<u64> {
    PACKAGE_WORK_OBSERVATION.with(|state| {
        let mut state = state.borrow_mut();
        if !state.active {
            return None;
        }
        for column in [0, 3] {
            if let Some(value) = state.rows[row][column].checked_add(1) {
                state.rows[row][column] = value;
            } else {
                state.invalid = true;
            }
        }
        let _ = extent;
        Some(state.generation)
    })
}
#[cfg(debug_assertions)]
pub(crate) fn leave_package_work(row: usize, generation: Option<u64>, ok: bool) {
    PACKAGE_WORK_OBSERVATION.with(|state| {
        let mut state = state.borrow_mut();
        if !state.active || generation.is_none() {
            return;
        }
        if generation != Some(state.generation) {
            state.invalid = true;
            return;
        }
        let column = if ok { 1 } else { 2 };
        if let Some(value) = state.rows[row][column].checked_add(1) {
            state.rows[row][column] = value;
        } else {
            state.invalid = true;
        }
        if let Some(value) = state.rows[row][3].checked_sub(1) {
            state.rows[row][3] = value;
        } else {
            state.invalid = true;
        }
    });
}
#[cfg(debug_assertions)]
#[derive(Default)]
struct MetadataParseObservation {
    active: bool,
    generation: u64,
    rows: [[u64; 4]; 2],
    totals: [u64; 2],
    invalid: bool,
}
#[cfg(debug_assertions)]
std::thread_local! {
    static METADATA_PARSE_OBSERVATION: std::cell::RefCell<MetadataParseObservation> = std::cell::RefCell::new(MetadataParseObservation::default());
}
#[cfg(debug_assertions)]
pub(crate) fn enter_metadata_parse(row: usize, extent: usize) -> Option<u64> {
    METADATA_PARSE_OBSERVATION.with(|state| {
        let mut state = state.borrow_mut();
        if !state.active {
            return None;
        }
        for column in [0, 3] {
            if let Some(value) = state.rows[row][column].checked_add(1) {
                state.rows[row][column] = value;
            } else {
                state.invalid = true;
            }
        }
        if let Some(value) = u64::try_from(extent)
            .ok()
            .and_then(|extent| state.totals[row].checked_add(extent))
        {
            state.totals[row] = value;
        } else {
            state.invalid = true;
        }
        Some(state.generation)
    })
}
#[cfg(debug_assertions)]
pub(crate) fn leave_metadata_parse(row: usize, generation: Option<u64>, ok: bool) {
    METADATA_PARSE_OBSERVATION.with(|state| {
        let mut state = state.borrow_mut();
        if !state.active || generation.is_none() {
            return;
        }
        if generation != Some(state.generation) {
            state.invalid = true;
            return;
        }
        let column = if ok { 1 } else { 2 };
        if let Some(value) = state.rows[row][column].checked_add(1) {
            state.rows[row][column] = value;
        } else {
            state.invalid = true;
        }
        if let Some(value) = state.rows[row][3].checked_sub(1) {
            state.rows[row][3] = value;
        } else {
            state.invalid = true;
        }
    });
}
#[cfg(debug_assertions)]
fn package_work_extent(slot: usize, amount: usize) {
    PACKAGE_WORK_OBSERVATION.with(|state| {
        let mut state = state.borrow_mut();
        if !state.active {
            return;
        }
        if let Some(value) = u64::try_from(amount)
            .ok()
            .and_then(|amount| state.totals[slot].checked_add(amount))
        {
            state.totals[slot] = value;
        } else {
            state.invalid = true;
        }
    });
}
#[cfg(debug_assertions)]
std::thread_local! {
    static PACKAGE_CLONE_OBSERVATION: std::cell::RefCell<(bool, [u64; 2], bool)> = const { std::cell::RefCell::new((false, [0; 2], false)) };
}
#[cfg(debug_assertions)]
fn note_package_clone(completed: bool) {
    PACKAGE_CLONE_OBSERVATION.with(|state| {
        let mut state = state.borrow_mut();
        if !state.0 {
            return;
        }
        let slot = usize::from(completed);
        if let Some(value) = state.1[slot].checked_add(1) {
            state.1[slot] = value;
        } else {
            state.2 = true;
        }
    });
}

const EOCD_SIGNATURE: [u8; 4] = [0x50, 0x4b, 0x05, 0x06];
const ZIP64_EOCD_LOCATOR_SIGNATURE: [u8; 4] = [0x50, 0x4b, 0x06, 0x07];
const ZIP64_EOCD_SIGNATURE: [u8; 4] = [0x50, 0x4b, 0x06, 0x06];
const MAX_ZIP_COMMENT_LEN: u64 = u16::MAX as u64;
const EOCD_LEN: u64 = 22;
const ZIP64_EOCD_LOCATOR_LEN: u64 = 20;
const MIN_ZIP64_EOCD_LEN: u64 = 56;
const ZIP_TAIL_LEN: u64 =
    MAX_ZIP_COMMENT_LEN + EOCD_LEN + ZIP64_EOCD_LOCATOR_LEN + MIN_ZIP64_EOCD_LEN;

/// A single part within the OPC package.
#[derive(Debug, Clone)]
pub struct PackagePart {
    /// Part name (URI), e.g. "/word/document.xml"
    pub name: String,
    /// Raw bytes of the part content
    pub data: Vec<u8>,
}

#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ContentTypesSource {
    xml: Vec<u8>,
    content_types: ContentTypes,
}

struct SerializedPackage<'a> {
    content_types: Vec<u8>,
    package_relationships: Vec<u8>,
    part_relationships: Vec<(String, Vec<u8>)>,
    parts: Vec<(&'a str, &'a [u8])>,
}

/// Resource limits applied while expanding an OPC ZIP archive.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PackageReadLimits {
    pub max_entries: usize,
    pub max_part_uncompressed_bytes: u64,
    pub max_total_uncompressed_bytes: u64,
}

impl PackageReadLimits {
    pub const UNBOUNDED: Self = Self {
        max_entries: usize::MAX,
        max_part_uncompressed_bytes: u64::MAX,
        max_total_uncompressed_bytes: u64::MAX,
    };
}

/// Optional ceiling on the retained compressed-entry rows of one package.
/// Exceeding it declines retention and keeps ordinary writing. It is not an
/// input limit.
const COMPRESSED_ENTRY_RETENTION_LIMIT: usize = 32 * 1024 * 1024;
/// Local header 30, central header 46 and end record 22 bytes of a one-entry
/// archive with no extra field, comment, alignment or ZIP64 record.
const ONE_ENTRY_ARCHIVE_OVERHEAD: usize = 98;
/// Filename extension and media type pairs whose ordinary parts are Stored.
const STORED_MEDIA: [(&str, &str); 8] = [
    ("png", "image/png"),
    ("jpg", "image/jpeg"),
    ("jpeg", "image/jpeg"),
    ("gif", "image/gif"),
    ("webp", "image/webp"),
    ("tif", "image/tiff"),
    ("tiff", "image/tiff"),
    ("mp4", "video/mp4"),
];

/// An in-memory representation of an OPC package (ZIP archive).
#[cfg_attr(not(debug_assertions), derive(Clone))]
pub struct OpcPackage {
    /// Content types from `[Content_Types].xml`
    pub content_types: ContentTypes,
    /// Package-level relationships from `_rels/.rels`
    pub package_rels: Relationships,
    /// Part-level relationships keyed by the part they belong to.
    /// Key is the part name (e.g. "/word/document.xml"),
    /// value is the parsed relationships.
    pub part_rels: HashMap<String, Relationships>,
    /// All parts keyed by their URI (e.g. "/word/document.xml"). The bytes
    /// are shared, so cloning a package copies pointers, not part content.
    pub parts: HashMap<String, Arc<Vec<u8>>>,
    content_types_source: Option<ContentTypesSource>,
    /// Set only by a byte read or a reread of such a package. A hand-built
    /// package is not a baseline, and reread then uses the ZIP.
    trusted_baseline: bool,
    /// Optional retained one-entry archives, sorted by exact output entry
    /// name. Each was proved equal to the ordinary writer's output for the
    /// part as read. It is never authority: a write requalifies every row
    /// against the current bytes, method and options before raw copying it.
    compressed_entries: Vec<(String, Arc<Vec<u8>>)>,
}

// The derived view, unchanged by the optional compressed rows.
impl std::fmt::Debug for OpcPackage {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("OpcPackage")
            .field("content_types", &self.content_types)
            .field("package_rels", &self.package_rels)
            .field("part_rels", &self.part_rels)
            .field("parts", &self.parts)
            .field("content_types_source", &self.content_types_source)
            .field("trusted_baseline", &self.trusted_baseline)
            .finish()
    }
}

/// An operation-local immutable index over the package's authored part names.
///
/// Aliases retain their lexical original-key winner. Payloads and relationship
/// records are borrowed from the package. Drop the view before public mutation.
#[doc(hidden)]
pub struct PackageLookup<'a> {
    package: &'a OpcPackage,
    part_keys: Vec<(String, &'a String)>,
    relationship_keys: Vec<(String, &'a String)>,
}

fn lookup_original_key<'a>(keys: &[(String, &'a String)], identity: &str) -> Option<&'a String> {
    let index = keys.partition_point(|(key, _)| {
        #[cfg(test)]
        tests::observe_lookup_work(7, 1, 8, key.len() + identity.len());
        key.as_str() < identity
    });
    let (key, original) = keys.get(index)?;
    #[cfg(test)]
    tests::observe_lookup_work(7, 1, 8, key.len() + identity.len());
    (key == identity).then_some(*original)
}

fn compare_lookup_keys(left: &(String, &String), right: &(String, &String)) -> std::cmp::Ordering {
    #[cfg(test)]
    tests::observe_lookup_work(5, 1, 6, left.0.len() + right.0.len());
    left.0.cmp(&right.0).then_with(|| {
        #[cfg(test)]
        tests::observe_lookup_work(5, 1, 6, left.1.len() + right.1.len());
        left.1.cmp(right.1)
    })
}

impl<'a> PackageLookup<'a> {
    pub fn get_part(&self, name: &str) -> Option<&'a [u8]> {
        let Some(identity) = try_part_identity(name) else {
            return self.package.get_part(name);
        };
        let original = lookup_original_key(&self.part_keys, &identity)?;
        self.package
            .parts
            .get(original)
            .map(|bytes| bytes.as_slice())
    }

    pub fn get_part_shared(&self, name: &str) -> Option<&'a Arc<Vec<u8>>> {
        let Some(identity) = try_part_identity(name) else {
            return self.package.get_part_shared(name);
        };
        let original = lookup_original_key(&self.part_keys, &identity)?;
        self.package.parts.get(original)
    }

    pub fn contains_part(&self, name: &str) -> bool {
        let Some(identity) = try_part_identity(name) else {
            return self.package.contains_part(name);
        };
        lookup_original_key(&self.part_keys, &identity).is_some()
    }

    pub fn get_part_rels(&self, name: &str) -> Option<&'a Relationships> {
        let Some(identity) = try_part_identity(name) else {
            return self.package.get_part_rels(name);
        };
        let original = lookup_original_key(&self.relationship_keys, &identity)?;
        self.package.part_rels.get(original)
    }
}

#[cfg(debug_assertions)]
impl Clone for OpcPackage {
    fn clone(&self) -> Self {
        note_package_clone(false);
        let cloned = Self {
            content_types: self.content_types.clone(),
            package_rels: self.package_rels.clone(),
            part_rels: self.part_rels.clone(),
            parts: self.parts.clone(),
            content_types_source: self.content_types_source.clone(),
            trusted_baseline: self.trusted_baseline,
            compressed_entries: self.compressed_entries.clone(),
        };
        note_package_clone(true);
        cloned
    }
}

impl OpcPackage {
    /// Borrow a fallibly allocated immutable lookup inventory for one read phase.
    ///
    /// Allocation decline leaves the package unchanged and callers use the
    /// original getters. Direct public map mutation remains supported between
    /// these immutable scopes.
    #[doc(hidden)]
    pub fn try_lookup(&self) -> Option<PackageLookup<'_>> {
        #[cfg(test)]
        if tests::FAIL_LOOKUP_ALLOCATION.get() {
            return None;
        }
        let mut part_keys = Vec::new();
        let capacity = self.parts.len();
        #[cfg(test)]
        let capacity = tests::reserve_request(0, capacity);
        let reserved = part_keys.try_reserve_exact(capacity);
        #[cfg(test)]
        tests::record_reserve(0, &reserved);
        reserved.ok()?;
        for key in self.parts.keys() {
            #[cfg(test)]
            tests::KEY_VISITS.set(tests::KEY_VISITS.get().checked_add(1).unwrap());
            part_keys.push((try_part_identity(key)?, key));
        }
        part_keys.sort_unstable_by(compare_lookup_keys);
        let mut relationship_keys = Vec::new();
        let capacity = self.part_rels.len();
        #[cfg(test)]
        let capacity = tests::reserve_request(1, capacity);
        let reserved = relationship_keys.try_reserve_exact(capacity);
        #[cfg(test)]
        tests::record_reserve(1, &reserved);
        reserved.ok()?;
        for key in self.part_rels.keys() {
            #[cfg(test)]
            tests::KEY_VISITS.set(tests::KEY_VISITS.get().checked_add(1).unwrap());
            relationship_keys.push((try_part_identity(key)?, key));
        }
        relationship_keys.sort_unstable_by(compare_lookup_keys);
        Some(PackageLookup {
            package: self,
            part_keys,
            relationship_keys,
        })
    }

    /// Start one inactive real producer observation without resetting nested work.
    #[cfg(debug_assertions)]
    #[doc(hidden)]
    pub fn begin_package_work_observation() -> bool {
        PACKAGE_WORK_OBSERVATION.with(|state| {
            let mut state = state.borrow_mut();
            if state.active {
                return false;
            }
            let Some(generation) = state.generation.checked_add(1) else {
                return false;
            };
            *state = PackageWorkObservation {
                active: true,
                generation,
                ..Default::default()
            };
            true
        })
    }
    /// End before inspection. All entered failures and unfinished work stay visible.
    #[cfg(debug_assertions)]
    #[doc(hidden)]
    pub fn end_package_work_observation() -> Option<([[u64; 4]; 8], [u64; 4], bool)> {
        PACKAGE_WORK_OBSERVATION.with(|state| {
            let mut state = state.borrow_mut();
            if !state.active {
                return None;
            }
            state.active = false;
            Some((
                state.rows,
                state.totals,
                state.invalid || state.rows.iter().any(|row| row[3] != 0),
            ))
        })
    }

    /// Start one inactive real producer observation without resetting nested work.
    #[cfg(debug_assertions)]
    #[doc(hidden)]
    pub fn begin_metadata_parse_observation() -> bool {
        METADATA_PARSE_OBSERVATION.with(|state| {
            let mut state = state.borrow_mut();
            if state.active {
                return false;
            }
            let Some(generation) = state.generation.checked_add(1) else {
                return false;
            };
            *state = MetadataParseObservation {
                active: true,
                generation,
                ..Default::default()
            };
            true
        })
    }
    /// End before inspection. All entered failures and unfinished work stay visible.
    #[cfg(debug_assertions)]
    #[doc(hidden)]
    pub fn end_metadata_parse_observation() -> Option<([[u64; 4]; 2], [u64; 2], bool)> {
        METADATA_PARSE_OBSERVATION.with(|state| {
            let mut state = state.borrow_mut();
            if !state.active {
                return None;
            }
            state.active = false;
            Some((
                state.rows,
                state.totals,
                state.invalid || state.rows.iter().any(|row| row[3] != 0),
            ))
        })
    }

    /// Start an inactive actual Clone callee observation. Nested begin preserves it.
    #[cfg(debug_assertions)]
    #[doc(hidden)]
    pub fn begin_clone_work_observation() -> bool {
        PACKAGE_CLONE_OBSERVATION.with(|state| {
            let mut state = state.borrow_mut();
            if state.0 {
                return false;
            }
            *state = (true, [0; 2], false);
            true
        })
    }
    /// End before inspection. Unfinished or overflowed Clone work is invalid.
    #[cfg(debug_assertions)]
    #[doc(hidden)]
    pub fn end_clone_work_observation() -> Option<([u64; 2], bool)> {
        PACKAGE_CLONE_OBSERVATION.with(|state| {
            let mut state = state.borrow_mut();
            if !state.0 {
                return None;
            }
            state.0 = false;
            Some((state.1, state.2 || state.1[0] != state.1[1]))
        })
    }

    /// Open an OPC package from a file path.
    pub fn open<P: AsRef<Path>>(path: P) -> Result<Self> {
        let file = std::fs::File::open(path)?;
        Self::from_reader(file)
    }

    /// Open an OPC package from any reader that implements Read + Seek.
    pub fn from_reader<R: Read + Seek>(reader: R) -> Result<Self> {
        Self::from_reader_with_limits(reader, PackageReadLimits::UNBOUNDED)
    }

    /// Open an agile-encrypted OPC package with no archive-expansion limit.
    #[cfg(feature = "agile-encryption")]
    pub fn from_encrypted_reader<R: Read + Seek>(reader: R, password: &str) -> Result<Self> {
        Self::from_encrypted_reader_with_limits(reader, password, PackageReadLimits::UNBOUNDED)
    }

    /// Authenticate and open an agile-encrypted OPC package with expansion limits.
    #[cfg(feature = "agile-encryption")]
    pub fn from_encrypted_reader_with_limits<R: Read + Seek>(
        reader: R,
        password: &str,
        limits: PackageReadLimits,
    ) -> Result<Self> {
        let plaintext = crate::encryption::decrypt_package(reader, password, limits)?;
        Self::from_reader_with_limits(std::io::Cursor::new(plaintext), limits)
    }

    /// Open an OPC package while bounding archive expansion.
    pub fn from_reader_with_limits<R: Read + Seek>(
        reader: R,
        limits: PackageReadLimits,
    ) -> Result<Self> {
        Self::read_with_limits(reader, limits, true)
    }

    /// Read exactly as [`Self::from_reader_with_limits`] does, for a caller
    /// that drops the package without keeping or saving it. Every mandatory
    /// read, limit and error is identical. Only the optional compressed-entry
    /// retention is skipped, so a validation read pays no capture work.
    #[doc(hidden)]
    pub fn from_reader_with_limits_unretained<R: Read + Seek>(
        reader: R,
        limits: PackageReadLimits,
    ) -> Result<Self> {
        Self::read_with_limits(reader, limits, false)
    }

    fn read_with_limits<R: Read + Seek>(
        mut reader: R,
        limits: PackageReadLimits,
        retain: bool,
    ) -> Result<Self> {
        #[cfg(debug_assertions)]
        let observation_row = 4;
        #[cfg(debug_assertions)]
        let observation = enter_package_work(observation_row, 0);
        let result = (|| {
            let entry_count = pre_index_entry_count(&mut reader)?;
            if entry_count > limits.max_entries as u64 {
                return Err(OpcError::PackageLimitExceeded {
                    kind: "entry count",
                    limit: limits.max_entries as u64,
                });
            }

            let mut archive = ZipArchive::new(&mut reader)?;
            if entry_count > archive.len() as u64 {
                let directory_start = archive.central_directory_start();
                let metadata = archive.metadata();
                drop(archive);
                let name = physical_duplicate_part_name(
                    &mut reader,
                    directory_start,
                    entry_count,
                    &metadata,
                )?
                .ok_or_else(|| {
                    invalid_zip("central directory entry count differs from ZIP index")
                })?;
                return Err(OpcError::DuplicatePartName(name));
            }
            if archive.len() > limits.max_entries {
                return Err(OpcError::PackageLimitExceeded {
                    kind: "entry count",
                    limit: limits.max_entries as u64,
                });
            }
            // Reject overlapping ZIP entry data ranges (such as Fifield quoted-overlap
            // zip bombs) before inflating any entry payload.
            let mut data_spans: Vec<(u64, u64)> = Vec::with_capacity(archive.len());
            for i in 0..archive.len() {
                let raw = archive.by_index_raw(i)?;
                let compressed = raw.compressed_size();
                if compressed == 0 {
                    continue;
                }
                let Some(start) = raw.data_start() else {
                    continue;
                };
                let end = start.checked_add(compressed).ok_or_else(|| {
                    invalid_zip("invalid ZIP archive: entry compressed range overflows offset")
                })?;
                data_spans.push((start, end));
            }
            data_spans.sort_unstable();
            for pair in data_spans.windows(2) {
                if pair[0].1 > pair[1].0 {
                    return Err(invalid_zip(
                        "invalid ZIP archive: overlapping entry data ranges (zip bomb)",
                    ));
                }
            }
            let mut raw_parts: HashMap<String, Vec<u8>> = HashMap::new();
            let mut raw_part_identities = HashSet::new();
            let mut total_uncompressed_bytes = 0_u64;

            // Read all entries from the ZIP
            for i in 0..archive.len() {
                #[cfg(debug_assertions)]
                let entry_observation = enter_package_work(5, 0);
                let entry_result: Result<()> = (|| {
                    let mut entry = archive.by_index(i)?;
                    #[cfg(debug_assertions)]
                    package_work_extent(3, 1);
                    if entry.is_dir() {
                        return Ok(());
                    }
                    if entry.size() > limits.max_part_uncompressed_bytes {
                        return Err(OpcError::PackageLimitExceeded {
                            kind: "part size",
                            limit: limits.max_part_uncompressed_bytes,
                        });
                    }
                    if total_uncompressed_bytes
                        .checked_add(entry.size())
                        .is_none_or(|total| total > limits.max_total_uncompressed_bytes)
                    {
                        return Err(OpcError::PackageLimitExceeded {
                            kind: "total uncompressed size",
                            limit: limits.max_total_uncompressed_bytes,
                        });
                    }
                    let name = normalize_part_name(entry.name()?.as_ref());
                    let name = name.strip_prefix('/').unwrap_or(&name).to_string();
                    if !raw_part_identities.insert(name.to_ascii_lowercase()) {
                        return Err(OpcError::DuplicatePartName(name));
                    }
                    let mut data = Vec::new();
                    let read_limit = limits
                        .max_part_uncompressed_bytes
                        .min(limits.max_total_uncompressed_bytes - total_uncompressed_bytes);
                    // The declared size is only a bounded hint. The actual read and
                    // existing post-read limits remain authoritative if it declines.
                    if let Ok(hint) = usize::try_from(entry.size().min(read_limit).min(64 * 1024)) {
                        #[cfg(test)]
                        let request = if tests::FAIL_CAPACITY_HINT.with(std::cell::Cell::get) {
                            usize::MAX
                        } else {
                            hint
                        };
                        #[cfg(not(test))]
                        let request = hint;
                        let reserved = data.try_reserve(request);
                        #[cfg(test)]
                        tests::observe_capacity_hint(
                            entry.size(),
                            read_limit,
                            hint,
                            request,
                            reserved.is_err(),
                        );
                        let _ = reserved;
                    }
                    let expanded = entry
                        .by_ref()
                        .take(read_limit.saturating_add(1))
                        .read_to_end(&mut data);
                    #[cfg(debug_assertions)]
                    package_work_extent(2, data.len());
                    expanded?;
                    let data_len = data.len() as u64;
                    if data_len > limits.max_part_uncompressed_bytes {
                        return Err(OpcError::PackageLimitExceeded {
                            kind: "part size",
                            limit: limits.max_part_uncompressed_bytes,
                        });
                    }
                    total_uncompressed_bytes = total_uncompressed_bytes
                        .checked_add(data_len)
                        .filter(|total| *total <= limits.max_total_uncompressed_bytes)
                        .ok_or(OpcError::PackageLimitExceeded {
                            kind: "total uncompressed size",
                            limit: limits.max_total_uncompressed_bytes,
                        })?;
                    raw_parts.insert(name, data);

                    Ok(())
                })();
                #[cfg(debug_assertions)]
                leave_package_work(5, entry_observation, entry_result.is_ok());
                entry_result?;
            }

            // Parse [Content_Types].xml
            let ct_xml = deterministic_part_key(&raw_parts, "/[Content_Types].xml")
                .and_then(|name| raw_parts.get(name))
                .ok_or_else(|| OpcError::PartNotFound("[Content_Types].xml".into()))?;
            let content_types = ContentTypes::from_xml(ct_xml)?;

            let mut entry_names = raw_parts.keys().collect::<Vec<_>>();
            entry_names.sort();
            for name in entry_names {
                if is_xml_entry(&content_types, name)
                    && let Some((code_point, line, column)) =
                        first_invalid_xml_character(&raw_parts[name])
                {
                    return Err(OpcError::InvalidXmlCharacter {
                        part: format!("/{}", name.trim_start_matches('/')),
                        code_point,
                        line,
                        column,
                    });
                }
            }

            // Parse package-level relationships: _rels/.rels
            let package_rels = if let Some(rels_xml) =
                deterministic_part_key(&raw_parts, "/_rels/.rels")
                    .and_then(|name| raw_parts.get(name))
            {
                Relationships::from_xml(rels_xml)?
            } else {
                Relationships::new()
            };

            // Parse all part-level .rels files
            let mut part_rels = HashMap::new();
            let rels_entries: Vec<String> = raw_parts
                .keys()
                .filter(|name| {
                    name.to_ascii_lowercase().ends_with(".rels")
                        && part_identity(name) != part_identity("/_rels/.rels")
                })
                .cloned()
                .collect();

            for rels_path in rels_entries {
                if let Some(xml_data) = raw_parts.get(&rels_path) {
                    let rels = Relationships::from_xml(xml_data)?;
                    // Convert rels path to the part name it belongs to.
                    // e.g. "word/_rels/document.xml.rels" → "/word/document.xml"
                    let part_name = rels_path_to_part_name(&rels_path);
                    part_rels.insert(part_name, rels);
                }
            }

            // Materialize the retained metadata before consuming the read buffers.
            // This is the same source reconstruction, after all relationship reads.
            let content_types_source = Some(ContentTypesSource {
                xml: ct_xml.clone(),
                content_types: ContentTypes::from_xml(ct_xml)?,
            });

            // Build parts map with leading "/" normalized, moving each payload.
            let mut parts = HashMap::new();
            for (name, data) in raw_parts {
                if part_identity(&name) == part_identity("/[Content_Types].xml")
                    || part_identity(&name) == part_identity("/_rels/.rels")
                    || name.to_ascii_lowercase().ends_with(".rels")
                {
                    continue;
                }
                let normalized = if name.starts_with('/') {
                    name.clone()
                } else {
                    format!("/{name}")
                };
                #[cfg(test)]
                let read_buffer = (data.len(), data.as_ptr());
                let retained = Arc::new(data);
                #[cfg(test)]
                tests::observe_open_payload(read_buffer.0, read_buffer.1 == retained.as_ptr());
                parts.insert(normalized, retained);
            }

            let mut package = OpcPackage {
                content_types,
                package_rels,
                part_rels,
                parts,
                content_types_source,
                trusted_baseline: true,
                compressed_entries: Vec::new(),
            };
            // Optional retention starts only after every mandatory read and
            // parse above succeeded. It declines instead of returning an error.
            if retain {
                package.compressed_entries = package.capture_compressed_entries(archive);
            }
            Ok(package)
        })();
        #[cfg(debug_assertions)]
        leave_package_work(observation_row, observation, result.is_ok());
        result
    }

    /// Save the OPC package to a file path.
    ///
    /// The complete ZIP is built in memory and published through
    /// [`write_atomic_file`], so a failed save leaves an existing file as it
    /// was.
    pub fn save<P: AsRef<Path>>(&self, path: P) -> Result<()> {
        let mut output = std::io::Cursor::new(Vec::new());
        self.write_to_buffer(&mut output)?;
        write_atomic_file(
            path.as_ref(),
            output.get_ref(),
            "oxml-opc",
            "invalid package file name",
            "could not allocate package save staging file",
        )?;
        Ok(())
    }

    /// Write the OPC package to any writer.
    pub fn write_to<W: Write + Seek>(&self, writer: W) -> Result<()> {
        #[cfg(debug_assertions)]
        let observation_row = 0;
        #[cfg(debug_assertions)]
        let observation = enter_package_work(observation_row, 0);
        let result = (|| {
            // Serialize before the ZIP writer exists: a failure then writes nothing.
            let entries = self.zip_entries()?;
            #[cfg(debug_assertions)]
            let zip_observation = enter_package_work(1, 0);
            let mut zip = ZipWriter::new(writer);
            #[cfg(debug_assertions)]
            leave_package_work(1, zip_observation, true);
            for (name, data) in entries {
                let method = self.entry_compression_method(&name, matches!(data, Cow::Borrowed(_)));
                let options = SimpleFileOptions::default().compression_method(method);
                #[cfg(debug_assertions)]
                let entry_observation = enter_package_work(2, 0);
                let entry_result: Result<()> = (|| {
                    zip.start_file(name, options)?;
                    #[cfg(debug_assertions)]
                    package_work_extent(0, data.len());
                    let written = zip.write_all(&data);
                    #[cfg(debug_assertions)]
                    if written.is_ok() {
                        package_work_extent(1, data.len());
                    }
                    written?;
                    Ok(())
                })();
                #[cfg(debug_assertions)]
                leave_package_work(2, entry_observation, entry_result.is_ok());
                entry_result?;
            }
            #[cfg(debug_assertions)]
            let finish_observation = enter_package_work(3, 0);
            let finished = zip.finish();
            #[cfg(debug_assertions)]
            leave_package_work(3, finish_observation, finished.is_ok());
            finished?;
            Ok(())
        })();
        #[cfg(debug_assertions)]
        leave_package_work(observation_row, observation, result.is_ok());
        result
    }

    /// Write the OPC package into an in-memory buffer.
    ///
    /// The bytes equal what [`Self::write_to`] writes. An empty buffer at
    /// position zero is built in a fresh internal buffer, where an unchanged
    /// entry whose retained compressed archive still holds exactly its
    /// current bytes is copied without recompression. That buffer is moved
    /// into `output` only after the archive is finished, so a failure leaves
    /// `output` empty. Any other buffer takes [`Self::write_to`] unchanged.
    pub fn write_to_buffer(&self, output: &mut std::io::Cursor<Vec<u8>>) -> Result<()> {
        if output.position() != 0 || !output.get_ref().is_empty() {
            return self.write_to(output);
        }
        #[cfg(debug_assertions)]
        let observation_row = 0;
        #[cfg(debug_assertions)]
        let observation = enter_package_work(observation_row, 0);
        let result = (|| {
            // Serialize before the ZIP writer exists, as `write_to` does.
            let entries = self.zip_entries()?;
            #[cfg(debug_assertions)]
            let zip_observation = enter_package_work(1, 0);
            let mut zip = ZipWriter::new(std::io::Cursor::new(Vec::new()));
            #[cfg(debug_assertions)]
            leave_package_work(1, zip_observation, true);
            for (name, data) in entries {
                let ordinary = matches!(data, Cow::Borrowed(_));
                let method = self.entry_compression_method(&name, ordinary);
                let options = SimpleFileOptions::default().compression_method(method);
                // Qualify and open the raw source before this entry's output
                // starts. Any optional failure here takes ordinary emission.
                let mut source = ordinary
                    .then(|| self.qualified_compressed_entry(&name, &data, options))
                    .flatten()
                    .and_then(|archive| {
                        ZipArchive::new(std::io::Cursor::new(archive.as_slice())).ok()
                    });
                #[cfg(debug_assertions)]
                let entry_observation = enter_package_work(2, 0);
                let entry_result: Result<()> = (|| {
                    if let Some(raw) = source
                        .as_mut()
                        .and_then(|archive| archive.by_index_raw(0).ok())
                    {
                        // Once raw output starts its error is returned, never retried.
                        #[cfg(debug_assertions)]
                        let raw_observation = enter_package_work(7, 0);
                        let copied = zip.raw_copy_file(raw);
                        #[cfg(debug_assertions)]
                        leave_package_work(7, raw_observation, copied.is_ok());
                        copied?;
                        return Ok(());
                    }
                    zip.start_file(name, options)?;
                    #[cfg(debug_assertions)]
                    package_work_extent(0, data.len());
                    let written = zip.write_all(&data);
                    #[cfg(debug_assertions)]
                    if written.is_ok() {
                        package_work_extent(1, data.len());
                    }
                    written?;
                    Ok(())
                })();
                #[cfg(debug_assertions)]
                leave_package_work(2, entry_observation, entry_result.is_ok());
                entry_result?;
            }
            #[cfg(debug_assertions)]
            let finish_observation = enter_package_work(3, 0);
            let finished = zip.finish();
            #[cfg(debug_assertions)]
            leave_package_work(3, finish_observation, finished.is_ok());
            *output = finished?;
            Ok(())
        })();
        #[cfg(debug_assertions)]
        leave_package_work(observation_row, observation, result.is_ok());
        result
    }

    /// Gives the package that writing this one with [`OpcPackage::write_to`]
    /// and reading the bytes back gives, or the error the write raises,
    /// without building the ZIP when the fast path is proved.
    ///
    /// Precondition: `read` is still the unmodified package a read or an
    /// earlier reread produced, and this package is the candidate edited
    /// from that baseline. A later edit of `read` is not a baseline. The
    /// trusted flag records that read or reread provenance. It does not
    /// detect an edit made after the read, and it does not detect an
    /// arbitrary public part-map edit. A hand-built package starts
    /// untrusted, so the known hand-built fallback is the ZIP path because
    /// the flag is false, not because the flag inspected the map. The parts this package
    /// still shares with `read` are taken to pass the checks of a write
    /// because a read or an earlier reread made them. Read-proved XML has
    /// already passed the forbidden-character check. Relationships and content types that still hold
    /// what they were read from are kept as they are, and only what changed
    /// is serialized and parsed again. A package with a name a write would
    /// store under another entry name, a part too large for a plain ZIP
    /// entry goes through the ZIP.
    #[doc(hidden)]
    pub fn reread(mut self, read: &OpcPackage) -> Result<Self> {
        let renamed_part = |name: &String| {
            !written_as_is(name)
                || name
                    .len()
                    .checked_sub(".rels".len())
                    .is_some_and(|start| name.as_bytes()[start..].eq_ignore_ascii_case(b".rels"))
                || name.eq_ignore_ascii_case("/[Content_Types].xml")
        };
        if !read.trusted_baseline
            || self.parts.keys().any(renamed_part)
            || self.part_rels.keys().any(|owner| !written_as_is(owner))
            || self
                .parts
                .values()
                .any(|data| data.len() >= u32::MAX as usize)
        {
            let mut bytes = std::io::Cursor::new(Vec::new());
            // Count the fallback write even when `write_to` returns an error.
            // Other `write_to` callers count themselves. The fast path below
            // does not call this note.
            note_reread_zip_write();
            self.write_to_buffer(&mut bytes)?;
            bytes.set_position(0);
            return Self::from_reader(bytes);
        }

        // The checks of `serialize`, in its order, on the entries that may
        // differ from what was read: relationships equal to those read were
        // checked when read. With no renamed entry, the ZIP entry names
        // cannot collide once the part and relationship maps hold no two
        // equivalent names.
        self.validate_graph()?;
        let content_types = self.content_types_bytes()?;
        let package_relationships = self.package_rels.to_xml()?;
        let mut owners = self
            .part_rels
            .iter()
            .filter(|(owner, relationships)| {
                !read
                    .part_rels
                    .get(*owner)
                    .is_some_and(|read| read.same_as(relationships))
            })
            .map(|(owner, _)| owner.clone())
            .collect::<Vec<_>>();
        owners.sort();
        let mut part_relationships = Vec::with_capacity(owners.len());
        for owner in owners {
            let xml = self.part_rels[&owner].to_xml()?;
            part_relationships.push((owner, xml));
        }
        // A part read as an XML entry held no character XML 1.0 forbids, so
        // a shared part is checked again only when its content type may have
        // made it one.
        let retyped_overrides = self
            .content_types
            .overrides
            .iter()
            .filter(|(name, content_type)| {
                read.content_types.overrides.get(*name) != Some(content_type)
            })
            .chain(
                read.content_types
                    .overrides
                    .iter()
                    .filter(|(name, _)| !self.content_types.overrides.contains_key(*name)),
            )
            .map(|(name, _)| name.as_str())
            .collect::<Vec<_>>();
        let retyped = |name: &str| {
            self.content_types.defaults != read.content_types.defaults
                || retyped_overrides
                    .iter()
                    .any(|retyped| retyped.eq_ignore_ascii_case(name))
        };
        let mut parts = self
            .parts
            .iter()
            .filter(|(name, data)| {
                let shared = read
                    .parts
                    .get(*name)
                    .is_some_and(|read| Arc::ptr_eq(read, data));
                (!shared || retyped(name))
                    && is_xml_entry(&self.content_types, name)
                    && !(shared && is_xml_entry(&read.content_types, name))
            })
            .map(|(name, data)| (name.as_str(), data.as_slice()))
            .collect::<Vec<_>>();
        parts.sort_by_key(|(name, _)| *name);
        self.reject_written_xml_characters("[Content_Types].xml", &content_types)?;
        self.reject_written_xml_characters("_rels/.rels", &package_relationships)?;
        for (owner, xml) in &part_relationships {
            self.reject_written_xml_characters(&part_name_to_rels_path(owner), xml)?;
        }
        for (name, data) in parts {
            self.reject_written_xml_characters(name, data)?;
        }

        // What reading the written entries back parses.
        if !self
            .content_types_source
            .as_ref()
            .is_some_and(|source| source.content_types == self.content_types)
        {
            self.content_types = ContentTypes::from_xml(&content_types)?;
            self.content_types_source = Some(ContentTypesSource {
                content_types: ContentTypes::from_xml(&content_types)?,
                xml: content_types,
            });
        }
        if !self.package_rels.is_as_read() {
            self.package_rels = Relationships::from_xml(&package_relationships)?;
        }
        for (owner, xml) in part_relationships {
            if !self.part_rels[&owner].is_as_read() {
                self.part_rels.insert(owner, Relationships::from_xml(&xml)?);
            }
        }
        self.trusted_baseline = true;
        // A fast reread observed no original compressed header, so its
        // optional rows are dropped rather than carried.
        self.compressed_entries = Vec::new();
        Ok(self)
    }

    /// Whether two packages hold the same parts, relationships and content
    /// types, and keep the same bytes they were read from.
    ///
    /// Precondition: each package is a normalized read or a reread. A read
    /// normalizes part names. A reread has the same shape when the fast path
    /// holds or after the ZIP fallback. Under that precondition the packages
    /// are the same exactly when the bytes written for them are. This does
    /// not compare an arbitrary hand-built package, and it does not detect
    /// a public map edit made after the read.
    #[doc(hidden)]
    pub fn same_package_as(&self, other: &OpcPackage) -> bool {
        self.content_types == other.content_types
            && self.content_types_source == other.content_types_source
            && self.package_rels.same_as(&other.package_rels)
            && self.part_rels.len() == other.part_rels.len()
            && self.part_rels.iter().all(|(owner, relationships)| {
                other
                    .part_rels
                    .get(owner)
                    .is_some_and(|other| relationships.same_as(other))
            })
            && self.parts.len() == other.parts.len()
            && self.parts.iter().all(|(name, data)| {
                other
                    .parts
                    .get(name)
                    .is_some_and(|other| Arc::ptr_eq(data, other) || data == other)
            })
    }

    /// The ZIP entries [`Self::write_to`] writes, in its order, each as the
    /// exact entry-name string the writer emits and its bytes.
    ///
    /// `[Content_Types].xml` and `_rels/.rels` come first, then one
    /// relationship part per relationship owner, sorted by owner part name,
    /// then the parts, sorted by part name. An ordinary part drops at most
    /// one leading slash from the first authored stored key. Metadata and
    /// relationship names use the existing serializer mappings. Metadata
    /// bytes are owned. Ordinary part bytes are borrowed from the package.
    /// The same package always yields the same entries, and a package that
    /// cannot be saved returns that save error.
    pub fn zip_entries(&self) -> Result<Vec<(String, Cow<'_, [u8]>)>> {
        let serialized = self.serialize()?;
        let mut entries =
            Vec::with_capacity(2 + serialized.part_relationships.len() + serialized.parts.len());
        entries.push((
            "[Content_Types].xml".to_owned(),
            Cow::Owned(serialized.content_types),
        ));
        entries.push((
            "_rels/.rels".to_owned(),
            Cow::Owned(serialized.package_relationships),
        ));
        entries.extend(
            serialized
                .part_relationships
                .into_iter()
                .map(|(rels_path, rels_xml)| (rels_path, Cow::Owned(rels_xml))),
        );
        entries.extend(serialized.parts.into_iter().map(|(name, data)| {
            (
                name.strip_prefix('/').unwrap_or(name).to_owned(),
                Cow::Borrowed(data),
            )
        }));
        for (name, _) in &entries {
            reject_zip_local_entry_name(name)?;
        }
        Ok(entries)
    }

    /// Append a password-protected CFB envelope around the deterministic OPC ZIP.
    ///
    /// The output buffer is unchanged if package serialization, encryption, or
    /// allocation fails.
    #[cfg(feature = "agile-encryption")]
    pub fn write_encrypted_to(&self, output: &mut Vec<u8>, password: &str) -> Result<()> {
        let mut plaintext = std::io::Cursor::new(Vec::new());
        self.write_to_buffer(&mut plaintext)?;
        crate::encryption::write_encrypted_package(output, &plaintext.into_inner(), password)
    }

    /// Get raw bytes of a part by its URI.
    pub fn get_part(&self, part_name: &str) -> Option<&[u8]> {
        let key = deterministic_part_key(&self.parts, part_name)?;
        self.parts.get(key).map(|data| data.as_slice())
    }

    /// Get shared raw part bytes by the same case-equivalent URI lookup as [`Self::get_part`].
    pub fn get_part_shared(&self, part_name: &str) -> Option<&Arc<Vec<u8>>> {
        let key = deterministic_part_key(&self.parts, part_name)?;
        self.parts.get(key)
    }

    /// Return whether a case-equivalent normalized part name exists.
    pub fn contains_part(&self, part_name: &str) -> bool {
        deterministic_part_key(&self.parts, part_name).is_some()
    }

    #[cfg(feature = "digital-signatures")]
    pub(crate) fn stored_part_name(&self, part_name: &str) -> Option<&str> {
        deterministic_part_key(&self.parts, part_name).map(String::as_str)
    }

    /// Set (or replace) a part's raw bytes, owned or already shared.
    pub fn set_part(&mut self, part_name: &str, data: impl Into<Arc<Vec<u8>>>) {
        let key = deterministic_part_key(&self.parts, part_name)
            .cloned()
            .unwrap_or_else(|| part_name.to_owned());
        self.retire_compressed_entry(&key);
        self.parts.insert(key, data.into());
    }

    /// Remove and return a case-equivalent normalized part, with the bytes
    /// it may still share with a clone of this package.
    pub fn remove_part(&mut self, part_name: &str) -> Option<Arc<Vec<u8>>> {
        let key = deterministic_part_key(&self.parts, part_name)?.clone();
        let removed = self.parts.remove(&key);
        self.retire_compressed_entry(&key);
        removed
    }

    pub(crate) fn content_types_bytes(&self) -> Result<Vec<u8>> {
        self.content_types.validate_identities()?;
        if let Some(source) = &self.content_types_source
            && source.content_types == self.content_types
        {
            return Ok(source.xml.clone());
        }
        self.content_types.to_xml()
    }

    /// Verify every digital signature discovered through the OPC relationship graph.
    ///
    /// Cryptographic validity authenticates the embedded certificate's key. It does
    /// not establish that the certificate chains to a trusted root. Certificate
    /// trust remains caller policy.
    #[cfg(feature = "digital-signatures")]
    pub fn verify_signatures(&self) -> Result<Vec<crate::SignatureReport>> {
        crate::signature::verify_signatures(self)
    }

    /// Sign a cloned candidate package with the strict RSA-SHA256 profile.
    ///
    /// The private key must be PKCS#8 DER or one unencrypted PRIVATE KEY PEM
    /// block. The certificate must be X.509 DER or one CERTIFICATE PEM block. The live package changes only after the candidate verifies with
    /// complete declared coverage. Certificate-chain trust remains caller
    /// policy.
    #[cfg(feature = "digital-signatures")]
    pub fn sign(
        &mut self,
        private_key_pkcs8_der: &[u8],
        certificate_der: &[u8],
    ) -> Result<crate::SignatureReport> {
        let mut candidate = self.clone();
        let report = crate::signature::create_signature(
            &mut candidate,
            private_key_pkcs8_der,
            certificate_der,
        )?;
        *self = candidate;
        Ok(report)
    }

    /// Get the relationships for a specific part.
    pub fn get_part_rels(&self, part_name: &str) -> Option<&Relationships> {
        let key = deterministic_part_key(&self.part_rels, part_name)?;
        self.part_rels.get(key)
    }

    /// Get mutable relationships for a case-equivalent normalized owner.
    pub fn get_part_rels_mut(&mut self, part_name: &str) -> Option<&mut Relationships> {
        let key = deterministic_part_key(&self.part_rels, part_name)?.clone();
        self.part_rels.get_mut(&key)
    }

    #[cfg(feature = "digital-signatures")]
    pub(crate) fn stored_part_rels_owner(&self, part_name: &str) -> Option<&str> {
        deterministic_part_key(&self.part_rels, part_name).map(String::as_str)
    }

    /// Get or create the relationships for a specific part.
    pub fn get_or_create_part_rels(&mut self, part_name: &str) -> &mut Relationships {
        let key = deterministic_part_key(&self.part_rels, part_name)
            .cloned()
            .unwrap_or_else(|| part_name.to_owned());
        self.part_rels.entry(key).or_default()
    }

    /// Replaces the relationships for a part while preserving the package's
    /// existing spelling for a case-equivalent relationship owner.
    pub fn set_part_rels(&mut self, part_name: &str, relationships: Relationships) {
        let key = deterministic_part_key(&self.part_rels, part_name)
            .cloned()
            .unwrap_or_else(|| part_name.to_owned());
        self.part_rels.insert(key, relationships);
    }

    /// Remove and return relationships for a case-equivalent normalized owner.
    pub fn remove_part_rels(&mut self, part_name: &str) -> Option<Relationships> {
        let key = deterministic_part_key(&self.part_rels, part_name)?.clone();
        self.part_rels.remove(&key)
    }

    /// Resolve the target URI of a relationship relative to its source part.
    ///
    /// `.` and `..` segments are collapsed, so a target such as
    /// `../media/image1.png` on `/word/charts/chart1.xml` resolves to
    /// `/media/image1.png` and matches the key it is stored under. Without
    /// this, parts referenced through a parent directory could never be found.
    pub fn resolve_rel_target(source_part: &str, rel_target: &str) -> String {
        let joined = if rel_target.starts_with('/') {
            rel_target.to_string()
        } else {
            // Directory of the source part, including the trailing slash.
            let dir = match source_part.rfind('/') {
                Some(pos) => &source_part[..=pos],
                None => "/",
            };
            format!("{dir}{rel_target}")
        };
        normalize_part_name(&joined)
    }

    /// Find the main document part URI by looking at package relationships.
    pub fn main_document_part(&self) -> Option<String> {
        self.package_rels
            .get_by_type(rel_types::DOCUMENT)
            .map(|rel| {
                if rel.target.starts_with('/') {
                    rel.target.clone()
                } else {
                    format!("/{}", rel.target)
                }
            })
    }

    /// Create an empty package with the universal OPC content types.
    pub fn new() -> Self {
        OpcPackage {
            content_types: ContentTypes::minimal(),
            package_rels: Relationships::new(),
            part_rels: HashMap::new(),
            parts: HashMap::new(),
            content_types_source: None,
            trusted_baseline: false,
            compressed_entries: Vec::new(),
        }
    }

    /// Create a package whose office document relationship targets a main part.
    pub fn with_main_part(part_name: &str, content_type: &str) -> Self {
        let mut package = Self::new();
        let part_name = part_name.strip_prefix('/').unwrap_or(part_name);
        package.package_rels.add(rel_types::DOCUMENT, part_name);
        package
            .content_types
            .add_override(&format!("/{part_name}"), content_type);
        package
    }

    fn serialize(&self) -> Result<SerializedPackage<'_>> {
        self.validate_graph()?;

        let content_types = self.content_types_bytes()?;
        let package_relationships = self.package_rels.to_xml()?;
        let mut part_relationships = Vec::with_capacity(self.part_rels.len());
        let mut relationship_owners = self.part_rels.iter().collect::<Vec<_>>();
        relationship_owners.sort_by_key(|(owner, _)| owner.as_str());
        for (owner, relationships) in relationship_owners {
            part_relationships.push((part_name_to_rels_path(owner), relationships.to_xml()?));
        }

        let mut parts = self
            .parts
            .iter()
            .map(|(name, data)| (name.as_str(), data.as_slice()))
            .collect::<Vec<_>>();
        parts.sort_by_key(|(name, _)| *name);
        validate_zip_entry_identities(&part_relationships, &parts)?;

        // No writer may publish a character XML 1.0 forbids, so every XML
        // entry is checked here, where every save of every format passes.
        self.reject_written_xml_characters("[Content_Types].xml", &content_types)?;
        self.reject_written_xml_characters("_rels/.rels", &package_relationships)?;
        for (rels_path, rels_xml) in &part_relationships {
            self.reject_written_xml_characters(rels_path, rels_xml)?;
        }
        for (name, data) in &parts {
            if is_xml_entry(&self.content_types, name) {
                self.reject_written_xml_characters(name, data)?;
            }
        }
        Ok(SerializedPackage {
            content_types,
            package_relationships,
            part_relationships,
            parts,
        })
    }

    pub(crate) fn validate_graph(&self) -> Result<()> {
        validate_part_map_identities(&self.parts)?;
        validate_part_map_identities(&self.part_rels)?;
        self.content_types.validate_identities()?;
        self.package_rels.validate_ids()?;
        for relationships in self.part_rels.values() {
            // A set still holding the items whose read refused duplicate IDs,
            // with that read's counter, has unique IDs. A new or changed set
            // is checked again.
            if !relationships.is_as_read() {
                relationships.validate_ids()?;
            }
        }
        Ok(())
    }
}

impl OpcPackage {
    /// The method of one emitted entry. Only an ordinary part whose actual
    /// filename extension and resolved media type are one listed pair is
    /// Stored. Metadata, unknown, mismatched or parameterized types keep Deflated.
    fn entry_compression_method(
        &self,
        output_name: &str,
        ordinary_part: bool,
    ) -> zip::CompressionMethod {
        if !ordinary_part {
            return zip::CompressionMethod::Deflated;
        }
        let file_name = output_name.rsplit('/').next().unwrap_or(output_name);
        let Some((_, extension)) = file_name.rsplit_once('.') else {
            return zip::CompressionMethod::Deflated;
        };
        let Some(content_type) = self
            .content_types
            .content_type_for(&format!("/{output_name}"))
        else {
            return zip::CompressionMethod::Deflated;
        };
        if STORED_MEDIA.iter().any(|(stored_extension, media_type)| {
            extension.eq_ignore_ascii_case(stored_extension)
                && content_type.eq_ignore_ascii_case(media_type)
        }) {
            zip::CompressionMethod::Stored
        } else {
            zip::CompressionMethod::Deflated
        }
    }

    /// Retain qualified one-entry archives for the ordinary parts just read.
    ///
    /// Runs after the mandatory read succeeded. Every failure, mismatch or
    /// budget overflow declines the affected row or the whole cache. A row is
    /// retained only when the raw copy of the original entry equals the
    /// ordinary writer's one-entry archive for the current bytes and the
    /// original local and central headers equal that archive's headers.
    fn capture_compressed_entries<R: Read + Seek>(
        &self,
        mut archive: ZipArchive<&mut R>,
    ) -> Vec<(String, Arc<Vec<u8>>)> {
        let Some(backing) = compressed_archive_backing_request_bytes() else {
            return Vec::new();
        };
        #[cfg(test)]
        if tests::FX307_DISABLE_CAPTURE.get() {
            return Vec::new();
        }
        let limit = COMPRESSED_ENTRY_RETENTION_LIMIT;
        #[cfg(test)]
        let limit = tests::FX307_RETENTION_LIMIT.get().unwrap_or(limit);
        // An entry can qualify only when its decoded name is exactly an
        // ordinary part key without the leading slash.
        let ordinary_key =
            |archive: &ZipArchive<&mut R>, index: usize| match archive.name_for_index(index) {
                Some(Ok(name)) => self
                    .parts
                    .get_key_value(format!("/{name}").as_str())
                    .map(|(key, _)| key),
                _ => None,
            };
        let eligible = (0..archive.len())
            .filter(|index| ordinary_key(&archive, *index).is_some())
            .count();
        let fixed = std::mem::size_of::<Vec<(String, Arc<Vec<u8>>)>>();
        let row = std::mem::size_of::<(String, Arc<Vec<u8>>)>();
        let requested = eligible.min(limit.saturating_sub(fixed) / row);
        let mut rows: Vec<(String, Arc<Vec<u8>>)> = Vec::new();
        let mut descriptors: Vec<[u64; 4]> = Vec::new();
        if requested == 0
            || rows.try_reserve_exact(requested).is_err()
            || descriptors.try_reserve_exact(requested).is_err()
        {
            return Vec::new();
        }
        let Some(mut charge) = rows
            .capacity()
            .checked_mul(row)
            .and_then(|rows| rows.checked_add(fixed))
            .filter(|charge| *charge <= limit)
        else {
            return Vec::new();
        };
        let directory_start = archive.central_directory_start();
        for index in 0..archive.len() {
            if rows.len() == rows.capacity() {
                break;
            }
            let Some(key) = ordinary_key(&archive, index) else {
                continue;
            };
            let output_name = &key[1..];
            let current = self.parts[key].as_slice();
            let method = self.entry_compression_method(output_name, true);
            let options = SimpleFileOptions::default().compression_method(method);
            let Ok(file) = archive.by_index_raw(index) else {
                continue;
            };
            let Some(data_start) = file.data_start() else {
                continue;
            };
            if !output_name.is_ascii()
                || file.name_raw() != output_name.as_bytes()
                || file.options() != written_entry_options(options)
                || !file.is_file()
                || file.encrypted()
                || file.compression() != method
                || !file.comment().is_empty()
                || file.extra_data_fields().next().is_some()
                || file.size() != current.len() as u64
                || file.size() >= zip::ZIP64_BYTES_THR
                || file.compressed_size() >= zip::ZIP64_BYTES_THR
            {
                continue;
            }
            let descriptor = [
                file.header_start(),
                file.central_header_start(),
                data_start,
                file.compressed_size(),
            ];
            let Some(bound) = usize::try_from(file.compressed_size())
                .ok()
                .and_then(|compressed| compressed.checked_add(ONE_ENTRY_ARCHIVE_OVERHEAD))
                .and_then(|bound| bound.checked_add(output_name.len().checked_mul(2)?))
            else {
                continue;
            };
            // The smallest charge this row could add. Skip the capture work
            // when even that cannot fit.
            if [output_name.len(), bound, backing]
                .into_iter()
                .try_fold(charge, usize::checked_add)
                .is_none_or(|total| total > limit)
            {
                #[cfg(test)]
                tests::observe_fx307(4, 1);
                continue;
            }
            #[cfg(test)]
            tests::observe_fx307(0, 1);
            #[cfg(debug_assertions)]
            let capture_observation = enter_package_work(6, 0);
            let proved = (|| {
                let captured = one_entry_archive(bound, |writer| writer.raw_copy_file(file))?;
                #[cfg(test)]
                tests::observe_fx307(1, current.len() as u64);
                let canonical = one_entry_archive(bound, |writer| {
                    writer.start_file(output_name, options)?;
                    writer.write_all(current)?;
                    Ok(())
                });
                if canonical.as_deref() != Some(captured.as_slice()) {
                    return None;
                }
                drop(canonical);
                let mut name = String::new();
                name.try_reserve_exact(output_name.len()).ok()?;
                name.push_str(output_name);
                Some((name, captured))
            })();
            let retained = proved.and_then(|(name, captured)| {
                let total = [name.capacity(), captured.capacity(), backing]
                    .into_iter()
                    .try_fold(charge, usize::checked_add)
                    .filter(|total| *total <= limit);
                #[cfg(test)]
                if total.is_none() {
                    tests::observe_fx307(4, 1);
                }
                Some((name, captured, total?))
            });
            #[cfg(debug_assertions)]
            leave_package_work(6, capture_observation, retained.is_some());
            let Some((name, captured, total)) = retained else {
                continue;
            };
            charge = total;
            rows.push((name, Arc::new(captured)));
            descriptors.push(descriptor);
        }
        // Audit the original physical headers against the proved archive.
        let reader = archive.into_inner();
        let mut audit = |name: &str, proved: &[u8], descriptor: [u64; 4]| -> Option<()> {
            #[cfg(test)]
            if tests::FX307_FAIL_AUDIT_READ.get() {
                return None;
            }
            let [header_start, central_start, data_start, compressed] = descriptor;
            let name_len = name.len();
            let compressed = usize::try_from(compressed).ok()?;
            let central_at = name_len.checked_add(30)?.checked_add(compressed)?;
            let total = central_at.checked_add(46 + 22)?.checked_add(name_len)?;
            if proved.len() != total
                || proved.get(..4)? != b"PK\x03\x04"
                || proved.get(central_at..central_at + 4)? != b"PK\x01\x02"
            {
                return None;
            }
            let compare_name = |reader: &mut R| -> Option<()> {
                let mut chunk = [0_u8; 64];
                for piece in name.as_bytes().chunks(chunk.len()) {
                    let chunk = &mut chunk[..piece.len()];
                    reader.read_exact(chunk).ok()?;
                    (chunk == piece).then_some(())?;
                }
                Some(())
            };
            let mut local = [0_u8; 30];
            reader.seek(SeekFrom::Start(header_start)).ok()?;
            reader.read_exact(&mut local).ok()?;
            (local == proved[..30]).then_some(())?;
            compare_name(reader)?;
            let expected_data = header_start.checked_add(30)?.checked_add(name_len as u64)?;
            let data_end = data_start.checked_add(compressed as u64)?;
            let original_offset = u32::try_from(header_start).ok()?;
            // The data-start and central-start predicates are defensive. With
            // an unchanged reader zip derives data_start from the same local
            // lengths the 30-byte comparison fixed, and every central header
            // starts at or after the directory it was iterated from.
            if data_start != expected_data
                || data_end > directory_start
                || central_start < directory_start
                || original_offset == u32::MAX
            {
                return None;
            }
            let mut central = [0_u8; 46];
            reader.seek(SeekFrom::Start(central_start)).ok()?;
            reader.read_exact(&mut central).ok()?;
            (central[..42] == proved[central_at..central_at + 42]
                && central[42..46] == original_offset.to_le_bytes())
            .then_some(())?;
            compare_name(reader)
        };
        let mut index = 0;
        rows.retain(|(name, proved)| {
            let kept = audit(name, proved, descriptors[index]).is_some();
            index += 1;
            #[cfg(test)]
            if !kept {
                tests::observe_fx307(3, 1);
            }
            kept
        });
        drop(descriptors);
        if rows.is_empty() {
            return Vec::new();
        }
        rows.sort_unstable_by(|left, right| left.0.cmp(&right.0));
        #[cfg(test)]
        tests::observe_fx307(2, rows.len() as u64);
        rows
    }

    /// The retained archive for an emitted ordinary entry, only when it holds
    /// exactly the current bytes under the current method and options.
    fn qualified_compressed_entry(
        &self,
        output_name: &str,
        current: &[u8],
        options: SimpleFileOptions,
    ) -> Option<&Arc<Vec<u8>>> {
        let index = self
            .compressed_entries
            .binary_search_by(|(name, _)| name.as_str().cmp(output_name))
            .ok()?;
        let archive = &self.compressed_entries[index].1;
        let matches = cached_entry_matches(archive, output_name, current, options);
        #[cfg(test)]
        tests::observe_fx307(if matches { 5 } else { 6 }, 1);
        matches.then_some(archive)
    }

    /// Retire the retained row of a part a controlled mutation replaced.
    fn retire_compressed_entry(&mut self, stored_key: &str) {
        let output_name = stored_key.strip_prefix('/').unwrap_or(stored_key);
        self.compressed_entries
            .retain(|(name, _)| name.as_str() != output_name);
    }

    /// Refuse a forbidden literal XML character, including in unchanged parts.
    fn reject_written_xml_characters(&self, entry: &str, data: &[u8]) -> Result<()> {
        let Some((code_point, line, column)) = first_invalid_xml_character(data) else {
            return Ok(());
        };
        let name = entry.strip_prefix('/').unwrap_or(entry);
        Err(OpcError::InvalidXmlCharacter {
            part: format!("/{name}"),
            code_point,
            line,
            column,
        })
    }
}

/// The sized `Arc::new(Vec<u8>)` allocation request: two atomic counters,
/// then the `Vec` control, under the standard library's `repr(C, align(2))`
/// `ArcInner`. The `Vec` byte backing is charged separately by capacity.
/// Only the source-qualified target computes it. Others decline retention.
fn compressed_archive_backing_request_bytes() -> Option<usize> {
    if !cfg!(all(
        target_arch = "aarch64",
        target_os = "macos",
        target_pointer_width = "64",
        target_has_atomic = "ptr"
    )) {
        return None;
    }
    let counter = std::alloc::Layout::new::<std::sync::atomic::AtomicUsize>();
    let (counters, _) = counter.extend(counter).ok()?;
    let (inner, _) = counters.extend(std::alloc::Layout::new::<Vec<u8>>()).ok()?;
    Some(inner.align_to(2).ok()?.pad_to_align().size())
}

/// Fixed scratch for one bounded one-entry archive write. Bytes past its end
/// are dropped and recorded as overflow instead of failing, so the ZIP writer
/// always finishes and never reports a drop-time finalize failure.
struct BoundedScratch<'a> {
    bytes: &'a mut [u8],
    position: u64,
    end: u64,
    overflowed: bool,
}

impl Write for BoundedScratch<'_> {
    fn write(&mut self, buf: &[u8]) -> std::io::Result<usize> {
        let Some(next) = u64::try_from(buf.len())
            .ok()
            .and_then(|len| self.position.checked_add(len))
        else {
            self.overflowed = true;
            return Ok(buf.len());
        };
        match usize::try_from(self.position)
            .ok()
            .zip(usize::try_from(next).ok())
            .and_then(|(start, stop)| self.bytes.get_mut(start..stop))
        {
            Some(target) => target.copy_from_slice(buf),
            None => self.overflowed = true,
        }
        self.position = next;
        self.end = self.end.max(next);
        Ok(buf.len())
    }

    fn flush(&mut self) -> std::io::Result<()> {
        Ok(())
    }
}

impl Seek for BoundedScratch<'_> {
    fn seek(&mut self, target: SeekFrom) -> std::io::Result<u64> {
        let position = match target {
            SeekFrom::Start(offset) => Some(offset),
            SeekFrom::Current(delta) => self.position.checked_add_signed(delta),
            SeekFrom::End(delta) => self.end.checked_add_signed(delta),
        }
        .ok_or_else(|| std::io::Error::from(std::io::ErrorKind::InvalidInput))?;
        self.position = position;
        Ok(position)
    }
}

/// Run one one-entry archive write into fresh fixed scratch of `bound`
/// bytes. The writer always finishes. Overflowing the scratch or any write
/// error declines with `None`.
fn one_entry_archive(
    bound: usize,
    write: impl FnOnce(&mut ZipWriter<BoundedScratch<'_>>) -> zip::result::ZipResult<()>,
) -> Option<Vec<u8>> {
    let mut scratch = Vec::new();
    scratch.try_reserve_exact(bound).ok()?;
    scratch.resize(bound, 0);
    let mut writer = ZipWriter::new(BoundedScratch {
        bytes: scratch.as_mut_slice(),
        position: 0,
        end: 0,
        overflowed: false,
    });
    let wrote = write(&mut writer);
    #[cfg(test)]
    if wrote.is_err() {
        tests::observe_fx307_scratch(1);
    }
    let finished = writer.finish();
    #[cfg(test)]
    tests::observe_fx307_scratch(match &finished {
        Ok(written) if written.overflowed => 0,
        Ok(_) => 3,
        Err(_) => 2,
    });
    let written = finished.ok()?;
    if wrote.is_err() || written.overflowed {
        return None;
    }
    let length = usize::try_from(written.end).ok()?;
    scratch.truncate(length);
    Some(scratch)
}

/// The options a read reports for an entry the ordinary writer wrote with
/// `options`: its default platform and regular 0644 file attributes filled.
fn written_entry_options(options: SimpleFileOptions) -> SimpleFileOptions {
    let system = if cfg!(windows) {
        zip::System::Dos
    } else {
        zip::System::Unix
    };
    options.system(system).external_attributes(0o100_644 << 16)
}

/// Whether a retained one-entry archive holds exactly `current` under the
/// ordinary writer's name, method and options. Every byte is inflated and
/// compared, and the final empty read checks the CRC. Any doubt is `false`.
fn cached_entry_matches(
    archive_bytes: &[u8],
    output_name: &str,
    current: &[u8],
    options: SimpleFileOptions,
) -> bool {
    let Ok(mut archive) = ZipArchive::new(std::io::Cursor::new(archive_bytes)) else {
        return false;
    };
    if archive.len() != 1 {
        return false;
    }
    let Ok(mut file) = archive.by_index(0) else {
        return false;
    };
    if file.name_raw() != output_name.as_bytes()
        || file.options() != written_entry_options(options)
        || !file.comment().is_empty()
        || file.extra_data_fields().next().is_some()
        || file.size() != current.len() as u64
    {
        return false;
    }
    let mut chunk = [0_u8; 8192];
    let mut compared = 0;
    loop {
        let Ok(read) = file.read(&mut chunk) else {
            return false;
        };
        if read == 0 {
            return compared == current.len();
        }
        let Some(expected) = compared
            .checked_add(read)
            .and_then(|end| current.get(compared..end))
        else {
            return false;
        };
        if chunk[..read] != *expected {
            return false;
        }
        compared += read;
    }
}

/// Whether an entry is XML: a relationship or content types entry, or a part
/// whose content type ends in `xml`.
fn is_xml_entry(content_types: &ContentTypes, name: &str) -> bool {
    let lower = name.to_ascii_lowercase();
    lower.ends_with(".rels")
        || part_identity(name) == part_identity("/[Content_Types].xml")
        || content_types
            .content_type_for(&format!("/{}", name.strip_prefix('/').unwrap_or(name)))
            .is_some_and(|content_type| content_type.to_ascii_lowercase().ends_with("xml"))
}

/// The code point, line and column of the first character outside the XML
/// 1.0 `Char` production in a UTF-8 or UTF-16 entry. The byte scan keeps
/// producer XML available even when its decoder would reject that character.
fn first_invalid_xml_character(data: &[u8]) -> Option<(u32, usize, usize)> {
    if let Some(body) = data.strip_prefix(&[0xFF, 0xFE]) {
        return first_invalid_utf16_character(body, true);
    }
    if let Some(body) = data.strip_prefix(&[0xFE, 0xFF]) {
        return first_invalid_utf16_character(body, false);
    }
    if data.len() >= 4 && data[1] == 0 && data[3] == 0 {
        return first_invalid_utf16_character(data, true);
    }
    if data.len() >= 4 && data[0] == 0 && data[2] == 0 {
        return first_invalid_utf16_character(data, false);
    }
    let (offset, code_point) = data
        .iter()
        .enumerate()
        .find_map(|(index, byte)| match byte {
            0x00..=0x08 | 0x0B | 0x0C | 0x0E..=0x1F => Some((index, u32::from(*byte))),
            0xEF if data.get(index + 1) == Some(&0xBF) => match data.get(index + 2) {
                Some(0xBE) => Some((index, 0xFFFE)),
                Some(0xBF) => Some((index, 0xFFFF)),
                _ => None,
            },
            _ => None,
        })?;
    let body_start = if data.starts_with(&[0xEF, 0xBB, 0xBF]) {
        3
    } else {
        0
    };
    let mut line = 1;
    let mut line_start = body_start;
    let mut index = body_start;
    while index < offset {
        match data[index] {
            b'\r' => {
                line += 1;
                if data.get(index + 1) == Some(&b'\n') {
                    index += 1;
                }
                line_start = index + 1;
            }
            b'\n' => {
                line += 1;
                line_start = index + 1;
            }
            _ => {}
        }
        index += 1;
    }
    let column = data[line_start.min(offset)..offset]
        .iter()
        .filter(|byte| **byte & 0xC0 != 0x80)
        .count()
        + 1;
    Some((code_point, line, column))
}

fn first_invalid_utf16_character(data: &[u8], little_endian: bool) -> Option<(u32, usize, usize)> {
    let units = data.chunks_exact(2).map(|pair| {
        if little_endian {
            u16::from_le_bytes([pair[0], pair[1]])
        } else {
            u16::from_be_bytes([pair[0], pair[1]])
        }
    });
    let mut line = 1;
    let mut column = 1;
    let mut after_cr = false;
    for decoded in char::decode_utf16(units) {
        let code_point = match decoded {
            Ok(character) => u32::from(character),
            Err(error) => u32::from(error.unpaired_surrogate()),
        };
        if matches!(code_point, 0x00..=0x08 | 0x0B | 0x0C | 0x0E..=0x1F | 0xD800..=0xDFFF | 0xFFFE | 0xFFFF)
        {
            return Some((code_point, line, column));
        }
        match code_point {
            0x0D => {
                line += 1;
                column = 1;
                after_cr = true;
            }
            0x0A if after_cr => after_cr = false,
            0x0A => {
                line += 1;
                column = 1;
            }
            _ => {
                column += 1;
                after_cr = false;
            }
        }
    }
    None
}

fn try_part_identity(path: &str) -> Option<String> {
    #[cfg(test)]
    if tests::FAIL_LOOKUP_ALLOCATION.get() {
        return None;
    }
    #[cfg(test)]
    tests::observe_lookup_work(0, 1, 1, path.len());
    let capacity = path
        .bytes()
        .filter(|byte| *byte == b'/')
        .count()
        .checked_add(1)?;
    let mut segments = Vec::new();
    #[cfg(test)]
    let capacity = tests::reserve_request(2, capacity);
    let reserved = segments.try_reserve_exact(capacity);
    #[cfg(test)]
    tests::record_reserve(2, &reserved);
    reserved.ok()?;
    for segment in path.split('/') {
        #[cfg(test)]
        tests::observe_lookup_work(2, 1, 2, 0);
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop();
            }
            other => segments.push(other),
        }
    }
    let mut out = String::new();
    let capacity = path.len().checked_add(1)?.max(1);
    #[cfg(test)]
    let capacity = tests::reserve_request(3, capacity);
    let reserved = out.try_reserve_exact(capacity);
    #[cfg(test)]
    tests::record_reserve(3, &reserved);
    reserved.ok()?;
    #[cfg(test)]
    tests::LOOKUP_SCRATCH_MAX.set(
        tests::LOOKUP_SCRATCH_MAX.get().max(
            segments
                .capacity()
                .checked_mul(std::mem::size_of::<&str>())
                .unwrap()
                .checked_add(out.capacity())
                .unwrap(),
        ),
    );
    for segment in segments {
        #[cfg(test)]
        tests::observe_lookup_work(3, 1 + segment.len(), 3, 0);
        out.push('/');
        out.push_str(segment);
    }
    if out.is_empty() {
        out.push('/');
        #[cfg(test)]
        tests::observe_lookup_work(3, 1, 3, 0);
    }
    #[cfg(test)]
    tests::observe_lookup_work(4, out.len(), 4, 0);
    out.make_ascii_lowercase();
    Some(out)
}

/// Return the normalized, ASCII case-insensitive URI used to look up package parts.
pub fn part_identity(part_name: &str) -> String {
    normalize_part_name(part_name).to_ascii_lowercase()
}

fn deterministic_part_key<'a, T>(
    values: &'a HashMap<String, T>,
    part_name: &str,
) -> Option<&'a String> {
    let identity = part_identity(part_name);
    values
        .keys()
        .filter(|candidate| {
            #[cfg(test)]
            tests::KEY_VISITS.set(tests::KEY_VISITS.get().checked_add(1).unwrap());
            has_part_identity(candidate, &identity)
        })
        .min()
}

/// Debug-only note invoked once immediately before `reread`'s fallback
/// `write_to`. The note runs when that write returns an error. It does not
/// run on the fast path and it does not run for any other `write_to` caller.
/// `None` clears the note. The note must not call `reread`.
#[cfg(debug_assertions)]
#[doc(hidden)]
pub fn set_reread_zip_note(note: Option<fn()>) {
    REREAD_ZIP_NOTE.set(note);
}

#[cfg(debug_assertions)]
thread_local! {
    static REREAD_ZIP_NOTE: Cell<Option<fn()>> = const { Cell::new(None) };
}

fn note_reread_zip_write() {
    #[cfg(debug_assertions)]
    if let Some(note) = REREAD_ZIP_NOTE.get() {
        note();
    }
}

/// Whether a write stores the part or relationship owner `name` under a ZIP
/// entry that reading it back names `name` again: an absolute name with no
/// empty or dot segment and no trailing backslash, which the reader takes
/// for a directory. The ordinary entry name and the relationship entry name
/// must both pass `reject_zip_local_entry_name`. A failure there is not a
/// fast-path error. `reread` takes the ZIP fallback, and `write_to` keeps
/// its existing validation order.
fn written_as_is(name: &str) -> bool {
    let canonical = name.starts_with('/')
        && !name.ends_with('\\')
        && name
            .split('/')
            .skip(1)
            .all(|segment| !matches!(segment, "" | "." | ".."));
    canonical
        && reject_zip_local_entry_name(name.strip_prefix('/').unwrap_or(name)).is_ok()
        && reject_zip_local_entry_name(&part_name_to_rels_path(name)).is_ok()
}

/// Whether `candidate` names the part `identity` names. A name that is its
/// own normalized form, as nearly every stored name is, is compared without
/// normalizing it, so a lookup allocates nothing per stored name.
fn has_part_identity(candidate: &str, identity: &str) -> bool {
    let normalized = candidate.starts_with('/')
        && !candidate.ends_with('/')
        && !candidate.contains("//")
        && !candidate.contains("/.");
    candidate.eq_ignore_ascii_case(identity) || !normalized && part_identity(candidate) == identity
}

fn validate_part_map_identities<T>(values: &HashMap<String, T>) -> Result<()> {
    let mut identities = HashSet::with_capacity(values.len());
    let mut names = values.keys().collect::<Vec<_>>();
    names.sort_unstable();
    for name in names {
        if !identities.insert(part_identity(name)) {
            return Err(OpcError::DuplicatePartName(name.clone()));
        }
    }
    Ok(())
}

fn validate_zip_entry_identities(
    part_relationships: &[(String, Vec<u8>)],
    parts: &[(&str, &[u8])],
) -> Result<()> {
    let mut identities = HashSet::from([
        part_identity("/[Content_Types].xml"),
        part_identity("/_rels/.rels"),
    ]);
    for (name, _) in part_relationships {
        if !identities.insert(part_identity(name)) {
            return Err(OpcError::DuplicatePartName(name.clone()));
        }
    }
    for (name, _) in parts {
        if !identities.insert(part_identity(name)) {
            return Err(OpcError::DuplicatePartName((*name).to_owned()));
        }
    }
    Ok(())
}

fn pre_index_entry_count<R: Read + Seek>(reader: &mut R) -> Result<u64> {
    let file_len = reader.seek(SeekFrom::End(0))?;
    if file_len < EOCD_LEN {
        return Err(invalid_zip("end of central directory not found"));
    }

    let tail_len = file_len.min(ZIP_TAIL_LEN);
    let tail_start = file_len - tail_len;
    reader.seek(SeekFrom::Start(tail_start))?;
    let mut tail = vec![0; tail_len as usize];
    reader.read_exact(&mut tail)?;

    let last_candidate = tail.len() - EOCD_LEN as usize;
    let entry_count = (0..=last_candidate)
        .rev()
        .filter(|&offset| tail[offset..].starts_with(&EOCD_SIGNATURE))
        .filter_map(|offset| eocd_entry_count(&tail, tail_start, file_len, offset))
        .max();

    entry_count.ok_or_else(|| invalid_zip("valid end of central directory not found"))
}

// File and Cursor readers share the same physical directory scan. Indexed
// metadata supplies zip's actual UTF-8/CP437 decoder for each raw name, so
// this guard adds no second name encoding policy.
fn physical_duplicate_part_name<R: Read + Seek>(
    reader: &mut R,
    directory_start: u64,
    count: u64,
    metadata: &zip::read::ZipArchiveMetadata,
) -> Result<Option<String>> {
    let mut decoded = HashMap::new();
    for index in 0..metadata.len() {
        let entry = metadata.entry(index)?;
        let name = if entry.is_dir() {
            None
        } else {
            Some(
                normalize_part_name(entry.name()?.as_ref())
                    .trim_start_matches('/')
                    .to_owned(),
            )
        };
        decoded.insert(entry.name_raw().to_vec(), name);
    }
    reader.seek(SeekFrom::Start(directory_start))?;
    let mut identities = HashSet::new();
    for _ in 0..count {
        let mut header = [0; 46];
        reader.read_exact(&mut header)?;
        if !header.starts_with(b"PK\x01\x02") {
            return Err(invalid_zip("invalid central directory entry"));
        }
        let name_length = usize::from(read_u16(&header, 28).expect("fixed central header"));
        let mut raw_name = vec![0; name_length];
        reader.read_exact(&mut raw_name)?;
        let name = decoded
            .get(&raw_name)
            .ok_or_else(|| invalid_zip("central directory name is not indexed"))?;
        if let Some(name) = name
            && !identities.insert(name.to_ascii_lowercase())
        {
            return Ok(Some(name.clone()));
        }
        let extra = u32::from(read_u16(&header, 30).expect("fixed central header"));
        let comment = u32::from(read_u16(&header, 32).expect("fixed central header"));
        reader.seek(SeekFrom::Current(i64::from(extra + comment)))?;
    }
    Ok(None)
}

fn eocd_entry_count(tail: &[u8], tail_start: u64, file_len: u64, offset: usize) -> Option<u64> {
    let eocd = tail.get(offset..offset.checked_add(EOCD_LEN as usize)?)?;
    let comment_len = u64::from(read_u16(eocd, 20)?);
    let absolute_offset = tail_start.checked_add(offset as u64)?;
    if absolute_offset
        .checked_add(EOCD_LEN)?
        .checked_add(comment_len)?
        > file_len
    {
        return None;
    }

    let disk_number = read_u16(eocd, 4)?;
    let central_directory_disk = read_u16(eocd, 6)?;
    if disk_number != 0 || central_directory_disk != 0 {
        return None;
    }

    let entries_on_disk = read_u16(eocd, 8)?;
    let total_entries = read_u16(eocd, 10)?;
    let central_directory_size = read_u32(eocd, 12)?;
    let central_directory_offset = read_u32(eocd, 16)?;
    let uses_zip64 = entries_on_disk == u16::MAX
        || total_entries == u16::MAX
        || central_directory_size == u32::MAX
        || central_directory_offset == u32::MAX;

    if uses_zip64 {
        return zip64_entry_count(tail, tail_start, absolute_offset);
    }
    if entries_on_disk != total_entries
        || !central_directory_bounds_are_plausible(
            absolute_offset,
            u64::from(central_directory_offset),
            u64::from(central_directory_size),
        )
    {
        return None;
    }

    Some(u64::from(total_entries))
}

fn zip64_entry_count(tail: &[u8], tail_start: u64, eocd_offset: u64) -> Option<u64> {
    let locator_offset = eocd_offset.checked_sub(ZIP64_EOCD_LOCATOR_LEN)?;
    let locator = tail_slice(tail, tail_start, locator_offset, ZIP64_EOCD_LOCATOR_LEN)?;
    if !locator.starts_with(&ZIP64_EOCD_LOCATOR_SIGNATURE)
        || read_u32(locator, 4)? != 0
        || read_u32(locator, 16)? != 1
    {
        return None;
    }

    let zip64_offset = read_u64(locator, 8)?;
    let zip64 = tail_slice(tail, tail_start, zip64_offset, MIN_ZIP64_EOCD_LEN)?;
    if !zip64.starts_with(&ZIP64_EOCD_SIGNATURE) {
        return None;
    }
    let record_size = read_u64(zip64, 4)?;
    if record_size < 44
        || zip64_offset.checked_add(12)?.checked_add(record_size)? != locator_offset
        || read_u32(zip64, 16)? != 0
        || read_u32(zip64, 20)? != 0
    {
        return None;
    }

    let entries_on_disk = read_u64(zip64, 24)?;
    let total_entries = read_u64(zip64, 32)?;
    if entries_on_disk != total_entries
        || !central_directory_bounds_are_plausible(
            zip64_offset,
            read_u64(zip64, 48)?,
            read_u64(zip64, 40)?,
        )
    {
        return None;
    }

    Some(total_entries)
}

fn central_directory_bounds_are_plausible(
    directory_end: u64,
    relative_directory_offset: u64,
    directory_size: u64,
) -> bool {
    directory_end
        .checked_sub(directory_size)
        .is_some_and(|actual_directory_offset| relative_directory_offset <= actual_directory_offset)
}

fn tail_slice(tail: &[u8], tail_start: u64, absolute_offset: u64, len: u64) -> Option<&[u8]> {
    let offset = usize::try_from(absolute_offset.checked_sub(tail_start)?).ok()?;
    let len = usize::try_from(len).ok()?;
    tail.get(offset..offset.checked_add(len)?)
}

fn read_u16(bytes: &[u8], offset: usize) -> Option<u16> {
    Some(u16::from_le_bytes(
        bytes.get(offset..offset.checked_add(2)?)?.try_into().ok()?,
    ))
}

fn read_u32(bytes: &[u8], offset: usize) -> Option<u32> {
    Some(u32::from_le_bytes(
        bytes.get(offset..offset.checked_add(4)?)?.try_into().ok()?,
    ))
}

fn read_u64(bytes: &[u8], offset: usize) -> Option<u64> {
    Some(u64::from_le_bytes(
        bytes.get(offset..offset.checked_add(8)?)?.try_into().ok()?,
    ))
}

fn invalid_zip(detail: &'static str) -> OpcError {
    OpcError::Zip(zip::result::ZipError::InvalidArchive(detail.into()))
}

impl Default for OpcPackage {
    fn default() -> Self {
        Self::new()
    }
}

/// Replace the file at `path` with `bytes` through a synced sibling file.
///
/// The bytes are written to `.{file name}.{staging_tag}-{process id}-{attempt}.tmp`
/// beside the file being replaced, synced, and renamed over it, so readers see
/// the old file or the new one and never a partial write. A file name too long
/// for that staging name is shortened in it. Any failure removes the staged
/// file and leaves the destination as it was. A symbolic link at `path` is
/// followed and kept, and the file it names is replaced. On Unix the
/// replacement keeps the permission bits of the file it replaces, from the
/// moment the staged file is created. The owner, extended attributes, and
/// other hard links of that file are not carried over. A file this process
/// cannot open for writing is refused and left as it was.
///
/// A path that names a device or a FIFO, such as `/dev/null`, has no file to
/// replace. It takes the bytes in place, as a plain write would.
///
/// `staging_tag` is a fragment of a file name and must not contain a path
/// separator.
///
/// # Errors
///
/// Returns `invalid_name_message` when `path` names no file, the error of
/// opening the file to replace for writing, such as
/// [`PermissionDenied`](std::io::ErrorKind::PermissionDenied) when it is
/// read-only, an
/// [`InvalidInput`](std::io::ErrorKind::InvalidInput) error when `path` goes
/// through more than 40 symbolic links, `exhausted_message` when every staging
/// name is taken, and the I/O error of a failed write, staging, sync, or
/// rename.
pub fn write_atomic_file(
    path: &Path,
    bytes: &[u8],
    staging_tag: &str,
    invalid_name_message: &'static str,
    exhausted_message: &'static str,
) -> std::io::Result<()> {
    // Renaming over a device or a FIFO would put a regular file in its place.
    // The kernel follows every link here, including /dev/stdout.
    if std::fs::metadata(path).is_ok_and(|metadata| !metadata.is_file() && !metadata.is_dir()) {
        return std::fs::write(path, bytes);
    }
    let path = resolve_symbolic_links(path)?;
    let parent = path.parent().unwrap_or_else(|| Path::new("."));
    let file_name = path.file_name().ok_or_else(|| {
        std::io::Error::new(std::io::ErrorKind::InvalidInput, invalid_name_message)
    })?;
    let existing = std::fs::metadata(&path).ok();
    // A rename needs write access to the directory, not to the file it
    // replaces. Opening the file for writing, without truncating it, refuses
    // the files the in-place write refused, such as a read-only file or
    // another user's file.
    if existing.as_ref().is_some_and(std::fs::Metadata::is_file) {
        std::fs::OpenOptions::new().write(true).open(&path)?;
    }
    // Only Unix mode bits carry over. On Windows the staged file keeps its
    // default attributes.
    let permissions = existing
        .filter(|_| cfg!(unix))
        .map(|metadata| metadata.permissions());
    let mut options = std::fs::OpenOptions::new();
    options.write(true).create_new(true);
    // Creating the staged file with the kept mode means it is never more open
    // than the file it replaces. The umask can narrow that mode, so it is set
    // again once the file exists.
    #[cfg(unix)]
    if let Some(permissions) = &permissions {
        use std::os::unix::fs::{OpenOptionsExt as _, PermissionsExt as _};
        options.mode(permissions.mode());
    }
    // wasm targets have no process id, and std panics when asked for one. The
    // retry below covers two processes that share a staging name.
    let process_id = if cfg!(target_family = "wasm") {
        0
    } else {
        std::process::id()
    };
    for attempt in 0..128_u8 {
        let temporary = parent.join(staging_file_name(
            file_name,
            &format!(".{staging_tag}-{process_id}-{attempt}.tmp"),
        ));
        let mut file = match options.open(&temporary) {
            Ok(file) => file,
            Err(error) if error.kind() == std::io::ErrorKind::AlreadyExists => continue,
            Err(error) => return Err(error),
        };
        let result = permissions
            .clone()
            .map_or(Ok(()), |permissions| file.set_permissions(permissions))
            .and_then(|()| file.write_all(bytes))
            .and_then(|()| file.sync_all());
        drop(file);
        let result = result.and_then(|()| replace_file(&temporary, &path));
        if result.is_err() {
            let _ = std::fs::remove_file(&temporary);
        }
        return result;
    }
    Err(std::io::Error::new(
        std::io::ErrorKind::AlreadyExists,
        exhausted_message,
    ))
}

/// Name a staged file `.{file name}{suffix}`, keeping it within 255 bytes.
///
/// Common file systems refuse a longer name, so a long file name keeps only
/// the prefix that fits, cut on a character boundary.
fn staging_file_name(file_name: &std::ffi::OsStr, suffix: &str) -> std::ffi::OsString {
    let available = 255_usize.saturating_sub(1 + suffix.len());
    let mut name = std::ffi::OsString::from(".");
    if file_name.len() <= available {
        name.push(file_name);
    } else {
        let file_name = file_name.to_string_lossy();
        let mut end = available.min(file_name.len());
        while !file_name.is_char_boundary(end) {
            end -= 1;
        }
        name.push(&file_name[..end]);
    }
    name.push(suffix);
    name
}

/// Follow symbolic links from `path` to the file a save replaces.
///
/// A relative link target resolves against the directory holding the link,
/// and a dangling link resolves to the missing file it names.
fn resolve_symbolic_links(path: &Path) -> std::io::Result<PathBuf> {
    let mut resolved = path.to_path_buf();
    // Up to 40 links are followed, the Linux limit, so 41 paths are checked.
    // A longer chain is treated as a loop.
    for _ in 0..=40 {
        match std::fs::symlink_metadata(&resolved) {
            Ok(metadata) if metadata.file_type().is_symlink() => {
                let target = std::fs::read_link(&resolved)?;
                resolved = match resolved.parent() {
                    Some(parent) => parent.join(target),
                    None => target,
                };
            }
            _ => return Ok(resolved),
        }
    }
    Err(std::io::Error::new(
        std::io::ErrorKind::InvalidInput,
        "too many levels of symbolic links",
    ))
}

#[cfg(not(target_os = "windows"))]
fn replace_file(source: &Path, destination: &Path) -> std::io::Result<()> {
    std::fs::rename(source, destination)
}

#[cfg(target_os = "windows")]
fn replace_file(source: &Path, destination: &Path) -> std::io::Result<()> {
    use std::os::windows::ffi::OsStrExt;

    const MOVEFILE_REPLACE_EXISTING: u32 = 0x1;
    const MOVEFILE_WRITE_THROUGH: u32 = 0x8;

    #[link(name = "kernel32")]
    unsafe extern "system" {
        fn MoveFileExW(
            existing_file_name: *const u16,
            new_file_name: *const u16,
            flags: u32,
        ) -> i32;
    }

    let source: Vec<u16> = source.as_os_str().encode_wide().chain(Some(0)).collect();
    let destination: Vec<u16> = destination
        .as_os_str()
        .encode_wide()
        .chain(Some(0))
        .collect();
    // SAFETY: both path buffers are NUL-terminated and remain alive for the call.
    let replaced = unsafe {
        MoveFileExW(
            source.as_ptr(),
            destination.as_ptr(),
            MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH,
        )
    };
    if replaced == 0 {
        Err(std::io::Error::last_os_error())
    } else {
        Ok(())
    }
}

#[cfg(test)]
fn docx_package() -> OpcPackage {
    let mut package = OpcPackage::with_main_part(
        "word/document.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    );
    package.content_types.add_override(
        "/word/styles.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
    );
    package
}

/// Collapse `.` and `..` segments in an absolute part name.
///
/// A `..` that would escape the package root is dropped, matching how OPC
/// consumers treat over-long parent traversals.
fn normalize_part_name(path: &str) -> String {
    let mut segments: Vec<&str> = Vec::new();
    for segment in path.split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop();
            }
            other => segments.push(other),
        }
    }

    let mut out = String::with_capacity(path.len());
    for segment in segments {
        out.push('/');
        out.push_str(segment);
    }
    if out.is_empty() { "/".to_string() } else { out }
}

/// Convert a .rels file path to the part name it belongs to.
/// e.g. "word/_rels/document.xml.rels" → "/word/document.xml"
fn rels_path_to_part_name(rels_path: &str) -> String {
    // Strip the ".rels" suffix once (`trim_end_matches` would strip repeats,
    // turning "a.rels.rels" into "a") and drop only the "_rels" path segment
    // that directly precedes the file name.
    let lowercase = rels_path.to_ascii_lowercase();
    let without_suffix = if lowercase.ends_with(".rels") {
        &rels_path[..rels_path.len() - ".rels".len()]
    } else {
        rels_path
    };
    let lowercase = without_suffix.to_ascii_lowercase();
    let path = match lowercase.rfind("_rels/") {
        Some(pos) => format!(
            "{}{}",
            &without_suffix[..pos],
            &without_suffix[pos + "_rels/".len()..]
        ),
        None => without_suffix.to_string(),
    };
    if path.starts_with('/') {
        path
    } else {
        format!("/{path}")
    }
}

/// Refuse a ZIP entry name that pinned `zip` 9.0.3 `ZipWriter::start_file`
/// rejects before it writes the payload.
///
/// The local-header types are private. `SimpleFileOptions::default` adds no
/// extra field, and the fixed local header is the 30-byte ZIP local file
/// header. Their sum with the file name must stay below `u16::MAX`. The
/// boundary is pinned by `zip_entries_and_write_to_share_pinned_zip_name_limit`
/// against that writer, not against this constant alone.
fn reject_zip_local_entry_name(name: &str) -> Result<()> {
    const LOCAL_HEADER_WITHOUT_NAME_OR_EXTRA: usize = 30;
    if LOCAL_HEADER_WITHOUT_NAME_OR_EXTRA.saturating_add(name.len()) >= usize::from(u16::MAX) {
        return Err(zip::result::ZipError::InvalidArchive(
            "ZipLocalBlock + filename + extra fields must be less than 64KiB when combined".into(),
        )
        .into());
    }
    Ok(())
}

/// Convert a part name to its .rels file path.
/// e.g. "/word/document.xml" → "word/_rels/document.xml.rels"
fn part_name_to_rels_path(part_name: &str) -> String {
    let name = part_name.strip_prefix('/').unwrap_or(part_name);
    if let Some(pos) = name.rfind('/') {
        let dir = &name[..pos];
        let file = &name[pos + 1..];
        format!("{dir}/_rels/{file}.rels")
    } else {
        format!("_rels/{name}.rels")
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn fx299_parsed_part_ids_keep_graph_before_uniqueness_reuse() {
        let mut package = OpcPackage::new();
        package.content_types.add_default("xml", "application/xml");
        package.set_part("/first.xml", b"<first/>".to_vec());
        package.set_part("/second.xml", b"<second/>".to_vec());
        let xml = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="urn:opaque" Target="second.xml"/></Relationships>"#;
        for owner in ["/first.xml", "/second.xml"] {
            let parsed = Relationships::from_xml(xml).unwrap();
            assert!(parsed.is_as_read());
            assert_eq!(parsed.to_xml().unwrap().as_slice(), xml);
            package.set_part_rels(owner, parsed);
        }
        package.validate_graph().unwrap();
        let mut bytes = std::io::Cursor::new(Vec::new());
        package.write_to(&mut bytes).unwrap();
        let reopened = OpcPackage::from_reader(std::io::Cursor::new(bytes.into_inner())).unwrap();
        assert_eq!(reopened.parts, package.parts);
        assert_eq!(
            reopened.content_types.defaults,
            package.content_types.defaults
        );
        for owner in ["/first.xml", "/second.xml"] {
            assert_eq!(
                reopened.part_rels[owner].items,
                package.part_rels[owner].items
            );
            assert_eq!(reopened.part_rels[owner].to_xml().unwrap().as_slice(), xml);
        }
        struct Reset;
        impl Drop for Reset {
            fn drop(&mut self) {
                crate::relationship::FX299_ID_WORK.set(None);
                crate::relationship::FX299_AS_READ_WORK.set(None);
            }
        }
        let _reset = Reset;
        crate::relationship::FX299_ID_WORK.set(Some([0; 2]));
        crate::relationship::FX299_AS_READ_WORK.set(Some([0; 2]));
        package.validate_graph().unwrap();
        let work = crate::relationship::FX299_ID_WORK.replace(None).unwrap();
        let as_read = crate::relationship::FX299_AS_READ_WORK
            .replace(None)
            .unwrap();
        eprintln!(
            "F299_SEMANTIC_READY parsed-uniqueness complete-graph-and-zip=true actual-checker-work={work:?} as-read-work={as_read:?}"
        );
        assert_eq!(
            work,
            [1, 0],
            "F299_WORK_RED only root checker remains when actual part receipts prove uniqueness"
        );
        assert_eq!(
            as_read,
            [2, 2],
            "every part set pays its complete as-read comparison and counter scan"
        );
    }

    /// A6, OPC. The relationship checker work of a graph check stays at the
    /// root and the changed set as the package grows, the changed set keeps
    /// the exact checker, and the as-read comparisons stay visible.
    #[test]
    fn fx299_uniqueness_leaf_work_is_bounded_with_visible_fallback() {
        let rels = |index: usize, owners: usize| {
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="urn:opaque" Target="p{}.xml"/><Relationship Id="rId2" Type="urn:opaque" Target="https://example.com/{index}" TargetMode="External"/></Relationships>"#,
                (index + 1) % owners
            )
        };
        struct Reset;
        impl Drop for Reset {
            fn drop(&mut self) {
                crate::relationship::FX299_ID_WORK.set(None);
                crate::relationship::FX299_AS_READ_WORK.set(None);
            }
        }
        let _reset = Reset;
        let mut observed = Vec::new();
        for owners in [2, 12] {
            let mut package = OpcPackage::new();
            package.content_types.add_default("xml", "application/xml");
            for index in 0..owners {
                let owner = format!("/p{index}.xml");
                package.set_part(&owner, format!("<p{index}/>").into_bytes());
                let xml = rels(index, owners);
                let parsed = Relationships::from_xml(xml.as_bytes()).unwrap();
                assert!(parsed.is_as_read());
                package.set_part_rels(&owner, parsed);
            }
            package.part_rels.get_mut("/p0.xml").unwrap().items[0].target = "p0.xml".into();
            assert!(!package.part_rels["/p0.xml"].is_as_read());
            let mut duplicate = package.clone();
            let changed = duplicate.part_rels.get_mut("/p0.xml").unwrap();
            changed.items.push(changed.items[1].clone());
            assert!(matches!(
                duplicate.validate_graph(),
                Err(OpcError::InvalidRelationship)
            ));
            let mut bytes = std::io::Cursor::new(Vec::new());
            package.write_to(&mut bytes).unwrap();
            let reopened =
                OpcPackage::from_reader(std::io::Cursor::new(bytes.into_inner())).unwrap();
            assert_eq!(reopened.parts, package.parts);
            for (owner, relationships) in &package.part_rels {
                assert_eq!(reopened.part_rels[owner].items, relationships.items);
            }
            crate::relationship::FX299_ID_WORK.set(Some([0; 2]));
            crate::relationship::FX299_AS_READ_WORK.set(Some([0; 2]));
            package.validate_graph().unwrap();
            let work = crate::relationship::FX299_ID_WORK.replace(None).unwrap();
            let as_read = crate::relationship::FX299_AS_READ_WORK
                .replace(None)
                .unwrap();
            observed.push((owners, work, as_read));
        }
        eprintln!(
            "F299_SEMANTIC_READY uniqueness-bound changed-set-refuses-duplicate=true zip=true observed={observed:?}"
        );
        assert_eq!(
            observed,
            [(2, [2, 2], [2, 4]), (12, [2, 2], [12, 24])],
            "F299_WORK_RED checker work stays at the root and changed set, as-read work stays visible"
        );
    }

    #[test]
    fn fx299_changed_root_and_role_errors_keep_full_authority() {
        let xml = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="urn:opaque" Target="target.xml"/></Relationships>"#;
        let parsed = Relationships::from_xml(xml).unwrap();
        assert!(parsed.is_as_read());
        let mut changed = parsed.clone();
        changed.items[0].target = "other.xml".into();
        assert!(!changed.is_as_read());
        changed.validate_ids().unwrap();
        changed.items[0].target = "target.xml".into();
        assert!(changed.is_as_read());
        let id = changed.add("urn:added", "new.xml");
        changed.items.retain(|item| item.id != id);
        assert!(!changed.is_as_read(), "real ID counter remains advanced");
        changed.validate_ids().unwrap();
        let mut duplicate = parsed.clone();
        duplicate.items.push(duplicate.items[0].clone());
        assert!(!duplicate.is_as_read());
        assert!(matches!(
            duplicate.validate_ids(),
            Err(OpcError::InvalidRelationship)
        ));
        let mut package = OpcPackage::new();
        package.package_rels = duplicate;
        package.part_rels.insert("/owner.xml".into(), parsed);
        assert!(matches!(
            package.validate_graph(),
            Err(OpcError::InvalidRelationship)
        ));
        let stray = OpcPackage::from_reader(package_zip(&[
            ("[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>"#),
            ("_rels/.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#),
            (".rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#),
            ("a.xml", b"<a/>"),
        ])).unwrap();
        assert!(stray.part_rels.contains_key("/"));
        assert_rereads_as_written(&stray, &stray);
        assert!(matches!(stray.clone().reread(&stray),
            Err(OpcError::DuplicatePartName(name)) if name == "_rels/.rels"));
        eprintln!(
            "F299_CONTROL_PASS changed-counter restored duplicate-root special-role full-authority"
        );
    }

    use super::*;

    #[test]
    fn f296_borrowed_package_lookup_keeps_exact_alias_winners() {
        let mut package = OpcPackage::new();
        let keys = [
            "/A/B.xml",
            "a/./b.xml",
            "/a//b.xml",
            "a/x/../B.xml",
            "/../../a/B.xml",
            "",
            "/",
            "../",
            "/É/ß.xml",
            "/é/ß.xml",
            "/a/%42.xml",
            r"/a\B.xml",
        ];
        for (index, key) in keys.iter().enumerate() {
            package
                .parts
                .insert((*key).into(), Arc::new(vec![index as u8]));
            let mut rels = Relationships::new();
            rels.add_with_id("rId1", "type", &format!("{index}.xml"));
            package.part_rels.insert((*key).into(), rels);
        }
        let before = package.parts.clone();
        let relationship_bytes = package
            .part_rels
            .iter()
            .map(|(key, rels)| (key.clone(), rels.to_xml().unwrap()))
            .collect::<HashMap<_, _>>();
        let lookup = package.try_lookup().unwrap();
        for name in keys.into_iter().chain([
            "A/b.xml",
            "/a/b.xml",
            "/a/missing.xml",
            "/missing",
            "../../",
            "/É/SS.xml",
        ]) {
            assert_eq!(try_part_identity(name).unwrap(), part_identity(name));
            assert_eq!(lookup.get_part(name), package.get_part(name));
            assert_eq!(lookup.contains_part(name), package.contains_part(name));
            match (lookup.get_part_shared(name), package.get_part_shared(name)) {
                (Some(left), Some(right)) => assert!(std::ptr::eq(left, right)),
                (None, None) => {}
                _ => panic!("shared alias presence changed: {name}"),
            }
            match (lookup.get_part_rels(name), package.get_part_rels(name)) {
                (Some(left), Some(right)) => assert!(std::ptr::eq(left, right)),
                (None, None) => {}
                _ => panic!("relationship alias presence changed: {name}"),
            }
        }
        assert_eq!(
            lookup.get_part("a/./b.xml"),
            package
                .parts
                .get("/../../a/B.xml")
                .map(|bytes| bytes.as_slice())
        );
        assert_eq!(package.parts, before);
        for (key, bytes) in relationship_bytes {
            assert_eq!(package.part_rels[&key].to_xml().unwrap(), bytes);
        }
    }

    #[test]
    fn f296_lookup_normalization_decline_uses_original_getter() {
        struct Restore(bool);
        impl Drop for Restore {
            fn drop(&mut self) {
                FAIL_LOOKUP_ALLOCATION.set(self.0);
            }
        }
        let mut package = OpcPackage::new();
        package
            .parts
            .insert("/a//B.xml".into(), Arc::new(Vec::new()));
        package.parts.insert("a/b.xml".into(), Arc::new(vec![9]));
        package
            .part_rels
            .insert("/a/B.xml".into(), Relationships::new());
        let lookup = package.try_lookup().unwrap();
        let _restore = Restore(FAIL_LOOKUP_ALLOCATION.replace(true));
        assert!(package.try_lookup().is_none());
        for name in ["/A/b.xml", "absent", ""] {
            assert_eq!(lookup.get_part(name), package.get_part(name));
            assert_eq!(lookup.contains_part(name), package.contains_part(name));
            assert_eq!(
                lookup.get_part_shared(name).map(Arc::as_ptr),
                package.get_part_shared(name).map(Arc::as_ptr)
            );
            assert_eq!(
                lookup.get_part_rels(name).map(std::ptr::from_ref),
                package.get_part_rels(name).map(std::ptr::from_ref)
            );
        }
        assert!(lookup.contains_part("a/b.xml"));
        assert_eq!(lookup.get_part("a/b.xml"), Some([].as_slice()));
    }

    #[test]
    fn f296_borrowed_lookup_drops_before_public_mutation() {
        let mut package = OpcPackage::new();
        package.parts.insert("a/b.xml".into(), Arc::new(vec![1]));
        package
            .part_rels
            .insert("a/b.xml".into(), Relationships::new());
        let held = {
            let view = package.try_lookup().unwrap();
            Arc::clone(view.get_part_shared("/a/b.xml").unwrap())
        };
        package.parts.insert("/A/B.xml".into(), Arc::new(vec![2]));
        let mut replacement = Relationships::new();
        replacement.add_with_id("new", "type", "new.xml");
        package.part_rels.insert("/A/B.xml".into(), replacement);
        {
            let view = package.try_lookup().unwrap();
            assert_eq!(view.get_part("a/b.xml"), Some([2].as_slice()));
            assert_eq!(view.get_part_rels("a/b.xml").unwrap().items[0].id, "new");
        }
        package.parts.remove("/A/B.xml");
        package.part_rels.remove("/A/B.xml");
        assert_eq!(
            package.try_lookup().unwrap().get_part("a/b.xml"),
            Some([1].as_slice())
        );
        assert!(
            package
                .try_lookup()
                .unwrap()
                .get_part_rels("a/b.xml")
                .unwrap()
                .items
                .is_empty()
        );
        assert_eq!(held.as_slice(), [1]);
    }

    thread_local! {
        pub(super) static FAIL_LOOKUP_ALLOCATION: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
        // Calls/bytes at actual normalization and comparison sites. Comparison
        // bytes are offered extents, not claimed std comparator reads or CPU.
        pub(super) static LOOKUP_WORK: std::cell::Cell<[usize; 9]> = const { std::cell::Cell::new([0; 9]) };
        pub(super) static LOOKUP_SCRATCH_MAX: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
        pub(super) static KEY_VISITS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    }

    #[test]
    fn f296_real_extra_key_scan_breaks_lookup_budget() {
        let mut package = OpcPackage::new();
        for index in 0..64 {
            package
                .parts
                .insert(format!("/p/{index}"), Arc::new(vec![index as u8]));
        }
        let observe = |extra: bool| {
            KEY_VISITS.set(0);
            let lookup = package.try_lookup().unwrap();
            for index in 0..64 {
                assert_eq!(
                    lookup.get_part(&format!("/p/{index}")),
                    Some([index as u8].as_slice())
                );
            }
            if extra {
                assert_eq!(package.get_part("/p/63"), Some([63].as_slice()));
            }
            let visits = KEY_VISITS.get();
            eprintln!(
                "F296_KEY_SENSITIVITY semantic_ready=true extra={extra} actual_key_visits={visits}"
            );
            visits
        };
        assert_eq!(observe(false), 64);
        let extra = observe(true);
        assert_eq!(extra, 128);
        assert!(
            std::panic::catch_unwind(|| assert!(extra <= 64, "same stored-key budget")).is_err()
        );
        assert_eq!(observe(false), 64);
    }

    pub(super) fn observe_lookup_work(first: usize, amount: usize, second: usize, bytes: usize) {
        let mut work = LOOKUP_WORK.get();
        work[first] = work[first]
            .checked_add(amount)
            .expect("lookup control work overflow");
        work[second] = work[second]
            .checked_add(bytes)
            .expect("lookup control byte overflow");
        LOOKUP_WORK.set(work);
    }

    #[test]
    fn f296_repeated_package_lookup_does_not_rescan_stored_keys() {
        let mut package = OpcPackage::new();
        for i in 0..64 {
            package
                .parts
                .insert(format!("/parts/{i}.xml"), Arc::new(vec![i as u8]));
        }
        let original = package.parts.clone();
        KEY_VISITS.set(0);
        LOOKUP_WORK.set([0; 9]);
        LOOKUP_SCRATCH_MAX.set(0);
        let lookup = package.try_lookup().unwrap();
        for i in 0..64 {
            assert_eq!(
                lookup.get_part(&format!("parts/{i}.xml")),
                Some([i as u8].as_slice())
            );
        }
        let visits = KEY_VISITS.get();
        let work = LOOKUP_WORK.get();
        let metadata_bytes = std::mem::size_of_val(&lookup)
            + (lookup.part_keys.capacity() + lookup.relationship_keys.capacity())
                * std::mem::size_of::<(String, &String)>()
            + lookup
                .part_keys
                .iter()
                .chain(&lookup.relationship_keys)
                .map(|(identity, _)| identity.capacity())
                .sum::<usize>();
        assert_eq!(package.parts, original);
        eprintln!(
            "F296_PACKAGE_ACCOUNTING normalization_calls_inputbytes_segments_copybytes_lowerbytes_sortcalls_sortofferedbytes_querycalls_queryofferedbytes={work:?} retained_metadata_bytes={metadata_bytes} actual_row_bytes={} normalization_scratch_max={} not_allocator_bytes_or_RSS=true",
            std::mem::size_of::<(String, &String)>(),
            LOOKUP_SCRATCH_MAX.get()
        );
        assert_eq!(
            work[0], 128,
            "64 actual construction plus64 query normalizations"
        );
        assert!(work[5] > 0 && work[7] > 0);
        assert!(
            work[5] + work[7] < 64 * 64,
            "including actual build-sort and query comparison calls"
        );
        eprintln!(
            "F296_PACKAGE_SEMANTIC_READY queries=64 entries=64 actual_stored_key_visits={visits}"
        );
        assert!(
            visits <= 64,
            "repeated immutable queries rescan stored keys: {visits}"
        );
    }

    thread_local! {
        static OPEN_PAYLOADS: std::cell::RefCell<Option<Vec<(usize, bool)>>> = const {
            std::cell::RefCell::new(None)
        };
    }

    pub(super) fn observe_open_payload(bytes: usize, same_buffer: bool) {
        OPEN_PAYLOADS.with(|slot| {
            if let Some(observations) = slot.borrow_mut().as_mut() {
                observations.push((bytes, same_buffer));
            }
        });
    }

    thread_local! {
        pub(super) static FAIL_CAPACITY_HINT: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
        static CAPACITY_HINTS: std::cell::RefCell<Option<Vec<[u64; 5]>>> = const {
            std::cell::RefCell::new(None)
        };
    }

    pub(super) fn observe_capacity_hint(
        declared: u64,
        remaining: u64,
        hint: usize,
        request: usize,
        failed: bool,
    ) {
        CAPACITY_HINTS.with(|slot| {
            if let Some(requests) = slot.borrow_mut().as_mut() {
                requests.push([
                    declared,
                    remaining,
                    hint as u64,
                    request as u64,
                    u64::from(failed),
                ]);
            }
        });
    }

    #[test]
    fn fx303_capacity_hint_does_not_admit_header() {
        let payload = vec![0x7f; 100_000];
        let entries = [
            ("[Content_Types].xml", MINIMAL_CONTENT_TYPES),
            ("media/bytes.bin", payload.as_slice()),
        ];
        let input = package_zip(&entries).into_inner();
        for fault in [false, true] {
            CAPACITY_HINTS.with(|slot| *slot.borrow_mut() = Some(Vec::new()));
            FAIL_CAPACITY_HINT.with(|flag| flag.set(fault));
            let result = OpcPackage::from_reader(std::io::Cursor::new(&input));
            FAIL_CAPACITY_HINT.with(|flag| flag.set(false));
            let package = result.unwrap();
            assert_eq!(
                package.get_part("/media/bytes.bin"),
                Some(payload.as_slice())
            );
            let requests = CAPACITY_HINTS.with(|slot| slot.borrow_mut().take().unwrap());
            assert_eq!(requests.len(), 2);
            for [declared, remaining, hint, request, failed] in requests {
                assert_eq!(hint, declared.min(remaining).min(65_536));
                if fault {
                    assert_eq!(request, usize::MAX as u64);
                    assert!(
                        failed != 0,
                        "actual overflow reserve must decline, then bounded reading continues"
                    );
                } else {
                    assert_eq!(request, hint);
                    assert_eq!(failed, 0);
                }
            }
        }
        // Mutate the actual central-directory declaration. It must refuse
        // before attempting a hint for the falsely advertised payload.
        let mut lying = input.clone();
        let central = lying
            .windows(4)
            .enumerate()
            .filter_map(|(i, bytes)| (bytes == b"PK\x01\x02").then_some(i))
            .next_back()
            .unwrap();
        lying[central + 24..central + 28].copy_from_slice(&u32::MAX.to_le_bytes());
        CAPACITY_HINTS.with(|slot| *slot.borrow_mut() = Some(Vec::new()));
        let result = OpcPackage::from_reader_with_limits(
            std::io::Cursor::new(&lying),
            PackageReadLimits {
                max_entries: 10,
                max_part_uncompressed_bytes: 200_000,
                max_total_uncompressed_bytes: 300_000,
            },
        );
        assert!(matches!(
            result,
            Err(OpcError::PackageLimitExceeded {
                kind: "part size",
                limit: 200_000
            })
        ));
        let requests = CAPACITY_HINTS.with(|slot| slot.borrow_mut().take().unwrap());
        assert!(requests.iter().all(|row| row[0] <= 200_000));
        assert_eq!(input, package_zip(&entries).into_inner());
    }

    #[test]
    fn fx303_moves_open_payloads_after_validation() {
        let mut observed = Vec::new();
        for count in [0, 1, 4] {
            let payloads: Vec<Vec<u8>> = (0..count)
                .map(|index| vec![index as u8 + 1; 80_000 + index * 101])
                .collect();
            let names: Vec<String> = (0..count).map(|i| format!("media/item{i}.bin")).collect();
            let mut entries = vec![("[Content_Types].xml", MINIMAL_CONTENT_TYPES)];
            entries.extend(
                names
                    .iter()
                    .zip(&payloads)
                    .map(|(name, bytes)| (name.as_str(), bytes.as_slice())),
            );
            let input = package_zip(&entries);
            let original = input.get_ref().clone();
            OPEN_PAYLOADS.with(|slot| *slot.borrow_mut() = Some(Vec::new()));
            let package = OpcPackage::from_reader(input).unwrap();
            let copies = OPEN_PAYLOADS.with(|slot| slot.borrow_mut().take().unwrap());
            assert_eq!(package.parts.len(), count);
            for (name, payload) in names.iter().zip(&payloads) {
                assert_eq!(
                    package.get_part(&format!("/{name}")),
                    Some(payload.as_slice())
                );
            }
            assert_eq!(copies.len(), count);
            let held = package.clone();
            let mut changed = package.clone();
            if count != 0 {
                let first = changed.parts.get_mut(&format!("/{}", names[0])).unwrap();
                Arc::make_mut(first)[0] = 99;
                assert_eq!(
                    held.get_part(&format!("/{}", names[0])).unwrap(),
                    payloads[0]
                );
            }
            let mut saved = std::io::Cursor::new(Vec::new());
            package.write_to(&mut saved).unwrap();
            saved.set_position(0);
            let reopened = OpcPackage::from_reader(saved).unwrap();
            assert_eq!(reopened.parts, package.parts);
            assert_eq!(
                package.content_types.to_xml().unwrap(),
                reopened.content_types.to_xml().unwrap()
            );
            assert_eq!(package_zip(&entries).into_inner(), original);
            observed.extend(copies);
        }
        let copied_payload_bytes: usize = observed
            .iter()
            .filter(|(_, same)| !same)
            .map(|(bytes, _)| bytes)
            .sum();
        assert!(observed.iter().map(|(bytes, _)| bytes).sum::<usize>() > 400_000);
        eprintln!("F303 exact semantics complete before copied-byte gate");
        assert_eq!(
            copied_payload_bytes, 0,
            "ordinary expanded payloads must keep the actual read buffer"
        );
    }

    #[test]
    fn issue435_trailing_newline_keeps_provider_accepted_packages_readable() {
        let mut bytes = package_zip(&[
            ("[Content_Types].xml", MINIMAL_CONTENT_TYPES),
            ("word/document.xml", b"<document/>"),
        ])
        .into_inner();
        bytes.push(b'\n');
        let original = bytes.clone();
        assert_eq!(
            ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap().len(),
            2
        );
        for limits in [
            PackageReadLimits::UNBOUNDED,
            PackageReadLimits {
                max_entries: 8,
                max_part_uncompressed_bytes: 4096,
                max_total_uncompressed_bytes: 8192,
            },
        ] {
            let package = OpcPackage::from_reader_with_limits(std::io::Cursor::new(&bytes), limits)
                .expect("provider-accepted trailing newline must remain readable");
            assert_eq!(
                package.get_part("/word/document.xml"),
                Some(b"<document/>".as_slice())
            );
        }
        assert_eq!(bytes, original);
    }

    #[test]
    fn issue435_trailing_newline_cannot_hide_a_physical_duplicate_name() {
        let mut bytes = package_zip(&[
            ("[Content_Types].xml", MINIMAL_CONTENT_TYPES),
            ("word/document.xml", b"<first/>"),
            ("word/documenx.xml", b"<second/>"),
        ])
        .into_inner();
        replace_zip_name(&mut bytes, b"word/documenx.xml", b"word/document.xml", true);
        bytes.push(b'\n');
        let original = bytes.clone();
        assert_eq!(
            ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap().len(),
            2
        );
        for limits in [
            PackageReadLimits::UNBOUNDED,
            PackageReadLimits {
                max_entries: 8,
                max_part_uncompressed_bytes: 4096,
                max_total_uncompressed_bytes: 8192,
            },
        ] {
            let result = OpcPackage::from_reader_with_limits(std::io::Cursor::new(&bytes), limits);
            assert!(
                matches!(&result, Err(OpcError::DuplicatePartName(part)) if part == "word/document.xml"),
                "{result:?}"
            );
        }
        assert_eq!(bytes, original);
    }

    #[test]
    fn issue435_exact_physical_duplicate_parts_are_named_on_every_read_route() {
        for (name, other) in [
            ("word/document.xml", "word/documenx.xml"),
            ("ppt/slides/slide1.xml", "ppt/slides/slide2.xml"),
        ] {
            let mut bytes = package_zip(&[
                ("[Content_Types].xml", MINIMAL_CONTENT_TYPES),
                (name, b"<first/>"),
                (other, b"<second/>"),
            ])
            .into_inner();
            replace_zip_name(&mut bytes, other.as_bytes(), name.as_bytes(), true);
            let original = bytes.clone();
            assert_eq!(
                pre_index_entry_count(&mut std::io::Cursor::new(&bytes)).unwrap(),
                3
            );
            assert_eq!(
                ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap().len(),
                2,
                "the physical duplicate must really be hidden by indexing"
            );
            for limits in [
                PackageReadLimits::UNBOUNDED,
                PackageReadLimits {
                    max_entries: 8,
                    max_part_uncompressed_bytes: 4096,
                    max_total_uncompressed_bytes: 8192,
                },
            ] {
                let result =
                    OpcPackage::from_reader_with_limits(std::io::Cursor::new(&bytes), limits);
                assert!(
                    matches!(&result, Err(OpcError::DuplicatePartName(part)) if part == name),
                    "physical duplicate {name} must be named, got {result:?}"
                );
            }
            assert_eq!(bytes, original);
        }
    }

    #[test]
    fn issue435_literal_forbidden_characters_refuse_xml_reads_without_sanitizing() {
        for name in [
            "word/document.xml",
            "ppt/slides/slide1.xml",
            "docProps/app.xml",
        ] {
            let bytes = package_zip(&[
                ("[Content_Types].xml", MINIMAL_CONTENT_TYPES),
                (name, b"<root>\x01</root>"),
            ])
            .into_inner();
            let original = bytes.clone();
            let result = OpcPackage::from_reader(std::io::Cursor::new(&bytes));
            assert!(
                matches!(&result,
                Err(OpcError::InvalidXmlCharacter { part, code_point: 1, line: 1, column: 7 })
                if part == &format!("/{name}")),
                "{name}: {result:?}"
            );
            assert_eq!(bytes, original);
        }
        let package = OpcPackage::from_reader(package_zip(&[
            ("[Content_Types].xml", MINIMAL_CONTENT_TYPES),
            (
                "custom/opaque.xml",
                b"<foreign xmlns='urn:opaque'>_x0001_\t\r\n</foreign>",
            ),
            ("binary.bin", b"\x00\x01\xff"),
        ]))
        .unwrap();
        assert_eq!(
            package.get_part("/binary.bin"),
            Some(b"\x00\x01\xff".as_slice())
        );
        let saved = package_bytes(&package);
        let reopened = OpcPackage::from_reader(std::io::Cursor::new(saved)).unwrap();
        assert_eq!(
            reopened.get_part("/custom/opaque.xml"),
            package.get_part("/custom/opaque.xml")
        );
    }

    #[test]
    fn issue435_physical_duplicate_guard_reuses_zip_non_ascii_decoding() {
        for utf8 in [false, true] {
            let mut bytes = package_zip(&[
                ("[Content_Types].xml", MINIMAL_CONTENT_TYPES),
                ("aa.bin", b"first"),
                ("bb.bin", b"second"),
            ])
            .into_inner();
            for name in [b"aa.bin", b"bb.bin"] {
                replace_zip_name(&mut bytes, name, b"x\x82.bin", utf8);
            }
            assert!(
                matches!(OpcPackage::from_reader(std::io::Cursor::new(&bytes)),
                Err(OpcError::DuplicatePartName(name)) if name == "xé.bin")
            );
            let mut prefixed = b"self-extracting-prefix".to_vec();
            prefixed.extend_from_slice(&bytes);
            assert!(
                matches!(OpcPackage::from_reader(std::io::Cursor::new(prefixed)),
                Err(OpcError::DuplicatePartName(name)) if name == "xé.bin")
            );
        }
    }

    #[test]
    fn shared_part_lookup_reuses_case_equivalent_allocation() {
        let mut package = OpcPackage::new();
        package.set_part("/word/styles.xml", b"styles".to_vec());
        let first = package.get_part_shared("/word/styles.xml").unwrap();
        let equivalent = package.get_part_shared("/WORD/STYLES.XML").unwrap();
        assert!(Arc::ptr_eq(first, equivalent));
        let cloned = package.clone();
        assert!(Arc::ptr_eq(
            first,
            cloned.get_part_shared("/word/styles.xml").unwrap()
        ));
        assert!(package.get_part_shared("/missing.xml").is_none());
    }

    fn package_zip(entries: &[(&str, &[u8])]) -> std::io::Cursor<Vec<u8>> {
        package_zip_with_comment(entries, &[])
    }

    fn package_zip_with_comment(
        entries: &[(&str, &[u8])],
        comment: &[u8],
    ) -> std::io::Cursor<Vec<u8>> {
        let mut buffer = std::io::Cursor::new(Vec::new());
        {
            let mut zip = ZipWriter::new(&mut buffer);
            let options = SimpleFileOptions::default();
            for (name, data) in entries {
                zip.start_file(name, options).unwrap();
                zip.write_all(data).unwrap();
            }
            zip.set_raw_comment(comment.to_vec().into_boxed_slice())
                .unwrap();
            zip.finish().unwrap();
        }
        buffer.set_position(0);
        buffer
    }

    fn replace_zip_name(bytes: &mut [u8], old: &[u8], raw: &[u8], utf8: bool) {
        assert_eq!(old.len(), raw.len());
        let mut changed = 0;
        for offset in 0..bytes.len().saturating_sub(46) {
            let (header, flags, length) = match &bytes[offset..offset + 4] {
                b"PK\x03\x04" => (30, 6, 26),
                b"PK\x01\x02" => (46, 8, 28),
                _ => continue,
            };
            let name_len = u16::from_le_bytes(
                bytes[offset + length..offset + length + 2]
                    .try_into()
                    .unwrap(),
            ) as usize;
            let start = offset + header;
            if name_len != old.len() || bytes.get(start..start + name_len) != Some(old) {
                continue;
            }
            bytes[start..start + name_len].copy_from_slice(raw);
            let mut value = u16::from_le_bytes(
                bytes[offset + flags..offset + flags + 2]
                    .try_into()
                    .unwrap(),
            );
            value = (value & !(1 << 11)) | if utf8 { 1 << 11 } else { 0 };
            bytes[offset + flags..offset + flags + 2].copy_from_slice(&value.to_le_bytes());
            changed += 1;
        }
        assert_eq!(changed, 2, "both local and central names must be patched");
    }

    #[test]
    fn zip9_utf8_and_cp437_names_preserve_opaque_payloads() {
        for (raw, utf8) in [
            (b"x\xc3\xa9.bin".as_slice(), false),
            (b"x\xc3\xa9.bin".as_slice(), true),
            (b"x\x82.bin".as_slice(), false),
            (b"x\x82.bin".as_slice(), true),
        ] {
            let name = format!("{}.bin", "a".repeat(raw.len() - 4));
            let mut bytes = package_zip(&[
                ("[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bin" ContentType="application/octet-stream"/></Types>"#),
                (&name, b"opaque\0\xff"),
            ]).into_inner();
            replace_zip_name(&mut bytes, name.as_bytes(), raw, utf8);
            let before = bytes.clone();
            let package = OpcPackage::from_reader(std::io::Cursor::new(&bytes)).unwrap();
            assert_eq!(
                package.get_part("/xé.bin"),
                Some(b"opaque\0\xff".as_slice())
            );
            let mut saved = std::io::Cursor::new(Vec::new());
            package.write_to(&mut saved).unwrap();
            let reopened =
                OpcPackage::from_reader(std::io::Cursor::new(saved.into_inner())).unwrap();
            assert_eq!(
                reopened.get_part("/xé.bin"),
                Some(b"opaque\0\xff".as_slice())
            );
            assert_eq!(bytes, before);
        }
    }

    #[test]
    fn zip9_decoded_aliases_reach_existing_duplicate_rejection() {
        let mut bytes = package_zip(&[
            (
                "[Content_Types].xml",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>"#,
            ),
            ("aa.bin", b"first"),
            ("aaa.bin", b"second"),
        ])
        .into_inner();
        replace_zip_name(&mut bytes, b"aa.bin", b"x\x82.bin", false);
        replace_zip_name(&mut bytes, b"aaa.bin", b"x\xc3\xa9.bin", false);
        let before = bytes.clone();
        assert!(
            matches!(OpcPackage::from_reader(std::io::Cursor::new(&bytes)),
            Err(OpcError::DuplicatePartName(name)) if name == "xé.bin")
        );
        assert_eq!(bytes, before);
    }

    #[test]
    fn zip_entries_own_metadata_borrow_parts_and_follow_write_order() {
        let mut package = OpcPackage::new();
        package.set_part("/word/b.xml", b"<b/>".to_vec());
        package.set_part("/word/a.xml", b"<a/>".to_vec());
        package
            .content_types
            .add_override("/word/a.xml", "application/xml");
        package
            .content_types
            .add_override("/word/b.xml", "application/xml");
        let mut rels_a = Relationships::new();
        rels_a.add("urn:test", "target-a");
        let mut rels_b = Relationships::new();
        rels_b.add("urn:test", "target-b");
        package.part_rels.insert("/word/b.xml".to_owned(), rels_b);
        package.part_rels.insert("/word/a.xml".to_owned(), rels_a);

        let entries = package.zip_entries().unwrap();
        let names = entries
            .iter()
            .map(|(name, _)| name.as_str())
            .collect::<Vec<_>>();
        assert_eq!(
            names,
            [
                "[Content_Types].xml",
                "_rels/.rels",
                "word/_rels/a.xml.rels",
                "word/_rels/b.xml.rels",
                "word/a.xml",
                "word/b.xml",
            ]
        );
        assert!(names.iter().all(|name| !name.starts_with('/')));
        assert!(matches!(entries[0].1, Cow::Owned(_)));
        assert!(matches!(entries[1].1, Cow::Owned(_)));
        assert!(matches!(entries[2].1, Cow::Owned(_)));
        assert!(matches!(entries[3].1, Cow::Owned(_)));
        assert!(matches!(
            &entries[4].1,
            Cow::Borrowed(data) if std::ptr::eq(*data, package.get_part("/word/a.xml").unwrap())
        ));
        assert!(matches!(
            &entries[5].1,
            Cow::Borrowed(data) if std::ptr::eq(*data, package.get_part("/word/b.xml").unwrap())
        ));

        let mut output = std::io::Cursor::new(Vec::new());
        package.write_to(&mut output).unwrap();
        let mut archive = ZipArchive::new(std::io::Cursor::new(output.into_inner())).unwrap();
        assert_eq!(archive.len(), entries.len());
        for (index, (name, data)) in entries.iter().enumerate() {
            let mut file = archive.by_index(index).unwrap();
            assert_eq!(file.name().unwrap(), name.as_str());
            let mut saved = Vec::new();
            file.read_to_end(&mut saved).unwrap();
            assert_eq!(saved, data.as_ref());
        }
        drop(entries);

        for (authored, payload, expected_part, expected_rels, alias) in [
            (
                "/word/a.xml",
                &b"<canonical/>"[..],
                "word/a.xml",
                "word/_rels/a.xml.rels",
                "/word/a.xml",
            ),
            (
                "//word/a.xml",
                &b"<alias/>"[..],
                "/word/a.xml",
                "/word/_rels/a.xml.rels",
                "/word/a.xml",
            ),
            (
                "/word/./a.xml",
                &b"<dotted/>"[..],
                "word/./a.xml",
                "word/./_rels/a.xml.rels",
                "/word/a.xml",
            ),
        ] {
            let mut fresh = OpcPackage::new();
            fresh.set_part(authored, payload.to_vec());
            let mut rels = Relationships::new();
            rels.add("urn:test", "target");
            fresh.part_rels.insert(authored.to_owned(), rels);
            let preserved = fresh.zip_entries().unwrap();
            let preserved_names = preserved
                .iter()
                .map(|(name, _)| name.as_str())
                .collect::<Vec<_>>();
            assert_eq!(
                preserved_names,
                [
                    "[Content_Types].xml",
                    "_rels/.rels",
                    expected_rels,
                    expected_part,
                ],
                "{authored}"
            );
            assert!(matches!(preserved[0].1, Cow::Owned(_)), "{authored}");
            assert!(matches!(preserved[1].1, Cow::Owned(_)), "{authored}");
            assert!(matches!(preserved[2].1, Cow::Owned(_)), "{authored}");
            assert!(
                matches!(
                    &preserved[3].1,
                    Cow::Borrowed(data) if std::ptr::eq(*data, fresh.get_part(alias).unwrap())
                        && std::ptr::eq(*data, fresh.get_part(authored).unwrap())
                        && *data == payload
                ),
                "{authored}"
            );
            let mut preserved_output = std::io::Cursor::new(Vec::new());
            fresh.write_to(&mut preserved_output).unwrap();
            let mut preserved_archive =
                ZipArchive::new(std::io::Cursor::new(preserved_output.into_inner())).unwrap();
            assert_eq!(preserved_archive.len(), preserved.len(), "{authored}");
            for (index, (name, data)) in preserved.iter().enumerate() {
                let mut file = preserved_archive.by_index(index).unwrap();
                assert_eq!(file.name().unwrap(), name.as_str(), "{authored}");
                let mut saved = Vec::new();
                file.read_to_end(&mut saved).unwrap();
                assert_eq!(saved, data.as_ref(), "{authored}");
            }
        }

        package.set_part("/word/a.xml", b"<\x01/>".to_vec());
        let inspection = package.zip_entries().unwrap_err().to_string();
        let mut ignored = std::io::Cursor::new(Vec::new());
        let save = package.write_to(&mut ignored).unwrap_err().to_string();
        assert_eq!(inspection, save);
        assert!(save.contains("U+0001"), "{save}");
    }

    fn deflated_writer_result(name: &str) -> std::result::Result<(), String> {
        let mut cursor = std::io::Cursor::new(Vec::new());
        let mut zip = ZipWriter::new(&mut cursor);
        let options =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        zip.start_file(name, options)
            .map_err(|error| error.to_string())?;
        zip.write_all(b"x").map_err(|error| error.to_string())?;
        zip.finish().map_err(|error| error.to_string())?;
        Ok(())
    }

    #[test]
    fn zip_entries_and_write_to_share_pinned_zip_name_limit() {
        let accepted = "n".repeat(65_504);
        let rejected = "n".repeat(65_505);
        assert!(deflated_writer_result("word/document.xml").is_ok());
        assert!(
            deflated_writer_result(&accepted).is_ok(),
            "pinned ZipWriter rejected the near-boundary name"
        );
        let writer_error = deflated_writer_result(&rejected).unwrap_err();
        assert!(
            writer_error.contains("ZipLocalBlock + filename + extra fields"),
            "{writer_error}"
        );

        let mut fits = OpcPackage::new();
        fits.set_part(&accepted, b"x".to_vec());
        assert!(fits.zip_entries().is_ok());
        let mut output = std::io::Cursor::new(Vec::new());
        fits.write_to(&mut output).unwrap();

        let mut oversized = OpcPackage::new();
        oversized.set_part(&rejected, b"x".to_vec());
        let inspection = match oversized.zip_entries() {
            Ok(_) => panic!("zip_entries accepted a name the pinned writer rejects"),
            Err(error) => error.to_string(),
        };
        let mut ignored = std::io::Cursor::new(Vec::new());
        let save = match oversized.write_to(&mut ignored) {
            Ok(_) => panic!("write_to accepted a name the pinned writer rejects"),
            Err(error) => error.to_string(),
        };
        assert_eq!(inspection, save, "inspection={inspection} save={save}");
        assert!(
            inspection.contains("ZipLocalBlock + filename + extra fields"),
            "{inspection}"
        );
    }

    #[test]
    fn zip9_ordinary_writer_header_is_deterministic_version_twenty() {
        let mut package = OpcPackage::new();
        package.set_part("opaque.bin", b"opaque\0\xff".to_vec());
        let mut first = std::io::Cursor::new(Vec::new());
        let mut second = std::io::Cursor::new(Vec::new());
        package.write_to(&mut first).unwrap();
        package.write_to(&mut second).unwrap();
        assert_eq!(first.get_ref(), second.get_ref());
        let bytes = first.get_ref();
        let mut central = 0;
        for offset in 0..bytes.len().saturating_sub(46) {
            if &bytes[offset..offset + 4] != b"PK\x01\x02" {
                continue;
            }
            let read =
                |at| u16::from_le_bytes(bytes[offset + at..offset + at + 2].try_into().unwrap());
            assert_eq!(read(4) & 0xff, 20);
            assert_eq!(read(6), 20);
            assert_eq!(read(12), 0);
            assert_eq!(read(14), 33);
            assert_eq!(read(10), 8);
            central += 1;
        }
        assert_eq!(central, 3);
        let reopened = OpcPackage::from_reader(std::io::Cursor::new(bytes)).unwrap();
        assert_eq!(
            reopened.get_part("opaque.bin"),
            Some(b"opaque\0\xff".as_slice())
        );
    }

    fn fake_eocd(total_entries: u16) -> [u8; EOCD_LEN as usize] {
        let mut eocd = [0; EOCD_LEN as usize];
        eocd[..4].copy_from_slice(&EOCD_SIGNATURE);
        eocd[8..10].copy_from_slice(&total_entries.to_le_bytes());
        eocd[10..12].copy_from_slice(&total_entries.to_le_bytes());
        eocd
    }

    const MINIMAL_CONTENT_TYPES: &[u8] =
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="xml" ContentType="application/xml"/>
</Types>"#;

    #[test]
    fn unchanged_case_variant_content_types_preserve_producer_bytes_and_order() {
        const PRODUCER_CONTENT_TYPES: &[u8] = br#"<?xml version="1.0"?><ct:Types xmlns:ct="http://schemas.openxmlformats.org/package/2006/content-types"><ct:Override ContentType="application/example+xml" PartName="/WORD/DOCUMENT.XML"/><ct:Default ContentType="image/png" Extension="PNG"/><ct:Default ContentType="application/xml" Extension="XML"/></ct:Types>"#;
        let package = OpcPackage::from_reader(package_zip(&[
            ("[Content_Types].xml", PRODUCER_CONTENT_TYPES),
            ("word/document.xml", b"<document/>"),
        ]))
        .unwrap();
        assert_eq!(
            package.content_types.content_type_for("/word/document.xml"),
            Some("application/example+xml")
        );
        assert_eq!(
            package.content_types.content_type_for("/word/image.png"),
            Some("image/png")
        );

        let mut output = std::io::Cursor::new(Vec::new());
        package.write_to(&mut output).unwrap();
        output.set_position(0);
        let mut archive = ZipArchive::new(output).unwrap();
        let mut saved = Vec::new();
        archive
            .by_name("[Content_Types].xml")
            .unwrap()
            .read_to_end(&mut saved)
            .unwrap();
        assert_eq!(saved, PRODUCER_CONTENT_TYPES);
    }

    #[test]
    fn package_write_rejects_direct_content_type_case_conflicts() {
        let mut package = OpcPackage::new();
        package
            .content_types
            .defaults
            .insert("PNG".to_string(), "image/first".to_string());
        package
            .content_types
            .defaults
            .insert("png".to_string(), "image/second".to_string());
        let mut output = std::io::Cursor::new(Vec::new());

        assert!(matches!(
            package.write_to(&mut output),
            Err(OpcError::InvalidContentTypes)
        ));
        assert!(output.into_inner().is_empty());
    }

    #[test]
    fn part_access_is_case_insensitive_and_preserves_first_spelling() {
        let mut package = OpcPackage::new();
        package.set_part("/WORD/DOCUMENT.XML", b"first".to_vec());
        package.set_part("word/document.xml", b"second".to_vec());
        assert_eq!(package.parts.len(), 1);
        assert!(package.parts.contains_key("/WORD/DOCUMENT.XML"));
        assert!(package.contains_part("/word/./document.xml"));
        assert_eq!(package.get_part("word/document.xml"), Some(&b"second"[..]));

        package
            .get_or_create_part_rels("/WORD/DOCUMENT.XML")
            .add("urn:test", "target.xml");
        assert_eq!(package.part_rels.len(), 1);
        assert!(
            package
                .get_part_rels("word/document.xml")
                .is_some_and(|relationships| relationships.items.len() == 1)
        );
        assert!(package.remove_part_rels("/word/document.xml").is_some());
        assert_eq!(
            package.remove_part("/word/document.xml").as_deref(),
            Some(&b"second".to_vec())
        );
    }

    #[test]
    fn direct_case_conflicts_and_duplicate_relationship_ids_fail_before_output() {
        let mut package = OpcPackage::new();
        package
            .parts
            .insert("/WORD/DOCUMENT.XML".to_owned(), b"first".to_vec().into());
        package
            .parts
            .insert("/word/document.xml".to_owned(), b"second".to_vec().into());
        let mut output = std::io::Cursor::new(Vec::new());
        assert!(matches!(
            package.write_to(&mut output),
            Err(OpcError::DuplicatePartName(_))
        ));
        assert!(output.into_inner().is_empty());

        let mut package = OpcPackage::new();
        for target in ["first.xml", "second.xml"] {
            package.package_rels.items.push(crate::Relationship {
                id: "producer-id".to_owned(),
                rel_type: "urn:test".to_owned(),
                target: target.to_owned(),
                target_mode: None,
            });
        }
        let mut output = std::io::Cursor::new(Vec::new());
        assert!(matches!(
            package.write_to(&mut output),
            Err(OpcError::InvalidRelationship)
        ));
        assert!(output.into_inner().is_empty());
    }

    #[test]
    fn save_validates_before_truncating_destination() {
        let destination = std::env::temp_dir().join(format!(
            "rdocx-opc-save-sentinel-{}-{}",
            std::process::id(),
            std::thread::current().name().unwrap_or("test")
        ));
        std::fs::write(&destination, b"sentinel").unwrap();

        let mut package = OpcPackage::new();
        for target in ["first.xml", "second.xml"] {
            package.package_rels.items.push(crate::Relationship {
                id: "duplicate".to_owned(),
                rel_type: "urn:test".to_owned(),
                target: target.to_owned(),
                target_mode: None,
            });
        }
        assert!(matches!(
            package.save(&destination),
            Err(OpcError::InvalidRelationship)
        ));
        assert_eq!(std::fs::read(&destination).unwrap(), b"sentinel");
        std::fs::remove_file(destination).unwrap();
    }

    fn save_test_directory(label: &str) -> PathBuf {
        let directory =
            std::env::temp_dir().join(format!("oxml-opc-save-{label}-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&directory);
        std::fs::create_dir_all(&directory).unwrap();
        directory
    }

    fn staging_files(directory: &Path) -> Vec<PathBuf> {
        std::fs::read_dir(directory)
            .unwrap()
            .map(|entry| entry.unwrap().path())
            .filter(|path| path.extension().is_some_and(|extension| extension == "tmp"))
            .collect()
    }

    fn package_bytes(package: &OpcPackage) -> Vec<u8> {
        let mut output = std::io::Cursor::new(Vec::new());
        package.write_to(&mut output).unwrap();
        output.into_inner()
    }

    #[cfg(unix)]
    #[test]
    fn save_replaces_an_existing_file_by_rename_and_keeps_its_mode() {
        use std::os::unix::fs::{MetadataExt as _, PermissionsExt as _};

        let directory = save_test_directory("rename");
        let destination = directory.join("existing.docx");
        std::fs::write(&destination, b"previous bytes").unwrap();
        std::fs::set_permissions(&destination, std::fs::Permissions::from_mode(0o600)).unwrap();
        let previous_inode = std::fs::metadata(&destination).unwrap().ino();

        let package = docx_package();
        package.save(&destination).unwrap();

        // A new inode shows the file was replaced by rename, not rewritten in place.
        let metadata = std::fs::metadata(&destination).unwrap();
        assert_ne!(metadata.ino(), previous_inode);
        assert_eq!(metadata.permissions().mode() & 0o7777, 0o600);
        assert_eq!(
            std::fs::read(&destination).unwrap(),
            package_bytes(&package)
        );
        assert!(staging_files(&directory).is_empty());
        std::fs::remove_dir_all(directory).unwrap();
    }

    #[cfg(unix)]
    #[test]
    fn save_through_a_symbolic_link_replaces_the_file_it_names() {
        use std::os::unix::fs::PermissionsExt as _;

        let directory = save_test_directory("symlink");
        let links = directory.join("links");
        std::fs::create_dir(&links).unwrap();
        let target = directory.join("target.docx");
        std::fs::write(&target, b"previous bytes").unwrap();
        std::fs::set_permissions(&target, std::fs::Permissions::from_mode(0o640)).unwrap();
        let link = links.join("link.docx");
        std::os::unix::fs::symlink("../target.docx", &link).unwrap();

        let package = docx_package();
        package.save(&link).unwrap();

        assert!(
            std::fs::symlink_metadata(&link)
                .unwrap()
                .file_type()
                .is_symlink()
        );
        assert_eq!(
            std::fs::read_link(&link).unwrap(),
            Path::new("../target.docx")
        );
        assert_eq!(std::fs::read(&target).unwrap(), package_bytes(&package));
        assert_eq!(
            std::fs::metadata(&target).unwrap().permissions().mode() & 0o7777,
            0o640
        );

        // A dangling link names the file the save creates.
        std::fs::remove_file(&target).unwrap();
        package.save(&link).unwrap();
        assert!(
            std::fs::symlink_metadata(&link)
                .unwrap()
                .file_type()
                .is_symlink()
        );
        assert_eq!(std::fs::read(&target).unwrap(), package_bytes(&package));

        // A chain of 40 links is followed, and one more link is refused as a loop.
        std::fs::remove_file(&target).unwrap();
        let mut head = target.clone();
        for index in 0..40 {
            let chained = links.join(format!("chain-{index}.docx"));
            std::os::unix::fs::symlink(&head, &chained).unwrap();
            head = chained;
        }
        package.save(&head).unwrap();
        assert_eq!(std::fs::read(&target).unwrap(), package_bytes(&package));
        let too_long = links.join("chain-40.docx");
        std::os::unix::fs::symlink(&head, &too_long).unwrap();
        assert!(package.save(&too_long).is_err());
        assert!(staging_files(&directory).is_empty());
        assert!(staging_files(&links).is_empty());
        std::fs::remove_dir_all(directory).unwrap();
    }

    #[test]
    fn failed_save_keeps_the_destination_and_leaves_no_staging_file() {
        let directory = save_test_directory("failure");

        // Renaming the staged file over a directory fails after staging.
        let occupied = directory.join("directory.docx");
        std::fs::create_dir(&occupied).unwrap();
        std::fs::write(occupied.join("inner.xml"), b"inner bytes").unwrap();
        assert!(docx_package().save(&occupied).is_err());
        assert_eq!(
            std::fs::read(occupied.join("inner.xml")).unwrap(),
            b"inner bytes"
        );
        assert!(staging_files(&directory).is_empty());

        // Exhausted staging names fail before the destination is touched.
        let destination = directory.join("existing.docx");
        std::fs::write(&destination, b"previous bytes").unwrap();
        for attempt in 0..128_u8 {
            let staging = directory.join(format!(
                ".existing.docx.oxml-opc-{}-{attempt}.tmp",
                std::process::id()
            ));
            std::fs::write(staging, b"occupied").unwrap();
        }
        let error = docx_package().save(&destination).unwrap_err();
        assert!(
            error
                .to_string()
                .contains("could not allocate package save staging file"),
            "{error}"
        );
        assert_eq!(std::fs::read(&destination).unwrap(), b"previous bytes");
        assert_eq!(staging_files(&directory).len(), 128);
        std::fs::remove_dir_all(directory).unwrap();
    }

    #[cfg(unix)]
    #[test]
    fn save_to_a_device_or_fifo_writes_in_place_and_keeps_the_node() {
        use std::os::unix::fs::FileTypeExt as _;

        let package = docx_package();
        package.save("/dev/null").unwrap();
        assert!(
            std::fs::metadata("/dev/null")
                .unwrap()
                .file_type()
                .is_char_device()
        );

        let directory = save_test_directory("fifo");
        let fifo = directory.join("pipe.docx");
        let status = std::process::Command::new("mkfifo")
            .arg(&fifo)
            .status()
            .unwrap();
        assert!(status.success());
        let reader = {
            let fifo = fifo.clone();
            std::thread::spawn(move || std::fs::read(fifo).unwrap())
        };
        package.save(&fifo).unwrap();
        // Checked before the join, so a save that replaced the FIFO fails here
        // instead of leaving the test waiting on a reader that never gets data.
        assert!(
            std::fs::symlink_metadata(&fifo)
                .unwrap()
                .file_type()
                .is_fifo()
        );
        assert_eq!(reader.join().unwrap(), package_bytes(&package));
        assert!(staging_files(&directory).is_empty());
        std::fs::remove_dir_all(directory).unwrap();
    }

    #[cfg(unix)]
    #[test]
    fn save_refuses_a_read_only_file_and_leaves_it_as_it_was() {
        use std::os::unix::fs::PermissionsExt as _;

        let directory = save_test_directory("read-only");
        let destination = directory.join("protected.docx");
        std::fs::write(&destination, b"previous bytes").unwrap();
        // 0o464 leaves write bits for the group but none for the owner, who
        // cannot write the file either.
        for mode in [0o444, 0o464] {
            std::fs::set_permissions(&destination, std::fs::Permissions::from_mode(mode)).unwrap();
            // Root writes a read-only file in place, so it may replace it too.
            if std::fs::OpenOptions::new()
                .write(true)
                .open(&destination)
                .is_ok()
            {
                continue;
            }
            let error = docx_package().save(&destination).unwrap_err();
            assert!(
                matches!(&error, OpcError::Io(error) if error.kind() == std::io::ErrorKind::PermissionDenied),
                "{mode:o}: {error}"
            );
            assert_eq!(std::fs::read(&destination).unwrap(), b"previous bytes");
        }
        assert!(staging_files(&directory).is_empty());
        std::fs::remove_dir_all(directory).unwrap();
    }

    // Unix only: on Windows the full path passes MAX_PATH, and the MoveFileExW
    // rename takes it without the `\\?\` prefix that std adds for long paths.
    #[cfg(unix)]
    #[test]
    fn save_shortens_the_staging_name_of_a_long_file_name() {
        let directory = save_test_directory("long-name");
        // A name of 255 bytes in 235 characters fills the limit of ext4 and APFS.
        // The shortened staging name ends inside the run of three-byte
        // characters, so it has to cut on a character boundary.
        let destination =
            directory.join(format!("{}{}.docx", "a".repeat(220), "\u{6587}".repeat(10)));
        let package = docx_package();
        package.save(&destination).unwrap();
        std::fs::write(&destination, b"previous bytes").unwrap();
        package.save(&destination).unwrap();
        assert_eq!(
            std::fs::read(&destination).unwrap(),
            package_bytes(&package)
        );
        assert!(staging_files(&directory).is_empty());
        std::fs::remove_dir_all(directory).unwrap();
    }

    #[test]
    fn bounded_reader_rejects_too_many_entries() {
        let archive = package_zip(&[
            ("[Content_Types].xml", MINIMAL_CONTENT_TYPES),
            ("word/document.xml", b"<document/>"),
        ]);
        let error = OpcPackage::from_reader_with_limits(
            archive,
            PackageReadLimits {
                max_entries: 1,
                max_part_uncompressed_bytes: 1_024,
                max_total_uncompressed_bytes: 2_048,
            },
        )
        .unwrap_err();

        assert!(matches!(
            error,
            OpcError::PackageLimitExceeded {
                kind: "entry count",
                limit: 1
            }
        ));
    }

    #[test]
    fn later_eocd_signature_in_comment_cannot_hide_real_entry_count() {
        let mut archive = package_zip_with_comment(
            &[
                ("[Content_Types].xml", MINIMAL_CONTENT_TYPES),
                ("word/document.xml", b"<document/>"),
            ],
            &fake_eocd(1),
        );

        assert_eq!(pre_index_entry_count(&mut archive).unwrap(), 2);
    }

    #[test]
    fn truncated_zip64_metadata_returns_an_error_without_panicking() {
        let mut bytes = vec![0; 4 + ZIP64_EOCD_LOCATOR_LEN as usize + EOCD_LEN as usize];
        bytes[..4].copy_from_slice(&ZIP64_EOCD_SIGNATURE);

        let locator_offset = 4;
        bytes[locator_offset..locator_offset + 4].copy_from_slice(&ZIP64_EOCD_LOCATOR_SIGNATURE);
        bytes[locator_offset + 8..locator_offset + 16].copy_from_slice(&0_u64.to_le_bytes());
        bytes[locator_offset + 16..locator_offset + 20].copy_from_slice(&1_u32.to_le_bytes());

        let eocd_offset = locator_offset + ZIP64_EOCD_LOCATOR_LEN as usize;
        bytes[eocd_offset..eocd_offset + 4].copy_from_slice(&EOCD_SIGNATURE);
        bytes[eocd_offset + 8..eocd_offset + 12].fill(0xff);
        bytes[eocd_offset + 12..eocd_offset + 20].fill(0xff);

        let error = pre_index_entry_count(&mut std::io::Cursor::new(bytes)).unwrap_err();
        assert!(matches!(error, OpcError::Zip(_)));
    }

    #[test]
    fn bounded_reader_rejects_oversized_parts_and_totals() {
        let entries = [
            ("[Content_Types].xml", MINIMAL_CONTENT_TYPES),
            ("word/document.xml", b"<document/>".as_slice()),
        ];
        let part_error = OpcPackage::from_reader_with_limits(
            package_zip(&entries),
            PackageReadLimits {
                max_entries: 8,
                max_part_uncompressed_bytes: 16,
                max_total_uncompressed_bytes: 1_024,
            },
        )
        .unwrap_err();
        assert!(matches!(
            part_error,
            OpcError::PackageLimitExceeded {
                kind: "part size",
                limit: 16
            }
        ));

        let total_error = OpcPackage::from_reader_with_limits(
            package_zip(&entries),
            PackageReadLimits {
                max_entries: 8,
                max_part_uncompressed_bytes: 1_024,
                max_total_uncompressed_bytes: MINIMAL_CONTENT_TYPES.len() as u64,
            },
        )
        .unwrap_err();
        assert!(matches!(
            total_error,
            OpcError::PackageLimitExceeded {
                kind: "total uncompressed size",
                ..
            }
        ));
    }

    fn independently_built_pptx() -> std::io::Cursor<Vec<u8>> {
        const CONTENT_TYPES: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
</Types>"#;
        const PACKAGE_RELS: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>"#;
        const PRESENTATION_RELS: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>"#;
        const SLIDE_RELS: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>"#;
        const SLIDE_LAYOUT_RELS: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>"#;
        const SLIDE_MASTER_RELS: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>"#;
        const PRESENTATION: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>"#;
        const SLIDE: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>"#;
        const SLIDE_LAYOUT: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>"#;
        const SLIDE_MASTER: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:clrMap accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" bg1="lt1" bg2="lt2" folHlink="folHlink" hlink="hlink" tx1="dk1" tx2="dk2"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483648" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>
</p:sldMaster>"#;
        const THEME: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Minimal">
  <a:themeElements>
    <a:clrScheme name="Minimal">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F497D"/></a:dk2>
      <a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
      <a:accent1><a:srgbClr val="4F81BD"/></a:accent1>
      <a:accent2><a:srgbClr val="C0504D"/></a:accent2>
      <a:accent3><a:srgbClr val="9BBB59"/></a:accent3>
      <a:accent4><a:srgbClr val="8064A2"/></a:accent4>
      <a:accent5><a:srgbClr val="4BACC6"/></a:accent5>
      <a:accent6><a:srgbClr val="F79646"/></a:accent6>
      <a:hlink><a:srgbClr val="0000FF"/></a:hlink>
      <a:folHlink><a:srgbClr val="800080"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Minimal">
      <a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Minimal">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>"#;

        package_zip(&[
            ("[Content_Types].xml", CONTENT_TYPES),
            ("_rels/.rels", PACKAGE_RELS),
            ("ppt/presentation.xml", PRESENTATION),
            ("ppt/_rels/presentation.xml.rels", PRESENTATION_RELS),
            ("ppt/slides/slide1.xml", SLIDE),
            ("ppt/slides/_rels/slide1.xml.rels", SLIDE_RELS),
            ("ppt/slideLayouts/slideLayout1.xml", SLIDE_LAYOUT),
            (
                "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                SLIDE_LAYOUT_RELS,
            ),
            ("ppt/slideMasters/slideMaster1.xml", SLIDE_MASTER),
            (
                "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                SLIDE_MASTER_RELS,
            ),
            ("ppt/theme/theme1.xml", THEME),
        ])
    }

    fn pptx_package() -> OpcPackage {
        let mut package =
            OpcPackage::with_main_part("ppt/presentation.xml", crate::content_types::PRESENTATION);
        package
            .content_types
            .add_override("/ppt/slides/slide1.xml", crate::content_types::SLIDE);
        package.content_types.add_override(
            "/ppt/slideLayouts/slideLayout1.xml",
            crate::content_types::SLIDE_LAYOUT,
        );
        package.set_part("/ppt/presentation.xml", b"<p:presentation/>".to_vec());
        package.set_part("/ppt/slides/slide1.xml", b"<p:sld/>".to_vec());
        package.set_part(
            "/ppt/slideLayouts/slideLayout1.xml",
            b"<p:sldLayout/>".to_vec(),
        );
        package
            .get_or_create_part_rels("/ppt/presentation.xml")
            .add(rel_types::SLIDE, "slides/slide1.xml");
        package
            .get_or_create_part_rels("/ppt/slides/slide1.xml")
            .add(rel_types::SLIDE_LAYOUT, "../slideLayouts/slideLayout1.xml");
        package
    }

    #[test]
    fn a_part_holding_a_character_xml_cannot_carry_is_not_written() {
        let mut package = OpcPackage::with_main_part(
            "ppt/presentation.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
        );
        package
            .content_types
            .add_default("bin", "application/octet-stream");
        package.set_part("/ppt/presentation.xml", b"<p:presentation/>".to_vec());
        package.set_part("/ppt/data.bin", vec![0, 1, 0x0b, 0xff]);
        let utf16 = "<a/>"
            .encode_utf16()
            .flat_map(u16::to_le_bytes)
            .collect::<Vec<_>>();
        package.set_part("/customXml/item1.xml", [&[0xFF, 0xFE][..], &utf16].concat());
        let utf16_big_endian = "<a/>"
            .encode_utf16()
            .flat_map(u16::to_be_bytes)
            .collect::<Vec<_>>();
        package.set_part("/customXml/item2.xml", utf16_big_endian.clone());
        let mut buffer = std::io::Cursor::new(Vec::new());
        package
            .write_to(&mut buffer)
            .expect("binary and valid UTF-16 XML remain writable");
        for (data, point) in [
            (
                "<a>\u{1}</a>"
                    .encode_utf16()
                    .flat_map(u16::to_be_bytes)
                    .collect::<Vec<_>>(),
                1,
            ),
            (
                [
                    &[0xFF, 0xFE][..],
                    &"<a>\u{ffff}</a>"
                        .encode_utf16()
                        .flat_map(u16::to_le_bytes)
                        .collect::<Vec<_>>(),
                ]
                .concat(),
                0xFFFF,
            ),
        ] {
            package.set_part("/customXml/item2.xml", data);
            assert!(matches!(
                package.write_to(std::io::Cursor::new(Vec::new())),
                Err(OpcError::InvalidXmlCharacter { part, code_point, line: 1, column: 4 })
                    if part == "/customXml/item2.xml" && code_point == point
            ));
        }
        package.set_part("/customXml/item2.xml", utf16_big_endian);

        for (text, code_point, line, column) in [
            ("<p:presentation>\n  <a>x\u{1}</a>", 0x1, 2, 7),
            ("<p:presentation name=\"\u{b}\"/>", 0xB, 1, 23),
            ("<p:presentation>\u{ffff}</p:presentation>", 0xFFFF, 1, 17),
            ("\u{feff}<p:presentation>\r\n\r<a>\u{1}</a>", 0x1, 3, 4),
            ("<p:presentation>\r<é>\u{c}</é>", 0xC, 2, 4),
        ] {
            package.set_part("/ppt/presentation.xml", text.as_bytes().to_vec());
            let error = package
                .write_to(std::io::Cursor::new(Vec::new()))
                .expect_err("a forbidden character must not be written");
            assert!(
                matches!(
                    &error,
                    OpcError::InvalidXmlCharacter { part, code_point: found, line: l, column: c }
                        if part == "/ppt/presentation.xml"
                            && *found == code_point
                            && *l == line
                            && *c == column
                ),
                "{error}"
            );
        }
        assert_eq!(
            package
                .write_to(std::io::Cursor::new(Vec::new()))
                .unwrap_err()
                .to_string(),
            "/ppt/presentation.xml holds U+000C at line 2, column 4, a character XML 1.0 cannot carry"
        );

        package.set_part("/ppt/presentation.xml", b"<p:presentation/>".to_vec());
        package
            .get_or_create_part_rels("/ppt/presentation.xml")
            .add("urn:type", "target\u{1}.xml");
        assert_eq!(
            package
                .write_to(std::io::Cursor::new(Vec::new()))
                .unwrap_err()
                .to_string(),
            "/ppt/_rels/presentation.xml.rels holds U+0001 at line 3, column 57, a character XML 1.0 cannot carry"
        );
        package.part_rels.clear();

        // Imported producer XML follows the same refusal on read.
        let producer = "<p:presentation>producer\u{1}</p:presentation>".as_bytes();
        package.set_part("/ppt/presentation.xml", b"<p:presentation/>".to_vec());
        let mut valid = std::io::Cursor::new(Vec::new());
        package.write_to(&mut valid).unwrap();
        let mut source = zip::ZipArchive::new(std::io::Cursor::new(valid.into_inner())).unwrap();
        let mut rebuilt = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        for index in 0..source.len() {
            let mut entry = source.by_index(index).unwrap();
            let name = entry.name().unwrap().into_owned();
            let mut data = Vec::new();
            std::io::Read::read_to_end(&mut entry, &mut data).unwrap();
            if name == "ppt/presentation.xml" {
                data = producer.to_vec();
            }
            rebuilt
                .start_file(name, SimpleFileOptions::default())
                .unwrap();
            rebuilt.write_all(&data).unwrap();
        }
        let source = rebuilt.finish().unwrap().into_inner();
        assert!(matches!(
            OpcPackage::from_reader(std::io::Cursor::new(source)),
            Err(OpcError::InvalidXmlCharacter { part, code_point: 1, .. })
                if part == "/ppt/presentation.xml"
        ));
    }

    #[test]
    fn with_main_part_resolves_and_round_trips() {
        let mut package = OpcPackage::with_main_part(
            "ppt/presentation.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
        );
        package.set_part("/ppt/presentation.xml", b"<p:presentation/>".to_vec());

        assert_eq!(
            package.main_document_part().as_deref(),
            Some("/ppt/presentation.xml")
        );
        assert_eq!(
            package
                .content_types
                .content_type_for("/ppt/presentation.xml"),
            Some(
                "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
            )
        );

        let mut buffer = std::io::Cursor::new(Vec::new());
        package.write_to(&mut buffer).unwrap();
        buffer.set_position(0);
        let round_tripped = OpcPackage::from_reader(buffer).unwrap();

        assert_eq!(
            round_tripped.main_document_part().as_deref(),
            Some("/ppt/presentation.xml")
        );
        assert_eq!(
            round_tripped.get_part("/ppt/presentation.xml"),
            Some(b"<p:presentation/>".as_slice())
        );
    }

    #[test]
    fn pptx_package_resolves_main_slide_and_layout_parts() {
        let package = pptx_package();
        let mut buffer = std::io::Cursor::new(Vec::new());
        package.write_to(&mut buffer).unwrap();
        buffer.set_position(0);
        let reopened = OpcPackage::from_reader(buffer).unwrap();

        let presentation_part = reopened.main_document_part().unwrap();
        assert_eq!(presentation_part, "/ppt/presentation.xml");

        let slide_target = &reopened
            .get_part_rels(&presentation_part)
            .unwrap()
            .get_by_type(rel_types::SLIDE)
            .unwrap()
            .target;
        let slide_part = OpcPackage::resolve_rel_target(&presentation_part, slide_target);
        assert_eq!(slide_part, "/ppt/slides/slide1.xml");

        let layout_target = &reopened
            .get_part_rels(&slide_part)
            .unwrap()
            .get_by_type(rel_types::SLIDE_LAYOUT)
            .unwrap()
            .target;
        let layout_part = OpcPackage::resolve_rel_target(&slide_part, layout_target);
        assert_eq!(layout_part, "/ppt/slideLayouts/slideLayout1.xml");

        assert!(reopened.parts.contains_key(&presentation_part));
        assert!(reopened.parts.contains_key(&slide_part));
        assert!(reopened.parts.contains_key(&layout_part));
    }

    #[test]
    fn independently_built_pptx_opens_and_resolves_relationships() {
        let package = OpcPackage::from_reader(independently_built_pptx()).unwrap();

        let presentation_part = package.main_document_part().unwrap();
        assert_eq!(presentation_part, "/ppt/presentation.xml");

        let presentation_master_target = &package
            .get_part_rels(&presentation_part)
            .unwrap()
            .get_by_type(rel_types::SLIDE_MASTER)
            .unwrap()
            .target;
        let presentation_master_part =
            OpcPackage::resolve_rel_target(&presentation_part, presentation_master_target);
        assert_eq!(
            presentation_master_part,
            "/ppt/slideMasters/slideMaster1.xml"
        );

        let slide_target = &package
            .get_part_rels(&presentation_part)
            .unwrap()
            .get_by_type(rel_types::SLIDE)
            .unwrap()
            .target;
        let slide_part = OpcPackage::resolve_rel_target(&presentation_part, slide_target);
        assert_eq!(slide_part, "/ppt/slides/slide1.xml");

        let layout_target = &package
            .get_part_rels(&slide_part)
            .unwrap()
            .get_by_type(rel_types::SLIDE_LAYOUT)
            .unwrap()
            .target;
        let layout_part = OpcPackage::resolve_rel_target(&slide_part, layout_target);
        assert_eq!(layout_part, "/ppt/slideLayouts/slideLayout1.xml");

        let master_target = &package
            .get_part_rels(&layout_part)
            .unwrap()
            .get_by_type(rel_types::SLIDE_MASTER)
            .unwrap()
            .target;
        let master_part = OpcPackage::resolve_rel_target(&layout_part, master_target);
        assert_eq!(master_part, "/ppt/slideMasters/slideMaster1.xml");
        assert_eq!(master_part, presentation_master_part);

        let master_layout_target = &package
            .get_part_rels(&master_part)
            .unwrap()
            .get_by_type(rel_types::SLIDE_LAYOUT)
            .unwrap()
            .target;
        let master_layout_part = OpcPackage::resolve_rel_target(&master_part, master_layout_target);
        assert_eq!(master_layout_part, layout_part);

        let theme_target = &package
            .get_part_rels(&master_part)
            .unwrap()
            .get_by_type(rel_types::THEME)
            .unwrap()
            .target;
        let theme_part = OpcPackage::resolve_rel_target(&master_part, theme_target);
        assert_eq!(theme_part, "/ppt/theme/theme1.xml");

        let master_xml = std::str::from_utf8(package.parts.get(&master_part).unwrap()).unwrap();
        let layout_id = master_xml
            .split_once("<p:sldLayoutId id=\"")
            .unwrap()
            .1
            .split_once('"')
            .unwrap()
            .0
            .parse::<u64>()
            .unwrap();
        assert!(layout_id >= 2_147_483_648);

        assert!(package.parts.contains_key(&presentation_part));
        assert!(package.parts.contains_key(&slide_part));
        assert!(package.parts.contains_key(&layout_part));
        assert!(package.parts.contains_key(&master_part));
        assert!(package.parts.contains_key(&theme_part));
    }

    #[test]
    fn presentation_layout_target_resolves_one_directory_up() {
        assert_eq!(
            OpcPackage::resolve_rel_target(
                "/ppt/slides/slide1.xml",
                "../slideLayouts/slideLayout1.xml"
            ),
            "/ppt/slideLayouts/slideLayout1.xml"
        );
    }

    #[test]
    fn rels_path_conversion() {
        assert_eq!(
            rels_path_to_part_name("word/_rels/document.xml.rels"),
            "/word/document.xml"
        );
        assert_eq!(
            part_name_to_rels_path("/word/document.xml"),
            "word/_rels/document.xml.rels"
        );
    }

    #[test]
    fn resolve_relative_target() {
        assert_eq!(
            OpcPackage::resolve_rel_target("/word/document.xml", "styles.xml"),
            "/word/styles.xml"
        );
        assert_eq!(
            OpcPackage::resolve_rel_target("/word/document.xml", "/word/styles.xml"),
            "/word/styles.xml"
        );
    }

    #[test]
    fn resolve_target_collapses_parent_segments() {
        // Charts and headers routinely reference media through a parent dir.
        assert_eq!(
            OpcPackage::resolve_rel_target("/word/charts/chart1.xml", "../media/image1.png"),
            "/word/media/image1.png"
        );
        assert_eq!(
            OpcPackage::resolve_rel_target("/word/document.xml", "./styles.xml"),
            "/word/styles.xml"
        );
        assert_eq!(
            OpcPackage::resolve_rel_target("/word/document.xml", "../../../etc/passwd"),
            "/etc/passwd"
        );
    }

    #[test]
    fn zip_entry_that_escapes_root_is_clamped_to_root() {
        let archive = package_zip(&[
            ("[Content_Types].xml", MINIMAL_CONTENT_TYPES),
            ("../../etc/passwd", b"not a real password file"),
        ]);

        let package = OpcPackage::from_reader(archive).unwrap();

        assert_eq!(
            package.get_part("/etc/passwd"),
            Some(b"not a real password file".as_slice())
        );
        assert!(package.parts.keys().all(|name| !name.contains("..")));
    }

    #[test]
    fn duplicate_normalized_part_names_are_rejected() {
        for alias in [
            "word/./document.xml",
            "word//document.xml",
            "WORD/DOCUMENT.XML",
        ] {
            let archive = package_zip(&[
                ("[Content_Types].xml", MINIMAL_CONTENT_TYPES),
                ("word/document.xml", b"first"),
                (alias, b"second"),
            ]);

            let error = OpcPackage::from_reader(archive).unwrap_err();
            assert!(matches!(
                error,
                OpcError::DuplicatePartName(name) if name.eq_ignore_ascii_case("word/document.xml")
            ));
        }
    }

    #[test]
    fn loader_resolves_case_equivalent_special_parts_and_relationship_owners() {
        let content_types = br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/WORD/DOCUMENT.XML" ContentType="application/xml"/></Types>"#;
        let package_relationships = format!(
            r#"<Relationships xmlns="{}"><Relationship Id="rId1" Type="{}" Target="WORD/DOCUMENT.XML"/></Relationships>"#,
            "http://schemas.openxmlformats.org/package/2006/relationships",
            rel_types::DOCUMENT
        );
        let part_relationships = format!(
            r#"<Relationships xmlns="{}"><Relationship Id="rId1" Type="urn:test" Target="TARGET.XML"/></Relationships>"#,
            "http://schemas.openxmlformats.org/package/2006/relationships"
        );
        let package = OpcPackage::from_reader(package_zip(&[
            ("[CONTENT_TYPES].XML", content_types),
            ("_RELS/.RELS", package_relationships.as_bytes()),
            ("WORD/DOCUMENT.XML", b"<document/>"),
            (
                "WORD/_RELS/DOCUMENT.XML.RELS",
                part_relationships.as_bytes(),
            ),
        ]))
        .unwrap();

        assert_eq!(
            package.get_part("/word/document.xml"),
            Some(&b"<document/>"[..])
        );
        assert_eq!(package.package_rels.items.len(), 1);
        assert_eq!(
            package
                .get_part_rels("/word/document.xml")
                .unwrap()
                .items
                .len(),
            1
        );
        assert!(package.parts.contains_key("/WORD/DOCUMENT.XML"));
    }

    #[test]
    fn absolute_zip_entry_is_normalized_to_package_root() {
        let archive = package_zip(&[
            ("/[Content_Types].xml", MINIMAL_CONTENT_TYPES),
            ("/absolute/path.xml", b"<absolute/>"),
        ]);

        let package = OpcPackage::from_reader(archive).unwrap();

        assert_eq!(
            package.get_part("/absolute/path.xml"),
            Some(b"<absolute/>".as_slice())
        );
        assert_eq!(
            package
                .parts
                .keys()
                .filter(|name| name.as_str() == "/absolute/path.xml")
                .count(),
            1
        );
    }

    #[test]
    fn rels_path_suffix_is_stripped_once() {
        assert_eq!(
            rels_path_to_part_name("word/_rels/document.xml.rels"),
            "/word/document.xml"
        );
        // A part whose own name ends in ".rels" must keep that segment.
        assert_eq!(
            rels_path_to_part_name("word/_rels/odd.rels.rels"),
            "/word/odd.rels"
        );
    }

    #[test]
    fn saved_packages_are_byte_identical() {
        let mut pkg = docx_package();
        for i in 0..40 {
            pkg.set_part(&format!("/word/media/image{i}.png"), vec![i as u8]);
        }
        pkg.get_or_create_part_rels("/word/document.xml")
            .add(rel_types::STYLES, "styles.xml");

        let write = || {
            let mut buf = std::io::Cursor::new(Vec::new());
            pkg.write_to(&mut buf).unwrap();
            buf.into_inner()
        };
        assert_eq!(write(), write());
    }

    #[test]
    fn new_docx_package() {
        let pkg = docx_package();
        assert!(pkg.main_document_part().is_some());
        assert_eq!(pkg.main_document_part().unwrap(), "/word/document.xml");
    }

    #[test]
    fn round_trip_package() {
        let mut pkg = docx_package();
        pkg.set_part("/word/document.xml", b"<document/>".to_vec());

        // Write to memory
        let mut buf = std::io::Cursor::new(Vec::new());
        pkg.write_to(&mut buf).unwrap();

        // Read back
        buf.set_position(0);
        let pkg2 = OpcPackage::from_reader(buf).unwrap();
        assert_eq!(
            pkg2.get_part("/word/document.xml"),
            Some(b"<document/>".as_slice())
        );
        assert!(pkg2.main_document_part().is_some());
    }

    #[test]
    fn remove_part_returns_shared_bytes() {
        let mut package = OpcPackage::new();
        let bytes = Arc::new(b"shared-part".to_vec());
        package.set_part("/ppt/slides/slide1.xml", Arc::clone(&bytes));
        let cloned = package.clone();
        let removed = package.remove_part("/ppt/slides/slide1.xml").unwrap();
        assert!(Arc::ptr_eq(&removed, &bytes));
        assert!(Arc::ptr_eq(
            &removed,
            cloned
                .get_part("/ppt/slides/slide1.xml")
                .map(|_| &cloned.parts["/ppt/slides/slide1.xml"])
                .unwrap()
        ));
        package.set_part("/ppt/slides/slide1.xml", Arc::clone(&removed));
        assert!(Arc::ptr_eq(
            &package.parts["/ppt/slides/slide1.xml"],
            &removed
        ));
        assert_eq!(
            package.get_part("/ppt/slides/slide1.xml"),
            Some(bytes.as_slice())
        );
    }

    fn written_and_read(package: &OpcPackage) -> Result<OpcPackage> {
        let mut bytes = std::io::Cursor::new(Vec::new());
        package.write_to(&mut bytes)?;
        bytes.set_position(0);
        OpcPackage::from_reader(bytes)
    }

    /// Rereading in memory gives what a write and a read give, or the same
    /// error.
    fn assert_rereads_as_written(package: &OpcPackage, read: &OpcPackage) {
        match (package.clone().reread(read), written_and_read(package)) {
            (Ok(reread), Ok(written)) => assert!(
                reread.same_package_as(&written),
                "reread {reread:?}, written {written:?}"
            ),
            (Err(reread), Err(written)) => assert_eq!(reread.to_string(), written.to_string()),
            (reread, written) => panic!("reread {reread:?}, written {written:?}"),
        }
    }

    fn read_pptx() -> OpcPackage {
        let mut package = pptx_package();
        package.content_types.add_default("png", "image/png");
        package.set_part("/ppt/media/image1.png", vec![0x89, 0x50, 0x0b]);
        package.set_part("/ppt/data.bin", vec![0, 1, 0x0b]);
        package
            .get_or_create_part_rels("/ppt/slides/slide1.xml")
            .add(rel_types::IMAGE, "../media/image1.png");
        written_and_read(&package).unwrap()
    }

    /// Entry lengths are the names `zip_entries` emits. Relationship lengths
    /// come from `part_name_to_rels_path`, not from a fixed owner offset.
    #[test]
    fn reread_matches_shared_zip_name_limits() {
        let read = read_pptx();

        let ordinary = |entry_len: usize| {
            let mut stem = "x".repeat(entry_len - ".bin".len());
            stem.push_str(".bin");
            let key = format!("/{stem}");
            assert_eq!(key.strip_prefix('/').unwrap().len(), entry_len);
            let mut candidate = read.clone();
            candidate
                .content_types
                .add_default("bin", "application/octet-stream");
            candidate.set_part(&key, vec![1, 2, 3]);
            candidate
        };
        assert_rereads_as_written(&ordinary(65_504), &read);
        assert_rereads_as_written(&ordinary(65_505), &read);

        let relationship = |entry_len: usize| {
            let mut owner = format!("/{}", "r".repeat(entry_len));
            let mapped = part_name_to_rels_path(&owner);
            assert!(mapped.len() >= entry_len);
            owner.truncate(owner.len() - (mapped.len() - entry_len));
            assert_eq!(part_name_to_rels_path(&owner).len(), entry_len);
            let mut candidate = read.clone();
            candidate
                .get_or_create_part_rels(&owner)
                .add(rel_types::IMAGE, "../media/image1.png");
            candidate
        };
        assert_rereads_as_written(&relationship(65_504), &read);
        assert_rereads_as_written(&relationship(65_505), &read);

        let mut invalid = ordinary(65_505);
        let key = invalid
            .parts
            .keys()
            .find(|name| {
                name.strip_prefix('/')
                    .is_some_and(|entry| entry.len() == 65_505)
            })
            .unwrap()
            .clone();
        invalid.content_types.add_override(&key, "application/xml");
        invalid.set_part(&key, b"<\x01/>".to_vec());
        assert_rereads_as_written(&invalid, &read);
        let error = invalid.clone().reread(&read).unwrap_err().to_string();
        assert!(error.contains("U+0001"), "{error}");
        assert!(!error.contains("ZipLocalBlock"), "{error}");
    }

    #[test]
    fn reread_matches_write_and_read() {
        let read = read_pptx();
        assert_rereads_as_written(&read, &read);
        assert!(read.clone().reread(&read).unwrap().same_package_as(&read));

        let mut edited = read.clone();
        edited.set_part(
            "/ppt/slides/slide1.xml",
            b"<p:sld><p:cSld/></p:sld>".to_vec(),
        );
        edited.set_part("/ppt/slides/slide2.xml", b"<p:sld/>".to_vec());
        edited
            .content_types
            .add_override("/ppt/slides/slide2.xml", crate::content_types::SLIDE);
        edited
            .get_or_create_part_rels("/ppt/presentation.xml")
            .add(rel_types::SLIDE, "slides/slide2.xml");
        edited
            .get_or_create_part_rels("/ppt/slides/slide2.xml")
            .add(rel_types::SLIDE_LAYOUT, "../slideLayouts/slideLayout1.xml");
        edited.remove_part("/ppt/media/image1.png");
        assert_rereads_as_written(&edited, &read);
        let reread = edited.clone().reread(&read).unwrap();
        for (name, data) in &edited.parts {
            assert!(Arc::ptr_eq(data, &reread.parts[name]), "{name} was copied");
        }

        // Removing the highest identifier resets the counter a read sets.
        let mut removed = read.clone();
        let relationships = removed.get_part_rels_mut("/ppt/slides/slide1.xml").unwrap();
        relationships.items.pop();
        assert_rereads_as_written(&removed, &read);
        let mut added_then_removed = read.clone();
        let relationships = added_then_removed
            .get_part_rels_mut("/ppt/slides/slide1.xml")
            .unwrap();
        relationships.add(rel_types::IMAGE, "../media/image9.png");
        relationships.items.pop();
        assert_rereads_as_written(&added_then_removed, &read);

        let mut defaults = read.clone();
        defaults.content_types.add_default("gif", "image/gif");
        defaults.set_part("/ppt/media/image2.gif", vec![1]);
        assert_rereads_as_written(&defaults, &read);

        // Names a write would rename, or that the reader takes for a
        // directory, go through the ZIP.
        for name in [
            "ppt/slides/slide3.xml",
            "/ppt/./slides/slide3.xml",
            "/ppt/x.rels",
            "/ppt/b\\",
        ] {
            let mut renamed = read.clone();
            renamed
                .parts
                .insert(name.to_owned(), Arc::new(b"<p:sld/>".to_vec()));
            assert_rereads_as_written(&renamed, &read);
        }
        let mut owner = read.clone();
        owner
            .get_or_create_part_rels("ppt/slides/slide1.xml")
            .add(rel_types::IMAGE, "../media/image1.png");
        assert_rereads_as_written(&owner, &read);
    }

    #[test]
    fn reread_raises_the_error_a_write_raises() {
        // A root `.rels` entry reads as the relationships of owner "/",
        // whose entry every write refuses as a second `_rels/.rels`.
        let stray = OpcPackage::from_reader(package_zip(&[
            (
                "[Content_Types].xml",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>"#,
            ),
            (
                "_rels/.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="a.xml"/></Relationships>"#,
            ),
            (
                ".rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#,
            ),
            ("a.xml", b"<a/>"),
        ]))
        .unwrap();
        assert!(stray.part_rels.contains_key("/"));
        let mut edited = stray.clone();
        edited.set_part("/a.xml", b"<a>edited</a>".to_vec());
        assert_rereads_as_written(&edited, &stray);
        assert!(matches!(
            edited.reread(&stray),
            Err(OpcError::DuplicatePartName(name)) if name == "_rels/.rels"
        ));

        let read = read_pptx();

        let mut invalid = read.clone();
        invalid.set_part("/ppt/slides/slide1.xml", b"<p:sld>\x01</p:sld>".to_vec());
        assert_rereads_as_written(&invalid, &read);
        assert!(matches!(
            invalid.reread(&read),
            Err(OpcError::InvalidXmlCharacter { .. })
        ));

        // A shared part becomes an XML entry when its content type changes.
        let mut retyped = read.clone();
        retyped
            .content_types
            .add_override("/ppt/data.bin", crate::content_types::SLIDE);
        assert_rereads_as_written(&retyped, &read);
        assert!(retyped.reread(&read).is_err());
        let mut retyped = read.clone();
        retyped
            .content_types
            .add_default("bin", "application/vnd.ms-office.activeX+xml");
        assert_rereads_as_written(&retyped, &read);
        assert!(retyped.reread(&read).is_err());

        let mut duplicate = read.clone();
        duplicate.parts.insert(
            "/PPT/slides/slide1.xml".to_owned(),
            Arc::new(b"<p:sld/>".to_vec()),
        );
        assert_rereads_as_written(&duplicate, &read);
        let mut relationships = read.clone();
        relationships
            .get_part_rels_mut("/ppt/slides/slide1.xml")
            .unwrap()
            .add_with_id("rId1", rel_types::IMAGE, "x.png");
        relationships
            .get_part_rels_mut("/ppt/slides/slide1.xml")
            .unwrap()
            .items
            .push(crate::relationship::Relationship {
                id: "rId1".to_owned(),
                rel_type: rel_types::IMAGE.to_owned(),
                target: "y.png".to_owned(),
                target_mode: None,
            });
        assert_rereads_as_written(&relationships, &read);
    }

    #[test]
    fn part_lookups_match_names_by_normalized_identity() {
        let mut package = OpcPackage::new();
        package
            .parts
            .insert("/a/B.xml".to_owned(), Arc::new(vec![1]));
        package
            .parts
            .insert("a/./c.xml".to_owned(), Arc::new(vec![2]));
        package
            .parts
            .insert("/a//c.xml".to_owned(), Arc::new(vec![3]));
        assert_eq!(package.get_part("/A/b.xml"), Some([1].as_slice()));
        assert_eq!(package.get_part("/a/b/../B.xml"), Some([1].as_slice()));
        assert_eq!(package.get_part("/a/c.xml"), Some([3].as_slice()));
        assert_eq!(package.get_part("/a/d.xml"), None);
    }

    // Capacity overflow reaches the actual production reserve statement, without
    // requesting a huge successful allocation or pretending an early None is Err.
    thread_local! {
        pub(super) static RESERVE_FAIL_SITE: std::cell::Cell<Option<usize>> = const { std::cell::Cell::new(None) };
        pub(super) static RESERVE_FAILURES: std::cell::Cell<u8> = const { std::cell::Cell::new(0) };
    }
    pub(super) fn reserve_request(site: usize, natural: usize) -> usize {
        if RESERVE_FAIL_SITE.get() == Some(site) {
            usize::MAX
        } else {
            natural
        }
    }
    pub(super) fn record_reserve(
        site: usize,
        result: &std::result::Result<(), std::collections::TryReserveError>,
    ) {
        if result.is_err() {
            RESERVE_FAILURES.set(RESERVE_FAILURES.get() | (1 << site));
        }
    }

    #[test]
    fn f296_real_reserve_errors_keep_package_and_matching_getters() {
        struct Restore(Option<usize>);
        impl Drop for Restore {
            fn drop(&mut self) {
                RESERVE_FAIL_SITE.set(self.0);
            }
        }
        let _restore = Restore(RESERVE_FAIL_SITE.replace(None));
        let mut package = OpcPackage::new();
        package
            .parts
            .insert("/A/b.xml".into(), Arc::new(vec![1, 2]));
        package.parts.insert("a/b.xml".into(), Arc::new(vec![9]));
        package
            .part_rels
            .insert("/A/b.xml".into(), Relationships::new());
        let original = package.parts.clone();
        let rels = package.part_rels["/A/b.xml"].to_xml().unwrap();
        let lookup = package.try_lookup().unwrap();
        for site in 0..4 {
            RESERVE_FAILURES.set(0);
            RESERVE_FAIL_SITE.set(Some(site));
            assert!(package.try_lookup().is_none());
            assert_ne!(RESERVE_FAILURES.get() & (1 << site), 0);
            assert_eq!(package.parts, original);
            assert_eq!(package.part_rels["/A/b.xml"].to_xml().unwrap(), rels);
        }
        for site in [2, 3] {
            RESERVE_FAILURES.set(0);
            RESERVE_FAIL_SITE.set(Some(site));
            for name in ["/a/b.xml", "absent", ""] {
                assert_eq!(lookup.get_part(name), package.get_part(name));
                assert_eq!(lookup.contains_part(name), package.contains_part(name));
                assert_eq!(
                    lookup.get_part_shared(name).map(Arc::as_ptr),
                    package.get_part_shared(name).map(Arc::as_ptr)
                );
                assert_eq!(
                    lookup.get_part_rels(name).map(std::ptr::from_ref),
                    package.get_part_rels(name).map(std::ptr::from_ref)
                );
            }
            assert_ne!(RESERVE_FAILURES.get() & (1 << site), 0);
        }
        RESERVE_FAIL_SITE.set(None);
        assert_eq!(
            package.try_lookup().unwrap().get_part("a/b.xml"),
            Some([1, 2].as_slice())
        );
    }

    #[cfg(debug_assertions)]
    fn f295_assert_complete_package_clone(actual: &OpcPackage, source: &OpcPackage) {
        assert!(actual.same_package_as(source));
        assert_eq!(actual.content_types, source.content_types);
        assert_eq!(actual.content_types_source, source.content_types_source);
        assert_eq!(actual.trusted_baseline, source.trusted_baseline);
        assert_eq!(actual.parts, source.parts);
        assert!(actual.package_rels.same_as(&source.package_rels));
        assert_eq!(actual.package_rels.items, source.package_rels.items);
        assert_eq!(actual.part_rels.len(), source.part_rels.len());
        for (name, relationships) in &source.part_rels {
            assert!(actual.part_rels[name].same_as(relationships));
            assert_eq!(actual.part_rels[name].items, relationships.items);
        }
        for (name, bytes) in &source.parts {
            assert!(Arc::ptr_eq(&actual.parts[name], bytes));
        }
    }

    #[cfg(debug_assertions)]
    #[test]
    fn f295_package_clone_counts_real_callee_work() {
        let package = read_pptx();
        let frozen = package_bytes(&package);
        for copies in [1, 2, 1] {
            assert!(OpcPackage::begin_clone_work_observation());
            assert!(!OpcPackage::begin_clone_work_observation());
            let first = package.clone();
            let second = (copies == 2).then(|| package.clone());
            let (work, invalid) = OpcPackage::end_clone_work_observation().unwrap();
            f295_assert_complete_package_clone(&first, &package);
            if let Some(second) = second {
                f295_assert_complete_package_clone(&second, &package);
            }
            assert_eq!(package_bytes(&package), frozen);
            assert!(!invalid);
            assert_eq!(work, [copies, copies]);
            eprintln!("F295_PACKAGE_CLONE_SEMANTIC_READY copies={copies}");
            let predicate = || assert_eq!(work[1], 1, "one actual package Clone");
            if copies == 2 {
                assert!(std::panic::catch_unwind(predicate).is_err());
            } else {
                predicate();
            }
            assert!(OpcPackage::end_clone_work_observation().is_none());
        }
    }

    #[cfg(debug_assertions)]
    #[test]
    fn f295_package_work_counts_real_read_write_and_preflight_refusal() {
        let package = read_pptx();
        let expected = package_bytes(&package);
        let emitted_count = 2 + package.part_rels.len() + package.parts.len();
        let entries = package.zip_entries().unwrap();
        assert_eq!(entries.len(), emitted_count);
        let payload: usize = entries.iter().map(|(_, bytes)| bytes.len()).sum();
        for copies in [1, 2, 1] {
            let mut first = std::io::Cursor::new(Vec::new());
            let mut second = std::io::Cursor::new(Vec::new());
            assert!(OpcPackage::begin_package_work_observation());
            package.write_to(&mut first).unwrap();
            if copies == 2 {
                package.write_to(&mut second).unwrap();
            }
            let (work, extent, invalid) = OpcPackage::end_package_work_observation().unwrap();
            assert_eq!(first.into_inner(), expected);
            if copies == 2 {
                assert_eq!(second.into_inner(), expected);
            }
            assert!(!invalid);
            assert_eq!(work[0], [copies as u64, copies as u64, 0, 0]);
            assert_eq!(work[1], work[0]);
            assert_eq!(
                work[2],
                [
                    (emitted_count * copies) as u64,
                    (emitted_count * copies) as u64,
                    0,
                    0
                ]
            );
            assert_eq!(work[3], work[0]);
            assert_eq!(
                extent,
                [(payload * copies) as u64, (payload * copies) as u64, 0, 0]
            );
            eprintln!("F295_PACKAGE_WRITE_SEMANTIC_READY copies={copies} entries={emitted_count}");
            let predicate = || assert_eq!(work[0][1], 1, "one actual package write");
            if copies == 2 {
                assert!(std::panic::catch_unwind(predicate).is_err());
            } else {
                predicate();
            }
        }
        let archive = ZipArchive::new(std::io::Cursor::new(&expected)).unwrap();
        let entry_count = archive.len();
        let mut archive = archive;
        let expanded: u64 = (0..entry_count)
            .map(|index| archive.by_index(index).unwrap().size())
            .sum();
        assert!(OpcPackage::begin_package_work_observation());
        let read = OpcPackage::from_reader(std::io::Cursor::new(&expected)).unwrap();
        let (work, extent, invalid) = OpcPackage::end_package_work_observation().unwrap();
        assert!(read.same_package_as(&package));
        assert_eq!(read.parts, package.parts);
        assert!(!invalid);
        assert_eq!(work[4], [1, 1, 0, 0]);
        assert_eq!(work[5], [entry_count as u64, entry_count as u64, 0, 0]);
        assert_eq!(extent, [0, 0, expanded, entry_count as u64]);
        let mut invalid_package = package.clone();
        let duplicate = invalid_package.package_rels.items[0].clone();
        invalid_package.package_rels.items.push(duplicate);
        let expected_error = invalid_package
            .write_to(std::io::Cursor::new(Vec::new()))
            .unwrap_err()
            .to_string();
        let mut output = std::io::Cursor::new(vec![9, 8, 7]);
        assert!(OpcPackage::begin_package_work_observation());
        let actual = invalid_package.write_to(&mut output);
        let (work, _, invalid) = OpcPackage::end_package_work_observation().unwrap();
        assert_eq!(actual.unwrap_err().to_string(), expected_error);
        assert_eq!(output.into_inner(), [9, 8, 7]);
        assert!(!invalid);
        assert_eq!(work[0], [1, 0, 1, 0]);
        assert_eq!(work[1], [0; 4]);
        assert!(OpcPackage::begin_package_work_observation());
        let actual = OpcPackage::from_reader_with_limits(
            std::io::Cursor::new(&expected),
            PackageReadLimits {
                max_entries: 0,
                ..PackageReadLimits::UNBOUNDED
            },
        );
        let (work, _, invalid) = OpcPackage::end_package_work_observation().unwrap();
        assert!(matches!(
            actual,
            Err(OpcError::PackageLimitExceeded {
                kind: "entry count",
                ..
            })
        ));
        assert_eq!(work[4], [1, 0, 1, 0]);
        assert_eq!(work[5], [0; 4]);
        assert!(!invalid);
    }

    #[cfg(debug_assertions)]
    #[test]
    fn f295_metadata_parser_units_keep_real_failures() {
        let content_types = br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/></Types>"#;
        let relationships = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>"#;
        for copies in [1, 2, 1] {
            assert!(OpcPackage::begin_metadata_parse_observation());
            let first_ct = ContentTypes::from_xml(content_types).unwrap();
            let first_rels = Relationships::from_xml(relationships).unwrap();
            let second = (copies == 2).then(|| {
                (
                    ContentTypes::from_xml(content_types).unwrap(),
                    Relationships::from_xml(relationships).unwrap(),
                )
            });
            let (work, extent, invalid) = OpcPackage::end_metadata_parse_observation().unwrap();
            assert_eq!(first_ct.defaults["png"], "image/png");
            assert_eq!(first_rels.items[0].target, "media/image1.png");
            if let Some((ct, rels)) = second {
                assert_eq!(ct, first_ct);
                assert!(rels.same_as(&first_rels));
            }
            assert!(!invalid);
            assert_eq!(
                extent,
                [
                    (content_types.len() * copies) as u64,
                    (relationships.len() * copies) as u64
                ]
            );
            assert_eq!(work, [[copies as u64, copies as u64, 0, 0]; 2]);
            eprintln!("F295_METADATA_PARSE_SEMANTIC_READY copies={copies}");
            let predicate = || {
                assert_eq!(work[0][1], 1);
                assert_eq!(work[1][1], 1);
            };
            if copies == 2 {
                assert!(std::panic::catch_unwind(predicate).is_err());
            } else {
                predicate();
            }
        }
        let duplicate_ct = br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="p&#x6e;g" ContentType="image/other"/></Types>"#;
        let duplicate_rel = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="image" Target="a"/><Relationship Id="rId1" Type="image" Target="b"/></Relationships>"#;
        let expected_ct = ContentTypes::from_xml(duplicate_ct)
            .unwrap_err()
            .to_string();
        let expected_rel = Relationships::from_xml(duplicate_rel)
            .unwrap_err()
            .to_string();
        assert!(OpcPackage::begin_metadata_parse_observation());
        let actual_ct = ContentTypes::from_xml(duplicate_ct);
        let actual_rel = Relationships::from_xml(duplicate_rel);
        let (work, extent, invalid) = OpcPackage::end_metadata_parse_observation().unwrap();
        assert_eq!(actual_ct.unwrap_err().to_string(), expected_ct);
        assert_eq!(actual_rel.unwrap_err().to_string(), expected_rel);
        assert_eq!(work, [[1, 0, 1, 0]; 2]);
        assert_eq!(
            extent,
            [duplicate_ct.len() as u64, duplicate_rel.len() as u64]
        );
        assert!(!invalid);
    }

    // F-X307 controls. Functional and byte-identity assertions run before
    // any work assertion, so an old-source failure is a semantic RED.
    thread_local! {
        pub(super) static FX307_DISABLE_CAPTURE: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
        pub(super) static FX307_FAIL_AUDIT_READ: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
        pub(super) static FX307_RETENTION_LIMIT: std::cell::Cell<Option<usize>> = const { std::cell::Cell::new(None) };
        static FX307_WORK: std::cell::Cell<[u64; 7]> = const { std::cell::Cell::new([0; 7]) };
        static FX307_SCRATCH: std::cell::Cell<[u64; 4]> = const { std::cell::Cell::new([0; 4]) };
    }

    /// Bounded scratch outcomes: overflow declines, write errors that drop an
    /// unfinished writer, finish errors, and completed finishes.
    pub(super) fn observe_fx307_scratch(slot: usize) {
        FX307_SCRATCH.with(|scratch| {
            let mut value = scratch.get();
            value[slot] = value[slot].checked_add(1).unwrap();
            scratch.set(value);
        });
    }

    fn fx307_take_scratch() -> [u64; 4] {
        FX307_SCRATCH.with(|scratch| scratch.replace([0; 4]))
    }

    /// Slots: capture attempts, canonical proof bytes, retained rows, audit
    /// declines, budget declines, qualified raw writes, qualification declines.
    pub(super) fn observe_fx307(slot: usize, amount: u64) {
        FX307_WORK.with(|work| {
            let mut value = work.get();
            value[slot] = value[slot].checked_add(amount).unwrap();
            work.set(value);
        });
    }

    fn fx307_take_work() -> [u64; 7] {
        FX307_WORK.with(|work| work.replace([0; 7]))
    }

    fn fx307_retains() -> bool {
        compressed_archive_backing_request_bytes().is_some()
    }

    fn fx307_rows(package: &OpcPackage) -> Vec<&str> {
        package
            .compressed_entries
            .iter()
            .map(|(name, _)| name.as_str())
            .collect()
    }
    fn fx307_noise(len: usize, mut seed: u64) -> Vec<u8> {
        let mut out = Vec::with_capacity(len);
        while out.len() < len {
            seed ^= seed << 13;
            seed ^= seed >> 7;
            seed ^= seed << 17;
            out.extend_from_slice(&seed.to_le_bytes());
        }
        out.truncate(len);
        out
    }

    fn fx307_text(len: usize) -> Vec<u8> {
        let mut out = Vec::with_capacity(len);
        let mut line = 0_u32;
        while out.len() < len {
            out.extend_from_slice(format!("row {line} compressible text\n").as_bytes());
            line += 1;
        }
        out.truncate(len);
        out
    }

    const FX307_PAYLOAD_LEN: usize = 256 * 1024;

    fn fx307_source_package() -> OpcPackage {
        let mut package = OpcPackage::new();
        package.content_types.add_default("png", "image/png");
        package
            .content_types
            .add_default("bin", "application/octet-stream");
        package.package_rels.add(rel_types::DOCUMENT, "doc.xml");
        package.set_part("/doc.xml", b"<doc/>".to_vec());
        package.set_part("/media/image1.png", fx307_noise(64 * 1024, 7));
        package.set_part("/payload.bin", fx307_text(FX307_PAYLOAD_LEN));
        package
            .get_or_create_part_rels("/doc.xml")
            .add(rel_types::IMAGE, "media/image1.png");
        package
    }

    fn fx307_members(bytes: &[u8]) -> Vec<(String, zip::CompressionMethod, Vec<u8>)> {
        let mut archive = ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        (0..archive.len())
            .map(|index| {
                let mut entry = archive.by_index(index).unwrap();
                let mut data = Vec::new();
                entry.read_to_end(&mut data).unwrap();
                (
                    entry.name().unwrap().into_owned(),
                    entry.compression(),
                    data,
                )
            })
            .collect()
    }

    fn fx307_inflated(bytes: &[u8]) -> Vec<(String, Vec<u8>)> {
        fx307_members(bytes)
            .into_iter()
            .map(|(name, _, data)| (name, data))
            .collect()
    }

    fn fx307_save_bytes(package: &OpcPackage, label: &str) -> Vec<u8> {
        let directory = save_test_directory(label);
        let destination = directory.join("package.zip");
        package.save(&destination).unwrap();
        let bytes = std::fs::read(&destination).unwrap();
        std::fs::remove_dir_all(directory).unwrap();
        bytes
    }

    fn fx307_read(bytes: &[u8]) -> OpcPackage {
        OpcPackage::from_reader(std::io::Cursor::new(bytes.to_vec())).unwrap()
    }

    /// Rebuild a ZIP written by the ordinary writer, adding raw local extra
    /// bytes, central extra bytes and a central comment to one entry, and
    /// optionally rewriting fixed local-header bytes. Offsets are recomputed.
    fn fx307_rebuild_zip(
        bytes: &[u8],
        entry: &str,
        local_extra: &[u8],
        central_extra: &[u8],
        central_comment: &[u8],
        local_patch: &[(usize, &[u8])],
    ) -> Vec<u8> {
        let u16_at = |at: usize| u16::from_le_bytes(bytes[at..at + 2].try_into().unwrap()) as usize;
        let u32_at = |at: usize| u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap()) as usize;
        let eocd = bytes.len() - 22;
        assert_eq!(&bytes[eocd..eocd + 4], &EOCD_SIGNATURE);
        let count = u16_at(eocd + 10);
        let mut central = u32_at(eocd + 16);
        let mut locals = Vec::new();
        let mut centrals = Vec::new();
        for _ in 0..count {
            assert_eq!(&bytes[central..central + 4], b"PK\x01\x02");
            let name_len = u16_at(central + 28);
            let length = 46 + name_len + u16_at(central + 30) + u16_at(central + 32);
            let name = &bytes[central + 46..central + 46 + name_len];
            let target = name == entry.as_bytes();
            let local = u32_at(central + 42);
            let compressed = u32_at(central + 20);
            let local_len = 30 + u16_at(local + 26) + u16_at(local + 28) + compressed;
            let mut local_bytes = bytes[local..local + 30].to_vec();
            let mut central_bytes = bytes[central..central + 46 + name_len].to_vec();
            if target {
                for (offset, patch) in local_patch {
                    local_bytes[*offset..*offset + patch.len()].copy_from_slice(patch);
                }
                local_bytes[28..30].copy_from_slice(&(local_extra.len() as u16).to_le_bytes());
                central_bytes[30..32].copy_from_slice(&(central_extra.len() as u16).to_le_bytes());
                central_bytes[32..34]
                    .copy_from_slice(&(central_comment.len() as u16).to_le_bytes());
            }
            local_bytes.extend_from_slice(&bytes[local + 30..local + 30 + name_len]);
            if target {
                local_bytes.extend_from_slice(local_extra);
                central_bytes.extend_from_slice(central_extra);
                central_bytes.extend_from_slice(central_comment);
            }
            let data_start = local + local_len - compressed;
            local_bytes.extend_from_slice(&bytes[data_start..data_start + compressed]);
            locals.push(local_bytes);
            centrals.push(central_bytes);
            central += length;
        }
        let mut out = Vec::new();
        for (local, central) in locals.iter().zip(centrals.iter_mut()) {
            central[42..46].copy_from_slice(&(out.len() as u32).to_le_bytes());
            out.extend_from_slice(local);
        }
        let directory_start = out.len();
        for central in &centrals {
            out.extend_from_slice(central);
        }
        let mut tail = bytes[eocd..].to_vec();
        tail[12..16].copy_from_slice(&((out.len() - directory_start) as u32).to_le_bytes());
        tail[16..20].copy_from_slice(&(directory_start as u32).to_le_bytes());
        out.extend_from_slice(&tail);
        out
    }

    #[test]
    fn fx307_rawcopy_keeps_current_bytes() {
        let source = fx307_source_package();
        let first = package_bytes(&source);
        let read = fx307_read(&first);
        let oracle = package_bytes(&read);
        assert_eq!(oracle, first, "generic writer stays deterministic");
        #[cfg(debug_assertions)]
        assert!(OpcPackage::begin_package_work_observation());
        let saved = fx307_save_bytes(&read, "fx307-a1");
        #[cfg(debug_assertions)]
        let (work, extent, invalid) = OpcPackage::end_package_work_observation().unwrap();
        assert_eq!(saved, oracle, "save equals the generic writer");
        assert_eq!(fx307_inflated(&saved), fx307_inflated(&first));
        let reread = fx307_read(&saved);
        assert_eq!(reread.parts, read.parts);
        assert_eq!(fx307_save_bytes(&reread, "fx307-a1-repeat"), saved);
        let mut unique = read;
        let payload = unique.parts.get_mut("/payload.bin").unwrap();
        assert!(
            Arc::get_mut(payload).is_some(),
            "a read payload stays uniquely owned"
        );
        eprintln!("FX307_A1_SEMANTIC_READY bytes={}", saved.len());
        #[cfg(debug_assertions)]
        {
            assert!(!invalid);
            assert_eq!(work[0][1], 1, "one actual package write");
            eprintln!("FX307_A1_WORK offered_write_bytes={}", extent[0]);
            // Targets without a qualified retention charge keep ordinary writing.
            if fx307_retains() {
                assert!(
                    extent[0] < FX307_PAYLOAD_LEN as u64,
                    "unchanged qualified payload was recompressed: {} offered bytes",
                    extent[0]
                );
            } else {
                assert!(extent[0] >= FX307_PAYLOAD_LEN as u64);
            }
        }

        // Activation, real capture work and raw output, then the omitted cache.
        fx307_take_work();
        let read = fx307_read(&first);
        let capture = fx307_take_work();
        let mut buffer = std::io::Cursor::new(Vec::new());
        read.write_to_buffer(&mut buffer).unwrap();
        let output = fx307_take_work();
        assert_eq!(
            buffer.get_ref(),
            &oracle,
            "buffer equals the generic writer"
        );
        assert_eq!(buffer.position(), oracle.len() as u64);
        let parts_len: u64 = read.parts.values().map(|data| data.len() as u64).sum();
        if fx307_retains() {
            assert_eq!(
                fx307_rows(&read),
                ["doc.xml", "media/image1.png", "payload.bin"]
            );
            assert_eq!(capture, [3, parts_len, 3, 0, 0, 0, 0], "capture work");
            assert_eq!(output, [0, 0, 0, 0, 0, 3, 0], "three raw copies");
        } else {
            assert!(read.compressed_entries.is_empty());
            assert_eq!(capture, [0; 7]);
            assert_eq!(output, [0; 7]);
        }
        FX307_DISABLE_CAPTURE.set(true);
        let omitted = fx307_read(&first);
        FX307_DISABLE_CAPTURE.set(false);
        assert!(omitted.compressed_entries.is_empty());
        assert_eq!(omitted.parts, read.parts);
        let mut omitted_buffer = std::io::Cursor::new(Vec::new());
        omitted.write_to_buffer(&mut omitted_buffer).unwrap();
        assert_eq!(
            omitted_buffer.into_inner(),
            oracle,
            "cache presence is irrelevant"
        );
        assert_eq!(fx307_take_work(), [0; 7]);

        // Nonempty or positioned buffers keep the generic writer's behaviour.
        for (prefix, position) in [(vec![1_u8, 2, 3], 0_u64), (vec![1, 2, 3], 3), (vec![], 0)] {
            let mut generic = std::io::Cursor::new(prefix.clone());
            generic.set_position(position);
            read.write_to(&mut generic).unwrap();
            let mut concrete = std::io::Cursor::new(prefix);
            concrete.set_position(position);
            read.write_to_buffer(&mut concrete).unwrap();
            assert_eq!(concrete.position(), generic.position());
            assert_eq!(concrete.into_inner(), generic.into_inner());
        }
        fx307_take_work();

        // A failing concrete write leaves the empty buffer untouched.
        let mut invalid_package = read.clone();
        let duplicate = invalid_package.package_rels.items[0].clone();
        invalid_package.package_rels.items.push(duplicate);
        let expected_error = invalid_package
            .write_to(std::io::Cursor::new(Vec::new()))
            .unwrap_err()
            .to_string();
        let mut empty = std::io::Cursor::new(Vec::new());
        assert_eq!(
            invalid_package
                .write_to_buffer(&mut empty)
                .unwrap_err()
                .to_string(),
            expected_error
        );
        assert!(empty.get_ref().is_empty() && empty.position() == 0);
        drop(invalid_package);

        // Clone shares only compressed backings, and drop releases them.
        if fx307_retains() {
            let backing = Arc::clone(&read.compressed_entries[2].1);
            assert_eq!(Arc::strong_count(&backing), 2);
            let cloned = read.clone();
            assert!(Arc::ptr_eq(&cloned.compressed_entries[2].1, &backing));
            assert_eq!(Arc::strong_count(&backing), 3);
            assert_eq!(Arc::weak_count(&backing), 0);
            assert_eq!(format!("{cloned:?}"), format!("{read:?}"));
            assert!(!format!("{cloned:?}").contains("compressed_entries"));
            drop(cloned);
            drop(read);
            assert_eq!(Arc::strong_count(&backing), 1);
        }
        eprintln!("FX307_A1_ADDITIVE_PASS");
    }

    #[test]
    fn fx307_public_mutation_cannot_reuse_old_body() {
        let first = package_bytes(&fx307_source_package());
        let mut read = fx307_read(&first);
        let payload = read.parts.get_mut("/payload.bin").unwrap();
        let bytes = Arc::get_mut(payload).expect("read payload stays uniquely owned");
        bytes[100] ^= 1;
        let changed = bytes.clone();
        let saved = fx307_save_bytes(&read, "fx307-a2-edit");
        assert_eq!(saved, package_bytes(&read));
        let members = fx307_inflated(&saved);
        let saved_payload = &members
            .iter()
            .find(|(name, _)| name == "payload.bin")
            .unwrap()
            .1;
        assert_eq!(saved_payload, &changed, "same key and length, changed byte");

        let image = read.parts.get_mut("/media/image1.png").unwrap();
        Arc::make_mut(image)[0] ^= 0xff;
        let saved = fx307_save_bytes(&read, "fx307-a2-make-mut");
        assert_eq!(saved, package_bytes(&read));
        assert_eq!(
            fx307_inflated(&saved)
                .into_iter()
                .find(|(name, _)| name == "media/image1.png")
                .unwrap()
                .1,
            read.parts["/media/image1.png"].as_slice()
        );

        let mut retyped = fx307_read(&first);
        retyped
            .content_types
            .add_override("/media/image1.png", "application/octet-stream");
        assert_eq!(
            fx307_save_bytes(&retyped, "fx307-a2-retype"),
            package_bytes(&retyped)
        );

        let original = fx307_read(&first);
        let mut clone = original.clone();
        clone.set_part("/doc.xml", b"<doc changed=\"1\"/>".to_vec());
        clone.remove_part("/payload.bin");
        clone.set_part("/payload2.bin", fx307_text(FX307_PAYLOAD_LEN));
        let clone_saved = fx307_save_bytes(&clone, "fx307-a2-clone");
        let original_saved = fx307_save_bytes(&original, "fx307-a2-original");
        assert_eq!(clone_saved, package_bytes(&clone));
        assert_eq!(original_saved, first);
        drop(original);
        assert_eq!(fx307_save_bytes(&clone, "fx307-a2-dropped"), clone_saved);
        let mut restored = clone.clone();
        restored.remove_part("/payload2.bin");
        restored.set_part("/payload.bin", fx307_text(FX307_PAYLOAD_LEN));
        restored.set_part("/doc.xml", b"<doc/>".to_vec());
        assert_eq!(fx307_save_bytes(&restored, "fx307-a2-restored"), first);
        eprintln!("FX307_A2_SEMANTIC_READY");

        // Stale rows survive direct public edits but always requalify.
        fx307_take_work();
        let mut edited = fx307_read(&first);
        Arc::get_mut(edited.parts.get_mut("/payload.bin").unwrap()).unwrap()[100] ^= 1;
        edited
            .content_types
            .add_override("/media/image1.png", "application/octet-stream");
        fx307_take_work();
        let mut buffer = std::io::Cursor::new(Vec::new());
        edited.write_to_buffer(&mut buffer).unwrap();
        assert_eq!(buffer.into_inner(), package_bytes(&edited));
        if fx307_retains() {
            assert_eq!(
                fx307_rows(&edited).len(),
                3,
                "direct edits leave stale rows"
            );
            assert_eq!(
                fx307_take_work(),
                [0, 0, 0, 0, 0, 1, 2],
                "only doc.xml qualifies"
            );
        }
        // Controlled mutation retires the exact row, after the map change.
        let mut controlled = fx307_read(&first);
        controlled.set_part("/doc.xml", b"<doc/>".to_vec());
        assert!(controlled.remove_part("/payload.bin").is_some());
        if fx307_retains() {
            assert_eq!(fx307_rows(&controlled), ["media/image1.png"]);
        }
        assert_eq!(
            fx307_save_bytes(&controlled, "fx307-a2-controlled"),
            package_bytes(&controlled)
        );
        // A fast reread drops the rows, a ZIP fallback reread captures anew.
        let baseline = fx307_read(&first);
        let fast = baseline.clone().reread(&baseline).unwrap();
        assert!(fast.compressed_entries.is_empty());
        assert_eq!(fx307_save_bytes(&fast, "fx307-a2-fast"), first);
        let fallback = fx307_source_package()
            .reread(&fx307_source_package())
            .unwrap();
        assert_eq!(fallback.parts, baseline.parts);
        if fx307_retains() {
            assert_eq!(fx307_rows(&fallback).len(), 3);
        }
        eprintln!("FX307_A2_ADDITIVE_PASS");
    }

    #[test]
    fn fx307_rawcopy_eligibility_keeps_metadata() {
        let source = fx307_source_package();
        let canonical = package_bytes(&source);
        let entries = fx307_inflated(&canonical);
        let write =
            |name_for: &dyn Fn(&str) -> String,
             options_for: &dyn Fn(&str) -> zip::write::FullFileOptions<'static, 'static>|
             -> Vec<u8> {
                let mut buffer = std::io::Cursor::new(Vec::new());
                let mut zip = ZipWriter::new(&mut buffer);
                for (name, data) in &entries {
                    zip.start_file(name_for(name), options_for(name)).unwrap();
                    zip.write_all(data).unwrap();
                }
                zip.finish().unwrap();
                buffer.into_inner()
            };
        let ordinary = |name: &str| -> zip::write::FullFileOptions<'static, 'static> {
            let method = if name.ends_with(".png") {
                zip::CompressionMethod::Stored
            } else {
                zip::CompressionMethod::Deflated
            };
            SimpleFileOptions::default()
                .compression_method(method)
                .into_full_options()
        };
        let same_name = |name: &str| name.to_owned();
        let target = "payload.bin";
        let timestamp = write(&same_name, &|name| {
            let options = ordinary(name);
            if name == target {
                options.last_modified_time(
                    zip::DateTime::from_date_and_time(2021, 5, 6, 7, 8, 10).unwrap(),
                )
            } else {
                options
            }
        });
        let zip64 = write(&same_name, &|name| {
            ordinary(name).large_file(name == target)
        });
        // A smaller foreign deflate stream: the canonical proof cannot fit.
        let level = write(&same_name, &|name| {
            let options = ordinary(name);
            if name == target {
                options.compression_level(Some(9))
            } else {
                options
            }
        });
        let permissions = write(&same_name, &|name| {
            let options = ordinary(name);
            if name == target {
                options.unix_permissions(0o755)
            } else {
                options
            }
        });
        let comment = write(&same_name, &|name| {
            let options = ordinary(name);
            if name == target {
                options.with_file_comment("kept?")
            } else {
                options
            }
        });
        let both_extra = write(&same_name, &|name| {
            let mut options = ordinary(name);
            if name == target {
                options.add_extra_field(0x6a6a, b"both", false).unwrap();
            }
            options
        });
        let central_extra = write(&same_name, &|name| {
            let mut options = ordinary(name);
            if name == target {
                options.add_extra_field(0x6a6a, b"cent", true).unwrap();
            }
            options
        });
        let dotted = write(
            &|name| {
                if name == target {
                    format!("./{name}")
                } else {
                    name.to_owned()
                }
            },
            &ordinary,
        );
        let plain = write(&same_name, &ordinary);
        let local_only = fx307_rebuild_zip(&plain, target, b"\x6a\x6a\x02\x00ab", b"", b"", &[]);
        let central_raw = fx307_rebuild_zip(&plain, target, b"", b"\x6a\x6a\x01\x00z", b"", &[]);
        let central_trailing = fx307_rebuild_zip(&plain, target, b"", b"zz", b"", &[]);
        let central_comment = fx307_rebuild_zip(&plain, target, b"", b"", b"note", &[]);
        let local_time = fx307_rebuild_zip(&plain, target, b"", b"", b"", &[(10, &[1, 0])]);
        let local_flags = fx307_rebuild_zip(&plain, target, b"", b"", b"", &[(6, &[0, 0x08])]);
        let local_version = fx307_rebuild_zip(&plain, target, b"", b"", b"", &[(4, &[45, 0])]);
        let mut cases = vec![
            ("timestamp", timestamp),
            ("zip64", zip64),
            ("deflate-level", level),
            ("permissions", permissions),
            ("comment", comment),
            ("both-extra", both_extra),
            ("central-extra", central_extra),
            ("dotted-name", dotted),
            ("local-only-extra", local_only),
            ("central-raw-extra", central_raw),
            ("central-trailing-extra", central_trailing),
            ("central-comment", central_comment),
            ("local-time", local_time),
            ("local-flags", local_flags),
            ("local-version", local_version),
        ];
        cases.push(("plain", plain));
        for (label, bytes) in &cases {
            let read = OpcPackage::from_reader(std::io::Cursor::new(bytes.clone()))
                .unwrap_or_else(|error| panic!("{label}: mandatory read refused: {error}"));
            assert_eq!(
                read.parts["/payload.bin"].as_slice(),
                fx307_text(FX307_PAYLOAD_LEN).as_slice(),
                "{label}"
            );
            let saved = fx307_save_bytes(&read, &format!("fx307-a3-{label}"));
            assert_eq!(saved, package_bytes(&read), "{label}: canonical output");
            assert_eq!(saved, canonical, "{label}: no source metadata survives");
        }
        eprintln!("FX307_A3_SEMANTIC_READY cases={}", cases.len());

        // The optional branch runs: plain qualifies, every altered entry
        // declines, and header-only differences are caught by the audit.
        for (label, bytes) in &cases {
            fx307_take_work();
            let read = fx307_read(bytes);
            let work = fx307_take_work();
            eprintln!("FX307_A3_CASE {label} work={work:?}");
            if !fx307_retains() {
                assert!(read.compressed_entries.is_empty());
                continue;
            }
            let rows = fx307_rows(&read);
            assert!(rows.contains(&"doc.xml"), "{label}: neighbours qualify");
            assert_eq!(
                rows.contains(&target),
                *label == "plain",
                "{label}: {rows:?} {work:?}"
            );
            let audited = matches!(
                *label,
                "local-only-extra"
                    | "central-trailing-extra"
                    | "local-time"
                    | "local-flags"
                    | "local-version"
            );
            assert_eq!(
                work[3],
                u64::from(audited),
                "{label}: audit declines {work:?}"
            );
        }
        // An I/O failure in the audit leaves the successful package and no row.
        FX307_FAIL_AUDIT_READ.set(true);
        let failed = fx307_read(&cases.last().unwrap().1);
        FX307_FAIL_AUDIT_READ.set(false);
        assert!(failed.compressed_entries.is_empty());
        assert_eq!(failed.parts, source.parts);
        assert_eq!(fx307_save_bytes(&failed, "fx307-a3-audit-io"), canonical);
        eprintln!("FX307_A3_ADDITIVE_PASS");
    }

    #[test]
    fn fx307_limits_and_crc_are_not_cached_proof() {
        let canonical = package_bytes(&fx307_source_package());
        let crc_offsets = |bytes: &[u8], name: &[u8]| {
            let mut offsets = Vec::new();
            for offset in 0..bytes.len().saturating_sub(46) {
                let (header, crc, length) = match &bytes[offset..offset + 4] {
                    b"PK\x03\x04" => (30, 14, 26),
                    b"PK\x01\x02" => (46, 16, 28),
                    _ => continue,
                };
                let name_len = u16::from_le_bytes(
                    bytes[offset + length..offset + length + 2]
                        .try_into()
                        .unwrap(),
                ) as usize;
                if bytes.get(offset + header..offset + header + name_len) == Some(name) {
                    offsets.push(offset + crc);
                }
            }
            assert_eq!(offsets.len(), 2);
            offsets
        };
        let mut bad_crc = canonical.clone();
        for offset in crc_offsets(&canonical, b"payload.bin") {
            bad_crc[offset] ^= 0x5a;
        }
        let error = OpcPackage::from_reader(std::io::Cursor::new(bad_crc)).unwrap_err();
        assert!(
            error.to_string().to_ascii_lowercase().contains("checksum"),
            "bad CRC keeps its first refusal: {error}"
        );

        let mut lying = canonical.clone();
        for offset in crc_offsets(&canonical, b"payload.bin") {
            // Uncompressed size follows the compressed size, 8 bytes past CRC.
            lying[offset + 8..offset + 12].copy_from_slice(&1_u32.to_le_bytes());
        }
        let lying_result = OpcPackage::from_reader(std::io::Cursor::new(lying))
            .map(|package| package.parts.len())
            .map_err(|error| error.to_string());
        eprintln!("FX307_A4_LYING_SIZE result={lying_result:?}");
        assert_eq!(
            lying_result,
            Err("I/O error: File is larger than its declared uncompressed size".to_owned()),
            "lying uncompressed size keeps its first refusal"
        );

        let limited = OpcPackage::from_reader_with_limits(
            std::io::Cursor::new(canonical.clone()),
            PackageReadLimits {
                max_part_uncompressed_bytes: FX307_PAYLOAD_LEN as u64 - 1,
                ..PackageReadLimits::UNBOUNDED
            },
        );
        assert!(matches!(
            limited,
            Err(OpcError::PackageLimitExceeded {
                kind: "part size",
                ..
            })
        ));

        for (label, len) in [("below-cap", 1024 * 1024), ("above-cap", 33 * 1024 * 1024)] {
            let mut package = fx307_source_package();
            package.set_part("/media/large.png", fx307_noise(len, 11));
            let first = package_bytes(&package);
            let read = fx307_read(&first);
            let saved = fx307_save_bytes(&read, &format!("fx307-a4-{label}"));
            assert_eq!(saved, first, "{label}: cap is not an input refusal");
            assert_eq!(read.parts["/media/large.png"].len(), len);
            if fx307_retains() {
                let rows = fx307_rows(&read);
                assert!(rows.contains(&"doc.xml"), "{label}");
                assert_eq!(rows.contains(&"media/large.png"), label == "below-cap");
            }
        }
        eprintln!("FX307_A4_SEMANTIC_READY");

        if !fx307_retains() {
            return;
        }
        // The exact logical charge admits every row, one byte less declines one.
        let read = fx307_read(&canonical);
        let rows = &read.compressed_entries;
        assert_eq!(rows.len(), 3);
        let backing = compressed_archive_backing_request_bytes().unwrap();
        assert_eq!(
            backing,
            2 * std::mem::size_of::<usize>() + std::mem::size_of::<Vec<u8>>()
        );
        let charge = std::mem::size_of::<Vec<(String, Arc<Vec<u8>>)>>()
            + rows.capacity() * std::mem::size_of::<(String, Arc<Vec<u8>>)>()
            + rows
                .iter()
                .map(|(name, archive)| name.capacity() + archive.capacity() + backing)
                .sum::<usize>();
        for (limit, retained) in [(charge, 3), (charge - 1, 2), (0, 0)] {
            fx307_take_work();
            FX307_RETENTION_LIMIT.set(Some(limit));
            let bounded = fx307_read(&canonical);
            FX307_RETENTION_LIMIT.set(None);
            let work = fx307_take_work();
            assert_eq!(
                bounded.compressed_entries.len(),
                retained,
                "{limit} {work:?}"
            );
            assert_eq!(bounded.parts, read.parts);
            assert_eq!(fx307_save_bytes(&bounded, "fx307-a4-limit"), canonical);
        }

        // A mutated retained archive never authorizes raw output.
        for corrupt in ["crc", "body"] {
            let mut mutated = fx307_read(&canonical);
            let index = mutated
                .compressed_entries
                .iter()
                .position(|(name, _)| name == "media/image1.png")
                .unwrap();
            let mut archive = mutated.compressed_entries[index].1.as_ref().clone();
            if corrupt == "crc" {
                for offset in crc_offsets(&archive, b"media/image1.png") {
                    archive[offset] ^= 0x5a;
                }
            } else {
                let body = 30 + "media/image1.png".len() + 10;
                archive[body] ^= 0x01;
            }
            mutated.compressed_entries[index].1 = Arc::new(archive);
            fx307_take_work();
            let mut buffer = std::io::Cursor::new(Vec::new());
            mutated.write_to_buffer(&mut buffer).unwrap();
            assert_eq!(buffer.into_inner(), canonical, "{corrupt}");
            assert_eq!(fx307_take_work(), [0, 0, 0, 0, 0, 2, 1], "{corrupt}");
        }

        #[cfg(feature = "agile-encryption")]
        {
            let read = fx307_read(&canonical);
            let mut encrypted = Vec::new();
            read.write_encrypted_to(&mut encrypted, "fx307").unwrap();
            let decrypted =
                OpcPackage::from_encrypted_reader(std::io::Cursor::new(encrypted), "fx307")
                    .unwrap();
            assert_eq!(decrypted.parts, read.parts);
            assert_eq!(package_bytes(&decrypted), canonical);
            assert_eq!(fx307_rows(&decrypted).len(), 3);
        }
        eprintln!("FX307_A4_ADDITIVE_PASS");
    }

    #[test]
    fn fx307_stored_media_and_atomic_save() {
        let mut package = OpcPackage::new();
        for (extension, content_type) in [
            ("png", "image/png"),
            ("jpg", "image/jpeg"),
            ("jpeg", "image/jpeg"),
            ("gif", "image/gif"),
            ("webp", "image/webp"),
            ("tif", "image/tiff"),
            ("tiff", "image/tiff"),
            ("mp4", "video/mp4"),
            ("bmp", "image/bmp"),
            ("bin", "application/octet-stream"),
        ] {
            package.content_types.add_default(extension, content_type);
        }
        package
            .content_types
            .add_override("/m/upper.PNG", "IMAGE/PNG");
        package
            .content_types
            .add_override("/m/mismatch.png", "image/jpeg");
        package
            .content_types
            .add_override("/m/param.png", "image/png; q=1");
        package
            .content_types
            .add_override("/m/audio.mp4", "audio/mp4");
        package
            .content_types
            .add_override("/m/conflict.jpg", "image/png");
        package
            .content_types
            .add_override("/m/retype.png", "image/png ");
        package
            .content_types
            .add_override("/_rels/.rels", "image/png");
        let stored = [
            "m/a.png",
            "m/b.jpg",
            "m/c.jpeg",
            "m/d.gif",
            "m/e.webp",
            "m/f.tif",
            "m/g.tiff",
            "m/h.mp4",
            "m/upper.PNG",
        ];
        let deflated = [
            "m/mismatch.png",
            "m/param.png",
            "m/audio.mp4",
            "m/conflict.jpg",
            "m/retype.png",
            "m/raw.avif",
            "m/x.bmp",
            "m/x.bin",
            "doc.xml",
        ];
        for (index, name) in stored.iter().chain(deflated.iter()).enumerate() {
            package.set_part(
                &format!("/{name}"),
                fx307_noise(4096 + index, index as u64 + 1),
            );
        }
        package.set_part("/doc.xml", b"<doc/>".to_vec());
        package.package_rels.add(rel_types::DOCUMENT, "doc.xml");
        package
            .get_or_create_part_rels("/doc.xml")
            .add(rel_types::IMAGE, "m/a.png");
        let written = package_bytes(&package);
        let members = fx307_members(&written);
        for (name, _, data) in &members {
            let expected = match name.as_str() {
                "[Content_Types].xml" | "_rels/.rels" | "_rels/doc.xml.rels" => continue,
                other => package.parts[&format!("/{other}")].as_slice(),
            };
            assert_eq!(data.as_slice(), expected, "{name}: inflated payload");
        }
        let directory = save_test_directory("fx307-a5");
        let destination = directory.join("existing.zip");
        std::fs::write(&destination, b"previous").unwrap();
        package.save(&destination).unwrap();
        assert_eq!(std::fs::read(&destination).unwrap(), written);
        assert!(staging_files(&directory).is_empty());
        std::fs::remove_dir_all(directory).unwrap();
        let reopened = fx307_read(&written);
        assert_eq!(reopened.parts, package.parts);
        eprintln!("FX307_A5_SEMANTIC_READY members={}", members.len());
        let method = |name: &str| {
            members
                .iter()
                .find(|(member, _, _)| member == name)
                .unwrap_or_else(|| panic!("{name} emitted"))
                .1
        };
        for name in ["[Content_Types].xml", "_rels/.rels", "_rels/doc.xml.rels"]
            .into_iter()
            .chain(deflated)
        {
            assert_eq!(method(name), zip::CompressionMethod::Deflated, "{name}");
        }
        for name in stored {
            assert_eq!(method(name), zip::CompressionMethod::Stored, "{name}");
        }

        // Concrete and generic writers agree, and Stored output requalifies.
        let mut buffer = std::io::Cursor::new(Vec::new());
        package.write_to_buffer(&mut buffer).unwrap();
        assert_eq!(buffer.get_ref(), &written);
        let reread = fx307_read(&written);
        let mut buffer = std::io::Cursor::new(Vec::new());
        reread.write_to_buffer(&mut buffer).unwrap();
        assert_eq!(buffer.into_inner(), written);
        if fx307_retains() {
            let rows = fx307_rows(&reread);
            for name in stored.iter().chain(deflated.iter()) {
                assert!(
                    rows.contains(name),
                    "{name} qualifies after a canonical read"
                );
            }
        }
        eprintln!("FX307_A5_ADDITIVE_PASS");
    }

    fn fx307_pooled(len: usize) -> Vec<u8> {
        let pool: Vec<Vec<u8>> = (0..40).map(|i| fx307_noise(97 + i, i as u64 + 3)).collect();
        let mut data = Vec::new();
        let mut state = 99_u64;
        while data.len() < len {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            data.extend_from_slice(&pool[(state % 40) as usize]);
        }
        data.truncate(len);
        data
    }

    #[test]
    fn fx307_canonical_overflow_declines() {
        // A smaller foreign deflate stream with canonical metadata: the
        // canonical proof exceeds its bounded scratch and the row declines.
        let mut buffer = std::io::Cursor::new(Vec::new());
        let mut zip = ZipWriter::new(&mut buffer);
        let deflated =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        zip.start_file("[Content_Types].xml", deflated).unwrap();
        zip.write_all(MINIMAL_CONTENT_TYPES).unwrap();
        zip.start_file("pooled.bin", deflated.compression_level(Some(9)))
            .unwrap();
        zip.write_all(&fx307_pooled(200_000)).unwrap();
        zip.finish().unwrap();
        if std::env::var_os("FX307_OVERFLOW_CHILD").is_some() {
            // Child mode: only the read, so the parent sees its whole stderr.
            let read = fx307_read(buffer.get_ref());
            assert!(read.compressed_entries.is_empty());
            eprintln!("FX307_OVERFLOW_CHILD_DONE");
            return;
        }
        fx307_take_work();
        fx307_take_scratch();
        let read = fx307_read(buffer.get_ref());
        let work = fx307_take_work();
        let scratch = fx307_take_scratch();
        assert_eq!(
            read.parts["/pooled.bin"].as_slice(),
            fx307_pooled(200_000).as_slice()
        );
        let canonical = package_bytes(&read);
        assert_eq!(fx307_save_bytes(&read, "fx307-overflow"), canonical);
        assert!(read.compressed_entries.is_empty());
        if fx307_retains() {
            assert_eq!(
                work,
                [1, 200_000, 0, 0, 0, 0, 0],
                "attempted, then declined"
            );
        }
        eprintln!("FX307_OVERFLOW_DECLINE_SEMANTIC_READY work={work:?} scratch={scratch:?}");
        if fx307_retains() {
            // Raw capture finishes cleanly and the canonical proof finishes
            // with recorded overflow. No write or finish error occurs, so no
            // writer is dropped unfinished.
            assert_eq!(scratch, [1, 0, 0, 1], "overflow declines after a finish");
        }
        // The real process stderr of the same read carries no library line.
        let child = std::process::Command::new(std::env::current_exe().unwrap())
            .args([
                "--exact",
                "package::tests::fx307_canonical_overflow_declines",
                "--nocapture",
                "--test-threads",
                "1",
            ])
            .env("FX307_OVERFLOW_CHILD", "1")
            .output()
            .unwrap();
        let stderr = String::from_utf8_lossy(&child.stderr);
        assert!(child.status.success(), "{stderr}");
        assert!(stderr.contains("FX307_OVERFLOW_CHILD_DONE"), "{stderr}");
        assert!(
            !stderr.contains("ZipWriter::drop"),
            "library wrote to stderr: {stderr}"
        );
        eprintln!("FX307_OVERFLOW_DECLINE_PASS");
    }

    /// Prepend `prefix` junk bytes. With `adjust`, every recorded offset is
    /// shifted so the archive is a consistent one starting later. Without it,
    /// the central and end records keep their original relative offsets.
    fn fx307_prepend_junk(bytes: &[u8], prefix: usize, adjust: bool) -> Vec<u8> {
        let mut out = vec![0x5a_u8; prefix];
        out.extend_from_slice(bytes);
        if !adjust {
            return out;
        }
        let shift = |out: &mut Vec<u8>, at: usize| {
            let value = u32::from_le_bytes(out[at..at + 4].try_into().unwrap());
            out[at..at + 4].copy_from_slice(&(value + prefix as u32).to_le_bytes());
        };
        let eocd = out.len() - 22;
        let count = u16::from_le_bytes(out[eocd + 10..eocd + 12].try_into().unwrap());
        let mut central =
            prefix + u32::from_le_bytes(out[eocd + 16..eocd + 20].try_into().unwrap()) as usize;
        for _ in 0..count {
            assert_eq!(&out[central..central + 4], b"PK\x01\x02");
            let name = u16::from_le_bytes(out[central + 28..central + 30].try_into().unwrap());
            let extra = u16::from_le_bytes(out[central + 30..central + 32].try_into().unwrap());
            let comment = u16::from_le_bytes(out[central + 32..central + 34].try_into().unwrap());
            shift(&mut out, central + 42);
            central += 46 + name as usize + extra as usize + comment as usize;
        }
        shift(&mut out, eocd + 16);
        out
    }

    fn fx307_crc32(bytes: &[u8]) -> u32 {
        let mut crc = !0_u32;
        for byte in bytes {
            crc ^= u32::from(*byte);
            for _ in 0..8 {
                crc = if crc & 1 == 1 {
                    (crc >> 1) ^ 0xedb8_8320
                } else {
                    crc >> 1
                };
            }
        }
        !crc
    }

    /// A Stored last entry whose declared data runs `overlap` bytes into the
    /// central directory, over the first central record of another entry.
    /// Sizes and CRC describe exactly the bytes a reader then returns.
    fn fx307_overlapping_last_entry(overlap: usize) -> (Vec<u8>, Vec<u8>) {
        let mut buffer = std::io::Cursor::new(Vec::new());
        let mut zip = ZipWriter::new(&mut buffer);
        let deflated =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        let stored =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
        let content_types = br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/></Types>"#;
        zip.start_file("[Content_Types].xml", deflated).unwrap();
        zip.write_all(content_types).unwrap();
        zip.start_file("doc.xml", deflated).unwrap();
        zip.write_all(b"<doc/>").unwrap();
        zip.start_file("media/over.png", stored).unwrap();
        zip.write_all(&fx307_noise(4096, 5)).unwrap();
        zip.finish().unwrap();
        let mut bytes = buffer.into_inner();
        let u32_at = |bytes: &[u8], at: usize| {
            u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap()) as usize
        };
        let eocd = bytes.len() - 22;
        let directory = u32_at(&bytes, eocd + 16);
        let mut central = directory;
        let mut target = None;
        for _ in 0..3 {
            let name_len =
                u16::from_le_bytes(bytes[central + 28..central + 30].try_into().unwrap()) as usize;
            if &bytes[central + 46..central + 46 + name_len] == b"media/over.png" {
                target = Some(central);
            }
            central += 46 + name_len;
        }
        let central = target.unwrap();
        assert_ne!(
            central, directory,
            "the overlapped record belongs to another entry"
        );
        let local = u32_at(&bytes, central + 42);
        let data_start = local + 30 + "media/over.png".len();
        assert_eq!(
            data_start + 4096,
            directory,
            "the entry ends at the directory"
        );
        let payload = bytes[data_start..directory + overlap].to_vec();
        let crc = fx307_crc32(&payload).to_le_bytes();
        let size = (payload.len() as u32).to_le_bytes();
        for (header, crc_at) in [(local, 14), (central, 16)] {
            bytes[header + crc_at..header + crc_at + 4].copy_from_slice(&crc);
            bytes[header + crc_at + 4..header + crc_at + 8].copy_from_slice(&size);
            bytes[header + crc_at + 8..header + crc_at + 12].copy_from_slice(&size);
        }
        (bytes, payload)
    }

    #[test]
    fn fx307_physical_audit_offset_and_range_controls() {
        let source = fx307_source_package();
        let canonical = package_bytes(&source);
        // Data overlapping the central directory: only the range check decides.
        let (overlapping, payload) = fx307_overlapping_last_entry(20);
        fx307_take_work();
        let read = OpcPackage::from_reader(std::io::Cursor::new(overlapping.clone()))
            .unwrap_or_else(|error| panic!("overlap: mandatory read refused: {error}"));
        let work = fx307_take_work();
        assert_eq!(read.parts["/media/over.png"].as_slice(), payload.as_slice());
        assert_eq!(
            fx307_save_bytes(&read, "fx307-audit-overlap"),
            package_bytes(&read)
        );
        let rows = fx307_rows(&read);
        eprintln!("FX307_AUDIT_CASE data-overlaps-directory rows={rows:?} work={work:?}");
        if fx307_retains() {
            assert!(rows.contains(&"doc.xml"), "neighbours qualify");
            assert!(
                !rows.contains(&"media/over.png"),
                "overlapping data declines"
            );
            assert_eq!(work[3], 1, "declined by the physical audit");
        }
        let cases = [
            (
                "prepended-relative",
                fx307_prepend_junk(&canonical, 64, false),
                false,
            ),
            (
                "prepended-adjusted",
                fx307_prepend_junk(&canonical, 64, true),
                true,
            ),
        ];
        for (label, bytes, retained) in &cases {
            fx307_take_work();
            let read = OpcPackage::from_reader(std::io::Cursor::new(bytes.clone()))
                .unwrap_or_else(|error| panic!("{label}: mandatory read refused: {error}"));
            let work = fx307_take_work();
            assert_eq!(read.parts, source.parts, "{label}");
            assert_eq!(
                fx307_save_bytes(&read, &format!("fx307-audit-{label}")),
                canonical,
                "{label}"
            );
            let rows = fx307_rows(&read);
            eprintln!("FX307_AUDIT_CASE {label} rows={rows:?} work={work:?}");
            if !fx307_retains() {
                assert!(rows.is_empty());
                continue;
            }
            for name in ["doc.xml", "media/image1.png", "payload.bin"] {
                assert_eq!(rows.contains(&name), *retained, "{label}: {name}");
            }
            assert_eq!(
                work[3],
                if *retained { 0 } else { 3 },
                "{label}: audit declines"
            );
        }
        eprintln!("FX307_AUDIT_OFFSET_PASS");
    }

    #[test]
    fn fx307_unretained_read_matches_mandatory_read() {
        let canonical = package_bytes(&fx307_source_package());
        let crc_fields = |bytes: &mut [u8], name: &[u8], value: Option<u32>| {
            for offset in 0..bytes.len().saturating_sub(46) {
                let (header, crc, length) = match &bytes[offset..offset + 4] {
                    b"PK\x03\x04" => (30, 14, 26),
                    b"PK\x01\x02" => (46, 16, 28),
                    _ => continue,
                };
                let name_len = u16::from_le_bytes(
                    bytes[offset + length..offset + length + 2]
                        .try_into()
                        .unwrap(),
                ) as usize;
                if bytes.get(offset + header..offset + header + name_len) == Some(name) {
                    match value {
                        None => bytes[offset + crc] ^= 0x5a,
                        Some(size) => bytes[offset + crc + 8..offset + crc + 12]
                            .copy_from_slice(&size.to_le_bytes()),
                    }
                }
            }
        };
        let mut bad_crc = canonical.clone();
        crc_fields(&mut bad_crc, b"payload.bin", None);
        let mut lying = canonical.clone();
        crc_fields(&mut lying, b"payload.bin", Some(1));
        let limited = PackageReadLimits {
            max_part_uncompressed_bytes: FX307_PAYLOAD_LEN as u64 - 1,
            ..PackageReadLimits::UNBOUNDED
        };
        let cases = [
            ("canonical", canonical.clone(), PackageReadLimits::UNBOUNDED),
            ("bad-crc", bad_crc, PackageReadLimits::UNBOUNDED),
            ("lying-size", lying, PackageReadLimits::UNBOUNDED),
            ("part-limit", canonical.clone(), limited),
        ];
        for (label, bytes, limits) in cases {
            fx307_take_work();
            #[cfg(debug_assertions)]
            assert!(OpcPackage::begin_package_work_observation());
            let retained =
                OpcPackage::from_reader_with_limits(std::io::Cursor::new(&bytes), limits);
            #[cfg(debug_assertions)]
            let retained_work = OpcPackage::end_package_work_observation().unwrap();
            let retained_capture = fx307_take_work();
            #[cfg(debug_assertions)]
            assert!(OpcPackage::begin_package_work_observation());
            let unretained = OpcPackage::from_reader_with_limits_unretained(
                std::io::Cursor::new(&bytes),
                limits,
            );
            #[cfg(debug_assertions)]
            let unretained_work = OpcPackage::end_package_work_observation().unwrap();
            let unretained_capture = fx307_take_work();
            match (&retained, &unretained) {
                (Ok(retained), Ok(unretained)) => {
                    assert!(unretained.same_package_as(retained), "{label}");
                    assert_eq!(unretained.parts, retained.parts, "{label}");
                    assert_eq!(package_bytes(unretained), package_bytes(retained));
                    assert!(unretained.compressed_entries.is_empty(), "{label}");
                    if fx307_retains() {
                        assert_eq!(fx307_rows(retained).len(), 3, "{label}");
                    }
                }
                (Err(retained), Err(unretained)) => {
                    assert_eq!(unretained.to_string(), retained.to_string(), "{label}");
                }
                _ => panic!("{label}: outcomes differ"),
            }
            eprintln!("FX307_UNRETAINED_SEMANTIC_READY {label}");
            assert_eq!(unretained_capture, [0; 7], "{label}: no capture work");
            #[cfg(debug_assertions)]
            {
                let (retained_rows, retained_extent, retained_invalid) = retained_work;
                let (unretained_rows, unretained_extent, unretained_invalid) = unretained_work;
                assert!(!retained_invalid && !unretained_invalid);
                assert_eq!(
                    unretained_rows[..6],
                    retained_rows[..6],
                    "{label}: mandatory work"
                );
                assert_eq!(unretained_extent, retained_extent, "{label}");
                assert_eq!(unretained_rows[6], [0; 4], "{label}");
                assert_eq!(retained_rows[6][0], retained_capture[0], "{label}");
            }
        }
        eprintln!("FX307_UNRETAINED_PASS");
    }

    #[test]
    fn fx307_bounded_scratch_seek_end_and_overwrite() {
        let mut backing = [0_u8; 8];
        let mut scratch = BoundedScratch {
            bytes: &mut backing,
            position: 0,
            end: 0,
            overflowed: false,
        };
        scratch.write_all(b"abcd").unwrap();
        assert_eq!(
            scratch.seek(SeekFrom::End(0)).unwrap(),
            4,
            "End is the high-water mark"
        );
        assert_eq!(scratch.seek(SeekFrom::End(-3)).unwrap(), 1);
        scratch.write_all(b"X").unwrap();
        assert_eq!(scratch.stream_position().unwrap(), 2);
        assert_eq!(
            scratch.seek(SeekFrom::End(0)).unwrap(),
            4,
            "overwrite keeps the end"
        );
        assert!(
            scratch.seek(SeekFrom::End(-5)).is_err(),
            "negative target refused"
        );
        assert!(scratch.seek(SeekFrom::Current(-5)).is_err());
        assert_eq!(
            scratch.stream_position().unwrap(),
            4,
            "refusal keeps position"
        );
        assert!(!scratch.overflowed);
        scratch.seek(SeekFrom::Start(6)).unwrap();
        scratch.write_all(b"yz").unwrap();
        assert!(!scratch.overflowed, "exactly fills the backing");
        assert_eq!(scratch.seek(SeekFrom::End(0)).unwrap(), 8);
        scratch.write_all(b"!").unwrap();
        assert!(scratch.overflowed, "a write past the end is recorded");
        assert_eq!(scratch.seek(SeekFrom::End(0)).unwrap(), 9);
        assert_eq!(&backing, b"aXcd\0\0yz");
    }

    #[test]
    fn overlapping_zip_entries_are_refused_before_decompression() {
        // Positive control: normal adjacent entries + zero-length stored entry open cleanly.
        let mut normal_buf = std::io::Cursor::new(Vec::new());
        {
            let mut zip = zip::ZipWriter::new(&mut normal_buf);
            let stored = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);
            zip.start_file("[Content_Types].xml", stored).unwrap();
            zip.write_all(
                br#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>"#,
            )
            .unwrap();
            zip.start_file("word/empty.txt", stored).unwrap();
            zip.start_file("word/a.txt", stored).unwrap();
            zip.write_all(b"AAAAAAAAAAAAAAAA").unwrap();
            zip.start_file("word/b.txt", stored).unwrap();
            zip.write_all(b"BBBBBBBBBBBBBBBB").unwrap();
            zip.finish().unwrap();
        }
        let normal_bytes = normal_buf.into_inner();
        let pkg = OpcPackage::from_reader(std::io::Cursor::new(&normal_bytes)).unwrap();
        assert_eq!(
            pkg.get_part("/word/a.txt"),
            Some(b"AAAAAAAAAAAAAAAA".as_slice())
        );
        assert_eq!(
            pkg.get_part("/word/b.txt"),
            Some(b"BBBBBBBBBBBBBBBB".as_slice())
        );

        // Craft an overlapping ZIP by pointing word/b.txt's central-directory local header
        // offset at word/a.txt's local header (both entries share the same compressed bytes).
        let mut overlapping = normal_bytes.clone();
        let eocd = overlapping
            .windows(4)
            .rposition(|w| w == [0x50, 0x4b, 0x05, 0x06])
            .expect("EOCD");
        let cd_offset =
            u32::from_le_bytes(overlapping[eocd + 16..eocd + 20].try_into().unwrap()) as usize;
        let mut pos = cd_offset;
        let mut a_local_offset = None;
        let mut b_cd_pos = None;
        while pos + 46 <= eocd && &overlapping[pos..pos + 4] == b"PK\x01\x02" {
            let name_len =
                u16::from_le_bytes(overlapping[pos + 28..pos + 30].try_into().unwrap()) as usize;
            let extra_len =
                u16::from_le_bytes(overlapping[pos + 30..pos + 32].try_into().unwrap()) as usize;
            let comment_len =
                u16::from_le_bytes(overlapping[pos + 32..pos + 34].try_into().unwrap()) as usize;
            let name = &overlapping[pos + 46..pos + 46 + name_len];
            if name == b"word/a.txt" {
                a_local_offset = Some(u32::from_le_bytes(
                    overlapping[pos + 42..pos + 46].try_into().unwrap(),
                ));
            } else if name == b"word/b.txt" {
                b_cd_pos = Some(pos);
            }
            pos += 46 + name_len + extra_len + comment_len;
        }
        let a_off = a_local_offset.expect("word/a.txt CD entry");
        let b_pos = b_cd_pos.expect("word/b.txt CD entry");
        // Point word/b.txt to word/a.txt's local header so their data ranges overlap completely.
        overlapping[b_pos + 42..b_pos + 46].copy_from_slice(&a_off.to_le_bytes());

        let err = OpcPackage::from_reader(std::io::Cursor::new(&overlapping)).unwrap_err();
        let msg = err.to_string();
        assert!(
            msg.contains("overlapping"),
            "expected overlapping entry refusal, got: {msg}"
        );
    }
}
