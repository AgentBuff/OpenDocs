//! Import-time ZIP budgets. Declared sizes are checked before allocation; actual reads are
//! bounded as well, including repeat reads through multiple relationships.
use std::io::{Read, Seek};

use crate::DocxError;

const MAX_ARCHIVE_ENTRIES: usize = 4_096;
const MAX_ARCHIVE_UNCOMPRESSED_BYTES: u64 = 256 * 1024 * 1024;
const MAX_XML_PART_BYTES: u64 = 16 * 1024 * 1024;
const MAX_BINARY_PART_BYTES: u64 = 64 * 1024 * 1024;

#[derive(Clone, Copy)]
struct ImportLimits {
    entries: usize,
    total_bytes: u64,
    xml_bytes: u64,
    binary_bytes: u64,
}

const IMPORT_LIMITS: ImportLimits = ImportLimits {
    entries: MAX_ARCHIVE_ENTRIES,
    total_bytes: MAX_ARCHIVE_UNCOMPRESSED_BYTES,
    xml_bytes: MAX_XML_PART_BYTES,
    binary_bytes: MAX_BINARY_PART_BYTES,
};

impl ImportLimits {
    fn part_bytes(self, name: &str) -> u64 {
        if name.ends_with(".xml") || name.ends_with(".rels") {
            self.xml_bytes
        } else {
            self.binary_bytes
        }
    }
}

pub(crate) struct ImportArchive<R> {
    archive: zip::ZipArchive<R>,
    limits: ImportLimits,
    read_bytes: u64,
}

impl<R: Read + Seek> ImportArchive<R> {
    pub(crate) fn new(reader: R) -> Result<Self, DocxError> {
        Self::with_limits(reader, IMPORT_LIMITS)
    }

    fn with_limits(reader: R, limits: ImportLimits) -> Result<Self, DocxError> {
        let mut archive = zip::ZipArchive::new(reader)?;
        if archive.len() > limits.entries {
            return Err(DocxError::ResourceLimit(format!(
                "ZIP 部件数量超过 {}",
                limits.entries
            )));
        }
        let mut total_bytes = 0u64;
        for index in 0..archive.len() {
            let part = archive.by_index(index)?;
            let name = part.name()?;
            if part.size() > limits.part_bytes(&name) {
                return Err(DocxError::ResourceLimit(format!(
                    "部件 {} 展开大小超过 {} 字节",
                    name,
                    limits.part_bytes(&name)
                )));
            }
            total_bytes = total_bytes.saturating_add(part.size());
            if total_bytes > limits.total_bytes {
                return Err(DocxError::ResourceLimit(format!(
                    "ZIP 累计展开大小超过 {} 字节",
                    limits.total_bytes
                )));
            }
        }
        Ok(Self {
            archive,
            limits,
            read_bytes: 0,
        })
    }

    pub(crate) fn file_names(&self) -> zip::result::ZipResult<Vec<String>> {
        self.archive
            .file_names()
            .map(|name| name.map(|n| n.into_owned()))
            .collect()
    }

    pub(crate) fn read_part(&mut self, name: &str) -> Result<Option<Vec<u8>>, DocxError> {
        self.read_part_with_limit(name, self.limits.part_bytes(name))
    }

    pub(crate) fn read_xml_part(&mut self, name: &str) -> Result<Option<Vec<u8>>, DocxError> {
        self.read_part_with_limit(name, self.limits.xml_bytes)
    }

    fn read_part_with_limit(
        &mut self,
        name: &str,
        part_limit: u64,
    ) -> Result<Option<Vec<u8>>, DocxError> {
        let file = match self.archive.by_name(name) {
            Ok(file) => file,
            Err(zip::result::ZipError::FileNotFound) => return Ok(None),
            Err(error) => return Err(error.into()),
        };
        let bytes = read_bounded(
            file,
            name,
            part_limit,
            self.limits.total_bytes - self.read_bytes,
        )?;
        self.read_bytes += bytes.len() as u64;
        Ok(Some(bytes))
    }
}

fn read_bounded(
    reader: impl Read,
    name: &str,
    part_limit: u64,
    remaining_bytes: u64,
) -> Result<Vec<u8>, DocxError> {
    // Never preallocate from ZIP metadata. One extra byte distinguishes a complete part at
    // the limit from a stream that exceeds it without decompressing the rest of that stream.
    let read_limit = part_limit.min(remaining_bytes);
    let mut bytes = Vec::new();
    reader.take(read_limit + 1).read_to_end(&mut bytes)?;
    if bytes.len() as u64 > read_limit {
        return Err(DocxError::ResourceLimit(format!(
            "部件 {name} 读取超过剩余预算 {read_limit} 字节"
        )));
    }
    Ok(bytes)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{Cursor, Write};
    use zip::write::SimpleFileOptions;

    const TEST_LIMITS: ImportLimits = ImportLimits {
        entries: 3,
        total_bytes: 12,
        xml_bytes: 4,
        binary_bytes: 8,
    };

    fn package(parts: &[(&str, &[u8])]) -> Vec<u8> {
        let mut archive = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (name, bytes) in parts {
            archive
                .start_file(*name, SimpleFileOptions::default())
                .unwrap();
            archive.write_all(bytes).unwrap();
        }
        archive.finish().unwrap().into_inner()
    }

    fn rejected(parts: &[(&str, &[u8])]) {
        assert!(matches!(
            ImportArchive::with_limits(Cursor::new(package(parts)), TEST_LIMITS),
            Err(DocxError::ResourceLimit(_))
        ));
    }

    #[test]
    fn accepts_parts_and_total_at_the_limit() {
        let bytes = package(&[("main.xml", b"1234"), ("media.bin", b"12345678")]);
        let mut archive = ImportArchive::with_limits(Cursor::new(bytes), TEST_LIMITS).unwrap();
        assert_eq!(archive.read_part("main.xml").unwrap().unwrap(), b"1234");
        assert_eq!(
            archive.read_part("media.bin").unwrap().unwrap(),
            b"12345678"
        );
        assert!(archive.read_part("missing.xml").unwrap().is_none());
    }

    #[test]
    fn rejects_too_many_entries() {
        rejected(&[("1", b""), ("2", b""), ("3", b""), ("4", b"")]);
    }

    #[test]
    fn rejects_oversized_xml_and_relationship_parts() {
        rejected(&[("main.xml", b"12345")]);
        rejected(&[("main.xml.rels", b"12345")]);
    }

    #[test]
    fn rejects_oversized_binary_even_if_it_would_not_be_consumed() {
        rejected(&[("unreferenced/media.bin", b"123456789")]);
    }

    #[test]
    fn rejects_cumulative_size_before_reading_parts() {
        rejected(&[("1.xml", b"1234"), ("2.bin", b"12345678"), ("3.xml", b"1")]);
    }

    #[test]
    fn actual_reads_are_limited_independently_of_declared_size() {
        assert!(matches!(
            read_bounded(Cursor::new(b"12345"), "main.xml", 4, 12),
            Err(DocxError::ResourceLimit(_))
        ));
        assert!(matches!(
            read_bounded(Cursor::new(b"1234"), "main.xml", 4, 3),
            Err(DocxError::ResourceLimit(_))
        ));
    }

    #[test]
    fn repeated_reads_consume_the_cumulative_budget() {
        let bytes = package(&[("main.xml", b"1234")]);
        let mut archive = ImportArchive::with_limits(Cursor::new(bytes), TEST_LIMITS).unwrap();
        for _ in 0..3 {
            assert_eq!(archive.read_part("main.xml").unwrap().unwrap(), b"1234");
        }
        assert!(matches!(
            archive.read_part("main.xml"),
            Err(DocxError::ResourceLimit(_))
        ));
    }

    #[test]
    fn xml_reader_enforces_xml_budget_for_nonstandard_part_extension() {
        let bytes = package(&[("sheet.bin", b"12345")]);
        let mut archive = ImportArchive::with_limits(Cursor::new(bytes), TEST_LIMITS).unwrap();
        assert!(matches!(
            archive.read_xml_part("sheet.bin"),
            Err(DocxError::ResourceLimit(_))
        ));
    }

    #[test]
    fn rejects_untrusted_large_size_metadata_without_allocating_it() {
        let mut bytes = package(&[("main.xml", b"1")]);
        let central = bytes
            .windows(4)
            .position(|window| window == b"PK\x01\x02")
            .unwrap();
        // Central-directory uncompressed size: even a tiny file may claim a huge allocation.
        bytes[central + 24..central + 28].copy_from_slice(&(u32::MAX - 1).to_le_bytes());
        assert!(matches!(
            ImportArchive::new(Cursor::new(bytes)),
            Err(DocxError::ResourceLimit(_))
        ));
    }

    #[test]
    fn public_import_rejects_over_budget_package_before_parsing() {
        let parts = (0..=MAX_ARCHIVE_ENTRIES)
            .map(|index| (format!("ignored/{index}.xml"), Vec::new()))
            .collect::<Vec<_>>();
        let refs = parts
            .iter()
            .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
            .collect::<Vec<_>>();
        assert!(matches!(
            crate::parse_docx(&package(&refs), "over-budget"),
            Err(DocxError::ResourceLimit(_))
        ));
    }

    #[test]
    fn public_import_rejects_small_compressed_file_with_oversized_xml() {
        let mut archive = zip::ZipWriter::new(Cursor::new(Vec::new()));
        archive
            .start_file(
                "main.xml",
                SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated),
            )
            .unwrap();
        archive
            .write_all(&vec![b' '; MAX_XML_PART_BYTES as usize + 1])
            .unwrap();
        let bytes = archive.finish().unwrap().into_inner();
        assert!(bytes.len() < 32 * 1024 * 1024);
        assert!(matches!(
            crate::parse_docx(&bytes, "over-budget"),
            Err(DocxError::ResourceLimit(_))
        ));
    }
}
