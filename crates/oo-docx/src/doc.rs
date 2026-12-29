//! 纯 Rust 零外部依赖的旧版 Word `.doc` 识别与原生降级解析器。
//!
//! 真实业务场景里，扩展名为 `.doc` 的文件可能对应以下几种底层格式：
//! 1. **标准 MS-DOC 二进制（OLE2 / CFBF）**：魔数 `D0 CF 11 E0 A1 B1 1A E1`，内部含 `WordDocument` 与 `1Table`/`0Table` 流；
//! 2. **改名伪装的 OOXML `.docx`**：ZIP 魔数 `PK\x03\x04`，直接透传至 `parse_docx_with_assets` 实现无损导入；
//! 3. **RTF 伪装 `.doc`**：以 `{\rtf` 开头（常见于旧版 ERP/OA/简历导出）；
//! 4. **HTML / MHTML / Word 2003 XML 伪装 `.doc`**：以 `<html`、`<!doctype`、`MIME-Version:`、`<?xml` 开头。
//!
//! 服务端优先在安全隔离的 LibreOffice (`soffice`) 沙箱中把 `.doc` 无损转为 `.docx` 后交由
//! `oo_docx::parse_docx_with_assets` 解析完整排版、表格、图片与样式；当宿主环境未安装
//! LibreOffice（或显式启用 `OO_DOC_CONVERTER=native`）时，本模块作为零依赖纯 Rust 引擎兜底，
//! 完整实现 `[MS-CFB]` 容器解包、`[MS-DOC]` FIB / `PlcPcd` 文本片表（UTF-16LE + CP1252）、
//! 表格单元格 (`0x07`) 重建与超链接字段 (`HYPERLINK`) 提取，并通过结构化 `DocxLossReport` 透明上报降级信息。

use std::collections::HashSet;

use oo_schema::{
    BlockData, BlockPresentation, DocumentBlock, DocumentBlockKind, DocumentModel,
    DocumentPageSemantics, DocumentReferences, InlineLink, InlineRun, InlineStyle, ListKind,
    ListPresentation, RichText, TableBlock, TableCell, TableCellStyle, TableColumn, TableRow,
};

use crate::{parse_docx_with_assets, DocxError, DocxImport, DocxLoss, DocxLossReport};

const CFBF_MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
const ZIP_MAGIC: [u8; 4] = [0x50, 0x4B, 0x03, 0x04];
const ENDOFCHAIN: u32 = 0xFFFF_FFFE;
const FREESECT: u32 = 0xFFFF_FFFF;
const FATSECT: u32 = 0xFFFF_FFFD;
const DIFSECT: u32 = 0xFFFF_FFFC;
const MAX_STREAM_BYTES: usize = 64 * 1024 * 1024;
const MAX_CHAIN_STEPS: usize = 262_144;
const MAX_TABLE_ROWS: usize = 2000;
const MAX_TABLE_COLS: usize = 256;

/// `.doc` 文件的真实底层容器格式。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DocContainerKind {
    /// 扩展名为 `.doc` 但实际内容是标准 OOXML `.docx`（ZIP）。
    DocxZip,
    /// 标准 Microsoft Word 97–2003 二进制 OLE2 / CFBF 文档。
    Ole2WordBinary { encrypted: bool, has_macros: bool },
    /// RTF 格式保存为 `.doc`。
    Rtf,
    /// HTML / MHTML 格式保存为 `.doc`。
    Html,
    /// Word 2003 XML（WordprocessingML 2003）保存为 `.doc`。
    WordXml2003,
}

/// 在启动任何转换器之前快速嗅探 `.doc` 字节头与 OLE2 安全元数据（加密/VBA 宏/非 Word 容器）。
pub fn inspect_doc(bytes: &[u8]) -> Result<DocContainerKind, DocxError> {
    if bytes.is_empty() {
        return Err(DocxError::InvalidDoc("文件内容为空".into()));
    }
    if bytes.len() >= 4 && bytes[..4] == ZIP_MAGIC {
        return Ok(DocContainerKind::DocxZip);
    }
    if bytes.len() >= 8 && bytes[..8] == CFBF_MAGIC {
        let cfb = CfbArchive::parse(bytes)?;
        if cfb.has_stream("EncryptedPackage") && !cfb.has_stream("WordDocument") {
            return Err(DocxError::EncryptedDocument);
        }
        let word_stream = cfb.read_stream("WordDocument")?.ok_or_else(|| {
            DocxError::InvalidDoc(
                "OLE2 容器中缺少 WordDocument 流，该文件可能是 .xls/.ppt 或损坏的 .doc".into(),
            )
        })?;
        let fib = parse_fib(&word_stream)?;
        let has_macros = cfb.has_entry_named("Macros") || cfb.has_entry_named("VBA");
        return Ok(DocContainerKind::Ole2WordBinary {
            encrypted: fib.encrypted,
            has_macros,
        });
    }

    let trimmed = trim_leading_bom_and_ws(bytes);
    if trimmed.starts_with(b"{\\rtf") {
        return Ok(DocContainerKind::Rtf);
    }
    let head = ascii_prefix_lower(trimmed, 512);
    if head.starts_with("<?xml")
        && (head.contains("worddocument") || head.contains("progid=\"word.document\""))
    {
        return Ok(DocContainerKind::WordXml2003);
    }
    if head.starts_with("<!doctype html")
        || head.starts_with("<html")
        || head.starts_with("<head")
        || head.starts_with("<body")
        || head.starts_with("<meta")
        || head.starts_with("<div")
        || head.starts_with("<p")
        || head.starts_with("<table")
        || head.contains("mime-version:")
        || head.contains("content-type: multipart/related")
    {
        return Ok(DocContainerKind::Html);
    }

    Err(DocxError::InvalidDoc(
        "无法识别的 .doc 文件头：既不是标准 Word 二进制（OLE2）、OOXML、RTF 也不是 HTML 文档"
            .into(),
    ))
}

/// 纯 Rust 零依赖解析 `.doc`（支持伪装 `.docx`、OLE2 MS-DOC 二进制、RTF 与 HTML/MHTML）。
pub fn parse_doc_native(bytes: &[u8], doc_id: impl Into<String>) -> Result<DocxImport, DocxError> {
    let kind = inspect_doc(bytes)?;
    match kind {
        DocContainerKind::DocxZip => parse_docx_with_assets(bytes, doc_id),
        DocContainerKind::Ole2WordBinary {
            encrypted: true, ..
        } => Err(DocxError::EncryptedDocument),
        DocContainerKind::Ole2WordBinary {
            encrypted: false,
            has_macros,
        } => parse_ole2_word_doc(bytes, has_macros),
        DocContainerKind::Rtf => parse_rtf_doc(bytes),
        DocContainerKind::Html | DocContainerKind::WordXml2003 => parse_html_or_xml_doc(bytes),
    }
}

// ---------------------------------------------------------------------------
// [MS-CFB] Compound File Binary (OLE2) 只读解析器（支持 v3 512B 与 v4 4096B 扇区）
// ---------------------------------------------------------------------------

#[derive(Debug, Clone)]
struct CfbDirEntry {
    name: String,
    obj_type: u8,
    start_sector: u32,
    stream_size: u64,
}

struct CfbArchive<'a> {
    bytes: &'a [u8],
    sector_size: usize,
    mini_sector_size: usize,
    mini_stream_cutoff: u64,
    fat: Vec<u32>,
    mini_fat: Vec<u32>,
    entries: Vec<CfbDirEntry>,
    mini_stream: Vec<u8>,
}

impl<'a> CfbArchive<'a> {
    fn parse(bytes: &'a [u8]) -> Result<Self, DocxError> {
        if bytes.len() < 512 || bytes[..8] != CFBF_MAGIC {
            return Err(DocxError::InvalidDoc("无效的 OLE2/CFBF 文件头".into()));
        }
        let major_version = read_u16(bytes, 26)?;
        let byte_order = read_u16(bytes, 28)?;
        if byte_order != 0xFFFE {
            return Err(DocxError::InvalidDoc(format!(
                "不支持的 OLE2 字节序标记：0x{byte_order:04X}"
            )));
        }
        let sector_shift = read_u16(bytes, 30)?;
        if sector_shift != 9 && sector_shift != 12 {
            return Err(DocxError::InvalidDoc(format!(
                "无效的 OLE2 扇区位宽：{sector_shift}"
            )));
        }
        let sector_size = 1usize << sector_shift;
        if bytes.len() < sector_size {
            return Err(DocxError::InvalidDoc(
                "OLE2 文件长度不足一个完整扇区".into(),
            ));
        }
        let mini_sector_shift = read_u16(bytes, 32)?;
        if !(3..=12).contains(&mini_sector_shift) {
            return Err(DocxError::InvalidDoc(format!(
                "无效的 OLE2 Mini 扇区位宽：{mini_sector_shift}"
            )));
        }
        let mini_sector_size = 1usize << mini_sector_shift;
        let num_fat_sectors = read_u32(bytes, 44)? as usize;
        let first_dir_sector = read_u32(bytes, 48)?;
        let mini_stream_cutoff = read_u32(bytes, 56)? as u64;
        let first_mini_fat_sector = read_u32(bytes, 60)?;
        let num_mini_fat_sectors = read_u32(bytes, 64)? as usize;
        let first_difat_sector = read_u32(bytes, 68)?;
        let num_difat_sectors = read_u32(bytes, 72)? as usize;

        // 1. 收集所有 FAT 扇区编号（头部内联 109 项 + 外部 DIFAT 链）
        let mut fat_sector_ids = Vec::with_capacity(num_fat_sectors.min(4096));
        for i in 0..109 {
            let sid = read_u32(bytes, 76 + i * 4)?;
            if sid != FREESECT && sid != ENDOFCHAIN {
                fat_sector_ids.push(sid);
            }
        }
        let entries_per_sector = sector_size / 4;
        let mut difat_sid = first_difat_sector;
        let mut visited_difat = HashSet::new();
        for _ in 0..num_difat_sectors.min(MAX_CHAIN_STEPS) {
            if difat_sid == ENDOFCHAIN || difat_sid == FREESECT {
                break;
            }
            if !visited_difat.insert(difat_sid) {
                return Err(DocxError::InvalidDoc("OLE2 DIFAT 链表存在循环引用".into()));
            }
            let sec = sector_slice(bytes, sector_size, difat_sid)?;
            for i in 0..entries_per_sector.saturating_sub(1) {
                let sid = read_u32(sec, i * 4)?;
                if sid != FREESECT && sid != ENDOFCHAIN {
                    fat_sector_ids.push(sid);
                }
            }
            difat_sid = read_u32(sec, (entries_per_sector - 1) * 4)?;
        }
        if num_fat_sectors > 0 && fat_sector_ids.len() > num_fat_sectors {
            fat_sector_ids.truncate(num_fat_sectors);
        }

        // 2. 重建 FAT 扇区分配表
        let mut fat = Vec::with_capacity(fat_sector_ids.len().saturating_mul(entries_per_sector));
        for sid in fat_sector_ids {
            let sec = sector_slice(bytes, sector_size, sid)?;
            for i in 0..entries_per_sector {
                fat.push(read_u32(sec, i * 4)?);
            }
        }

        // 3. 重建目录表（Directory Stream）
        let dir_bytes = read_fat_chain(bytes, sector_size, &fat, first_dir_sector, None)?;
        let mut entries = Vec::with_capacity(dir_bytes.len() / 128);
        for chunk in dir_bytes.chunks_exact(128) {
            let obj_type = chunk[66];
            if obj_type == 0 {
                continue;
            }
            let raw_name_len = (read_u16(chunk, 64)? as usize).min(64);
            let mut u16s = Vec::with_capacity(raw_name_len / 2);
            for pair in chunk[..raw_name_len].chunks_exact(2) {
                let code = u16::from_le_bytes([pair[0], pair[1]]);
                if code == 0 {
                    break;
                }
                u16s.push(code);
            }
            let name = String::from_utf16_lossy(&u16s);
            let start_sector = read_u32(chunk, 116)?;
            let raw_size = read_u64(chunk, 120)?;
            let stream_size = if major_version == 3 {
                raw_size & 0xFFFF_FFFF
            } else {
                raw_size
            };
            entries.push(CfbDirEntry {
                name,
                obj_type,
                start_sector,
                stream_size,
            });
        }

        // 4. 重建 MiniFAT 与 Root MiniStream
        let mut mini_fat = Vec::new();
        if num_mini_fat_sectors > 0
            && first_mini_fat_sector != ENDOFCHAIN
            && first_mini_fat_sector != FREESECT
        {
            let mf_bytes = read_fat_chain(
                bytes,
                sector_size,
                &fat,
                first_mini_fat_sector,
                Some(num_mini_fat_sectors.saturating_mul(sector_size)),
            )?;
            mini_fat.reserve(mf_bytes.len() / 4);
            for chunk in mf_bytes.chunks_exact(4) {
                mini_fat.push(u32::from_le_bytes([chunk[0], chunk[1], chunk[2], chunk[3]]));
            }
        }
        let mini_stream = if let Some(root) = entries.iter().find(|entry| entry.obj_type == 5) {
            if root.start_sector != ENDOFCHAIN
                && root.start_sector != FREESECT
                && root.stream_size > 0
            {
                read_fat_chain(
                    bytes,
                    sector_size,
                    &fat,
                    root.start_sector,
                    Some((root.stream_size as usize).min(MAX_STREAM_BYTES)),
                )?
            } else {
                Vec::new()
            }
        } else {
            Vec::new()
        };

        Ok(Self {
            bytes,
            sector_size,
            mini_sector_size,
            mini_stream_cutoff,
            fat,
            mini_fat,
            entries,
            mini_stream,
        })
    }

    fn has_stream(&self, name: &str) -> bool {
        self.entries
            .iter()
            .any(|entry| entry.obj_type == 2 && entry.name.eq_ignore_ascii_case(name))
    }

    fn has_entry_named(&self, name: &str) -> bool {
        self.entries
            .iter()
            .any(|entry| entry.name.eq_ignore_ascii_case(name))
    }

    fn read_stream(&self, name: &str) -> Result<Option<Vec<u8>>, DocxError> {
        let Some(entry) = self
            .entries
            .iter()
            .find(|entry| entry.obj_type == 2 && entry.name.eq_ignore_ascii_case(name))
        else {
            return Ok(None);
        };
        if entry.stream_size == 0 {
            return Ok(Some(Vec::new()));
        }
        if entry.stream_size as usize > MAX_STREAM_BYTES {
            return Err(DocxError::ResourceLimit(format!(
                "OLE2 流 {name} 超过 {} MB 上限",
                MAX_STREAM_BYTES / 1024 / 1024
            )));
        }
        let expected_len = entry.stream_size as usize;
        if entry.stream_size < self.mini_stream_cutoff && !self.mini_stream.is_empty() {
            let data = read_mini_fat_chain(
                &self.mini_stream,
                self.mini_sector_size,
                &self.mini_fat,
                entry.start_sector,
                expected_len,
            )?;
            Ok(Some(data))
        } else {
            let data = read_fat_chain(
                self.bytes,
                self.sector_size,
                &self.fat,
                entry.start_sector,
                Some(expected_len),
            )?;
            Ok(Some(data))
        }
    }
}

fn sector_slice(bytes: &[u8], sector_size: usize, sector_id: u32) -> Result<&[u8], DocxError> {
    if matches!(sector_id, ENDOFCHAIN | FREESECT | FATSECT | DIFSECT) {
        return Err(DocxError::InvalidDoc(format!(
            "非法 OLE2 扇区号：0x{sector_id:08X}"
        )));
    }
    let start = (sector_id as usize)
        .checked_add(1)
        .and_then(|s| s.checked_mul(sector_size))
        .ok_or_else(|| DocxError::InvalidDoc("OLE2 扇区偏移溢出".into()))?;
    let end = start
        .checked_add(sector_size)
        .ok_or_else(|| DocxError::InvalidDoc("OLE2 扇区范围溢出".into()))?;
    bytes
        .get(start..end)
        .ok_or_else(|| DocxError::InvalidDoc("OLE2 扇区超出文件末尾（文件可能被截断）".into()))
}

fn read_fat_chain(
    bytes: &[u8],
    sector_size: usize,
    fat: &[u32],
    start_sector: u32,
    max_bytes: Option<usize>,
) -> Result<Vec<u8>, DocxError> {
    let cap = max_bytes.unwrap_or(sector_size * 4).min(MAX_STREAM_BYTES);
    let mut out = Vec::with_capacity(cap);
    let mut current = start_sector;
    let mut visited = HashSet::new();
    let max_steps = fat.len().clamp(1, MAX_CHAIN_STEPS);

    for _ in 0..max_steps {
        if current == ENDOFCHAIN || current == FREESECT {
            break;
        }
        if !visited.insert(current) {
            return Err(DocxError::InvalidDoc("OLE2 FAT 扇区链存在循环".into()));
        }
        let sec = sector_slice(bytes, sector_size, current)?;
        out.extend_from_slice(sec);
        if let Some(limit) = max_bytes {
            if out.len() >= limit {
                out.truncate(limit);
                return Ok(out);
            }
        }
        if out.len() > MAX_STREAM_BYTES {
            return Err(DocxError::ResourceLimit("OLE2 扇区链超过大小上限".into()));
        }
        current = *fat.get(current as usize).unwrap_or(&ENDOFCHAIN);
    }
    if let Some(limit) = max_bytes {
        out.truncate(limit);
    }
    Ok(out)
}

fn read_mini_fat_chain(
    mini_stream: &[u8],
    mini_sector_size: usize,
    mini_fat: &[u32],
    start_sector: u32,
    expected_len: usize,
) -> Result<Vec<u8>, DocxError> {
    let mut out = Vec::with_capacity(expected_len.min(MAX_STREAM_BYTES));
    let mut current = start_sector;
    let mut visited = HashSet::new();
    let max_steps = mini_fat.len().clamp(1, MAX_CHAIN_STEPS);

    for _ in 0..max_steps {
        if current == ENDOFCHAIN || current == FREESECT || out.len() >= expected_len {
            break;
        }
        if !visited.insert(current) {
            return Err(DocxError::InvalidDoc("OLE2 MiniFAT 扇区链存在循环".into()));
        }
        let start = (current as usize)
            .checked_mul(mini_sector_size)
            .ok_or_else(|| DocxError::InvalidDoc("OLE2 Mini 扇区偏移溢出".into()))?;
        let end = start
            .saturating_add(mini_sector_size)
            .min(mini_stream.len());
        if start >= mini_stream.len() {
            break;
        }
        out.extend_from_slice(&mini_stream[start..end]);
        current = *mini_fat.get(current as usize).unwrap_or(&ENDOFCHAIN);
    }
    out.truncate(expected_len);
    Ok(out)
}

// ---------------------------------------------------------------------------
// [MS-DOC] FIB 与 PlcPcd Piece Table 解析
// ---------------------------------------------------------------------------

#[derive(Debug, Clone, Copy)]
struct WordFib {
    encrypted: bool,
    table_stream_name: &'static str,
    fc_min: u32,
    fc_mac: u32,
    ccp_text: u32,
    fc_clx: u32,
    lcb_clx: u32,
}

fn parse_fib(word_stream: &[u8]) -> Result<WordFib, DocxError> {
    if word_stream.len() < 32 {
        return Err(DocxError::InvalidDoc(
            "WordDocument 流长度不足以包含 FIB 头部".into(),
        ));
    }
    let w_ident = read_u16(word_stream, 0)?;
    if w_ident != 0xA5EC && w_ident != 0xA5DC {
        return Err(DocxError::InvalidDoc(format!(
            "无效的 Word FIB 签名：0x{w_ident:04X}（预期 0xA5EC）"
        )));
    }
    let flags = read_u16(word_stream, 10)?;
    let encrypted = (flags & 0x0100) != 0;
    let table_stream_name = if (flags & 0x0200) != 0 {
        "1Table"
    } else {
        "0Table"
    };
    let fc_min = read_u32(word_stream, 0x18)?;
    let fc_mac = read_u32(word_stream, 0x1C)?;

    let mut ccp_text = 0u32;
    let mut fc_clx = 0u32;
    let mut lcb_clx = 0u32;

    if w_ident == 0xA5EC && word_stream.len() >= 34 {
        let mut offset = 32usize;
        let csw = read_u16(word_stream, offset)? as usize;
        offset = offset
            .saturating_add(2)
            .saturating_add(csw.saturating_mul(2));
        if offset + 2 <= word_stream.len() {
            let cslw = read_u16(word_stream, offset)? as usize;
            let fib_rg_lw_start = offset + 2;
            if cslw > 3 && fib_rg_lw_start + 16 <= word_stream.len() {
                ccp_text = read_u32(word_stream, fib_rg_lw_start + 12)?;
            }
            offset = fib_rg_lw_start.saturating_add(cslw.saturating_mul(4));
            if offset + 2 <= word_stream.len() {
                let cb_rg_fc_lcb = read_u16(word_stream, offset)? as usize;
                let fib_rg_fc_lcb_start = offset + 2;
                // [MS-DOC] FibRgFcLcb97 中索引 33 为 fcClx / lcbClx（标准偏移 0x01A2 / 0x01A6）
                let clx_off = fib_rg_fc_lcb_start + 33 * 8;
                if cb_rg_fc_lcb > 33 && clx_off + 8 <= word_stream.len() {
                    fc_clx = read_u32(word_stream, clx_off)?;
                    lcb_clx = read_u32(word_stream, clx_off + 4)?;
                }
            }
        }
    }

    Ok(WordFib {
        encrypted,
        table_stream_name,
        fc_min,
        fc_mac,
        ccp_text,
        fc_clx,
        lcb_clx,
    })
}

fn parse_ole2_word_doc(bytes: &[u8], has_macros: bool) -> Result<DocxImport, DocxError> {
    let cfb = CfbArchive::parse(bytes)?;
    let word_stream = cfb
        .read_stream("WordDocument")?
        .ok_or_else(|| DocxError::InvalidDoc("缺少 WordDocument 流".into()))?;
    let fib = parse_fib(&word_stream)?;
    if fib.encrypted {
        return Err(DocxError::EncryptedDocument);
    }

    let raw_text = extract_word_text(&cfb, &word_stream, fib)?;
    let model = build_document_from_ms_doc_text(&raw_text)?;

    let mut unsupported = vec![DocxLoss {
        capability: "docBinaryFallback",
        count: model.blocks.len(),
        detail: "当前环境使用纯 Rust MS-DOC 引擎导入旧版 .doc，已提取正文、表格与超链接；如需完整保留图片与复杂排版，请配置 LibreOffice (soffice)".into(),
    }];
    if has_macros {
        unsupported.push(DocxLoss {
            capability: "docMacros",
            count: 1,
            detail: "原 .doc 文档包含 VBA 宏代码，导入时已安全剥离".into(),
        });
    }

    Ok(DocxImport {
        document: model,
        assets: Vec::new(),
        loss_report: DocxLossReport { unsupported },
    })
}

fn extract_word_text(
    cfb: &CfbArchive<'_>,
    word_stream: &[u8],
    fib: WordFib,
) -> Result<String, DocxError> {
    // 优先通过 Table Stream 中的 Clx / PlcPcd 文本片表精确还原（完整支持 UTF-16LE 中文与编辑历史片段）
    if fib.lcb_clx > 0 {
        if let Some(table_stream) = cfb.read_stream(fib.table_stream_name)? {
            let start = fib.fc_clx as usize;
            let end = start.saturating_add(fib.lcb_clx as usize);
            if end <= table_stream.len() {
                if let Some(text) =
                    decode_clx_piece_table(word_stream, &table_stream[start..end], fib.ccp_text)
                {
                    return Ok(text);
                }
            }
        }
    }

    // 兜底：早期 Word 95 / 无复杂片表文档，读取 fcMin..fcMac 连续区间
    let start = fib.fc_min as usize;
    let end = (fib.fc_mac as usize).min(word_stream.len());
    if start < end {
        return Ok(decode_cp1252(&word_stream[start..end]));
    }
    Ok(String::new())
}

fn decode_clx_piece_table(word_stream: &[u8], clx: &[u8], ccp_text: u32) -> Option<String> {
    let mut pos = 0usize;
    while pos < clx.len() {
        let clxt = clx[pos];
        if clxt == 0x01 {
            // Prc: clxt(1) + cbGrpprl(2) + grpprl(cbGrpprl)
            if pos + 3 > clx.len() {
                return None;
            }
            let cb_grpprl = u16::from_le_bytes([clx[pos + 1], clx[pos + 2]]) as usize;
            pos = pos.checked_add(3)?.checked_add(cb_grpprl)?;
            continue;
        }
        if clxt == 0x02 {
            // Pcdt: clxt(1) + lcb(4) + PlcPcd(lcb)
            if pos + 5 > clx.len() {
                return None;
            }
            let lcb = u32::from_le_bytes([clx[pos + 1], clx[pos + 2], clx[pos + 3], clx[pos + 4]])
                as usize;
            let plc = clx.get(pos + 5..pos + 5 + lcb)?;
            if lcb < 16 || !(lcb - 4).is_multiple_of(12) {
                return None;
            }
            let n = (lcb - 4) / 12;
            let pcd_table_offset = (n + 1) * 4;
            let limit_cp = if ccp_text > 0 { ccp_text } else { u32::MAX };
            let mut out = String::new();

            for i in 0..n {
                let cp_start = read_u32(plc, i * 4).ok()?;
                let cp_end = read_u32(plc, (i + 1) * 4).ok()?;
                if cp_start >= limit_cp {
                    break;
                }
                let effective_end = cp_end.min(limit_cp);
                if effective_end <= cp_start {
                    continue;
                }
                let char_count = (effective_end - cp_start) as usize;
                let fc_raw = read_u32(plc, pcd_table_offset + i * 8 + 2).ok()?;
                let compressed = (fc_raw & 0x4000_0000) != 0;
                let fc = (fc_raw & 0x3FFF_FFFF) as usize;

                if compressed {
                    let byte_start = fc / 2;
                    let byte_end = byte_start.saturating_add(char_count).min(word_stream.len());
                    if byte_start < byte_end {
                        out.push_str(&decode_cp1252(&word_stream[byte_start..byte_end]));
                    }
                } else {
                    let byte_start = fc;
                    let byte_end = byte_start
                        .saturating_add(char_count.saturating_mul(2))
                        .min(word_stream.len());
                    if byte_start < byte_end {
                        let slice = &word_stream[byte_start..byte_end];
                        let units = slice
                            .chunks_exact(2)
                            .map(|pair| u16::from_le_bytes([pair[0], pair[1]]));
                        for decoded in char::decode_utf16(units) {
                            out.push(decoded.unwrap_or(char::REPLACEMENT_CHARACTER));
                        }
                    }
                }
            }
            return Some(out);
        }
        return None;
    }
    None
}

// ---------------------------------------------------------------------------
// MS-DOC 文本与控制符 -> Canonical DocumentModel（段落 / 表格 / 超链接字段）
// ---------------------------------------------------------------------------

#[derive(Debug, Clone)]
struct StyledSegment {
    text: String,
    style: InlineStyle,
}

fn build_document_from_ms_doc_text(raw: &str) -> Result<DocumentModel, DocxError> {
    // 1. 先解析 Word Field（\x13 指令 \x14 显示文本 \x15），提取 HYPERLINK 并剥离隐藏域指令
    let segments = parse_ms_doc_fields(raw);

    // 2. 按 \r（段落结束）与 \x07（表格单元格/行结束）切分为事件流
    enum LineItem {
        Paragraph(Vec<StyledSegment>),
        TableCell(Vec<StyledSegment>),
        TableRowEnd,
    }

    let mut items = Vec::new();
    let mut current: Vec<StyledSegment> = Vec::new();
    let mut seen_cell_in_row = false;

    for seg in segments {
        let mut buf = String::new();
        for ch in seg.text.chars() {
            match ch {
                '\x07' => {
                    if !buf.is_empty() {
                        push_styled(&mut current, std::mem::take(&mut buf), &seg.style);
                    }
                    if seen_cell_in_row && current.is_empty() {
                        items.push(LineItem::TableRowEnd);
                        seen_cell_in_row = false;
                    } else {
                        items.push(LineItem::TableCell(std::mem::take(&mut current)));
                        seen_cell_in_row = true;
                    }
                }
                '\r' | '\x0C' => {
                    if !buf.is_empty() {
                        push_styled(&mut current, std::mem::take(&mut buf), &seg.style);
                    }
                    if seen_cell_in_row {
                        if !current.is_empty() {
                            items.push(LineItem::TableCell(std::mem::take(&mut current)));
                        }
                        items.push(LineItem::TableRowEnd);
                        seen_cell_in_row = false;
                    } else {
                        items.push(LineItem::Paragraph(std::mem::take(&mut current)));
                    }
                }
                '\x0B' => buf.push('\n'),
                '\t' => buf.push('\t'),
                // 过滤不可见的对象锚点/批注/脚注标记控制字符
                '\x00'..='\x1F' => {}
                other => buf.push(other),
            }
        }
        if !buf.is_empty() {
            push_styled(&mut current, buf, &seg.style);
        }
    }
    if !current.is_empty() {
        if seen_cell_in_row {
            items.push(LineItem::TableCell(current));
            items.push(LineItem::TableRowEnd);
        } else {
            items.push(LineItem::Paragraph(current));
        }
    } else if seen_cell_in_row {
        items.push(LineItem::TableRowEnd);
    }

    // 3. 聚合连续表格行并构造 canonical DocumentBlock 列表
    let mut blocks = Vec::new();
    let mut root = Vec::new();
    let mut seq = 0usize;
    let mut pending_table: Vec<Vec<RichText>> = Vec::new();
    let mut pending_row: Vec<RichText> = Vec::new();

    let flush_table = |pending_table: &mut Vec<Vec<RichText>>,
                       blocks: &mut Vec<DocumentBlock>,
                       root: &mut Vec<String>,
                       seq: &mut usize| {
        if pending_table.is_empty() {
            return;
        }
        let rows = std::mem::take(pending_table);
        if let Some(table_block) = make_table_block(rows, seq) {
            root.push(table_block.id.clone());
            blocks.push(table_block);
        }
    };

    for item in items {
        match item {
            LineItem::TableCell(segs) => {
                pending_row.push(rich_text_from_segments(segs));
            }
            LineItem::TableRowEnd => {
                if !pending_row.is_empty() && pending_table.len() < MAX_TABLE_ROWS {
                    pending_table.push(std::mem::take(&mut pending_row));
                } else {
                    pending_row.clear();
                }
            }
            LineItem::Paragraph(segs) => {
                if !pending_row.is_empty() && pending_table.len() < MAX_TABLE_ROWS {
                    pending_table.push(std::mem::take(&mut pending_row));
                }
                flush_table(&mut pending_table, &mut blocks, &mut root, &mut seq);
                let rt = rich_text_from_segments(segs);
                // 跳过尾部多余空行，保留正文内有意换行
                seq += 1;
                let id = format!("block-{seq}");
                root.push(id.clone());
                blocks.push(DocumentBlock {
                    id,
                    kind: DocumentBlockKind::Paragraph,
                    presentation: BlockPresentation::default(),
                    content: Some(rt),
                    children: Vec::new(),
                    data: BlockData::None,
                });
            }
        }
    }
    if !pending_row.is_empty() && pending_table.len() < MAX_TABLE_ROWS {
        pending_table.push(pending_row);
    }
    flush_table(&mut pending_table, &mut blocks, &mut root, &mut seq);

    // 去除末尾因文档结束符产生的多余空段，同时保证至少保留一个段落
    while blocks.len() > 1 {
        let trailing_empty = blocks.last().is_some_and(|block| {
            block.kind == DocumentBlockKind::Paragraph
                && block
                    .content
                    .as_ref()
                    .is_some_and(|rt| rt.text.trim().is_empty())
        });
        if trailing_empty {
            blocks.pop();
            root.pop();
        } else {
            break;
        }
    }

    finalize_document(root, blocks)
}

fn parse_ms_doc_fields(raw: &str) -> Vec<StyledSegment> {
    struct FieldFrame {
        in_result: bool,
        instruction: String,
    }
    let mut stack: Vec<FieldFrame> = Vec::new();
    let mut out: Vec<StyledSegment> = Vec::new();
    let mut buf = String::new();

    let active_style = |stack: &[FieldFrame]| -> InlineStyle {
        for frame in stack.iter().rev() {
            if frame.in_result {
                if let Some(url) = extract_hyperlink_url(&frame.instruction) {
                    let link = InlineLink::External { url };
                    if link.validate().is_ok() {
                        return InlineStyle {
                            link: Some(link),
                            ..InlineStyle::default()
                        };
                    }
                }
            }
        }
        InlineStyle::default()
    };

    for ch in raw.chars() {
        match ch {
            '\x13' => {
                if !buf.is_empty() {
                    let style = active_style(&stack);
                    push_styled(&mut out, std::mem::take(&mut buf), &style);
                }
                stack.push(FieldFrame {
                    in_result: false,
                    instruction: String::new(),
                });
            }
            '\x14' => {
                if let Some(top) = stack.last_mut() {
                    top.in_result = true;
                }
            }
            '\x15' => {
                if !buf.is_empty() {
                    let style = active_style(&stack);
                    push_styled(&mut out, std::mem::take(&mut buf), &style);
                }
                stack.pop();
            }
            other => {
                if let Some(top) = stack.last_mut() {
                    if !top.in_result {
                        if top.instruction.len() < 4096 {
                            top.instruction.push(other);
                        }
                        continue;
                    }
                }
                buf.push(other);
            }
        }
    }
    if !buf.is_empty() {
        let style = active_style(&stack);
        push_styled(&mut out, buf, &style);
    }
    out
}

fn extract_hyperlink_url(instruction: &str) -> Option<String> {
    let trimmed = instruction.trim();
    let upper = trimmed.to_ascii_uppercase();
    let pos = upper.find("HYPERLINK")?;
    let rest = trimmed[pos + "HYPERLINK".len()..].trim();
    if let Some(after_quote) = rest.strip_prefix('"') {
        let end = after_quote.find('"')?;
        let candidate = after_quote[..end].trim();
        if !candidate.is_empty() {
            return Some(candidate.to_string());
        }
    } else {
        let candidate = rest.split_whitespace().next()?;
        if !candidate.is_empty() {
            return Some(candidate.to_string());
        }
    }
    None
}

// ---------------------------------------------------------------------------
// RTF 伪装 `.doc` 纯 Rust 解析器
// ---------------------------------------------------------------------------

fn parse_rtf_doc(bytes: &[u8]) -> Result<DocxImport, DocxError> {
    #[derive(Clone)]
    struct RtfState {
        style: InlineStyle,
        uc: usize,
        skip_group: bool,
    }

    let mut stack = vec![RtfState {
        style: InlineStyle::default(),
        uc: 1,
        skip_group: false,
    }];
    let mut paragraphs: Vec<Vec<StyledSegment>> = Vec::new();
    let mut current: Vec<StyledSegment> = Vec::new();
    let mut i = 0usize;
    let mut skip_chars = 0usize;
    let mut after_group_open = false;

    while i < bytes.len() {
        let b = bytes[i];
        match b {
            b'{' => {
                let top = stack.last().cloned().unwrap_or(RtfState {
                    style: InlineStyle::default(),
                    uc: 1,
                    skip_group: false,
                });
                stack.push(top);
                after_group_open = true;
                i += 1;
            }
            b'}' => {
                if stack.len() > 1 {
                    stack.pop();
                }
                after_group_open = false;
                i += 1;
            }
            b'\r' | b'\n' => {
                i += 1;
            }
            b'\\' => {
                i += 1;
                if i >= bytes.len() {
                    break;
                }
                let next = bytes[i];
                let state = stack.last_mut().expect("stack non-empty");
                if next == b'*' {
                    if after_group_open {
                        state.skip_group = true;
                    }
                    after_group_open = false;
                    i += 1;
                    continue;
                }
                after_group_open = false;
                match next {
                    b'\\' | b'{' | b'}' => {
                        if !state.skip_group {
                            if skip_chars > 0 {
                                skip_chars -= 1;
                            } else {
                                push_styled(&mut current, (next as char).to_string(), &state.style);
                            }
                        }
                        i += 1;
                    }
                    b'\'' => {
                        if i + 2 < bytes.len() {
                            if let (Some(hi), Some(lo)) =
                                (hex_val(bytes[i + 1]), hex_val(bytes[i + 2]))
                            {
                                let code = (hi << 4) | lo;
                                if !state.skip_group {
                                    if skip_chars > 0 {
                                        skip_chars -= 1;
                                    } else {
                                        push_styled(
                                            &mut current,
                                            cp1252_char(code).to_string(),
                                            &state.style,
                                        );
                                    }
                                }
                                i += 3;
                                continue;
                            }
                        }
                        i += 1;
                    }
                    b'~' => {
                        if !state.skip_group {
                            push_styled(&mut current, "\u{00A0}".into(), &state.style);
                        }
                        i += 1;
                    }
                    b'_' => {
                        if !state.skip_group {
                            push_styled(&mut current, "-".into(), &state.style);
                        }
                        i += 1;
                    }
                    c if c.is_ascii_alphabetic() => {
                        let word_start = i;
                        while i < bytes.len() && bytes[i].is_ascii_alphabetic() {
                            i += 1;
                        }
                        let word = std::str::from_utf8(&bytes[word_start..i]).unwrap_or("");
                        let mut param: Option<i32> = None;
                        if i < bytes.len() && (bytes[i] == b'-' || bytes[i].is_ascii_digit()) {
                            let p_start = i;
                            if bytes[i] == b'-' {
                                i += 1;
                            }
                            while i < bytes.len() && bytes[i].is_ascii_digit() {
                                i += 1;
                            }
                            param = std::str::from_utf8(&bytes[p_start..i])
                                .ok()
                                .and_then(|s| s.parse::<i32>().ok());
                        }
                        if i < bytes.len() && bytes[i] == b' ' {
                            i += 1;
                        }

                        if matches!(
                            word,
                            "fonttbl"
                                | "colortbl"
                                | "stylesheet"
                                | "info"
                                | "pict"
                                | "object"
                                | "header"
                                | "footer"
                                | "headerl"
                                | "headerr"
                                | "headerf"
                                | "footerl"
                                | "footerr"
                                | "footerf"
                                | "listtable"
                                | "listoverridetable"
                                | "revtbl"
                                | "rsidtbl"
                                | "generator"
                        ) {
                            state.skip_group = true;
                            continue;
                        }
                        if state.skip_group {
                            continue;
                        }

                        match word {
                            "par" => {
                                paragraphs.push(std::mem::take(&mut current));
                                skip_chars = 0;
                            }
                            "line" => push_styled(&mut current, "\n".into(), &state.style),
                            "tab" => push_styled(&mut current, "\t".into(), &state.style),
                            "b" => state.style.bold = param != Some(0),
                            "i" => state.style.italic = param != Some(0),
                            "ul" => state.style.underline = param != Some(0),
                            "ulnone" => state.style.underline = false,
                            "strike" => state.style.strikethrough = param != Some(0),
                            "plain" => state.style = InlineStyle::default(),
                            "uc" => {
                                if let Some(n) = param {
                                    state.uc = n.clamp(0, 8) as usize;
                                }
                            }
                            "u" => {
                                if let Some(n) = param {
                                    let code_u16 =
                                        if n < 0 { (n + 65536) as u16 } else { n as u16 };
                                    if let Some(ch) = char::from_u32(code_u16 as u32) {
                                        push_styled(&mut current, ch.to_string(), &state.style);
                                    }
                                    skip_chars = state.uc;
                                }
                            }
                            _ => {}
                        }
                    }
                    _ => {
                        i += 1;
                    }
                }
            }
            other => {
                after_group_open = false;
                let state = stack.last().expect("stack non-empty");
                if !state.skip_group {
                    if skip_chars > 0 {
                        skip_chars -= 1;
                    } else {
                        push_styled(&mut current, cp1252_char(other).to_string(), &state.style);
                    }
                }
                i += 1;
            }
        }
    }
    if !current.is_empty() {
        paragraphs.push(current);
    }

    let mut root = Vec::new();
    let mut blocks = Vec::new();
    for (idx, segs) in paragraphs.into_iter().enumerate() {
        let id = format!("block-{}", idx + 1);
        root.push(id.clone());
        blocks.push(DocumentBlock {
            id,
            kind: DocumentBlockKind::Paragraph,
            presentation: BlockPresentation::default(),
            content: Some(rich_text_from_segments(segs)),
            children: Vec::new(),
            data: BlockData::None,
        });
    }
    let model = finalize_document(root, blocks)?;
    Ok(DocxImport {
        document: model,
        assets: Vec::new(),
        loss_report: DocxLossReport {
            unsupported: vec![DocxLoss {
                capability: "docRtfFallback",
                count: 1,
                detail: "该 .doc 文件实际为 RTF 格式，已通过纯 Rust 引擎提取正文与基础行内样式"
                    .into(),
            }],
        },
    })
}

// ---------------------------------------------------------------------------
// HTML / MHTML / Word 2003 XML 伪装 `.doc` 纯 Rust 解析器
// ---------------------------------------------------------------------------

fn parse_html_or_xml_doc(bytes: &[u8]) -> Result<DocxImport, DocxError> {
    let raw_str = String::from_utf8_lossy(trim_leading_bom_and_ws(bytes)).into_owned();
    let html = unwrap_mhtml_if_needed(&raw_str);
    let cleaned = strip_tag_blocks(&html, "script");
    let cleaned = strip_tag_blocks(&cleaned, "style");
    let cleaned = strip_tag_blocks(&cleaned, "head");

    let mut root = Vec::new();
    let mut blocks = Vec::new();
    let mut seq = 0usize;

    // 简单稳健的块级扫描：支持 h1..h6、li、table/tr/td、p/div/w:p
    let mut cursor = 0usize;
    let lower = cleaned.to_ascii_lowercase();
    let mut table_rows: Vec<Vec<RichText>> = Vec::new();
    let mut current_row: Vec<RichText> = Vec::new();
    let mut in_table = false;

    while cursor < cleaned.len() {
        let Some(lt_rel) = cleaned[cursor..].find('<') else {
            let tail = decode_html_entities(&cleaned[cursor..]);
            if !tail.trim().is_empty() {
                push_plain_block(
                    &mut root,
                    &mut blocks,
                    &mut seq,
                    DocumentBlockKind::Paragraph,
                    None,
                    tail.trim(),
                );
            }
            break;
        };
        let tag_start = cursor + lt_rel;
        let Some(gt_rel) = cleaned[tag_start..].find('>') else {
            break;
        };
        let tag_end = tag_start + gt_rel + 1;
        let tag_inner = lower[tag_start + 1..tag_end - 1].trim();
        let tag_name = tag_inner
            .trim_start_matches('/')
            .split(|c: char| c.is_ascii_whitespace() || c == '/')
            .next()
            .unwrap_or("");
        let is_closing = tag_inner.starts_with('/');

        if tag_name == "table" && !is_closing {
            in_table = true;
            table_rows.clear();
            current_row.clear();
            cursor = tag_end;
            continue;
        }
        if tag_name == "table" && is_closing {
            if !current_row.is_empty() && table_rows.len() < MAX_TABLE_ROWS {
                table_rows.push(std::mem::take(&mut current_row));
            }
            if let Some(table_block) = make_table_block(std::mem::take(&mut table_rows), &mut seq) {
                root.push(table_block.id.clone());
                blocks.push(table_block);
            }
            in_table = false;
            cursor = tag_end;
            continue;
        }
        if in_table && tag_name == "tr" && is_closing {
            if !current_row.is_empty() && table_rows.len() < MAX_TABLE_ROWS {
                table_rows.push(std::mem::take(&mut current_row));
            }
            cursor = tag_end;
            continue;
        }
        if in_table && (tag_name == "td" || tag_name == "th") && !is_closing {
            let close_pat = format!("</{tag_name}");
            let inner_end = lower[tag_end..]
                .find(&close_pat)
                .map(|rel| tag_end + rel)
                .unwrap_or(cleaned.len());
            let cell_text = strip_all_tags_and_decode(&cleaned[tag_end..inner_end]);
            current_row.push(RichText {
                text: cell_text,
                runs: Vec::new(),
            });
            cursor = inner_end;
            continue;
        }

        if !in_table
            && !is_closing
            && matches!(
                tag_name,
                "h1" | "h2" | "h3" | "h4" | "h5" | "h6" | "p" | "li" | "w:p" | "blockquote"
            )
        {
            let close_pat = format!("</{tag_name}");
            if let Some(rel_end) = lower[tag_end..].find(&close_pat) {
                let inner = &cleaned[tag_end..tag_end + rel_end];
                let text = strip_all_tags_and_decode(inner);
                if !text.trim().is_empty() {
                    let (kind, list) = match tag_name {
                        "h1" => (DocumentBlockKind::Heading { level: 1 }, None),
                        "h2" => (DocumentBlockKind::Heading { level: 2 }, None),
                        "h3" => (DocumentBlockKind::Heading { level: 3 }, None),
                        "h4" => (DocumentBlockKind::Heading { level: 4 }, None),
                        "h5" => (DocumentBlockKind::Heading { level: 5 }, None),
                        "h6" => (DocumentBlockKind::Heading { level: 6 }, None),
                        "blockquote" => (DocumentBlockKind::Quote, None),
                        "li" => (
                            DocumentBlockKind::Paragraph,
                            Some(ListPresentation {
                                continue_previous: false,
                                levels: None,
                                marker: None,
                                kind: ListKind::Bullet,
                                level: 0,
                            }),
                        ),
                        _ => (DocumentBlockKind::Paragraph, None),
                    };
                    push_plain_block(&mut root, &mut blocks, &mut seq, kind, list, text.trim());
                }
                cursor = tag_end + rel_end + close_pat.len();
                if let Some(gt2) = cleaned[cursor..].find('>') {
                    cursor += gt2 + 1;
                }
                continue;
            }
        }
        cursor = tag_end;
    }

    if blocks.is_empty() {
        let fallback = strip_all_tags_and_decode(&cleaned);
        for line in fallback.lines().map(str::trim).filter(|l| !l.is_empty()) {
            push_plain_block(
                &mut root,
                &mut blocks,
                &mut seq,
                DocumentBlockKind::Paragraph,
                None,
                line,
            );
        }
    }

    let model = finalize_document(root, blocks)?;
    Ok(DocxImport {
        document: model,
        assets: Vec::new(),
        loss_report: DocxLossReport {
            unsupported: vec![DocxLoss {
                capability: "docHtmlFallback",
                count: 1,
                detail:
                    "该 .doc 文件实际为 HTML/WordXML 文档，已通过纯 Rust 引擎提取标题、段落与表格"
                        .into(),
            }],
        },
    })
}

fn unwrap_mhtml_if_needed(raw: &str) -> String {
    let lower = raw.to_ascii_lowercase();
    if !lower.contains("content-type: text/html") {
        return raw.to_string();
    }
    let Some(pos) = lower.find("content-type: text/html") else {
        return raw.to_string();
    };
    let rest = &raw[pos..];
    let is_qp = rest[..rest.len().min(300)]
        .to_ascii_lowercase()
        .contains("quoted-printable");
    let body_start = rest
        .find("\r\n\r\n")
        .map(|i| i + 4)
        .or_else(|| rest.find("\n\n").map(|i| i + 2))
        .unwrap_or(0);
    let mut part = &rest[body_start..];
    if let Some(next_boundary) = part.find("\n------=_") {
        part = &part[..next_boundary];
    }
    if is_qp {
        decode_quoted_printable(part)
    } else {
        part.to_string()
    }
}

fn decode_quoted_printable(input: &str) -> String {
    let bytes = input.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i] == b'=' {
            if i + 2 < bytes.len() && bytes[i + 1] == b'\r' && bytes[i + 2] == b'\n' {
                i += 3;
                continue;
            }
            if i + 1 < bytes.len() && bytes[i + 1] == b'\n' {
                i += 2;
                continue;
            }
            if i + 2 < bytes.len() {
                if let (Some(hi), Some(lo)) = (hex_val(bytes[i + 1]), hex_val(bytes[i + 2])) {
                    out.push((hi << 4) | lo);
                    i += 3;
                    continue;
                }
            }
        }
        out.push(bytes[i]);
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

fn strip_tag_blocks(html: &str, tag: &str) -> String {
    let mut out = String::with_capacity(html.len());
    let lower = html.to_ascii_lowercase();
    let open_pat = format!("<{tag}");
    let close_pat = format!("</{tag}>");
    let mut pos = 0usize;
    while let Some(rel) = lower[pos..].find(&open_pat) {
        let start = pos + rel;
        out.push_str(&html[pos..start]);
        if let Some(close_rel) = lower[start..].find(&close_pat) {
            pos = start + close_rel + close_pat.len();
        } else {
            return out;
        }
    }
    out.push_str(&html[pos..]);
    out
}

fn strip_all_tags_and_decode(html: &str) -> String {
    let mut text = String::with_capacity(html.len());
    let mut in_tag = false;
    let mut tag_buf = String::new();
    for ch in html.chars() {
        match ch {
            '<' => {
                in_tag = true;
                tag_buf.clear();
            }
            '>' if in_tag => {
                in_tag = false;
                let tag_lower = tag_buf.trim().to_ascii_lowercase();
                if tag_lower == "br" || tag_lower == "br/" || tag_lower == "br /" {
                    text.push('\n');
                }
            }
            _ if in_tag => {
                if tag_buf.len() < 32 {
                    tag_buf.push(ch);
                }
            }
            other => text.push(other),
        }
    }
    decode_html_entities(&text)
}

fn decode_html_entities(input: &str) -> String {
    let mut out = String::with_capacity(input.len());
    let chars: Vec<char> = input.chars().collect();
    let mut i = 0usize;
    while i < chars.len() {
        if chars[i] == '&' {
            if let Some(semi) = (i + 1..chars.len().min(i + 12)).find(|&j| chars[j] == ';') {
                let entity: String = chars[i + 1..semi].iter().collect();
                let decoded = match entity.as_str() {
                    "amp" => Some('&'),
                    "lt" => Some('<'),
                    "gt" => Some('>'),
                    "quot" => Some('"'),
                    "apos" => Some('\''),
                    "nbsp" => Some(' '),
                    s if s.starts_with("#x") || s.starts_with("#X") => {
                        u32::from_str_radix(&s[2..], 16)
                            .ok()
                            .and_then(char::from_u32)
                    }
                    s if s.starts_with('#') => s[1..].parse::<u32>().ok().and_then(char::from_u32),
                    _ => None,
                };
                if let Some(ch) = decoded {
                    out.push(ch);
                    i = semi + 1;
                    continue;
                }
            }
        }
        out.push(chars[i]);
        i += 1;
    }
    out
}

// ---------------------------------------------------------------------------
// 公共 Schema 构造与基础解码辅助函数
// ---------------------------------------------------------------------------

fn push_plain_block(
    root: &mut Vec<String>,
    blocks: &mut Vec<DocumentBlock>,
    seq: &mut usize,
    kind: DocumentBlockKind,
    list: Option<ListPresentation>,
    text: &str,
) {
    *seq += 1;
    let id = format!("block-{seq}");
    root.push(id.clone());
    blocks.push(DocumentBlock {
        id,
        kind,
        presentation: BlockPresentation {
            list,
            ..BlockPresentation::default()
        },
        content: Some(RichText {
            text: text.to_string(),
            runs: Vec::new(),
        }),
        children: Vec::new(),
        data: BlockData::None,
    });
}

fn make_table_block(rows: Vec<Vec<RichText>>, seq: &mut usize) -> Option<DocumentBlock> {
    let col_count = rows
        .iter()
        .map(Vec::len)
        .max()
        .unwrap_or(0)
        .min(MAX_TABLE_COLS);
    if rows.is_empty() || col_count == 0 {
        return None;
    }
    *seq += 1;
    let id = format!("table-{seq}");
    let columns = (0..col_count)
        .map(|c| TableColumn {
            id: format!("{id}-c{c}"),
            width: None,
        })
        .collect();
    let canonical_rows = rows
        .into_iter()
        .enumerate()
        .map(|(r, mut row_cells)| {
            row_cells.truncate(col_count);
            while row_cells.len() < col_count {
                row_cells.push(RichText::default());
            }
            let cells = row_cells
                .into_iter()
                .enumerate()
                .map(|(c, content)| TableCell {
                    images: Vec::new(),
                    id: format!("{id}-r{r}-c{c}"),
                    content,
                    style: TableCellStyle::default(),
                })
                .collect();
            TableRow {
                id: format!("{id}-r{r}"),
                height: None,
                cells,
            }
        })
        .collect();
    Some(DocumentBlock {
        id,
        kind: DocumentBlockKind::Table,
        presentation: BlockPresentation::default(),
        content: None,
        children: Vec::new(),
        data: BlockData::Table(TableBlock {
            columns,
            rows: canonical_rows,
            merged_ranges: Vec::new(),
        }),
    })
}

fn finalize_document(
    mut root: Vec<String>,
    mut blocks: Vec<DocumentBlock>,
) -> Result<DocumentModel, DocxError> {
    if blocks.is_empty() {
        root.push("block-1".into());
        blocks.push(DocumentBlock {
            id: "block-1".into(),
            kind: DocumentBlockKind::Paragraph,
            presentation: BlockPresentation::default(),
            content: Some(RichText::default()),
            children: Vec::new(),
            data: BlockData::None,
        });
    }
    let model = DocumentModel {
        root,
        blocks,
        page_setup: None,
        page_semantics: DocumentPageSemantics::default(),
        references: DocumentReferences::default(),
    };
    model.validate()?;
    Ok(model)
}

fn push_styled(out: &mut Vec<StyledSegment>, text: String, style: &InlineStyle) {
    if text.is_empty() {
        return;
    }
    if let Some(last) = out.last_mut() {
        if &last.style == style {
            last.text.push_str(&text);
            return;
        }
    }
    out.push(StyledSegment {
        text,
        style: style.clone(),
    });
}

fn rich_text_from_segments(segments: Vec<StyledSegment>) -> RichText {
    if segments.is_empty() {
        return RichText::default();
    }
    let has_non_default = segments.iter().any(|s| s.style != InlineStyle::default());
    let mut text = String::new();
    if !has_non_default {
        for seg in segments {
            text.push_str(&seg.text);
        }
        return RichText {
            text,
            runs: Vec::new(),
        };
    }
    let mut runs = Vec::with_capacity(segments.len());
    let mut offset = 0usize;
    for seg in segments {
        let len = seg.text.chars().count();
        if len == 0 {
            continue;
        }
        text.push_str(&seg.text);
        runs.push(InlineRun {
            start: offset,
            end: offset + len,
            style: seg.style,
        });
        offset += len;
    }
    RichText { text, runs }
}

fn trim_leading_bom_and_ws(bytes: &[u8]) -> &[u8] {
    let mut slice = bytes;
    if slice.starts_with(&[0xEF, 0xBB, 0xBF]) {
        slice = &slice[3..];
    }
    while let Some(&first) = slice.first() {
        if first.is_ascii_whitespace() {
            slice = &slice[1..];
        } else {
            break;
        }
    }
    slice
}

fn ascii_prefix_lower(bytes: &[u8], max_len: usize) -> String {
    bytes
        .iter()
        .take(max_len)
        .map(|&b| (b as char).to_ascii_lowercase())
        .collect()
}

fn hex_val(b: u8) -> Option<u8> {
    match b {
        b'0'..=b'9' => Some(b - b'0'),
        b'a'..=b'f' => Some(b - b'a' + 10),
        b'A'..=b'F' => Some(b - b'A' + 10),
        _ => None,
    }
}

fn read_u16(bytes: &[u8], offset: usize) -> Result<u16, DocxError> {
    let slice = bytes
        .get(offset..offset + 2)
        .ok_or_else(|| DocxError::InvalidDoc(format!("读取 u16 越界：offset={offset}")))?;
    Ok(u16::from_le_bytes([slice[0], slice[1]]))
}

fn read_u32(bytes: &[u8], offset: usize) -> Result<u32, DocxError> {
    let slice = bytes
        .get(offset..offset + 4)
        .ok_or_else(|| DocxError::InvalidDoc(format!("读取 u32 越界：offset={offset}")))?;
    Ok(u32::from_le_bytes([slice[0], slice[1], slice[2], slice[3]]))
}

fn read_u64(bytes: &[u8], offset: usize) -> Result<u64, DocxError> {
    let slice = bytes
        .get(offset..offset + 8)
        .ok_or_else(|| DocxError::InvalidDoc(format!("读取 u64 越界：offset={offset}")))?;
    Ok(u64::from_le_bytes([
        slice[0], slice[1], slice[2], slice[3], slice[4], slice[5], slice[6], slice[7],
    ]))
}

fn decode_cp1252(bytes: &[u8]) -> String {
    bytes.iter().map(|&b| cp1252_char(b)).collect()
}

fn cp1252_char(b: u8) -> char {
    const TABLE_80_9F: [char; 32] = [
        '\u{20AC}', '\u{0081}', '\u{201A}', '\u{0192}', '\u{201E}', '\u{2026}', '\u{2020}',
        '\u{2021}', '\u{02C6}', '\u{2030}', '\u{0160}', '\u{2039}', '\u{0152}', '\u{008D}',
        '\u{017D}', '\u{008F}', '\u{0090}', '\u{2018}', '\u{2019}', '\u{201C}', '\u{201D}',
        '\u{2022}', '\u{2013}', '\u{2014}', '\u{02DC}', '\u{2122}', '\u{0161}', '\u{203A}',
        '\u{0153}', '\u{009D}', '\u{017E}', '\u{0178}',
    ];
    if (0x80..=0x9F).contains(&b) {
        TABLE_80_9F[(b - 0x80) as usize]
    } else {
        b as char
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// 构造一份最小合法的 OLE2/CFBF v3（512B 扇区）+ MS-DOC 二进制文件，
    /// 供单测在无 LibreOffice 环境下确定性验证 UTF-16LE 中文、表格、超链接、加密与宏检测。
    fn build_synthetic_ole2_doc(
        text_utf16: &str,
        encrypted: bool,
        with_macros_storage: bool,
    ) -> Vec<u8> {
        let utf16_bytes: Vec<u8> = text_utf16
            .encode_utf16()
            .flat_map(|u| u.to_le_bytes())
            .collect();
        let char_count = text_utf16.encode_utf16().count() as u32;

        // 构造 WordDocument 流：FIB 占前 0x400 字节，正文从 0x400 起（fc = 0x400, 非压缩 UTF-16LE）
        let text_offset = 0x400usize;
        let word_len = (text_offset + utf16_bytes.len()).max(4096);
        let mut word_stream = vec![0u8; word_len];
        word_stream[0..2].copy_from_slice(&0xA5ECu16.to_le_bytes()); // wIdent
        let mut flags: u16 = 0x0200; // fWhichTblStm = 1Table
        if encrypted {
            flags |= 0x0100; // fEncrypted
        }
        word_stream[10..12].copy_from_slice(&flags.to_le_bytes());
        word_stream[0x18..0x1C].copy_from_slice(&(text_offset as u32).to_le_bytes());
        word_stream[0x1C..0x20]
            .copy_from_slice(&((text_offset + utf16_bytes.len()) as u32).to_le_bytes());
        // csw = 14 (28 bytes), cslw = 22 (88 bytes), cbRgFcLcb = 93 (Word 97)
        word_stream[32..34].copy_from_slice(&14u16.to_le_bytes());
        let cslw_off = 34 + 14 * 2; // 62
        word_stream[cslw_off..cslw_off + 2].copy_from_slice(&22u16.to_le_bytes());
        let fib_rg_lw_start = cslw_off + 2; // 64
        word_stream[fib_rg_lw_start + 12..fib_rg_lw_start + 16]
            .copy_from_slice(&char_count.to_le_bytes());
        let cb_rg_off = fib_rg_lw_start + 22 * 4; // 152
        word_stream[cb_rg_off..cb_rg_off + 2].copy_from_slice(&93u16.to_le_bytes());
        let fib_rg_fc_lcb_start = cb_rg_off + 2; // 154

        // 构造 1Table 流里的 Clx (Pcdt + 1 个 PlcPcd 片)
        let mut clx = Vec::new();
        clx.push(0x02); // Pcdt
        clx.extend_from_slice(&16u32.to_le_bytes()); // lcb = (1+1)*4 + 1*8 = 16
        clx.extend_from_slice(&0u32.to_le_bytes()); // cp[0]
        clx.extend_from_slice(&char_count.to_le_bytes()); // cp[1]
        clx.extend_from_slice(&0u16.to_le_bytes()); // Pcd.flags
        clx.extend_from_slice(&(text_offset as u32).to_le_bytes()); // Pcd.fc (bit30=0 => UTF-16LE)
        clx.extend_from_slice(&0u16.to_le_bytes()); // Pcd.prm

        let clx_off = fib_rg_fc_lcb_start + 33 * 8;
        word_stream[clx_off..clx_off + 4].copy_from_slice(&0u32.to_le_bytes());
        word_stream[clx_off + 4..clx_off + 8].copy_from_slice(&(clx.len() as u32).to_le_bytes());
        word_stream[text_offset..text_offset + utf16_bytes.len()].copy_from_slice(&utf16_bytes);

        let mut table_stream = vec![0u8; 4096];
        table_stream[..clx.len()].copy_from_slice(&clx);

        // 打包 CFBF v3 扇区布局：
        // Sector 0: FAT
        // Sector 1: Directory
        // Sectors 2..(2+w_secs): WordDocument (>= 4096B => 走主 FAT)
        // Sectors (2+w_secs)..(2+w_secs+t_secs): 1Table (>= 4096B => 走主 FAT)
        let w_secs = word_stream.len().div_ceil(512);
        let t_secs = table_stream.len().div_ceil(512);
        let total_secs = 2 + w_secs + t_secs;
        let mut file = vec![0u8; (1 + total_secs) * 512];

        // Header
        file[0..8].copy_from_slice(&CFBF_MAGIC);
        file[24..26].copy_from_slice(&0x003Eu16.to_le_bytes()); // minor
        file[26..28].copy_from_slice(&0x0003u16.to_le_bytes()); // major v3
        file[28..30].copy_from_slice(&0xFFFEu16.to_le_bytes()); // little-endian
        file[30..32].copy_from_slice(&9u16.to_le_bytes()); // sector_shift = 512
        file[32..34].copy_from_slice(&6u16.to_le_bytes()); // mini_sector_shift = 64
        file[44..48].copy_from_slice(&1u32.to_le_bytes()); // num_fat_sectors = 1
        file[48..52].copy_from_slice(&1u32.to_le_bytes()); // first_dir_sector = 1
        file[56..60].copy_from_slice(&4096u32.to_le_bytes()); // mini_stream_cutoff
        file[60..64].copy_from_slice(&ENDOFCHAIN.to_le_bytes());
        file[68..72].copy_from_slice(&ENDOFCHAIN.to_le_bytes());
        file[76..80].copy_from_slice(&0u32.to_le_bytes()); // DIFAT[0] = sector 0
        for i in 1..109 {
            file[76 + i * 4..80 + i * 4].copy_from_slice(&FREESECT.to_le_bytes());
        }

        // FAT (sector 0 -> bytes 512..1024)
        let fat_base = 512;
        for i in 0..128 {
            file[fat_base + i * 4..fat_base + (i + 1) * 4].copy_from_slice(&FREESECT.to_le_bytes());
        }
        let set_fat = |buf: &mut [u8], idx: usize, val: u32| {
            buf[fat_base + idx * 4..fat_base + (idx + 1) * 4].copy_from_slice(&val.to_le_bytes());
        };
        set_fat(&mut file, 0, FATSECT);
        set_fat(&mut file, 1, ENDOFCHAIN);
        for i in 0..w_secs {
            let next = if i + 1 < w_secs {
                (2 + i + 1) as u32
            } else {
                ENDOFCHAIN
            };
            set_fat(&mut file, 2 + i, next);
        }
        let t_start = 2 + w_secs;
        for i in 0..t_secs {
            let next = if i + 1 < t_secs {
                (t_start + i + 1) as u32
            } else {
                ENDOFCHAIN
            };
            set_fat(&mut file, t_start + i, next);
        }

        // Directory (sector 1 -> bytes 1024..1536)
        let write_dir =
            |buf: &mut [u8], slot: usize, name: &str, obj_type: u8, start: u32, size: u32| {
                let base = 1024 + slot * 128;
                let mut u16s: Vec<u16> = name.encode_utf16().collect();
                u16s.push(0);
                for (k, unit) in u16s.iter().enumerate() {
                    buf[base + k * 2..base + k * 2 + 2].copy_from_slice(&unit.to_le_bytes());
                }
                buf[base + 64..base + 66].copy_from_slice(&((u16s.len() * 2) as u16).to_le_bytes());
                buf[base + 66] = obj_type;
                buf[base + 116..base + 120].copy_from_slice(&start.to_le_bytes());
                buf[base + 120..base + 124].copy_from_slice(&size.to_le_bytes());
            };
        write_dir(&mut file, 0, "Root Entry", 5, ENDOFCHAIN, 0);
        write_dir(&mut file, 1, "WordDocument", 2, 2, word_stream.len() as u32);
        write_dir(
            &mut file,
            2,
            "1Table",
            2,
            t_start as u32,
            table_stream.len() as u32,
        );
        if with_macros_storage {
            write_dir(&mut file, 3, "Macros", 1, ENDOFCHAIN, 0);
        }

        // Write stream payloads
        let w_base = (1 + 2) * 512;
        file[w_base..w_base + word_stream.len()].copy_from_slice(&word_stream);
        let t_base = (1 + t_start) * 512;
        file[t_base..t_base + table_stream.len()].copy_from_slice(&table_stream);
        file
    }

    #[test]
    fn parses_native_ole2_chinese_paragraphs_table_and_hyperlink() {
        let body = concat!(
            "AgentBuff Office 技术方案\r",
            "访问 \x13 HYPERLINK \"https://agentbuff.dev/docs\" \x14官方文档\x15 获取详情\r",
            "列一\x07列二\x07\x07值A\x07值B\x07\x07",
            "收尾段落\r"
        );
        let doc_bytes = build_synthetic_ole2_doc(body, false, true);
        let kind = inspect_doc(&doc_bytes).expect("should sniff OLE2 doc");
        assert_eq!(
            kind,
            DocContainerKind::Ole2WordBinary {
                encrypted: false,
                has_macros: true
            }
        );

        let imported = parse_doc_native(&doc_bytes, "doc-1").expect("native parse should succeed");
        assert!(imported
            .loss_report
            .unsupported
            .iter()
            .any(|l| l.capability == "docBinaryFallback"));
        assert!(imported
            .loss_report
            .unsupported
            .iter()
            .any(|l| l.capability == "docMacros"));

        assert_eq!(imported.document.blocks.len(), 4);
        assert_eq!(
            imported.document.blocks[0].content.as_ref().unwrap().text,
            "AgentBuff Office 技术方案"
        );
        let link_para = imported.document.blocks[1].content.as_ref().unwrap();
        assert_eq!(link_para.text, "访问 官方文档 获取详情");
        assert!(link_para.runs.iter().any(|run| {
            matches!(
                &run.style.link,
                Some(InlineLink::External { url }) if url == "https://agentbuff.dev/docs"
            )
        }));
        match &imported.document.blocks[2].data {
            BlockData::Table(table) => {
                assert_eq!(table.columns.len(), 2);
                assert_eq!(table.rows.len(), 2);
                assert_eq!(table.rows[0].cells[0].content.text, "列一");
                assert_eq!(table.rows[1].cells[1].content.text, "值B");
            }
            other => panic!("expected table block, got {other:?}"),
        }
        assert_eq!(
            imported.document.blocks[3].content.as_ref().unwrap().text,
            "收尾段落"
        );
    }

    #[test]
    fn rejects_encrypted_ole2_doc_explicitly() {
        let doc_bytes = build_synthetic_ole2_doc("secret\r", true, false);
        assert_eq!(
            inspect_doc(&doc_bytes).unwrap(),
            DocContainerKind::Ole2WordBinary {
                encrypted: true,
                has_macros: false
            }
        );
        let err = parse_doc_native(&doc_bytes, "doc-enc").unwrap_err();
        assert!(matches!(err, DocxError::EncryptedDocument));
    }

    #[test]
    fn parses_rtf_disguised_as_doc_with_chinese_unicode_and_styles() {
        let rtf = br#"{\rtf1\ansi{\fonttbl\f0 PingFang SC;}\uc1\b Hello \u20013?\u25991?\b0\par Second line\par}"#;
        assert_eq!(inspect_doc(rtf).unwrap(), DocContainerKind::Rtf);
        let imported = parse_doc_native(rtf, "rtf-1").expect("rtf parse");
        assert_eq!(imported.document.blocks.len(), 2);
        let first = imported.document.blocks[0].content.as_ref().unwrap();
        assert_eq!(first.text, "Hello 中文");
        assert!(first.runs.iter().any(|r| r.style.bold));
        assert_eq!(
            imported.document.blocks[1].content.as_ref().unwrap().text,
            "Second line"
        );
    }

    #[test]
    fn parses_html_disguised_as_doc_with_headings_and_table() {
        let html = r#"<html><head><style>body{color:red}</style></head><body><h1>项目汇报</h1><p>进度 &amp; 结论</p><table><tr><th>指标</th><th>结果</th></tr><tr><td>可用率</td><td>99.9%</td></tr></table></body></html>"#.as_bytes();
        assert_eq!(inspect_doc(html).unwrap(), DocContainerKind::Html);
        let imported = parse_doc_native(html, "html-1").expect("html parse");
        assert_eq!(
            imported.document.blocks[0].kind,
            DocumentBlockKind::Heading { level: 1 }
        );
        assert_eq!(
            imported.document.blocks[0].content.as_ref().unwrap().text,
            "项目汇报"
        );
        assert_eq!(
            imported.document.blocks[1].content.as_ref().unwrap().text,
            "进度 & 结论"
        );
        assert_eq!(imported.document.blocks[2].kind, DocumentBlockKind::Table);
    }

    #[test]
    fn detects_disguised_docx_renamed_to_doc_losslessly() {
        let model = DocumentModel {
            root: vec!["p-1".into()],
            blocks: vec![DocumentBlock {
                id: "p-1".into(),
                kind: DocumentBlockKind::Paragraph,
                presentation: BlockPresentation::default(),
                content: Some(RichText {
                    text: "伪装成 doc 的 docx".into(),
                    runs: Vec::new(),
                }),
                children: Vec::new(),
                data: BlockData::None,
            }],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: DocumentReferences::default(),
        };
        let docx_bytes = crate::write_docx(&model).expect("write docx");
        assert_eq!(inspect_doc(&docx_bytes).unwrap(), DocContainerKind::DocxZip);
        let imported = parse_doc_native(&docx_bytes, "zip-1").expect("parse disguised docx");
        assert!(imported.loss_report.is_empty());
        assert_eq!(
            imported.document.blocks[0].content.as_ref().unwrap().text,
            "伪装成 doc 的 docx"
        );
    }
}
