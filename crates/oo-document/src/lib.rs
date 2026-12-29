//! Document Artifact 的 Block Tree engine。
//!
//! 这个 crate 只处理文档结构和事务，不知道 React、DOM、Canvas 或 WASM。UI、协同层和
//! 服务端都通过 [`DocumentCommandBatch`] 进入同一条原子路径；排版层只消费提交后的
//! [`oo_schema::DocumentModel`]，不会在渲染器里复制一套 block 业务状态。

use std::collections::{HashMap, HashSet};

use oo_schema::{
    AttachmentBlock, BlockAlignment, BlockData, BlockExtension, BlockId, BlockPresentation,
    CodeBlockConfig, Color, DocumentBlock, DocumentBlockKind, DocumentBookmark, DocumentCaption,
    DocumentCrossReference, DocumentModel, DocumentNote, DocumentPageSemantics, DocumentSection,
    ImageBlock, ImageTransform, InlineLink, InlineRun, InlineStyle, LinkBlock, ListPresentation,
    PageSetup, ParagraphStyleRef, RichText, SchemaValidationError, TableBlock, TableBorder,
    TableCell, TableColumn, TableRange, TableRow, TodoBlock, VerticalAlign,
};
use serde::{Deserialize, Deserializer, Serialize};
use serde_json::{Map, Value};

use crate::search::{
    find_text, replace_rich_text_matches, DocumentSearchOptions, DocumentTextTarget,
};

/// Normal text and unformatted table cells share Word's 11 pt body default.
pub const BODY_FONT_SIZE_PT: f32 = 11.0;

mod change;
pub mod export;
pub mod lists;
mod mutation;
mod paragraph_join;
pub use paragraph_join::join_paragraphs;
pub mod print_projection;
pub mod quick_styles;
pub mod search;
pub mod shape;
mod store;
pub mod table_grid;
pub mod word_art;

pub use change::{ChangeSet, MutationJournal};
pub use mutation::{Mutation, RemovedBlock};
use store::BlockStore;
pub use table_grid::{
    GridBounds, GridCellTarget, TableCellSelection, TableGridProjection, TableGridQueryError,
};

/// Deserializes an explicit patch field without collapsing JSON `null` into an
/// omitted field. `None` means unchanged, `Some(None)` means clear, and
/// `Some(Some(value))` means set. Serde's default `Option<Option<T>>`
/// handling cannot retain this distinction at a JSON boundary.
fn deserialize_tri_state<'de, D, T>(deserializer: D) -> Result<Option<Option<T>>, D::Error>
where
    D: Deserializer<'de>,
    T: Deserialize<'de>,
{
    let value = Value::deserialize(deserializer)?;
    if value.is_null() {
        Ok(Some(None))
    } else {
        T::deserialize(value)
            .map(|item| Some(Some(item)))
            .map_err(serde::de::Error::custom)
    }
}

/// 当前文档 engine 的一次原子事务。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentCommandBatch {
    pub base_revision: u64,
    pub commands: Vec<DocumentCommand>,
}

/// Machine-readable description of one semantic command owned by the
/// canonical Document engine. Transport-only intents such as history remain
/// server-owned and are deliberately absent from this registry.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DocumentCommandDescriptor {
    pub type_id: &'static str,
    pub scope: &'static str,
}

pub fn document_command_registry() -> &'static [DocumentCommandDescriptor] {
    const COMMANDS: &[DocumentCommandDescriptor] = &[
        DocumentCommandDescriptor {
            type_id: "document.upsertBookmark",
            scope: "document.references",
        },
        DocumentCommandDescriptor {
            type_id: "document.deleteBookmark",
            scope: "document.references",
        },
        DocumentCommandDescriptor {
            type_id: "document.upsertCaption",
            scope: "document.references",
        },
        DocumentCommandDescriptor {
            type_id: "document.deleteCaption",
            scope: "document.references",
        },
        DocumentCommandDescriptor {
            type_id: "document.upsertCrossReference",
            scope: "document.references",
        },
        DocumentCommandDescriptor {
            type_id: "document.deleteCrossReference",
            scope: "document.references",
        },
        DocumentCommandDescriptor {
            type_id: "document.insertBlock",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.insertQuote",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.insertTodo",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.insertLink",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.insertAttachment",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.insertDivider",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.setBlockPresentation",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.patchInlineRange",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.deleteBlock",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.resetBlock",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.moveBlock",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.setPageSetup",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.setDefaultTabStop",
            scope: "document.page",
        },
        DocumentCommandDescriptor {
            type_id: "document.setPageAppearance",
            scope: "document.page",
        },
        DocumentCommandDescriptor {
            type_id: "document.upsertSection",
            scope: "document.page",
        },
        DocumentCommandDescriptor {
            type_id: "document.deleteSection",
            scope: "document.page",
        },
        DocumentCommandDescriptor {
            type_id: "document.upsertNote",
            scope: "document.page",
        },
        DocumentCommandDescriptor {
            type_id: "document.deleteNote",
            scope: "document.page",
        },
        DocumentCommandDescriptor {
            type_id: "document.formatTableCells",
            scope: "document.table",
        },
        DocumentCommandDescriptor {
            type_id: "document.setTableBorders",
            scope: "document.table",
        },
        DocumentCommandDescriptor {
            type_id: "document.applyTableBorderPreset",
            scope: "document.table",
        },
        DocumentCommandDescriptor {
            type_id: "document.setTodoChecked",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.convertToLink",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.setLinkTarget",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.setCodeConfig",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.setExtensionData",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.setImageConfig",
            scope: "document.image",
        },
        DocumentCommandDescriptor {
            type_id: "document.replaceBlockText",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.replaceAllText",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.replaceTextMatch",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.convertBlock",
            scope: "document",
        },
        DocumentCommandDescriptor {
            type_id: "document.replaceTableCellText",
            scope: "document.table",
        },
        DocumentCommandDescriptor {
            type_id: "document.patchTableCellInlineRange",
            scope: "document.table",
        },
        DocumentCommandDescriptor {
            type_id: "document.insertTableRow",
            scope: "document.table",
        },
        DocumentCommandDescriptor {
            type_id: "document.insertTableColumn",
            scope: "document.table",
        },
        DocumentCommandDescriptor {
            type_id: "document.deleteTableRow",
            scope: "document.table",
        },
        DocumentCommandDescriptor {
            type_id: "document.deleteTableColumn",
            scope: "document.table",
        },
        DocumentCommandDescriptor {
            type_id: "document.setTableColumnWidth",
            scope: "document.table",
        },
        DocumentCommandDescriptor {
            type_id: "document.setTableRowHeight",
            scope: "document.table",
        },
        DocumentCommandDescriptor {
            type_id: "document.mergeTableCells",
            scope: "document.table",
        },
        DocumentCommandDescriptor {
            type_id: "document.splitTableCells",
            scope: "document.table",
        },
    ];
    COMMANDS
}

/// 结构命令与样式/内容命令分开，避免用一个「万能 update」绕过 Block Tree 不变量。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(
    tag = "type",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
pub enum DocumentCommand {
    UpsertBookmark {
        bookmark: DocumentBookmark,
    },
    DeleteBookmark {
        id: String,
    },
    UpsertCaption {
        caption: DocumentCaption,
    },
    DeleteCaption {
        id: String,
    },
    UpsertCrossReference {
        reference: DocumentCrossReference,
    },
    DeleteCrossReference {
        id: String,
    },
    InsertBlock {
        block: DocumentBlock,
        #[serde(default)]
        parent_id: Option<BlockId>,
        index: usize,
    },
    /// Insert a quote block with typed text content. This keeps common Word insertion
    /// intents discoverable without making clients construct the full BlockData envelope.
    InsertQuote {
        block_id: BlockId,
        content: RichText,
        #[serde(default)]
        parent_id: Option<BlockId>,
        index: usize,
    },
    /// Insert a todo block with its persisted completion state.
    InsertTodo {
        block_id: BlockId,
        content: RichText,
        #[serde(default)]
        checked: bool,
        #[serde(default)]
        parent_id: Option<BlockId>,
        index: usize,
    },
    /// Insert a link block with a typed target URL.
    InsertLink {
        block_id: BlockId,
        content: RichText,
        url: String,
        #[serde(default)]
        parent_id: Option<BlockId>,
        index: usize,
    },
    InsertAttachment {
        block_id: BlockId,
        attachment: AttachmentBlock,
        #[serde(default)]
        parent_id: Option<BlockId>,
        index: usize,
    },
    /// Insert a structural divider. Divider blocks intentionally have no RichText content.
    InsertDivider {
        block_id: BlockId,
        #[serde(default)]
        parent_id: Option<BlockId>,
        index: usize,
    },
    /// Patch only the well-known block presentation fields.  The generic
    /// block update command was intentionally removed; editor and API clients
    /// use semantic commands for each mutation surface.
    SetBlockPresentation {
        block_id: BlockId,
        patch: BlockPresentationPatch,
    },
    /// Patch only the selected RichText runs. The range is expressed in
    /// Unicode scalar offsets, matching the persisted RichText contract.
    PatchInlineRange {
        block_id: BlockId,
        range: TextRange,
        patch: InlineStylePatch,
    },
    DeleteBlock {
        block_id: BlockId,
    },
    /// Reset a block to an empty paragraph. This is used by document-level
    /// clear actions and is deliberately narrower than the retired generic
    /// update command.
    ResetBlock {
        block_id: BlockId,
    },
    MoveBlock {
        block_id: BlockId,
        #[serde(default)]
        parent_id: Option<BlockId>,
        index: usize,
    },
    SetPageSetup {
        page_setup: Option<PageSetup>,
    },
    SetDefaultTabStop {
        twips: Option<u16>,
    },
    SetPageAppearance {
        appearance: Option<oo_schema::DocumentPageAppearance>,
    },
    UpsertSection {
        section: DocumentSection,
        index: usize,
    },
    DeleteSection {
        section_id: String,
    },
    UpsertNote {
        note_kind: DocumentNoteKind,
        note: DocumentNote,
    },
    DeleteNote {
        note_kind: DocumentNoteKind,
        note_id: String,
    },
    FormatTableCells {
        block_id: BlockId,
        selection: TableCellSelection,
        patch: TableCellFormatPatch,
    },
    SetTableBorders {
        block_id: BlockId,
        selection: TableCellSelection,
        patch: TableBorderPatch,
    },
    /// Apply a grid-aware border preset to a stable-id selection. The engine
    /// resolves outer and internal edges against the canonical table grid;
    /// callers never emulate this by issuing per-cell commands.
    ApplyTableBorderPreset {
        block_id: BlockId,
        selection: TableCellSelection,
        preset: TableBorderPreset,
        #[serde(default)]
        border: Option<TableBorder>,
    },
    SetTodoChecked {
        block_id: BlockId,
        checked: bool,
    },
    ConvertToLink {
        block_id: BlockId,
        url: String,
    },
    SetLinkTarget {
        block_id: BlockId,
        url: String,
    },
    SetCodeConfig {
        block_id: BlockId,
        config: CodeBlockConfig,
    },
    SetExtensionData {
        block_id: BlockId,
        data: BlockExtension,
    },
    /// Patch persistent image state. Image transformations, derived assets and
    /// captions are image-domain data, never a renderer-local style map.
    SetImageConfig {
        block_id: BlockId,
        patch: ImageBlockPatch,
    },
    ReplaceBlockText {
        block_id: BlockId,
        content: RichText,
    },
    /// Replace every current non-overlapping match as one atomic, undoable
    /// transaction. The query is evaluated by the canonical engine so DOM
    /// ranges and stale client-side offsets never become write authority.
    ReplaceAllText {
        query: String,
        replacement: String,
        #[serde(default)]
        options: DocumentSearchOptions,
    },
    /// Replace one search projection item after re-validating it against the
    /// current engine revision. A stale target/range is rejected atomically.
    ReplaceTextMatch {
        target: DocumentTextTarget,
        range: TextRange,
        query: String,
        replacement: String,
        #[serde(default)]
        options: DocumentSearchOptions,
    },
    ConvertBlock {
        block_id: BlockId,
        kind: DocumentBlockKind,
    },
    ReplaceTableCellText {
        #[serde(default, skip_serializing_if = "Option::is_none")]
        images: Option<Vec<oo_schema::TableCellImage>>,
        block_id: BlockId,
        row_id: String,
        cell_id: String,
        content: RichText,
    },
    /// Patch only the selected RichText runs inside one stable table cell.
    /// Cell-level formatting remains FormatTableCells; this command exists so
    /// a native text selection never degrades into formatting the whole cell.
    PatchTableCellInlineRange {
        block_id: BlockId,
        row_id: String,
        cell_id: String,
        range: TextRange,
        patch: InlineStylePatch,
    },
    InsertTableRow {
        block_id: BlockId,
        index: usize,
        row: TableRow,
    },
    InsertTableColumn {
        block_id: BlockId,
        index: usize,
        column: TableColumn,
        cells: Vec<TableCell>,
    },
    DeleteTableRow {
        block_id: BlockId,
        row_id: String,
    },
    DeleteTableColumn {
        block_id: BlockId,
        column_id: String,
    },
    SetTableColumnWidth {
        block_id: BlockId,
        column_id: String,
        width: f32,
    },
    SetTableRowHeight {
        block_id: BlockId,
        row_id: String,
        height: f32,
    },
    MergeTableCells {
        block_id: BlockId,
        range: TableRange,
    },
    SplitTableCells {
        block_id: BlockId,
        range: TableRange,
    },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum DocumentNoteKind {
    Footnote,
    Endnote,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ImageBlockPatch {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub asset_id: Option<String>,
    /// `Some(None)` clears the restore target after the original is restored.
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub original_asset_id: Option<Option<String>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub transform: Option<ImageTransform>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub size: Option<oo_schema::ImageSize>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub placement: Option<oo_schema::ImagePlacement>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub alt: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub caption: Option<String>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableCellFormatPatch {
    /// Inline attributes are applied to every rich-text run in the targeted
    /// cells. This is intentionally a patch rather than a second text model.
    #[serde(default)]
    pub text_attrs: Map<String, Value>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub fill_color: Option<Option<String>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub horizontal_align: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub vertical_align: Option<String>,
}

/// Border writes are edge-level patches. An omitted edge is untouched, while
/// an explicit `null` clears the edge. This keeps toolbar actions composable
/// for arbitrary stable-id cell/range selections.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableBorderPatch {
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub top: Option<Option<TableBorder>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub right: Option<Option<TableBorder>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub bottom: Option<Option<TableBorder>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub left: Option<Option<TableBorder>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub diagonal_down: Option<Option<TableBorder>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub diagonal_up: Option<Option<TableBorder>>,
}

impl TableBorderPatch {
    fn is_empty(&self) -> bool {
        self.top.is_none()
            && self.right.is_none()
            && self.bottom.is_none()
            && self.left.is_none()
            && self.diagonal_down.is_none()
            && self.diagonal_up.is_none()
    }

    fn validate(&self) -> Result<(), DocumentEngineError> {
        if self.is_empty() {
            return Err(DocumentEngineError::InvalidTableBorderPatch(
                "至少设置或清除一条边框".into(),
            ));
        }
        for border in [
            &self.top,
            &self.right,
            &self.bottom,
            &self.left,
            &self.diagonal_down,
            &self.diagonal_up,
        ]
        .into_iter()
        .filter_map(|edge| edge.as_ref().and_then(Option::as_ref))
        {
            if !is_hex_color(&border.color) {
                return Err(DocumentEngineError::InvalidTableBorderPatch(
                    "边框颜色必须是 #RRGGBB 或 #RRGGBBAA".into(),
                ));
            }
            if !border.width.is_finite() || border.width <= 0.0 || border.width > 32.0 {
                return Err(DocumentEngineError::InvalidTableBorderPatch(
                    "边框宽度必须大于 0 且不超过 32".into(),
                ));
            }
        }
        Ok(())
    }
}

/// Table border gallery vocabulary. These values are semantic operations,
/// not UI labels: the engine calculates which physical cell edges belong to
/// the selected grid bounds in one atomic document transaction.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum TableBorderPreset {
    Top,
    Right,
    Bottom,
    Left,
    None,
    All,
    Outer,
    Inner,
    InnerHorizontal,
    InnerVertical,
    DiagonalDown,
    DiagonalUp,
}

/// Incremental paragraph presentation patch. `Some(Some(value))` sets a
/// field, `Some(None)` clears it, and `None` leaves it unchanged.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct BlockPresentationPatch {
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub align: Option<Option<BlockAlignment>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub list: Option<Option<ListPresentation>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub indent_start: Option<Option<f32>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub indent_end: Option<Option<f32>>,
    /// First-line indent in `em` units. Applied independently from the
    /// `indentStart` block margin so a paragraph can wear both at once.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub first_line_indent: Option<Option<f32>>,
    /// Hanging indent in `em` units. Rendered as `text-indent: -hanging em`
    /// on the first line so the rest of the paragraph keeps its margin while
    /// the first line projects left.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub hanging_indent: Option<Option<f32>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub spacing_before: Option<Option<oo_schema::ParagraphSpacing>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub spacing_after: Option<Option<oo_schema::ParagraphSpacing>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub line_height: Option<Option<oo_schema::LineHeight>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub outline_level: Option<Option<u8>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub keep_next: Option<Option<bool>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub widow_control: Option<Option<bool>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub contextual_spacing: Option<Option<bool>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub tab_stops: Option<Option<Vec<oo_schema::ParagraphTabStop>>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub snap_to_grid: Option<Option<bool>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub kinsoku: Option<Option<bool>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub wrap_latin: Option<Option<bool>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub auto_space_latin: Option<Option<bool>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub auto_space_digits: Option<Option<bool>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub text_alignment: Option<Option<oo_schema::LineTextAlignment>>,

    /// Named paragraph style reference; this is separate from direct formatting so style
    /// selection can be cleared without mutating the other presentation fields.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub named_style: Option<Option<ParagraphStyleRef>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub page_break_before: Option<Option<bool>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub keep_lines: Option<Option<bool>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub word_break: Option<Option<bool>>,
}

/// A half-open Unicode scalar range in a block's RichText.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TextRange {
    pub start: usize,
    pub end: usize,
}

/// Canonical target for a text-range style patch inside one stable table
/// cell. Keeping the target as one value prevents the engine's private write
/// boundary from drifting into an unstructured list of coordinates.
#[derive(Debug, Clone, PartialEq)]
struct TableCellInlineRangePatch {
    block_id: BlockId,
    row_id: String,
    cell_id: String,
    range: TextRange,
    patch: InlineStylePatch,
}

impl TextRange {
    fn validate(&self, text_len: usize) -> Result<(), DocumentEngineError> {
        if self.start >= self.end || self.end > text_len {
            return Err(DocumentEngineError::InvalidInlineRange {
                start: self.start,
                end: self.end,
                text_len,
            });
        }
        Ok(())
    }
}

/// Strict, tri-state patch for the supported inline presentation fields.
/// Omitted fields are untouched; `null` removes the field from selected runs.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct InlineStylePatch {
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub bold: Option<Option<bool>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub italic: Option<Option<bool>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub underline: Option<Option<bool>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub underline_style: Option<Option<oo_schema::UnderlineStyle>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub underline_color: Option<Option<String>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub double_strike: Option<Option<bool>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub enclosure: Option<Option<oo_schema::CharacterEnclosure>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub phonetic: Option<Option<String>>,
    /// A dense scalar-aligned patch. One journal entry even for long paragraphs.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub phonetic_readings: Option<Vec<Option<String>>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub font_caps: Option<Option<oo_schema::FontCaps>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub letter_spacing: Option<Option<f32>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub char_scale: Option<Option<u16>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_tri_state"
    )]
    pub snap_to_grid: Option<Option<bool>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub strikethrough: Option<Option<bool>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub font_family: Option<Option<String>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub western_font_family: Option<Option<String>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub font_size: Option<Option<f32>>,
    /// Relative change applied independently to each run in the target.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_size_step: Option<i8>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub color: Option<Option<String>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub highlight: Option<Option<String>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub shading: Option<Option<String>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub vertical_align: Option<Option<VerticalAlign>>,
    #[serde(
        default,
        deserialize_with = "deserialize_tri_state",
        skip_serializing_if = "Option::is_none"
    )]
    pub link: Option<Option<InlineLink>>,
}

impl InlineStylePatch {
    /// Reset character presentation, retaining the link and all paragraph/cell properties.
    pub fn clear_format() -> Self {
        Self {
            bold: Some(None),
            italic: Some(None),
            underline: Some(None),
            underline_style: Some(None),
            underline_color: Some(None),
            double_strike: Some(None),
            enclosure: Some(None),
            phonetic: Some(None),
            phonetic_readings: None,
            font_caps: Some(None),
            letter_spacing: Some(None),
            char_scale: Some(None),
            snap_to_grid: Some(None),
            strikethrough: Some(None),
            font_family: Some(None),
            western_font_family: Some(None),
            font_size: Some(None),
            color: Some(None),
            highlight: Some(None),
            shading: Some(None),
            vertical_align: Some(None),
            link: None,
            font_size_step: None,
        }
    }

    fn is_empty(&self) -> bool {
        self.bold.is_none()
            && self.italic.is_none()
            && self.underline.is_none()
            && self.underline_style.is_none()
            && self.underline_color.is_none()
            && self.double_strike.is_none()
            && self.enclosure.is_none()
            && self.phonetic.is_none()
            && self.phonetic_readings.is_none()
            && self.font_caps.is_none()
            && self.letter_spacing.is_none()
            && self.char_scale.is_none()
            && self.snap_to_grid.is_none()
            && self.strikethrough.is_none()
            && self.font_family.is_none()
            && self.western_font_family.is_none()
            && self.font_size.is_none()
            && self.font_size_step.is_none()
            && self.color.is_none()
            && self.highlight.is_none()
            && self.shading.is_none()
            && self.vertical_align.is_none()
            && self.link.is_none()
    }

    fn validate_range(&self, range: &TextRange) -> Result<(), DocumentEngineError> {
        self.validate()?;
        if self
            .phonetic_readings
            .as_ref()
            .is_some_and(|items| items.len() != range.end.saturating_sub(range.start))
        {
            return Err(DocumentEngineError::InvalidInlinePatch(
                "读音数量与选区长度不匹配".into(),
            ));
        }
        Ok(())
    }

    /// Validate an inline patch independently before storing a proposed edit.
    pub fn validate(&self) -> Result<(), DocumentEngineError> {
        oo_schema::validate_character_metrics(
            self.letter_spacing.flatten(),
            self.char_scale.flatten(),
        )
        .map_err(|e| DocumentEngineError::InvalidInlinePatch(e.to_string()))?;
        if let Some(Some(link)) = &self.link {
            link.validate()?;
        }
        if self.is_empty() {
            return Err(DocumentEngineError::InvalidInlinePatch(
                "至少设置或清除一个行内样式字段".into(),
            ));
        }
        if self
            .phonetic
            .as_ref()
            .and_then(|v| v.as_deref())
            .is_some_and(|v| !oo_schema::valid_phonetic(v))
        {
            return Err(DocumentEngineError::InvalidInlinePatch("注音无效".into()));
        }
        if let Some(readings) = &self.phonetic_readings {
            if self.phonetic.is_some()
                || readings.is_empty()
                || readings
                    .iter()
                    .flatten()
                    .any(|s| !oo_schema::valid_phonetic(s))
            {
                return Err(DocumentEngineError::InvalidInlinePatch(
                    "逐字注音无效".into(),
                ));
            }
        }
        if let Some(step) = self.font_size_step {
            if !matches!(step, -1 | 1) || self.font_size.is_some() {
                return Err(DocumentEngineError::InvalidInlinePatch(
                    "fontSizeStep 只能为 -1 或 1，不能与 fontSize 同时使用".into(),
                ));
            }
        }
        // fontFamily 是自由 CSS 栈字符串，不参与颜色校验。
        if [&self.font_family, &self.western_font_family]
            .into_iter()
            .flatten()
            .flatten()
            .any(|text| text.trim().is_empty())
        {
            return Err(DocumentEngineError::InvalidInlinePatch(
                "fontFamily / westernFontFamily 不能是空字符串".into(),
            ));
        }
        for (name, value) in [
            ("color", &self.color),
            ("highlight", &self.highlight),
            ("shading", &self.shading),
            ("underlineColor", &self.underline_color),
        ] {
            if value
                .as_ref()
                .and_then(|item| item.as_ref())
                .is_some_and(|text| text.trim().is_empty())
            {
                return Err(DocumentEngineError::InvalidInlinePatch(format!(
                    "{name} 不能是空字符串"
                )));
            }
            if value
                .as_ref()
                .and_then(|item| item.as_ref())
                .is_some_and(|text| Color::new(text.clone()).is_err())
            {
                return Err(DocumentEngineError::InvalidInlinePatch(format!(
                    "{name} 必须是合法的 hex/rgb 颜色"
                )));
            }
        }
        if self
            .font_size
            .as_ref()
            .and_then(|value| value.as_ref())
            .is_some_and(|number| !number.is_finite() || *number <= 0.0 || *number > 512.0)
        {
            return Err(DocumentEngineError::InvalidInlinePatch(
                "fontSize 必须大于 0 且不超过 512".into(),
            ));
        }
        Ok(())
    }
}

impl BlockPresentationPatch {
    fn validate(&self) -> Result<(), DocumentEngineError> {
        if self
            .indent_start
            .flatten()
            .is_some_and(|v| !(-20.0..=20.0).contains(&v))
            || self
                .indent_end
                .flatten()
                .is_some_and(|v| !(-20.0..=1000.).contains(&v))
        {
            return Err(DocumentEngineError::InvalidBlockPresentation(
                "indentStart 或 indentEnd 超出缩进范围".into(),
            ));
        }
        if [self.spacing_before, self.spacing_after]
            .into_iter()
            .flatten()
            .flatten()
            .any(|s| !s.valid())
        {
            return Err(DocumentEngineError::InvalidBlockPresentation(
                "段前或段后间距无效".into(),
            ));
        }
        for (name, value) in [
            ("firstLineIndent", &self.first_line_indent),
            ("hangingIndent", &self.hanging_indent),
        ] {
            if value
                .as_ref()
                .and_then(|item| item.as_ref())
                .is_some_and(|number| !number.is_finite() || *number < 0.0)
            {
                return Err(DocumentEngineError::InvalidBlockPresentation(format!(
                    "{name} 必须是非负有限数"
                )));
            }
        }
        if self.outline_level.flatten().is_some_and(|level| level > 9) {
            return Err(DocumentEngineError::InvalidBlockPresentation(
                "大纲级别必须为正文或 1 至 9 级".into(),
            ));
        }
        if self
            .line_height
            .as_ref()
            .and_then(|value| value.as_ref())
            .is_some_and(|number| !number.valid())
        {
            return Err(DocumentEngineError::InvalidBlockPresentation(
                "行距倍数或磅值超出可用范围".into(),
            ));
        }
        if self
            .named_style
            .as_ref()
            .and_then(|value| value.as_ref())
            .is_some_and(|style| style.name.trim().is_empty() || style.name.chars().count() > 256)
        {
            return Err(DocumentEngineError::InvalidBlockPresentation(
                "namedStyle.name 必须是 1 到 256 个字符".into(),
            ));
        }
        Ok(())
    }
}

/// 持有已校验模型和服务端/engine revision 的纯结构状态。
#[derive(Debug, Clone, PartialEq)]
pub struct DocumentEngine {
    store: BlockStore,
    revision: u64,
    journal: MutationJournal,
}

#[derive(Debug, Default)]
struct ChangeTracker {
    changed_blocks: HashSet<BlockId>,
    changed_containers: HashSet<BlockId>,
    structure_changed: bool,
    deleted_blocks: HashSet<BlockId>,
    deleted_root_positions: HashMap<BlockId, usize>,
    edited_text_blocks: HashSet<BlockId>,
}

impl DocumentEngine {
    pub fn new(model: DocumentModel, revision: u64) -> Result<Self, DocumentEngineError> {
        Ok(Self {
            store: BlockStore::new(model)?,
            revision,
            journal: MutationJournal::default(),
        })
    }

    pub fn model(&self) -> &DocumentModel {
        self.store.model()
    }

    /// Reads one canonical block through the indexed BlockId lookup.
    ///
    /// Browser callers use this after a ChangeSet has identified an invalidated block. Keeping
    /// the lookup in the engine avoids rebuilding a second BlockId index in the WASM adapter.
    pub fn read_block(&self, block_id: &str) -> Result<&DocumentBlock, DocumentEngineError> {
        self.store.block(block_id)
    }

    /// Reads changed blocks in the requested order through one engine-side batch.
    ///
    /// The batch is intentionally read-only and does not return a snapshot. It exists to keep
    /// the WASM boundary at one JSON crossing for a ChangeSet with multiple invalidated blocks.
    pub fn read_blocks<'a>(
        &'a self,
        block_ids: &[BlockId],
    ) -> Result<Vec<&'a DocumentBlock>, DocumentEngineError> {
        block_ids.iter().map(|id| self.read_block(id)).collect()
    }

    pub fn revision(&self) -> u64 {
        self.revision
    }

    pub fn journal(&self) -> &MutationJournal {
        &self.journal
    }

    /// Executes a semantic command batch directly against the live BlockStore and records inverses
    /// in a local journal. Any failed command (including final schema validation) replays that journal in
    /// reverse order, so the live model and indexes remain unchanged without cloning the model.
    pub fn execute(
        &mut self,
        batch: DocumentCommandBatch,
    ) -> Result<ChangeSet, DocumentEngineError> {
        if batch.commands.is_empty() {
            return Err(DocumentEngineError::EmptyTransaction);
        }
        if batch.base_revision != self.revision {
            return Err(DocumentEngineError::RevisionConflict {
                expected: self.revision,
                actual: batch.base_revision,
            });
        }
        // Avoid mutating and then rolling back a transaction that can never receive a revision.
        let revision = self
            .revision
            .checked_add(1)
            .ok_or(DocumentEngineError::RevisionOverflow)?;

        let mut journal = Vec::new();
        let mut changes = ChangeTracker::default();
        for command in batch.commands {
            let result = self.apply_command(command, &mut journal, &mut changes);
            if let Err(error) = result {
                self.rollback(&journal);
                return Err(error);
            }
        }

        self.reconcile_page_semantics_after_batch(&mut journal, &mut changes);

        if let Err(error) = self.store.model.validate() {
            self.rollback(&journal);
            return Err(error.into());
        }
        let mut mutations = journal;
        mutations.shrink_to_fit();
        self.journal.push(mutations.clone());
        self.revision = revision;
        let mut changed_blocks: Vec<_> = changes.changed_blocks.into_iter().collect();
        let mut changed_containers: Vec<_> = changes.changed_containers.into_iter().collect();
        changed_blocks.sort();
        changed_containers.sort();
        Ok(ChangeSet {
            revision,
            changed_blocks,
            changed_containers,
            structure_changed: changes.structure_changed,
            mutations,
        })
    }

    /// Reverses the latest committed transaction. Undo is an engine operation rather than a
    /// frontend-side synthetic transaction, so the exact mutation journal (including nested
    /// subtree records) remains the source of truth.
    pub fn undo(&mut self) -> Result<ChangeSet, DocumentEngineError> {
        let revision = self.next_revision()?;
        let entry = self
            .journal
            .pop_undo()
            .ok_or(DocumentEngineError::NothingToUndo)?;
        let inverse: Vec<Mutation> = entry.iter().rev().map(Mutation::inverse).collect();
        for mutation in entry.iter().rev() {
            self.apply_inverse(mutation);
        }
        if let Err(error) = self.store.model.validate() {
            // A valid committed journal should never fail here. Replaying forward restores the
            // pre-undo state without cloning the full document, and the history entry is put back.
            for mutation in &entry {
                self.apply_forward(mutation);
            }
            self.journal.restore_undo(entry);
            return Err(error.into());
        }
        self.journal.push_redo(entry);
        self.revision = revision;
        Ok(self.change_set(revision, inverse))
    }

    /// Reapplies the latest undone transaction, generating a fresh mutation sequence against the
    /// current model so positions and deleted subtree snapshots are accurate.
    pub fn redo(&mut self) -> Result<ChangeSet, DocumentEngineError> {
        let revision = self.next_revision()?;
        let entry = self
            .journal
            .pop_redo()
            .ok_or(DocumentEngineError::NothingToRedo)?;
        let mut applied = Vec::new();
        let mut changes = ChangeTracker::default();
        for mutation in &entry {
            if let Mutation::SetReferences { after, .. } = mutation {
                let before = self.store.model.references.clone();
                self.store.model.references = (**after).clone();
                applied.push(Mutation::SetReferences {
                    before: Box::new(before),
                    after: after.clone(),
                });
                changes.structure_changed = true;
                continue;
            }
            if let Mutation::SetPageSemantics { after, .. } = mutation {
                let before = self.store.model.page_semantics.clone();
                if before != **after {
                    self.store.model.page_semantics = (**after).clone();
                    applied.push(Mutation::SetPageSemantics {
                        before: Box::new(before),
                        after: after.clone(),
                    });
                    changes.structure_changed = true;
                }
                continue;
            }
            if let Mutation::Update {
                block_id, after, ..
            } = mutation
            {
                let before = self.store.block(block_id)?.clone();
                *self.store.block_mut(block_id)? = (**after).clone();
                applied.push(Mutation::Update {
                    block_id: block_id.clone(),
                    before: Box::new(before),
                    after: Box::new((**after).clone()),
                });
                changes.changed_blocks.insert(block_id.clone());
                continue;
            }
            let Some(command) = mutation_to_command(mutation) else {
                self.rollback(&applied);
                self.journal.restore_redo(entry);
                return Err(DocumentEngineError::InvalidHistoryMutation);
            };
            if let Err(error) = self.apply_command(command, &mut applied, &mut changes) {
                self.rollback(&applied);
                self.journal.restore_redo(entry);
                return Err(error);
            }
        }
        if let Err(error) = self.store.model.validate() {
            self.rollback(&applied);
            self.journal.restore_redo(entry);
            return Err(error.into());
        }
        self.journal.push_undo(applied.clone());
        self.revision = revision;
        Ok(self.change_set(revision, applied))
    }

    fn next_revision(&self) -> Result<u64, DocumentEngineError> {
        self.revision
            .checked_add(1)
            .ok_or(DocumentEngineError::RevisionOverflow)
    }

    fn change_set(&self, revision: u64, mutations: Vec<Mutation>) -> ChangeSet {
        let mut changes = ChangeTracker::default();
        summarize_mutations(&mut changes, &mutations);
        let mut changed_blocks: Vec<_> = changes.changed_blocks.into_iter().collect();
        let mut changed_containers: Vec<_> = changes.changed_containers.into_iter().collect();
        changed_blocks.sort();
        changed_containers.sort();
        ChangeSet {
            revision,
            changed_blocks,
            changed_containers,
            structure_changed: changes.structure_changed,
            mutations,
        }
    }

    fn apply_command(
        &mut self,
        command: DocumentCommand,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        match command {
            DocumentCommand::UpsertBookmark { bookmark } => {
                self.store.block(&bookmark.block_id)?;
                let before = self.store.model.references.clone();
                let items = &mut self.store.model.references.bookmarks;
                if let Some(old) = items.iter_mut().find(|value| value.id == bookmark.id) {
                    *old = bookmark;
                } else {
                    items.push(bookmark);
                }
                journal.push(Mutation::SetReferences {
                    before: Box::new(before),
                    after: Box::new(self.store.model.references.clone()),
                });
                changes.structure_changed = true;
                Ok(())
            }
            DocumentCommand::DeleteBookmark { id } => {
                let before = self.store.model.references.clone();
                self.store
                    .model
                    .references
                    .bookmarks
                    .retain(|item| item.id != id);
                journal.push(Mutation::SetReferences {
                    before: Box::new(before),
                    after: Box::new(self.store.model.references.clone()),
                });
                changes.structure_changed = true;
                Ok(())
            }
            DocumentCommand::UpsertCaption { caption } => {
                self.store.block(&caption.block_id)?;
                self.store.block(&caption.target_block_id)?;
                let before = self.store.model.references.clone();
                let items = &mut self.store.model.references.captions;
                if let Some(old) = items.iter_mut().find(|value| value.id == caption.id) {
                    *old = caption;
                } else {
                    items.push(caption);
                }
                journal.push(Mutation::SetReferences {
                    before: Box::new(before),
                    after: Box::new(self.store.model.references.clone()),
                });
                changes.structure_changed = true;
                Ok(())
            }
            DocumentCommand::DeleteCaption { id } => {
                let before = self.store.model.references.clone();
                self.store
                    .model
                    .references
                    .captions
                    .retain(|item| item.id != id);
                journal.push(Mutation::SetReferences {
                    before: Box::new(before),
                    after: Box::new(self.store.model.references.clone()),
                });
                changes.structure_changed = true;
                Ok(())
            }
            DocumentCommand::UpsertCrossReference { reference } => {
                self.store.block(&reference.block_id)?;
                if oo_schema::resolve_document_reference(
                    &self.store.model,
                    &reference.target_id,
                    &reference.display,
                )
                .is_none()
                {
                    return Err(DocumentEngineError::InvalidBlockPresentation(
                        "引用目标不存在".into(),
                    ));
                }
                let before = self.store.model.references.clone();
                let items = &mut self.store.model.references.cross_references;
                if let Some(old) = items.iter_mut().find(|value| value.id == reference.id) {
                    *old = reference;
                } else {
                    items.push(reference);
                }
                journal.push(Mutation::SetReferences {
                    before: Box::new(before),
                    after: Box::new(self.store.model.references.clone()),
                });
                changes.structure_changed = true;
                Ok(())
            }
            DocumentCommand::DeleteCrossReference { id } => {
                let before = self.store.model.references.clone();
                self.store
                    .model
                    .references
                    .cross_references
                    .retain(|item| item.id != id);
                journal.push(Mutation::SetReferences {
                    before: Box::new(before),
                    after: Box::new(self.store.model.references.clone()),
                });
                changes.structure_changed = true;
                Ok(())
            }
            DocumentCommand::InsertBlock {
                block,
                parent_id,
                index,
            } => self.insert_block(block, parent_id, index, journal, changes),
            DocumentCommand::InsertQuote {
                block_id,
                content,
                parent_id,
                index,
            } => self.insert_semantic_block(
                DocumentBlock {
                    id: block_id,
                    kind: DocumentBlockKind::Quote,
                    presentation: BlockPresentation::default(),
                    content: Some(content),
                    children: Vec::new(),
                    data: BlockData::None,
                },
                parent_id,
                index,
                journal,
                changes,
            ),
            DocumentCommand::InsertTodo {
                block_id,
                content,
                checked,
                parent_id,
                index,
            } => self.insert_semantic_block(
                DocumentBlock {
                    id: block_id,
                    kind: DocumentBlockKind::Todo,
                    presentation: BlockPresentation::default(),
                    content: Some(content),
                    children: Vec::new(),
                    data: BlockData::Todo(TodoBlock { checked }),
                },
                parent_id,
                index,
                journal,
                changes,
            ),
            DocumentCommand::InsertLink {
                block_id,
                content,
                url,
                parent_id,
                index,
            } => {
                validate_link_url(&url)?;
                self.insert_semantic_block(
                    DocumentBlock {
                        id: block_id,
                        kind: DocumentBlockKind::Link,
                        presentation: BlockPresentation::default(),
                        content: Some(content),
                        children: Vec::new(),
                        data: BlockData::Link(LinkBlock { url }),
                    },
                    parent_id,
                    index,
                    journal,
                    changes,
                )
            }
            DocumentCommand::InsertAttachment {
                block_id,
                attachment,
                parent_id,
                index,
            } => self.insert_semantic_block(
                DocumentBlock {
                    id: block_id,
                    kind: DocumentBlockKind::Attachment,
                    presentation: BlockPresentation::default(),
                    content: None,
                    children: Vec::new(),
                    data: BlockData::Attachment(attachment),
                },
                parent_id,
                index,
                journal,
                changes,
            ),
            DocumentCommand::InsertDivider {
                block_id,
                parent_id,
                index,
            } => self.insert_semantic_block(
                DocumentBlock {
                    id: block_id,
                    kind: DocumentBlockKind::Divider,
                    presentation: BlockPresentation::default(),
                    content: None,
                    children: Vec::new(),
                    data: BlockData::None,
                },
                parent_id,
                index,
                journal,
                changes,
            ),
            DocumentCommand::SetBlockPresentation { block_id, patch } => {
                self.set_block_presentation(block_id, patch, journal, changes)
            }
            DocumentCommand::PatchInlineRange {
                block_id,
                range,
                patch,
            } => self.patch_inline_range(block_id, range, patch, journal, changes),
            DocumentCommand::DeleteBlock { block_id } => {
                self.delete_block(&block_id, journal, changes)
            }
            DocumentCommand::ResetBlock { block_id } => {
                self.reset_block(block_id, journal, changes)
            }
            DocumentCommand::MoveBlock {
                block_id,
                parent_id,
                index,
            } => self.move_block(block_id, parent_id, index, journal, changes),
            DocumentCommand::SetPageSetup { page_setup } => {
                let before = self.store.model.page_setup.clone();
                self.store.model.page_setup = page_setup.clone();
                journal.push(Mutation::SetPageSetup {
                    before,
                    after: page_setup,
                });
                changes.structure_changed = true;
                Ok(())
            }
            DocumentCommand::SetDefaultTabStop { twips } => {
                let before = self.store.model.page_semantics.clone();
                self.store.model.page_semantics.default_tab_stop_twips = twips;
                self.record_page_semantics(before, journal, changes);
                Ok(())
            }
            DocumentCommand::SetPageAppearance { appearance } => {
                let before = self.store.model.page_semantics.clone();
                self.store.model.page_semantics.appearance = appearance;
                self.record_page_semantics(before, journal, changes);
                Ok(())
            }
            DocumentCommand::UpsertSection { section, index } => {
                self.upsert_section(section, index, journal, changes)
            }
            DocumentCommand::DeleteSection { section_id } => {
                self.delete_section(&section_id, journal, changes)
            }
            DocumentCommand::UpsertNote { note_kind, note } => {
                self.upsert_note(note_kind, note, journal, changes)
            }
            DocumentCommand::DeleteNote { note_kind, note_id } => {
                self.delete_note(note_kind, &note_id, journal, changes)
            }
            DocumentCommand::FormatTableCells {
                block_id,
                selection,
                patch,
            } => self.format_table_cells(block_id, selection, patch, journal, changes),
            DocumentCommand::SetTableBorders {
                block_id,
                selection,
                patch,
            } => self.set_table_borders(block_id, selection, patch, journal, changes),
            DocumentCommand::ApplyTableBorderPreset {
                block_id,
                selection,
                preset,
                border,
            } => self
                .apply_table_border_preset(block_id, selection, preset, border, journal, changes),
            DocumentCommand::SetTodoChecked { block_id, checked } => {
                self.set_todo_checked(block_id, checked, journal, changes)
            }
            DocumentCommand::ConvertToLink { block_id, url } => {
                self.convert_to_link(block_id, url, journal, changes)
            }
            DocumentCommand::SetLinkTarget { block_id, url } => {
                self.set_link_target(block_id, url, journal, changes)
            }
            DocumentCommand::SetCodeConfig { block_id, config } => {
                self.set_code_config(block_id, config, journal, changes)
            }
            DocumentCommand::SetExtensionData { block_id, data } => {
                self.set_extension_data(block_id, data, journal, changes)
            }
            DocumentCommand::SetImageConfig { block_id, patch } => {
                self.set_image_config(block_id, patch, journal, changes)
            }
            DocumentCommand::ReplaceBlockText { block_id, content } => {
                self.replace_block_text(block_id, content, journal, changes)
            }
            DocumentCommand::ReplaceAllText {
                query,
                replacement,
                options,
            } => self.replace_all_text(query, replacement, options, journal, changes),
            DocumentCommand::ReplaceTextMatch {
                target,
                range,
                query,
                replacement,
                options,
            } => self.replace_text_match(
                target,
                range,
                query,
                replacement,
                options,
                journal,
                changes,
            ),
            DocumentCommand::ConvertBlock { block_id, kind } => {
                self.convert_block(block_id, kind, journal, changes)
            }
            DocumentCommand::ReplaceTableCellText {
                block_id,
                row_id,
                cell_id,
                content,
                images,
            } => self.replace_table_cell_text(
                block_id,
                row_id,
                cell_id,
                (content, images),
                journal,
                changes,
            ),
            DocumentCommand::PatchTableCellInlineRange {
                block_id,
                row_id,
                cell_id,
                range,
                patch,
            } => self.patch_table_cell_inline_range(
                TableCellInlineRangePatch {
                    block_id,
                    row_id,
                    cell_id,
                    range,
                    patch,
                },
                journal,
                changes,
            ),
            DocumentCommand::InsertTableRow {
                block_id,
                index,
                row,
            } => self.insert_table_row(block_id, index, row, journal, changes),
            DocumentCommand::InsertTableColumn {
                block_id,
                index,
                column,
                cells,
            } => self.insert_table_column(block_id, index, column, cells, journal, changes),
            DocumentCommand::DeleteTableRow { block_id, row_id } => {
                self.delete_table_row(block_id, row_id, journal, changes)
            }
            DocumentCommand::DeleteTableColumn {
                block_id,
                column_id,
            } => self.delete_table_column(block_id, column_id, journal, changes),
            DocumentCommand::SetTableColumnWidth {
                block_id,
                column_id,
                width,
            } => self.set_table_column_width(block_id, column_id, width, journal, changes),
            DocumentCommand::SetTableRowHeight {
                block_id,
                row_id,
                height,
            } => self.set_table_row_height(block_id, row_id, height, journal, changes),
            DocumentCommand::MergeTableCells { block_id, range } => {
                self.merge_table_cells(block_id, range, journal, changes)
            }
            DocumentCommand::SplitTableCells { block_id, range } => {
                self.split_table_cells(block_id, range, journal, changes)
            }
        }
    }

    fn record_page_semantics(
        &mut self,
        before: DocumentPageSemantics,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) {
        journal.push(Mutation::SetPageSemantics {
            before: Box::new(before),
            after: Box::new(self.store.model.page_semantics.clone()),
        });
        changes.structure_changed = true;
    }

    fn upsert_section(
        &mut self,
        section: DocumentSection,
        index: usize,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.model.page_semantics.clone();
        let sections = &mut self.store.model.page_semantics.sections;
        let existing = sections.iter().position(|item| item.id == section.id);
        let target_len = sections.len() - usize::from(existing.is_some());
        if index > target_len {
            return Err(DocumentEngineError::InvalidIndex {
                index,
                len: target_len,
            });
        }
        if let Some(position) = existing {
            sections.remove(position);
        }
        sections.insert(index, section);
        self.record_page_semantics(before, journal, changes);
        Ok(())
    }

    fn delete_section(
        &mut self,
        section_id: &str,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.model.page_semantics.clone();
        let sections = &mut self.store.model.page_semantics.sections;
        let Some(position) = sections.iter().position(|item| item.id == section_id) else {
            return Err(DocumentEngineError::MissingSection(section_id.to_owned()));
        };
        sections.remove(position);
        self.record_page_semantics(before, journal, changes);
        Ok(())
    }

    fn upsert_note(
        &mut self,
        note_kind: DocumentNoteKind,
        note: DocumentNote,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.model.page_semantics.clone();
        let notes = match note_kind {
            DocumentNoteKind::Footnote => &mut self.store.model.page_semantics.footnotes,
            DocumentNoteKind::Endnote => &mut self.store.model.page_semantics.endnotes,
        };
        if let Some(current) = notes.iter_mut().find(|item| item.id == note.id) {
            *current = note;
        } else {
            notes.push(note);
        }
        self.record_page_semantics(before, journal, changes);
        Ok(())
    }

    fn delete_note(
        &mut self,
        note_kind: DocumentNoteKind,
        note_id: &str,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.model.page_semantics.clone();
        let notes = match note_kind {
            DocumentNoteKind::Footnote => &mut self.store.model.page_semantics.footnotes,
            DocumentNoteKind::Endnote => &mut self.store.model.page_semantics.endnotes,
        };
        let Some(position) = notes.iter().position(|item| item.id == note_id) else {
            return Err(DocumentEngineError::MissingNote(note_id.to_owned()));
        };
        notes.remove(position);
        self.record_page_semantics(before, journal, changes);
        Ok(())
    }

    /// Reconciles page semantics once all commands in a batch have executed.
    ///
    /// Running after the command loop lets multi-command batches remap or delete notes/sections
    /// in place (preserving original note ordering), while guaranteeing that standalone block
    /// deletions or text shortenings never leave dangling footnote/endnote/section references.
    fn reconcile_page_semantics_after_batch(
        &mut self,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) {
        if changes.deleted_blocks.is_empty() && changes.edited_text_blocks.is_empty() {
            return;
        }
        let still_deleted: HashSet<&str> = changes
            .deleted_blocks
            .iter()
            .map(String::as_str)
            .filter(|id| !self.store.index.positions.contains_key(*id))
            .collect();
        let before = self.store.model.page_semantics.clone();
        let mut modified = false;

        if !still_deleted.is_empty() {
            let fn_before = self.store.model.page_semantics.footnotes.len();
            self.store
                .model
                .page_semantics
                .footnotes
                .retain(|note| !still_deleted.contains(note.anchor.block_id.as_str()));
            if self.store.model.page_semantics.footnotes.len() != fn_before {
                modified = true;
            }

            let en_before = self.store.model.page_semantics.endnotes.len();
            self.store
                .model
                .page_semantics
                .endnotes
                .retain(|note| !still_deleted.contains(note.anchor.block_id.as_str()));
            if self.store.model.page_semantics.endnotes.len() != en_before {
                modified = true;
            }

            let mut claimed_starts: HashSet<String> = self
                .store
                .model
                .page_semantics
                .sections
                .iter()
                .filter(|section| !still_deleted.contains(section.start_block_id.as_str()))
                .map(|section| section.start_block_id.clone())
                .collect();
            let root = &self.store.model.root;
            let deleted_roots = &changes.deleted_root_positions;
            self.store
                .model
                .page_semantics
                .sections
                .retain_mut(|section| {
                    if !still_deleted.contains(section.start_block_id.as_str()) {
                        return true;
                    }
                    modified = true;
                    if let Some(&old_index) = deleted_roots.get(&section.start_block_id) {
                        if let Some(next_id) = root.get(old_index) {
                            if claimed_starts.insert(next_id.clone()) {
                                section.start_block_id = next_id.clone();
                                return true;
                            }
                        }
                    }
                    false
                });
        }

        if !changes.edited_text_blocks.is_empty() {
            for note in self
                .store
                .model
                .page_semantics
                .footnotes
                .iter_mut()
                .chain(self.store.model.page_semantics.endnotes.iter_mut())
            {
                if note.anchor.row_id.is_some()
                    || note.anchor.cell_id.is_some()
                    || !changes.edited_text_blocks.contains(&note.anchor.block_id)
                {
                    continue;
                }
                let Some(max_len) = self
                    .store
                    .index
                    .positions
                    .get(&note.anchor.block_id)
                    .and_then(|&pos| self.store.model.blocks.get(pos))
                    .and_then(|block| block.content.as_ref())
                    .map(|content| content.text.chars().count())
                else {
                    continue;
                };
                let next_start = note.anchor.start.min(max_len);
                let next_end = note.anchor.end.min(max_len);
                if next_start != note.anchor.start || next_end != note.anchor.end {
                    note.anchor.start = next_start;
                    note.anchor.end = next_end;
                    modified = true;
                }
            }
        }

        if modified {
            self.record_page_semantics(before, journal, changes);
        }
    }

    fn set_todo_checked(
        &mut self,
        block_id: BlockId,
        checked: bool,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        if current.kind != DocumentBlockKind::Todo {
            return Err(DocumentEngineError::NotTodoBlock(block_id));
        }
        let BlockData::Todo(todo) = &mut current.data else {
            return Err(DocumentEngineError::NotTodoBlock(block_id));
        };
        todo.checked = checked;
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn insert_semantic_block(
        &mut self,
        block: DocumentBlock,
        parent_id: Option<BlockId>,
        index: usize,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        self.insert_block(block, parent_id, index, journal, changes)
    }

    fn set_block_presentation(
        &mut self,
        block_id: BlockId,
        patch: BlockPresentationPatch,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        patch.validate()?;
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        apply_block_presentation_patch(&mut current.presentation, patch);
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn patch_inline_range(
        &mut self,
        block_id: BlockId,
        range: TextRange,
        patch: InlineStylePatch,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        patch.validate_range(&range)?;
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let Some(content) = current.content.as_mut() else {
            return Err(DocumentEngineError::NotTextBlock(block_id));
        };
        let text_len = content.text.chars().count();
        range.validate(text_len)?;
        patch_rich_text_runs(content, range, patch);
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn convert_to_link(
        &mut self,
        block_id: BlockId,
        url: String,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        validate_link_url(&url)?;
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        if current.content.is_none() {
            return Err(DocumentEngineError::NotTextBlock(block_id));
        }
        current.kind = DocumentBlockKind::Link;
        current.data = BlockData::Link(LinkBlock { url });
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn set_link_target(
        &mut self,
        block_id: BlockId,
        url: String,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        validate_link_url(&url)?;
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        if current.kind != DocumentBlockKind::Link {
            return Err(DocumentEngineError::NotLinkBlock(block_id));
        }
        let BlockData::Link(link) = &mut current.data else {
            return Err(DocumentEngineError::NotLinkBlock(block_id));
        };
        link.url = url;
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn set_code_config(
        &mut self,
        block_id: BlockId,
        config: CodeBlockConfig,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        if current.kind != DocumentBlockKind::Code {
            return Err(DocumentEngineError::NotCodeBlock(block_id));
        }
        let BlockData::Code(current_config) = &mut current.data else {
            return Err(DocumentEngineError::NotCodeBlock(block_id));
        };
        *current_config = config;
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn set_extension_data(
        &mut self,
        block_id: BlockId,
        data: BlockExtension,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let expected_type_id = match &current.kind {
            DocumentBlockKind::Extension { type_id } => type_id.as_str(),
            _ => return Err(DocumentEngineError::NotExtensionBlock(block_id)),
        };
        if data.type_id.trim().is_empty()
            || data.type_id.chars().count() > 128
            || data.type_id != expected_type_id
        {
            return Err(DocumentEngineError::NotExtensionBlock(block_id));
        }
        if data.type_id == "oo.control" {
            data.prompt_formatting()?;
        }
        current.data = BlockData::Extension(data);
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn set_image_config(
        &mut self,
        block_id: BlockId,
        patch: ImageBlockPatch,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        if patch == ImageBlockPatch::default() {
            return Ok(());
        }
        let before = self.store.block(&block_id)?.clone();
        let mut after = before.clone();
        if after.kind != DocumentBlockKind::Image {
            return Err(DocumentEngineError::NotImageBlock(block_id));
        }
        let BlockData::Image(image) = &mut after.data else {
            return Err(DocumentEngineError::NotImageBlock(block_id));
        };
        // A patch may reject a later field after modifying earlier fields.
        // Validate the complete candidate before touching the live store.
        apply_image_patch(image, patch, &block_id)?;
        *self.store.block_mut(&block_id)? = after.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn replace_block_text(
        &mut self,
        block_id: BlockId,
        content: RichText,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        if current.content.is_none() {
            return Err(DocumentEngineError::NotTextBlock(block_id));
        }
        current.content = Some(content);
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id.clone());
        changes.edited_text_blocks.insert(block_id);
        Ok(())
    }

    fn replace_all_text(
        &mut self,
        query: String,
        replacement: String,
        options: DocumentSearchOptions,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        if query.is_empty() {
            return Err(DocumentEngineError::EmptySearchQuery);
        }
        let matches = find_text(self.model(), &query, options);
        if matches.is_empty() {
            return Err(DocumentEngineError::NoSearchMatches);
        }
        self.replace_search_matches(&matches, &replacement, journal, changes)
    }

    #[allow(clippy::too_many_arguments)]
    fn replace_text_match(
        &mut self,
        target: DocumentTextTarget,
        range: TextRange,
        query: String,
        replacement: String,
        options: DocumentSearchOptions,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        if query.is_empty() {
            return Err(DocumentEngineError::EmptySearchQuery);
        }
        let matched = find_text(self.model(), &query, options)
            .into_iter()
            .find(|matched| {
                matched.target == target && matched.start == range.start && matched.end == range.end
            })
            .ok_or(DocumentEngineError::StaleSearchMatch)?;
        self.replace_search_matches(&[matched], &replacement, journal, changes)
    }

    fn replace_search_matches(
        &mut self,
        matches: &[search::DocumentSearchMatch],
        replacement: &str,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let mut index = 0;
        while index < matches.len() {
            let target = matches[index].target.clone();
            let end = matches[index..]
                .iter()
                .position(|matched| matched.target != target)
                .map_or(matches.len(), |offset| index + offset);
            let target_matches = &matches[index..end];
            match target {
                DocumentTextTarget::Block { block_id } => {
                    let content = self
                        .store
                        .block(&block_id)?
                        .content
                        .as_ref()
                        .ok_or_else(|| DocumentEngineError::NotTextBlock(block_id.clone()))?;
                    let content = replace_rich_text_matches(content, target_matches, replacement);
                    self.replace_block_text(block_id, content, journal, changes)?;
                }
                DocumentTextTarget::TableCell {
                    block_id,
                    row_id,
                    cell_id,
                } => {
                    let block = self.store.block(&block_id)?;
                    let BlockData::Table(table) = &block.data else {
                        return Err(DocumentEngineError::NotTableBlock(block_id));
                    };
                    let content = table
                        .rows
                        .iter()
                        .find(|row| row.id == row_id)
                        .and_then(|row| row.cells.iter().find(|cell| cell.id == cell_id))
                        .map(|cell| &cell.content)
                        .ok_or_else(|| {
                            DocumentEngineError::InvalidTableSelection(format!(
                                "不存在单元格 {cell_id}"
                            ))
                        })?;
                    let content = replace_rich_text_matches(content, target_matches, replacement);
                    self.replace_table_cell_text(
                        block_id,
                        row_id,
                        cell_id,
                        (content, None),
                        journal,
                        changes,
                    )?;
                }
            }
            index = end;
        }
        Ok(())
    }

    fn convert_block(
        &mut self,
        block_id: BlockId,
        kind: DocumentBlockKind,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        if current.content.is_none() {
            return Err(DocumentEngineError::NotTextBlock(block_id));
        }
        let data = match &kind {
            DocumentBlockKind::Paragraph
            | DocumentBlockKind::Heading { .. }
            | DocumentBlockKind::Quote
            | DocumentBlockKind::Callout => BlockData::None,
            DocumentBlockKind::Todo => match &current.data {
                BlockData::Todo(todo) => BlockData::Todo(todo.clone()),
                _ => BlockData::Todo(Default::default()),
            },
            DocumentBlockKind::Code => match &current.data {
                BlockData::Code(config) => BlockData::Code(config.clone()),
                _ => BlockData::Code(Default::default()),
            },
            DocumentBlockKind::Link
            | DocumentBlockKind::Attachment
            | DocumentBlockKind::Image
            | DocumentBlockKind::Table
            | DocumentBlockKind::Divider
            | DocumentBlockKind::Page
            | DocumentBlockKind::Columns
            | DocumentBlockKind::Column
            | DocumentBlockKind::Extension { .. }
            | DocumentBlockKind::Unknown { .. } => {
                return Err(DocumentEngineError::UnsupportedBlockConversion(block_id));
            }
        };
        current.kind = kind;
        current.data = data;
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn replace_table_cell_text(
        &mut self,
        block_id: BlockId,
        row_id: String,
        cell_id: String,
        (mut content, images): (RichText, Option<Vec<oo_schema::TableCellImage>>),
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        if current.kind != DocumentBlockKind::Table {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        }
        let BlockData::Table(table) = &mut current.data else {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        };
        let row = table
            .rows
            .iter_mut()
            .find(|row| row.id == row_id)
            .ok_or_else(|| {
                DocumentEngineError::InvalidTableSelection(format!("不存在行 {row_id}"))
            })?;
        let cell = row
            .cells
            .iter_mut()
            .find(|cell| cell.id == cell_id)
            .ok_or_else(|| {
                DocumentEngineError::InvalidTableSelection(format!("不存在单元格 {cell_id}"))
            })?;
        // Text-only edits keep the drawings in reading order. Removing just
        // one of several drawings needs an explicit list from the editor.
        if let Some(images) = images {
            cell.images = images;
        } else if !content.text.contains('\u{fffc}') {
            cell.images.clear();
        }
        if cell.content.text.is_empty() && !content.text.is_empty() && content.runs.is_empty() {
            if let Some(style) = &cell.style.default_text_style {
                content.runs.push(InlineRun {
                    start: 0,
                    end: content.text.chars().count(),
                    style: style.clone(),
                });
            }
        }
        cell.content = content;
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn patch_table_cell_inline_range(
        &mut self,
        request: TableCellInlineRangePatch,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let TableCellInlineRangePatch {
            block_id,
            row_id,
            cell_id,
            range,
            patch,
        } = request;
        patch.validate_range(&range)?;
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let BlockData::Table(table) = &mut current.data else {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        };
        let row = table
            .rows
            .iter_mut()
            .find(|row| row.id == row_id)
            .ok_or_else(|| {
                DocumentEngineError::InvalidTableSelection(format!("不存在行 {row_id}"))
            })?;
        let cell = row
            .cells
            .iter_mut()
            .find(|cell| cell.id == cell_id)
            .ok_or_else(|| {
                DocumentEngineError::InvalidTableSelection(format!("不存在单元格 {cell_id}"))
            })?;
        range.validate(cell.content.text.chars().count())?;
        if cell.content.text.is_empty() {
            let style = cell
                .style
                .default_text_style
                .get_or_insert_with(InlineStyle::default);
            apply_inline_style_patch(style, &patch);
        }
        patch_rich_text_runs(&mut cell.content, range, patch);
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn insert_table_row(
        &mut self,
        block_id: BlockId,
        index: usize,
        row: TableRow,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let BlockData::Table(table) = &mut current.data else {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        };
        if table.rows.len() >= 100
            || row.cells.len() != table.columns.len()
            || index > table.rows.len()
        {
            return Err(DocumentEngineError::InvalidTableSelection(
                "无效的表格行插入".into(),
            ));
        }
        table.rows.insert(index, row);
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn insert_table_column(
        &mut self,
        block_id: BlockId,
        index: usize,
        column: TableColumn,
        cells: Vec<TableCell>,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let BlockData::Table(table) = &mut current.data else {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        };
        if table.columns.len() >= 20
            || cells.len() != table.rows.len()
            || index > table.columns.len()
        {
            return Err(DocumentEngineError::InvalidTableSelection(
                "无效的表格列插入".into(),
            ));
        }
        table.columns.insert(index, column);
        for (row, cell) in table.rows.iter_mut().zip(cells) {
            row.cells.insert(index, cell);
        }
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn set_table_column_width(
        &mut self,
        block_id: BlockId,
        column_id: String,
        width: f32,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        if !width.is_finite() || !(32.0..=2_000.0).contains(&width) {
            return Err(DocumentEngineError::InvalidTableSelection(
                "表格列宽必须在 32 到 2000 像素之间".into(),
            ));
        }
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let BlockData::Table(table) = &mut current.data else {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        };
        let column = table
            .columns
            .iter_mut()
            .find(|column| column.id == column_id)
            .ok_or_else(|| {
                DocumentEngineError::InvalidTableSelection(format!("不存在列 {column_id}"))
            })?;
        column.width = Some(width);
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn set_table_row_height(
        &mut self,
        block_id: BlockId,
        row_id: String,
        height: f32,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        if !height.is_finite() || !(34.0..=2_000.0).contains(&height) {
            return Err(DocumentEngineError::InvalidTableSelection(
                "表格行高必须在 34 到 2000 像素之间".into(),
            ));
        }
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let BlockData::Table(table) = &mut current.data else {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        };
        let row = table
            .rows
            .iter_mut()
            .find(|row| row.id == row_id)
            .ok_or_else(|| {
                DocumentEngineError::InvalidTableSelection(format!("不存在行 {row_id}"))
            })?;
        row.height = Some(height);
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn delete_table_row(
        &mut self,
        block_id: BlockId,
        row_id: String,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let BlockData::Table(table) = &mut current.data else {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        };
        if table.rows.len() <= 1 {
            return Err(DocumentEngineError::InvalidTableSelection(
                "表格至少保留一行".into(),
            ));
        }
        let index = table
            .rows
            .iter()
            .position(|row| row.id == row_id)
            .ok_or_else(|| {
                DocumentEngineError::InvalidTableSelection(format!("不存在行 {row_id}"))
            })?;
        table.rows.remove(index);
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn delete_table_column(
        &mut self,
        block_id: BlockId,
        column_id: String,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let BlockData::Table(table) = &mut current.data else {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        };
        if table.columns.len() <= 1 {
            return Err(DocumentEngineError::InvalidTableSelection(
                "表格至少保留一列".into(),
            ));
        }
        let index = table
            .columns
            .iter()
            .position(|column| column.id == column_id)
            .ok_or_else(|| {
                DocumentEngineError::InvalidTableSelection(format!("不存在列 {column_id}"))
            })?;
        table.columns.remove(index);
        for row in &mut table.rows {
            row.cells.remove(index);
        }
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn merge_table_cells(
        &mut self,
        block_id: BlockId,
        range: TableRange,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let BlockData::Table(table) = &mut current.data else {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        };
        let grid = TableGridProjection::new(table);
        let requested_bounds = grid.merge_bounds(&range)?;
        let overlapping_ranges = table
            .merged_ranges
            .iter()
            .filter_map(|existing| {
                grid.bounds_for_range(existing)
                    .ok()
                    .filter(|bounds| requested_bounds.overlaps(*bounds))
                    .map(|bounds| (existing.clone(), bounds))
            })
            .collect::<Vec<_>>();
        if overlapping_ranges
            .iter()
            .any(|(_, existing_bounds)| !requested_bounds.contains_bounds(*existing_bounds))
        {
            return Err(DocumentEngineError::InvalidTableSelection(
                "合并范围仅覆盖已有合并区域的一部分".into(),
            ));
        }
        drop(grid);
        // A larger rectangular merge may absorb fully enclosed merged cells.
        // This preserves the table's non-overlap invariant without requiring
        // the caller to split then merge in two transactions.
        table.merged_ranges.retain(|existing| {
            !overlapping_ranges
                .iter()
                .any(|(absorbed, _)| absorbed == existing)
        });
        table.merged_ranges.push(range);
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn split_table_cells(
        &mut self,
        block_id: BlockId,
        range: TableRange,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let BlockData::Table(table) = &mut current.data else {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        };
        table_range_targets(table, &range)?;
        let Some(index) = table
            .merged_ranges
            .iter()
            .position(|existing| existing == &range)
        else {
            return Err(DocumentEngineError::InvalidTableSelection(
                "合并范围不存在".into(),
            ));
        };
        table.merged_ranges.remove(index);
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn format_table_cells(
        &mut self,
        block_id: BlockId,
        selection: TableCellSelection,
        patch: TableCellFormatPatch,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let inline_patch = if patch.text_attrs.is_empty() {
            None
        } else {
            for key in patch.text_attrs.keys() {
                if !matches!(
                    key.as_str(),
                    "bold"
                        | "italic"
                        | "underline"
                        | "underlineStyle"
                        | "underlineColor"
                        | "enclosure"
                        | "phonetic"
                        | "fontCaps"
                        | "doubleStrike"
                        | "letterSpacing"
                        | "charScale"
                        | "snapToGrid"
                        | "strikethrough"
                        | "fontFamily"
                        | "westernFontFamily"
                        | "fontSize"
                        | "fontSizeStep"
                        | "color"
                        | "highlight"
                        | "shading"
                        | "verticalAlign"
                        | "link"
                ) {
                    return Err(DocumentEngineError::InvalidInlinePatch(format!(
                        "不支持的行内样式字段: {key}"
                    )));
                }
            }
            let inline: InlineStylePatch =
                serde_json::from_value(Value::Object(patch.text_attrs.clone()))
                    .map_err(|error| DocumentEngineError::InvalidInlinePatch(error.to_string()))?;
            inline.validate()?;
            Some(inline)
        };
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let BlockData::Table(table) = &mut current.data else {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        };
        let targets = table_cell_targets(table, &selection)?;
        for (row_index, cell_index) in targets {
            let cell = &mut table.rows[row_index].cells[cell_index];
            apply_table_cell_format(cell, &patch, inline_patch.as_ref());
        }
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn set_table_borders(
        &mut self,
        block_id: BlockId,
        selection: TableCellSelection,
        patch: TableBorderPatch,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        patch.validate()?;
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let BlockData::Table(table) = &mut current.data else {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        };
        let targets = table_cell_targets(table, &selection)?;
        for (row_index, cell_index) in targets {
            let cell = &mut table.rows[row_index].cells[cell_index];
            apply_table_border_patch(cell, &patch);
        }
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn apply_table_border_preset(
        &mut self,
        block_id: BlockId,
        selection: TableCellSelection,
        preset: TableBorderPreset,
        border: Option<TableBorder>,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        validate_table_border_preset(preset, border.as_ref())?;
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        let BlockData::Table(table) = &mut current.data else {
            return Err(DocumentEngineError::NotTableBlock(block_id));
        };
        let bounds = TableGridProjection::new(table).selection_bounds(&selection)?;
        apply_table_border_preset_to_bounds(table, bounds, preset, border);
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id);
        Ok(())
    }

    fn insert_block(
        &mut self,
        block: DocumentBlock,
        parent_id: Option<BlockId>,
        index: usize,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let id = block.id.clone();
        if id.trim().is_empty() {
            return Err(DocumentEngineError::EmptyBlockId);
        }
        if self.store.index.positions.contains_key(&id) {
            return Err(DocumentEngineError::DuplicateBlock(id));
        }
        ensure_parent_exists(&self.store, parent_id.as_deref())?;
        insert_child(
            &mut self.store.model,
            &self.store.index,
            parent_id.as_deref(),
            index,
            id.clone(),
        )?;
        let position = self.store.model.blocks.len();
        self.store.model.blocks.push(block.clone());
        self.store
            .insert_position(id.clone(), position, parent_id.clone());
        journal.push(Mutation::Insert {
            block,
            parent_id: parent_id.clone(),
            index,
        });
        changes.changed_blocks.insert(id);
        if let Some(parent_id) = parent_id {
            changes.changed_blocks.insert(parent_id.clone());
            changes.changed_containers.insert(parent_id);
        }
        changes.structure_changed = true;
        Ok(())
    }

    fn delete_block(
        &mut self,
        block_id: &str,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        if self.store.model.root.len() == 1 && self.store.model.root[0] == block_id {
            return Err(DocumentEngineError::CannotDeleteLastRootBlock);
        }
        self.store.position(block_id)?;
        let (parent_id, index) = self.store.container_position(block_id)?;
        let subtree = collect_subtree(&self.store.model, &self.store.index, block_id)?;
        let subtree_set: HashSet<&str> = subtree.iter().map(String::as_str).collect();
        let mut removed: Vec<RemovedBlock> = self
            .store
            .model
            .blocks
            .iter()
            .enumerate()
            .filter(|(_, block)| subtree_set.contains(block.id.as_str()))
            .map(|(position, block)| RemovedBlock {
                position,
                block: block.clone(),
            })
            .collect();
        removed.sort_by_key(|item| item.position);
        remove_from_parent(&mut self.store.model, &self.store.index, block_id)?;
        self.store
            .model
            .blocks
            .retain(|block| !subtree_set.contains(block.id.as_str()));
        let removed_positions: Vec<_> = removed
            .iter()
            .map(|item| (item.position, item.block.id.clone()))
            .collect();
        self.store.remove_positions(&removed_positions);
        journal.push(Mutation::Delete {
            block_id: block_id.to_string(),
            removed,
            parent_id: parent_id.clone(),
            index,
        });
        changes.deleted_blocks.extend(subtree.iter().cloned());
        if parent_id.is_none() {
            changes
                .deleted_root_positions
                .insert(block_id.to_string(), index);
        }
        changes.changed_blocks.extend(subtree);
        if let Some(parent_id) = parent_id {
            changes.changed_blocks.insert(parent_id.clone());
            changes.changed_containers.insert(parent_id);
        }
        changes.structure_changed = true;
        Ok(())
    }

    fn reset_block(
        &mut self,
        block_id: BlockId,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        let before = self.store.block(&block_id)?.clone();
        let current = self.store.block_mut(&block_id)?;
        if current.content.is_none() {
            return Err(DocumentEngineError::NotTextBlock(block_id));
        }
        current.kind = DocumentBlockKind::Paragraph;
        current.presentation = BlockPresentation::default();
        current.content = Some(RichText {
            text: String::new(),
            runs: Vec::new(),
        });
        current.data = BlockData::None;
        let after = current.clone();
        journal.push(Mutation::Update {
            block_id: block_id.clone(),
            before: Box::new(before),
            after: Box::new(after),
        });
        changes.changed_blocks.insert(block_id.clone());
        changes.edited_text_blocks.insert(block_id);
        Ok(())
    }

    fn move_block(
        &mut self,
        block_id: BlockId,
        parent_id: Option<BlockId>,
        index: usize,
        journal: &mut Vec<Mutation>,
        changes: &mut ChangeTracker,
    ) -> Result<(), DocumentEngineError> {
        self.store.position(&block_id)?;
        ensure_parent_exists(&self.store, parent_id.as_deref())?;
        if parent_id.as_deref() == Some(block_id.as_str())
            || contains_descendant(
                &self.store.model,
                &self.store.index,
                &block_id,
                parent_id.as_deref(),
            )
        {
            return Err(DocumentEngineError::CannotMoveIntoDescendant {
                block_id,
                parent_id,
            });
        }
        let (old_parent, old_index) = self.store.container_position(&block_id)?;
        let destination_len =
            container_len(&self.store.model, &self.store.index, parent_id.as_deref())?;
        let max_index = if old_parent == parent_id {
            destination_len.saturating_sub(1)
        } else {
            destination_len
        };
        if index > max_index {
            return Err(DocumentEngineError::InvalidIndex {
                index,
                len: max_index,
            });
        }
        remove_from_parent(&mut self.store.model, &self.store.index, &block_id)?;
        insert_child(
            &mut self.store.model,
            &self.store.index,
            parent_id.as_deref(),
            index,
            block_id.clone(),
        )?;
        self.store
            .index
            .parents
            .insert(block_id.clone(), parent_id.clone());
        journal.push(Mutation::Move {
            block_id: block_id.clone(),
            from_parent_id: old_parent.clone(),
            from_index: old_index,
            to_parent_id: parent_id.clone(),
            to_index: index,
        });
        changes.changed_blocks.insert(block_id);
        if let Some(parent_id) = old_parent {
            changes.changed_blocks.insert(parent_id.clone());
            changes.changed_containers.insert(parent_id);
        }
        if let Some(parent_id) = parent_id {
            changes.changed_blocks.insert(parent_id.clone());
            changes.changed_containers.insert(parent_id);
        }
        changes.structure_changed = true;
        Ok(())
    }

    fn rollback(&mut self, journal: &[Mutation]) {
        for mutation in journal.iter().rev() {
            self.apply_inverse(mutation);
        }
    }

    fn apply_inverse(&mut self, mutation: &Mutation) {
        match mutation {
            Mutation::Insert { block, .. } => {
                let _ = remove_from_parent(&mut self.store.model, &self.store.index, &block.id);
                let position = self.store.index.positions.get(&block.id).copied();
                self.store.model.blocks.retain(|item| item.id != block.id);
                if let Some(position) = position {
                    self.store.remove_positions(&[(position, block.id.clone())]);
                }
            }
            Mutation::Delete {
                removed,
                parent_id,
                index,
                ..
            } => {
                self.restore_removed(removed, parent_id.as_ref(), *index);
            }
            Mutation::RemoveInserted {
                block,
                parent_id,
                index,
            } => {
                insert_child(
                    &mut self.store.model,
                    &self.store.index,
                    parent_id.as_deref(),
                    *index,
                    block.id.clone(),
                )
                .ok();
                self.store.model.blocks.push(block.clone());
                self.reindex_from_model();
            }
            Mutation::Restore {
                removed,
                parent_id,
                index,
                ..
            } => {
                for item in removed {
                    let _ = remove_from_parent(
                        &mut self.store.model,
                        &self.store.index,
                        &item.block.id,
                    );
                    self.store
                        .model
                        .blocks
                        .retain(|block| block.id != item.block.id);
                    self.store.index.positions.remove(&item.block.id);
                    self.store.index.parents.remove(&item.block.id);
                }
                let _ = (parent_id, index);
                self.reindex_positions_only();
            }
            Mutation::Update {
                block_id, before, ..
            } => {
                if let Ok(block) = self.store.block_mut(block_id) {
                    *block = (**before).clone();
                }
            }
            Mutation::Move {
                block_id,
                from_parent_id,
                from_index,
                to_parent_id,
                ..
            } => {
                let _ = remove_from_parent(&mut self.store.model, &self.store.index, block_id);
                let _ = insert_child(
                    &mut self.store.model,
                    &self.store.index,
                    from_parent_id.as_deref(),
                    *from_index,
                    block_id.clone(),
                );
                self.store
                    .index
                    .parents
                    .insert(block_id.clone(), from_parent_id.clone());
                let _ = to_parent_id;
            }
            Mutation::SetPageSetup { before, .. } => {
                self.store.model.page_setup = before.clone();
            }
            Mutation::SetReferences { before, .. } => {
                self.store.model.references = (**before).clone();
            }
            Mutation::SetPageSemantics { before, .. } => {
                self.store.model.page_semantics = (**before).clone();
            }
        }
        self.reindex_positions_only();
    }

    fn apply_forward(&mut self, mutation: &Mutation) {
        if let Mutation::Update {
            block_id, after, ..
        } = mutation
        {
            if let Ok(block) = self.store.block_mut(block_id) {
                *block = (**after).clone();
            }
            self.reindex_positions_only();
            return;
        }
        if let Mutation::SetReferences { after, .. } = mutation {
            self.store.model.references = (**after).clone();
            return;
        }
        if let Mutation::SetPageSemantics { after, .. } = mutation {
            self.store.model.page_semantics = (**after).clone();
            self.reindex_positions_only();
            return;
        }
        let Some(command) = mutation_to_command(mutation) else {
            return;
        };
        let mut journal = Vec::new();
        let mut changes = ChangeTracker::default();
        let _ = self.apply_command(command, &mut journal, &mut changes);
    }

    fn restore_removed(
        &mut self,
        removed: &[RemovedBlock],
        parent_id: Option<&BlockId>,
        index: usize,
    ) {
        let mut records = removed.to_vec();
        records.sort_by_key(|item| item.position);
        for item in &records {
            let position = item.position.min(self.store.model.blocks.len());
            for existing_position in self.store.index.positions.values_mut() {
                if *existing_position >= position {
                    *existing_position += 1;
                }
            }
            self.store.model.blocks.insert(position, item.block.clone());
            self.store
                .index
                .positions
                .insert(item.block.id.clone(), position);
            self.store.index.parents.remove(&item.block.id);
            for child in &item.block.children {
                self.store
                    .index
                    .parents
                    .insert(child.clone(), Some(item.block.id.clone()));
            }
        }
        if let Some(root) = records.first() {
            let root_id = root.block.id.clone();
            let _ = insert_child(
                &mut self.store.model,
                &self.store.index,
                parent_id.map(String::as_str),
                index,
                root_id.clone(),
            );
            self.store.index.parents.insert(root_id, parent_id.cloned());
        }
    }

    fn reindex_positions_only(&mut self) {
        for (position, block) in self.store.model.blocks.iter().enumerate() {
            self.store
                .index
                .positions
                .insert(block.id.clone(), position);
        }
    }

    fn reindex_from_model(&mut self) {
        if let Ok(index) = store::DocumentIndex::build(&self.store.model) {
            self.store.index = index;
        }
    }
}

#[derive(Debug, thiserror::Error)]
pub enum DocumentEngineError {
    #[error("command batch 不能为空")]
    EmptyTransaction,
    #[error("搜索文本不能为空")]
    EmptySearchQuery,
    #[error("没有可替换的搜索结果")]
    NoSearchMatches,
    #[error("搜索结果已过期，请刷新后重试")]
    StaleSearchMatch,
    #[error("revision 冲突：服务端是 {expected}，事务基于 {actual}")]
    RevisionConflict { expected: u64, actual: u64 },
    #[error("block id 不能为空")]
    EmptyBlockId,
    #[error("block {0} 已存在")]
    DuplicateBlock(BlockId),
    #[error("找不到 block {0}")]
    MissingBlock(BlockId),
    #[error("找不到 section {0}")]
    MissingSection(String),
    #[error("找不到 note {0}")]
    MissingNote(String),
    #[error("block {0} 不是表格")]
    NotTableBlock(BlockId),
    #[error("block {0} 不是待办事项")]
    NotTodoBlock(BlockId),
    #[error("block {0} 不是链接")]
    NotLinkBlock(BlockId),
    #[error("block {0} 不是代码块")]
    NotCodeBlock(BlockId),
    #[error("block {0} 不是匹配的扩展块")]
    NotExtensionBlock(BlockId),
    #[error("block {0} 不是图片")]
    NotImageBlock(BlockId),
    #[error("图片设置无效：{0}")]
    InvalidImageConfig(String),
    #[error("block {0} 不支持转换为链接")]
    NotTextBlock(BlockId),
    #[error("block {0} 不支持目标类型转换")]
    UnsupportedBlockConversion(BlockId),
    #[error("链接地址无效")]
    InvalidLinkUrl,
    #[error("表格选区无效：{0}")]
    InvalidTableSelection(String),
    #[error("表格边框设置无效：{0}")]
    InvalidTableBorderPatch(String),
    #[error("Block 排版设置无效：{0}")]
    InvalidBlockPresentation(String),
    #[error("行内范围无效：{start}..{end}，文本长度 {text_len}")]
    InvalidInlineRange {
        start: usize,
        end: usize,
        text_len: usize,
    },
    #[error("行内样式设置无效：{0}")]
    InvalidInlinePatch(String),
    #[error("父 block {0} 不存在")]
    MissingParent(BlockId),
    #[error("插入位置 {index} 超出当前容器长度 {len}")]
    InvalidIndex { index: usize, len: usize },
    #[error("不能把 block {block_id} 移到自己的后代 {parent_id:?} 下")]
    CannotMoveIntoDescendant {
        block_id: BlockId,
        parent_id: Option<BlockId>,
    },
    #[error("不能删除文档唯一的根 block")]
    CannotDeleteLastRootBlock,
    #[error("revision 溢出")]
    RevisionOverflow,
    #[error("没有可撤销的事务")]
    NothingToUndo,
    #[error("没有可重做的事务")]
    NothingToRedo,
    #[error("事务历史包含无法重放的 mutation")]
    InvalidHistoryMutation,
    #[error("Block Tree 校验失败：{0}")]
    Schema(#[from] SchemaValidationError),
}

impl From<TableGridQueryError> for DocumentEngineError {
    fn from(error: TableGridQueryError) -> Self {
        Self::InvalidTableSelection(error.to_string())
    }
}

fn ensure_parent_exists(
    store: &BlockStore,
    parent_id: Option<&str>,
) -> Result<(), DocumentEngineError> {
    if let Some(parent_id) = parent_id {
        store.position(parent_id)?;
    }
    Ok(())
}

fn insert_child(
    model: &mut DocumentModel,
    index_map: &store::DocumentIndex,
    parent_id: Option<&str>,
    index: usize,
    child_id: BlockId,
) -> Result<(), DocumentEngineError> {
    let children = match parent_id {
        None => &mut model.root,
        Some(parent_id) => {
            let position = index_map
                .positions
                .get(parent_id)
                .copied()
                .ok_or_else(|| DocumentEngineError::MissingParent(parent_id.to_string()))?;
            &mut model.blocks[position].children
        }
    };
    if index > children.len() {
        return Err(DocumentEngineError::InvalidIndex {
            index,
            len: children.len(),
        });
    }
    children.insert(index, child_id);
    Ok(())
}

fn container_len(
    model: &DocumentModel,
    index_map: &store::DocumentIndex,
    parent_id: Option<&str>,
) -> Result<usize, DocumentEngineError> {
    match parent_id {
        None => Ok(model.root.len()),
        Some(parent_id) => Ok(model
            .blocks
            .get(index_map.position(parent_id)?)
            .ok_or_else(|| DocumentEngineError::MissingParent(parent_id.to_string()))?
            .children
            .len()),
    }
}

fn remove_from_parent(
    model: &mut DocumentModel,
    index_map: &store::DocumentIndex,
    block_id: &str,
) -> Result<(), DocumentEngineError> {
    if let Some(index) = model.root.iter().position(|id| id == block_id) {
        model.root.remove(index);
        return Ok(());
    }
    if let Some(parent_id) = index_map.parent(block_id) {
        let position = index_map.position(&parent_id)?;
        let parent = &mut model.blocks[position];
        if let Some(index) = parent.children.iter().position(|id| id == block_id) {
            parent.children.remove(index);
            return Ok(());
        }
    }
    // A valid model cannot contain an unreachable block, so reaching here means the caller
    // supplied a malformed candidate after an earlier operation. Returning a domain error keeps
    // the transaction atomic and avoids an `unwrap` in this core path.
    Err(DocumentEngineError::MissingBlock(block_id.to_string()))
}

/// 返回 block 的直接父容器。root 没有可供布局缓存失效的实体 id，因此 root 结构变化
/// 由 `structure_changed` 表示；嵌套容器则必须进入 changed_blocks。
fn collect_subtree(
    model: &DocumentModel,
    index_map: &store::DocumentIndex,
    root: &str,
) -> Result<Vec<BlockId>, DocumentEngineError> {
    let mut result = Vec::new();
    let mut stack = vec![root.to_string()];
    while let Some(id) = stack.pop() {
        let position = index_map.position(&id)?;
        let block = model
            .blocks
            .get(position)
            .ok_or_else(|| DocumentEngineError::MissingBlock(id.clone()))?;
        result.push(id);
        stack.extend(block.children.iter().cloned());
    }
    Ok(result)
}

fn contains_descendant(
    model: &DocumentModel,
    index_map: &store::DocumentIndex,
    root: &str,
    candidate: Option<&str>,
) -> bool {
    let Some(candidate) = candidate else {
        return false;
    };
    collect_subtree(model, index_map, root)
        .map(|ids| ids.iter().any(|id| id == candidate))
        .unwrap_or(false)
}

fn validate_link_url(url: &str) -> Result<(), DocumentEngineError> {
    if url.trim().is_empty() || url.chars().count() > 8_192 {
        return Err(DocumentEngineError::InvalidLinkUrl);
    }
    Ok(())
}

fn apply_image_patch(
    image: &mut ImageBlock,
    patch: ImageBlockPatch,
    block_id: &str,
) -> Result<(), DocumentEngineError> {
    if let Some(asset_id) = patch.asset_id {
        if asset_id.trim().is_empty() {
            return Err(DocumentEngineError::InvalidImageConfig(
                "assetId 不能为空".into(),
            ));
        }
        image.asset_id = asset_id;
    }
    if let Some(original_asset_id) = patch.original_asset_id {
        if original_asset_id
            .as_deref()
            .is_some_and(|asset_id| asset_id.trim().is_empty())
        {
            return Err(DocumentEngineError::InvalidImageConfig(
                "originalAssetId 不能为空".into(),
            ));
        }
        image.original_asset_id = original_asset_id;
    }
    if let Some(transform) = patch.transform {
        transform
            .crop
            .validate(block_id)
            .map_err(|error| DocumentEngineError::InvalidImageConfig(error.to_string()))?;
        image.transform = transform;
    }
    if let Some(size) = patch.size {
        size.validate(block_id)
            .map_err(|error| DocumentEngineError::InvalidImageConfig(error.to_string()))?;
        image.size = size;
    }
    if let Some(placement) = patch.placement {
        placement
            .validate(block_id)
            .map_err(|error| DocumentEngineError::InvalidImageConfig(error.to_string()))?;
        image.placement = placement;
    }
    if let Some(alt) = patch.alt {
        if alt.chars().count() > 2_048 {
            return Err(DocumentEngineError::InvalidImageConfig(
                "图片替代文本不能超过 2048 个字符".into(),
            ));
        }
        image.alt = alt;
    }
    if let Some(caption) = patch.caption {
        if caption.chars().count() > 512 {
            return Err(DocumentEngineError::InvalidImageConfig(
                "题注不能超过 512 个字符".into(),
            ));
        }
        image.caption = caption;
    }
    Ok(())
}

fn apply_block_presentation_patch(
    presentation: &mut BlockPresentation,
    patch: BlockPresentationPatch,
) {
    apply_defaulted(&mut presentation.align, patch.align);
    apply_optional(&mut presentation.list, patch.list);
    apply_defaulted(&mut presentation.indent_start, patch.indent_start);
    apply_defaulted(&mut presentation.indent_end, patch.indent_end);
    apply_defaulted(&mut presentation.first_line_indent, patch.first_line_indent);
    apply_defaulted(&mut presentation.hanging_indent, patch.hanging_indent);
    apply_defaulted(&mut presentation.spacing_before, patch.spacing_before);
    apply_defaulted(&mut presentation.spacing_after, patch.spacing_after);
    apply_defaulted(&mut presentation.tab_stops, patch.tab_stops);
    apply_defaulted(&mut presentation.line_height, patch.line_height);
    apply_optional(&mut presentation.outline_level, patch.outline_level);
    apply_optional(&mut presentation.keep_next, patch.keep_next);
    apply_optional(&mut presentation.widow_control, patch.widow_control);
    apply_optional(
        &mut presentation.contextual_spacing,
        patch.contextual_spacing,
    );
    apply_optional(&mut presentation.snap_to_grid, patch.snap_to_grid);
    apply_optional(&mut presentation.kinsoku, patch.kinsoku);
    apply_optional(&mut presentation.wrap_latin, patch.wrap_latin);
    apply_optional(&mut presentation.auto_space_latin, patch.auto_space_latin);
    apply_optional(&mut presentation.auto_space_digits, patch.auto_space_digits);
    apply_optional(&mut presentation.text_alignment, patch.text_alignment);

    apply_optional(&mut presentation.named_style, patch.named_style);
    apply_defaulted(&mut presentation.page_break_before, patch.page_break_before);
    apply_defaulted(&mut presentation.keep_lines, patch.keep_lines);
    apply_defaulted(&mut presentation.word_break, patch.word_break);
}

fn patch_rich_text_runs(content: &mut RichText, range: TextRange, patch: InlineStylePatch) {
    let text_len = content.text.chars().count();
    let source_runs = if content.runs.is_empty() {
        vec![InlineRun {
            start: 0,
            end: text_len,
            style: InlineStyle::default(),
        }]
    } else {
        content.runs.clone()
    };
    let mut next_runs: Vec<InlineRun> = Vec::with_capacity(source_runs.len() + 2);
    for run in source_runs {
        if run.end <= range.start || run.start >= range.end {
            push_inline_run(&mut next_runs, run.start, run.end, run.style);
            continue;
        }
        if run.start < range.start {
            push_inline_run(&mut next_runs, run.start, range.start, run.style.clone());
        }
        let overlap_start = run.start.max(range.start);
        let overlap_end = run.end.min(range.end);
        let mut selected_style = run.style.clone();
        apply_inline_style_patch(&mut selected_style, &patch);
        if let Some(readings) = &patch.phonetic_readings {
            for i in overlap_start..overlap_end {
                let mut style = selected_style.clone();
                style.phonetic = readings[i - range.start].clone();
                push_inline_run(&mut next_runs, i, i + 1, style);
            }
        } else {
            push_inline_run(&mut next_runs, overlap_start, overlap_end, selected_style);
        }
        if run.end > range.end {
            push_inline_run(&mut next_runs, range.end, run.end, run.style);
        }
    }
    content.runs = next_runs;
}

fn push_inline_run(runs: &mut Vec<InlineRun>, start: usize, end: usize, style: InlineStyle) {
    if start >= end {
        return;
    }
    let can_extend = runs
        .last()
        .is_some_and(|previous| previous.end == start && previous.style == style);
    if can_extend {
        if let Some(previous) = runs.last_mut() {
            previous.end = end;
        }
    } else {
        runs.push(InlineRun { start, end, style });
    }
}

fn apply_inline_style_patch(style: &mut InlineStyle, patch: &InlineStylePatch) {
    apply_bool(&mut style.bold, patch.bold);
    apply_bool(&mut style.italic, patch.italic);
    apply_bool(&mut style.underline, patch.underline);
    apply_optional(&mut style.underline_style, patch.underline_style);
    apply_optional_color(&mut style.underline_color, patch.underline_color.clone());
    if !style.underline {
        style.underline_color = None;
        style.underline_style = None;
    }
    apply_optional(&mut style.letter_spacing, patch.letter_spacing);
    apply_optional(&mut style.snap_to_grid, patch.snap_to_grid);
    apply_optional(&mut style.char_scale, patch.char_scale);
    apply_bool(&mut style.strikethrough, patch.strikethrough);
    apply_bool(&mut style.double_strike, patch.double_strike);
    style.double_strike &= style.strikethrough;
    apply_optional(&mut style.enclosure, patch.enclosure);
    apply_optional(&mut style.phonetic, patch.phonetic.clone());
    apply_optional(&mut style.font_caps, patch.font_caps);
    apply_optional(&mut style.font_family, patch.font_family.clone());
    apply_optional(
        &mut style.western_font_family,
        patch.western_font_family.clone(),
    );
    apply_optional(&mut style.font_size, patch.font_size);
    if let Some(step) = patch.font_size_step {
        let current = style.font_size.unwrap_or(BODY_FONT_SIZE_PT);
        let min = current.min(1.0);
        style.font_size = Some((current + f32::from(step)).clamp(min, 512.0));
    }
    apply_optional_color(&mut style.color, patch.color.clone());
    apply_optional_color(&mut style.highlight, patch.highlight.clone());
    apply_optional_color(&mut style.shading, patch.shading.clone());
    apply_optional(&mut style.vertical_align, patch.vertical_align.clone());
    apply_optional(&mut style.link, patch.link.clone());
}

fn apply_bool(target: &mut bool, patch: Option<Option<bool>>) {
    if let Some(value) = patch {
        *target = value.unwrap_or(false);
    }
}

fn apply_optional<T>(target: &mut Option<T>, patch: Option<Option<T>>) {
    if let Some(value) = patch {
        *target = value;
    }
}

fn apply_defaulted<T: Default>(target: &mut T, patch: Option<Option<T>>) {
    if let Some(value) = patch {
        *target = value.unwrap_or_default();
    }
}

fn apply_optional_color(target: &mut Option<Color>, patch: Option<Option<String>>) {
    if let Some(value) = patch {
        *target = value.map(|color| Color::new(color).expect("validated inline color"));
    }
}

fn table_cell_targets(
    table: &TableBlock,
    selection: &TableCellSelection,
) -> Result<Vec<(usize, usize)>, DocumentEngineError> {
    TableGridProjection::new(table)
        .selection_targets(selection)
        .map(|targets| {
            targets
                .into_iter()
                .map(|target| (target.row, target.column))
                .collect()
        })
        .map_err(Into::into)
}

fn table_range_targets(
    table: &TableBlock,
    range: &TableRange,
) -> Result<(usize, usize, usize, usize), DocumentEngineError> {
    TableGridProjection::new(table)
        .merge_bounds(range)
        .map(|bounds| {
            (
                bounds.start_row,
                bounds.end_row,
                bounds.start_column,
                bounds.end_column,
            )
        })
        .map_err(Into::into)
}

fn apply_table_cell_format(
    cell: &mut TableCell,
    patch: &TableCellFormatPatch,
    inline_patch: Option<&InlineStylePatch>,
) {
    if let Some(fill_color) = &patch.fill_color {
        cell.style.fill_color = fill_color.clone();
    }
    if let Some(horizontal_align) = &patch.horizontal_align {
        cell.style.horizontal_align = Some(horizontal_align.clone());
    }
    if let Some(vertical_align) = &patch.vertical_align {
        cell.style.vertical_align = Some(vertical_align.clone());
    }
    let Some(inline_patch) = inline_patch else {
        return;
    };
    let style = cell
        .style
        .default_text_style
        .get_or_insert_with(InlineStyle::default);
    apply_inline_style_patch(style, inline_patch);
    if cell.content.text.is_empty() {
        return;
    }
    if cell.content.runs.is_empty() {
        cell.content.runs.push(oo_schema::InlineRun {
            start: 0,
            end: cell.content.text.chars().count(),
            style: InlineStyle::default(),
        });
    }
    for run in &mut cell.content.runs {
        apply_inline_style_patch(&mut run.style, inline_patch);
    }
}

fn apply_table_border_patch(cell: &mut TableCell, patch: &TableBorderPatch) {
    if let Some(border) = &patch.top {
        cell.style.borders.top = border.clone();
    }
    if let Some(border) = &patch.right {
        cell.style.borders.right = border.clone();
    }
    if let Some(border) = &patch.bottom {
        cell.style.borders.bottom = border.clone();
    }
    if let Some(border) = &patch.left {
        cell.style.borders.left = border.clone();
    }
    if let Some(border) = &patch.diagonal_down {
        cell.style.borders.diagonal_down = border.clone();
    }
    if let Some(border) = &patch.diagonal_up {
        cell.style.borders.diagonal_up = border.clone();
    }
}

fn validate_table_border_preset(
    preset: TableBorderPreset,
    border: Option<&TableBorder>,
) -> Result<(), DocumentEngineError> {
    if matches!(preset, TableBorderPreset::None) {
        return Ok(());
    }
    let Some(border) = border else {
        return Err(DocumentEngineError::InvalidTableBorderPatch(
            "边框预设需要提供颜色、线型和宽度".into(),
        ));
    };
    TableBorderPatch {
        top: Some(Some(border.clone())),
        ..TableBorderPatch::default()
    }
    .validate()
}

fn set_border_edge(cell: &mut TableCell, edge: BorderEdge, border: Option<TableBorder>) {
    match edge {
        BorderEdge::Top => cell.style.borders.top = border,
        BorderEdge::Right => cell.style.borders.right = border,
        BorderEdge::Bottom => cell.style.borders.bottom = border,
        BorderEdge::Left => cell.style.borders.left = border,
        BorderEdge::DiagonalDown => cell.style.borders.diagonal_down = border,
        BorderEdge::DiagonalUp => cell.style.borders.diagonal_up = border,
    }
}

#[derive(Clone, Copy)]
enum BorderEdge {
    Top,
    Right,
    Bottom,
    Left,
    DiagonalDown,
    DiagonalUp,
}

/// Applies a gallery preset directly to the canonical physical cells inside
/// `bounds`. No DOM geometry or renderer state participates in this logic.
fn apply_table_border_preset_to_bounds(
    table: &mut TableBlock,
    bounds: GridBounds,
    preset: TableBorderPreset,
    border: Option<TableBorder>,
) {
    let set = |cell: &mut TableCell, edge| set_border_edge(cell, edge, border.clone());
    for row in bounds.start_row..=bounds.end_row {
        for column in bounds.start_column..=bounds.end_column {
            let cell = &mut table.rows[row].cells[column];
            match preset {
                TableBorderPreset::None => {
                    for edge in [
                        BorderEdge::Top,
                        BorderEdge::Right,
                        BorderEdge::Bottom,
                        BorderEdge::Left,
                        BorderEdge::DiagonalDown,
                        BorderEdge::DiagonalUp,
                    ] {
                        set_border_edge(cell, edge, None);
                    }
                }
                TableBorderPreset::All => {
                    for edge in [
                        BorderEdge::Top,
                        BorderEdge::Right,
                        BorderEdge::Bottom,
                        BorderEdge::Left,
                    ] {
                        set(cell, edge);
                    }
                }
                TableBorderPreset::Top if row == bounds.start_row => set(cell, BorderEdge::Top),
                TableBorderPreset::Right if column == bounds.end_column => {
                    set(cell, BorderEdge::Right)
                }
                TableBorderPreset::Bottom if row == bounds.end_row => set(cell, BorderEdge::Bottom),
                TableBorderPreset::Left if column == bounds.start_column => {
                    set(cell, BorderEdge::Left)
                }
                TableBorderPreset::Outer => {
                    if row == bounds.start_row {
                        set(cell, BorderEdge::Top);
                    }
                    if row == bounds.end_row {
                        set(cell, BorderEdge::Bottom);
                    }
                    if column == bounds.start_column {
                        set(cell, BorderEdge::Left);
                    }
                    if column == bounds.end_column {
                        set(cell, BorderEdge::Right);
                    }
                }
                TableBorderPreset::Inner => {
                    if row > bounds.start_row {
                        set(cell, BorderEdge::Top);
                    }
                    if row < bounds.end_row {
                        set(cell, BorderEdge::Bottom);
                    }
                    if column > bounds.start_column {
                        set(cell, BorderEdge::Left);
                    }
                    if column < bounds.end_column {
                        set(cell, BorderEdge::Right);
                    }
                }
                TableBorderPreset::InnerHorizontal => {
                    if row > bounds.start_row {
                        set(cell, BorderEdge::Top);
                    }
                    if row < bounds.end_row {
                        set(cell, BorderEdge::Bottom);
                    }
                }
                TableBorderPreset::InnerVertical => {
                    if column > bounds.start_column {
                        set(cell, BorderEdge::Left);
                    }
                    if column < bounds.end_column {
                        set(cell, BorderEdge::Right);
                    }
                }
                TableBorderPreset::DiagonalDown => set(cell, BorderEdge::DiagonalDown),
                TableBorderPreset::DiagonalUp => set(cell, BorderEdge::DiagonalUp),
                _ => {}
            }
        }
    }
}

fn is_hex_color(value: &str) -> bool {
    let bytes = value.as_bytes();
    (bytes.len() == 7 || bytes.len() == 9)
        && bytes[0] == b'#'
        && bytes[1..].iter().all(u8::is_ascii_hexdigit)
}

fn mutation_to_command(mutation: &Mutation) -> Option<DocumentCommand> {
    match mutation {
        Mutation::Insert {
            block,
            parent_id,
            index,
        } => Some(DocumentCommand::InsertBlock {
            block: block.clone(),
            parent_id: parent_id.clone(),
            index: *index,
        }),
        Mutation::Delete { block_id, .. } => Some(DocumentCommand::DeleteBlock {
            block_id: block_id.clone(),
        }),
        Mutation::Move {
            block_id,
            to_parent_id,
            to_index,
            ..
        } => Some(DocumentCommand::MoveBlock {
            block_id: block_id.clone(),
            parent_id: to_parent_id.clone(),
            index: *to_index,
        }),
        Mutation::SetPageSetup { after, .. } => Some(DocumentCommand::SetPageSetup {
            page_setup: after.clone(),
        }),
        Mutation::RemoveInserted { .. }
        | Mutation::Restore { .. }
        | Mutation::Update { .. }
        | Mutation::SetReferences { .. }
        | Mutation::SetPageSemantics { .. } => None,
    }
}

fn summarize_mutations(changes: &mut ChangeTracker, mutations: &[Mutation]) {
    for mutation in mutations {
        match mutation {
            Mutation::Insert {
                block, parent_id, ..
            } => {
                changes.changed_blocks.insert(block.id.clone());
                if let Some(parent_id) = parent_id {
                    changes.changed_blocks.insert(parent_id.clone());
                    changes.changed_containers.insert(parent_id.clone());
                }
                changes.structure_changed = true;
            }
            Mutation::Delete {
                removed, parent_id, ..
            }
            | Mutation::Restore {
                removed, parent_id, ..
            } => {
                changes
                    .changed_blocks
                    .extend(removed.iter().map(|item| item.block.id.clone()));
                if let Some(parent_id) = parent_id {
                    changes.changed_blocks.insert(parent_id.clone());
                    changes.changed_containers.insert(parent_id.clone());
                }
                changes.structure_changed = true;
            }
            Mutation::RemoveInserted {
                block, parent_id, ..
            } => {
                changes.changed_blocks.insert(block.id.clone());
                if let Some(parent_id) = parent_id {
                    changes.changed_blocks.insert(parent_id.clone());
                    changes.changed_containers.insert(parent_id.clone());
                }
                changes.structure_changed = true;
            }
            Mutation::Update { block_id, .. } => {
                changes.changed_blocks.insert(block_id.clone());
            }
            Mutation::Move {
                block_id,
                from_parent_id,
                to_parent_id,
                ..
            } => {
                changes.changed_blocks.insert(block_id.clone());
                for parent_id in [from_parent_id, to_parent_id].into_iter().flatten() {
                    changes.changed_blocks.insert(parent_id.clone());
                    changes.changed_containers.insert(parent_id.clone());
                }
                changes.structure_changed = true;
            }
            Mutation::SetPageSetup { .. } => {
                changes.structure_changed = true;
            }
            Mutation::SetReferences { .. } | Mutation::SetPageSemantics { .. } => {
                changes.structure_changed = true;
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::{
        BlockAlignment, BlockExtension, ImageCrop, ImageSize, InlineRun, LinkBlock, ListKind,
        ListPresentation, TableBorder, TableBorderStyle, TableCellStyle, TableColumn, TableRange,
        TableRow, TodoBlock,
    };

    #[test]
    fn command_registry_is_unique_and_engine_owned() {
        let registry = document_command_registry();
        assert_eq!(registry.len(), 47);
        let unique = registry
            .iter()
            .map(|descriptor| descriptor.type_id)
            .collect::<HashSet<_>>();
        assert_eq!(unique.len(), registry.len());
        assert!(registry.iter().all(|descriptor| {
            descriptor.type_id.starts_with("document.")
                && descriptor.scope.starts_with("document")
                && descriptor.type_id != "document.history"
        }));
    }

    fn paragraph(id: &str, text: &str) -> DocumentBlock {
        DocumentBlock {
            id: id.into(),
            kind: DocumentBlockKind::Paragraph,
            presentation: BlockPresentation::default(),
            content: Some(RichText {
                text: text.into(),
                runs: Vec::new(),
            }),
            children: Vec::new(),
            data: BlockData::None,
        }
    }

    fn engine() -> DocumentEngine {
        DocumentEngine::new(DocumentModel::default(), 4).unwrap()
    }

    #[test]
    fn replace_all_is_one_atomic_undoable_batch() {
        let model = DocumentModel {
            root: vec!["first".into(), "second".into()],
            blocks: vec![
                paragraph("first", "路线图和路线图"),
                paragraph("second", "路线图 😀"),
            ],
            page_setup: None,
            page_semantics: Default::default(),
            references: Default::default(),
        };
        let mut engine = DocumentEngine::new(model.clone(), 9).unwrap();
        let change = engine
            .execute(DocumentCommandBatch {
                base_revision: 9,
                commands: vec![DocumentCommand::ReplaceAllText {
                    query: "路线图".into(),
                    replacement: "Roadmap".into(),
                    options: DocumentSearchOptions::default(),
                }],
            })
            .unwrap();
        assert_eq!(change.changed_blocks, vec!["first", "second"]);
        assert_eq!(engine.journal().len(), 1);
        assert_eq!(
            engine
                .read_block("first")
                .unwrap()
                .content
                .as_ref()
                .unwrap()
                .text,
            "Roadmap和Roadmap"
        );
        assert_eq!(
            engine
                .read_block("second")
                .unwrap()
                .content
                .as_ref()
                .unwrap()
                .text,
            "Roadmap 😀"
        );

        let undone = engine.undo().unwrap();
        assert_eq!(undone.changed_blocks, vec!["first", "second"]);
        assert_eq!(engine.model(), &model);
        engine.redo().unwrap();
        assert_eq!(
            engine
                .read_block("first")
                .unwrap()
                .content
                .as_ref()
                .unwrap()
                .text,
            "Roadmap和Roadmap"
        );
    }

    #[test]
    fn replace_one_revalidates_the_stable_target_and_scalar_range() {
        let model = DocumentModel {
            root: vec!["first".into()],
            blocks: vec![paragraph("first", "路线图和路线图")],
            page_setup: None,
            page_semantics: Default::default(),
            references: Default::default(),
        };
        let mut engine = DocumentEngine::new(model, 3).unwrap();
        let target = DocumentTextTarget::Block {
            block_id: "first".into(),
        };
        engine
            .execute(DocumentCommandBatch {
                base_revision: 3,
                commands: vec![DocumentCommand::ReplaceTextMatch {
                    target: target.clone(),
                    range: TextRange { start: 4, end: 7 },
                    query: "路线图".into(),
                    replacement: "计划".into(),
                    options: DocumentSearchOptions::default(),
                }],
            })
            .unwrap();
        assert_eq!(
            engine
                .read_block("first")
                .unwrap()
                .content
                .as_ref()
                .unwrap()
                .text,
            "路线图和计划"
        );

        let before = engine.model().clone();
        let error = engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::ReplaceTextMatch {
                    target,
                    range: TextRange { start: 4, end: 7 },
                    query: "路线图".into(),
                    replacement: "旧位置".into(),
                    options: DocumentSearchOptions::default(),
                }],
            })
            .unwrap_err();
        assert!(matches!(error, DocumentEngineError::StaleSearchMatch));
        assert_eq!(engine.model(), &before);
        assert_eq!(engine.revision(), 4);
    }

    #[test]
    fn read_blocks_uses_stable_ids_and_preserves_requested_order() {
        let model = DocumentModel {
            root: vec!["first".into(), "second".into()],
            blocks: vec![paragraph("first", "one"), paragraph("second", "two")],
            page_setup: None,
            page_semantics: Default::default(),
            references: Default::default(),
        };
        let engine = DocumentEngine::new(model, 4).unwrap();

        let blocks = engine
            .read_blocks(&["second".into(), "first".into()])
            .unwrap();
        assert_eq!(
            blocks
                .iter()
                .map(|block| block.id.as_str())
                .collect::<Vec<_>>(),
            ["second", "first"]
        );
        assert!(matches!(
            engine.read_blocks(&["missing".into()]),
            Err(DocumentEngineError::MissingBlock(id)) if id == "missing"
        ));
    }

    fn table(id: &str) -> DocumentBlock {
        DocumentBlock {
            id: id.into(),
            kind: DocumentBlockKind::Table,
            presentation: BlockPresentation::default(),
            content: None,
            children: Vec::new(),
            data: BlockData::Table(TableBlock {
                columns: vec![
                    TableColumn {
                        id: "column-a".into(),
                        width: None,
                    },
                    TableColumn {
                        id: "column-b".into(),
                        width: None,
                    },
                ],
                rows: vec![TableRow {
                    id: "row-a".into(),
                    height: None,
                    cells: vec![
                        TableCell {
                            images: Vec::new(),
                            id: "cell-a".into(),
                            content: RichText {
                                text: "first".into(),
                                runs: vec![InlineRun {
                                    start: 0,
                                    end: 5,
                                    style: InlineStyle::default(),
                                }],
                            },
                            style: TableCellStyle::default(),
                        },
                        TableCell {
                            images: Vec::new(),
                            id: "cell-b".into(),
                            content: RichText {
                                text: "second".into(),
                                runs: vec![InlineRun {
                                    start: 0,
                                    end: 6,
                                    style: InlineStyle::default(),
                                }],
                            },
                            style: TableCellStyle::default(),
                        },
                    ],
                }],
                merged_ranges: Vec::new(),
            }),
        }
    }

    fn image(id: &str) -> DocumentBlock {
        DocumentBlock {
            id: id.into(),
            kind: DocumentBlockKind::Image,
            presentation: BlockPresentation::default(),
            content: None,
            children: Vec::new(),
            data: BlockData::Image(ImageBlock {
                asset_id: "asset-original".into(),
                alt: "示例图片".into(),
                original_asset_id: None,
                transform: ImageTransform::default(),
                size: Default::default(),
                placement: Default::default(),
                caption: String::new(),
            }),
        }
    }

    #[test]
    fn image_restore_and_border_edges_distinguish_missing_null_and_values_on_the_wire() {
        for json in [
            serde_json::json!({}),
            serde_json::json!({"originalAssetId": null}),
            serde_json::json!({"originalAssetId": "original"}),
        ] {
            let patch: ImageBlockPatch = serde_json::from_value(json.clone()).unwrap();
            assert_eq!(serde_json::to_value(patch).unwrap(), json);
        }
        for edge in [
            "top",
            "right",
            "bottom",
            "left",
            "diagonalDown",
            "diagonalUp",
        ] {
            for value in [
                serde_json::Value::Null,
                serde_json::json!({"style": "dashed", "color": "#123abc", "width": 1.5}),
            ] {
                let json = serde_json::json!({(edge): value});
                let patch: TableBorderPatch = serde_json::from_value(json.clone()).unwrap();
                patch.validate().unwrap();
                assert_eq!(serde_json::to_value(patch).unwrap(), json);
            }
        }
    }

    #[test]
    fn image_config_is_typed_persistent_and_undoable() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: image("image-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::SetImageConfig {
                    block_id: "image-1".into(),
                    patch: ImageBlockPatch {
                        asset_id: Some("asset-compressed".into()),
                        original_asset_id: Some(Some("asset-original".into())),
                        transform: Some(ImageTransform {
                            crop: ImageCrop {
                                top: 0.1,
                                right: 0.2,
                                bottom: 0.0,
                                left: 0.05,
                            },
                            flip_horizontal: true,
                            flip_vertical: false,
                        }),
                        size: Some(ImageSize {
                            width: Some(640.0),
                            height: Some(360.0),
                            lock_aspect_ratio: true,
                        }),
                        placement: Some(oo_schema::ImagePlacement {
                            wrap_side: Some(oo_schema::ImageWrapSide::Left),
                            offset_x: 16.0,
                            offset_y: 8.0,
                        }),
                        alt: Some("蓝色数据图表".into()),
                        caption: Some("图 1：裁剪后的示例".into()),
                    },
                }],
            })
            .unwrap();

        let BlockData::Image(updated) = &engine.model().blocks[0].data else {
            panic!("image data expected");
        };
        assert_eq!(updated.asset_id, "asset-compressed");
        assert_eq!(updated.original_asset_id.as_deref(), Some("asset-original"));
        assert!(updated.transform.flip_horizontal);
        assert_eq!(updated.size.width, Some(640.0));
        assert_eq!(updated.size.height, Some(360.0));
        assert!(updated.size.lock_aspect_ratio);
        assert_eq!(updated.placement.offset_x, 16.0);
        assert_eq!(updated.placement.offset_y, 8.0);
        assert_eq!(
            updated.placement.wrap_side,
            Some(oo_schema::ImageWrapSide::Left)
        );
        assert_eq!(updated.alt, "蓝色数据图表");
        assert_eq!(updated.caption, "图 1：裁剪后的示例");

        engine.undo().unwrap();
        let BlockData::Image(reverted) = &engine.model().blocks[0].data else {
            panic!("image data expected");
        };
        assert_eq!(reverted.asset_id, "asset-original");
        assert_eq!(reverted.alt, "示例图片");
        assert!(reverted.caption.is_empty());
        assert!(reverted.placement.wrap_side.is_none());
        engine.redo().unwrap();
        assert!(
            matches!(&engine.model().blocks[0].data, BlockData::Image(image) if image.placement.wrap_side==Some(oo_schema::ImageWrapSide::Left))
        );
    }

    #[test]
    fn image_config_rejects_invalid_crop_and_non_image_target() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![
                    DocumentCommand::InsertBlock {
                        block: image("image-1"),
                        parent_id: None,
                        index: 0,
                    },
                    DocumentCommand::InsertBlock {
                        block: paragraph("paragraph-1", "text"),
                        parent_id: None,
                        index: 1,
                    },
                ],
            })
            .unwrap();

        let invalid = engine.execute(DocumentCommandBatch {
            base_revision: 5,
            commands: vec![DocumentCommand::SetImageConfig {
                block_id: "image-1".into(),
                patch: ImageBlockPatch {
                    transform: Some(ImageTransform {
                        crop: ImageCrop {
                            left: 0.8,
                            right: 0.2,
                            ..ImageCrop::default()
                        },
                        ..ImageTransform::default()
                    }),
                    ..ImageBlockPatch::default()
                },
            }],
        });
        assert!(matches!(
            invalid,
            Err(DocumentEngineError::InvalidImageConfig(_))
        ));

        let oversized_alt = engine.execute(DocumentCommandBatch {
            base_revision: 5,
            commands: vec![DocumentCommand::SetImageConfig {
                block_id: "image-1".into(),
                patch: ImageBlockPatch {
                    alt: Some("图".repeat(2_049)),
                    ..ImageBlockPatch::default()
                },
            }],
        });
        assert!(matches!(
            oversized_alt,
            Err(DocumentEngineError::InvalidImageConfig(_))
        ));

        let non_image = engine.execute(DocumentCommandBatch {
            base_revision: 5,
            commands: vec![DocumentCommand::SetImageConfig {
                block_id: "paragraph-1".into(),
                patch: ImageBlockPatch {
                    caption: Some("not allowed".into()),
                    ..ImageBlockPatch::default()
                },
            }],
        });
        assert!(
            matches!(non_image, Err(DocumentEngineError::NotImageBlock(id)) if id == "paragraph-1")
        );
    }

    #[test]
    fn invalid_image_patch_preserves_live_state_and_rolls_back_earlier_commands() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: image("image-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let before = engine.model().clone();
        for include_earlier_command in [false, true] {
            let mut commands = Vec::new();
            if include_earlier_command {
                commands.push(DocumentCommand::SetImageConfig {
                    block_id: "image-1".into(),
                    patch: ImageBlockPatch {
                        caption: Some("earlier command".into()),
                        ..Default::default()
                    },
                });
            }
            commands.push(DocumentCommand::SetImageConfig {
                block_id: "image-1".into(),
                patch: ImageBlockPatch {
                    asset_id: Some("asset-rejected".into()),
                    alt: Some("rejected alt".into()),
                    caption: Some("图".repeat(513)),
                    ..Default::default()
                },
            });
            assert!(matches!(
                engine.execute(DocumentCommandBatch {
                    base_revision: 5,
                    commands,
                }),
                Err(DocumentEngineError::InvalidImageConfig(_))
            ));
            assert_eq!(engine.revision(), 5);
            assert_eq!(engine.model(), &before);
            assert_eq!(engine.read_block("image-1").unwrap(), &before.blocks[0]);
        }
        // A rejected batch must not create a history entry.
        engine.undo().unwrap();
        assert!(engine.read_block("image-1").is_err());
    }

    #[test]
    fn presentation_patch_accepts_canonical_wire_field_names() {
        let batch: DocumentCommandBatch = serde_json::from_value(serde_json::json!({
            "baseRevision": 4,
            "commands": [{
                "type": "setBlockPresentation",
                "blockId": "p-1",
                "patch": {
                    "list": { "kind": "ordered", "level": 2 },
                    "indentStart": 2,
                    "indentEnd": 3.5
                }
            }]
        }))
        .expect("the public web command shape must decode");

        let DocumentCommand::SetBlockPresentation { patch, .. } = &batch.commands[0] else {
            panic!("expected a presentation command");
        };
        assert_eq!(
            patch.list,
            Some(Some(ListPresentation {
                continue_previous: false,
                levels: None,
                marker: None,
                kind: ListKind::Ordered,
                level: 2,
            }))
        );
        assert_eq!(patch.indent_start, Some(Some(2.0)));
        assert_eq!(patch.indent_end, Some(Some(3.5)));

        let clear_batch: DocumentCommandBatch = serde_json::from_value(serde_json::json!({
            "baseRevision": 4,
            "commands": [{
                "type": "setBlockPresentation",
                "blockId": "p-1",
                "patch": { "list": null, "indentStart": null }
            }]
        }))
        .expect("an explicit null must remain a clear operation");
        let DocumentCommand::SetBlockPresentation { patch, .. } = &clear_batch.commands[0] else {
            panic!("expected a presentation command");
        };
        assert_eq!(patch.list, Some(None));
        assert_eq!(patch.indent_start, Some(None));
    }

    #[test]
    fn outline_overrides_are_reversible_and_independent_of_block_style() {
        use serde_json::json;
        let mut engine = engine();
        let patch = |id: &str, level: Option<u8>| {
            serde_json::from_value::<DocumentCommand>(
                json!({"type":"setBlockPresentation","blockId":id,"patch":{"outlineLevel":level}}),
            )
            .unwrap()
        };
        let mut heading = paragraph("h", "Heading");
        heading.kind = DocumentBlockKind::Heading { level: 2 };
        let p = paragraph("p", "Plain");
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![
                    DocumentCommand::InsertBlock {
                        block: heading.clone(),
                        parent_id: None,
                        index: 0,
                    },
                    DocumentCommand::InsertBlock {
                        block: p.clone(),
                        parent_id: None,
                        index: 1,
                    },
                    patch("p", Some(9)),
                    patch("h", Some(0)),
                ],
            })
            .unwrap();
        let before = engine.model().clone();
        assert_eq!(before.blocks[0].kind, heading.kind);
        assert_eq!(before.blocks[1].kind, p.kind);
        let levels = |doc: &DocumentModel| {
            crate::search::table_of_contents(doc)
                .into_iter()
                .map(|i| (i.text, i.level))
                .collect::<Vec<_>>()
        };
        assert_eq!(levels(&before), vec![("Plain".to_owned(), 9)]);
        assert!(engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![patch("p", Some(1)), patch("h", Some(10))]
            })
            .is_err());
        assert_eq!(engine.model(), &before);
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![patch("h", None), patch("p", None)],
            })
            .unwrap();
        assert_eq!(levels(engine.model()), vec![("Heading".to_owned(), 2)]);
        engine.undo().unwrap();
        assert_eq!(engine.model(), &before);
        engine.redo().unwrap();
        assert_eq!(levels(engine.model()), vec![("Heading".to_owned(), 2)]);
    }

    #[test]
    fn line_alignment_is_independent_reversible_and_rejects_unknown_settings() {
        use serde_json::json;
        let mut e = engine();
        let command = |patch| {
            serde_json::from_value::<DocumentCommand>(
                json!({"type":"setBlockPresentation","blockId":"p","patch":patch}),
            )
        };
        assert!(command(json!({"textAlignment":"middle"})).is_err());
        let mut p = paragraph("p", "Mixed 示例");
        p.presentation.align = oo_schema::BlockAlignment::Right;
        e.execute(DocumentCommandBatch {
            base_revision: 4,
            commands: vec![
                DocumentCommand::InsertBlock {
                    block: p,
                    parent_id: None,
                    index: 0,
                },
                command(json!({"textAlignment":"center"})).unwrap(),
            ],
        })
        .unwrap();
        let prior = e.model().clone();
        assert_eq!(
            prior.blocks[0].presentation.text_alignment,
            Some(oo_schema::LineTextAlignment::Center)
        );
        assert!(crate::export::export_html(&prior, "x").contains("vertical-align:middle"));
        for (i, value) in [json!("auto"), json!(null)].into_iter().enumerate() {
            e.execute(DocumentCommandBatch {
                base_revision: 5 + i as u64,
                commands: vec![command(json!({"textAlignment":value})).unwrap()],
            })
            .unwrap();
            assert_eq!(
                e.model().blocks[0].presentation.text_alignment,
                (i == 0).then_some(oo_schema::LineTextAlignment::Auto)
            );
            assert_eq!(
                e.model().blocks[0].presentation.align,
                oo_schema::BlockAlignment::Right
            );
        }
        e.undo().unwrap();
        e.undo().unwrap();
        assert_eq!(e.model(), &prior);
        e.redo().unwrap();
        assert_eq!(
            e.model().blocks[0].presentation.text_alignment,
            Some(oo_schema::LineTextAlignment::Auto)
        );
    }

    #[test]
    fn signed_indents_and_relative_gaps_are_atomic() {
        use serde_json::json;
        let mut e = engine();
        let cmd = |patch| {
            serde_json::from_value(
                json!({"type":"setBlockPresentation","blockId":"p","patch":patch}),
            )
            .unwrap()
        };
        e.execute(DocumentCommandBatch{base_revision:4,commands:vec![
            DocumentCommand::InsertBlock{block:paragraph("p","First"),parent_id:None,index:0},
            cmd(json!({"indentStart":-0.5,"indentEnd":1.75,"spacingBefore":{"lineHundredths":125},"spacingAfter":"auto"}))
        ]}).unwrap();
        let before = e.model().clone();
        let html = crate::export::export_html(&before, "test");
        for css in [
            "margin-left:-12px",
            "margin-right:42px",
            "margin-top:1.25lh",
            "margin-bottom:0.5em",
        ] {
            assert!(html.contains(css), "{html}");
        }
        for bad in [
            json!({"indentStart":-20.1}),
            json!({"indentEnd":-21}),
            json!({"spacingBefore":{"lineHundredths":6251}}),
            json!({"spacingAfter":1001}),
        ] {
            assert!(e
                .execute(DocumentCommandBatch {
                    base_revision: 5,
                    commands: vec![cmd(json!({"spacingBefore":4})), cmd(bad)]
                })
                .is_err());
            assert_eq!(e.model(), &before);
        }
        e.execute(DocumentCommandBatch{base_revision:5,commands:vec![cmd(json!({"indentStart":null,"indentEnd":null,"spacingBefore":null,"spacingAfter":null}))]}).unwrap();
        assert_eq!(
            e.model().blocks[0].presentation,
            BlockPresentation::default()
        );
    }

    #[test]
    fn physical_spacing_is_atomic_and_resets_to_single() {
        use serde_json::json;
        let mut engine = engine();
        let command = |patch| {
            serde_json::from_value(
                json!({"type":"setBlockPresentation","blockId":"p","patch":patch}),
            )
            .unwrap()
        };
        engine.execute(DocumentCommandBatch{base_revision:4,commands:vec![
            DocumentCommand::InsertBlock{block:paragraph("p","First"),parent_id:None,index:0},
            command(json!({"lineHeight":{"rule":"exact","twips":365},"keepNext":true,"widowControl":true,"autoSpaceDigits":false}))
        ]}).unwrap();
        let before = engine.model().clone();
        assert_eq!(before.blocks[0].presentation.keep_next, Some(true));
        assert!(crate::export::export_html(&before, "spacing")
            .contains("line-height:18.25pt;break-after:avoid;"));
        for bad in [
            json!(0.09),
            json!({"rule":"atLeast","twips":0}),
            json!({"rule":"exact","twips":31681}),
        ] {
            assert!(engine
                .execute(DocumentCommandBatch {
                    base_revision: 5,
                    commands: vec![
                        command(json!({"keepNext":false})),
                        command(json!({"lineHeight":bad}))
                    ]
                })
                .is_err());
            assert_eq!(engine.model(), &before);
        }
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![command(json!({"lineHeight":null,"keepNext":null}))],
            })
            .unwrap();
        let p = &engine.model().blocks[0].presentation;
        assert_eq!(p.line_height, oo_schema::LineHeight::Multiple(1.0));
        assert_eq!(p.keep_next, None);
        assert_eq!(p.auto_space_digits, Some(false));
        engine.undo().unwrap();
        assert_eq!(engine.model(), &before);
    }

    #[test]
    fn nine_level_outline_is_one_undoable_presentation_batch() {
        let mut engine = engine();
        let mut commands = Vec::new();
        let mut levels:Vec<_>=(1..=9).map(|k|serde_json::json!({"format":"decimal","pattern":(1..=k).map(|d|format!("%{d}.")).collect::<String>(),"start":1,"indent":0,"textIndent":332,"legal":false,"suffix":"tab","align":"left","bold":false,"italic":false})).collect();
        levels[0]["format"] = "upperRoman".into();
        levels[0]["start"] = 4.into();
        levels[2]["legal"] = true.into();
        for (i, depth) in [0, 1, 2, 1, 0, 1, 8].iter().enumerate() {
            let id = format!("nested-{i}");
            commands.push(DocumentCommand::InsertBlock {
                block: paragraph(&id, "unmodified"),
                parent_id: None,
                index: i,
            });
            commands.push(serde_json::from_value(serde_json::json!({"type":"setBlockPresentation","blockId":id,"patch":{"list":{"kind":"ordered","level":depth,"levels":levels}}})).unwrap());
        }
        let before = engine.model().clone();
        let result = engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands,
            })
            .unwrap();
        assert_eq!(result.revision, 5);
        let positions = crate::lists::positions(engine.model());
        for (i, expected) in [
            "IV.",
            "IV.1.",
            "4.1.1.",
            "IV.2.",
            "V.",
            "V.1.",
            "V.1.1.1.1.1.1.1.1.",
        ]
        .iter()
        .enumerate()
        {
            assert_eq!(positions[format!("nested-{i}").as_str()].label(), *expected);
        }
        let snapshot = engine.model().clone();
        levels[1]["pattern"] = "%3.".into();
        let invalid=serde_json::from_value(serde_json::json!({"type":"setBlockPresentation","blockId":"nested-0","patch":{"list":{"kind":"ordered","level":0,"levels":levels}}})).unwrap();
        assert!(engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![invalid]
            })
            .is_err());
        assert_eq!(&snapshot, engine.model());
        engine.undo().unwrap();
        assert_eq!(&before, engine.model());
    }

    #[test]
    fn list_marker_changes_are_atomic_and_preserve_unrelated_paragraph_properties() {
        let mut engine = engine();
        let mut block = paragraph("p-1", "one");
        block.presentation.align = BlockAlignment::Right;
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block,
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let change = |kind, marker| DocumentCommand::SetBlockPresentation {
            block_id: "p-1".into(),
            patch: BlockPresentationPatch {
                list: Some(Some(ListPresentation {
                    continue_previous: false,
                    levels: None,
                    kind,
                    marker: Some(marker),
                    level: 2,
                })),
                ..Default::default()
            },
        };
        let set = change(ListKind::Ordered, oo_schema::ListMarker::UpperAlpha);
        let wire = serde_json::to_value(&set).unwrap();
        assert_eq!(
            wire["patch"],
            serde_json::json!({"list":{"kind":"ordered","level":2,"marker":"upperAlpha"}})
        );
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![serde_json::from_value(wire).unwrap()],
            })
            .unwrap();
        let expected = engine.model().clone();
        assert_eq!(expected.blocks[0].presentation.align, BlockAlignment::Right);
        assert!(engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![
                    change(ListKind::Bullet, oo_schema::ListMarker::Diamond),
                    change(ListKind::Ordered, oo_schema::ListMarker::Star)
                ]
            })
            .is_err());
        assert_eq!(engine.model(), &expected);
        engine.undo().unwrap();
        assert!(engine.model().blocks[0].presentation.list.is_none());
        engine.redo().unwrap();
        assert_eq!(engine.model(), &expected);
    }

    #[test]
    fn set_block_presentation_is_typed_and_atomic() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("p-1", "one"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::SetBlockPresentation {
                    block_id: "p-1".into(),
                    patch: BlockPresentationPatch {
                        align: Some(Some(BlockAlignment::Center)),
                        list: Some(Some(ListPresentation {
                            continue_previous: false,
                            levels: None,
                            marker: None,
                            kind: ListKind::Ordered,
                            level: 1,
                        })),
                        indent_start: Some(Some(2.0)),
                        line_height: Some(Some(oo_schema::LineHeight::Multiple(1.5))),
                        ..Default::default()
                    },
                }],
            })
            .unwrap();
        let block = &engine.model().blocks[0];
        assert_eq!(block.presentation.align, BlockAlignment::Center);
        assert_eq!(
            block.presentation.list,
            Some(ListPresentation {
                continue_previous: false,
                levels: None,
                marker: None,
                kind: ListKind::Ordered,
                level: 1,
            })
        );
        assert_eq!(block.presentation.indent_start, 2.);
        assert_eq!(
            block.presentation.line_height,
            oo_schema::LineHeight::Multiple(1.5)
        );

        let error = engine.execute(DocumentCommandBatch {
            base_revision: 6,
            commands: vec![DocumentCommand::SetBlockPresentation {
                block_id: "p-1".into(),
                patch: BlockPresentationPatch {
                    align: Some(Some(BlockAlignment::Right)),
                    indent_start: Some(Some(21.0)),
                    ..Default::default()
                },
            }],
        });
        assert!(matches!(
            error,
            Err(DocumentEngineError::InvalidBlockPresentation(_))
        ));
        assert_eq!(engine.revision(), 6);
        assert_eq!(
            engine.model().blocks[0].presentation.align,
            BlockAlignment::Center
        );
    }

    #[test]
    fn relative_font_size_keeps_mixed_runs_and_undo_history() {
        let mut engine = engine();
        let patch = |start, end, value| DocumentCommand::PatchInlineRange {
            block_id: "p".into(),
            range: TextRange { start, end },
            patch: serde_json::from_value(value).unwrap(),
        };
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![
                    DocumentCommand::InsertBlock {
                        block: paragraph("p", "A🙂中Bc"),
                        parent_id: None,
                        index: 0,
                    },
                    patch(1, 2, serde_json::json!({"fontSize":10.5,"bold":true})),
                    patch(2, 3, serde_json::json!({"fontSize":120})),
                    patch(3, 4, serde_json::json!({"fontSize":512})),
                ],
            })
            .unwrap();
        let before = engine.model().blocks.clone();
        for invalid in [
            serde_json::json!({"fontSizeStep":2}),
            serde_json::json!({"fontSizeStep":0}),
            serde_json::json!({"fontSizeStep":-1,"fontSize":null}),
        ] {
            assert!(engine
                .execute(DocumentCommandBatch {
                    base_revision: 5,
                    commands: vec![patch(0, 4, invalid)]
                })
                .is_err());
        }
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![patch(0, 4, serde_json::json!({"fontSizeStep":1}))],
            })
            .unwrap();
        let after = engine.model().blocks.clone();
        let runs = &after[0].content.as_ref().unwrap().runs;
        assert_eq!(
            runs.iter().map(|r| r.style.font_size).collect::<Vec<_>>(),
            [Some(12.0), Some(11.5), Some(121.0), Some(512.0), None]
        );
        assert!(runs[1].style.bold);
        let html = crate::export::export_html(engine.model(), "字号");
        assert!(html.contains("font-size:11.5pt"));
        assert!(html.contains("font-size:12pt"));
        assert!(html.contains("body { font-size: 11pt;"));
        engine.undo().unwrap();
        assert_eq!(engine.model().blocks, before);
        engine.redo().unwrap();
        assert_eq!(engine.model().blocks, after);
    }

    #[test]
    fn shading_is_independent_of_highlight_and_rollback_is_atomic() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("p", "前🙂后"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let patch = |value| DocumentCommand::PatchInlineRange {
            block_id: "p".into(),
            range: TextRange { start: 1, end: 2 },
            patch: serde_json::from_value(value).unwrap(),
        };
        let first = patch(serde_json::json!({"shading":"#00aaff"}));
        assert!(serde_json::to_value(&first).unwrap()["patch"]
            .get("highlight")
            .is_none());
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![first, patch(serde_json::json!({"highlight":"#ffff00"}))],
            })
            .unwrap();
        let both = engine.model().clone();
        let runs = &both.blocks[0].content.as_ref().unwrap().runs;
        assert_eq!(runs.len(), 3);
        assert_eq!(runs[0].style, InlineStyle::default());
        assert_eq!(runs[1].style.shading.as_deref(), Some("#00aaff"));
        assert_eq!(runs[1].style.highlight.as_deref(), Some("#ffff00"));
        assert_eq!(runs[2].style, InlineStyle::default());
        assert!(engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![
                    patch(serde_json::json!({"highlight":null})),
                    patch(serde_json::json!({"shading":"red"}))
                ]
            })
            .is_err());
        assert_eq!(engine.model().blocks, both.blocks);
        engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![patch(serde_json::json!({"shading":null}))],
            })
            .unwrap();
        let cleared = engine.model().clone();
        let style = &cleared.blocks[0].content.as_ref().unwrap().runs[1].style;
        assert_eq!(style.shading, None);
        assert_eq!(style.highlight.as_deref(), Some("#ffff00"));
        engine.undo().unwrap();
        assert_eq!(engine.model().blocks, both.blocks);
        engine.redo().unwrap();
        assert_eq!(engine.model().blocks, cleared.blocks);
    }

    #[test]
    fn compound_underlines_and_tenth_point_spacing_survive_history() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("p", "前🙂文后"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        for (index, (name, spacing, scale)) in [
            ("thick", -50.0, 1),
            ("dotDash", 0.1, 101),
            ("dotDotDash", 50.0, 200),
        ]
        .into_iter()
        .enumerate()
        {
            let patch = serde_json::json!({"underline":true,"underlineStyle":name,"letterSpacing":spacing*4.0/3.0,"charScale":scale});
            engine
                .execute(DocumentCommandBatch {
                    base_revision: 5 + index as u64,
                    commands: vec![DocumentCommand::PatchInlineRange {
                        block_id: "p".into(),
                        range: TextRange { start: 1, end: 3 },
                        patch: serde_json::from_value(patch).unwrap(),
                    }],
                })
                .unwrap();
            let runs = &engine.model().blocks[0].content.as_ref().unwrap().runs;
            assert_eq!(runs.len(), 3);
            assert_eq!(
                serde_json::to_value(runs[1].style.underline_style).unwrap(),
                name
            );
            assert!((runs[1].style.letter_spacing.unwrap() * 0.75 - spacing as f32).abs() < 0.0001);
            assert_eq!(runs[1].style.char_scale, Some(scale));
        }
        let after = engine.model().clone();
        engine.undo().unwrap();
        assert_ne!(engine.model(), &after);
        engine.redo().unwrap();
        assert_eq!(engine.model(), &after);
    }

    #[test]
    fn character_metrics_are_range_scoped_tristate_and_undoable() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("p", "前🙂文后"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let patch = |value| DocumentCommand::PatchInlineRange {
            block_id: "p".into(),
            range: TextRange { start: 1, end: 3 },
            patch: serde_json::from_value(value).unwrap(),
        };
        let first = patch(
            serde_json::json!({"underline":true,"underlineStyle":"wavy","doubleStrike":true,"strikethrough":true,"fontCaps":"smallCaps","underlineColor":"#2674ff","letterSpacing":-0.5,"charScale":120}),
        );
        let wire = serde_json::to_value(&first).unwrap();
        assert!(wire["patch"].get("italic").is_none());
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![first],
            })
            .unwrap();
        let styled = engine.model().clone();
        let runs = &styled.blocks[0].content.as_ref().unwrap().runs;
        assert_eq!(runs.len(), 3);
        assert_eq!(runs[0].style, InlineStyle::default());
        assert_eq!(runs[1].style.char_scale, Some(120));
        assert!(runs[1].style.double_strike);
        assert_eq!(
            runs[1].style.font_caps,
            Some(oo_schema::FontCaps::SmallCaps)
        );
        assert_eq!(runs[1].style.underline_color.as_deref(), Some("#2674ff"));
        assert_eq!(runs[1].style.letter_spacing, Some(-0.5));
        assert_eq!(
            runs[1].style.underline_style,
            Some(oo_schema::UnderlineStyle::Wavy)
        );
        assert_eq!(runs[2].style, InlineStyle::default());
        for bad in [
            serde_json::json!({"underlineColor":"bad"}),
            serde_json::json!({"letterSpacing":129}),
            serde_json::json!({"letterSpacing":-129}),
            serde_json::json!({"charScale":0}),
        ] {
            assert!(engine
                .execute(DocumentCommandBatch {
                    base_revision: 6,
                    commands: vec![patch(serde_json::json!({"bold":true})), patch(bad)]
                })
                .is_err());
            assert_eq!(engine.model().blocks, styled.blocks);
        }
        engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![patch(
                    serde_json::json!({"letterSpacing":null,"underline":false,"strikethrough":false,"fontCaps":null}),
                )],
            })
            .unwrap();
        let cleared = engine.model().clone();
        let style = &cleared.blocks[0].content.as_ref().unwrap().runs[1].style;
        assert_eq!(style.letter_spacing, None);
        assert_eq!(style.underline_style, None);
        assert!(!style.double_strike);
        assert_eq!(style.underline_color, None);
        assert_eq!(style.font_caps, None);
        assert_eq!(style.char_scale, Some(120));
        engine.undo().unwrap();
        assert_eq!(engine.model().blocks, styled.blocks);
        engine.redo().unwrap();
        assert_eq!(engine.model().blocks, cleared.blocks);
    }

    #[test]
    fn enclosure_keeps_source_scalars_and_other_marks_through_clear_and_undo() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("p", "😀21后"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let patch = |value| DocumentCommand::PatchInlineRange {
            block_id: "p".into(),
            range: TextRange { start: 1, end: 3 },
            patch: serde_json::from_value(value).unwrap(),
        };
        assert!(serde_json::from_value::<InlineStylePatch>(
            serde_json::json!({"enclosure":{"shape":"unknown","size":"shrink"}})
        )
        .is_err());
        engine.execute(DocumentCommandBatch{base_revision:5,commands:vec![patch(serde_json::json!({"bold":true,"enclosure":{"shape":"diamond","size":"enlarge","pair":true}}))]}).unwrap();
        let before = engine.model().clone();
        let content = before.blocks[0].content.as_ref().unwrap();
        assert_eq!(content.text, "😀21后");
        assert_eq!(
            content.runs[1].style.enclosure.unwrap().shape,
            oo_schema::EnclosureShape::Diamond
        );
        assert!(content.runs[1].style.enclosure.unwrap().pair);
        assert!(
            content.runs[0].style.enclosure.is_none() && content.runs[2].style.enclosure.is_none()
        );
        engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![patch(serde_json::json!({"enclosure":null}))],
            })
            .unwrap();
        let current = engine.model();
        let style = &current.blocks[0].content.as_ref().unwrap().runs[1].style;
        assert!(style.bold && style.enclosure.is_none());
        engine.undo().unwrap();
        assert_eq!(engine.model().blocks, before.blocks);
    }

    #[test]
    fn phonetic_sequence_validates_offsets_and_keeps_unselected_glyphs() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("p", "前银🙂行后"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let batch = |readings| DocumentCommandBatch {
            base_revision: 5,
            commands: vec![DocumentCommand::PatchInlineRange {
                block_id: "p".into(),
                range: TextRange { start: 1, end: 4 },
                patch: serde_json::from_value(serde_json::json!({"phoneticReadings":readings}))
                    .unwrap(),
            }],
        };
        assert!(engine
            .execute(batch(serde_json::json!(["yín", "háng"])))
            .is_err());
        assert!(engine
            .execute(batch(serde_json::json!(["yín", null, "h ang"])))
            .is_err());
        engine
            .execute(batch(serde_json::json!(["yín", null, "háng"])))
            .unwrap();
        let model = engine.model();
        let runs = &model.blocks[0].content.as_ref().unwrap().runs;
        assert_eq!(
            runs.iter()
                .map(|r| r.style.phonetic.as_deref())
                .collect::<Vec<_>>(),
            vec![None, Some("yín"), None, Some("háng"), None]
        );
    }

    #[test]
    fn phonetic_patches_keep_scalar_ranges_and_undo_as_one_transaction() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("p", "🍐银行!"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let patch = |start, value| DocumentCommand::PatchInlineRange {
            block_id: "p".into(),
            range: TextRange {
                start,
                end: start + 1,
            },
            patch: serde_json::from_value(value).unwrap(),
        };
        let first = patch(1, serde_json::json!({"bold":true,"phonetic":"yín"}));
        for bad in ["", "a b", "\u{0085}", &"a".repeat(25)] {
            assert!(engine
                .execute(DocumentCommandBatch {
                    base_revision: 5,
                    commands: vec![first.clone(), patch(2, serde_json::json!({"phonetic":bad}))],
                })
                .is_err());
        }
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![first, patch(2, serde_json::json!({"phonetic":"háng"}))],
            })
            .unwrap();
        let annotated = engine.model().clone();
        let rich = annotated.blocks[0].content.as_ref().unwrap();
        assert_eq!(rich.text, "🍐银行!");
        assert_eq!(rich.runs[2].style.phonetic.as_deref(), Some("háng"));
        engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![patch(1, serde_json::json!({"phonetic":null}))],
            })
            .unwrap();
        let cleared = engine.model().clone();
        let style = &cleared.blocks[0].content.as_ref().unwrap().runs[1].style;
        assert!(style.bold && style.phonetic.is_none());
        engine.undo().unwrap();
        assert_eq!(engine.model().blocks, annotated.blocks);
    }

    #[test]
    fn patch_inline_range_updates_only_selected_runs_and_is_atomic() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("p-1", "Hello"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        let wire = serde_json::to_value(DocumentCommand::PatchInlineRange {
            block_id: "p-1".into(),
            range: TextRange { start: 1, end: 4 },
            patch: InlineStylePatch {
                bold: Some(Some(true)),
                font_size: Some(Some(18.0)),
                ..Default::default()
            },
        })
        .unwrap();
        assert_eq!(wire["type"], "patchInlineRange");
        assert_eq!(wire["range"]["start"], 1);
        assert_eq!(wire["patch"]["fontSize"], 18.0);

        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::PatchInlineRange {
                    block_id: "p-1".into(),
                    range: TextRange { start: 1, end: 4 },
                    patch: InlineStylePatch {
                        bold: Some(Some(true)),
                        font_size: Some(Some(18.0)),
                        color: Some(Some("#3366ff".into())),
                        ..Default::default()
                    },
                }],
            })
            .unwrap();

        let runs = &engine.model().blocks[0].content.as_ref().unwrap().runs;
        let expected_runs = runs.clone();
        assert_eq!(runs.len(), 3);
        assert_eq!((runs[0].start, runs[0].end), (0, 1));
        assert_eq!(runs[0].style, InlineStyle::default());
        assert_eq!((runs[1].start, runs[1].end), (1, 4));
        assert!(runs[1].style.bold);
        assert_eq!(runs[1].style.font_size, Some(18.0));
        assert_eq!(runs[1].style.color.as_deref(), Some("#3366ff"));
        assert_eq!((runs[2].start, runs[2].end), (4, 5));

        let error = engine.execute(DocumentCommandBatch {
            base_revision: 6,
            commands: vec![DocumentCommand::PatchInlineRange {
                block_id: "p-1".into(),
                range: TextRange { start: 4, end: 2 },
                patch: InlineStylePatch {
                    bold: Some(Some(false)),
                    ..Default::default()
                },
            }],
        });
        assert!(matches!(
            error,
            Err(DocumentEngineError::InvalidInlineRange { .. })
        ));
        assert_eq!(engine.revision(), 6);
        assert_eq!(
            engine.model().blocks[0].content.as_ref().unwrap().runs,
            expected_runs
        );
    }

    #[test]
    fn table_image_edits_are_atomic_and_undoable() {
        let mut engine = engine();
        let mut block = table("table-1");
        let BlockData::Table(t) = &mut block.data else {
            unreachable!()
        };
        let cell = &mut t.rows[0].cells[0];
        let picture = |id: &str| oo_schema::TableCellImage {
            asset_id: id.into(),
            alt: String::new(),
            width: None,
            height: None,
        };
        cell.content = RichText {
            text: "甲\u{fffc}\u{fffc}".into(),
            runs: vec![],
        };
        cell.images = vec![picture("first"), picture("second")];
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block,
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let initial = engine.model().clone();
        let edit = |images| DocumentCommandBatch {
            base_revision: 5,
            commands: vec![DocumentCommand::ReplaceTableCellText {
                block_id: "table-1".into(),
                row_id: "row-a".into(),
                cell_id: "cell-a".into(),
                content: RichText {
                    text: "🙂\u{fffc}".into(),
                    runs: vec![],
                },
                images,
            }],
        };
        assert!(engine.execute(edit(None)).is_err());
        assert_eq!(initial, engine.model().clone());
        engine.execute(edit(Some(vec![picture("second")]))).unwrap();
        let edited = engine.model().clone();
        assert!(edited.blocks.iter().any(|b|matches!(&b.data,BlockData::Table(t) if t.rows[0].cells[0].images==[picture("second")])));
        engine.undo().unwrap();
        assert_eq!(initial, engine.model().clone());
    }

    #[test]
    fn format_table_cells_persists_row_and_cell_presentation_through_the_engine() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: table("table-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        let mut text_attrs = Map::new();
        text_attrs.insert("bold".into(), Value::Bool(true));
        text_attrs.insert("color".into(), Value::String("#f53f3f".into()));
        let changes = engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::FormatTableCells {
                    block_id: "table-1".into(),
                    selection: TableCellSelection::Row {
                        row_id: "row-a".into(),
                    },
                    patch: TableCellFormatPatch {
                        text_attrs,
                        fill_color: Some(Some("#fff2ac".into())),
                        horizontal_align: Some("center".into()),
                        vertical_align: Some("middle".into()),
                    },
                }],
            })
            .unwrap();

        assert_eq!(changes.changed_blocks, vec!["table-1".to_string()]);
        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected");
        };
        for cell in &table.rows[0].cells {
            assert_eq!(cell.style.fill_color.as_deref(), Some("#fff2ac"));
            assert_eq!(cell.style.horizontal_align.as_deref(), Some("center"));
            assert_eq!(cell.style.vertical_align.as_deref(), Some("middle"));
            assert!(cell.content.runs[0].style.bold);
            assert_eq!(cell.content.runs[0].style.color.as_deref(), Some("#f53f3f"));
        }
    }

    #[test]
    fn clear_format_patch_resets_all_presentation_but_keeps_the_link() {
        let mut style: InlineStyle = serde_json::from_value(serde_json::json!({
            "bold":true,"italic":true,"underline":true,"underlineStyle":"wavy","letterSpacing":1.5,
            "charScale":85,"strikethrough":true,"fontFamily":"Arial","westernFontFamily":"Georgia","fontSize":28,"color":"#ff0000",
            "highlight":"#ffff00","shading":"#eeeeee","verticalAlign":"superscript",
            "link":{"type":"external","url":"https://example.com"}
        })).unwrap();
        let link = style.link.clone();
        let patch = InlineStylePatch::clear_format();
        patch.validate().unwrap();
        apply_inline_style_patch(&mut style, &patch);
        assert_eq!(
            style,
            InlineStyle {
                link,
                ..Default::default()
            }
        );
    }

    #[test]
    fn table_inline_format_supports_tri_state_clear_and_atomic_history() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: table("table-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let set: DocumentCommand = serde_json::from_value(serde_json::json!({
            "type": "formatTableCells", "blockId": "table-1", "selection": { "kind": "all" },
            "patch": { "textAttrs": { "bold": true, "fontFamily": "Arial", "westernFontFamily":"Georgia", "fontSize": 24, "color": "#ff0000", "highlight": "#ffff00", "verticalAlign": "superscript" }, "fillColor": "#eeeeee" }
        })).unwrap();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![set],
            })
            .unwrap();
        let styled = engine.model().clone();
        let BlockData::Table(styled_table) = &styled.blocks[0].data else {
            panic!("table expected");
        };
        assert_eq!(
            styled_table.rows[0].cells[0].content.runs[0]
                .style
                .vertical_align,
            Some(VerticalAlign::Superscript)
        );
        assert_eq!(
            styled_table.rows[0].cells[0].content.runs[0]
                .style
                .western_font_family
                .as_deref(),
            Some("Georgia")
        );
        let clear: DocumentCommand = serde_json::from_value(serde_json::json!({
            "type": "formatTableCells", "blockId": "table-1", "selection": { "kind": "all" },
            "patch": { "textAttrs": { "bold": null, "fontFamily": null, "westernFontFamily":null, "fontSize": null, "color": null, "highlight": null, "verticalAlign": null }, "fillColor": null }
        })).unwrap();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![clear],
            })
            .unwrap();
        let cleared = engine.model().clone();
        let BlockData::Table(cleared_table) = &cleared.blocks[0].data else {
            panic!("table expected");
        };
        for row in &cleared_table.rows {
            for cell in &row.cells {
                assert!(cell.style.fill_color.is_none());
                for run in &cell.content.runs {
                    assert_eq!(run.style, InlineStyle::default());
                }
            }
        }
        engine.undo().unwrap();
        assert_eq!(engine.model(), &styled);
        engine.redo().unwrap();
        assert_eq!(engine.model(), &cleared);
    }

    #[test]
    fn empty_table_defaults_survive_reload_and_inherit_unicode_input_atomically() {
        let mut engine = engine();
        let mut block = table("table-1");
        let BlockData::Table(ref mut data) = block.data else {
            panic!("table");
        };
        for row in &mut data.rows {
            for cell in &mut row.cells {
                cell.content = RichText::default();
            }
        }
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block,
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let before = engine.model().clone();
        let command: DocumentCommand = serde_json::from_value(serde_json::json!({"type":"formatTableCells","blockId":"table-1","selection":{"kind":"all"},"patch":{"textAttrs":{"bold":true,"fontSize":26,"fontFamily":"Arial"}}})).unwrap();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![command],
            })
            .unwrap();
        let styled = engine.model().clone();
        engine.undo().unwrap();
        assert_eq!(engine.model(), &before);
        engine.redo().unwrap();
        assert_eq!(engine.model(), &styled);
        let json = serde_json::to_string(&styled).unwrap();
        let restored: DocumentModel = serde_json::from_str(&json).unwrap();
        let mut fresh = DocumentEngine::new(restored, 10).unwrap();
        fresh
            .execute(DocumentCommandBatch {
                base_revision: 10,
                commands: vec![DocumentCommand::ReplaceTableCellText {
                    images: None,
                    block_id: "table-1".into(),
                    row_id: "row-a".into(),
                    cell_id: "cell-b".into(),
                    content: RichText {
                        text: "甲🙂".into(),
                        runs: vec![],
                    },
                }],
            })
            .unwrap();
        let BlockData::Table(data) = &fresh.model().blocks[0].data else {
            panic!("table");
        };
        let cell = data.rows[0]
            .cells
            .iter()
            .find(|cell| cell.id == "cell-b")
            .unwrap();
        assert_eq!(cell.content.text, "甲🙂");
        assert_eq!(cell.content.runs[0].end, 2);
        assert!(cell.content.runs[0].style.bold);
        assert_eq!(cell.content.runs[0].style.font_size, Some(26.0));
        for row in &data.rows {
            for cell in &row.cells {
                assert!(cell.style.default_text_style.as_ref().unwrap().bold);
            }
        }
    }

    #[test]
    fn table_invalid_inline_patches_reject_the_entire_batch() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: table("table-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let before = engine.model().clone();
        for attrs in [
            serde_json::json!({ "color": "javascript:alert(1)" }),
            serde_json::json!({ "fontSize": 0 }),
            serde_json::json!({ "unknownStyle": true }),
            serde_json::json!({ "bold": "true" }),
        ] {
            let invalid: DocumentCommand = serde_json::from_value(serde_json::json!({
                "type": "formatTableCells", "blockId": "table-1", "selection": { "kind": "all" }, "patch": { "textAttrs": attrs }
            })).unwrap();
            assert!(engine
                .execute(DocumentCommandBatch {
                    base_revision: 5,
                    commands: vec![
                        DocumentCommand::ReplaceTableCellText {
                            images: None,
                            block_id: "table-1".into(),
                            row_id: "row-a".into(),
                            cell_id: "cell-b".into(),
                            content: RichText {
                                text: "must roll back".into(),
                                runs: vec![]
                            }
                        },
                        invalid,
                    ]
                })
                .is_err());
            assert_eq!(engine.model(), &before);
        }
    }

    #[test]
    fn table_cell_text_replacement_targets_one_stable_cell() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: table("table-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        let changes = engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::ReplaceTableCellText {
                    images: None,
                    block_id: "table-1".into(),
                    row_id: "row-a".into(),
                    cell_id: "cell-b".into(),
                    content: RichText {
                        text: "updated".into(),
                        runs: Vec::new(),
                    },
                }],
            })
            .unwrap();

        assert_eq!(changes.changed_blocks, vec!["table-1".to_string()]);
        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected");
        };
        assert_eq!(table.rows[0].cells[0].content.text, "first");
        assert_eq!(table.rows[0].cells[1].content.text, "updated");
    }

    #[test]
    fn table_cell_inline_patch_targets_only_the_selected_unicode_range() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: table("table-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::PatchTableCellInlineRange {
                    block_id: "table-1".into(),
                    row_id: "row-a".into(),
                    cell_id: "cell-a".into(),
                    range: TextRange { start: 1, end: 4 },
                    patch: InlineStylePatch {
                        bold: Some(Some(true)),
                        color: Some(Some("#165dff".into())),
                        ..Default::default()
                    },
                }],
            })
            .unwrap();

        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected");
        };
        let runs = &table.rows[0].cells[0].content.runs;
        assert_eq!(runs.len(), 3);
        assert_eq!((runs[0].start, runs[0].end), (0, 1));
        assert_eq!((runs[1].start, runs[1].end), (1, 4));
        assert!(runs[1].style.bold);
        assert_eq!(runs[1].style.color.as_deref(), Some("#165dff"));
        assert_eq!((runs[2].start, runs[2].end), (4, 5));
        assert_eq!(table.rows[0].cells[1].content.runs.len(), 1);
    }

    #[test]
    fn table_border_command_updates_and_clears_edges_by_stable_selection() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: table("table-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::SetTableBorders {
                    block_id: "table-1".into(),
                    selection: TableCellSelection::Cell {
                        row_id: "row-a".into(),
                        cell_id: "cell-b".into(),
                    },
                    patch: TableBorderPatch {
                        top: Some(Some(TableBorder {
                            style: TableBorderStyle::Solid,
                            color: "#1677ff".into(),
                            width: 1.0,
                        })),
                        ..TableBorderPatch::default()
                    },
                }],
            })
            .unwrap();
        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected");
        };
        assert_eq!(table.rows[0].cells[0].style.borders.top, None);
        assert_eq!(
            table.rows[0].cells[1]
                .style
                .borders
                .top
                .as_ref()
                .map(|border| &border.color),
            Some(&"#1677ff".to_string())
        );

        engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![DocumentCommand::SetTableBorders {
                    block_id: "table-1".into(),
                    selection: TableCellSelection::Cell {
                        row_id: "row-a".into(),
                        cell_id: "cell-b".into(),
                    },
                    patch: serde_json::from_value(serde_json::json!({"top": null})).unwrap(),
                }],
            })
            .unwrap();
        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected");
        };
        assert!(table.rows[0].cells[1].style.borders.top.is_none());
    }

    #[test]
    fn table_border_command_rejects_invalid_color_and_width() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: table("table-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let result = engine.execute(DocumentCommandBatch {
            base_revision: 5,
            commands: vec![DocumentCommand::SetTableBorders {
                block_id: "table-1".into(),
                selection: TableCellSelection::All,
                patch: TableBorderPatch {
                    bottom: Some(Some(TableBorder {
                        style: TableBorderStyle::Dashed,
                        color: "red".into(),
                        width: 64.0,
                    })),
                    ..TableBorderPatch::default()
                },
            }],
        });
        assert!(matches!(
            result,
            Err(DocumentEngineError::InvalidTableBorderPatch(_))
        ));
    }

    #[test]
    fn table_border_presets_resolve_outer_inner_and_diagonal_edges_in_engine() {
        let mut engine = engine();
        let mut block = table("table-1");
        let BlockData::Table(table) = &mut block.data else {
            panic!("table expected")
        };
        table.rows.push(TableRow {
            id: "row-b".into(),
            height: None,
            cells: vec![
                TableCell {
                    images: Vec::new(),
                    id: "cell-c".into(),
                    content: RichText::default(),
                    style: TableCellStyle::default(),
                },
                TableCell {
                    images: Vec::new(),
                    id: "cell-d".into(),
                    content: RichText::default(),
                    style: TableCellStyle::default(),
                },
            ],
        });
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block,
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let border = TableBorder {
            style: TableBorderStyle::Solid,
            color: "#1677ff".into(),
            width: 1.0,
        };
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::ApplyTableBorderPreset {
                    block_id: "table-1".into(),
                    selection: TableCellSelection::All,
                    preset: TableBorderPreset::Outer,
                    border: Some(border.clone()),
                }],
            })
            .unwrap();
        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table expected")
        };
        assert!(table.rows[0].cells[0].style.borders.top.is_some());
        assert!(table.rows[0].cells[0].style.borders.left.is_some());
        assert!(table.rows[0].cells[0].style.borders.right.is_none());
        assert!(table.rows[1].cells[1].style.borders.bottom.is_some());
        assert!(table.rows[1].cells[1].style.borders.right.is_some());

        engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![DocumentCommand::ApplyTableBorderPreset {
                    block_id: "table-1".into(),
                    selection: TableCellSelection::All,
                    preset: TableBorderPreset::InnerVertical,
                    border: Some(border.clone()),
                }],
            })
            .unwrap();
        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table expected")
        };
        assert!(table.rows[0].cells[0].style.borders.right.is_some());
        assert!(table.rows[0].cells[1].style.borders.left.is_some());

        engine
            .execute(DocumentCommandBatch {
                base_revision: 7,
                commands: vec![DocumentCommand::ApplyTableBorderPreset {
                    block_id: "table-1".into(),
                    selection: TableCellSelection::Cell {
                        row_id: "row-a".into(),
                        cell_id: "cell-a".into(),
                    },
                    preset: TableBorderPreset::DiagonalDown,
                    border: Some(border),
                }],
            })
            .unwrap();
        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table expected")
        };
        assert!(table.rows[0].cells[0].style.borders.diagonal_down.is_some());
    }

    #[test]
    fn table_structure_commands_target_stable_row_and_column_ids() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: table("table-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![
                    DocumentCommand::InsertTableRow {
                        block_id: "table-1".into(),
                        index: 1,
                        row: TableRow {
                            id: "row-b".into(),
                            height: None,
                            cells: vec![
                                TableCell {
                                    images: Vec::new(),
                                    id: "cell-c".into(),
                                    content: RichText::default(),
                                    style: TableCellStyle::default(),
                                },
                                TableCell {
                                    images: Vec::new(),
                                    id: "cell-d".into(),
                                    content: RichText::default(),
                                    style: TableCellStyle::default(),
                                },
                            ],
                        },
                    },
                    DocumentCommand::InsertTableColumn {
                        block_id: "table-1".into(),
                        index: 1,
                        column: TableColumn {
                            id: "column-c".into(),
                            width: None,
                        },
                        cells: vec![
                            TableCell {
                                images: Vec::new(),
                                id: "cell-e".into(),
                                content: RichText::default(),
                                style: TableCellStyle::default(),
                            },
                            TableCell {
                                images: Vec::new(),
                                id: "cell-f".into(),
                                content: RichText::default(),
                                style: TableCellStyle::default(),
                            },
                        ],
                    },
                    DocumentCommand::DeleteTableRow {
                        block_id: "table-1".into(),
                        row_id: "row-b".into(),
                    },
                    DocumentCommand::DeleteTableColumn {
                        block_id: "table-1".into(),
                        column_id: "column-c".into(),
                    },
                ],
            })
            .unwrap();

        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected");
        };
        assert_eq!(table.rows.len(), 1);
        assert_eq!(table.columns.len(), 2);
        assert_eq!(table.rows[0].cells.len(), 2);
        assert_eq!(table.rows[0].cells[0].content.text, "first");
        assert_eq!(table.rows[0].cells[1].content.text, "second");
    }

    #[test]
    fn table_column_width_command_updates_one_stable_column_atomically() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: table("table-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::SetTableColumnWidth {
                    block_id: "table-1".into(),
                    column_id: "column-b".into(),
                    width: 248.5,
                }],
            })
            .unwrap();

        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected");
        };
        assert_eq!(table.columns[0].width, None);
        assert_eq!(table.columns[1].width, Some(248.5));

        let invalid = engine.execute(DocumentCommandBatch {
            base_revision: 6,
            commands: vec![DocumentCommand::SetTableColumnWidth {
                block_id: "table-1".into(),
                column_id: "column-b".into(),
                width: 31.0,
            }],
        });
        assert!(matches!(
            invalid,
            Err(DocumentEngineError::InvalidTableSelection(_))
        ));
        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected");
        };
        assert_eq!(table.columns[1].width, Some(248.5));
    }

    #[test]
    fn table_row_height_command_updates_one_stable_row_atomically() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: table("table-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::SetTableRowHeight {
                    block_id: "table-1".into(),
                    row_id: "row-a".into(),
                    height: 72.0,
                }],
            })
            .unwrap();

        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected");
        };
        assert_eq!(table.rows[0].height, Some(72.0));

        let invalid = engine.execute(DocumentCommandBatch {
            base_revision: 6,
            commands: vec![DocumentCommand::SetTableRowHeight {
                block_id: "table-1".into(),
                row_id: "row-a".into(),
                height: 23.0,
            }],
        });
        assert!(matches!(
            invalid,
            Err(DocumentEngineError::InvalidTableSelection(_))
        ));
        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected");
        };
        assert_eq!(table.rows[0].height, Some(72.0));
    }

    #[test]
    fn table_range_formatting_uses_stable_row_and_column_ids() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: table("table-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::FormatTableCells {
                    block_id: "table-1".into(),
                    selection: TableCellSelection::Range {
                        start_row_id: "row-a".into(),
                        end_row_id: "row-a".into(),
                        start_column_id: "column-a".into(),
                        end_column_id: "column-b".into(),
                    },
                    patch: TableCellFormatPatch {
                        text_attrs: Map::new(),
                        fill_color: Some(Some("#d9e7ff".into())),
                        horizontal_align: None,
                        vertical_align: None,
                    },
                }],
            })
            .unwrap();

        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected");
        };
        assert!(table.rows[0]
            .cells
            .iter()
            .all(|cell| cell.style.fill_color.as_deref() == Some("#d9e7ff")));
    }

    #[test]
    fn table_merge_and_split_are_atomic_range_commands() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: table("table-1"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let range = TableRange {
            start_row_id: "row-a".into(),
            end_row_id: "row-a".into(),
            start_column_id: "column-a".into(),
            end_column_id: "column-b".into(),
        };
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::MergeTableCells {
                    block_id: "table-1".into(),
                    range: range.clone(),
                }],
            })
            .unwrap();
        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected")
        };
        assert_eq!(table.merged_ranges, vec![range.clone()]);
        engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![DocumentCommand::SplitTableCells {
                    block_id: "table-1".into(),
                    range,
                }],
            })
            .unwrap();
        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected")
        };
        assert!(table.merged_ranges.is_empty());
    }

    #[test]
    fn table_merge_absorbs_fully_enclosed_merged_ranges_but_rejects_partial_overlap() {
        let mut engine = engine();
        let mut table_block = table("table-1");
        let BlockData::Table(table) = &mut table_block.data else {
            panic!("table data expected")
        };
        table.columns.push(TableColumn {
            id: "column-c".into(),
            width: None,
        });
        table.rows[0].cells.push(TableCell {
            images: Vec::new(),
            id: "cell-c".into(),
            content: RichText::default(),
            style: TableCellStyle::default(),
        });
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: table_block,
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        let first_merge = TableRange {
            start_row_id: "row-a".into(),
            end_row_id: "row-a".into(),
            start_column_id: "column-a".into(),
            end_column_id: "column-b".into(),
        };
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::MergeTableCells {
                    block_id: "table-1".into(),
                    range: first_merge.clone(),
                }],
            })
            .unwrap();

        let partial_overlap = TableRange {
            start_row_id: "row-a".into(),
            end_row_id: "row-a".into(),
            start_column_id: "column-b".into(),
            end_column_id: "column-c".into(),
        };
        assert!(matches!(
            engine.execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![DocumentCommand::MergeTableCells {
                    block_id: "table-1".into(),
                    range: partial_overlap,
                }],
            }),
            Err(DocumentEngineError::InvalidTableSelection(_))
        ));

        let expanded_merge = TableRange {
            start_row_id: "row-a".into(),
            end_row_id: "row-a".into(),
            start_column_id: "column-a".into(),
            end_column_id: "column-c".into(),
        };
        engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![DocumentCommand::MergeTableCells {
                    block_id: "table-1".into(),
                    range: expanded_merge.clone(),
                }],
            })
            .unwrap();
        let BlockData::Table(table) = &engine.model().blocks[0].data else {
            panic!("table data expected")
        };
        assert_eq!(table.merged_ranges, vec![expanded_merge]);
    }

    #[test]
    fn todo_checked_state_is_a_semantic_transaction() {
        let mut engine = engine();
        let mut todo = paragraph("todo-1", "ship release");
        todo.kind = DocumentBlockKind::Todo;
        todo.data = BlockData::Todo(TodoBlock::default());
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: todo,
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::SetTodoChecked {
                    block_id: "todo-1".into(),
                    checked: true,
                }],
            })
            .unwrap();

        assert_eq!(
            engine.model().blocks[0].data,
            BlockData::Todo(TodoBlock { checked: true })
        );
        assert!(engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![DocumentCommand::SetTodoChecked {
                    block_id: "todo-1".into(),
                    checked: false,
                }],
            })
            .is_ok());
        assert_eq!(
            engine.model().blocks[0].data,
            BlockData::Todo(TodoBlock { checked: false })
        );
    }

    #[test]
    fn attachment_insertion_is_atomic_and_round_trips_through_history() {
        use oo_schema::AssetReferenceSource;
        let mut engine = engine();
        let command = |id: &str, file_name: &str, index| DocumentCommand::InsertAttachment {
            block_id: id.into(),
            attachment: AttachmentBlock {
                asset_id: "asset-1".into(),
                file_name: file_name.into(),
                size: 123,
            },
            parent_id: None,
            index,
        };
        let batch = |commands| DocumentCommandBatch {
            base_revision: 4,
            commands,
        };
        let invalid = batch(vec![
            command("valid", "季度说明.pdf", 0),
            command("bad", "../bad", 1),
        ]);
        assert!(engine.execute(invalid).is_err());
        assert_eq!(engine.revision(), 4);
        assert!(engine.model().root.is_empty());

        let change = engine
            .execute(batch(vec![command("file", "季度说明.pdf", 0)]))
            .unwrap();
        assert!(
            matches!(change.mutations.as_slice(), [Mutation::Insert { block, .. }] if block.id == "file")
        );
        let model = engine.model().clone();
        let block = engine.read_block("file").unwrap();
        assert_eq!(block.kind, DocumentBlockKind::Attachment);
        assert_eq!(model.plain_text(), "季度说明.pdf");
        let refs = model.asset_references();
        assert_eq!(refs.len(), 1);
        assert_eq!(refs[0].asset_id, "asset-1");
        assert_eq!(refs[0].expected_file_name.as_deref(), Some("季度说明.pdf"));
        assert_eq!(refs[0].expected_size, Some(123));
        let serialized = serde_json::to_value(&model).unwrap();
        assert_eq!(serialized["blocks"][0]["kind"]["type"], "attachment");
        assert_eq!(
            serde_json::from_value::<DocumentModel>(serialized).unwrap(),
            model
        );
        engine.undo().unwrap();
        assert!(engine.model().asset_references().is_empty());
        engine.redo().unwrap();
        assert_eq!(engine.model(), &model);
    }

    #[test]
    fn word_insert_commands_create_typed_blocks_and_support_undo_redo() {
        let mut engine = engine();
        let text = |value: &str| RichText {
            text: value.into(),
            runs: Vec::new(),
        };
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![
                    DocumentCommand::InsertQuote {
                        block_id: "quote-1".into(),
                        content: text("quoted"),
                        parent_id: None,
                        index: 0,
                    },
                    DocumentCommand::InsertTodo {
                        block_id: "todo-1".into(),
                        content: text("ship"),
                        checked: true,
                        parent_id: None,
                        index: 1,
                    },
                    DocumentCommand::InsertLink {
                        block_id: "link-1".into(),
                        content: text("docs"),
                        url: "https://openoffice.example/docs".into(),
                        parent_id: None,
                        index: 2,
                    },
                    DocumentCommand::InsertDivider {
                        block_id: "divider-1".into(),
                        parent_id: None,
                        index: 3,
                    },
                ],
            })
            .unwrap();
        assert!(matches!(
            engine.read_block("quote-1").unwrap().kind,
            DocumentBlockKind::Quote
        ));
        assert_eq!(
            engine.read_block("todo-1").unwrap().data,
            BlockData::Todo(TodoBlock { checked: true })
        );
        assert_eq!(
            engine.read_block("link-1").unwrap().data,
            BlockData::Link(LinkBlock {
                url: "https://openoffice.example/docs".into()
            })
        );
        assert!(matches!(
            engine.read_block("divider-1").unwrap().kind,
            DocumentBlockKind::Divider
        ));
        engine.undo().unwrap();
        assert!(engine.read_block("quote-1").is_err());
        engine.redo().unwrap();
        assert_eq!(engine.model().root.len(), 4);
    }

    #[test]
    fn deep_headings_are_atomic_and_filterable_in_the_directory() {
        let mut engine = engine();
        let mut commands = vec![];
        for level in 7..=9 {
            let id = format!("heading-{level}");
            commands.push(DocumentCommand::InsertBlock {
                block: paragraph(&id, "分节"),
                parent_id: None,
                index: usize::from(level - 7),
            });
            commands.push(DocumentCommand::ConvertBlock {
                block_id: id,
                kind: DocumentBlockKind::Heading { level },
            });
        }
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands,
            })
            .unwrap();
        let toc = export::TocSettings::from_raw(&Value::Null);
        assert_eq!(
            toc.items(engine.model())
                .map(|entry| entry.level)
                .collect::<Vec<_>>(),
            [7, 8, 9]
        );
        assert_eq!(
            export::TocSettings::from_raw(&serde_json::json!({"maxLevel":8}))
                .items(engine.model())
                .count(),
            2
        );
        let before = engine.model().clone();
        let commands = [1, 10]
            .into_iter()
            .map(|level| DocumentCommand::ConvertBlock {
                block_id: format!("heading-{}", if level == 1 { 7 } else { 9 }),
                kind: DocumentBlockKind::Heading { level },
            })
            .collect();
        assert!(engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands
            })
            .is_err());
        assert_eq!(engine.model(), &before);
        engine.undo().unwrap();
        assert!(engine.model().blocks.is_empty());
    }

    #[test]
    fn paragraph_and_inline_presentation_patches_cover_typed_style_fields() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("style-1", "styled"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::SetBlockPresentation {
                    block_id: "style-1".into(),
                    patch: BlockPresentationPatch {
                        named_style: Some(Some(ParagraphStyleRef {
                            name: "正文".into(),
                        })),
                        ..Default::default()
                    },
                }],
            })
            .unwrap();
        assert_eq!(
            engine
                .read_block("style-1")
                .unwrap()
                .presentation
                .named_style,
            Some(ParagraphStyleRef {
                name: "正文".into()
            })
        );
        engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![DocumentCommand::PatchInlineRange {
                    block_id: "style-1".into(),
                    range: TextRange { start: 0, end: 6 },
                    patch: InlineStylePatch {
                        vertical_align: Some(Some(VerticalAlign::Superscript)),
                        ..Default::default()
                    },
                }],
            })
            .unwrap();
        assert_eq!(
            engine
                .read_block("style-1")
                .unwrap()
                .content
                .as_ref()
                .unwrap()
                .runs[0]
                .style
                .vertical_align,
            Some(VerticalAlign::Superscript)
        );
    }

    #[test]
    fn tab_stops_and_default_change_atomically_and_reject_invalid_positions() {
        use oo_schema::{ParagraphTabStop, TabAlignment, TabLeader};
        let doc = DocumentModel {
            root: vec!["p".into()],
            blocks: vec![paragraph("p", "费\t3.50")],
            ..Default::default()
        };
        let mut engine = DocumentEngine::new(doc.clone(), 1).unwrap();
        let batch = |positions: Vec<u16>, interval| DocumentCommandBatch {
            base_revision: 1,
            commands: vec![
                DocumentCommand::SetDefaultTabStop {
                    twips: Some(interval),
                },
                DocumentCommand::SetBlockPresentation {
                    block_id: "p".into(),
                    patch: BlockPresentationPatch {
                        tab_stops: Some(Some(
                            positions
                                .into_iter()
                                .map(|position_twips| ParagraphTabStop {
                                    position_twips,
                                    align: TabAlignment::Decimal,
                                    leader: TabLeader::Dot,
                                })
                                .collect(),
                        )),
                        ..Default::default()
                    },
                },
            ],
        };
        for positions in [
            vec![0],
            vec![500, 500],
            vec![400, 200],
            vec![31681],
            (1..=65).collect(),
        ] {
            assert!(engine.execute(batch(positions, 720)).is_err());
            assert_eq!(engine.model(), &doc);
        }
        assert!(engine.execute(batch(vec![500], 0)).is_err());
        engine.execute(batch(vec![1440, 2880], 720)).unwrap();
        let saved = engine.model().clone();
        assert_eq!(saved.page_semantics.default_tab_stop_twips, Some(720));
        assert_eq!(saved.blocks[0].presentation.tab_stops.len(), 2);
        engine.undo().unwrap();
        assert_eq!(engine.model(), &doc);
        engine.redo().unwrap();
        assert_eq!(engine.model(), &saved);
    }

    #[test]
    fn grid_and_both_overrides_are_one_undoable_transaction() {
        let model = DocumentModel {
            root: vec!["p".into()],
            blocks: vec![paragraph("p", "中AB")],
            ..Default::default()
        };
        let mut engine = DocumentEngine::new(model.clone(), 4).unwrap();
        let batch = |pitch| DocumentCommandBatch {
            base_revision: 4,
            commands: vec![
                DocumentCommand::SetBlockPresentation {
                    block_id: "p".into(),
                    patch: BlockPresentationPatch {
                        snap_to_grid: Some(Some(false)),
                        ..Default::default()
                    },
                },
                DocumentCommand::PatchInlineRange {
                    block_id: "p".into(),
                    range: TextRange { start: 1, end: 3 },
                    patch: InlineStylePatch {
                        snap_to_grid: Some(Some(false)),
                        ..Default::default()
                    },
                },
                DocumentCommand::SetPageSetup {
                    page_setup: Some(oo_schema::PageSetup {
                        width: 600.,
                        height: 800.,
                        margin_left: 72.,
                        margin_top: 72.,
                        margin_right: 72.,
                        margin_bottom: 72.,
                        grid: Some(oo_schema::DocumentGrid {
                            line_pitch_twips: Some(pitch),
                            char_space: Some(8192),
                        }),
                    }),
                },
            ],
        };
        assert!(engine.execute(batch(0)).is_err());
        assert_eq!(engine.model(), &model);
        engine.execute(batch(480)).unwrap();
        let p = engine.read_block("p").unwrap();
        assert_eq!(p.presentation.snap_to_grid, Some(false));
        assert!(p
            .content
            .as_ref()
            .unwrap()
            .runs
            .iter()
            .any(|r| r.start == 1 && r.style.snap_to_grid == Some(false)));
        engine.undo().unwrap();
        assert_eq!(engine.model(), &model);
    }

    #[test]
    fn western_font_patch_inherits_clears_and_undoes() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("mixed", "中Ab文"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        let patch = |base_revision, family: Option<&str>| DocumentCommandBatch {
            base_revision,
            commands: vec![DocumentCommand::PatchInlineRange {
                block_id: "mixed".into(),
                range: TextRange { start: 1, end: 3 },
                patch: InlineStylePatch {
                    western_font_family: Some(family.map(String::from)),
                    ..Default::default()
                },
            }],
        };
        let runs = |engine: &DocumentEngine| {
            engine
                .read_block("mixed")
                .unwrap()
                .content
                .as_ref()
                .unwrap()
                .runs
                .clone()
        };
        assert!(engine.execute(patch(5, Some(" "))).is_err());
        engine.execute(patch(5, Some("Arial"))).unwrap();
        let saved = runs(&engine);
        assert!(saved.iter().any(|r| r.start == 1
            && r.end == 3
            && r.style.western_font_family.as_deref() == Some("Arial")));
        engine.execute(patch(6, None)).unwrap();
        assert!(runs(&engine)
            .iter()
            .all(|r| r.style.western_font_family.is_none()));
        engine.undo().unwrap();
        assert_eq!(runs(&engine), saved);
    }

    #[test]
    fn font_family_is_a_free_css_stack_not_a_color() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("font-1", "styled"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        // A full CSS font stack must pass the patch validator; it is not a color.
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::PatchInlineRange {
                    block_id: "font-1".into(),
                    range: TextRange { start: 0, end: 6 },
                    patch: InlineStylePatch {
                        font_family: Some(Some(
                            "\"Noto Sans SC\", \"PingFang SC\", sans-serif".into(),
                        )),
                        ..Default::default()
                    },
                }],
            })
            .unwrap();
        assert_eq!(
            engine
                .read_block("font-1")
                .unwrap()
                .content
                .as_ref()
                .unwrap()
                .runs[0]
                .style
                .font_family
                .as_deref(),
            Some("\"Noto Sans SC\", \"PingFang SC\", sans-serif")
        );
        // color still enforces the hex/rgb contract.
        let error = engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![DocumentCommand::PatchInlineRange {
                    block_id: "font-1".into(),
                    range: TextRange { start: 0, end: 1 },
                    patch: InlineStylePatch {
                        color: Some(Some("not-a-color".into())),
                        ..Default::default()
                    },
                }],
            })
            .unwrap_err();
        assert!(matches!(
            error,
            DocumentEngineError::InvalidInlinePatch(message)
                if message.contains("颜色")
        ));
    }

    #[test]
    fn link_target_is_owned_by_typed_semantic_commands() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("link-1", "Open Office"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::ConvertToLink {
                    block_id: "link-1".into(),
                    url: "https://openoffice.example".into(),
                }],
            })
            .unwrap();
        assert_eq!(engine.model().blocks[0].kind, DocumentBlockKind::Link);
        assert_eq!(
            engine.model().blocks[0].data,
            BlockData::Link(LinkBlock {
                url: "https://openoffice.example".into(),
            })
        );

        engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![DocumentCommand::SetLinkTarget {
                    block_id: "link-1".into(),
                    url: "https://docs.openoffice.example".into(),
                }],
            })
            .unwrap();
        assert_eq!(
            engine.model().blocks[0].data,
            BlockData::Link(LinkBlock {
                url: "https://docs.openoffice.example".into(),
            })
        );
    }

    #[test]
    fn code_config_is_owned_by_a_typed_semantic_command() {
        let mut engine = engine();
        let mut code = paragraph("code-1", "const answer = 42;");
        code.kind = DocumentBlockKind::Code;
        code.data = BlockData::Code(CodeBlockConfig::default());
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: code,
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();

        let config = CodeBlockConfig {
            language: "typescript".into(),
            theme: "oneDarkPro".into(),
            height: 320,
            ..CodeBlockConfig::default()
        };
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::SetCodeConfig {
                    block_id: "code-1".into(),
                    config: config.clone(),
                }],
            })
            .unwrap();
        assert_eq!(engine.model().blocks[0].data, BlockData::Code(config));
    }

    #[test]
    fn block_text_replacement_is_a_semantic_transaction() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("text-1", "before"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::ReplaceBlockText {
                    block_id: "text-1".into(),
                    content: RichText {
                        text: "after".into(),
                        runs: vec![InlineRun {
                            start: 0,
                            end: 5,
                            style: InlineStyle {
                                bold: true,
                                ..Default::default()
                            },
                        }],
                    },
                }],
            })
            .unwrap();
        assert_eq!(
            engine.model().blocks[0].content.as_ref().unwrap().text,
            "after"
        );
        assert_eq!(
            engine.model().blocks[0].content.as_ref().unwrap().runs[0].style,
            InlineStyle {
                bold: true,
                ..Default::default()
            }
        );
    }

    #[test]
    fn reset_block_is_the_only_document_clear_command_and_retired_update_is_rejected() {
        let retired = serde_json::from_value::<DocumentCommand>(serde_json::json!({
            "type": "updateBlock",
            "blockId": "p-1",
            "patch": { "content": { "text": "legacy", "runs": [] } }
        }));
        assert!(
            retired.is_err(),
            "generic update must not remain a wire command"
        );

        let mut engine = DocumentEngine::new(DocumentModel::empty(), 4).unwrap();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::ResetBlock {
                    block_id: "block-1".into(),
                }],
            })
            .unwrap();
        let root = &engine.model().blocks[0];
        assert_eq!(root.kind, DocumentBlockKind::Paragraph);
        assert_eq!(root.presentation, BlockPresentation::default());
        assert_eq!(root.content.as_ref().unwrap().text, "");
        assert_eq!(root.data, BlockData::None);
    }

    #[test]
    fn block_conversion_creates_required_typed_data_in_one_transaction() {
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("convert-1", "draft"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::ConvertBlock {
                    block_id: "convert-1".into(),
                    kind: DocumentBlockKind::Todo,
                }],
            })
            .unwrap();
        assert_eq!(engine.model().blocks[0].kind, DocumentBlockKind::Todo);
        assert_eq!(
            engine.model().blocks[0].data,
            BlockData::Todo(TodoBlock::default())
        );

        engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![DocumentCommand::SetTodoChecked {
                    block_id: "convert-1".into(),
                    checked: true,
                }],
            })
            .unwrap();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 7,
                commands: vec![DocumentCommand::ConvertBlock {
                    block_id: "convert-1".into(),
                    kind: DocumentBlockKind::Todo,
                }],
            })
            .unwrap();
        assert_eq!(
            engine.model().blocks[0].data,
            BlockData::Todo(TodoBlock { checked: true })
        );
    }

    #[test]
    fn transaction_inserts_updates_moves_and_deletes_blocks() {
        let mut engine = engine();
        let inserted = engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("p-1", "hello"),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        assert_eq!(inserted.revision, 5);
        assert_eq!(engine.model().root, vec!["p-1"]);

        let updated = engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![DocumentCommand::ReplaceBlockText {
                    block_id: "p-1".into(),
                    content: RichText {
                        text: "updated".into(),
                        runs: Vec::new(),
                    },
                }],
            })
            .unwrap();
        assert!(!updated.structure_changed);
        assert_eq!(
            engine.model().blocks[0].content.as_ref().unwrap().text,
            "updated"
        );

        engine
            .execute(DocumentCommandBatch {
                base_revision: 6,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("p-2", "tail"),
                    parent_id: None,
                    index: 1,
                }],
            })
            .unwrap();

        let deleted = engine
            .execute(DocumentCommandBatch {
                base_revision: 7,
                commands: vec![DocumentCommand::DeleteBlock {
                    block_id: "p-1".into(),
                }],
            })
            .unwrap();
        assert_eq!(deleted.changed_blocks, vec!["p-1"]);
        assert_eq!(engine.model().root, vec!["p-2"]);
    }

    #[test]
    fn deleting_the_last_root_block_is_rejected_atomically() {
        let mut engine = DocumentEngine::new(
            DocumentModel {
                root: vec!["p-1".into()],
                blocks: vec![paragraph("p-1", "only")],
                page_setup: None,
                page_semantics: Default::default(),
                references: Default::default(),
            },
            9,
        )
        .unwrap();
        let error = engine
            .execute(DocumentCommandBatch {
                base_revision: 9,
                commands: vec![DocumentCommand::DeleteBlock {
                    block_id: "p-1".into(),
                }],
            })
            .unwrap_err();
        assert!(matches!(
            error,
            DocumentEngineError::CannotDeleteLastRootBlock
        ));
        assert_eq!(engine.revision(), 9);
        assert_eq!(engine.model().root, vec!["p-1"]);
    }

    #[test]
    fn structural_changes_invalidate_the_affected_containers() {
        let mut engine = DocumentEngine::new(
            DocumentModel {
                root: vec!["page".into(), "tail".into()],
                blocks: vec![
                    DocumentBlock {
                        id: "page".into(),
                        kind: DocumentBlockKind::Page,
                        presentation: BlockPresentation::default(),
                        content: None,
                        children: vec![],
                        data: BlockData::None,
                    },
                    paragraph("tail", "tail"),
                ],
                page_setup: None,
                page_semantics: Default::default(),
                references: Default::default(),
            },
            0,
        )
        .unwrap();
        let inserted = engine
            .execute(DocumentCommandBatch {
                base_revision: 0,
                commands: vec![DocumentCommand::InsertBlock {
                    block: paragraph("p-1", "inside"),
                    parent_id: Some("page".into()),
                    index: 0,
                }],
            })
            .unwrap();
        assert_eq!(inserted.changed_blocks, vec!["p-1", "page"]);

        let moved = engine
            .execute(DocumentCommandBatch {
                base_revision: 1,
                commands: vec![DocumentCommand::MoveBlock {
                    block_id: "p-1".into(),
                    parent_id: None,
                    index: 1,
                }],
            })
            .unwrap();
        assert_eq!(moved.changed_blocks, vec!["p-1", "page"]);
    }

    #[test]
    fn nested_move_and_delete_preserve_tree_invariants() {
        let mut engine = DocumentEngine::new(
            DocumentModel {
                root: vec!["page".into(), "tail".into()],
                blocks: vec![
                    DocumentBlock {
                        id: "page".into(),
                        kind: DocumentBlockKind::Page,
                        presentation: BlockPresentation::default(),
                        content: None,
                        children: vec!["p-1".into()],
                        data: BlockData::None,
                    },
                    paragraph("p-1", "inside"),
                    paragraph("tail", "tail"),
                ],
                page_setup: None,
                page_semantics: Default::default(),
                references: Default::default(),
            },
            0,
        )
        .unwrap();

        engine
            .execute(DocumentCommandBatch {
                base_revision: 0,
                commands: vec![DocumentCommand::MoveBlock {
                    block_id: "p-1".into(),
                    parent_id: None,
                    index: 1,
                }],
            })
            .unwrap();
        assert_eq!(engine.model().root, vec!["page", "p-1", "tail"]);

        engine
            .execute(DocumentCommandBatch {
                base_revision: 1,
                commands: vec![DocumentCommand::MoveBlock {
                    block_id: "p-1".into(),
                    parent_id: Some("page".into()),
                    index: 0,
                }],
            })
            .unwrap();

        let error = engine
            .execute(DocumentCommandBatch {
                base_revision: 2,
                commands: vec![DocumentCommand::MoveBlock {
                    block_id: "page".into(),
                    parent_id: Some("p-1".into()),
                    index: 0,
                }],
            })
            .unwrap_err();
        assert!(matches!(
            error,
            DocumentEngineError::CannotMoveIntoDescendant { .. }
        ));
        assert!(engine.model().validate().is_ok());
    }

    #[test]
    fn custom_columns_validate_before_commit_and_undo() {
        let mut engine = engine();
        let set = |widths, gap_twips| DocumentCommandBatch {
            base_revision: 4,
            commands: vec![DocumentCommand::SetPageAppearance {
                appearance: Some(oo_schema::DocumentPageAppearance {
                    columns: oo_schema::PageColumns::Custom(oo_schema::CustomColumns {
                        widths,
                        gap_twips,
                        separator: false,
                    }),
                    shading: "#FFFFFF".into(),
                    watermark: None,
                }),
            }],
        };
        for batch in [
            set([20, 70, 0], 200),
            set([5, 55, 40], 200),
            set([25, 75, 0], 1441),
        ] {
            assert!(engine.execute(batch).is_err());
            assert!(engine.model().page_semantics.appearance.is_none());
        }
        engine.execute(set([20, 30, 50], 360)).unwrap();
        assert!(engine.model().page_semantics.appearance.is_some());
        engine.undo().unwrap();
        assert!(engine.model().page_semantics.appearance.is_none());
    }

    #[test]
    fn page_appearance_is_atomic_projected_and_undoable() {
        use oo_schema::{DocumentPageAppearance, DocumentWatermark, PageColumns, WatermarkDensity};
        let mut engine = engine();
        let style = DocumentPageAppearance {
            columns: PageColumns::Left,
            shading: "#EDF7EE".into(),
            watermark: Some(DocumentWatermark {
                text: "审阅 & 核对".into(),
                density: WatermarkDensity::Dense,
                color: "#168053".into(),
                opacity: 0.18,
            }),
        };
        let command = |style| DocumentCommand::SetPageAppearance {
            appearance: Some(style),
        };
        let result = engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![command(style.clone())],
            })
            .unwrap();
        assert!(
            matches!(&result.mutations[..], [Mutation::SetPageSemantics{after, ..}] if after.appearance.as_ref()==Some(&style))
        );
        assert_eq!(
            print_projection::document_print_projection(engine.model(), 5).sections[0]
                .appearance
                .as_ref(),
            Some(&style)
        );
        let mut invalid = style.clone();
        invalid.watermark.as_mut().unwrap().opacity = 0.8;
        assert!(engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands: vec![
                    DocumentCommand::SetPageAppearance { appearance: None },
                    command(invalid)
                ]
            })
            .is_err());
        assert_eq!(engine.revision(), 5);
        assert_eq!(
            engine.model().page_semantics.appearance.as_ref(),
            Some(&style)
        );
        engine.undo().unwrap();
        assert!(engine.model().page_semantics.appearance.is_none());
        engine.redo().unwrap();
        assert_eq!(engine.model().page_semantics.appearance, Some(style));
    }

    #[test]
    fn failed_batch_is_atomic_and_revision_is_checked() {
        let mut engine = engine();
        let error = engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![
                    DocumentCommand::InsertBlock {
                        block: paragraph("p-1", "kept?"),
                        parent_id: None,
                        index: 0,
                    },
                    DocumentCommand::MoveBlock {
                        block_id: "missing".into(),
                        parent_id: None,
                        index: 0,
                    },
                ],
            })
            .unwrap_err();
        assert!(matches!(error, DocumentEngineError::MissingBlock(_)));
        assert!(engine.model().blocks.is_empty());
        assert_eq!(engine.revision(), 4);

        let error = engine
            .execute(DocumentCommandBatch {
                base_revision: 3,
                commands: vec![DocumentCommand::SetPageSetup { page_setup: None }],
            })
            .unwrap_err();
        assert!(matches!(
            error,
            DocumentEngineError::RevisionConflict { .. }
        ));
    }

    #[test]
    fn failed_transaction_does_not_detach_the_copy_on_write_snapshot() {
        let mut engine = engine();
        let before = engine.model().clone();
        let error = engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::MoveBlock {
                    block_id: "missing".into(),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap_err();
        assert!(matches!(error, DocumentEngineError::MissingBlock(_)));
        assert_eq!(before, *engine.model());
    }

    #[test]
    fn extension_blocks_are_preserved_as_first_class_data() {
        let extension = DocumentBlock {
            id: "ext-1".into(),
            kind: DocumentBlockKind::Extension {
                type_id: "diagram".into(),
            },
            presentation: BlockPresentation::default(),
            content: None,
            children: Vec::new(),
            data: BlockData::Extension(BlockExtension {
                type_id: "diagram".into(),
                raw: serde_json::json!({"provider": "x"}),
            }),
        };
        let mut engine = engine();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 4,
                commands: vec![DocumentCommand::InsertBlock {
                    block: extension.clone(),
                    parent_id: None,
                    index: 0,
                }],
            })
            .unwrap();
        assert_eq!(engine.model().blocks[0], extension);
    }

    #[test]
    fn nested_delete_failure_rolls_back_model_and_indexes_without_snapshot_clone() {
        let model = DocumentModel {
            root: vec!["page".into(), "tail".into()],
            blocks: vec![
                DocumentBlock {
                    id: "page".into(),
                    kind: DocumentBlockKind::Page,
                    presentation: BlockPresentation::default(),
                    content: None,
                    children: vec!["group".into()],
                    data: BlockData::None,
                },
                DocumentBlock {
                    id: "group".into(),
                    kind: DocumentBlockKind::Callout,
                    presentation: BlockPresentation::default(),
                    content: None,
                    children: vec!["leaf".into()],
                    data: BlockData::None,
                },
                paragraph("leaf", "nested"),
                paragraph("tail", "tail"),
            ],
            page_setup: None,
            page_semantics: Default::default(),
            references: Default::default(),
        };
        let mut engine = DocumentEngine::new(model.clone(), 10).unwrap();
        let error = engine
            .execute(DocumentCommandBatch {
                base_revision: 10,
                commands: vec![
                    DocumentCommand::DeleteBlock {
                        block_id: "page".into(),
                    },
                    DocumentCommand::MoveBlock {
                        block_id: "missing".into(),
                        parent_id: None,
                        index: 0,
                    },
                ],
            })
            .unwrap_err();
        assert!(matches!(error, DocumentEngineError::MissingBlock(_)));
        assert_eq!(*engine.model(), model);
        assert_eq!(engine.revision(), 10);
        assert!(engine.model().validate().is_ok());
        assert!(engine.journal().is_empty());
    }

    #[test]
    fn journal_exposes_container_invalidation_and_nested_inverse() {
        let mut engine = DocumentEngine::new(
            DocumentModel {
                root: vec!["page".into(), "tail".into()],
                blocks: vec![
                    DocumentBlock {
                        id: "page".into(),
                        kind: DocumentBlockKind::Page,
                        presentation: BlockPresentation::default(),
                        content: None,
                        children: Vec::new(),
                        data: BlockData::None,
                    },
                    paragraph("tail", "tail"),
                ],
                page_setup: None,
                page_semantics: Default::default(),
                references: Default::default(),
            },
            0,
        )
        .unwrap();
        let result = engine.execute(DocumentCommandBatch {
            base_revision: 0,
            commands: vec![DocumentCommand::InsertBlock {
                block: DocumentBlock {
                    id: "child".into(),
                    kind: DocumentBlockKind::Callout,
                    presentation: BlockPresentation::default(),
                    content: None,
                    children: vec!["tail".into()],
                    data: BlockData::None,
                },
                parent_id: Some("page".into()),
                index: 0,
            }],
        });
        // Existing root `tail` cannot become a child of the inserted block, so this deliberately
        // invalid transaction must not leave an insertion behind.
        assert!(result.is_err());
        assert_eq!(engine.model().root, vec!["page", "tail"]);
        assert!(engine.journal().is_empty());

        let result = engine
            .execute(DocumentCommandBatch {
                base_revision: 0,
                commands: vec![DocumentCommand::InsertBlock {
                    block: DocumentBlock {
                        id: "child".into(),
                        kind: DocumentBlockKind::Callout,
                        presentation: BlockPresentation::default(),
                        content: None,
                        children: Vec::new(),
                        data: BlockData::None,
                    },
                    parent_id: Some("page".into()),
                    index: 0,
                }],
            })
            .unwrap();
        assert_eq!(result.changed_containers, vec!["page"]);
        assert_eq!(engine.journal().len(), 1);
        assert!(matches!(
            engine.journal().last_inverse().unwrap().as_slice(),
            [Mutation::RemoveInserted { .. }]
        ));
    }

    #[test]
    fn undo_redo_replays_content_data_and_nested_structure() {
        let mut engine = DocumentEngine::new(
            DocumentModel {
                root: vec!["page".into(), "tail".into()],
                blocks: vec![
                    DocumentBlock {
                        id: "page".into(),
                        kind: DocumentBlockKind::Page,
                        presentation: BlockPresentation::default(),
                        content: None,
                        children: Vec::new(),
                        data: BlockData::None,
                    },
                    paragraph("tail", "tail"),
                ],
                page_setup: None,
                page_semantics: Default::default(),
                references: Default::default(),
            },
            0,
        )
        .unwrap();
        let mut code = paragraph("code", "one");
        code.kind = DocumentBlockKind::Code;
        code.data = oo_schema::BlockData::Code(oo_schema::CodeBlockConfig::default());
        engine
            .execute(DocumentCommandBatch {
                base_revision: 0,
                commands: vec![DocumentCommand::InsertBlock {
                    block: code,
                    parent_id: Some("page".into()),
                    index: 0,
                }],
            })
            .unwrap();

        let config = oo_schema::CodeBlockConfig {
            title: "Example".into(),
            ..oo_schema::CodeBlockConfig::default()
        };
        engine
            .execute(DocumentCommandBatch {
                base_revision: 1,
                commands: vec![
                    DocumentCommand::ReplaceBlockText {
                        block_id: "code".into(),
                        content: RichText {
                            text: "two".into(),
                            runs: Vec::new(),
                        },
                    },
                    DocumentCommand::SetCodeConfig {
                        block_id: "code".into(),
                        config,
                    },
                ],
            })
            .unwrap();
        assert_eq!(
            engine
                .store
                .block("code")
                .unwrap()
                .content
                .as_ref()
                .unwrap()
                .text,
            "two"
        );

        let undone = engine.undo().unwrap();
        assert_eq!(
            engine
                .store
                .block("code")
                .unwrap()
                .content
                .as_ref()
                .unwrap()
                .text,
            "one"
        );
        assert!(matches!(
            undone.mutations.as_slice(),
            [Mutation::Update { .. }, Mutation::Update { .. }]
        ));
        engine.redo().unwrap();
        assert_eq!(
            engine
                .store
                .block("code")
                .unwrap()
                .content
                .as_ref()
                .unwrap()
                .text,
            "two"
        );
        assert!(matches!(
            engine.store.block("code").unwrap().data,
            oo_schema::BlockData::Code(_)
        ));

        engine.undo().unwrap();
        engine.undo().unwrap();
        assert_eq!(engine.model().root, vec!["page", "tail"]);
        assert!(!engine.journal().can_undo());
        assert!(engine.journal().can_redo());
        engine.redo().unwrap();
        engine.redo().unwrap();
        assert_eq!(engine.model().root, vec!["page", "tail"]);
        assert_eq!(engine.store.block("page").unwrap().children, vec!["code"]);
        assert_eq!(
            engine
                .store
                .block("code")
                .unwrap()
                .content
                .as_ref()
                .unwrap()
                .text,
            "two"
        );
        assert!(engine.model().validate().is_ok());
    }

    #[test]
    fn undo_redo_restores_and_removes_nested_subtrees() {
        let mut engine = DocumentEngine::new(
            DocumentModel {
                root: vec!["page".into(), "tail".into()],
                blocks: vec![
                    DocumentBlock {
                        id: "page".into(),
                        kind: DocumentBlockKind::Page,
                        presentation: BlockPresentation::default(),
                        content: None,
                        children: vec!["group".into()],
                        data: BlockData::None,
                    },
                    DocumentBlock {
                        id: "group".into(),
                        kind: DocumentBlockKind::Callout,
                        presentation: BlockPresentation::default(),
                        content: None,
                        children: vec!["leaf".into()],
                        data: BlockData::None,
                    },
                    paragraph("leaf", "nested"),
                    paragraph("tail", "tail"),
                ],
                page_setup: None,
                page_semantics: Default::default(),
                references: Default::default(),
            },
            0,
        )
        .unwrap();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 0,
                commands: vec![DocumentCommand::DeleteBlock {
                    block_id: "group".into(),
                }],
            })
            .unwrap();
        assert_eq!(
            engine.store.block("page").unwrap().children,
            Vec::<String>::new()
        );
        assert!(engine.store.block("group").is_err());

        engine.undo().unwrap();
        assert_eq!(engine.store.block("page").unwrap().children, vec!["group"]);
        assert_eq!(engine.store.block("group").unwrap().children, vec!["leaf"]);
        assert_eq!(
            engine
                .store
                .block("leaf")
                .unwrap()
                .content
                .as_ref()
                .unwrap()
                .text,
            "nested"
        );
        assert!(engine.model().validate().is_ok());

        engine.redo().unwrap();
        assert_eq!(
            engine.store.block("page").unwrap().children,
            Vec::<String>::new()
        );
        assert!(engine.store.block("group").is_err());
        assert!(engine.model().validate().is_ok());
    }

    #[test]
    fn page_semantics_commands_are_atomic_and_undoable() {
        let mut model = DocumentModel::empty();
        model.root = vec!["p-1".into()];
        model.blocks = vec![paragraph("p-1", "one")];
        let mut engine = DocumentEngine::new(model, 0).unwrap();

        engine
            .execute(DocumentCommandBatch {
                base_revision: 0,
                commands: vec![
                    DocumentCommand::UpsertSection {
                        section: DocumentSection {
                            break_type: None,
                            columns: None,
                            id: "section-1".into(),
                            start_block_id: "p-1".into(),
                            page_setup: None,
                            header: None,
                            footer: None,
                            page_numbering: None,
                        },
                        index: 0,
                    },
                    DocumentCommand::UpsertNote {
                        note_kind: DocumentNoteKind::Footnote,
                        note: DocumentNote {
                            id: "footnote-1".into(),
                            anchor: oo_schema::DocumentTextAnchor {
                                block_id: "p-1".into(),
                                row_id: None,
                                cell_id: None,
                                start: 0,
                                end: 1,
                            },
                            content: vec![RichText {
                                text: "note".into(),
                                runs: Vec::new(),
                            }],
                        },
                    },
                ],
            })
            .unwrap();
        assert_eq!(engine.model().page_semantics.sections.len(), 1);
        assert_eq!(engine.model().page_semantics.footnotes.len(), 1);

        engine.undo().unwrap();
        assert!(engine.model().page_semantics.sections.is_empty());
        assert!(engine.model().page_semantics.footnotes.is_empty());

        engine.redo().unwrap();
        assert_eq!(engine.model().page_semantics.sections[0].id, "section-1");
        assert_eq!(engine.model().page_semantics.footnotes[0].id, "footnote-1");
    }
    #[test]
    fn reference_commands_and_inline_links_are_atomic_undoable_and_derived() {
        let mut model = DocumentModel::empty();
        model.blocks[0].content = Some(RichText {
            text: "A中🙂Z".into(),
            runs: vec![],
        });
        let first = model.root[0].clone();
        let mut caption = model.blocks[0].clone();
        caption.id = "caption".into();
        caption.content = Some(RichText {
            text: "说明文字".into(),
            runs: vec![],
        });
        let mut engine = DocumentEngine::new(model.clone(), 0).unwrap();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 0,
                commands: vec![
                    DocumentCommand::PatchInlineRange {
                        block_id: first.clone(),
                        range: TextRange { start: 1, end: 3 },
                        patch: InlineStylePatch {
                            link: Some(Some(InlineLink::External {
                                url: "https://example.org".into(),
                            })),
                            ..Default::default()
                        },
                    },
                    DocumentCommand::InsertBlock {
                        block: caption,
                        parent_id: None,
                        index: 1,
                    },
                    DocumentCommand::UpsertBookmark {
                        bookmark: DocumentBookmark {
                            id: "bookmark".into(),
                            name: "目标".into(),
                            block_id: first.clone(),
                        },
                    },
                    DocumentCommand::UpsertCaption {
                        caption: DocumentCaption {
                            chapter_level: None,
                            chapter_separator: None,
                            hide_label: false,
                            id: "caption-ref".into(),
                            block_id: "caption".into(),
                            target_block_id: first.clone(),
                            label: "图".into(),
                        },
                    },
                ],
            })
            .unwrap();
        assert_eq!(
            engine.model().blocks[0].content.as_ref().unwrap().text,
            "A中🙂Z"
        );
        assert!(engine.model().blocks[0]
            .content
            .as_ref()
            .unwrap()
            .runs
            .iter()
            .any(|run| run.start == 1 && run.end == 3 && run.style.link.is_some()));
        assert_eq!(
            oo_schema::resolve_document_reference(
                engine.model(),
                "caption-ref",
                &oo_schema::ReferenceDisplay::LabelAndNumber
            )
            .unwrap()
            .1,
            "图 1"
        );
        let after = engine.model().clone();
        engine.undo().unwrap();
        assert_eq!(engine.model(), &model);
        engine.redo().unwrap();
        assert_eq!(engine.model(), &after);
        let revision = engine.revision();
        assert!(engine
            .execute(DocumentCommandBatch {
                base_revision: revision,
                commands: vec![DocumentCommand::UpsertBookmark {
                    bookmark: DocumentBookmark {
                        id: "duplicate".into(),
                        name: "目标".into(),
                        block_id: first.clone()
                    }
                }]
            })
            .is_err());
        assert_eq!(engine.model(), &after);
        engine
            .execute(DocumentCommandBatch {
                base_revision: revision,
                commands: vec![DocumentCommand::DeleteBlock { block_id: first }],
            })
            .unwrap();
        assert!(oo_schema::resolve_document_reference(
            engine.model(),
            "caption-ref",
            &oo_schema::ReferenceDisplay::Number
        )
        .is_none());
        engine.undo().unwrap();
        assert_eq!(engine.model(), &after);
    }

    #[test]
    fn textbox_updates_are_one_reversible_shape_transaction() {
        let mut engine = DocumentEngine::new(DocumentModel::empty(), 0).unwrap();
        let frame = |label: &str, x: u32| BlockExtension {
            type_id: "oo.shape".into(),
            raw: serde_json::json!({"shapeKind":"rectangle","textBox":true,"vertical":true,"label":label,"offsetX":x,"align":"left"}),
        };
        let block = DocumentBlock {
            id: "text-box".into(),
            kind: DocumentBlockKind::Extension {
                type_id: "oo.shape".into(),
            },
            presentation: Default::default(),
            content: None,
            children: vec![],
            data: BlockData::Extension(frame("", 0)),
        };
        engine
            .execute(DocumentCommandBatch {
                base_revision: 0,
                commands: vec![DocumentCommand::InsertBlock {
                    block,
                    parent_id: None,
                    index: 1,
                }],
            })
            .unwrap();
        let before = engine.model().clone();
        let mut edited = frame("第一行\n第二行", 0);
        edited.raw["wrapSide"] = "left".into();
        edited.raw["textWarp"] = "textWave1".into();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 1,
                commands: vec![
                    DocumentCommand::MoveBlock {
                        block_id: "text-box".into(),
                        parent_id: None,
                        index: 0,
                    },
                    DocumentCommand::SetExtensionData {
                        block_id: "text-box".into(),
                        data: edited.clone(),
                    },
                ],
            })
            .unwrap();
        let after = engine.model().clone();
        assert_eq!(after.root[0], "text-box");
        assert!(crate::export::export_html(&after, "示例").contains("data-text-warp=\"textWave1\""));
        engine.undo().unwrap();
        assert_eq!(engine.model(), &before);
        engine.redo().unwrap();
        assert_eq!(engine.model(), &after);
    }

    #[test]
    fn protected_prompt_styles_have_scalar_ranges_and_atomic_history() {
        let mut engine = DocumentEngine::new(DocumentModel::empty(), 0).unwrap();
        let data = |end: usize| BlockExtension {
            type_id: "oo.control".into(),
            raw: serde_json::json!({"controlKind":"prompt","value":"项🙂A","promptRunsV1":[
                {"start":0,"end":2,"style":{"bold":true}},
                {"start":2,"end":end,"style":{"fontFamily":"Arial"}}
            ]}),
        };
        let block = DocumentBlock {
            id: "prompt".into(),
            kind: DocumentBlockKind::Extension {
                type_id: "oo.control".into(),
            },
            presentation: BlockPresentation::default(),
            content: None,
            children: vec![],
            data: BlockData::Extension(BlockExtension {
                type_id: "oo.control".into(),
                raw: serde_json::json!({"controlKind":"prompt","value":""}),
            }),
        };
        engine
            .execute(DocumentCommandBatch {
                base_revision: 0,
                commands: vec![DocumentCommand::InsertBlock {
                    block,
                    parent_id: None,
                    index: 1,
                }],
            })
            .unwrap();
        let before = engine.model().clone();
        let set = |end| DocumentCommand::SetExtensionData {
            block_id: "prompt".into(),
            data: data(end),
        };
        assert!(engine
            .execute(DocumentCommandBatch {
                base_revision: 1,
                commands: vec![set(3), set(4)]
            })
            .is_err());
        assert_eq!(engine.model(), &before);
        engine
            .execute(DocumentCommandBatch {
                base_revision: 1,
                commands: vec![set(3)],
            })
            .unwrap();
        let after = engine.model().clone();
        let html = crate::export::export_html(&after, "控件");
        assert!(html.contains("Arial") && html.contains("项🙂"));
        engine.undo().unwrap();
        assert_eq!(engine.model(), &before);
        engine.redo().unwrap();
        assert_eq!(engine.model(), &after);
    }

    #[test]
    fn set_extension_data_updates_extension_atomically_and_supports_undo() {
        let mut engine = DocumentEngine::new(DocumentModel::empty(), 0).unwrap();
        let formula = DocumentBlock {
            id: "formula-1".into(),
            kind: DocumentBlockKind::Extension {
                type_id: "oo.formula".into(),
            },
            presentation: BlockPresentation::default(),
            content: None,
            children: Vec::new(),
            data: BlockData::Extension(BlockExtension {
                type_id: "oo.formula".into(),
                raw: serde_json::json!({ "latex": "a^2 + b^2 = c^2" }),
            }),
        };
        engine
            .execute(DocumentCommandBatch {
                base_revision: 0,
                commands: vec![DocumentCommand::InsertBlock {
                    block: formula,
                    parent_id: None,
                    index: 1,
                }],
            })
            .unwrap();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 1,
                commands: vec![DocumentCommand::SetExtensionData {
                    block_id: "formula-1".into(),
                    data: BlockExtension {
                        type_id: "oo.formula".into(),
                        raw: serde_json::json!({ "latex": "E = mc^2" }),
                    },
                }],
            })
            .unwrap();
        let updated = engine.store.block("formula-1").unwrap();
        assert_eq!(
            updated.data,
            BlockData::Extension(BlockExtension {
                type_id: "oo.formula".into(),
                raw: serde_json::json!({ "latex": "E = mc^2" }),
            })
        );
        // Mismatched typeId must fail atomically
        assert!(engine
            .execute(DocumentCommandBatch {
                base_revision: 2,
                commands: vec![DocumentCommand::SetExtensionData {
                    block_id: "formula-1".into(),
                    data: BlockExtension {
                        type_id: "oo.toc".into(),
                        raw: serde_json::json!({}),
                    },
                }],
            })
            .is_err());
        engine.undo().unwrap();
        let reverted = engine.store.block("formula-1").unwrap();
        assert_eq!(
            reverted.data,
            BlockData::Extension(BlockExtension {
                type_id: "oo.formula".into(),
                raw: serde_json::json!({ "latex": "a^2 + b^2 = c^2" }),
            })
        );
    }

    #[test]
    fn delete_block_cascades_notes_and_sections_and_supports_undo_redo() {
        let mut model = DocumentModel::empty();
        model.root = vec!["block-1".into(), "block-2".into(), "callout-1".into()];
        model.blocks = vec![
            paragraph("block-1", "First paragraph"),
            paragraph("block-2", "Second paragraph"),
            DocumentBlock {
                id: "callout-1".into(),
                kind: DocumentBlockKind::Callout,
                presentation: BlockPresentation::default(),
                content: None,
                children: vec!["nested-1".into()],
                data: BlockData::None,
            },
            paragraph("nested-1", "Nested child"),
        ];
        model.page_semantics.sections.push(DocumentSection {
            break_type: None,
            columns: None,
            id: "section-1".into(),
            start_block_id: "block-1".into(),
            page_setup: None,
            header: None,
            footer: None,
            page_numbering: None,
        });
        model.page_semantics.footnotes.push(DocumentNote {
            id: "fn-root".into(),
            anchor: oo_schema::DocumentTextAnchor {
                block_id: "block-1".into(),
                row_id: None,
                cell_id: None,
                start: 0,
                end: 5,
            },
            content: vec![RichText {
                text: "root footnote".into(),
                runs: Vec::new(),
            }],
        });
        model.page_semantics.footnotes.push(DocumentNote {
            id: "fn-nested".into(),
            anchor: oo_schema::DocumentTextAnchor {
                block_id: "nested-1".into(),
                row_id: None,
                cell_id: None,
                start: 0,
                end: 6,
            },
            content: vec![RichText {
                text: "nested footnote".into(),
                runs: Vec::new(),
            }],
        });
        model.page_semantics.endnotes.push(DocumentNote {
            id: "en-root".into(),
            anchor: oo_schema::DocumentTextAnchor {
                block_id: "block-1".into(),
                row_id: None,
                cell_id: None,
                start: 0,
                end: 0,
            },
            content: vec![RichText {
                text: "root endnote".into(),
                runs: Vec::new(),
            }],
        });
        let mut engine = DocumentEngine::new(model, 0).unwrap();

        // Deleting block-1 removes its footnote & endnote and shifts section-1 to block-2.
        engine
            .execute(DocumentCommandBatch {
                base_revision: 0,
                commands: vec![DocumentCommand::DeleteBlock {
                    block_id: "block-1".into(),
                }],
            })
            .unwrap();
        assert_eq!(engine.model().root, vec!["block-2", "callout-1"]);
        assert_eq!(engine.model().page_semantics.footnotes.len(), 1);
        assert_eq!(engine.model().page_semantics.footnotes[0].id, "fn-nested");
        assert!(engine.model().page_semantics.endnotes.is_empty());
        assert_eq!(
            engine.model().page_semantics.sections[0].start_block_id,
            "block-2"
        );
        assert!(engine.model().validate().is_ok());

        // Deleting callout-1 also removes fn-nested anchored on its child nested-1.
        engine
            .execute(DocumentCommandBatch {
                base_revision: 1,
                commands: vec![DocumentCommand::DeleteBlock {
                    block_id: "callout-1".into(),
                }],
            })
            .unwrap();
        assert!(engine.model().page_semantics.footnotes.is_empty());
        assert!(engine.model().validate().is_ok());

        // Undo both deletions and confirm notes & section start come back intact.
        engine.undo().unwrap();
        assert_eq!(engine.model().page_semantics.footnotes.len(), 1);
        assert_eq!(engine.model().page_semantics.footnotes[0].id, "fn-nested");
        engine.undo().unwrap();
        assert_eq!(engine.model().root, vec!["block-1", "block-2", "callout-1"]);
        assert_eq!(engine.model().page_semantics.footnotes.len(), 2);
        assert_eq!(engine.model().page_semantics.endnotes.len(), 1);
        assert_eq!(
            engine.model().page_semantics.sections[0].start_block_id,
            "block-1"
        );
        assert!(engine.model().validate().is_ok());

        // Redo repeatedly to confirm idempotent journal replay.
        engine.redo().unwrap();
        assert_eq!(engine.model().root, vec!["block-2", "callout-1"]);
        assert!(engine.model().page_semantics.endnotes.is_empty());
        assert_eq!(
            engine.model().page_semantics.sections[0].start_block_id,
            "block-2"
        );
        engine.undo().unwrap();
        assert_eq!(
            engine.model().page_semantics.sections[0].start_block_id,
            "block-1"
        );
        assert!(engine.model().validate().is_ok());
    }

    #[test]
    fn delete_block_batch_with_explicit_delete_note_is_idempotent_and_text_shortening_clamps_anchors(
    ) {
        let mut model = DocumentModel::empty();
        model.root = vec!["block-1".into(), "block-2".into()];
        model.blocks = vec![
            paragraph("block-1", "Hello world"),
            paragraph("block-2", "Keep me"),
        ];
        model.page_semantics.footnotes.push(DocumentNote {
            id: "fn-1".into(),
            anchor: oo_schema::DocumentTextAnchor {
                block_id: "block-1".into(),
                row_id: None,
                cell_id: None,
                start: 6,
                end: 11,
            },
            content: vec![RichText {
                text: "note 1".into(),
                runs: Vec::new(),
            }],
        });
        let mut engine = DocumentEngine::new(model, 0).unwrap();

        // Shortening text clamps note anchor instead of failing schema validation.
        engine
            .execute(DocumentCommandBatch {
                base_revision: 0,
                commands: vec![DocumentCommand::ReplaceBlockText {
                    block_id: "block-1".into(),
                    content: RichText {
                        text: "Hi".into(),
                        runs: Vec::new(),
                    },
                }],
            })
            .unwrap();
        assert_eq!(engine.model().page_semantics.footnotes[0].anchor.start, 2);
        assert_eq!(engine.model().page_semantics.footnotes[0].anchor.end, 2);

        // Legacy batch combining DeleteBlock + explicit DeleteNote still succeeds cleanly.
        engine
            .execute(DocumentCommandBatch {
                base_revision: 1,
                commands: vec![
                    DocumentCommand::DeleteBlock {
                        block_id: "block-1".into(),
                    },
                    DocumentCommand::DeleteNote {
                        note_kind: DocumentNoteKind::Footnote,
                        note_id: "fn-1".into(),
                    },
                ],
            })
            .unwrap();
        assert!(engine.model().page_semantics.footnotes.is_empty());

        // Standalone DeleteNote on nonexistent note still fails with MissingNote.
        let err = engine.execute(DocumentCommandBatch {
            base_revision: 2,
            commands: vec![DocumentCommand::DeleteNote {
                note_kind: DocumentNoteKind::Footnote,
                note_id: "does-not-exist".into(),
            }],
        });
        assert!(matches!(err, Err(DocumentEngineError::MissingNote(_))));
    }
}
