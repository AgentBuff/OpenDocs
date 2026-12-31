import type { SheetModel, SpreadsheetModel } from "@open-office/schema/artifact";
import type { SemanticCommandInput } from "@open-office/sdk";
import {
  createSheetCommand,
  groupAxisCommand, setAxisGroupCollapsedCommand,
  setColumnDimensionsCommand, setRowDimensionsCommand,
  setSheetMetadataCommand,
  formatRangeCommand,
  mergeCellsCommand,
  renameSheetCommand,
  setAutoFilterCommand,
  editNamedRangeCommand,
  setCalculationModeCommand,
  setCellFormulaCommand,
  setFreezePaneCommand,
  setColumnLayoutCommand, setRowLayoutCommand,
  upsertChartCommand,
  upsertPivotCommand,
  upsertMediaCommand,
  upsertConditionalFormatCommand,
  upsertDataValidationCommand,
  upsertFilterColumnCommand,
} from "@open-office/spreadsheet-ui";

/**
 * Build canonical semantic commands to faithfully clone one SheetModel (cells,
 * formulas, attrs/checkboxes, styles, merged ranges, freeze panes, row and column layout,
 * auto-filters, conditional formatting rules, and data validations) into a
 * target sheet ID.
 */
export function buildCloneSheetCommands(
  source: SheetModel,
  targetSheetId: string,
  options: { renameTarget?: boolean; targetName?: string; idPrefix?: string; sheetIds?: ReadonlyMap<string, string> } = {},
): SemanticCommandInput[] {
  const cmds: SemanticCommandInput[] = [];
  const prefix = options.idPrefix ?? `clone-${Date.now()}`;

  if (options.renameTarget) {
    cmds.push(renameSheetCommand(targetSheetId, options.targetName ?? source.name));
  }

  if (source.metadata.columnCount != null)
    cmds.push(setColumnDimensionsCommand(targetSheetId,source.metadata.columnCount));
  if (source.metadata.rowCount != null)
    cmds.push(setRowDimensionsCommand(targetSheetId,source.metadata.rowCount));
  for (const axis of ["row","column"] as const) {
    const groups = axis === "row" ? source.metadata.rowGroups : source.metadata.columnGroups;
    for (const {start,end,collapsed} of groups ?? []) {
      cmds.push(groupAxisCommand(targetSheetId,axis,start,end));
      if (collapsed) cmds.push(setAxisGroupCollapsedCommand(targetSheetId,axis,start,end,true));
    }
  }

  const pivots = source.metadata.pivots ?? [];
  for (const cell of source.cells) {
    if (pivots.some(({ output: r }) => cell.row >= r.startRow && cell.row <= r.endRow &&
      cell.column >= r.startColumn && cell.column <= r.endColumn)) continue;
    const attrs = { ...cell.attrs };
    const link = attrs.internalLink;
    if (link) {
      // A tab copy duplicates its own local definitions. Workbook names
      // and names scoped to other sheets keep their original destinations.
      const scope = link.namedRange?.scopeSheetId;
      const remap = (id: string) => options.sheetIds?.get(id) ?? (id === source.id ? targetSheetId : id);
      const sheetId = options.sheetIds || !link.namedRange || scope === source.id ? remap(link.sheetId) : link.sheetId;
      attrs.internalLink = { sheetId, range: { ...link.range }, ...(link.namedRange ? {
        namedRange: { ...link.namedRange, scopeSheetId: scope ? remap(scope) : null },
      } : {}) };
    }
    if (cell.formula) {
      cmds.push(setCellFormulaCommand(targetSheetId, cell.row, cell.column, cell.formula, attrs));
    } else if (cell.value !== undefined || attrs.hyperlink || attrs.internalLink) {
      cmds.push({
        typeId: "spreadsheet.setCell",
        payload: {
          type: "setCell",
          sheetId: targetSheetId,
          row: cell.row,
          column: cell.column,
          value: cell.value,
          formula: null,
          attrs,
        },
      });
    }
    if (cell.style) {
      cmds.push(
        formatRangeCommand(
          targetSheetId,
          { startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column },
          JSON.parse(JSON.stringify(cell.style)),
        ),
      );
    }
  }

  source.metadata.media?.forEach((item, index) => {
    cmds.push(upsertMediaCommand(targetSheetId, { ...item, id: `${prefix}-media-${index}`, anchor: { ...item.anchor } }));
  });
  source.metadata.charts?.forEach((chart, index) => {
    cmds.push(upsertChartCommand(targetSheetId, { ...chart, id: `${prefix}-chart-${index}`, range: { ...chart.range } }));
  });

  for (const merged of source.metadata.mergedRanges ?? []) {
    cmds.push(mergeCellsCommand(targetSheetId, { ...merged }));
  }

  if (source.metadata.freeze && (source.metadata.freeze.rows > 0 || source.metadata.freeze.columns > 0)) {
    cmds.push(setFreezePaneCommand(targetSheetId, source.metadata.freeze.rows, source.metadata.freeze.columns));
  }

  if (source.metadata.columnLayout?.length)
    cmds.push(setColumnLayoutCommand(targetSheetId, source.metadata.columnLayout.map(c => ({ ...c }))));

  for (const rowEntry of source.metadata.rowLayout ?? []) {
    const patch: { height?: number; hidden?: boolean } = {};
    if (typeof rowEntry.height === "number") patch.height = rowEntry.height;
    if (rowEntry.hidden) patch.hidden = true;
    if (patch.height !== undefined || patch.hidden !== undefined) {
      cmds.push(setRowLayoutCommand(targetSheetId, rowEntry.row, rowEntry.row, patch));
    }
  }

  if (source.metadata.autoFilter) {
    cmds.push(setAutoFilterCommand(targetSheetId, { ...source.metadata.autoFilter.range }));
    for (const colFilter of source.metadata.autoFilter.columns ?? []) {
      cmds.push(
        upsertFilterColumnCommand(
          targetSheetId,
          colFilter.column,
          JSON.parse(JSON.stringify(colFilter.predicate)),
        ),
      );
    }
  }

  (source.metadata.conditionalFormats ?? []).forEach((rule, idx) => {
    const cloned = JSON.parse(JSON.stringify(rule)) as typeof rule;
    cloned.id = `${prefix}-cf-${idx}`;
    cmds.push(upsertConditionalFormatCommand(targetSheetId, cloned));
  });

  (source.metadata.dataValidations ?? []).forEach((rule, idx) => {
    const cloned = JSON.parse(JSON.stringify(rule)) as typeof rule;
    cloned.id = `${prefix}-dv-${idx}`;
    cmds.push(upsertDataValidationCommand(targetSheetId, cloned));
  });

  pivots.forEach(({ source: link, fields, output }, i) => {
    const sheetId = options.sheetIds?.get(link.sheetId) ?? (source.id === link.sheetId ? targetSheetId : link.sheetId);
    cmds.push(upsertPivotCommand(targetSheetId, prefix + "-pivot-" + i, { ...link, sheetId }, fields, output.startRow, output.startColumn));
  });
  if (source.metadata.smartTable) cmds.push(setSheetMetadataCommand(targetSheetId, { ...source.metadata, smartTable: { ...source.metadata.smartTable, automations: undefined } }));
  return cmds;
}

/**
 * Build canonical semantic commands to clone an entire SpreadsheetModel (all
 * sheets, metadata, and calculation mode) into a newly created workbook whose
 * initial empty sheet has ID `initialSheetId`.
 */
export function buildDuplicateWorkbookCommands(
  model: SpreadsheetModel,
  initialSheetId: string,
  idPrefix = `dup-${Date.now()}`,
): SemanticCommandInput[] {
  const cmds: SemanticCommandInput[] = [];
  if (model.metadata.calculationMode) {
    cmds.push(setCalculationModeCommand(model.metadata.calculationMode));
  }
  const sheetIds = new Map(model.sheets.map((sheet, i) => [sheet.id, i ? idPrefix + "-sheet-" + i : initialSheetId]));
  for (const sheet of model.sheets.slice(1)) cmds.push(createSheetCommand(sheetIds.get(sheet.id)!, sheet.name));
  for (const named of model.metadata.namedRanges ?? []) {
    cmds.push(editNamedRangeCommand(null, {
      ...named, sheetId: sheetIds.get(named.sheetId)!,
      scopeSheetId: named.scopeSheetId ? sheetIds.get(named.scopeSheetId)! : null,
    }));
  }
  model.sheets.forEach((sheet, idx) => {
    if (idx === 0) {
      cmds.push(
        ...buildCloneSheetCommands(sheet, initialSheetId, {
          sheetIds,
          renameTarget: true,
          targetName: sheet.name,
          idPrefix: `${idPrefix}-s0`,
        }),
      );
    } else {
      const nextSheetId = `${idPrefix}-sheet-${idx}`;
      cmds.push(
        ...buildCloneSheetCommands(sheet, nextSheetId, {
          sheetIds,
          renameTarget: false,
          idPrefix: `${idPrefix}-s${idx}`,
        }),
      );
    }
  });
  // A pivot may reference a sheet that appears later in tab order.
  return [...cmds.filter(c => c.typeId !== "spreadsheet.upsertPivot"), ...cmds.filter(c => c.typeId === "spreadsheet.upsertPivot")];
}
