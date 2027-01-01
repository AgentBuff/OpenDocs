//! Transport-only browser bindings. Every write delegates to the existing canonical engine.
use oo_protocol::{CommandRecord, SnapshotEnvelope};
use oo_schema::ArtifactPayload;
use serde::Deserialize;
use serde_json::{json, Value};
use wasm_bindgen::prelude::*;

fn error(error: impl std::fmt::Display) -> String {
    error.to_string()
}

fn apply(snapshot_json: &str, records_json: &str) -> Result<Value, String> {
    let mut snapshot: SnapshotEnvelope = serde_json::from_str(snapshot_json).map_err(error)?;
    snapshot.validate().map_err(error)?;
    let records: Vec<CommandRecord> = serde_json::from_str(records_json).map_err(error)?;
    let namespace = match &snapshot.artifact.payload {
        ArtifactPayload::Spreadsheet(_) => "spreadsheet",
        ArtifactPayload::Presentation(_) => "presentation",
        ArtifactPayload::Whiteboard(_) => "whiteboard",
        _ => return Err("此绑定只接受表格、演示文稿或白板".into()),
    };
    for record in &records {
        let kind = record
            .payload
            .get("type")
            .and_then(Value::as_str)
            .ok_or("缺少命令type")?;
        let expected = if namespace == "spreadsheet" {
            let command: oo_spreadsheet::SpreadsheetCommand =
                serde_json::from_value(record.payload.clone()).map_err(error)?;
            command.type_id().to_string()
        } else {
            format!("{namespace}.{kind}")
        };
        if record.type_id != expected {
            return Err("命令typeId与payload不一致".into());
        }
    }
    let commands = Value::Array(records.into_iter().map(|record| record.payload).collect());
    let revision = snapshot.artifact.revision;
    let change = match snapshot.artifact.payload {
        ArtifactPayload::Spreadsheet(model) => {
            let mut engine =
                oo_spreadsheet::SpreadsheetEngine::new(model, revision).map_err(error)?;
            let change = match engine.execute(oo_spreadsheet::SpreadsheetCommandBatch {
                base_revision: revision,
                commands: serde_json::from_value(commands).map_err(error)?,
            }) {
                Ok(change) => change,
                Err(oo_spreadsheet::SpreadsheetEngineError::NoChanges) => {
                    snapshot.artifact.payload =
                        ArtifactPayload::Spreadsheet(engine.model().clone());
                    return Ok(
                        json!({"snapshot": snapshot, "changed": false, "changeSet": {
                            "revision": revision, "invalidation": oo_protocol::Invalidation::default(), "mutations": []
                        }}),
                    );
                }
                Err(reason) => return Err(error(reason)),
            };
            snapshot.artifact.revision = change.revision;
            snapshot.artifact.payload = ArtifactPayload::Spreadsheet(engine.model().clone());
            serde_json::to_value(change).map_err(error)?
        }
        ArtifactPayload::Presentation(model) => {
            let mut engine =
                oo_presentation::PresentationEngine::new(model, revision).map_err(error)?;
            let change = engine
                .execute(oo_presentation::PresentationCommandBatch {
                    base_revision: revision,
                    commands: serde_json::from_value(commands).map_err(error)?,
                })
                .map_err(error)?;
            snapshot.artifact.revision = change.revision;
            snapshot.artifact.payload = ArtifactPayload::Presentation(engine.deck().clone());
            serde_json::to_value(change).map_err(error)?
        }
        ArtifactPayload::Whiteboard(model) => {
            let mut engine =
                oo_whiteboard::WhiteboardEngine::new(model, revision).map_err(error)?;
            let change = engine
                .execute(oo_whiteboard::WhiteboardCommandBatch {
                    base_revision: revision,
                    commands: serde_json::from_value(commands).map_err(error)?,
                })
                .map_err(error)?;
            snapshot.artifact.revision = change.revision;
            snapshot.artifact.payload = ArtifactPayload::Whiteboard(engine.model().clone());
            serde_json::to_value(change).map_err(error)?
        }
        _ => unreachable!(),
    };
    snapshot.validate().map_err(error)?;
    Ok(json!({"snapshot": snapshot, "changeSet": change, "changed": true}))
}

#[wasm_bindgen(js_name = applyCommands)]
pub fn apply_commands(snapshot_json: &str, records_json: &str) -> Result<String, JsValue> {
    apply(snapshot_json, records_json)
        .and_then(|value| serde_json::to_string(&value).map_err(error))
        .map_err(|error| JsValue::from_str(&error))
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct GridRequest {
    sheet_id: String,
    #[serde(flatten)]
    viewport: oo_spreadsheet::GridViewport,
}

#[derive(Deserialize)]
struct PivotRequest {
    source: oo_schema::SheetLink,
    fields: Option<oo_schema::PivotFields>,
}

#[wasm_bindgen(js_name = previewPivot)]
pub fn preview_pivot(snapshot_json: &str, request_json: &str) -> Result<String, JsValue> {
    fn project(snapshot_json: &str, request_json: &str) -> Result<String, String> {
        let snapshot: SnapshotEnvelope = serde_json::from_str(snapshot_json).map_err(error)?;
        snapshot.validate().map_err(error)?;
        let ArtifactPayload::Spreadsheet(model) = snapshot.artifact.payload else {
            return Err("不是表格快照".into());
        };
        let request: PivotRequest = serde_json::from_str(request_json).map_err(error)?;
        let view = oo_spreadsheet::pivot::preview(&model, &request.source, request.fields)
            .map_err(error)?;
        serde_json::to_string(&view).map_err(error)
    }
    project(snapshot_json, request_json).map_err(|e| JsValue::from_str(&e))
}

/// A read-only projection handle, scoped to one artifact. No commands or
/// cached results are written through this binding.
#[wasm_bindgen]
pub struct ManualSpreadsheetProjection {
    artifact_id: String,
    grid: oo_spreadsheet::projection::ManualGrid,
}

impl ManualSpreadsheetProjection {
    fn capture(snapshot_json: &str, previous: Option<&Self>) -> Result<Self, String> {
        let snapshot: SnapshotEnvelope = serde_json::from_str(snapshot_json).map_err(error)?;
        snapshot.validate().map_err(error)?;
        let artifact_id = snapshot.artifact.artifact_id;
        let ArtifactPayload::Spreadsheet(model) = snapshot.artifact.payload else {
            return Err("不是表格快照".into());
        };
        let prior = previous
            .filter(|p| p.artifact_id == artifact_id)
            .map(|p| &p.grid);
        let grid = oo_spreadsheet::projection::ManualGrid::capture(model, prior)?;
        Ok(Self { artifact_id, grid })
    }
}

#[wasm_bindgen]
impl ManualSpreadsheetProjection {
    #[wasm_bindgen(constructor)]
    pub fn new(snapshot_json: &str) -> Result<Self, JsValue> {
        Self::capture(snapshot_json, None).map_err(|e| JsValue::from_str(&e))
    }

    pub fn advance(&self, snapshot_json: &str) -> Result<Self, JsValue> {
        Self::capture(snapshot_json, Some(self)).map_err(|e| JsValue::from_str(&e))
    }

    pub fn project(&self, request_json: &str) -> Result<String, JsValue> {
        let request: GridRequest =
            serde_json::from_str(request_json).map_err(|e| JsValue::from_str(&e.to_string()))?;
        let result = self
            .grid
            .project(&request.sheet_id, request.viewport)
            .map_err(|e| JsValue::from_str(&e))?;
        serde_json::to_string(&result).map_err(|e| JsValue::from_str(&e.to_string()))
    }
}

#[wasm_bindgen(js_name = traceSpreadsheetFormula)]
pub fn trace_spreadsheet_formula(
    snapshot_json: &str,
    root_json: &str,
    downstream: bool,
    depth: u32,
) -> Result<String, JsValue> {
    fn project(snapshot: &str, root: &str, downstream: bool, depth: u32) -> Result<String, String> {
        let snapshot: SnapshotEnvelope = serde_json::from_str(snapshot).map_err(error)?;
        snapshot.validate().map_err(error)?;
        let ArtifactPayload::Spreadsheet(model) = snapshot.artifact.payload else {
            return Err("不是表格快照".into());
        };
        let root = serde_json::from_str(root).map_err(error)?;
        let trace = oo_spreadsheet::trace_formula(&model, root, downstream, depth)?;
        serde_json::to_string(&trace).map_err(error)
    }
    project(snapshot_json, root_json, downstream, depth).map_err(|e| JsValue::from_str(&e))
}

/// Rebase relative references exactly as a copied spreadsheet formula.
#[wasm_bindgen(js_name = translateSpreadsheetFormula)]
pub fn translate_spreadsheet_formula(formula: &str, rows: i32, columns: i32) -> String {
    oo_spreadsheet::translate_formula_for_copy(formula, rows.into(), columns.into())
}

#[wasm_bindgen(js_name = privateRowFormula)]
pub fn private_row_formula(row: u32, column: u32, formula: &str) -> bool {
    oo_spreadsheet::private_row_formula(row, column, formula, |_| true)
}

#[wasm_bindgen(js_name = personalSpreadsheetOrder)]
pub fn personal_spreadsheet_order(input: &str) -> Result<String, JsValue> {
    #[derive(Deserialize)]
    struct OrderInput {
        sort: oo_spreadsheet::PersonalSort,
        rows: Vec<u32>,
        entries: Vec<(u32, u32, serde_json::Value)>,
    }
    let data: OrderInput =
        serde_json::from_str(input).map_err(|e| JsValue::from_str(&e.to_string()))?;
    let order = oo_spreadsheet::personal_order(&data.sort, data.rows, data.entries)
        .map_err(|e| JsValue::from_str(&e.to_string()))?;
    serde_json::to_string(&order).map_err(|e| JsValue::from_str(&e.to_string()))
}

#[wasm_bindgen(js_name = filteredSpreadsheetRows)]
pub fn filtered_spreadsheet_rows(input: &str) -> Result<String, JsValue> {
    #[derive(serde::Deserialize)]
    struct StyleEntry(
        u32,
        u32,
        Option<String>,
        Option<String>,
        #[serde(default)] Option<oo_schema::ConditionalIcon>,
    );
    #[derive(serde::Deserialize)]
    struct FilterInput {
        filter: oo_schema::FilterSpec,
        cells: Vec<(u32, u32, serde_json::Value)>,
        #[serde(default)]
        styles: Vec<StyleEntry>,
    }
    let data: FilterInput =
        serde_json::from_str(input).map_err(|e| JsValue::from_str(&e.to_string()))?;
    let styles =
        data.styles
            .into_iter()
            .map(|StyleEntry(row, col, fill_color, font_color, icon)| {
                (
                    row,
                    col,
                    oo_spreadsheet::projection::FilterCellStyle {
                        fill_color,
                        font_color,
                        icon,
                    },
                )
            });
    serde_json::to_string(&oo_spreadsheet::projection::filtered_intervals_with_styles(
        &data.filter,
        data.cells,
        styles,
    ))
    .map_err(|e| JsValue::from_str(&e.to_string()))
}

#[wasm_bindgen(js_name = spreadsheetValidationPreview)]
pub fn spreadsheet_validation_preview(
    snapshot_json: &str,
    sheet_id: &str,
    row: u32,
    column: u32,
    reference: &str,
) -> Result<String, JsValue> {
    let snapshot: SnapshotEnvelope = serde_json::from_str(snapshot_json).map_err(error)?;
    snapshot.validate().map_err(error)?;
    let ArtifactPayload::Spreadsheet(model) = snapshot.artifact.payload else {
        return Err(JsValue::from_str("不是表格快照"));
    };
    Ok(
        oo_spreadsheet::projection::validation_preview(&model, sheet_id, row, column, reference)?
            .to_string(),
    )
}

#[wasm_bindgen(js_name = spreadsheetValidationOptions)]
pub fn spreadsheet_validation_options(
    snapshot_json: &str,
    sheet_id: &str,
    row: u32,
    column: u32,
) -> Result<String, JsValue> {
    let snapshot: SnapshotEnvelope = serde_json::from_str(snapshot_json).map_err(error)?;
    snapshot.validate().map_err(error)?;
    let ArtifactPayload::Spreadsheet(model) = snapshot.artifact.payload else {
        return Err(JsValue::from_str("不是表格快照"));
    };
    let options = oo_spreadsheet::projection::validation_options(&model, sheet_id, row, column)?;
    Ok(serde_json::to_string(&options).map_err(error)?)
}

#[wasm_bindgen(js_name = projectSpreadsheet)]
pub fn project_spreadsheet(snapshot_json: &str, request_json: &str) -> Result<String, JsValue> {
    fn project(snapshot_json: &str, request_json: &str) -> Result<String, String> {
        let snapshot: SnapshotEnvelope = serde_json::from_str(snapshot_json).map_err(error)?;
        snapshot.validate().map_err(error)?;
        let ArtifactPayload::Spreadsheet(model) = snapshot.artifact.payload else {
            return Err("不是Spreadsheet快照".into());
        };
        let request: GridRequest = serde_json::from_str(request_json).map_err(error)?;
        let value =
            oo_spreadsheet::projection::project_grid(&model, &request.sheet_id, request.viewport)?;
        serde_json::to_string(&value).map_err(error)
    }
    project(snapshot_json, request_json).map_err(|error| JsValue::from_str(&error))
}

#[cfg(test)]
mod tests {
    use super::*;
    fn snapshot(payload: ArtifactPayload) -> String {
        serde_json::to_string(&SnapshotEnvelope {
            protocol_version: 1,
            artifact: oo_schema::ArtifactEnvelope::new("offline-fixture", payload),
        })
        .unwrap()
    }
    fn records(namespace: &str, commands: Vec<Value>) -> String {
        serde_json::to_string(&commands.into_iter().enumerate().map(|(index, payload)| json!({"commandId":format!("c-{index}"),"typeId":format!("{namespace}.{}",payload["type"].as_str().unwrap()),"payload":payload})).collect::<Vec<_>>()).unwrap()
    }
    #[test]
    fn spreadsheet_calculates_offline_and_no_op_preserves_revision() {
        let original = snapshot(ArtifactPayload::Spreadsheet(
            oo_schema::SpreadsheetModel::default(),
        ));
        let command = records(
            "spreadsheet",
            vec![
                json!({"type":"createSheet","id":"main","name":"Main"}),
                json!({"type":"setCell","sheetId":"main","row":0,"column":0,"value":2}),
                json!({"type":"setCell","sheetId":"main","row":0,"column":1,"formula":"=A1*3"}),
            ],
        );
        let output = apply(&original, &command).unwrap();
        let saved: SnapshotEnvelope = serde_json::from_value(output["snapshot"].clone()).unwrap();
        assert_eq!(saved.artifact.revision, 1);
        let ArtifactPayload::Spreadsheet(model) = &saved.artifact.payload else {
            panic!("kind");
        };
        let viewport = oo_spreadsheet::GridViewport {
            start_row: 0,
            end_row: 1,
            start_column: 1,
            end_column: 2,
        };
        let projected = oo_spreadsheet::projection::project_grid(model, "main", viewport).unwrap();
        assert_eq!(
            projected["values"]["0:1"],
            json!({"type":"number","value":6.0})
        );
        assert_eq!(projected["cells"].as_array().unwrap().len(), 1);
        let unchanged = apply(
            &saved_to_string(&saved),
            &records(
                "spreadsheet",
                vec![json!({"type":"setCell","sheetId":"main","row":0,"column":0,"value":2})],
            ),
        )
        .unwrap();
        assert_eq!(unchanged["changed"], false);
        assert_eq!(unchanged["snapshot"]["artifact"]["revision"], 1);
    }
    fn saved_to_string(value: &SnapshotEnvelope) -> String {
        serde_json::to_string(value).unwrap()
    }
    #[test]
    fn clears_filters_with_the_canonical_wire_identity() {
        let original = snapshot(ArtifactPayload::Spreadsheet(
            oo_schema::SpreadsheetModel::default(),
        ));
        let setup = apply(&original, &records("spreadsheet", vec![
            json!({"type":"createSheet","id":"main","name":"Main"}),
            json!({"type":"setAutoFilter","sheetId":"main","range":{"startRow":0,"endRow":2,"startColumn":0,"endColumn":1}}),
            json!({"type":"upsertFilterColumn","sheetId":"main","column":0,"predicate":{"type":"contains","value":"keep"}}),
        ])).unwrap();
        let saved = serde_json::to_string(&setup["snapshot"]).unwrap();
        let payload = json!({"type":"clearFilterColumn","sheetId":"main","column":null});
        let canonical =
            json!([{"commandId":"clear","typeId":"spreadsheet.clearFilter","payload":payload}]);
        let cleared = apply(&saved, &canonical.to_string()).unwrap();
        assert_eq!(cleared["snapshot"]["artifact"]["revision"], 2);
        assert_eq!(
            cleared["snapshot"]["artifact"]["payload"]["data"]["sheets"][0]["metadata"]
                ["autoFilter"]["columns"],
            json!([])
        );
        assert!(apply(&saved, &records("spreadsheet", vec![payload]))
            .unwrap_err()
            .contains("typeId"));
        assert_eq!(
            setup["snapshot"]["artifact"]["payload"]["data"]["sheets"][0]["metadata"]["autoFilter"]
                ["columns"]
                .as_array()
                .unwrap()
                .len(),
            1
        );
    }
    #[test]
    fn rejects_mismatched_types_and_atomic_failed_batches_without_replacing_input() {
        let original = snapshot(ArtifactPayload::Whiteboard(
            oo_schema::WhiteboardModel::default(),
        ));
        let failed = records(
            "whiteboard",
            vec![
                json!({"type":"panCamera","dx":20,"dy":30}),
                json!({"type":"deleteElement","elementId":"missing"}),
            ],
        );
        assert!(apply(&original, &failed).is_err());
        let success = apply(
            &original,
            &records(
                "whiteboard",
                vec![json!({"type":"panCamera","dx":1,"dy":2})],
            ),
        )
        .unwrap();
        assert_eq!(
            success["snapshot"]["artifact"]["payload"]["data"]["camera"]["x"],
            1.0
        );
        assert!(apply(
            &original,
            &records(
                "spreadsheet",
                vec![json!({"type":"panCamera","dx":1,"dy":2})]
            )
        )
        .unwrap_err()
        .contains("typeId"));
        assert!(apply(&original, "[]").is_err());
    }
    #[test]
    fn delegates_presentation_writes_without_losing_scene_extensions() {
        let deck = serde_json::from_str(include_str!(
            "../../../fixtures/presentation/v5/minimal-deck.json"
        ))
        .unwrap();
        let original = snapshot(ArtifactPayload::Presentation(deck));
        let output = apply(
            &original,
            &records(
                "presentation",
                vec![json!({"type":"deleteNode","slideId":"slide-1","nodeId":"title-1"})],
            ),
        )
        .unwrap();
        assert_eq!(output["snapshot"]["artifact"]["revision"], 1);
        assert!(
            output["snapshot"]["artifact"]["payload"]["data"]["slides"][0]["nodes"]
                .as_array()
                .unwrap()
                .iter()
                .all(|node| node["id"] != "title-1")
        );
        assert!(!output["changeSet"]["mutations"]
            .as_array()
            .unwrap()
            .is_empty());
    }

    #[test]
    fn wasm_personal_filter_supports_colors_and_preserves_header_and_outline_commands_work() {
        let filter: oo_schema::FilterSpec = serde_json::from_value(json!({
            "range": { "startRow": 0, "endRow": 3, "startColumn": 0, "endColumn": 0 },
            "columns": [{ "column": 0, "predicate": { "type": "fillColor", "value": "#ffee00" } }]
        }))
        .unwrap();
        let intervals = oo_spreadsheet::projection::filtered_intervals_with_styles(
            &filter,
            vec![
                (0, 0, json!("标题")),
                (1, 0, json!("A")),
                (2, 0, json!("B")),
            ],
            vec![(
                2,
                0,
                oo_spreadsheet::projection::FilterCellStyle {
                    icon: None,
                    fill_color: Some("#FFEE00".into()),
                    font_color: None,
                },
            )],
        );
        // Header row 0 and matched row 2 stay visible; rows 1 and 3 are filtered out.
        assert_eq!(intervals, vec![[1, 2], [3, 4]]);

        let original = snapshot(ArtifactPayload::Spreadsheet(
            oo_schema::SpreadsheetModel::default(),
        ));
        let grouped = apply(
            &original,
            &records(
                "spreadsheet",
                vec![
                    json!({"type": "createSheet", "id": "main", "name": "Main"}),
                    json!({"type": "groupAxis", "sheetId": "main", "axis": "row", "start": 1, "end": 4}),
                    json!({"type": "setOutlineLevel", "sheetId": "main", "axis": "row", "maxExpandedLevel": 0}),
                ],
            ),
        )
        .unwrap();
        assert_eq!(
            grouped["snapshot"]["artifact"]["payload"]["data"]["sheets"][0]["metadata"]
                ["rowGroups"],
            json!([{"start": 1, "end": 4, "collapsed": true}])
        );
    }
}
