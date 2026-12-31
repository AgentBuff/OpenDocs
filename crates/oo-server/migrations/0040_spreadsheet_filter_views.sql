-- Personal filter definitions belong to the authenticated account, never to a
-- workbook snapshot, export, collaboration feed or shared undo/redo history.
CREATE TABLE spreadsheet_filter_views (
    artifact_id TEXT NOT NULL REFERENCES artifacts(id) ON DELETE CASCADE,
    tenant_id TEXT NOT NULL,
    user_id TEXT NOT NULL,
    sheet_id TEXT NOT NULL,
    name TEXT NOT NULL,
    version TEXT NOT NULL,
    saved_revision INTEGER NOT NULL CHECK (saved_revision > 0),
    spec_json TEXT NOT NULL,
    PRIMARY KEY (artifact_id, tenant_id, user_id, sheet_id, name)
) WITHOUT ROWID;
