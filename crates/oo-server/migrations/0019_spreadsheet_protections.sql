-- Access rules survive workbook history and have an independent optimistic version.
CREATE TABLE spreadsheet_protections (
    artifact_id TEXT PRIMARY KEY NOT NULL REFERENCES artifacts(id) ON DELETE CASCADE,
    version INTEGER NOT NULL CHECK (version > 0),
    rules_json TEXT NOT NULL
);
