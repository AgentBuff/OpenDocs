-- Sparse, reversible coordinate transforms for collaboration metadata only.
-- Revisions before this migration used fixed addresses and have no transform.
CREATE TABLE spreadsheet_axis_changes (
    artifact_id TEXT NOT NULL REFERENCES artifacts(id) ON DELETE CASCADE,
    version INTEGER NOT NULL,
    edits_json TEXT NOT NULL,
    PRIMARY KEY (artifact_id, version)
);
