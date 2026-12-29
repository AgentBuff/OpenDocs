-- Keep the label counter even when a name is removed, so a stale client
-- cannot overwrite a name after a remove / recreate cycle.
CREATE TABLE artifact_revision_labels (
    artifact_id TEXT NOT NULL,
    version INTEGER NOT NULL,
    name TEXT CHECK (name IS NULL OR length(name) BETWEEN 1 AND 80),
    label_version INTEGER NOT NULL CHECK (label_version > 0),
    updated_by TEXT NOT NULL,
    updated_at TEXT NOT NULL,
    PRIMARY KEY (artifact_id, version),
    FOREIGN KEY (artifact_id, version) REFERENCES artifact_snapshots(artifact_id, version) ON DELETE CASCADE
);
