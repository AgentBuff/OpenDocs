-- The retry record depends on both files. Deleting either one only removes
-- this mapping, never the other file or its independent assets.
CREATE TABLE artifact_revision_copies (
    source_id TEXT NOT NULL,
    version INTEGER NOT NULL,
    actor_id TEXT NOT NULL,
    transaction_id TEXT NOT NULL,
    copy_id TEXT NOT NULL UNIQUE REFERENCES artifacts(id) ON DELETE CASCADE,
    PRIMARY KEY (source_id, actor_id, transaction_id),
    FOREIGN KEY (source_id, version) REFERENCES artifact_snapshots(artifact_id, version) ON DELETE CASCADE
);
