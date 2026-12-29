-- Access policy is independent of document revisions and cannot be restored
-- with a snapshot. Keep the version even after removing protection.
CREATE TABLE document_protection (
    artifact_id TEXT PRIMARY KEY NOT NULL REFERENCES artifacts(id) ON DELETE CASCADE,
    version INTEGER NOT NULL CHECK (version > 0),
    mode TEXT NOT NULL CHECK (mode IN ('off', 'readOnly', 'controlsOnly')),
    password_hash TEXT,
    CHECK ((mode = 'off') = (password_hash IS NULL))
);
