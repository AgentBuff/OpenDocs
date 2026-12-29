-- Preserve the optimistic version and password verifier when extending the mode constraint.
CREATE TABLE document_protection_next (
    artifact_id TEXT PRIMARY KEY NOT NULL REFERENCES artifacts(id) ON DELETE CASCADE,
    version INTEGER NOT NULL CHECK (version > 0),
    mode TEXT NOT NULL CHECK (mode IN ('off', 'readOnly', 'controlsOnly', 'commentsOnly', 'suggestionsOnly')),
    password_hash TEXT,
    CHECK ((mode = 'off') = (password_hash IS NULL))
);
INSERT INTO document_protection_next(artifact_id, version, mode, password_hash)
    SELECT artifact_id, version, mode, password_hash FROM document_protection;
DROP TABLE document_protection;
ALTER TABLE document_protection_next RENAME TO document_protection;
