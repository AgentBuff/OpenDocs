-- A template is applied by the first canonical transaction after file creation.
-- Keep the user's selection separate from artifact content and revision history.
CREATE TABLE artifact_template_sources (
    artifact_id TEXT PRIMARY KEY NOT NULL REFERENCES artifacts(id) ON DELETE CASCADE,
    template_id TEXT NOT NULL,
    transaction_id TEXT NOT NULL
);
