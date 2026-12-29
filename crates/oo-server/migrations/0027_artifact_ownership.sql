-- Ownership is collaboration metadata, not a content revision. The first
-- recorded source owner remains the creator for files without a v1 author.
CREATE TABLE artifact_ownership_transfers (
    artifact_id TEXT NOT NULL REFERENCES artifacts(id) ON DELETE CASCADE,
    generation INTEGER NOT NULL CHECK(generation>0),
    previous_owner TEXT NOT NULL,
    new_owner TEXT NOT NULL CHECK(new_owner<>previous_owner),
    revision INTEGER NOT NULL,
    transaction_id TEXT NOT NULL,
    created_at TEXT NOT NULL,
    PRIMARY KEY(artifact_id,generation),
    UNIQUE(artifact_id,previous_owner,transaction_id)
);

-- Preserve who granted access when a file changes hands.
ALTER TABLE artifact_notifications ADD COLUMN grant_actor TEXT;
UPDATE artifact_notifications SET grant_actor=(
    SELECT owner_id FROM artifacts WHERE id=artifact_id
) WHERE event='share';
CREATE TRIGGER remember_grant_actor AFTER INSERT ON artifact_notifications
WHEN NEW.event='share' AND NEW.grant_actor IS NULL BEGIN
    UPDATE artifact_notifications SET grant_actor=(
        SELECT owner_id FROM artifacts WHERE id=NEW.artifact_id
    ) WHERE id=NEW.id;
END;
