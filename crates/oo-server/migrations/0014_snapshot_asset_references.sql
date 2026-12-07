-- Asset lifetime follows every retained immutable snapshot, not only the
-- current pointer. Existing blobs need the offline rebuild-asset-references
-- tool: until indexed, deletion/GC fail closed for their Artifact.
CREATE TABLE artifact_snapshot_asset_indexes (
    snapshot_key TEXT PRIMARY KEY,
    artifact_id TEXT NOT NULL,
    FOREIGN KEY (snapshot_key) REFERENCES artifact_snapshots(snapshot_key) ON DELETE CASCADE,
    FOREIGN KEY (artifact_id) REFERENCES artifacts(id) ON DELETE CASCADE
);

CREATE TABLE artifact_snapshot_asset_references (
    snapshot_key TEXT NOT NULL,
    artifact_id TEXT NOT NULL,
    asset_id TEXT NOT NULL,
    reference_count INTEGER NOT NULL CHECK (reference_count > 0),
    PRIMARY KEY (snapshot_key, asset_id),
    FOREIGN KEY (snapshot_key) REFERENCES artifact_snapshot_asset_indexes(snapshot_key) ON DELETE CASCADE,
    FOREIGN KEY (artifact_id, asset_id) REFERENCES artifact_assets(artifact_id, asset_id) ON DELETE NO ACTION
);

CREATE INDEX idx_snapshot_asset_references_asset
    ON artifact_snapshot_asset_references(artifact_id, asset_id);

-- Releasing a retained snapshot releases exactly its asset references.
CREATE TRIGGER release_snapshot_asset_references
AFTER DELETE ON artifact_snapshot_asset_references
BEGIN
    UPDATE artifact_assets
    SET ref_count = ref_count - OLD.reference_count,
        updated_at = strftime('%Y-%m-%dT%H:%M:%fZ', 'now')
    WHERE artifact_id = OLD.artifact_id AND asset_id = OLD.asset_id;
END;

-- Current-only counts cannot be used as evidence of complete history after
-- upgrade. The missing-index guard protects assets while this is backfilled.
UPDATE artifact_assets SET ref_count = 0;
