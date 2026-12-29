-- A private directory is ownership metadata. Unassigned artifacts stay at root.
CREATE TABLE artifact_folders (
    id TEXT PRIMARY KEY NOT NULL,
    owner_id TEXT NOT NULL,
    parent_id TEXT,
    name TEXT NOT NULL,
    version INTEGER NOT NULL DEFAULT 1 CHECK (version > 0),
    UNIQUE (owner_id, id),
    CHECK (parent_id IS NULL OR parent_id <> id),
    FOREIGN KEY (owner_id, parent_id) REFERENCES artifact_folders(owner_id, id) DEFERRABLE INITIALLY DEFERRED
);
CREATE UNIQUE INDEX artifact_folder_names
    ON artifact_folders(owner_id, IFNULL(parent_id, ''), name COLLATE NOCASE);
CREATE INDEX artifact_folder_children ON artifact_folders(owner_id, parent_id);

CREATE TABLE artifact_locations (
    artifact_id TEXT PRIMARY KEY NOT NULL REFERENCES artifacts(id) ON DELETE CASCADE,
    folder_id TEXT NOT NULL REFERENCES artifact_folders(id)
);
CREATE INDEX artifact_locations_folder ON artifact_locations(folder_id);
