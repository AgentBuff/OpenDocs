-- The link has a stable, unguessable identity across transfers between workbooks.
-- Questions and answers live in the canonical spreadsheet, never in this index.
CREATE TABLE spreadsheet_collections (
    id TEXT PRIMARY KEY NOT NULL,
    artifact_id TEXT NOT NULL UNIQUE REFERENCES artifacts(id) ON DELETE CASCADE,
    sheet_id TEXT NOT NULL,
    version INTEGER NOT NULL CHECK(version>0),
    access_json TEXT NOT NULL
);
CREATE TABLE collection_receipts (
    form_id TEXT NOT NULL REFERENCES spreadsheet_collections(id) ON DELETE CASCADE,
    transaction_id TEXT NOT NULL,
    user_id TEXT NOT NULL,
    PRIMARY KEY(form_id,transaction_id)
);
CREATE INDEX collection_by_user ON collection_receipts(form_id,user_id);
