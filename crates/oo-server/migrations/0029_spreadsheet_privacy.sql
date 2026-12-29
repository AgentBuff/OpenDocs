-- Per-column writer identities are server-only collaboration metadata.
ALTER TABLE spreadsheet_protections ADD COLUMN privacy_json TEXT NOT NULL DEFAULT '[]';
