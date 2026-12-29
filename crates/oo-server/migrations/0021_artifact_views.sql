-- Access statistics are opt-in, independent of presence and revision history.
CREATE TABLE artifact_view_settings (
    artifact_id TEXT PRIMARY KEY NOT NULL REFERENCES artifacts(id) ON DELETE CASCADE,
    enabled INTEGER NOT NULL CHECK (enabled IN (0, 1)),
    version INTEGER NOT NULL CHECK (version > 0)
);

CREATE TABLE artifact_views (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    artifact_id TEXT NOT NULL REFERENCES artifacts(id) ON DELETE CASCADE,
    viewer_id TEXT NOT NULL,
    visit_id TEXT NOT NULL,
    viewed_at TEXT NOT NULL,
    UNIQUE (artifact_id, viewer_id, visit_id)
);
CREATE INDEX idx_artifact_views_page ON artifact_views (artifact_id, id DESC);
