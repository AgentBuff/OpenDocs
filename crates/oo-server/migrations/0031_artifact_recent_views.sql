-- The picker groups one viewer's recorded visits by artifact.
CREATE INDEX idx_artifact_views_recent ON artifact_views (viewer_id, artifact_id, viewed_at DESC);
