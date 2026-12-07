-- One explicit transition: online requests and persisted anchors both use v2.
ALTER TABLE artifact_review_threads ADD COLUMN anchor_context_json TEXT;
ALTER TABLE artifact_review_threads ADD COLUMN create_request_json TEXT;
UPDATE artifact_review_threads
SET anchor_json = json_object(
    'version', 2,
    'revision', json_extract(anchor_json, '$.revision'),
    'ranges', json_array(json_remove(anchor_json, '$.revision'))
);
-- Existing comments are retained. Without original text evidence they remain
-- navigable only on their exact base revision; later versions report stale.
