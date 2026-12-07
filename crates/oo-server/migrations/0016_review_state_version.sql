ALTER TABLE artifact_review_threads
    ADD COLUMN state_version INTEGER NOT NULL DEFAULT 0 CHECK (state_version >= 0);

-- Older servers committed the replacement before recording the review decision.
UPDATE artifact_review_threads AS thread SET state = 'accepted', state_version = 1
WHERE kind = 'suggestion' AND state <> 'accepted' AND EXISTS (
    SELECT 1 FROM artifact_transactions AS tx
    WHERE tx.artifact_id = thread.artifact_id AND tx.transaction_id = thread.accept_transaction_id
);
