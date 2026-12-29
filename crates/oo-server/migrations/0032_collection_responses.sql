-- Receipts were inserted once per appended row in a serialized transaction.
-- Preserve the per-form insertion order, even after moving to another workbook.
ALTER TABLE collection_receipts RENAME TO original_receipts;
CREATE TABLE collection_receipts (
    form_id TEXT NOT NULL REFERENCES spreadsheet_collections(id) ON DELETE CASCADE,
    transaction_id TEXT NOT NULL,
    user_id TEXT NOT NULL,
    response_id TEXT NOT NULL DEFAULT (lower(hex(randomblob(16)))) UNIQUE,
    row_no INTEGER NOT NULL CHECK(row_no > 0),
    revision INTEGER NOT NULL DEFAULT 1 CHECK(revision > 0),
    PRIMARY KEY(form_id,transaction_id),
    UNIQUE(form_id,row_no)
);
INSERT INTO collection_receipts(form_id,transaction_id,user_id,row_no)
SELECT form_id,transaction_id,user_id,row_number() OVER (PARTITION BY form_id ORDER BY rowid)
FROM original_receipts;
DROP TABLE original_receipts;
CREATE INDEX collection_by_user ON collection_receipts(form_id,user_id,row_no DESC);
CREATE TABLE collection_edits (
    form_id TEXT NOT NULL REFERENCES spreadsheet_collections(id) ON DELETE CASCADE,
    transaction_id TEXT NOT NULL,
    response_id TEXT NOT NULL REFERENCES collection_receipts(response_id) ON DELETE CASCADE,
    PRIMARY KEY(form_id,transaction_id)
);

-- Schedule state is coordination metadata. Neither answers nor titles live here.
ALTER TABLE spreadsheet_collections ADD COLUMN next_due INTEGER;
ALTER TABLE spreadsheet_collections ADD COLUMN last_slot INTEGER;
CREATE INDEX collection_due ON spreadsheet_collections(next_due) WHERE next_due IS NOT NULL;

-- Extend the event constraint without renumbering any existing inbox entry.
DROP TRIGGER notify_new_grant;
DROP TRIGGER notify_changed_grant;
DROP TRIGGER forget_revoked_grant;
DROP TRIGGER notify_review_message;
DROP TRIGGER remember_grant_actor;
ALTER TABLE artifact_notifications RENAME TO original_notifications;
CREATE TABLE artifact_notifications (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    recipient TEXT NOT NULL,
    artifact_id TEXT NOT NULL REFERENCES artifacts(id) ON DELETE CASCADE,
    message_id TEXT REFERENCES artifact_review_messages(message_id) ON DELETE CASCADE,
    event TEXT NOT NULL CHECK (event IN ('share','mention','reply','comment','collectionAnswer','collectionEdit','collectionReminder')),
    created_at TEXT NOT NULL,
    seen INTEGER NOT NULL DEFAULT 0 CHECK(seen IN (0,1)),
    grant_actor TEXT,
    form_id TEXT REFERENCES spreadsheet_collections(id) ON DELETE CASCADE,
    CHECK ((event IN ('collectionAnswer','collectionEdit','collectionReminder')) = (form_id IS NOT NULL)),
    UNIQUE (recipient, message_id)
);
INSERT INTO artifact_notifications(id,recipient,artifact_id,message_id,event,created_at,seen,grant_actor)
SELECT id,recipient,artifact_id,message_id,event,created_at,seen,grant_actor FROM original_notifications;
UPDATE sqlite_sequence SET seq=MAX(seq,COALESCE((SELECT seq FROM sqlite_sequence WHERE name='original_notifications'),0))
WHERE name='artifact_notifications';
DROP TABLE original_notifications;
CREATE INDEX notification_form ON artifact_notifications(form_id, event, recipient) WHERE form_id IS NOT NULL;
CREATE INDEX notification_inbox ON artifact_notifications(recipient,id DESC);
CREATE INDEX notification_unread ON artifact_notifications(recipient,seen,id DESC);
CREATE INDEX notification_source ON artifact_notifications(artifact_id,recipient);

CREATE TRIGGER notify_new_grant AFTER INSERT ON artifact_collaborators BEGIN
    INSERT INTO artifact_notifications(recipient,artifact_id,event,created_at)
    VALUES (NEW.user_id, NEW.artifact_id, 'share', NEW.created_at);
END;

CREATE TRIGGER notify_changed_grant AFTER UPDATE OF role ON artifact_collaborators
WHEN OLD.role <> NEW.role BEGIN
    DELETE FROM artifact_notifications
        WHERE artifact_id=NEW.artifact_id AND recipient=NEW.user_id AND event='share';
    INSERT INTO artifact_notifications(recipient,artifact_id,event,created_at)
        VALUES (NEW.user_id, NEW.artifact_id, 'share', strftime('%Y-%m-%dT%H:%M:%fZ','now'));
END;

CREATE TRIGGER forget_revoked_grant AFTER DELETE ON artifact_collaborators BEGIN
    DELETE FROM artifact_notifications
        WHERE artifact_id=OLD.artifact_id AND recipient=OLD.user_id AND event='share';
END;

-- One delivery per recipient. Mention takes priority over reply. The recipient
-- must already have access. Replayed message IDs never fire this trigger.
CREATE TRIGGER notify_review_message AFTER INSERT ON artifact_review_messages BEGIN
    INSERT INTO artifact_notifications(recipient,artifact_id,message_id,event,created_at)
    SELECT r.uid,t.artifact_id,NEW.message_id,
        CASE WHEN r.uid IN (SELECT value FROM json_each(NEW.mentions_json)) THEN 'mention'
             WHEN EXISTS (SELECT 1 FROM artifact_review_messages m
                          WHERE m.thread_id=t.thread_id AND m.message_id<>NEW.message_id) THEN 'reply'
             ELSE 'comment' END, NEW.created_at
    FROM artifact_review_threads t JOIN artifacts a ON a.id=t.artifact_id
    JOIN (
        SELECT value AS uid FROM json_each(NEW.mentions_json)
        UNION SELECT author_id FROM artifact_review_messages WHERE thread_id=NEW.thread_id
        UNION SELECT a.owner_id FROM artifacts a JOIN artifact_review_threads t ON a.id=t.artifact_id
              WHERE t.thread_id=NEW.thread_id
    ) r
    WHERE t.thread_id=NEW.thread_id AND r.uid<>NEW.author_id AND
        (r.uid=a.owner_id OR EXISTS (SELECT 1 FROM artifact_effective_collaborators c
            WHERE c.artifact_id=t.artifact_id AND c.user_id=r.uid));
END;
CREATE TRIGGER remember_grant_actor AFTER INSERT ON artifact_notifications
WHEN NEW.event='share' AND NEW.grant_actor IS NULL BEGIN
    UPDATE artifact_notifications SET grant_actor=(
        SELECT owner_id FROM artifacts WHERE id=NEW.artifact_id
    ) WHERE id=NEW.id;
END;
