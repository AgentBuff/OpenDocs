-- Per-paragraph editing exceptions never outlive the underlying direct grant.
CREATE TABLE document_edit_grants (
    artifact_id TEXT NOT NULL REFERENCES document_protection(artifact_id) ON DELETE CASCADE,
    user_id TEXT NOT NULL,
    block_id TEXT NOT NULL,
    PRIMARY KEY (artifact_id,user_id,block_id),
    FOREIGN KEY (artifact_id,user_id) REFERENCES artifact_collaborators(artifact_id,user_id) ON DELETE CASCADE
);
CREATE TRIGGER retire_edit_grants AFTER UPDATE OF role ON artifact_collaborators
WHEN NEW.role <> 'editor' BEGIN
    DELETE FROM document_edit_grants WHERE artifact_id=OLD.artifact_id AND user_id=OLD.user_id;
END;
CREATE TRIGGER retire_approval_update AFTER UPDATE OF role ON artifact_collaborators
WHEN OLD.role <> NEW.role BEGIN
    DELETE FROM ownership_requests WHERE artifact_id=OLD.artifact_id;
END;
CREATE TRIGGER retire_approval_delete AFTER DELETE ON artifact_collaborators BEGIN
    DELETE FROM ownership_requests WHERE artifact_id=OLD.artifact_id;
END;
