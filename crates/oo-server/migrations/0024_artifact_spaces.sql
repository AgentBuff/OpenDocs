-- Spaces reference existing files without changing their owner or private location.
CREATE TABLE artifact_spaces (
    id TEXT NOT NULL PRIMARY KEY,
    name TEXT NOT NULL,
    owner_id TEXT NOT NULL,
    watermark INTEGER NOT NULL DEFAULT 0 CHECK(watermark IN(0,1)),
    version INTEGER NOT NULL DEFAULT 1 CHECK(version > 0)
);
CREATE TABLE artifact_space_members (
    space_id TEXT NOT NULL REFERENCES artifact_spaces(id) ON DELETE CASCADE,
    user_id TEXT NOT NULL,
    role TEXT NOT NULL CHECK (role IN ('editor', 'viewer')),
    PRIMARY KEY(space_id, user_id)
);
CREATE INDEX artifact_spaces_for_user ON artifact_space_members(user_id, space_id);
CREATE TABLE artifact_space_folders (
    space_id TEXT NOT NULL REFERENCES artifact_spaces(id) ON DELETE CASCADE,
    id TEXT NOT NULL,
    parent_id TEXT,
    name TEXT NOT NULL,
    read_only INTEGER NOT NULL DEFAULT 0 CHECK (read_only IN (0,1)),
    PRIMARY KEY(space_id,id),
    FOREIGN KEY(space_id,parent_id) REFERENCES artifact_space_folders(space_id,id)
);
CREATE UNIQUE INDEX artifact_space_siblings
    ON artifact_space_folders(space_id, IFNULL(parent_id,''), name COLLATE NOCASE);
CREATE TABLE artifact_space_files (
    space_id TEXT NOT NULL REFERENCES artifact_spaces(id) ON DELETE CASCADE,
    artifact_id TEXT NOT NULL REFERENCES artifacts(id) ON DELETE CASCADE,
    folder_id TEXT,
    PRIMARY KEY(space_id,artifact_id),
    FOREIGN KEY(space_id,folder_id) REFERENCES artifact_space_folders(space_id,id)
);
CREATE INDEX artifact_spaces_for_file ON artifact_space_files(artifact_id);

CREATE VIEW artifact_space_tree AS
WITH RECURSIVE tree(space_id,id,parent_id,name,read_only,locked) AS (
    SELECT space_id,id,parent_id,name,read_only,read_only
    FROM artifact_space_folders WHERE parent_id IS NULL
    UNION ALL
    SELECT c.space_id,c.id,c.parent_id,c.name,c.read_only,MAX(c.read_only,t.locked)
    FROM artifact_space_folders c JOIN tree t ON c.space_id=t.space_id AND c.parent_id=t.id
)
SELECT * FROM tree;

CREATE VIEW artifact_space_users AS
    SELECT id AS space_id, owner_id AS user_id, 'owner' AS role FROM artifact_spaces
    UNION ALL
    SELECT space_id,user_id,role FROM artifact_space_members;

-- Inherited grants never confer file ownership. An explicit file grant or a
-- second space may still allow access when one space restricts a member.
CREATE VIEW artifact_effective_collaborators AS
SELECT artifact_id,user_id,
       CASE MAX(can_edit) WHEN 1 THEN 'editor' ELSE 'viewer' END AS role
FROM (
    SELECT artifact_id,user_id,role='editor' AS can_edit FROM artifact_collaborators
    UNION ALL
    SELECT f.artifact_id,u.user_id,
           u.role='owner' OR (u.role='editor' AND (f.folder_id IS NULL OR t.locked=0))
    FROM artifact_space_files f
    JOIN artifact_space_users u ON u.space_id=f.space_id
    LEFT JOIN artifact_space_tree t ON t.space_id=f.space_id AND t.id=f.folder_id
)
GROUP BY artifact_id,user_id;
