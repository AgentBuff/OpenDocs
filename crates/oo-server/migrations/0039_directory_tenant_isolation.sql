-- Old directory rows lack a trustworthy tenant. Keep them unassigned until an
-- operator verifies the mapping offline. Never infer ownership from sub alone.
ALTER TABLE artifact_folders ADD COLUMN tenant_id TEXT NOT NULL DEFAULT '';
ALTER TABLE artifact_spaces ADD COLUMN tenant_id TEXT NOT NULL DEFAULT '';
DROP INDEX artifact_folder_names;
CREATE UNIQUE INDEX artifact_folder_names
    ON artifact_folders(tenant_id, owner_id, IFNULL(parent_id, ''), name COLLATE NOCASE);
CREATE INDEX artifact_spaces_by_tenant ON artifact_spaces(tenant_id, owner_id);

-- Existing placements from before tenant isolation must not grant access.
DROP VIEW artifact_effective_collaborators;
CREATE VIEW artifact_effective_collaborators AS
SELECT artifact_id,user_id,
       CASE MAX(can_edit) WHEN 1 THEN 'editor' ELSE 'viewer' END AS role
FROM (
    SELECT artifact_id,user_id,role='editor' AS can_edit FROM artifact_collaborators
    UNION ALL
    SELECT artifact_id,user_id,role='editor' FROM artifact_organization_access
    UNION ALL
    SELECT f.artifact_id,u.user_id,
           u.role='owner' OR (u.role='editor' AND (f.folder_id IS NULL OR t.locked=0))
    FROM artifact_space_files f
    JOIN artifact_spaces s ON s.id=f.space_id
    JOIN artifacts a ON a.id=f.artifact_id AND a.tenant_id=s.tenant_id AND a.tenant_id<>''
    JOIN artifact_space_users u ON u.space_id=f.space_id
    LEFT JOIN artifact_space_tree t ON t.space_id=f.space_id AND t.id=f.folder_id
)
GROUP BY artifact_id,user_id;
