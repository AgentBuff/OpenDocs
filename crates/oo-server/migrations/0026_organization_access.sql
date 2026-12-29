-- The roster is synchronized from operator configuration before serving requests.
CREATE TABLE organization_directory (
    user_id TEXT PRIMARY KEY NOT NULL,
    display_name TEXT NOT NULL,
    organization_id TEXT NOT NULL,
    organization_name TEXT NOT NULL,
    department_id TEXT NOT NULL CHECK(department_id <> ''),
    department_name TEXT NOT NULL
);
CREATE INDEX organization_members ON organization_directory(organization_id, department_id);
CREATE TABLE artifact_organization_grants (
    artifact_id TEXT NOT NULL REFERENCES artifacts(id) ON DELETE CASCADE,
    organization_id TEXT NOT NULL,
    department_id TEXT NOT NULL, -- empty means the whole organization
    role TEXT NOT NULL CHECK(role IN ('viewer','editor')),
    PRIMARY KEY(artifact_id, organization_id, department_id)
);

-- Both the owner and the recipient must still belong to the organization.
CREATE VIEW artifact_organization_access AS
SELECT g.artifact_id,m.user_id,g.role FROM artifact_organization_grants g
JOIN artifacts a ON a.id=g.artifact_id
JOIN organization_directory o ON o.user_id=a.owner_id AND o.organization_id=g.organization_id
JOIN organization_directory m ON m.organization_id=g.organization_id
WHERE (g.department_id='' OR g.department_id=m.department_id) AND m.user_id<>a.owner_id;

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
    JOIN artifact_space_users u ON u.space_id=f.space_id
    LEFT JOIN artifact_space_tree t ON t.space_id=f.space_id AND t.id=f.folder_id
)
GROUP BY artifact_id,user_id;
