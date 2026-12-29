-- Directory configuration is replaced atomically. Keep leaf membership on
-- organization_directory for display, and derive access from the full path.
ALTER TABLE organization_directory ADD COLUMN transfer_approver INTEGER NOT NULL DEFAULT 0 CHECK(transfer_approver IN (0,1));
CREATE TABLE organization_memberships (
  user_id TEXT NOT NULL REFERENCES organization_directory(user_id) ON DELETE CASCADE,
  organization_id TEXT NOT NULL,
  department_id TEXT NOT NULL,
  department_name TEXT NOT NULL,
  parent_id TEXT,
  PRIMARY KEY(user_id,department_id)
);
CREATE INDEX organization_scope_members ON organization_memberships(organization_id,department_id);
INSERT INTO organization_memberships
SELECT user_id,organization_id,department_id,department_name,NULL FROM organization_directory;
DROP VIEW artifact_organization_access;
CREATE VIEW artifact_organization_access AS
SELECT g.artifact_id,m.user_id,g.role FROM artifact_organization_grants g
JOIN artifacts a ON a.id=g.artifact_id
JOIN organization_directory o ON o.user_id=a.owner_id AND o.organization_id=g.organization_id
JOIN organization_directory m ON m.organization_id=g.organization_id
WHERE m.user_id<>a.owner_id AND (g.department_id='' OR EXISTS (
 SELECT 1 FROM organization_memberships d WHERE d.user_id=m.user_id
 AND d.organization_id=g.organization_id AND d.department_id=g.department_id));

-- Requests never grant access. Bind each decision to an exact reviewed plan.
CREATE TABLE ownership_requests (
  artifact_id TEXT PRIMARY KEY REFERENCES artifacts(id) ON DELETE CASCADE,
  request_id TEXT NOT NULL UNIQUE,
  plan TEXT NOT NULL,
  expires_at INTEGER NOT NULL,
  approved_by TEXT,
  approver_grant TEXT
);
