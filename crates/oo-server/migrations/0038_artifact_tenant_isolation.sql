-- Bind artifacts to the verified Core OIDC tenant (`tid`) for multi-tenant isolation.
ALTER TABLE artifacts ADD COLUMN tenant_id TEXT NOT NULL DEFAULT '';
CREATE INDEX idx_artifacts_tenant_owner ON artifacts(tenant_id, owner_id, updated_at DESC);
