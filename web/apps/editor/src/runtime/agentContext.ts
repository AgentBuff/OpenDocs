/**
 * Multi-format AgentContextBridge helper for AgentBuff Office.
 *
 * Canonical `ab://` URIs across all 5 Office formats:
 * - DOCX:       `ab://<tenant>/office/doc/<id>#para-<idx>`
 * - XLSX:       `ab://<tenant>/office/sheet/<id>#<range>`
 * - PPTX:       `ab://<tenant>/office/deck/<id>#slide-<n>`
 * - Mindmap:    `ab://<tenant>/office/mindmap/<id>#node-<id>`
 * - Whiteboard: `ab://<tenant>/office/whiteboard/<id>#obj-<id>`
 */

import {
  AGENT_CONTEXT_STORAGE_KEY,
  buildAbUri,
  type AgentContextPayload,
} from "@agentbuff/shell";

// Older shell releases left a pending selection on the Office origin even when
// Studio opened on another port. Do not disturb pending messages from other apps.
export function clearLegacyOfficeSelection() {
  try {
    const raw = localStorage.getItem(AGENT_CONTEXT_STORAGE_KEY);
    if (raw && JSON.parse(raw)?.app === "office") localStorage.removeItem(AGENT_CONTEXT_STORAGE_KEY);
  } catch {
    // Storage may be disabled or owned by a different client version.
  }
}

export type OfficeAgentFormat = "doc" | "sheet" | "deck" | "mindmap" | "whiteboard";

export interface BuildOfficeAgentContextOptions {
  tenant?: string | null;
  format: OfficeAgentFormat;
  artifactId: string;
  anchor?: string;
  title: string;
  selectionText?: string;
  prompt?: string;
  metadata?: Record<string, unknown>;
}

export function normalizeOfficeTenant(tenant?: string | null): string {
  const cleaned = tenant?.trim();
  return cleaned && cleaned.length > 0 ? cleaned : "default";
}

export function buildOfficeAgentContext(
  options: BuildOfficeAgentContextOptions,
): AgentContextPayload {
  const tenant = normalizeOfficeTenant(options.tenant);
  const uri = buildAbUri({
    tenant,
    app: "office",
    kind: options.format,
    id: options.artifactId,
    anchor: options.anchor,
  });
  return {
    uri,
    app: "office",
    kind: options.format,
    title: options.title || "未命名文档",
    tenantId: tenant,
    selectionText: options.selectionText,
    prompt: options.prompt,
    metadata: {
      artifactId: options.artifactId,
      format: options.format,
      anchor: options.anchor,
      ...options.metadata,
    },
    returnUrl: typeof window !== "undefined" ? window.location.href : undefined,
  };
}
