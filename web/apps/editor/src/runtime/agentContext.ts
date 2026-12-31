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

import { useCallback, useEffect, useState } from "react";
import {
  buildAbUri,
  publishProposalDecision,
  subscribeAgentProposals,
  type AgentContextPayload,
  type AgentRevisionProposal,
} from "@agentbuff/shell";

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

export function useOfficeAgentProposals(
  artifactId: string,
  format: OfficeAgentFormat,
  onAccept?: (proposal: AgentRevisionProposal) => void | Promise<void>,
) {
  const [proposals, setProposals] = useState<AgentRevisionProposal[]>([]);

  useEffect(() => {
    const marker = `/office/${format}/${artifactId}`;
    return subscribeAgentProposals((proposal) => {
      if (!proposal.uri.includes(marker)) return;
      setProposals((prev) => {
        const next = prev.filter((item) => item.id !== proposal.id);
        return [proposal, ...next].slice(0, 5);
      });
    });
  }, [artifactId, format]);

  const accept = useCallback(
    async (proposal: AgentRevisionProposal) => {
      try {
        await onAccept?.(proposal);
      } finally {
        publishProposalDecision(proposal.id, proposal.uri, "accepted");
        setProposals((prev) => prev.filter((item) => item.id !== proposal.id));
      }
    },
    [onAccept],
  );

  const reject = useCallback((proposal: AgentRevisionProposal) => {
    publishProposalDecision(proposal.id, proposal.uri, "rejected");
    setProposals((prev) => prev.filter((item) => item.id !== proposal.id));
  }, []);

  return { proposals, accept, reject };
}
