import { Check, Sparkles, X } from "lucide-react";
import type { AgentRevisionProposal } from "@agentbuff/shell";

interface Props {
  proposals: readonly AgentRevisionProposal[];
  onAccept: (proposal: AgentRevisionProposal) => void | Promise<void>;
  onReject: (proposal: AgentRevisionProposal) => void;
}

/**
 * Subtle Quiet-style floating banner displayed when Studio Agent sends back a
 * structured revision proposal via `subscribeAgentProposals`.
 */
export function AgentProposalBanner({ proposals, onAccept, onReject }: Props) {
  if (proposals.length === 0) return null;
  const active = proposals[0];

  return (
    <aside
      className="oo-agent-proposal-banner"
      role="status"
      aria-live="polite"
      aria-label="来自 Studio Agent 的修订建议"
    >
      <div className="oo-agent-proposal-banner__head">
        <span className="oo-agent-proposal-banner__badge">
          <Sparkles size={13} aria-hidden="true" />
          <span>{active.provenance?.agentName || "Studio Agent"}</span>
        </span>
        <strong className="oo-agent-proposal-banner__title">{active.title}</strong>
        {proposals.length > 1 && (
          <span className="oo-agent-proposal-banner__count">+{proposals.length - 1}</span>
        )}
        <button
          type="button"
          className="oo-agent-proposal-banner__close"
          aria-label="忽略此建议"
          onClick={() => onReject(active)}
        >
          <X size={14} aria-hidden="true" />
        </button>
      </div>
      {active.summary && <p className="oo-agent-proposal-banner__summary">{active.summary}</p>}
      {active.diff && <pre className="oo-agent-proposal-banner__diff">{active.diff}</pre>}
      <div className="oo-agent-proposal-banner__actions">
        <button
          type="button"
          className="btn btn--primary btn--sm"
          onClick={() => void onAccept(active)}
        >
          <Check size={13} aria-hidden="true" />
          <span>采纳建议</span>
        </button>
        <button
          type="button"
          className="btn btn--ghost btn--sm"
          onClick={() => onReject(active)}
        >
          忽略
        </button>
      </div>
    </aside>
  );
}
