import React, { useEffect, useMemo, useState } from 'react';
import {
  Check,
  ExternalLink,
  Link2,
  Send,
  Sparkles,
  X,
  XCircle,
} from 'lucide-react';
import {
  buildStudioContextUrl,
  parseAbUri,
  publishAgentContext,
  publishProposalDecision,
  registerAgentDrawerHandler,
  subscribeAgentProposals,
  type AgentContextPayload,
  type AgentRevisionProposal,
} from './context-bridge.js';
import { ProductLogo } from './ProductLogo.js';
import { PRODUCT_MAP } from './products.js';

export interface AgentContextDrawerProps {
  /** Controlled open state. If omitted, the drawer self-manages via `registerAgentDrawerHandler`. */
  open?: boolean;
  /** Controlled open change handler. */
  onOpenChange?: (open: boolean) => void;
  /** Controlled context payload. */
  context?: AgentContextPayload | null;
  /** Optional list of incoming structured revision proposals. */
  proposals?: readonly AgentRevisionProposal[];
  /** Custom handler when user submits a prompt inside the drawer. */
  onSubmitPrompt?: (payload: AgentContextPayload, prompt: string) => void | Promise<void>;
  /** Called when user accepts a structured revision proposal. */
  onAcceptProposal?: (proposal: AgentRevisionProposal) => void;
  /** Called when user rejects a structured revision proposal. */
  onRejectProposal?: (proposal: AgentRevisionProposal) => void;
  /** Optional same-origin Studio embed URL for live iframe side-panel mode. */
  studioEmbedUrl?: string;
  /** Whether to register as the global inline drawer target for `openStudioAgentWithContext`. Defaults to `true`. */
  registerAsGlobalHandler?: boolean;
  /** Optional drawer width in px. Defaults to 400. */
  width?: number;
}

/**
 * Unified right-side Studio Agent Context Drawer.
 * Displays the exact `ab://<tenant>/<app>/<kind>/<id>#<anchor>` context chip,
 * selection excerpt, prompt input, live Studio handoff/embed, and incoming
 * structured revision proposal cards with Accept/Reject actions.
 */
export const AgentContextDrawer: React.FC<AgentContextDrawerProps> = ({
  open: controlledOpen,
  onOpenChange,
  context: controlledContext,
  proposals: controlledProposals,
  onSubmitPrompt,
  onAcceptProposal,
  onRejectProposal,
  studioEmbedUrl,
  registerAsGlobalHandler = true,
  width = 400,
}) => {
  const [internalOpen, setInternalOpen] = useState(false);
  const [internalContext, setInternalContext] = useState<AgentContextPayload | null>(null);
  const [internalProposals, setInternalProposals] = useState<AgentRevisionProposal[]>([]);
  const [prompt, setPrompt] = useState('');
  const [submitting, setSubmitting] = useState(false);
  const [sentNotice, setSentNotice] = useState<string | null>(null);

  const isOpen = controlledOpen ?? internalOpen;
  const activeContext = controlledContext !== undefined ? controlledContext : internalContext;
  const activeProposals = controlledProposals ?? internalProposals;

  const setOpen = (next: boolean) => {
    if (controlledOpen === undefined) setInternalOpen(next);
    onOpenChange?.(next);
  };

  useEffect(() => {
    if (!registerAsGlobalHandler) return;
    return registerAgentDrawerHandler((payload) => {
      setInternalContext(payload);
      setPrompt(payload.prompt ?? '');
      setSentNotice(null);
      setOpen(true);
    });
  }, [registerAsGlobalHandler]);

  useEffect(() => {
    if (activeContext?.prompt) {
      setPrompt(activeContext.prompt);
    }
  }, [activeContext?.requestId]);

  useEffect(() => {
    if (controlledProposals) return;
    return subscribeAgentProposals((proposal) => {
      setInternalProposals((prev) => [proposal, ...prev.filter((p) => p.id !== proposal.id)]);
    }, activeContext?.uri);
  }, [controlledProposals, activeContext?.uri]);

  useEffect(() => {
    if (!isOpen) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpen(false);
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [isOpen]);

  const parsedUri = useMemo(
    () => (activeContext ? parseAbUri(activeContext.uri) : null),
    [activeContext],
  );

  const studioUrl = useMemo(() => {
    if (!activeContext) return '';
    return buildStudioContextUrl({ ...activeContext, prompt: prompt.trim() || activeContext.prompt });
  }, [activeContext, prompt]);

  if (!isOpen || !activeContext) return null;

  const sourceProduct = PRODUCT_MAP[activeContext.app];

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = prompt.trim();
    if (!trimmed) return;

    const updatedPayload = publishAgentContext({
      ...activeContext,
      prompt: trimmed,
    });

    setSubmitting(true);
    try {
      if (onSubmitPrompt) {
        await onSubmitPrompt(updatedPayload, trimmed);
        setSentNotice('已发送到 Studio Agent，等待结构化修订提案...');
      } else if (typeof window !== 'undefined') {
        const url = buildStudioContextUrl(updatedPayload);
        window.open(url, 'agentbuff-studio-agent', 'noopener');
        setSentNotice('已携上下文锚点在 Studio 中打开对话');
      }
    } finally {
      setSubmitting(false);
    }
  };

  const handleDecision = (
    proposal: AgentRevisionProposal,
    decision: 'accepted' | 'rejected',
  ) => {
    publishProposalDecision(proposal.id, proposal.uri, decision);
    if (!controlledProposals) {
      setInternalProposals((prev) =>
        prev.map((item) => (item.id === proposal.id ? { ...item, status: decision } : item)),
      );
    }
    if (decision === 'accepted') {
      onAcceptProposal?.(proposal);
    } else {
      onRejectProposal?.(proposal);
    }
  };

  return (
    <aside
      className="ab-agent-drawer"
      style={{ width: `min(${width}px, 100vw)` }}
      aria-label="Studio Agent 上下文协作抽屉"
    >
      <div className="ab-agent-drawer-header">
        <div className="ab-agent-drawer-title">
          <ProductLogo code="studio" size={18} />
          <span>Studio Agent 协作</span>
        </div>
        <div className="ab-agent-drawer-actions">
          {studioUrl && (
            <a
              href={studioUrl}
              target="agentbuff-studio-agent"
              rel="noopener noreferrer"
              className="ab-icon-btn ab-icon-btn--sm"
              title="在 Studio 中打开完整会话"
            >
              <ExternalLink size={14} />
            </a>
          )}
          <button
            type="button"
            className="ab-icon-btn ab-icon-btn--sm"
            aria-label="关闭抽屉"
            onClick={() => setOpen(false)}
          >
            <X size={15} />
          </button>
        </div>
      </div>

      <div className="ab-agent-drawer-body">
        <div className="ab-agent-ctx-card">
          <div className="ab-agent-ctx-meta">
            <ProductLogo code={activeContext.app} size={14} />
            <span>{sourceProduct.shortName}</span>
            <span className="ab-dot-sep">·</span>
            <span>{activeContext.kind}</span>
            {parsedUri?.anchor && (
              <span className="ab-anchor-pill">#{parsedUri.anchor}</span>
            )}
          </div>
          <div className="ab-agent-ctx-title">{activeContext.title}</div>
          <div className="ab-agent-ctx-uri" title={activeContext.uri}>
            <Link2 size={12} />
            <code>{activeContext.uri}</code>
          </div>
          {activeContext.selectionText && (
            <pre className="ab-agent-ctx-selection">{activeContext.selectionText}</pre>
          )}
        </div>

        {studioEmbedUrl ? (
          <iframe
            src={studioEmbedUrl}
            title="AgentBuff Studio Side-Panel"
            className="ab-agent-drawer-iframe"
          />
        ) : (
          <>
            <form className="ab-agent-composer" onSubmit={handleSubmit}>
              <label className="ab-agent-composer-label" htmlFor="ab-agent-prompt-input">
                <Sparkles size={13} />
                <span>让 Agent 基于此选区处理</span>
              </label>
              <textarea
                id="ab-agent-prompt-input"
                className="ab-agent-textarea"
                rows={4}
                placeholder="例如：帮我核对这段数据并给出结构化修订建议..."
                value={prompt}
                onChange={(e) => setPrompt(e.target.value)}
              />
              <div className="ab-agent-composer-footer">
                {sentNotice ? (
                  <span className="ab-agent-sent-notice">{sentNotice}</span>
                ) : (
                  <span className="ab-agent-hint">自动携带 ab:// 锚点指纹</span>
                )}
                <button
                  type="submit"
                  className="ab-primary-btn ab-primary-btn--sm"
                  disabled={submitting || !prompt.trim()}
                >
                  <Send size={13} />
                  <span>{submitting ? '发送中...' : '发送给 Agent'}</span>
                </button>
              </div>
            </form>

            {activeProposals.length > 0 && (
              <div className="ab-proposals-section">
                <div className="ab-proposals-heading">
                  <span>结构化修订提案</span>
                  <span className="ab-menu-badge">{activeProposals.length}</span>
                </div>

                {activeProposals.map((proposal) => (
                  <div
                    key={proposal.id}
                    className={`ab-proposal-card is-${proposal.status ?? 'pending'}`}
                  >
                    <div className="ab-proposal-head">
                      <span className="ab-proposal-title">{proposal.title}</span>
                      {proposal.provenance?.runId && (
                        <span className="ab-anchor-pill">run:{proposal.provenance.runId}</span>
                      )}
                    </div>
                    <p className="ab-proposal-summary">{proposal.summary}</p>
                    {proposal.diff && <pre className="ab-proposal-diff">{proposal.diff}</pre>}

                    <div className="ab-proposal-actions">
                      {proposal.status === 'accepted' ? (
                        <span className="ab-proposal-state is-accepted">
                          <Check size={13} /> 已采纳
                        </span>
                      ) : proposal.status === 'rejected' ? (
                        <span className="ab-proposal-state is-rejected">
                          <XCircle size={13} /> 已忽略
                        </span>
                      ) : (
                        <>
                          <button
                            type="button"
                            className="ab-primary-btn ab-primary-btn--sm"
                            onClick={() => handleDecision(proposal, 'accepted')}
                          >
                            <Check size={13} /> 采纳修订
                          </button>
                          <button
                            type="button"
                            className="ab-ghost-btn ab-ghost-btn--sm"
                            onClick={() => handleDecision(proposal, 'rejected')}
                          >
                            忽略
                          </button>
                        </>
                      )}
                    </div>
                  </div>
                ))}
              </div>
            )}
          </>
        )}
      </div>
    </aside>
  );
};
