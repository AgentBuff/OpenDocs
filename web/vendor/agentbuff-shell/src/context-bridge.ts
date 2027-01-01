/**
 * @agentbuff/shell — Unified AgentContextBridge Protocol
 *
 * Implements the cross-product `ab://<tenant>/<app>/<kind>/<id>#<anchor>` URI
 * specification + `BroadcastChannel` + `window.postMessage` + URL handoff so
 * any AgentBuff product (Office, Frame, Kiln, Rivet, Core) can invoke Studio
 * Agent with exact anchor context and receive structured revision proposals.
 */

import { getTheme } from '@agentbuff/tokens';
import { isProductCode, resolveProductUrl, type ProductCode, type ResolveProductUrlOptions } from './products.js';

export const AGENT_CONTEXT_CHANNEL = 'agentbuff-agent-context';
export const AGENT_CONTEXT_STORAGE_KEY = 'agentbuff.pending_agent_context';
export const AGENT_CONTEXT_QUERY_PARAM = 'ab_ctx';

export interface AgentObjectUriParts {
  tenant: string;
  app: ProductCode;
  kind: string;
  id: string;
  anchor?: string;
}

export interface AgentContextPayload {
  /** Canonical `ab://<tenant>/<app>/<kind>/<id>#<anchor>` object URI. */
  uri: string;
  /** Originating product code. */
  app: ProductCode;
  /** Domain object kind (e.g. `doc`, `sheet`, `slide`, `board`, `page`, `run`, `device`). */
  kind: string;
  /** Human-readable title of the object or selection. */
  title: string;
  /** Optional tenant identifier (can also be encoded inside `uri`). */
  tenantId?: string;
  /** Selected text, formula range, JSON snippet, or error log excerpt. */
  selectionText?: string;
  /** Pre-filled instruction or prompt for Studio Agent. */
  prompt?: string;
  /** Structured metadata (cell range, widget id, log line range, device rack, etc.). */
  metadata?: Record<string, unknown>;
  /** URL to navigate back to the originating view. */
  returnUrl?: string;
  /** Unique correlation ID linking request to incoming revision proposals. */
  requestId?: string;
  /** ISO timestamp. */
  createdAt?: string;
}

export interface AgentProposalProvenance {
  agentId?: string;
  agentName?: string;
  runId?: string;
  createdAt?: string;
}

export interface AgentRevisionProposal {
  id: string;
  requestId?: string;
  uri: string;
  title: string;
  summary: string;
  diff?: string;
  patch?: unknown;
  provenance?: AgentProposalProvenance;
  status?: 'pending' | 'accepted' | 'rejected';
}

export type AgentBridgeMessage =
  | { type: 'agentbuff:context:open'; payload: AgentContextPayload }
  | { type: 'agentbuff:proposal:receive'; proposal: AgentRevisionProposal }
  | {
      type: 'agentbuff:proposal:decision';
      proposalId: string;
      uri: string;
      decision: 'accepted' | 'rejected';
    };

export interface OpenStudioAgentOptions {
  /** Navigation mode: `'auto'` uses inline drawer if registered, otherwise opens/navigates to Studio. */
  mode?: 'auto' | 'drawer' | 'tab' | 'same-tab';
  /** Studio subpath, defaults to `'/superagent'`. */
  studioPath?: string;
  /** Target window name when `mode` opens a tab. Defaults to `'agentbuff-studio-agent'`. */
  windowTarget?: string;
  /** URL resolver options (for gateway vs dev port resolution). */
  urlOptions?: ResolveProductUrlOptions;
}

type DrawerHandler = (payload: AgentContextPayload) => void;
let registeredDrawerHandler: DrawerHandler | null = null;

function generateRequestId(): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  return `ab_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
}

/**
 * Build a canonical `ab://<tenant>/<app>/<kind>/<id>[#<anchor>]` URI.
 */
export function buildAbUri(parts: AgentObjectUriParts): string {
  const tenant = encodeURIComponent(parts.tenant.trim());
  const kind = encodeURIComponent(parts.kind.trim());
  const id = encodeURIComponent(parts.id.trim());
  if (!tenant || !kind || !id) {
    throw new Error('buildAbUri requires non-empty tenant, kind, and id');
  }
  const base = `ab://${tenant}/${parts.app}/${kind}/${id}`;
  if (parts.anchor && parts.anchor.trim()) {
    return `${base}#${encodeURIComponent(parts.anchor.trim())}`;
  }
  return base;
}

/**
 * Parse a canonical `ab://<tenant>/<app>/<kind>/<id>[#<anchor>]` URI.
 * Returns `null` if invalid.
 */
export function parseAbUri(uri: string): AgentObjectUriParts | null {
  if (!uri || typeof uri !== 'string' || !uri.startsWith('ab://')) return null;
  const withoutScheme = uri.slice('ab://'.length);
  const hashIdx = withoutScheme.indexOf('#');
  const pathPart = hashIdx >= 0 ? withoutScheme.slice(0, hashIdx) : withoutScheme;
  const rawAnchor = hashIdx >= 0 ? withoutScheme.slice(hashIdx + 1) : undefined;

  const segments = pathPart.split('/');
  if (segments.length !== 4) return null;

  const [rawTenant, rawApp, rawKind, rawId] = segments;
  if (!rawTenant || !rawApp || !rawKind || !rawId) return null;
  if (!isProductCode(rawApp)) return null;

  try {
    const tenant = decodeURIComponent(rawTenant);
    const kind = decodeURIComponent(rawKind);
    const id = decodeURIComponent(rawId);
    const anchor = rawAnchor !== undefined && rawAnchor.length > 0 ? decodeURIComponent(rawAnchor) : undefined;
    return { tenant, app: rawApp, kind, id, anchor };
  } catch {
    return null;
  }
}

export function isAbUri(value: unknown): value is string {
  return typeof value === 'string' && parseAbUri(value) !== null;
}

function encodeContextForUrl(payload: AgentContextPayload): string {
  const compact: AgentContextPayload = {
    uri: payload.uri,
    app: payload.app,
    kind: payload.kind,
    title: payload.title,
    tenantId: payload.tenantId,
    selectionText: payload.selectionText ? payload.selectionText.slice(0, 1200) : undefined,
    prompt: payload.prompt,
    metadata: payload.metadata,
    returnUrl: payload.returnUrl,
    requestId: payload.requestId,
    createdAt: payload.createdAt,
  };
  const json = JSON.stringify(compact);
  if (typeof TextEncoder !== 'undefined' && typeof btoa === 'function') {
    const bytes = new TextEncoder().encode(json);
    let binary = '';
    for (let i = 0; i < bytes.length; i += 1) {
      binary += String.fromCharCode(bytes[i]);
    }
    return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }
  return encodeURIComponent(json);
}

function decodeContextFromUrl(raw: string): AgentContextPayload | null {
  try {
    if (typeof atob === 'function' && typeof TextDecoder !== 'undefined' && !raw.startsWith('{') && !raw.startsWith('%7B')) {
      const padded = raw.replace(/-/g, '+').replace(/_/g, '/');
      const binary = atob(padded);
      const bytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i += 1) {
        bytes[i] = binary.charCodeAt(i);
      }
      const parsed = JSON.parse(new TextDecoder().decode(bytes)) as AgentContextPayload;
      return parsed && typeof parsed.uri === 'string' ? parsed : null;
    }
    const parsed = JSON.parse(decodeURIComponent(raw)) as AgentContextPayload;
    return parsed && typeof parsed.uri === 'string' ? parsed : null;
  } catch {
    return null;
  }
}

function broadcastBridgeMessage(message: AgentBridgeMessage): void {
  if (typeof window === 'undefined') return;

  if (typeof BroadcastChannel !== 'undefined') {
    try {
      const ch = new BroadcastChannel(AGENT_CONTEXT_CHANNEL);
      ch.postMessage(message);
      ch.close();
    } catch {
      // Ignore closed/unsupported BroadcastChannel
    }
  }

  try {
    if (window.parent && window.parent !== window) {
      window.parent.postMessage(message, '*');
    }
  } catch {
    // Ignore cross-origin parent restrictions
  }

  try {
    if (window.opener && !window.opener.closed) {
      window.opener.postMessage(message, '*');
    }
  } catch {
    // Ignore opener restrictions
  }
}

/**
 * Register a local drawer handler (used by `<AgentContextDrawer />` or `<AgentBuffShell />`)
 * so `openStudioAgentWithContext` can slide open the in-app Agent drawer without leaving the page.
 */
export function registerAgentDrawerHandler(handler: DrawerHandler | null): () => void {
  registeredDrawerHandler = handler;
  return () => {
    if (registeredDrawerHandler === handler) {
      registeredDrawerHandler = null;
    }
  };
}

/**
 * Publish an `AgentContextPayload` across BroadcastChannel, postMessage, and storage handoff.
 */
export function publishAgentContext(input: AgentContextPayload): AgentContextPayload {
  const parsedUri = parseAbUri(input.uri);
  const payload: AgentContextPayload = {
    ...input,
    tenantId: input.tenantId ?? parsedUri?.tenant,
    returnUrl:
      input.returnUrl ?? (typeof window !== 'undefined' ? window.location.href : undefined),
    requestId: input.requestId ?? generateRequestId(),
    createdAt: input.createdAt ?? new Date().toISOString(),
  };

  if (typeof window !== 'undefined') {
    try {
      window.localStorage.setItem(AGENT_CONTEXT_STORAGE_KEY, JSON.stringify(payload));
    } catch {
      // Ignore storage restrictions
    }
  }

  broadcastBridgeMessage({ type: 'agentbuff:context:open', payload });
  return payload;
}

/**
 * Build the Studio handoff URL carrying the encoded `ab_ctx` payload.
 */
export function buildStudioContextUrl(
  payload: AgentContextPayload,
  options: Pick<OpenStudioAgentOptions, 'studioPath' | 'urlOptions'> = {},
): string {
  const encoded = encodeContextForUrl(payload);
  return resolveProductUrl('studio', {
    ...options.urlOptions,
    path: options.studioPath ?? '/superagent',
    tenantId: payload.tenantId,
    theme: getTheme(),
    query: {
      ...options.urlOptions?.query,
      [AGENT_CONTEXT_QUERY_PARAM]: encoded,
    },
  });
}

/**
 * Open Studio Agent with exact `ab://` anchor context.
 * Uses the registered inline `<AgentContextDrawer />` if available (when `mode` is `'auto'` or `'drawer'`),
 * otherwise broadcasts the context and opens Studio with the encoded `?ab_ctx=` handoff parameter.
 */
export function openStudioAgentWithContext(
  input: AgentContextPayload,
  options: OpenStudioAgentOptions = {},
): { payload: AgentContextPayload; studioUrl: string; handledInline: boolean } {
  const payload = publishAgentContext(input);
  const studioUrl = buildStudioContextUrl(payload, options);
  const mode = options.mode ?? 'auto';

  if ((mode === 'auto' || mode === 'drawer') && registeredDrawerHandler) {
    registeredDrawerHandler(payload);
    return { payload, studioUrl, handledInline: true };
  }

  if (typeof window !== 'undefined' && mode !== 'drawer') {
    if (mode === 'same-tab') {
      window.location.assign(studioUrl);
    } else {
      window.open(studioUrl, options.windowTarget ?? 'agentbuff-studio-agent', 'noopener');
    }
  }

  return { payload, studioUrl, handledInline: false };
}

/**
 * Read a pending `AgentContextPayload` passed via Studio URL (`?ab_ctx=...`),
 * CLI/MCP query fallback (`?contextUri=ab://...&prompt=...&title=...`),
 * or localStorage handoff.
 */
export function readAgentContextFromUrl(
  searchOrUrl?: string,
  options: { consumeStorage?: boolean } = {},
): AgentContextPayload | null {
  let queryStr = searchOrUrl;
  if (!queryStr && typeof window !== 'undefined') {
    queryStr = window.location.search;
  }

  if (queryStr) {
    try {
      const search = queryStr.includes('?') ? queryStr.slice(queryStr.indexOf('?')) : queryStr;
      const params = new URLSearchParams(search);
      const raw = params.get(AGENT_CONTEXT_QUERY_PARAM);
      if (raw) {
        const decoded = decodeContextFromUrl(raw);
        if (decoded) return decoded;
      }

      // Fallback for CLI/MCP deep links emitting ?contextUri=ab://...&prompt=...&title=...
      const contextUri = params.get('contextUri');
      if (contextUri) {
        const parsed = parseAbUri(contextUri);
        if (parsed) {
          const fallbackTitle =
            params.get('title') ||
            `${parsed.app}/${parsed.kind}/${parsed.id}${parsed.anchor ? `#${parsed.anchor}` : ''}`;
          return {
            uri: contextUri,
            app: parsed.app,
            kind: parsed.kind,
            title: fallbackTitle,
            tenantId: params.get('tenant') ?? parsed.tenant,
            prompt: params.get('prompt') ?? undefined,
            selectionText: params.get('selectionText') ?? params.get('selection') ?? undefined,
            returnUrl: params.get('returnUrl') ?? undefined,
          };
        }
      }
    } catch {
      // Fall through to storage check
    }
  }

  if (typeof window !== 'undefined') {
    try {
      const stored = window.localStorage.getItem(AGENT_CONTEXT_STORAGE_KEY);
      if (stored) {
        if (options.consumeStorage) {
          window.localStorage.removeItem(AGENT_CONTEXT_STORAGE_KEY);
        }
        const parsed = JSON.parse(stored) as AgentContextPayload;
        if (parsed && typeof parsed.uri === 'string') return parsed;
      }
    } catch {
      // Ignore storage errors
    }
  }

  return null;
}

/**
 * Subscribe to incoming `AgentContextPayload` open events (used by Studio or embedded drawers).
 */
export function subscribeAgentContext(
  handler: (payload: AgentContextPayload) => void,
): () => void {
  if (typeof window === 'undefined') return () => {};

  const handleMessage = (data: unknown) => {
    const msg = data as Partial<AgentBridgeMessage> | null;
    if (msg && msg.type === 'agentbuff:context:open' && msg.payload) {
      handler(msg.payload);
    }
  };

  let ch: BroadcastChannel | null = null;
  const onChannelMessage = (e: MessageEvent) => handleMessage(e.data);
  if (typeof BroadcastChannel !== 'undefined') {
    try {
      ch = new BroadcastChannel(AGENT_CONTEXT_CHANNEL);
      ch.addEventListener('message', onChannelMessage);
    } catch {
      ch = null;
    }
  }

  const onWindowMessage = (e: MessageEvent) => handleMessage(e.data);
  window.addEventListener('message', onWindowMessage);

  return () => {
    ch?.removeEventListener('message', onChannelMessage);
    ch?.close();
    window.removeEventListener('message', onWindowMessage);
  };
}

/**
 * Publish a structured revision proposal from Studio Agent back to the originating product.
 */
export function publishAgentProposal(proposal: AgentRevisionProposal): AgentRevisionProposal {
  const normalized: AgentRevisionProposal = {
    ...proposal,
    status: proposal.status ?? 'pending',
    provenance: {
      createdAt: new Date().toISOString(),
      ...proposal.provenance,
    },
  };
  broadcastBridgeMessage({ type: 'agentbuff:proposal:receive', proposal: normalized });
  return normalized;
}

/**
 * Broadcast user decision (`accepted` / `rejected`) for a revision proposal.
 */
export function publishProposalDecision(
  proposalId: string,
  uri: string,
  decision: 'accepted' | 'rejected',
): void {
  broadcastBridgeMessage({
    type: 'agentbuff:proposal:decision',
    proposalId,
    uri,
    decision,
  });
}

/**
 * Subscribe to incoming structured revision proposals (optionally filtered by `ab://` URI prefix).
 */
export function subscribeAgentProposals(
  handler: (proposal: AgentRevisionProposal) => void,
  uriFilter?: string,
): () => void {
  if (typeof window === 'undefined') return () => {};

  const handleMessage = (data: unknown) => {
    const msg = data as Partial<AgentBridgeMessage> | null;
    if (msg && msg.type === 'agentbuff:proposal:receive' && msg.proposal) {
      if (!uriFilter || msg.proposal.uri.startsWith(uriFilter)) {
        handler(msg.proposal);
      }
    }
  };

  let ch: BroadcastChannel | null = null;
  const onChannelMessage = (e: MessageEvent) => handleMessage(e.data);
  if (typeof BroadcastChannel !== 'undefined') {
    try {
      ch = new BroadcastChannel(AGENT_CONTEXT_CHANNEL);
      ch.addEventListener('message', onChannelMessage);
    } catch {
      ch = null;
    }
  }

  const onWindowMessage = (e: MessageEvent) => handleMessage(e.data);
  window.addEventListener('message', onWindowMessage);

  return () => {
    ch?.removeEventListener('message', onChannelMessage);
    ch?.close();
    window.removeEventListener('message', onWindowMessage);
  };
}
