import React from 'react';
import { Sparkles } from 'lucide-react';
import {
  openStudioAgentWithContext,
  type AgentContextPayload,
  type OpenStudioAgentOptions,
} from './context-bridge.js';
import { ProductLogo } from './ProductLogo.js';

export interface AskAgentButtonProps {
  /** Context payload or lazy getter invoked on click. */
  context: AgentContextPayload | (() => AgentContextPayload);
  /** Button label. Defaults to `'问 Studio'`. */
  label?: string;
  /** Visual density. Defaults to `'md'`. */
  size?: 'sm' | 'md';
  /** Button style variant. Defaults to `'subtle'`. */
  variant?: 'subtle' | 'primary' | 'ghost';
  /** Delivery options passed to `openStudioAgentWithContext`. */
  openOptions?: OpenStudioAgentOptions;
  /** Optional callback after context is dispatched. */
  onDispatched?: (result: {
    payload: AgentContextPayload;
    studioUrl: string;
    handledInline: boolean;
  }) => void;
  disabled?: boolean;
  className?: string;
}

/**
 * Unified "问 Studio / Ask Agent" trigger button for any AgentBuff product
 * (Office selection, Frame widget, Kiln log line, Rivet device).
 */
export const AskAgentButton: React.FC<AskAgentButtonProps> = ({
  context,
  label = '问 Studio',
  size = 'md',
  variant = 'subtle',
  openOptions,
  onDispatched,
  disabled = false,
  className,
}) => {
  const handleClick = () => {
    if (disabled) return;
    const payload = typeof context === 'function' ? context() : context;
    const result = openStudioAgentWithContext(payload, openOptions);
    onDispatched?.(result);
  };

  return (
    <button
      type="button"
      disabled={disabled}
      className={`ab-ask-agent-btn ab-ask-agent-btn--${variant} ab-ask-agent-btn--${size} ${className ?? ''}`.trim()}
      onClick={handleClick}
    >
      <ProductLogo code="studio" size={size === 'sm' ? 14 : 16} />
      <span>{label}</span>
      <Sparkles size={size === 'sm' ? 11 : 12} className="ab-ask-agent-spark" />
    </button>
  );
};
