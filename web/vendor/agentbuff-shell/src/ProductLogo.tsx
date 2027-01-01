import React, { useId } from 'react';
import type { ProductCode } from './products.js';

export type ProductLogoCode = ProductCode | 'brand';

export interface ProductLogoProps {
  /** Which official AgentBuff SVG mark to render. */
  code: ProductLogoCode;
  /** Width and height in px. Defaults to 22. */
  size?: number;
  /** Optional wrapper className. */
  className?: string;
  /** Optional accessible label; omitted (aria-hidden) when decorative. */
  title?: string;
}

/**
 * Official AgentBuff suite SVG marks (exact geometry & gradients from agentbuff-site/public/*.svg),
 * using React `useId()` to prevent SVG `<linearGradient>` ID collisions across multiple instances.
 */
export const ProductLogo: React.FC<ProductLogoProps> = ({
  code,
  size = 22,
  className,
  title,
}) => {
  const uid = useId().replace(/:/g, '');
  const g0 = `${code}-g0-${uid}`;
  const g1 = `${code}-g1-${uid}`;
  const g2 = `${code}-g2-${uid}`;

  const ariaProps = title
    ? { role: 'img' as const, 'aria-label': title }
    : { 'aria-hidden': true as const };

  switch (code) {
    case 'brand':
      return (
        <svg
          width={size}
          height={size}
          viewBox="0 0 40 40"
          fill="none"
          xmlns="http://www.w3.org/2000/svg"
          className={className}
          {...ariaProps}
        >
          <defs>
            <linearGradient id={g0} x1="2" y1="2" x2="38" y2="38" gradientUnits="userSpaceOnUse">
              <stop offset="0%" stopColor="#5B6BF6" />
              <stop offset="100%" stopColor="#3B49CE" />
            </linearGradient>
          </defs>
          <rect x="1.5" y="1.5" width="37" height="37" rx="10" fill={`url(#${g0})`} />
          <rect
            x="2"
            y="2"
            width="36"
            height="36"
            rx="9.5"
            stroke="#FFFFFF"
            strokeOpacity="0.16"
            strokeWidth="1"
          />
          <path d="M7.4 29L12.8 11H16.0L19.0 21.0H15.8L14.4 16.0L10.6 29H7.4Z" fill="#FFFFFF" />
          <path d="M12.3 23.2H19.6L20.4 26.0H11.5L12.3 23.2Z" fill="#38BDF8" />
          <path
            fillRule="evenodd"
            clipRule="evenodd"
            d="M21.8 11H27.6C30.4 11 32.1 12.6 32.1 15.1C32.1 16.9 31.1 18.3 29.4 19.0C31.5 19.7 32.8 21.4 32.8 23.8C32.8 27.0 30.4 29 27.1 29H21.8V11ZM24.8 13.8V17.9H27.2C28.4 17.9 29.2 17.1 29.2 15.8C29.2 14.5 28.4 13.8 27.2 13.8H24.8ZM24.8 20.6V26.2H27.3C28.9 26.2 29.8 25.3 29.8 23.4C29.8 21.6 28.9 20.6 27.3 20.6H24.8Z"
            fill="#FFFFFF"
          />
        </svg>
      );

    case 'core':
      return (
        <svg
          width={size}
          height={size}
          viewBox="0 0 64 64"
          fill="none"
          xmlns="http://www.w3.org/2000/svg"
          className={className}
          {...ariaProps}
        >
          <defs>
            <linearGradient id={g0} x2="0.35" y2="1">
              <stop stopColor="#53e4fc" />
              <stop offset="1" stopColor="#07a1da" />
            </linearGradient>
            <linearGradient id={g1} x2="1" y2="1">
              <stop stopColor="#07a1da" />
              <stop offset="1" stopColor="#044cbd" />
            </linearGradient>
            <linearGradient id={g2} x2="0.35" y2="1">
              <stop stopColor="#044cbd" />
              <stop offset="1" stopColor="#53e4fc" />
            </linearGradient>
          </defs>
          <path fill={`url(#${g0})`} d="M32 2 58 12v18c0 14-11 26-26 32C17 56 6 44 6 30V12z" />
          <path fill={`url(#${g1})`} d="M32 2 58 12v18c0 14-11 26-26 32Z" />
          <path fill="#FFFFFF" d="M32 16a9 9 0 0 1 4 17v10h-8V33a9 9 0 0 1 4-17Z" />
        </svg>
      );

    case 'studio':
      return (
        <svg
          width={size}
          height={size}
          viewBox="0 0 64 64"
          fill="none"
          xmlns="http://www.w3.org/2000/svg"
          className={className}
          {...ariaProps}
        >
          <defs>
            <linearGradient id={g0} x2="0.35" y2="1">
              <stop stopColor="#65bbff" />
              <stop offset="1" stopColor="#1748ff" />
            </linearGradient>
            <linearGradient id={g1} x2="1" y2="1">
              <stop stopColor="#1748ff" />
              <stop offset="1" stopColor="#1627c7" />
            </linearGradient>
            <linearGradient id={g2} x2="0.35" y2="1">
              <stop stopColor="#1627c7" />
              <stop offset="1" stopColor="#65bbff" />
            </linearGradient>
          </defs>
          <path
            transform="rotate(0 32 32)"
            fill={`url(#${g0})`}
            d="M31 3c-5 0-11 3-13 8L6 33C1 43 8 55 20 55h22l-6-11H21c-5 0-7-4-5-8l13-23c3-5 8-7 14-4-3-4-7-6-12-6Z"
          />
          <path
            transform="rotate(120 32 32)"
            fill={`url(#${g1})`}
            d="M31 3c-5 0-11 3-13 8L6 33C1 43 8 55 20 55h22l-6-11H21c-5 0-7-4-5-8l13-23c3-5 8-7 14-4-3-4-7-6-12-6Z"
          />
          <path
            transform="rotate(240 32 32)"
            fill={`url(#${g2})`}
            d="M31 3c-5 0-11 3-13 8L6 33C1 43 8 55 20 55h22l-6-11H21c-5 0-7-4-5-8l13-23c3-5 8-7 14-4-3-4-7-6-12-6Z"
          />
        </svg>
      );

    case 'frame':
      return (
        <svg
          width={size}
          height={size}
          viewBox="0 0 64 64"
          fill="none"
          xmlns="http://www.w3.org/2000/svg"
          className={className}
          {...ariaProps}
        >
          <defs>
            <linearGradient id={g0} x2="0.35" y2="1">
              <stop stopColor="#bd99ff" />
              <stop offset="1" stopColor="#8a59f6" />
            </linearGradient>
            <linearGradient id={g1} x2="1" y2="1">
              <stop stopColor="#8a59f6" />
              <stop offset="1" stopColor="#5333d2" />
            </linearGradient>
            <linearGradient id={g2} x2="0.35" y2="1">
              <stop stopColor="#5333d2" />
              <stop offset="1" stopColor="#bd99ff" />
            </linearGradient>
          </defs>
          <path fill={`url(#${g0})`} d="M5 14a8 8 0 0 1 8-8h17v14H19v11H5Z" />
          <path fill={`url(#${g1})`} d="M5 35h14v10h11v14H13a8 8 0 0 1-8-8Z" />
          <path fill={`url(#${g2})`} d="M34 45h11V34h14v17a8 8 0 0 1-8 8H34Z" />
          <rect fill={`url(#${g0})`} x="36" y="4" width="25" height="25" rx="6" />
        </svg>
      );

    case 'office':
      return (
        <svg
          width={size}
          height={size}
          viewBox="0 0 64 64"
          fill="none"
          xmlns="http://www.w3.org/2000/svg"
          className={className}
          {...ariaProps}
        >
          <defs>
            <linearGradient id={g0} x2="0.35" y2="1">
              <stop stopColor="#29ddb4" />
              <stop offset="1" stopColor="#00af8d" />
            </linearGradient>
            <linearGradient id={g1} x2="1" y2="1">
              <stop stopColor="#00af8d" />
              <stop offset="1" stopColor="#00806c" />
            </linearGradient>
            <linearGradient id={g2} x2="0.35" y2="1">
              <stop stopColor="#00806c" />
              <stop offset="1" stopColor="#29ddb4" />
            </linearGradient>
          </defs>
          <path fill={`url(#${g0})`} d="M6 17q0-4 5-6L38 2q5-2 9 1l11 8-18 5-21 7v29L6 46Z" />
          <path
            fill={`url(#${g2})`}
            d="m19 52 21-6V2q4-1 7 1l10 7q2 1 2 5v35q0 4-5 6l-14 6Z"
          />
          <path fill={`url(#${g1})`} d="m6 46 34-9v25L9 51q-3-1-3-5Z" />
        </svg>
      );

    case 'kiln':
      return (
        <svg
          width={size}
          height={size}
          viewBox="0 0 64 64"
          fill="none"
          xmlns="http://www.w3.org/2000/svg"
          className={className}
          {...ariaProps}
        >
          <defs>
            <linearGradient id={g0} x2="0.35" y2="1">
              <stop stopColor="#ffb442" />
              <stop offset="1" stopColor="#ff6822" />
            </linearGradient>
            <linearGradient id={g1} x2="1" y2="1">
              <stop stopColor="#ff6822" />
              <stop offset="1" stopColor="#ed3816" />
            </linearGradient>
            <linearGradient id={g2} x2="0.35" y2="1">
              <stop stopColor="#ed3816" />
              <stop offset="1" stopColor="#ffb442" />
            </linearGradient>
          </defs>
          <path
            fill={`url(#${g0})`}
            d="M28 2c11 6 17 14 17 24 5-3 7-7 7-11 10 13 9 28-1 39-10 10-28 10-38 0S3 30 15 18c-1 6 0 10 3 12C28 21 31 13 28 2Z"
          />
          <path
            fill={`url(#${g1})`}
            d="M10 34c5 11 16 12 24 5 6-5 8-10 6-17 16 12 15 28 2 37C24 67 5 51 10 34Z"
          />
          <path
            fill={`url(#${g2})`}
            d="M52 15c0 10-9 17-18 25-10 8-11 17-1 21 23-1 36-26 19-46Z"
          />
        </svg>
      );

    case 'rivet':
      return (
        <svg
          width={size}
          height={size}
          viewBox="0 0 64 64"
          fill="none"
          xmlns="http://www.w3.org/2000/svg"
          className={className}
          {...ariaProps}
        >
          <defs>
            <linearGradient id={g0} x2="0.35" y2="1">
              <stop stopColor="#ff9eac" />
              <stop offset="1" stopColor="#fa426d" />
            </linearGradient>
            <linearGradient id={g1} x2="1" y2="1">
              <stop stopColor="#fa426d" />
              <stop offset="1" stopColor="#b91264" />
            </linearGradient>
            <linearGradient id={g2} x2="0.35" y2="1">
              <stop stopColor="#b91264" />
              <stop offset="1" stopColor="#ff9eac" />
            </linearGradient>
          </defs>
          <path
            fill={`url(#${g0})`}
            fillRule="evenodd"
            d="M29 3q3-2 6 0l21 12q3 2 3 5v24q0 3-3 5L35 61q-3 2-6 0L8 49q-3-2-3-5V20q0-3 3-5zm3 15L20 25v14l12 7 12-7V25z"
          />
          <path fill={`url(#${g1})`} d="M32 46l12-7V25l14-8 1 3v24q0 3-3 5L35 61l-3 1z" />
          <circle fill={`url(#${g2})`} cx="32" cy="32" r="8" />
        </svg>
      );
  }
};
