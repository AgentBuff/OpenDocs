import type { ThemeMode } from '@agentbuff/tokens';

export type ProductCode = 'core' | 'studio' | 'frame' | 'office' | 'kiln' | 'rivet';

export interface ProductDefinition {
  code: ProductCode;
  name: string;
  shortName: string;
  tagline: string;
  description: string;
  accent: string;
  gatewayPath: `/${ProductCode}`;
  devPort: number;
  defaultPath: string;
}

/**
 * Canonical registry of all 6 AgentBuff suite products.
 */
export const PRODUCTS: readonly ProductDefinition[] = [
  {
    code: 'studio',
    name: 'AgentBuff Studio',
    shortName: 'Studio',
    tagline: 'AI 智能体工作台',
    description: '对话、群聊、审批与计划任务',
    accent: '#1748ff',
    gatewayPath: '/studio',
    devPort: 5175,
    defaultPath: '/',
  },
  {
    code: 'office',
    name: 'AgentBuff Office',
    shortName: 'Office',
    tagline: '融合文档与知识空间',
    description: '文档、表格、演示、白板与脑图',
    accent: '#00af8d',
    gatewayPath: '/office',
    devPort: 5174,
    defaultPath: '/',
  },
  {
    code: 'frame',
    name: 'AgentBuff Frame',
    shortName: 'Frame',
    tagline: '应用构建与交互画布',
    description: 'A2UI 表单卡片与页面设计器',
    accent: '#8a59f6',
    gatewayPath: '/frame',
    devPort: 5177,
    defaultPath: '/',
  },
  {
    code: 'kiln',
    name: 'AgentBuff Kiln',
    shortName: 'Kiln',
    tagline: '工程交付与流水线',
    description: '代码仓库、构建流水线与发布审批',
    accent: '#ff6822',
    gatewayPath: '/kiln',
    devPort: 5176,
    defaultPath: '/',
  },
  {
    code: 'rivet',
    name: 'AgentBuff Rivet',
    shortName: 'Rivet',
    tagline: '产品版本与现场设备',
    description: '产品版本、现场工程与设备运维',
    accent: '#fa426d',
    gatewayPath: '/rivet',
    devPort: 5179,
    defaultPath: '/',
  },
  {
    code: 'core',
    name: 'AgentBuff Core',
    shortName: 'Core',
    tagline: '统一身份与平台管理',
    description: 'OIDC、多租户、成员与权限中心',
    accent: '#07a1da',
    gatewayPath: '/core',
    devPort: 5170,
    defaultPath: '/',
  },
] as const;

export const PRODUCT_MAP: Record<ProductCode, ProductDefinition> = {
  core: PRODUCTS.find((p) => p.code === 'core')!,
  studio: PRODUCTS.find((p) => p.code === 'studio')!,
  frame: PRODUCTS.find((p) => p.code === 'frame')!,
  office: PRODUCTS.find((p) => p.code === 'office')!,
  kiln: PRODUCTS.find((p) => p.code === 'kiln')!,
  rivet: PRODUCTS.find((p) => p.code === 'rivet')!,
};

export const DEV_PORTS: Record<ProductCode, number> = {
  core: 5170,
  studio: 5175,
  office: 5174,
  frame: 5177,
  kiln: 5176,
  rivet: 5179,
};

const DEV_PORT_SET = new Set<string>(Object.values(DEV_PORTS).map(String));
const GATEWAY_PREFIX_RE = /^\/(core|studio|frame|office|kiln|rivet)(\/|$)/;

export interface ResolveProductUrlOptions {
  /** Subpath inside the target product (e.g. `/sessions/123` or `sessions/123`). */
  path?: string;
  /** Carry active tenant ID across product boundaries. */
  tenantId?: string;
  /** Carry active theme mode when jumping across dev ports. */
  theme?: ThemeMode;
  /** Additional query parameters to attach. */
  query?: Record<string, string | undefined>;
  /** Override current location (primarily for SSR / tests). */
  currentLocation?: {
    protocol: string;
    hostname: string;
    port: string;
    pathname: string;
    origin: string;
  };
  /** Force gateway or dev mode; defaults to `'auto'`. */
  mode?: 'auto' | 'gateway' | 'dev';
  /** Custom gateway origin (e.g. `https://app.agentbuff.dev` or `http://127.0.0.1:8000`). */
  gatewayOrigin?: string;
  /** Custom port map overrides (e.g. from env vars). */
  devPorts?: Partial<Record<ProductCode, number>>;
}

function normalizeSubpath(path?: string): string {
  if (!path || path === '/') return '';
  return path.startsWith('/') ? path : `/${path}`;
}

/**
 * Determine whether the current URL is served via the unified same-origin gateway
 * (`:8000`, production host, or `/core|/studio|/frame|/office|/kiln|/rivet` prefix)
 * vs standalone Vite dev ports (`5170/5175/5174/5177/5176/5179`).
 */
export function isGatewayMode(
  loc?: ResolveProductUrlOptions['currentLocation'],
): boolean {
  const locationObj =
    loc ?? (typeof window !== 'undefined' ? window.location : undefined);
  if (!locationObj) return true;

  const { port, pathname } = locationObj;
  if (port === '8000') return true;
  if (GATEWAY_PREFIX_RE.test(pathname)) return true;
  if (port && DEV_PORT_SET.has(port)) return false;
  return true;
}

/**
 * Resolve the target URL for any of the 6 AgentBuff products.
 *
 * - On unified gateway (`:8000` or unified host): `${origin}/${code}${path}`
 * - On local multi-port dev (`5170/5175/5174/5177/5176/5179`): `http://${hostname}:${devPort}${path}`
 */
export function resolveProductUrl(
  code: ProductCode,
  options: ResolveProductUrlOptions = {},
): string {
  const product = PRODUCT_MAP[code];
  const loc =
    options.currentLocation ??
    (typeof window !== 'undefined' ? window.location : undefined);

  const useGateway =
    options.mode === 'gateway'
      ? true
      : options.mode === 'dev'
        ? false
        : isGatewayMode(loc);

  const subpath = normalizeSubpath(options.path);
  let base: string;

  if (useGateway) {
    const origin =
      options.gatewayOrigin ?? (loc?.origin && loc.origin !== 'null' ? loc.origin : '');
    base = `${origin.replace(/\/$/, '')}${product.gatewayPath}${subpath || '/'}`;
  } else {
    const protocol = loc?.protocol && loc.protocol !== 'file:' ? loc.protocol : 'http:';
    const hostname = loc?.hostname || '127.0.0.1';
    const port = options.devPorts?.[code] ?? product.devPort;
    base = `${protocol}//${hostname}:${port}${subpath || '/'}`;
  }

  const params = new URLSearchParams();
  if (options.tenantId) params.set('tenant', options.tenantId);
  if (options.theme && !useGateway) {
    // Carry theme across different local dev ports where cookies/localStorage may not be shared
    params.set('theme', options.theme);
  }
  if (options.query) {
    for (const [key, value] of Object.entries(options.query)) {
      if (value !== undefined) params.set(key, value);
    }
  }

  const queryString = params.toString();
  if (!queryString) return base;
  return base.includes('?') ? `${base}&${queryString}` : `${base}?${queryString}`;
}

export function isProductCode(value: string): value is ProductCode {
  return value in PRODUCT_MAP;
}
