import { useEffect, useState } from "react";

import type { ArtifactKind } from "@open-office/schema/artifact";
import { api } from "../api.js";

export interface ArtifactCapabilities {
  /** 服务端 `/api/capabilities` 为该 kind 发布的命令 typeId 集合。 */
  availableCapabilities: ReadonlySet<string>;
  /** 目录是否已经问过——成功或失败都算，避免界面永久停在加载态。 */
  capabilitiesLoaded: boolean;
  /** 读取失败的原因；`null` 表示成功。 */
  capabilitiesError: string | null;
}

/**
 * 读取某个 Artifact kind 的服务端能力目录。
 *
 * 这是 UI 门控的唯一输入：只有服务端声明可调度的命令才允许渲染成可用控件。
 * 网络中断时复用已校验的能力目录；权限拒绝仍由统一 API 边界清除缓存并失败。
 * 没有有效目录时返回空集合，并把原因交给调用方展示。
 */
export function useArtifactCapabilities(kind: ArtifactKind): ArtifactCapabilities {
  const [availableCapabilities, setAvailableCapabilities] = useState<ReadonlySet<string>>(() => new Set());
  const [capabilitiesLoaded, setCapabilitiesLoaded] = useState(false);
  const [capabilitiesError, setCapabilitiesError] = useState<string | null>(null);

  useEffect(() => {
    let disposed = false;
    void api.capabilities().then((catalog) => {
      if (disposed) return;
      const artifact = catalog.artifacts.find((entry) => entry.kind === kind);
      setAvailableCapabilities(new Set(artifact?.commands.map((command) => command.typeId) ?? []));
      setCapabilitiesError(null);
      setCapabilitiesLoaded(true);
    }).catch((reason: unknown) => {
      if (disposed) return;
      setCapabilitiesError(reason instanceof Error ? reason.message : String(reason));
      setCapabilitiesLoaded(true);
    });
    return () => {
      disposed = true;
    };
  }, [kind]);

  return { availableCapabilities, capabilitiesLoaded, capabilitiesError };
}
