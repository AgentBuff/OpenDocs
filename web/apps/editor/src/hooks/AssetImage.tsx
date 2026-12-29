import type { ComponentProps } from "react";
import { useAssetSource } from "./useAssetSource.js";

export function AssetImage({ src, ...props }: ComponentProps<"img"> & { src: string }) {
  const source = useAssetSource(src);
  return <img {...props} src={source || undefined} />;
}
