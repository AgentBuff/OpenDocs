import type { FileSecurity } from "@open-office/schema/api";
import { watermarkStyle } from "./FileSecurityDialog.js";

export function ViewerSecurity({ policy, account, notice }: {
  policy: FileSecurity; account?: string; notice: boolean;
}) {
  return <>
    {account && <div className="space-watermark" aria-hidden="true"
      style={policy.watermark ? watermarkStyle(policy) : undefined}>
      {Array.from({ length: 180 }, (_, i) => <span key={i}>
        {policy.watermark && policy.caption ? policy.caption + " · " : ""}{account}
      </span>)}
    </div>}
    {notice && <div className="viewer-copy-notice" role="status">所有者已限制复制、下载和打印</div>}
  </>;
}
