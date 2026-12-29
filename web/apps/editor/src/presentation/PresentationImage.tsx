import { api } from "../api.js";
import { useAssetSource } from "../hooks/useAssetSource.js";
import { sourceWindow, type SlideImage } from "./imageCrop.js";

// Keep the crop inside the flipped viewport. Flipping the full source in place
// would select different pixels for an asymmetric crop.
export function PresentationImage({ artifactId, image, altText }: {
  artifactId: string; image: SlideImage; altText: string | null;
}) {
  const { assetId, crop, flipH, flipV, caption } = image;
  const { width, height } = sourceWindow(crop);
  const source = useAssetSource(api.assetUrl(artifactId, assetId));
  return <div className="presentation-studio__image-frame">
    <div style={{ width: "100%", height: "100%", transform: `scale(${flipH ? -1 : 1}, ${flipV ? -1 : 1})` }}>
      <img className="presentation-studio__image-content" draggable={false}
        src={source || undefined} alt={altText ?? caption ?? "演示文稿图片"}
        style={{ width: `${100 / width}%`, height: `${100 / height}%`,
          left: `${-crop.left / width * 100}%`, top: `${-crop.top / height * 100}%` }} />
    </div>
    {caption && <span className="presentation-studio__image-caption">{caption}</span>}
  </div>;
}
