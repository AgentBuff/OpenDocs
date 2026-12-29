// A local video is a normal attachment. Keep the same name-based renderer
// for reopened snapshots, duplicated documents, and files added as attachments.
const formats: Record<string, string> = {
  mp4: "video/mp4",
  webm: "video/webm",
  m4v: "video/mp4",
  mov: "video/quicktime",
  ogv: "video/ogg",
};
export const videoAccept = Object.keys(formats)
  .map((ext) => "." + ext)
  .join(",");
export const videoLimit = 32 * 1024 * 1024;
export function videoType(name: string) {
  const extension = name.match(/\.([^.]+)$/)?.[1]?.toLowerCase();
  return extension && Object.hasOwn(formats, extension)
    ? formats[extension]
    : undefined;
}

// Probe the first decoded frame locally. A filename and MIME tag alone don't
// distinguish a playable video from a damaged container or an audio-only MP4.
export async function prepareVideo(file: File): Promise<File> {
  const mime = videoType(file.name);
  if (!mime) throw new Error("请选择 MP4、WebM、M4V、MOV 或 OGV 视频。");
  if (!file.size) throw new Error("视频文件为空，请重新选择。");
  if (file.size > videoLimit)
    throw new Error("视频超过 32 MiB，请压缩后再插入。");
  const video = document.createElement("video");
  const media =
    file.type === mime
      ? file
      : new File([file], file.name, {
          type: mime,
          lastModified: file.lastModified,
        });
  const src = URL.createObjectURL(media);
  let timeout: number | undefined;
  try {
    await new Promise<void>((resolve, reject) => {
      const fail = () =>
        reject(
          new Error(
            "无法播放该文件，请选择含有视频画面的文件或转换为浏览器支持的编码。",
          ),
        );
      video.muted = true;
      video.playsInline = true;
      video.preload = "auto";
      video.onloadeddata = () =>
        video.videoWidth > 0 && video.videoHeight > 0 ? resolve() : fail();
      video.onerror = fail;
      timeout = window.setTimeout(fail, 15000);
      video.src = src;
    });
    return media;
  } finally {
    window.clearTimeout(timeout);
    video.onerror = video.onloadeddata = null;
    video.removeAttribute("src");
    video.load();
    URL.revokeObjectURL(src);
  }
}
