import { zlibSync } from "fflate";

const table = Uint32Array.from({ length: 256 }, (_, i) => {
  for (let bit = 0; bit < 8; bit++) i = (i >>> 1) ^ ((i & 1) ? 0xedb88320 : 0);
  return i >>> 0;
});

function chunk(type: string, data: Uint8Array, sequence?: number) {
  const offset = sequence === undefined ? 8 : 12;
  const bytes = new Uint8Array(offset + data.length + 4);
  const view = new DataView(bytes.buffer);
  view.setUint32(0, bytes.length - 12);
  bytes.set(new TextEncoder().encode(type), 4);
  if (sequence !== undefined) view.setUint32(8, sequence);
  bytes.set(data, offset);
  let crc = 0xffffffff;
  for (const byte of bytes.subarray(4, -4)) crc = (crc >>> 8) ^ table[(crc ^ byte) & 255]!;
  view.setUint32(bytes.length - 4, ~crc);
  return bytes;
}

// WebCodecs delivers fully composited frames. APNG SOURCE replaces even transparent pixels.
export function animatedPng(frames: number, repetitions: number, level: 1 | 6 | 9) {
  const parts: BlobPart[] = [new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10])];
  let sequence = 0;
  let count = 0;
  return {
    add({ width, height, data }: ImageData, microseconds: number) {
      if (count === 0) {
        const header = new Uint8Array(13);
        const dimensions = new DataView(header.buffer);
        dimensions.setUint32(0, width);
        dimensions.setUint32(4, height);
        header.set([8, 6], 8);
        const animation = new Uint8Array(8);
        const control = new DataView(animation.buffer);
        control.setUint32(0, frames);
        control.setUint32(4, repetitions === Infinity ? 0 : repetitions + 1);
        parts.push(chunk("IHDR", header), chunk("acTL", animation));
      }

      const frame = new Uint8Array(26);
      const view = new DataView(frame.buffer);
      view.setUint32(0, sequence++);
      view.setUint32(4, width);
      view.setUint32(8, height);
      // Use an exact fraction when possible, including long pauses and sub-ms delays.
      let a = microseconds;
      let b = 1_000_000;
      while (b) [a, b] = [b, a % b];
      const numerator = microseconds / a;
      const denominator = 1_000_000 / a;
      if (numerator > 65535 || denominator > 65535) {
        throw new Error("帧时长无法准确保存，已保留原图。");
      }
      view.setUint16(20, numerator);
      view.setUint16(22, denominator);
      parts.push(chunk("fcTL", frame));

      const stride = width * 4;
      const rows = new Uint8Array((stride + 1) * height);
      for (let row = 0; row < height; row++) {
        const base = row * (stride + 1);
        rows[base] = 1; // PNG Sub filter
        for (let col = 0; col < stride; col++) {
          const i = row * stride + col;
          rows[base + col + 1] = data[i]! - (col < 4 ? 0 : data[i - 4]!);
        }
      }
      const compressed = zlibSync(rows, { level });
      parts.push(count++ === 0 ? chunk("IDAT", compressed) : chunk("fdAT", compressed, sequence++));
    },
    finish(name: string) {
      if (count !== frames) throw new Error("动图帧数不符，已保留原图。");
      return new File([...parts, chunk("IEND", new Uint8Array())], name + ".png", { type: "image/png" });
    },
  };
}
