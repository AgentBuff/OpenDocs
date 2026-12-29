// Screen-only artwork. Keep the identifiers stable across browser preference upgrades.
// Each palette is sky, horizon, distant layer, foreground and light.
const scenes = [
  [
    "ridge",
    "云岭初晴 松花暮雪 山月微蓝 秋山远照 雾隐群峰",
    "b5dfe4 f8ecd4 6fadb1 23526b fff3c2",
    "d6e3ef f6fcff 90abbf 475d79 ffffff",
    "444775 cdb8d6 66699c 30365b f5dfb5",
    "f2bf95 ffe7ad d78763 703d47 ffffda",
    "e1ece6 f9f6ed a6bdb4 4b776c ffffff",
  ],
  [
    "sky",
    "星河漫游 蓝调时分 紫夜流星 海上银河 黎明之前",
    "101638 394a80 8aabdb 182249 ffe9b5",
    "1d4271 8eb0da c8f0ff 2f588d ffffe4",
    "231839 744e95 dc9fe1 402c62 fce8ff",
    "082831 286473 97eeee 144d61 edffff",
    "44385e e5a198 e6c9d8 524475 fff0bd",
  ],
  [
    "sea",
    "浮帆远影 海盐青柠 粉霞入海 深海月色 晨光港湾",
    "b7d9ff fcf5dd 6bafce 236596 ffffff",
    "c4eadf fffbc1 61c6b2 227770 fffff1",
    "f8bfc6 ffe4c6 b28fab 665883 fff4cc",
    "142542 60769d 3d668d 142b52 fbeab0",
    "efc9ab fff2d1 91baba 456f82 fefeff",
  ],
  [
    "pine",
    "静谧松林 冬日来信 绿野清晨 枫林余晖 松间灯火",
    "bdced0 e2e9dd 668889 1d474c fffbed",
    "bdcfe7 f5fbff 99aec6 617c91 ffffff",
    "e6edb2 f7fae0 9ab983 416452 fffceb",
    "ffc493 f7e4cd ca804a 903f29 ffeaa0",
    "273254 957981 504967 24203b ffd283",
  ],
  [
    "bloom",
    "春樱烂漫 梅雪争春 晚桂庭前 桃花笺 紫藤物语",
    "f6d2da fff9f1 df7d99 91506b fffff4",
    "cadfea fefefe b82e48 684654 ffffff",
    "233c57 69898f efba5a 16333a fff7bd",
    "ffebdc fffaf4 e99d8c ab6f67 fffcdf",
    "e4d9f9 fdfaff a48cd3 655480 fffbee",
  ],
  [
    "lantern",
    "岁岁平安 上元灯会 金玉满堂 喜迎新春 灯映长街",
    "ffdfad fff2db e85037 951c21 ffde75",
    "3e1f39 b84f46 e93d2f 711a2e ffd286",
    "f1b86c fce6b1 ca4530 8b3028 fff7cd",
    "ae1226 e45340 dd1f1b 7f0e21 ffe79b",
    "161537 473e6c ef613f 932335 ffea99",
  ],
  [
    "leaf",
    "青竹听风 雨后新绿 竹影清溪 翠色入墨 斑斓秋叶",
    "c0d7bb f1f3dc 7bad85 2b6053 fbffe5",
    "d4e2a9 f8f9db 94b555 477445 ffffea",
    "bee6e4 e5f2ee 6aaba2 296e72 ffffff",
    "304942 739084 95b88f 133c30 e3f7d9",
    "f3cd98 fffcde da8e42 9d5d2f fffbe0",
  ],
  [
    "tile",
    "靛青波纹 浅金涟漪 琉璃海棠 薄荷青瓷 暖砂扇面",
    "1d3f64 2e5678 7ab0d6 132f50 ffe0a5",
    "f9edce fffbf1 c9a771 95784c ffffff",
    "80384a b65662 e49687 742638 fddfa0",
    "dcf4ea f0faf3 84c6c0 478d8c ffffff",
    "e9ccba fae8d5 bf8872 a57266 ffefe0",
  ],
  [
    "orbit",
    "日光构成 圆与蓝 橙子汽水 极地星环 绿洲印象",
    "f4dfb3 fff1d2 f1905a 27616b fefbef",
    "e2e9ff c8dbff 6f96f0 344f9d fff6d7",
    "ffefde fffbf3 fdaa4e e5623e fff6ac",
    "171c42 343963 8077c7 56649a fbd599",
    "e3edd6 f9f4d8 9ccc9a 287160 fff3a4",
  ],
  [
    "contour",
    "山川等高线 深蓝地图 大漠流沙 湖畔年轮 岩灰纹理",
    "e2ede7 f6f6e9 75afa6 477979 ffffff",
    "0f2444 274569 719db6 10273c b4e5ff",
    "f9d6aa fcf3d8 d79554 b67555 fff8d0",
    "b4dbea ebf6ff 6795ba 4a7490 ffffff",
    "e3e3e8 f9f9fb 878e9a 747780 ffffff",
  ],
  [
    "silk",
    "薄雾蓝 浅草绿 杏仁奶 暮光紫 冰川灰",
    "eff6ff dfeaff bed5fa 97b2df ffffff",
    "ecf8e8 ddf3e0 bbe7cd 90ceb9 ffffff",
    "fff6eb f9ecde f4d6b3 e3b6a4 ffffff",
    "f2ecff e3e0f9 d0bdff a998d3 ffffff",
    "f6f8fa e4e8ed d6e0e9 b9c9d9 ffffff",
  ],
  [
    "solid",
    "护眼绿 云朵白 羊皮纸 石墨黑",
    "cce8cf",
    "ffffff",
    "f8efd7",
    "27292f",
  ],
] as const;

function artwork(
  kind: (typeof scenes)[number][0],
  colors: string,
  variant: number,
) {
  const [a, b, c, d, l] = colors.split(" ").map((color) => "#" + color);
  if (kind === "solid") return `linear-gradient(${a}, ${a})`;
  const repeat = (n: number, draw: (i: number) => string) =>
    Array.from({ length: n }, (_, i) => draw(i)).join("");
  const seed = (i: number) => ((i * 73 + variant * 37 + 11) % 101) / 101;
  const circle = (x: number, y: number, r: number, color: string) =>
    `<circle cx="${x}" cy="${y}" r="${r}" fill="${color}"/>`;
  const path = (shape: string, color: string) =>
    `<path d="${shape}" fill="${color}"/>`;
  const lines = (shape: string, color: string, width = 2) =>
    `<path d="${shape}" stroke="${color}" stroke-width="${width}" fill="none"/>`;
  const both = (side: string) =>
    side + `<g transform="translate(1440 900) rotate(180)">${side}</g>`;
  const sun = circle(227, 185 + variant * 33, 65, l);
  const waves = (h: number) =>
    repeat(
      6,
      (i) =>
        `<g opacity="${0.35 + i / 9}">${path(`M0 ${h + 48 * i} q160 ${i % 2 ? 60 : -75} 360 0 t360 0 360 0 360 0 V960 H0Z`, i < 3 ? c : d)}</g>`,
    );
  let detail = "";
  switch (kind) {
    case "ridge":
      detail =
        sun +
        repeat(
          5,
          (i) =>
            `<g opacity="${0.4 + 0.14 * i}">${path(`M-90 700` + repeat(19, (j) => ` L${j * 90} ${Math.round(330 + i * 112 + 130 * seed(i * 37 + j) + 70 * Math.sin(j * 2 + i))}`) + "V950H-90Z", i < 2 ? c : d)}</g>`,
        ) +
        repeat(7, (i) =>
          lines(
            `M${1180 + i * 30} ${Math.round(210 + seed(i) * 80)} q10 -4 15 5 q4 -9 15 -6`,
            d,
          ),
        );
      break;
    case "sky":
      detail =
        sun +
        repeat(145, (i) =>
          circle(
            Math.round(seed(i) * 1440),
            Math.round(seed(i * i + 7) * 900),
            1 + (i % 3),
            l,
          ),
        ) +
        repeat(4, (i) =>
          lines(`M${300 + i * 365} ${90 + i * 115}l-145 110`, c, 3),
        );
      break;
    case "sea":
      detail =
        sun +
        path("M1260 403v171h-94Z M1270 455l67 119h-67Z", l) +
        path("M1155 581h196l-29 27h-136Z", d) +
        waves(600);
      break;
    case "pine":
      detail =
        sun +
        repeat(
          3,
          (j) =>
            repeat(
              30,
              (i) =>
                `<g transform="translate(${i * 52 - j * 23} ${780 + 85 * j}) scale(${(0.45 + seed(i + 24 * j)).toFixed(2)})" opacity="${0.55 + 0.22 * j}">${path("M0-310l-42 116h17l-45 99h23L-99 0H99L47-95h23l-45-99h17Z", j === 0 ? c : d)}</g>`,
            ) + path(`M0 ${780 + 85 * j}h1440v220H0Z`, j === 0 ? c : d),
        );
      break;
    case "bloom":
      detail = both(
        lines(
          "M-10 30Q70 210 325 240 M112 168Q170 195 194 78 M55 124Q74 212 23 310",
          d,
          6,
        ) +
          repeat(
            26,
            (i) =>
              `<g transform="translate(${Math.round(seed(i) * 353)} ${Math.round(seed(i * i) * 220 + 55)}) rotate(${i * 7})">${repeat(5, (j) => `<ellipse cy="-13" rx="10" ry="15" transform="rotate(${j * 72})" fill="${i % 3 ? c : l}"/>`)}${circle(0, 0, 5, d)}</g>`,
          ),
      );
      break;
    case "lantern":
      detail =
        repeat(
          4,
          (i) =>
            `<g transform="translate(${[73, 223, 1230, 1380][i]} ${Math.round(150 + seed(i) * 270)})">${lines("M0-500V170", l, 4)}${path("M-29-76h58V76h-58Z", d)}<ellipse rx="80" ry="67" fill="${c}"/><ellipse rx="41" ry="67" fill="none" stroke="${l}" stroke-width="3"/>${lines("M0-67V67M0 120V197", l, 7)}</g>`,
        ) + waves(760);
      break;
    case "leaf":
      detail = both(
        repeat(
          3,
          (i) =>
            `<g transform="translate(${30 + 85 * i} -20) rotate(${i * 12 - 11})" opacity="${0.5 + i * 0.2}">${repeat(7, (j) => lines(`M0 ${j * 150} v145`, d, 13) + path(`M0 ${j * 150} q83 19 118 91 q-71 -10 -118 -91 q-65 13 -79 101 q78 -53 79 -101`, j % 2 ? c : d))}</g>`,
        ),
      );
      break;
    case "tile":
      detail = `<defs><pattern id="t" patternUnits="userSpaceOnUse" width="120" height="60">${repeat(5, (i) => lines(`M${10 * i} 60a${60 - i * 10} ${60 - i * 10} 0 0 1 ${120 - i * 20} 0`, i === 2 ? l : c, 3))}</pattern></defs><rect width="100%" height="100%" fill="url(#t)" opacity=".5"/>`;
      break;
    case "orbit":
      detail = both(
        `<g opacity=".85">${circle(40, 185, 166, c)}${circle(207, 74, 95, l)}${circle(160, 330, 72, d)}${lines("M0 442L350 92M0 464L350 114", d, 4)}</g>`,
      );
      break;
    case "contour":
      detail = both(
        `<g opacity=".48">${repeat(38, (i) => lines(`M-40 ${100 + i * 20} C${100 + i * 8} ${110 + i * 18} ${20 + i * 8} -50 ${220 + i * 13} -20`, i % 6 === 0 ? d : c, i % 6 === 0 ? 3 : 1.5))}</g>`,
      );
      break;
    case "silk":
      detail = both(
        `<g opacity=".28">${path("M0 0H530C110 70 330 355 0 595Z", c)}${path("M0 0H370Q190 310 0 293Z", l)}</g>`,
      );
      break;
  }
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1440 900" preserveAspectRatio="xMidYMid slice"><defs><linearGradient id="g" x2="0" y2="1"><stop stop-color="${a}"/><stop offset="1" stop-color="${b}"/></linearGradient></defs><rect width="100%" height="100%" fill="url(#g)"/><g transform="${variant % 2 ? "translate(1440 0) scale(-1 1)" : ""}">${detail}</g></svg>`;
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}")`;
}
export const backgrounds = [
  { id: "default", name: "默认", image: "none" },
  ...scenes.flatMap(([kind, names, ...colors]) =>
    names.split(" ").map((name, i) => {
      // Editing a plain document does not need the gallery's SVG strings.
      let image: string | undefined;
      return {
        id: kind + "-" + i,
        name,
        get image() {
          return image ??= artwork(kind, colors[i]!, i);
        },
      };
    }),
  ),
];
