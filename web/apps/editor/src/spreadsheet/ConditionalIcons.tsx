import type { ConditionalIcons, ConditionalIcon, ConditionalFormatRule } from "@open-office/schema/artifact";
import type { SpreadsheetGridProjection } from "@open-office/schema/api";

export const iconNames: Record<ConditionalIcons,string> = {
  "3Arrows": "三向箭头",
  "3ArrowsGray": "三向灰色箭头",
  "3Flags": "三色旗帜",
  "3TrafficLights1": "三色信号灯",
  "3TrafficLights2": "带框信号灯",
  "3Signs": "三色标志",
  "3Symbols": "带圈符号",
  "3Symbols2": "对错符号",
  "4Arrows": "四向箭头",
  "4ArrowsGray": "四向灰色箭头",
  "4RedToBlack": "红至黑圆点",
  "4Rating": "四级信号",
  "4TrafficLights": "四色信号灯",
  "5Arrows": "五向箭头",
  "5ArrowsGray": "五向灰色箭头",
  "5Rating": "五级信号",
  "5Quarters": "五级圆饼"
};

export function iconLabel(icon:ConditionalIcon|null) {
  if (!icon) return "无图标";
  const {icons,index} = icon;
  const directions = icons[0]==="3" ? ["向下","向右","向上"] :
    icons[0]==="4" ? ["向下","右下","右上","向上"] : ["向下","右下","向右","右上","向上"];
  return iconNames[icons]+" · "+(icons.includes("Arrows") ? directions[index] : "第 "+(index+1)+" 级");
}

export interface CellVisual {
  bar?: { color: string; ratio: number };
  icon?: { icons: ConditionalIcons; index: number };
  hideValue?: boolean;
}

export function visualCells(rules: readonly ConditionalFormatRule[], projection: SpreadsheetGridProjection) {
  const result = new Map<string, CellVisual>();
  const bars = projection.conditionalBars ?? {};
  const icons = projection.conditionalIcons ?? {};
  const keys = new Set([...Object.keys(bars), ...Object.keys(icons)]);
  if (!keys.size) return result;
  const predicates = new Map(rules.map(rule => [rule.id, rule.predicate]));
  for (const key of keys) {
    const visual: CellVisual = {};
    for (const id of projection.conditionalStyles[key] ?? []) {
      const predicate = predicates.get(id);
      if (predicate?.type === "dataBar" && !visual.bar && bars[key] !== undefined) {
        visual.bar = { color: predicate.value.color, ratio: bars[key] };
        visual.hideValue ||= !predicate.value.showValue;
      }
      if (predicate?.type === "iconSet" && !visual.icon && icons[key] !== undefined) {
        visual.icon = { icons: predicate.value.icons, index: icons[key] };
        visual.hideValue ||= !predicate.value.showValue;
      }
    }
    result.set(key, visual);
  }
  return result;
}

export function visualStyle(visual?: CellVisual, scale = 1): React.CSSProperties | undefined {
  if (!visual) return;
  const { bar, icon, hideValue } = visual;
  return {
    ...(bar && { backgroundImage: "linear-gradient(90deg," + bar.color + "dd," + bar.color + "33)",
      backgroundSize: (bar.ratio * 100) + "% calc(100% - 4px)", backgroundPosition: "left center", backgroundRepeat: "no-repeat" }),
    ...(icon && !hideValue && { paddingLeft: 22 * scale }),
    printColorAdjust: "exact",
  };
}

export function CellIcon({ visual, scale = 1 }: { visual?: CellVisual; scale?: number }) {
  if (!visual?.icon) return null;
  return <div aria-hidden="true" style={{position:"absolute", pointerEvents:"none", display:"flex", alignItems:"center",
    inset: "0 3px", justifyContent: visual.hideValue ? "center" : "start"}}>
    <FormatIcon {...visual.icon} size={16*scale}/>
  </div>;
}

export function FormatIcon({ icons, index, size = 16 }: { icons: ConditionalIcons; index: number; size?: number }) {
  const count = Number(icons[0]);
  const fraction = index / (count - 1);
  const color = icons.endsWith("Gray") ? "#667085" : icons === "4RedToBlack" ? ["#23252b","#7c2d2d","#c43d39","#fa5246"][index]
    : icons === "4TrafficLights" && !index ? "#252832"
    : fraction < .3 ? "#d74737" : fraction > .7 ? "#1c995b" : "#eca419";
  let shape;
  if (icons.includes("Arrows")) {
    const rotation = count === 4 ? [180,135,45,0][index] : 180*(1-fraction);
    shape = <path transform={"rotate("+rotation+" 10 10)"} d="M10 1 18 10H13V18H7V10H2Z"/>;
  } else if (icons.endsWith("Rating")) {
    shape = Array.from({length: count}, (_,i) => {
      const step=18/count, h=3+i*13/(count-1);
      return <rect key={i} x={1+i*step} y={18-h} width={step-1} height={h} fill={i<=index ? "#248256" : "#d5dbdf"}/>;
    });
  } else if (icons === "5Quarters") {
    shape = <><circle cx="10" cy="10" r="8" fill={index===4 ? "#344054" : "#fff"} stroke="#344054" strokeWidth="1.5"/>
      {index>0 && index<4 && <path fill="#344054" d={["","M10 10V2A8 8 0 0 1 18 10Z","M10 10V2A8 8 0 0 1 10 18Z","M10 10V2A8 8 0 1 1 2 10Z"][index]}/>}</>;
  } else if (icons === "3Flags") {
    shape = <><path d="M4 2V18" stroke="#475467" strokeWidth="2"/><path d="M5 3Q8 1 11 3T18 3V12Q14 14 11 12T5 12Z"/></>;
  } else if (icons.startsWith("3Symbols")) {
    shape = <>{icons==="3Symbols" && <circle cx="10" cy="10" r="9"/>}
      <path stroke={icons==="3Symbols" ? "#fff" : color} strokeWidth="2.6" fill="none" strokeLinecap="round" strokeLinejoin="round"
        d={["M6 6L14 14M6 14L14 6","M10 5V11M10 15V15.1","M5 10L9 14L15 6"][index]}/></>;
  } else if (icons === "3Signs" && index<2) {
    shape = <path d={index ? "M10 1 19 18H1Z" : "M6 2H14L18 6V14L14 18H6L2 14V6Z"}/>;
  } else {
    shape = <>{icons==="3TrafficLights2" && <rect x="1" y="1" width="18" height="18" rx="4" fill="#344054"/>}
      <circle cx="10" cy="10" r={icons==="3TrafficLights2"?6.5:8} stroke="#000" strokeOpacity=".18"/></>;
  }
  return <svg aria-hidden="true" data-cf-icon={icons+"-"+index} width={size} height={size} viewBox="0 0 20 20" fill={color}>{shape}</svg>;
}
