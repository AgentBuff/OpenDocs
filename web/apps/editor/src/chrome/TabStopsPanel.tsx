import { useLayoutEffect, useRef, useState } from "react";
import { Button } from "@open-office/ui";
import type { ParagraphTabStop as Stop } from "@open-office/schema/artifact";
import {
  DEFAULT_TAB_TWIPS,
  prepareProjectedTabs,
  layoutProjectedTabs,
} from "../blocks/paragraphTabs.js";
import "./tab-stops.css";

const alignments = {
  left: "左",
  center: "居中",
  right: "右",
  decimal: "小数点对齐",
};
const leaders = {
  none: "无",
  hyphen: "------",
  dot: "..............",
  underscore: "_______",
  middleDot: "·······",
  heavy: "━━━━",
};
const units = ["磅", "英寸", "厘米", "毫米", "字符"] as const;
type Unit = (typeof units)[number];
const factor = (unit: Unit, character: number) =>
  20 *
  { 磅: 1, 英寸: 72, 厘米: 72 / 2.54, 毫米: 72 / 25.4, 字符: character }[unit];
const display = (twips: number, unit: Unit, character: number) =>
  String(Number((twips / factor(unit, character)).toFixed(2)));

function useDistance(
  initial: number,
  character: number,
  label: string,
  min: number,
) {
  const [unit, setUnit] = useState<Unit>("字符");
  const [twips, setTwips] = useState(initial);
  const [raw, setRaw] = useState<string>();
  const valid = Number.isFinite(twips) && twips >= min && twips <= 31680;
  function reset(n: number) {
    setTwips(n);
    setRaw(undefined);
  }
  const control = (
    <div className="paragraph-settings__measure">
      <label>
        <span>{label}</span>
        <input
          aria-label={label}
          type="number"
          step={unit === "字符" || unit === "磅" ? "0.5" : "0.01"}
          min={0}
          value={raw ?? display(twips, unit, character)}
          aria-invalid={!valid}
          onChange={(event) => {
            const input = event.target.value;
            setRaw(input);
            setTwips(
              input ? Math.round(Number(input) * factor(unit, character)) : NaN,
            );
          }}
        />
      </label>
      <select
        aria-label={label + "单位"}
        value={unit}
        disabled={!valid}
        onChange={(event) => {
          setUnit(event.target.value as Unit);
          setRaw(undefined);
        }}
      >
        {units.map((u) => (
          <option key={u}>{u}</option>
        ))}
      </select>
    </div>
  );
  return { twips, valid, reset, control };
}

function Preview({ stop, interval }: { stop?: Stop; interval: number }) {
  const host = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {
    const node = document.createElement("div");
    const width = Math.max(270, host.current!.clientWidth - 24);
    const target = Math.min(
      width - 56,
      Math.max(76, (stop?.positionTwips ?? interval) / 15),
    );
    node.style.whiteSpace = "pre";
    node.append("项目\t12.50", document.createElement("br"), "总计\t128.00");
    prepareProjectedTabs(
      node,
      [
        {
          positionTwips: target * 15,
          align: stop?.align ?? "left",
          leader: stop?.leader ?? "none",
        },
      ],
      interval,
    );
    host.current!.replaceChildren(node);
    layoutProjectedTabs(host.current!);
  }, [stop, interval]);
  return (
    <div className="tab-stops__preview" ref={host} aria-label="制表位示意" />
  );
}

export function TabStopsPanel({
  initial = [],
  interval = DEFAULT_TAB_TWIPS,
  character,
  mixed,
  cancel,
  apply,
}: {
  initial?: Stop[];
  interval?: number;
  character: number;
  mixed?: boolean;
  cancel: () => void;
  apply: (stops: Stop[] | undefined, interval: number | undefined) => void;
}) {
  const [stops, setStops] = useState(initial);
  const [dirty, setDirty] = useState(false);
  const [align, setAlign] = useState<Stop["align"]>("left");
  const [leader, setLeader] = useState<Stop["leader"]>("none");
  const position = useDistance(0, character, "制表位位置", 0);
  const automatic = useDistance(interval, character, "默认制表位", 1);
  const current = stops.find((s) => s.positionTwips === position.twips);
  const pending =
    position.valid && position.twips > 0
      ? { positionTwips: position.twips, align, leader }
      : undefined;
  // Inspecting an existing stop must not copy the first paragraph's
  // positions to a mixed selection when only the interval was edited.
  const changed =
    pending && (current?.align !== align || current?.leader !== leader);
  const full = !!pending && !current && stops.length >= 64;
  const error = !position.valid || !automatic.valid || full;
  const next = pending
    ? [...stops.filter((s) => s !== current), pending].sort(
        (a, b) => a.positionTwips - b.positionTwips,
      )
    : stops;
  function select(stop?: Stop) {
    position.reset(stop?.positionTwips ?? 0);
    setAlign(stop?.align ?? "left");
    setLeader(stop?.leader ?? "none");
  }
  function replace(list: Stop[]) {
    setStops(list);
    setDirty(true);
    select();
  }
  const add = () => {
    if (pending && !error) replace(next);
  };
  return (
    <>
      <div className="paragraph-settings__body tab-stops">
        <div className="tab-stops__add">
          {position.control}
          <Button disabled={!pending || error} onClick={add}>
            {current ? "更新" : "添加"}
          </Button>
        </div>
        {mixed && !dirty && (
          <small>选区的制表位不同。此处显示首段，修改后应用到所选段落。</small>
        )}
        <ul className="tab-stops__list" aria-label="自定义制表位">
          {!stops.length && <li>尚未添加制表位</li>}
          {stops.map((stop) => {
            const label =
              display(stop.positionTwips, "字符", character) + " 字符";
            return (
              <li key={stop.positionTwips}>
                <button
                  type="button"
                  aria-label={"选择 " + label}
                  aria-pressed={stop === current}
                  onClick={() => select(stop)}
                >
                  <span>{label}</span>
                  <span>{alignments[stop.align]}</span>
                  <span>{leaders[stop.leader]}</span>
                </button>
                <button
                  type="button"
                  aria-label={"移除 " + label}
                  onClick={() => replace(stops.filter((item) => item !== stop))}
                >
                  ×
                </button>
              </li>
            );
          })}
        </ul>
        <fieldset>
          <legend>对齐方式</legend>
          <div className="tab-stops__choices">
            {(Object.keys(alignments) as Stop["align"][]).map((key) => (
              <label key={key}>
                <input
                  type="radio"
                  name="tab-align"
                  checked={align === key}
                  onChange={() => setAlign(key)}
                />
                {alignments[key]}
              </label>
            ))}
          </div>
        </fieldset>
        <fieldset>
          <legend>引导符</legend>
          <div className="tab-stops__choices">
            {(Object.keys(leaders) as Stop["leader"][])
              .filter((key) => key !== "heavy" || leader === "heavy")
              .map((key) => (
                <label key={key}>
                  <input
                    type="radio"
                    name="tab-leader"
                    checked={leader === key}
                    onChange={() => setLeader(key)}
                  />
                  {leaders[key]}
                </label>
              ))}
          </div>
        </fieldset>
        <Preview
          stop={pending}
          interval={automatic.valid ? automatic.twips : interval}
        />
        {automatic.control}
        <small>
          自定义位置用于所选段落，默认制表位用于整篇文档。按 Tab 插入制表符。
        </small>
      </div>
      <footer className="paragraph-settings__footer">
        <Button className="tab-stops__start" onClick={() => replace([])}>
          全部清除
        </Button>
        {error && (
          <span role="alert">
            {full
              ? "最多 64 个制表位"
              : "位置为 0 至 1584 磅，默认间距须大于 0"}
          </span>
        )}
        <Button onClick={cancel}>取消</Button>
        <Button
          variant="primary"
          disabled={error}
          onClick={() =>
            apply(
              dirty || changed ? next : undefined,
              automatic.twips === interval ? undefined : automatic.twips,
            )
          }
        >
          确定
        </Button>
      </footer>
    </>
  );
}
