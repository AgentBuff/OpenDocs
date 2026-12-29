import { useEffect, useState, useRef } from "react";
import { diagramFrame, type SceneElement, type DiagramFrame } from "@open-office/schema/artifact";
import type { SemanticCommandInput } from "@open-office/sdk";
import { diagramCommands, newPage, newPool } from "./diagram.js";
import { strAttr, isLocked } from "./whiteboardTypes.js";

type Props = {
  elements: SceneElement[];
  byId: ReadonlyMap<string, SceneElement>;
  parents: ReadonlyMap<string, SceneElement>;
  selected?: string;
  revision: number;
  create: boolean;
  update: boolean;
  submit: (commands: SemanticCommandInput[]) => Promise<boolean>;
  locate: (id: string) => void;
  download: (format: "png" | "svg" | "pdf", id?: string) => void;
  notice: (text: string) => void;
};
export function WhiteboardDiagram(props: Props) {
  const { byId, selected, elements, locate, download } = props;
  const items = elements.filter((el) => diagramFrame(el));
  const [open, setOpen] = useState(items.length > 0);
  const [current, setCurrent] = useState("");
  const [draft, setDraft] = useState<{ el: SceneElement; revision: number }>();
  const [pending, setPending] = useState("");
  useEffect(() => {
    if (selected && byId.get(selected)?.attrs.diagram) setCurrent(selected);
  }, [selected, byId]);
  useEffect(() => {
    if (pending && byId.has(pending)) {
      locate(pending);
      setPending("");
    }
  }, [pending, byId, locate]);
  const active = items.find((i) => i.id === current) ?? items[0];
  const page = active && diagramFrame(active)?.kind === "page" ? active : undefined;
  function edit(action: "page" | "pool" | "edit") {
    try {
      const el = action === "page" ? newPage(elements) : action === "pool" ? newPool(elements, page) : active;
      if (el) setDraft({ el, revision: props.revision });
    } catch (err) {
      props.notice((err as Error).message);
    }
  }
  return (
    <>
      <button type="button" aria-expanded={open} onClick={() => setOpen(!open)}>
        流程图工具
      </button>
      {open && (
        <div
          role="toolbar"
          aria-label="流程图工具栏"
          className="wb-diagram-tools"
          onKeyDown={(e) => e.stopPropagation()}
        >
          <button type="button" disabled={!props.create} onClick={() => edit("page")}>
            新建页面
          </button>
          <button type="button" disabled={!props.create} onClick={() => edit("pool")}>
            插入泳池
          </button>
          {active && (
            <>
              <select
                aria-label="流程图分区"
                value={active.id}
                onChange={(e) => {
                  setCurrent(e.target.value);
                  locate(e.target.value);
                }}
              >
                {items.map((item) => (
                  <option key={item.id} value={item.id}>
                    {strAttr(item, "title")}
                  </option>
                ))}
              </select>
              <button type="button" onClick={() => locate(active.id)}>
                定位分区
              </button>
              <button type="button" onClick={() => edit("edit")} disabled={!props.update || isLocked(active)}>
                {page ? "页面设置" : "编辑泳道"}
              </button>
              {page &&
                (["png", "svg", "pdf"] as const).map((format) => (
                  <button type="button" key={format} onClick={() => download(format, page.id)}>
                    本页 {format.toUpperCase()}
                  </button>
                ))}
            </>
          )}
          <button type="button" onClick={() => download("pdf")}>
            全部页面 PDF
          </button>
        </div>
      )}
      {draft && (
        <DiagramSettings
          initial={draft.el}
          close={() => setDraft(undefined)}
          apply={async (el, order) => {
            if (draft.revision !== props.revision) throw new Error("画布已更新，请重新打开设置");
            if (!(await props.submit(diagramCommands(el, order, byId, props.parents))))
              throw new Error("未能保存，请检查编辑权限或同步状态");
            setCurrent(el.id);
            setPending(el.id);
            setDraft(undefined);
          }}
        />
      )}
    </>
  );
}
const sizes = [
  [1123, 794, "A4"],
  [1587, 1123, "A3"],
  [1056, 816, "Letter"],
  [1280, 720, "16∶9"],
] as const;
function DiagramSettings({
  initial,
  apply,
  close,
}: {
  initial: SceneElement;
  apply: (el: SceneElement, order: number[]) => Promise<void>;
  close: () => void;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  useEffect(() => {
    ref.current?.showModal();
  }, []);
  const config = diagramFrame(initial)!;
  const [title, setTitle] = useState(strAttr(initial, "title"));
  const [fill, setFill] = useState(strAttr(initial, "fill"));
  const [vertical, setVertical] = useState(config.kind === "pool" && config.vertical);
  const [grid, setGrid] = useState(config.kind === "page" ? config.grid : "none");
  const [width, setWidth] = useState(initial.transform.width);
  const [height, setHeight] = useState(initial.transform.height);
  const [lanes, setLanes] = useState(() =>
    config.kind === "pool" ? config.lanes.map((name, from) => ({ name, from })) : [],
  );
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const page = config.kind === "page";
  const swap = (i: number, j: number) => {
    const copy = lanes.slice();
    copy.splice(j, 0, ...copy.splice(i, 1));
    setLanes(copy);
  };
  return (
    <dialog
      className="wb-diagram-settings"
      ref={ref}
      aria-label={page ? "页面设置" : "泳池设置"}
      onCancel={(e) => {
        e.preventDefault();
        if (!busy) close();
      }}
      onKeyDown={(e) => e.stopPropagation()}
    >
      <form
        onSubmit={async (e) => {
          e.preventDefault();
          if (!title.trim()) {
            setError("请输入名称");
            return;
          }
          const diagram: DiagramFrame = page
            ? { kind: "page", grid }
            : { kind: "pool", vertical, lanes: lanes.map((row) => row.name.trim()) };
          setBusy(true);
          try {
            await apply(
              {
                ...initial,
                transform: { ...initial.transform, width, height },
                attrs: { ...initial.attrs, title: title.trim(), fill, diagram },
              },
              lanes.map((row) => row.from),
            );
          } catch (err) {
            setBusy(false);
            setError((err as Error).message);
          }
        }}
      >
        <h3>{page ? "页面设置" : "泳池设置"}</h3>
        <label>
          名称
          <input required maxLength={80} value={title} onChange={(e) => setTitle(e.target.value)} />
        </label>
        {page && (
          <label>
            纸张尺寸
            <select
              value={
                sizes.find(([w, h]) => Math.max(width, height) === w && Math.min(width, height) === h)?.[2] ?? ""
              }
              onChange={(e) => {
                const size = sizes.find((s) => s[2] === e.target.value);
                if (!size) return;
                setWidth(width >= height ? size[0] : size[1]);
                setHeight(width >= height ? size[1] : size[0]);
              }}
            >
              <option value="" disabled>
                自定义
              </option>
              {sizes.map(([, , name]) => (
                <option key={name}>{name}</option>
              ))}
            </select>
          </label>
        )}
        <label>
          {page ? "页面方向" : "泳道方向"}
          <select
            value={(page ? width < height : vertical) ? "vertical" : "horizontal"}
            onChange={(e) => {
              if (page) {
                setWidth(height);
                setHeight(width);
              } else setVertical(e.target.value === "vertical");
            }}
          >
            <option value="horizontal">横向</option>
            <option value="vertical">纵向</option>
          </select>
        </label>
        <label>
          宽度 (px)
          <input
            type="number"
            required
            min={180}
            max={8192}
            step="any"
            value={width || ""}
            onChange={(e) => setWidth(Number(e.target.value))}
          />
        </label>
        <label>
          高度 (px)
          <input
            type="number"
            required
            min={128}
            max={8192}
            step="any"
            value={height || ""}
            onChange={(e) => setHeight(Number(e.target.value))}
          />
        </label>
        <label>
          背景颜色
          <input
            type="color"
            value={/^#[a-f0-9]{6}$/i.test(fill) ? fill : "#ffffff"}
            onChange={(e) => setFill(e.target.value)}
          />
        </label>
        {page ? (
          <label>
            页面网格
            <select value={grid} onChange={(e) => setGrid(e.target.value as typeof grid)}>
              <option value="dots">点阵</option>
              <option value="squares">方格</option>
              <option value="none">无网格</option>
            </select>
          </label>
        ) : (
          <section>
            {lanes.map(({ name }, i) => (
              <div className="wb-lane-row" key={i}>
                <input
                  required
                  aria-label={"泳道名称 " + (i + 1)}
                  value={name}
                  maxLength={48}
                  onChange={(e) =>
                    setLanes(lanes.map((row, n) => (i === n ? { ...row, name: e.target.value } : row)))
                  }
                />
                <button
                  type="button"
                  aria-label={"前移泳道 " + (i + 1)}
                  disabled={!i}
                  onClick={() => swap(i, i - 1)}
                >
                  ↑
                </button>
                <button
                  type="button"
                  aria-label={"后移泳道 " + (i + 1)}
                  disabled={i === lanes.length - 1}
                  onClick={() => swap(i, i + 1)}
                >
                  ↓
                </button>
                <button
                  type="button"
                  aria-label={"删除泳道 " + (i + 1)}
                  disabled={lanes.length === 1}
                  onClick={() => setLanes(lanes.filter((_, n) => n !== i))}
                >
                  删除
                </button>
              </div>
            ))}
            <button
              type="button"
              disabled={lanes.length >= 32}
              onClick={() => setLanes([...lanes, { name: "泳道 " + (lanes.length + 1), from: -1 }])}
            >
              添加泳道
            </button>
          </section>
        )}
        {error && <div role="alert">{error}</div>}
        <footer>
          <button type="button" disabled={busy} onClick={close}>
            取消
          </button>
          <button disabled={busy} type="submit">
            应用设置
          </button>
        </footer>
      </form>
    </dialog>
  );
}
