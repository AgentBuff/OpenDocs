import { useEffect, useRef, useState, type ReactNode } from "react";
import { createPortal } from "react-dom";
import { QRCodeCanvas } from "qrcode.react";
import { plugins, ids, type PluginView, type PluginId, saveHidden } from "./catalog.js";
import {
  chart,
  cloud,
  png,
  portrait,
  photoSizes,
  sticker,
  themes,
  ticker,
  type Palette,
  type ChartKind,
} from "./graphics.js";
import { keywordMatch, polishResume, wordCounts, type PluginOutput } from "./pluginText.js";

export interface PluginHost {
  artifactId: string;
  revision: number;
  anchor: string | null;
  read: () => string;
  insert: (output: PluginOutput, anchor: string) => Promise<boolean>;
}
interface StudioProps {
  initial: PluginView;
  host: PluginHost;
  enabled: boolean;
  hidden: PluginId[];
  setHidden: (ids: PluginId[]) => void;
  close: () => void;
}
export default function PluginStudio({ initial, host, enabled, hidden, setHidden, close }: StudioProps) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [view, setView] = useState(initial);
  const [query, setQuery] = useState("");
  const [warning, setWarning] = useState(false);
  const [busy, setBusy] = useState(false);
  const [origin] = useState(() => ({ anchor: host.anchor, revision: host.revision }));
  const manage = view === "manage",
    catalog = manage || view === "browse";
  const title = catalog ? (manage ? "管理插件" : "获取更多") : plugins[view][0];
  const visible = ids.filter((id) => plugins[id].join(" ").toLowerCase().includes(query.trim().toLowerCase()));
  const change = (next: PluginId[]) => {
    setHidden(next);
    setWarning(!saveHidden(next));
  };
  useEffect(() => {
    const el = dialog.current!;
    el.showModal();
    return () => el.close();
  }, []);
  return createPortal(
    <dialog
      ref={dialog}
      className="plugin-studio"
      aria-label={title}
      onCancel={(e) => {
        e.preventDefault();
        if (!busy) close();
      }}
      onKeyDown={(e) => e.stopPropagation()}
      onClick={(e) => e.stopPropagation()}
    >
      <header>
        <h2>{title}</h2>
        {!catalog && (
          <button type="button" onClick={() => setView("browse")} disabled={busy}>
            全部插件
          </button>
        )}
        <button type="button" className="plugin-close" disabled={busy} aria-label="关闭插件" onClick={close}>
          ×
        </button>
      </header>
      {catalog ? (
        <section className="plugin-library">
          <p>
            {manage
              ? "选择在开始和效率工具菜单显示的插件，偏好保存在此浏览器。"
              : "在本地处理内容。点击打开插件，无需另外安装。"}
          </p>
          <div className="plugin-tools">
            <input
              type="search"
              aria-label="搜索插件"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="搜索名称或功能"
            />
            {manage ? (
              <button type="button" disabled={!hidden.length} onClick={() => change([])}>
                全部显示
              </button>
            ) : (
              <button type="button" onClick={() => setView("manage")}>
                管理插件
              </button>
            )}
          </div>
          {warning && <p role="status">当前浏览器不允许保存偏好，此次更改只在当前窗口生效。</p>}
          <div className="plugin-grid">
            {visible.map((id) => (
              <button
                key={id}
                type="button"
                role={manage ? "switch" : undefined}
                aria-checked={manage ? !hidden.includes(id) : undefined}
                aria-label={plugins[id][0]}
                onClick={() =>
                  manage ? change(hidden.includes(id) ? hidden.filter((x) => x !== id) : [...hidden, id]) : setView(id)
                }
              >
                <span className="plugin-mark">{plugins[id][2]}</span>
                <span>
                  <b>{plugins[id][0]}</b>
                  <small>{plugins[id][1]}</small>
                </span>
                {manage && <span className="plugin-switch" aria-hidden="true" />}
              </button>
            ))}
          </div>
          {!visible.length && <p>没有匹配的插件，请换个关键词。</p>}
        </section>
      ) : (
        <Workspace
          key={view}
          id={view}
          read={host.read}
          enabled={enabled && !!origin.anchor && origin.revision === host.revision}
          busy={busy}
          setBusy={setBusy}
          close={close}
          insert={(output) => (origin.anchor ? host.insert(output, origin.anchor) : Promise.resolve(false))}
        />
      )}
    </dialog>,
    document.body,
  );
}

const faces = [
  ["😀", "开心 微笑"],
  ["😁", "高兴 大笑"],
  ["😂", "笑哭"],
  ["🥹", "感动"],
  ["🥰", "喜欢"],
  ["🤔", "思考"],
  ["😎", "酷"],
  ["👏", "鼓掌"],
  ["👍", "赞"],
  ["🙌", "庆祝"],
  ["🤝", "握手"],
  ["🙏", "感谢"],
  ["💡", "灵感"],
  ["🎉", "礼花"],
  ["🚀", "火箭"],
  ["❤️", "爱心"],
  ["🌟", "星星"],
  ["🏆", "冠军"],
  ["💪", "加油"],
  ["✅", "完成"],
];
const readTools = new Set<PluginId>(["match", "polish", "cloud"]);
interface WorkProps {
  id: PluginId;
  read: () => string;
  insert: (out: PluginOutput) => Promise<boolean>;
  enabled: boolean;
  busy: boolean;
  setBusy: (state: boolean) => void;
  close: () => void;
}
function Workspace({ id, read, insert, enabled, close, busy, setBusy }: WorkProps) {
  const [text, setText] = useState(() => (readTools.has(id) ? read() : ""));
  const [extra, setExtra] = useState("");
  const [first, setFirst] = useState(""),
    [second, setSecond] = useState("");
  const [theme, setTheme] = useState<Palette>("海蓝");
  const [kind, setKind] = useState<ChartKind>("柱形图");
  const [face, setFace] = useState("😀");
  const [file, setFile] = useState<File>();
  const [size, setSize] = useState<keyof typeof photoSizes>("一寸");
  const [zoom, setZoom] = useState(100),
    [x, setX] = useState(50),
    [y, setY] = useState(50);
  const [bg, setBg] = useState("#ffffff"),
    [tolerance, setTolerance] = useState(0),
    [delay, setDelay] = useState(50);
  const [result, setResult] = useState<PluginOutput>();
  const [preview, setPreview] = useState("");
  const [error, setError] = useState("");
  const [audioReady, setAudioReady] = useState(false);
  const [rendering, start] = useState(false);
  const qr = useRef<HTMLCanvasElement>(null);
  const pending = useRef<AbortController>();
  useEffect(() => () => pending.current?.abort(), []);
  useEffect(() => {
    if (!(result instanceof File)) return;
    const url = URL.createObjectURL(result);
    setPreview(url);
    return () => URL.revokeObjectURL(url);
  }, [result]);
  const reset = () => {
    setResult(undefined);
    setPreview("");
    setAudioReady(false);
    setError("");
  };
  const qrValid = text.trim().length > 0 && new TextEncoder().encode(text).length <= 1600;
  const build = async (signal: AbortSignal): Promise<PluginOutput> => {
    if (!text.trim() && !["audio", "photo", "sticker"].includes(id)) throw Error("请先填写内容");
    if (text.length > 100000) throw Error("请精简到 10 万字符以内");
    if (["contract", "polish"].includes(id) && text.trim().split(/\r\n?|\n/).length > 500)
      throw Error("每次最多插入 500 行正文");
    switch (id) {
      case "cloud":
        return cloud(text, extra, theme);
      case "chart":
        return chart(text, extra, kind, theme);
      case "qr":
        if (!qr.current || !qrValid) throw Error("请输入不超过 1600 字节的文本");
        return png(qr.current, "二维码");
      case "sticker":
        return sticker(face, text, theme);
      case "ticker":
        return ticker(text, theme, delay, signal);
      case "photo":
        if (!file || !/^image\/(jpeg|png|webp)$/.test(file.type)) throw Error("请选择 JPG、PNG 或 WebP 照片");
        return portrait(file, size, zoom, x, y, bg, tolerance);
      case "audio":
        if (!file || !/\.(mp3|wav|m4a|aac|oga|ogg|flac|opus)$/i.test(file.name) || !file.type.startsWith("audio/"))
          throw Error("请选择支持的音频文件");
        return file;
      case "contract":
        if (!first.trim() || !second.trim() || !extra.trim()) throw Error("请填写标题和双方名称");
        return { text: text.trim(), contract: { title: extra.trim(), first: first.trim(), second: second.trim() } };
      case "polish":
        return { text: polishResume(text) };
      case "match": {
        const { summary } = keywordMatch(text, extra);
        if (!summary) throw Error("请填写可供比对的岗位关键词");
        return { text: summary };
      }
    }
  };
  const generate = async () => {
    reset();
    start(true);
    const controller = new AbortController();
    pending.current = controller;
    try {
      const output = await build(controller.signal);
      if (!controller.signal.aborted) setResult(output);
    } catch (e) {
      setError(e instanceof Error ? e.message : "生成失败，请检查内容");
    } finally {
      start(false);
    }
  };
  const commit = async () => {
    if (!result || !enabled || busy) return;
    setBusy(true);
    try {
      if (!(await insert(result))) throw Error("无法插入，请检查文档状态、文件大小或编辑权限");
      close();
    } catch (e) {
      setError(e instanceof Error ? e.message : "插入失败，请重试");
    } finally {
      setBusy(false);
    }
  };
  const field = (
    title: string,
    value: string,
    change: (v: string) => void,
    placeholder = "",
    multi = false,
    limit = 2000,
  ) => {
    const attrs = { value, placeholder, maxLength: limit, "aria-label": title };
    return (
      <label>
        {title}
        {multi ? (
          <textarea {...attrs} rows={6} onChange={(e) => change(e.target.value)} />
        ) : (
          <input {...attrs} onChange={(e) => change(e.target.value)} />
        )}
      </label>
    );
  };
  const range = (title: string, value: number, set: (n: number) => void, min = 0, max = 100) => (
    <label>
      {title} · {value}
      <input
        aria-label={title}
        type="range"
        min={min}
        max={max}
        value={value}
        onChange={(e) => set(e.currentTarget.valueAsNumber)}
      />
    </label>
  );
  let form: ReactNode;
  switch (id) {
    case "cloud":
      form = (
        <>
          {field("词云文本", text, setText, "粘贴文本，重复次数越多字号越大", true, 100000)}
          {field("排除词", extra, setExtra, "多个词用空格分开")}
        </>
      );
      break;
    case "qr":
      form = (
        <>
          {field("网址或文本", text, setText, "输入要编码的内容", true)}
          <small>{new TextEncoder().encode(text).length} / 1600 字节</small>
          {qrValid && <QRCodeCanvas value={text} level="M" size={720} marginSize={4} ref={qr} hidden />}
        </>
      );
      break;
    case "ticker":
      form = (
        <>
          {field("滚动文字", text, setText, "输入弹幕内容", false, 36)}
          <label>
            滚动速度
            <select value={delay} onChange={(e) => setDelay(Number(e.target.value))}>
              <option value={80}>慢速</option>
              <option value={50}>标准</option>
              <option value={30}>快速</option>
            </select>
          </label>
        </>
      );
      break;
    case "sticker":
      form = (
        <>
          {field("搜索表情", extra, setExtra, "如 赞、鼓掌、加油")}
          <div className="plugin-faces">
            {faces
              .filter((f) => f.join("").includes(extra.trim()))
              .map(([emoji, name]) => (
                <button
                  type="button"
                  aria-label={name}
                  key={emoji}
                  aria-pressed={face === emoji}
                  onClick={() => {
                    reset();
                    setFace(emoji);
                  }}
                >
                  {emoji}
                </button>
              ))}
          </div>
          {field("贴纸文字", text, setText, "可选，最多十个字", false, 10)}
        </>
      );
      break;
    case "audio":
      form = (
        <>
          <label>
            选择音频
            <input type="file" accept="audio/*" onChange={(e) => setFile(e.target.files?.[0])} />
          </label>
          <small>支持 MP3、WAV、M4A、AAC、OGG、FLAC 和 Opus。确认插入后，文档读者可播放该文件。</small>
        </>
      );
      break;
    case "photo":
      form = (
        <>
          <label>
            选择照片
            <input
              type="file"
              accept="image/jpeg,image/png,image/webp"
              onChange={(e) => setFile(e.target.files?.[0])}
            />
          </label>
          <div className="plugin-pair">
            <label>
              规格
              <select value={size} onChange={(e) => setSize(e.target.value as typeof size)}>
                {Object.keys(photoSizes).map((k) => (
                  <option key={k}>{k}</option>
                ))}
              </select>
            </label>
            <label>
              底色
              <select value={bg} onChange={(e) => setBg(e.target.value)}>
                <option value="#ffffff">白色</option>
                <option value="#438edb">蓝色</option>
                <option value="#d62931">红色</option>
              </select>
            </label>
          </div>
          <small>{photoSizes[size].join(" × ")} 像素。纯色背景可提高换底容差，0 保留原背景。</small>
          {range("换底容差", tolerance, setTolerance, 0, 80)}
          {range("缩放", zoom, setZoom, 100, 300)}
          <div className="plugin-pair">
            {range("水平位置", x, setX)}
            {range("垂直位置", y, setY)}
          </div>
        </>
      );
      break;
    case "contract":
      form = (
        <>
          {field("合同标题", extra, setExtra)}
          <div className="plugin-pair">
            {field("甲方", first, setFirst)}
            {field("乙方", second, setSecond)}
          </div>
          {field("合同正文", text, setText, "填写双方约定的内容", true, 100000)}
          <small>仅排版并添加两个手写签名区。未接入身份核验、电子认证或第三方签约服务。</small>
        </>
      );
      break;
    case "polish":
    case "match":
      form = (
        <>
          {field("简历文本", text, setText, "粘贴简历内容", true, 100000)}
          {id === "match" ? (
            <>
              {field("岗位要求", extra, setExtra, "用空格或换行分隔关键词", true, 5000)}
              <small>按出现频率取前 80 个不同词，计算字面覆盖率。</small>
            </>
          ) : (
            <small>统一项目符号和空格，精简部分第一人称开头。插入副本，保留原文。</small>
          )}
        </>
      );
      break;
    case "chart":
      form = (
        <>
          {field("图表标题", extra, setExtra, "可选", false, 36)}
          <label>
            图表类型
            <select value={kind} onChange={(e) => setKind(e.target.value as ChartKind)}>
              {["柱形图", "折线图", "环形图"].map((k) => (
                <option key={k}>{k}</option>
              ))}
            </select>
          </label>
          {field("图表数据", text, setText, "一月,35\n二月,58\n三月,42", true)}
          <small>每行名称和数值用逗号或制表符分隔，最多 12 行。图表以图片插入。</small>
        </>
      );
      break;
  }
  return (
    <>
      <div className="plugin-layout">
        <fieldset disabled={rendering || busy} onChangeCapture={reset}>
          {form}
          {["chart", "cloud", "ticker", "sticker"].includes(id) && (
            <label>
              配色
              <select value={theme} onChange={(e) => setTheme(e.target.value as Palette)}>
                {Object.keys(themes).map((k) => (
                  <option key={k}>{k}</option>
                ))}
              </select>
            </label>
          )}
          <button type="button" className="plugin-generate" onClick={generate}>
            {rendering ? "正在生成…" : id === "audio" ? "试听" : "生成预览"}
          </button>
        </fieldset>
        <div className="plugin-result" aria-live="polite">
          {!result ? (
            <p>{plugins[id][1]}</p>
          ) : result instanceof File ? (
            preview &&
            (id === "audio" ? (
              <>
                <audio
                  src={preview}
                  controls
                  preload="metadata"
                  onLoadedMetadata={() => setAudioReady(true)}
                  onError={() => setError("此音频无法播放，请更换文件")}
                />
                <small>{result.name}</small>
              </>
            ) : (
              <>
                <img src={preview} alt={plugins[id][0] + "预览"} />
                {id === "cloud" && (
                  <small>
                    {wordCounts(text, extra, 6)
                      .map((w) => w.word + " × " + w.count)
                      .join("　")}
                  </small>
                )}
              </>
            ))
          ) : (
            <article>
              {result.contract && (
                <>
                  <h3>{result.contract.title}</h3>
                  <p>
                    甲方：{result.contract.first}
                    <br />
                    乙方：{result.contract.second}
                  </p>
                </>
              )}
              {result.text}
              {result.contract && <p>甲方签名区　　乙方签名区</p>}
            </article>
          )}
        </div>
      </div>
      <footer>
        <span role="status">{error || (!enabled ? "当前无法插入，请检查编辑权限或重新打开插件。" : "")}</span>
        {result instanceof File && preview && id !== "audio" && (
          <a href={preview} download={result.name}>
            下载{result.type === "image/gif" ? " GIF" : " PNG"}
          </a>
        )}
        <button
          type="button"
          className="plugin-apply"
          disabled={!enabled || !result || busy || rendering || (id === "audio" && !audioReady)}
          onClick={commit}
        >
          {busy ? "插入中…" : "插入文档"}
        </button>
      </footer>
    </>
  );
}
