import { PresentationImage } from "./PresentationImage.js";
import { authFetch } from "../auth/index.js";
import { SceneReviewButton, SceneReviewPanel, useSlideReviews, slideAddress, type SlidePoint, type ReaderAccess } from "../reviews/SceneReviews.js";
import { SlideNavigation } from "./SlideNavigation.js";
import { PresentationLinkCard } from "./PresentationLinks.js";
import { Select } from "@open-office/ui";
import { cellVerticalAlignment, PresentationRichText, PresentationTextFrame } from "./PresentationRichText.js";
import { useCallback, useEffect, useRef, useState, type CSSProperties } from "react";

import { OpenOfficeSdk } from "@open-office/sdk";
import { PresentationChartSvg } from "./PresentationChartSvg.js";
import type { ColorRef, PresentationV5Node, PresentationV5Transform } from "@open-office/schema";
import type { PresentationDeckProjection, PresentationSlideOutlineItem, PresentationSlideProjection } from "@open-office/schema/api";

import { loadPresentationOutline } from "./loadPresentationOutline.js";
import {
  advancePlaybackClock,
  initialPlaybackState,
  maxPlaybackStep,
  nextPlaybackState,
  nodePlaybackFrame,
  normalizePlaybackCursor,
  playbackStepDuration,
  playbackSlideIndex,
  playbackStepForCursor,
  previousPlaybackState,
  restartPlaybackState,
  seekPlaybackState,
  setPlaybackStatus,
  type NodePlaybackFrame,
  type PlaybackState,
} from "./playback-state.js";
import { parsePresenterMessage, presenterChannelName, type PresenterCursorMessage } from "./presenter-session.js";
import type { PresentationLaunch } from "./usePresentationLauncher.js";
import { endpointPoint, paintColor, presentationPaintOrder, slideBackgroundCss } from "./presentationGeometry.js";

const sdk = new OpenOfficeSdk({ fetcher: authFetch });

type PlaybackProjection = {
  readonly revision: number;
  readonly deck: PresentationDeckProjection;
  readonly outline: readonly PresentationSlideOutlineItem[];
  readonly slides: readonly PresentationSlideProjection[];
};

type PlaybackLaunch = PresentationLaunch | { readonly mode: "audience"; readonly sessionId: string };

async function loadPlaybackProjection(artifactId: string, mode: PlaybackLaunch["mode"]): Promise<PlaybackProjection> {
  const [deck, outline] = await Promise.all([
    sdk.presentation(artifactId),
    loadPresentationOutline(sdk, artifactId, 500, 512_000),
  ]);
  const items = outline.items;
  const slideEnvelopes = await Promise.all(items.map(async (item) => sdk.presentationSlide(artifactId, item.slideId, {
    // Only the presenter console renders speaker notes.
    include: mode === "presenter" ? ["nodes", "notes", "timeline"] : ["nodes", "timeline"],
    maxBytes: 512_000,
  })));
  const revisions = new Set([deck.revision, outline.revision, ...slideEnvelopes.map((envelope) => envelope.revision)]);
  if (revisions.size !== 1) throw new Error("演示文稿在加载播放投影时发生更新，请重新进入播放。");
  return { revision: deck.revision, deck: deck.data, outline: items, slides: slideEnvelopes.map(item => item.data) };
}

/**
 * Single-window playback pins the complete editor snapshot at launch.
 * Separate presenter and audience windows load revision-checked projections
 * independently so speaker notes never travel to the audience window.
 */
export function PresentationPlayback({ artifactId, title, launch, onExit, local, reader }: {
  reader?: ReaderAccess;
  artifactId: string;
  title: string;
  launch: PlaybackLaunch;
  onExit: () => void;
  local?: PlaybackProjection;
}) {
  const initial = useRef(launch.mode === "single" ? local : undefined);
  const [projection, setProjection] = useState<PlaybackProjection | null>(null);
  const [state, setState] = useState<PlaybackState>(initialPlaybackState);
  const [error, setError] = useState<string | null>(null);
  const [audienceConnected, setAudienceConnected] = useState(false);
  const [sessionElapsedMs, setSessionElapsedMs] = useState(0);
  const [refreshVersion, setRefreshVersion] = useState(0);
  const [refreshError, setRefreshError] = useState("");
  const [highlight, setHighlight] = useState<SlidePoint>();
  const clearHighlight = useCallback(() => setHighlight(undefined), []);
  const [laserOn, setLaserOn] = useState(false);
  const [laserPos, setLaserPos] = useState<{ x: number; y: number } | null>(null);
  const stateRef = useRef(state);
  const presenterChannelRef = useRef<BroadcastChannel | null>(null);
  stateRef.current = state;

  useEffect(() => {
    let cancelled = false;
    void (async () => {
      const source = initial.current ?? await loadPlaybackProjection(artifactId, launch.mode);
      if (!cancelled) {
        const slides = source.slides.map(data => ({ ...data, nodes: presentationPaintOrder(data.nodes ?? []) }));
        setProjection({ ...source, slides });
        setRefreshError("");
        if (refreshVersion && slides.some(slide => slide.slideId === stateRef.current.slideId)) {
          setState(cursor => ({ ...cursor, cueId: null, elapsedMs: 0, status: "paused" }));
          return;
        }
        const startIdx = "startSlideIndex" in launch && typeof launch.startSlideIndex === "number"
          ? Math.max(0, Math.min(slides.length - 1, launch.startSlideIndex))
          : 0;
        const init = initialPlaybackState(slides as never);
        if (startIdx > 0 && slides[startIdx]) {
          setState({ ...init, slideId: slides[startIdx]!.slideId, cueId: null, elapsedMs: 0, status: "playing" });
        } else {
          setState(init);
        }
      }
    })().catch((reason: unknown) => {
      if (cancelled) return;
      const report = refreshVersion ? setRefreshError : setError;
      report(reason instanceof Error ? reason.message : String(reason));
    });
    return () => { cancelled = true; };
  }, [artifactId, launch.mode, refreshVersion]);

  const currentIndex = projection ? playbackSlideIndex(projection.slides as never, state) : 0;
  const current = projection?.slides[currentIndex] ?? null;
  const reducedMotion = useReducedMotion();
  const next = useCallback(() => projection && setState((currentState) => nextPlaybackState(projection.slides as never, currentState)), [projection]);
  const previous = useCallback(() => projection && setState((currentState) => previousPlaybackState(projection.slides as never, currentState)), [projection]);

  useEffect(() => {
    if (!current || state.status !== "playing" || launch.mode === "audience") return;
    let frameId = 0;
    let previousTime = performance.now();
    const tick = (time: number) => {
      const delta = time - previousTime;
      previousTime = time;
      setState((cursor) => advancePlaybackClock(current as never, cursor, reducedMotion ? Number.MAX_SAFE_INTEGER : delta));
      frameId = window.requestAnimationFrame(tick);
    };
    frameId = window.requestAnimationFrame(tick);
    return () => window.cancelAnimationFrame(frameId);
  }, [current, launch.mode, reducedMotion, state.status]);

  useEffect(() => {
    if (launch.mode !== "presenter") return;
    const startedAt = performance.now();
    const update = () => setSessionElapsedMs(Math.max(0, Math.round(performance.now() - startedAt)));
    update();
    const timer = window.setInterval(update, 1_000);
    return () => window.clearInterval(timer);
  }, [launch.mode]);

  useEffect(() => {
    if (launch.mode === "single" || !projection || typeof BroadcastChannel === "undefined") return;
    const channel = new BroadcastChannel(presenterChannelName(launch.sessionId));
    presenterChannelRef.current = channel;
    const publish = () => channel.postMessage(cursorMessage(launch.sessionId, artifactId, projection.revision, stateRef.current));
    channel.onmessage = (event) => {
      const message = parsePresenterMessage(event.data);
      if (!message || message.sessionId !== launch.sessionId || message.artifactId !== artifactId) return;
      if (launch.mode === "presenter" && message.type === "hello") {
        setAudienceConnected(true);
        publish();
      } else if (launch.mode === "audience" && message.type === "cursor" && message.revision === projection.revision) {
        const cursor = normalizePlaybackCursor(projection.slides as never, message.cursor);
        if (cursor) setState(cursor);
      }
    };
    if (launch.mode === "audience") channel.postMessage({ version: 1, type: "hello", sessionId: launch.sessionId, artifactId });
    return () => {
      presenterChannelRef.current = null;
      channel.close();
    };
  }, [artifactId, launch, projection]);

  useEffect(() => {
    if (launch.mode !== "presenter" || !projection || typeof BroadcastChannel === "undefined") return;
    presenterChannelRef.current?.postMessage(cursorMessage(launch.sessionId, artifactId, projection.revision, state));
  }, [artifactId, launch, projection, state]);

  useEffect(() => {
    const keyboard = (event: KeyboardEvent) => {
      if (event.defaultPrevented || event.altKey || event.ctrlKey || event.metaKey) return;
      if (launch.mode !== "audience" && ["ArrowRight", "ArrowDown", "PageDown", " ", "Enter"].includes(event.key)) { event.preventDefault(); next(); }
      if (launch.mode !== "audience" && ["ArrowLeft", "ArrowUp", "PageUp", "Backspace"].includes(event.key)) { event.preventDefault(); previous(); }
      if (event.key === "l" || event.key === "L") setLaserOn((v) => !v);
      if (event.key === "Escape") onExit();
    };
    window.addEventListener("keydown", keyboard);
    return () => window.removeEventListener("keydown", keyboard);
  }, [launch.mode, next, onExit, previous]);

  const toggleFullscreen = useCallback(() => {
    if (document.fullscreenElement) {
      void document.exitFullscreen().catch(() => undefined);
    } else {
      void document.documentElement.requestFullscreen?.().catch(() => undefined);
    }
  }, []);

  if (error) return <main className="presentation-playback presentation-playback--error" role="alert"><p>{error}</p><button type="button" onClick={onExit}>返回编辑</button></main>;
  if (projection && !projection.slides.length) return <main className="presentation-playback presentation-playback--error"
    aria-label={`${title || "演示文稿"}播放视图`}>
    <p>此演示文稿暂无幻灯片</p><button type="button" onClick={onExit}>退出播放 Esc</button>
  </main>;
  if (!projection || !current) return <main className="presentation-playback" aria-live="polite">正在加载演示文稿…</main>;
  const ratio = projection.deck.pageSpec.width / projection.deck.pageSpec.height;
  const marked = highlight?.slideId === current.slideId ? current.nodes?.find(node => node.id === highlight.objectId) : null;
  const stepDuration = playbackStepDuration(current as never, state);
  const transitionStyle = playbackTransitionStyle(current, state, reducedMotion);
  const slideBg = slideBackgroundCss(current.background) ?? "#ffffff";
  const nextSlide = projection.slides[currentIndex + 1] ?? null;
  const nextBg = slideBackgroundCss(nextSlide?.background) ?? "#ffffff";

  return (
    <SlideNavigation.Provider value={{ slides: projection.outline, index: currentIndex,
      jump: slideId => setState({ slideId, cueId: null, elapsedMs: 0, status: "playing" }) }}>
    <main className={`presentation-playback presentation-playback--${launch.mode}`} aria-label={`${title || "演示文稿"}播放视图`}>
      {launch.mode !== "audience" && (
        <header className="presentation-playback__header">
          <strong>{title || "未命名演示文稿"}</strong>
          <span aria-live="polite">第 {currentIndex + 1} / {projection.slides.length} 张</span>
          <div className="presentation-playback__header-tools">
            {refreshError && <span role="alert">{refreshError}</span>}
            {reader && <PlaybackReviews reload={() => setRefreshVersion(v => v + 1)} reader={reader} id={artifactId} projection={projection} current={current}
              locate={point => {
                setHighlight(point);
                setState({ slideId: point.slideId, cueId: null, elapsedMs: 0, status: "paused" });
              }} clear={clearHighlight} />}
            <button
              type="button"
              className={laserOn ? "is-active" : ""}
              aria-pressed={laserOn}
              onClick={() => setLaserOn((v) => !v)}
            >
              激光笔 {laserOn ? "开" : "关"}
            </button>
            <button type="button" onClick={toggleFullscreen}>全屏</button>
            <button type="button" onClick={onExit}>退出播放 Esc</button>
          </div>
        </header>
      )}
      {launch.mode === "single" && launch.popupBlocked && (
        <p className="presentation-playback__popup-warning" role="alert">浏览器阻止了观众窗口，已切换为单窗口播放。</p>
      )}
      <div className="presentation-playback__body">
        <section className="presentation-playback__viewport">
          <div
            className={`presentation-playback__slide${laserOn ? " has-laser" : ""}`}
            style={{ aspectRatio: ratio, background: slideBg, ...transitionStyle }}
            onClick={launch.mode === "audience" ? undefined : next}
            onPointerMove={(event) => {
              if (!laserOn) return;
              const rect = event.currentTarget.getBoundingClientRect();
              setLaserPos({
                x: ((event.clientX - rect.left) / Math.max(1, rect.width)) * 100,
                y: ((event.clientY - rect.top) / Math.max(1, rect.height)) * 100,
              });
            }}
            onPointerLeave={() => setLaserPos(null)}
            role="group"
            aria-label={launch.mode === "audience" ? "观众幻灯片" : "当前幻灯片，点击播放下一步"}
          >
            {(current.nodes ?? []).filter((node) => node.visible).map((node) => (
              <PlaybackNode
                key={node.id}
                node={node}
                allNodes={current.nodes ?? []}
                frame={nodePlaybackFrame(current as never, state, node.id)}
                reducedMotion={reducedMotion}
                artifactId={artifactId}
                pageWidth={projection.deck.pageSpec.width}
                pageHeight={projection.deck.pageSpec.height}
              />
            ))}
            {marked && <div aria-label="评论对象" style={{
              ...transformStyle(marked.transform, 1, projection.deck.pageSpec.width, projection.deck.pageSpec.height,
                { visible: true, opacity: 1, translateXPercent: 0 }),
              position: "absolute", outline: "3px solid #377cf5", outlineOffset: 3, pointerEvents: "none",
            }} />}
            {laserOn && laserPos && (
              <span
                className="presentation-playback__laser"
                style={{ left: `${laserPos.x}%`, top: `${laserPos.y}%` }}
                aria-hidden="true"
              />
            )}
          </div>
        </section>
        {launch.mode === "presenter" && (
          <aside className="presentation-playback__presenter" aria-label="演讲者控制台">
            <div><span>放映计时</span><strong>{formatClock(sessionElapsedMs)}</strong></div>
            <div><span>观众窗口</span><strong>{audienceConnected && !launch.audienceWindow.closed ? "已连接" : "等待连接"}</strong></div>
            <section><h2>演讲者备注</h2><p>{current.notes || "此页没有备注"}</p></section>
            <section>
              <h2>下一张</h2>
              {nextSlide ? (
                <>
                  <div className="presentation-playback__next-slide" style={{ aspectRatio: ratio, background: nextBg }} aria-label="下一张幻灯片预览">
                    {(nextSlide.nodes ?? []).filter((node) => node.visible).map((node) => (
                      <PlaybackNode
                        key={node.id}
                        node={node}
                        allNodes={nextSlide.nodes ?? []}
                        frame={nodePlaybackFrame(nextSlide as never, { cueId: null, elapsedMs: playbackStepDuration(nextSlide as never, 0) }, node.id)}
                        reducedMotion
                        artifactId={artifactId}
                        pageWidth={projection.deck.pageSpec.width}
                        pageHeight={projection.deck.pageSpec.height}
                      />
                    ))}
                  </div>
                  <p>{projection.outline[currentIndex + 1]?.name || "未命名幻灯片"}</p>
                </>
              ) : (
                <p>演示结束</p>
              )}
            </section>
          </aside>
        )}
      </div>
      {launch.mode !== "audience" && (
        <footer className="presentation-playback__controls" aria-label="播放控制">
          <button type="button" onClick={previous} disabled={currentIndex === 0 && state.cueId === null}>上一页</button>
          <button type="button" onClick={() => setState(restartPlaybackState(projection.slides as never))}>从头播放</button>
          <button type="button" onClick={() => setState((cursor) => setPlaybackStatus(cursor, cursor.status === "playing" ? "paused" : "playing"))}>{state.status === "playing" ? "暂停" : "继续"}</button>
          <label className="presentation-playback__seek">
            当前动画
            <input
              aria-label="当前动画进度"
              type="range"
              min="0"
              max={Math.max(1, stepDuration)}
              value={Math.min(state.elapsedMs, Math.max(1, stepDuration))}
              onChange={(event) => setState((cursor) => setPlaybackStatus(seekPlaybackState(cursor, Number(event.target.value)), "paused"))}
            />
          </label>
          <Select
            inline
            size="sm"
            aria-label="跳转幻灯片"
            className="presentation-playback__jump"
            value={currentIndex}
            onChange={(event) => {
              const target = projection.slides[Number(event.target.value)];
              if (target) setState({ slideId: target.slideId, cueId: null, elapsedMs: 0, status: "playing" });
            }}
          >
            {projection.outline.map((item, idx) => (
              <option key={item.slideId} value={idx}>
                {idx + 1}. {item.name || `幻灯片 ${idx + 1}`}
              </option>
            ))}
          </Select>
          <button type="button" onClick={next} disabled={currentIndex === projection.slides.length - 1 && playbackStepForCursor(current as never, state) >= maxPlaybackStep(current as never)}>下一页</button>
        </footer>
      )}
    </main>
    </SlideNavigation.Provider>
  );
}

function cursorMessage(sessionId: string, artifactId: string, revision: number, cursor: PlaybackState): PresenterCursorMessage {
  return { version: 1, type: "cursor", sessionId, artifactId, revision, cursor };
}

function formatClock(milliseconds: number): string {
  const totalSeconds = Math.floor(milliseconds / 1_000);
  const minutes = Math.floor(totalSeconds / 60);
  const seconds = totalSeconds % 60;
  return `${String(minutes).padStart(2, "0")}:${String(seconds).padStart(2, "0")}`;
}

export function PlaybackNode({
  node,
  allNodes,
  frame,
  reducedMotion,
  artifactId,
  pageWidth,
  pageHeight,
}: {
  node: PresentationV5Node;
  allNodes: readonly PresentationV5Node[];
  frame?: NodePlaybackFrame;
  reducedMotion: boolean;
  artifactId: string;
  pageWidth: number;
  pageHeight: number;
}) {
  const style = transformStyle(node.transform, node.opacity, pageWidth, pageHeight, frame ? playbackNodeEffectStyle(frame, reducedMotion) : { visible: true, opacity: 1, translateXPercent: 0 });
  if (node.kind.type === "group") return null;
  if (node.kind.type === "text") {
    const tf = node.kind.data.frame;
    return (
      <PresentationTextFrame
        className="presentation-playback__node presentation-playback__text"
        body={tf.body}
        pointScale={`${(12700 / pageWidth) * 100}cqw`}
        autoFit={tf.autoFit}
        verticalAlign={tf.verticalAlign}
        padding={`${(tf.padding.top / pageWidth) * 100}cqw ${(tf.padding.right / pageWidth) * 100}cqw ${(tf.padding.bottom / pageWidth) * 100}cqw ${(tf.padding.left / pageWidth) * 100}cqw`}
        style={{ ...style, fontSize: `${(12 * 12700 / pageWidth) * 100}cqw` }}
      />
    );
  }
  if (node.kind.type === "embed") {
    return <div className="presentation-playback__node" style={style}>
      <PresentationLinkCard tooltip={node.kind.data.tooltip} source={node.kind.data.source} name={node.name} artifactId={artifactId} playback />
    </div>;
  }
  if (node.kind.type === "image") {
    return (
      <div className="presentation-playback__node presentation-playback__image" style={style}>
        <PresentationImage image={node.kind.data} altText={node.altText} artifactId={artifactId} />
      </div>
    );
  }
  if (node.kind.type === "shape") {
    const strokeCol = colorCss(node.kind.data.style.stroke?.color ?? null);
    if (node.kind.data.geometry === "line" || node.kind.data.geometry === "arrow") {
      const col = strokeCol === "transparent" ? "#2458d3" : strokeCol;
      return (
        <svg className="presentation-playback__node" style={style} viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden="true">
          <line x1="0" y1="50" x2={node.kind.data.geometry === "arrow" ? "92" : "100"} y2="50" stroke={col} strokeWidth="6" />
          {node.kind.data.geometry === "arrow" && <polygon points="100,50 86,36 86,64" fill={col} />}
        </svg>
      );
    }
    return (
      <div
        className={`presentation-playback__node presentation-playback__shape presentation-playback__shape--${node.kind.data.geometry}`}
        style={{
          ...style,
          background: colorCss(node.kind.data.style.fill.type === "solid" ? node.kind.data.style.fill.value : null),
          borderColor: strokeCol,
          borderStyle: node.kind.data.style.stroke ? "solid" : "none",
          borderWidth: node.kind.data.style.stroke?.width ?? 0,
        }}
      />
    );
  }
  if (node.kind.type === "table") {
    return (
      <div
        className="presentation-playback__node presentation-playback__table"
        style={{ ...style, gridTemplateColumns: `repeat(${node.kind.data.columns}, minmax(0, 1fr))`, gridTemplateRows: `repeat(${node.kind.data.rows}, minmax(0, 1fr))` }}
      >
        {node.kind.data.cells.map((cell) => (
          <div
            key={`${cell.row}:${cell.column}`}
            style={{
              gridColumn: `${cell.column + 1} / span ${cell.columnSpan}`,
              gridRow: `${cell.row + 1} / span ${cell.rowSpan}`,
              fontSize: `${(12 * 12700 / pageWidth) * 100}cqw`,
              background: paintColor(cell.style.fill) ?? "#ffffff",
              textAlign: cell.style.horizontalAlign,
              alignContent: cellVerticalAlignment(cell.style.verticalAlign),
            }}
          >
            <PresentationRichText cellAlign={cell.style.horizontalAlign} body={cell.content} pointScale={`${(12700 / pageWidth) * 100}cqw`} />
          </div>
        ))}
      </div>
    );
  }
  if (node.kind.type === "chart") {
    return (
      <div className="presentation-playback__node presentation-playback__chart" style={style}>
        <PresentationChartSvg spec={node.kind.data.spec} />
      </div>
    );
  }
  if (node.kind.type === "connector") {
    const start = endpointPoint(node.kind.data.start, allNodes, {});
    const end = endpointPoint(node.kind.data.end, allNodes, {});
    return (
      <svg
        className="presentation-playback__node"
        style={{ left: 0, top: 0, width: "100%", height: "100%", pointerEvents: "none", opacity: node.opacity }}
        viewBox={`0 0 ${pageWidth} ${pageHeight}`}
        aria-hidden="true"
      >
        <line x1={start.x} y1={start.y} x2={end.x} y2={end.y} stroke="#405a7d" strokeWidth={24000} />
      </svg>
    );
  }
  return <div className="presentation-playback__node presentation-playback__unsupported" style={style} aria-label={`${node.kind.type}对象`} />;
}

function transformStyle(transform: PresentationV5Transform, opacity: number, pageWidth: number, pageHeight: number, effect: PlaybackEffectStyle): CSSProperties {
  return {
    left: `${(transform.x / pageWidth) * 100}%`,
    top: `${(transform.y / pageHeight) * 100}%`,
    width: `${(transform.width / pageWidth) * 100}%`,
    height: `${(transform.height / pageHeight) * 100}%`,
    opacity: opacity * effect.opacity,
    visibility: effect.visible ? "visible" : "hidden",
    clipPath: effect.clipPath,
    transform: `translateX(${effect.translateXPercent}%) rotate(${transform.rotation}deg)`,
  };
}

function colorCss(color: ColorRef | null): string {
  if (!color) return "transparent";
  if (color.type === "rgba") return `rgba(${color.value.r}, ${color.value.g}, ${color.value.b}, ${color.value.a / 255})`;
  return ({ background: "#fff", text: "#192033", accent1: "#2458d3", accent2: "#17a88b", accent3: "#ef9f28", accent4: "#8b5cf6", accent5: "#ef5e8d", accent6: "#40a9ff", hyperlink: "#2458d3", followedHyperlink: "#7c4ec2" } as const)[color.value];
}

type PlaybackEffectStyle = {
  readonly visible: boolean;
  readonly opacity: number;
  readonly translateXPercent: number;
  readonly clipPath?: string;
};

function playbackNodeEffectStyle(frame: NodePlaybackFrame, reducedMotion: boolean): PlaybackEffectStyle {
  if (!frame.visible) return { visible: false, opacity: 0, translateXPercent: 0 };
  const progress = reducedMotion ? 1 : frame.progress;
  if (frame.preset === "fade") return { visible: true, opacity: progress, translateXPercent: 0 };
  if (frame.preset === "flyIn") return { visible: true, opacity: progress, translateXPercent: (1 - progress) * 12 };
  if (frame.preset === "wipe") return { visible: true, opacity: 1, translateXPercent: 0, clipPath: `inset(0 ${(1 - progress) * 100}% 0 0)` };
  return { visible: true, opacity: 1, translateXPercent: 0 };
}

function playbackTransitionStyle(slide: PresentationSlideProjection, state: PlaybackState, reducedMotion: boolean): CSSProperties {
  const transition = slide.transition;
  if (!transition || transition.kind === "none" || reducedMotion || state.cueId !== null) return {};
  const progress = transition.durationMs === 0 ? 1 : Math.max(0, Math.min(1, state.elapsedMs / transition.durationMs));
  if (transition.kind === "fade") return { opacity: 0.1 + progress * 0.9 };
  if (transition.kind === "push") return { opacity: 0.5 + progress * 0.5, transform: `translateX(${(1 - progress) * 4}%)` };
  return { clipPath: `inset(0 ${(1 - progress) * 100}% 0 0)` };
}

function useReducedMotion(): boolean {
  const [reduced, setReduced] = useState(() => typeof matchMedia === "function" && matchMedia("(prefers-reduced-motion: reduce)").matches);
  useEffect(() => {
    if (typeof matchMedia !== "function") return;
    const query = matchMedia("(prefers-reduced-motion: reduce)");
    const update = () => setReduced(query.matches);
    query.addEventListener("change", update);
    return () => query.removeEventListener("change", update);
  }, []);
  return reduced;
}

function PlaybackReviews({ reader, id, projection, current, locate, clear, reload }: {
  reload(): void;
  reader: ReaderAccess; id: string; projection: PlaybackProjection; current: PresentationSlideProjection;
  locate(point: SlidePoint): void; clear(): void;
}) {
  const reviews = useSlideReviews(id, projection.revision, undefined, reader);
  const viewing = !!reviews.thread && reviews.view?.kind === "thread";
  useEffect(() => { if (!viewing) clear(); }, [viewing, clear]);
  return <>
    <SceneReviewButton reviews={reviews} />
    <SceneReviewPanel reviews={reviews} revision={projection.revision} target="幻灯片"
      current={{ slideId: current.slideId }} synced={true} reload={reload}
      address={point => slideAddress(projection.slides, point)} locate={locate} />
  </>;
}
