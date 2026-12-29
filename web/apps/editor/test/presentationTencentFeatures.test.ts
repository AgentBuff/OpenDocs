import { describe, expect, it } from "vitest";
import type { PresentationV5Slide } from "@open-office/schema";
import { createChartNode, createTableNode } from "../src/presentation/commands.js";
import { slideBackgroundCss } from "../src/presentation/presentationGeometry.js";
import {
  buildApplyThemeCommands,
  buildBatchTransitionCommands,
  buildDeckTemplateCommands,
  buildLayoutSlideCommands,
  buildReplacePresentationCommands,
  buildSlideFooterCommands,
  buildUnifyFontCommands,
  DECK_TEMPLATES,
  findPresentationMatches,
  hexToColorRef,
  PRESENTATION_THEMES,
  SLIDE_LAYOUT_TEMPLATES,
  styledRichText,
} from "../src/presentation/presentationTemplates.js";

const PAGE_SPEC = { width: 9_144_000, height: 5_143_500 };

describe("Presentation Tencent Docs free-tier features", () => {
  it("builds valid table and chart nodes for all supported chart types", () => {
    const table = createTableNode("tbl-1", "a1", 3, 4, [
      ["项目", "Q1", "Q2", "Q3"],
      ["收入", "100", "140", "190"],
      ["利润", "30", "48", "72"],
    ]);
    expect(table.kind.type).toBe("table");
    if (table.kind.type === "table") {
      expect(table.kind.data.rows).toBe(3);
      expect(table.kind.data.columns).toBe(4);
      expect(table.kind.data.cells).toHaveLength(12);
      expect(table.kind.data.cells[0]?.content.text).toBe("项目");
      expect(table.kind.data.cells[0]?.content.runs[0]?.style.bold).toBe(true);
      expect(table.kind.data.cells[0]?.style.fill.type).toBe("solid");
    }

    for (const chartType of ["column", "bar", "line", "pie"] as const) {
      const chart = createChartNode(`ch-${chartType}`, "a2", chartType);
      expect(chart.kind.type).toBe("chart");
      if (chart.kind.type === "chart") {
        expect(chart.kind.data.spec.chartType).toBe(chartType);
        expect(chart.kind.data.spec.categories.length).toBeGreaterThan(0);
        expect(chart.kind.data.spec.series.length).toBeGreaterThan(0);
      }
    }
  });

  it("exposes 6 curated themes and resolves slideBackgroundCss cleanly", () => {
    expect(PRESENTATION_THEMES).toHaveLength(6);
    const blue = PRESENTATION_THEMES[0]!;
    const rgba = hexToColorRef(blue.background);
    expect(rgba.type).toBe("rgba");
    expect(slideBackgroundCss({ type: "solid", value: rgba })).toBe("rgba(248, 250, 252, 1)");
    expect(slideBackgroundCss(null)).toBeNull();
    expect(slideBackgroundCss({ type: "none" })).toBeNull();
  });

  it("builds semantic commands for all 6 single-slide layout templates", () => {
    const theme = PRESENTATION_THEMES[0]!;
    expect(SLIDE_LAYOUT_TEMPLATES).toHaveLength(6);
    for (const layout of SLIDE_LAYOUT_TEMPLATES) {
      const cmds = buildLayoutSlideCommands(`s-${layout.id}`, layout.label, 0, layout.id, theme, PAGE_SPEC, {
        notes: `备注：${layout.label}`,
      });
      expect(cmds[0]?.typeId).toBe("presentation.createSlide");
      expect(cmds[1]?.typeId).toBe("presentation.setSlideBackground");
      expect(cmds.some((c) => c.typeId === "presentation.insertNode")).toBe(true);
      expect(cmds.some((c) => c.typeId === "presentation.setSlideNotes")).toBe(true);
    }
  });

  it("builds complete multi-slide free deck templates with matching slide counts", () => {
    expect(DECK_TEMPLATES).toHaveLength(4);
    for (const tpl of DECK_TEMPLATES) {
      const { commands, firstSlideId } = buildDeckTemplateCommands(tpl.id, 0, PAGE_SPEC);
      expect(firstSlideId).toBeTruthy();
      expect(commands[0]?.typeId).toBe("presentation.setTheme");
      const createdSlides = commands.filter((c) => c.typeId === "presentation.createSlide");
      expect(createdSlides).toHaveLength(tpl.slideCount);
      const insertedNodes = commands.filter((c) => c.typeId === "presentation.insertNode");
      expect(insertedNodes.length).toBeGreaterThanOrEqual(tpl.slideCount * 2);
    }
  });

  it("builds batch theme, unify font, transition, and footer commands", () => {
    const theme = PRESENTATION_THEMES[3]!; // midnight-slate
    const pages = ["s1", "s2"].map(id => ({ id, background: { type: "none" as const }, nodes: [] }));
    const themeCmdsAll = buildApplyThemeCommands(pages, theme, "all", "s1");
    expect(themeCmdsAll).toHaveLength(3);
    expect(themeCmdsAll[0]?.typeId).toBe("presentation.setTheme");
    expect(themeCmdsAll.filter((c) => c.typeId === "presentation.setSlideBackground")).toHaveLength(2);

    const themeCmdsCurrent = buildApplyThemeCommands(pages, theme, "current", "s2");
    expect(themeCmdsCurrent).toHaveLength(1);
    expect(themeCmdsCurrent[0]?.payload).toMatchObject({ type: "setSlideBackground", slideId: "s2" });

    const transCmds = buildBatchTransitionCommands(["s1", "s2", "s3"], { kind: "fade", durationMs: 450 });
    expect(transCmds).toHaveLength(3);
    expect(transCmds[0]?.typeId).toBe("presentation.setSlideTransition");

    const footerCmds = buildSlideFooterCommands("s1", PAGE_SPEC, "AgentBuff 📄", 4, 12);
    expect(footerCmds).toHaveLength(1);
    expect(footerCmds[0]?.typeId).toBe("presentation.insertNode");
    expect(footerCmds[0]?.payload).toMatchObject({ node: { kind: { data: {
      slideNumber: { start: 18, end: 20 }, frame: { body: { text: "AgentBuff 📄  |  第 12 页" } },
    } } } });

    const slides: PresentationV5Slide[] = [
      {
        id: "s1",
        orderKey: "a0",
        name: "封面页",
        layoutId: null,
        background: { type: "none" },
        transition: null,
        notes: null,
        timeline: { entries: [] },
        nodes: [
          {
            id: "n-text",
            parentId: null,
            orderKey: "a1",
            name: "标题",
            altText: null,
            layoutPlaceholderId: null,
            transform: { x: 0, y: 0, width: 1000, height: 500, rotation: 0 },
            visible: true,
            locked: false,
            opacity: 1,
            kind: {
              type: "text",
              data: {
                frame: {
                  body: styledRichText("2026 年度汇报", { fontSize: 32, bold: true }),
                  verticalAlign: "middle",
                  padding: { top: 0, right: 0, bottom: 0, left: 0 },
                  autoFit: "shrinkText",
                },
              },
            },
          },
          createTableNode("n-tbl", "a2", 2, 2, [
            ["年度", "2026 计划"],
            ["目标", "增长 40%"],
          ]),
          {
            ...createChartNode("n-chart", "a3", "column"),
            kind: {
              type: "chart",
              data: {
                spec: {
                  chartType: "column",
                  title: "2026 季度营收趋势",
                  categories: ["Q1", "Q2"],
                  series: [{ name: "营收", values: [100, 150], color: null }],
                },
              },
            },
          },
        ],
      },
    ];

    const protectedSlides = slides.map(slide => ({
      ...slide,
      nodes: slide.nodes.map(node => ({ ...node, locked: true })),
    }));
    expect(buildUnifyFontCommands(protectedSlides, "Inter")).toEqual([]);
    const fontCmds = buildUnifyFontCommands(slides, "Source Han Sans SC");
    expect(fontCmds.some((c) => c.typeId === "presentation.setTextContent")).toBe(true);
    expect(fontCmds.some((c) => c.typeId === "presentation.setTableCellContent")).toBe(true);

    const matches = findPresentationMatches(slides, "2026");
    expect(matches).toHaveLength(3);
    expect(matches[0]?.kind).toBe("text");
    expect(matches[1]?.kind).toBe("table");
    expect(matches[2]?.kind).toBe("chart");

    const replaceCmds = buildReplacePresentationCommands(matches, "2026", "2027");
    expect(replaceCmds).toHaveLength(3);
    const firstPayload = replaceCmds[0]?.payload as { body: { text: string; runs: { style: { bold: boolean } }[] } };
    expect(firstPayload.body.text).toBe("2027 年度汇报");
    expect(firstPayload.body.runs[0]?.style.bold).toBe(true);
    const secondPayload = replaceCmds[1]?.payload as { content: { text: string } };
    expect(secondPayload.content.text).toBe("2027 计划");
    const thirdPayload = replaceCmds[2]?.payload as { spec: { title: string } };
    expect(thirdPayload.spec.title).toBe("2027 季度营收趋势");
  });
});
