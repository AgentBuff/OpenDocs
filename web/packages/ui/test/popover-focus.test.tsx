// @vitest-environment jsdom
import { act } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { Popover } from "../src/overlay/components.js";

describe("Popover focus return", () => {
  let host: HTMLDivElement;
  let root: Root;
  const render = (open: boolean) => act(() => root.render(<>
    <input aria-label="previous" />
    <Popover open={open} content={<input aria-label="search" />}><button>Choose</button></Popover>
    <input aria-label="next" />
  </>));
  const field = (label: string) => document.querySelector<HTMLInputElement>(`input[aria-label="${label}"]`)!;

  beforeEach(() => {
    globalThis.IS_REACT_ACT_ENVIRONMENT = true;
    host = document.createElement("div");
    document.body.appendChild(host);
    root = createRoot(host);
    render(false);
    field("previous").focus();
    render(true);
    field("search").focus();
  });

  afterEach(() => {
    act(() => root.unmount());
    host.remove();
  });

  it("leaves a newly focused input alone after asynchronous dismissal", () => {
    field("next").focus();
    render(false);
    expect(document.activeElement).toBe(field("next"));
  });

  it("returns focus if the focused control went away with the popup", () => {
    render(false);
    expect(document.activeElement).toBe(field("previous"));
  });
});
