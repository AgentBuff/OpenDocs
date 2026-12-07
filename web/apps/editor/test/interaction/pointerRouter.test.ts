// @vitest-environment jsdom
import { afterEach, expect, it } from "vitest";
import type { PointerEvent } from "react";
import { InteractionStore } from "../../src/interaction/interactionStore.js";
import { routeEditorPointerDown } from "../../src/interaction/pointerRouter.js";

afterEach(() => { document.body.replaceChildren(); });

it("retains a document selection when a portalled context menu bubbles through the page", () => {
  const interaction = new InteractionStore(); interaction.select({ kind: "document" });
  const page = document.createElement("article"); const menu = document.createElement("button");
  menu.setAttribute("role", "menuitem"); document.body.append(page, menu);
  routeEditorPointerDown({ target: menu, currentTarget: page, button: 0 } as unknown as PointerEvent<HTMLElement>, interaction);
  expect(interaction.getSnapshot().kind).toBe("document");
});

it("releases the document selection on a normal left click inside its page", () => {
  const interaction = new InteractionStore(); interaction.select({ kind: "document" });
  const page = document.createElement("article"); const content = document.createElement("div"); page.append(content); document.body.append(page);
  routeEditorPointerDown({ target: content, currentTarget: page, button: 2 } as unknown as PointerEvent<HTMLElement>, interaction);
  expect(interaction.getSnapshot().kind).toBe("document");
  routeEditorPointerDown({ target: content, currentTarget: page, button: 0 } as unknown as PointerEvent<HTMLElement>, interaction);
  expect(interaction.getSnapshot().kind).toBe("none");
});
