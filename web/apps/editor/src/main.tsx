import React, { useEffect, useRef } from "react";
import { createRoot } from "react-dom/client";

import "@agentbuff/tokens/index.css";
import "@agentbuff/shell/style.css";
import {
  getTheme as getPlatformTheme,
  initTheme,
  setTheme as setPlatformTheme,
  subscribeTheme,
  type ThemeMode as PlatformThemeMode,
} from "@agentbuff/tokens";
import { ThemeRuntime, useThemeRuntime, type ThemeName } from "@open-office/ui";

import { App } from "./App.js";
import { clearLegacyOfficeSelection } from "./runtime/agentContext.js";
import { AuthProvider } from "./auth/index.js";
import { DirectoryRecovery } from "./chrome/DirectoryRecovery.js";
import { SeparateWindowSecurity } from "./chrome/WatermarkDownload.js";
import { Editor } from "./Editor.js";
import { MindmapStudio } from "./mindmap/MindmapStudio.js";
import { registerOfflineShell } from "./offline/registerOfflineShell.js";
import { PresentationStudio } from "./presentation/PresentationStudio.js";
import { SpreadsheetStudio } from "./spreadsheet/SpreadsheetStudio.js";
import { connectStudio, embedded, type StudioConnection } from "./studioBridge.js";
import { observeRenderedFonts } from "./typography/font-loading.js";
import { WhiteboardStudio } from "./whiteboard/WhiteboardStudio.js";
import "./styles/index.css";
import "./styles/print.css";
import "./styles/presentation.css";

const THEME_DOCUMENT_BG: Record<ThemeName, string> = {
  "office-light": "#f7f7f7",
  "office-dark": "#141416",
  "office-soft": "#f4efe6",
};

function toPlatformTheme(theme: ThemeName): PlatformThemeMode {
  if (theme === "office-dark") return "dark";
  if (theme === "office-soft") return "soft";
  return "light";
}

function toOfficeTheme(theme: PlatformThemeMode): ThemeName {
  if (theme === "dark") return "office-dark";
  if (theme === "soft") return "office-soft";
  return "office-light";
}

if (!embedded) clearLegacyOfficeSelection();

const initialPlatformTheme = initTheme({
  defaultTheme: "light",
  syncToCore: embedded
    ? undefined
    : (nextTheme) => {
        if (typeof window === "undefined") return;
        const isGateway = window.location.pathname.startsWith("/office") || window.location.port === "8000";
        if (!isGateway) return;
        void fetch("/_ab/preferences", {
          method: "PATCH",
          headers: { "content-type": "application/json" },
          body: JSON.stringify({ theme: nextTheme }),
          keepalive: true,
        }).catch(() => undefined);
      },
});

function ThemeDocumentSync() {
  const { theme, setTheme } = useThemeRuntime();
  const syncingFromPlatform = useRef(false);

  useEffect(() => {
    document.documentElement.style.backgroundColor = THEME_DOCUMENT_BG[theme];
    if (syncingFromPlatform.current) {
      syncingFromPlatform.current = false;
      return;
    }
    const mapped = toPlatformTheme(theme);
    if (getPlatformTheme() !== mapped) {
      setPlatformTheme(mapped);
    }
  }, [theme]);

  useEffect(() => {
    return subscribeTheme((nextPlatformTheme) => {
      const mapped = toOfficeTheme(nextPlatformTheme);
      if (mapped !== theme) {
        syncingFromPlatform.current = true;
        setTheme(mapped);
      }
    });
  }, [setTheme, theme]);

  return null;
}

function StudioEditor({ studio }: { studio: StudioConnection }) {
  const props = {
    id: studio.id,
    title: studio.title,
    role: "editor" as const,
    studio,
    onBack: () => {},
  };
  switch (studio.format) {
    case "mindmap.json":
      return <MindmapStudio {...props} />;
    case "whiteboard.json":
      return <WhiteboardStudio {...props} />;
    case "xlsx":
      return <SpreadsheetStudio {...props} />;
    case "pptx":
      return <PresentationStudio {...props} />;
    case "docx":
      return <Editor {...props} />;
  }
}

const container = document.getElementById("root");
if (!container) throw new Error("找不到 #root 挂载点");

observeRenderedFonts(container);

const root = createRoot(container);
const initialOfficeTheme = toOfficeTheme(initialPlatformTheme);

if (embedded) {
  document.documentElement.dataset.studio = "true";
  try {
    connectStudio((studio) =>
      root.render(
        <ThemeRuntime initialTheme={initialOfficeTheme} storageKey={null}>
          <ThemeDocumentSync />
          <DirectoryRecovery />
          <SeparateWindowSecurity key={studio.id} id={studio.id} studioPort={studio.port}>
            <StudioEditor studio={studio} />
          </SeparateWindowSecurity>
        </ThemeRuntime>,
      ),
    );
  } catch (error) {
    container.textContent = String(error);
  }
} else {
  root.render(
    <React.StrictMode>
      <ThemeRuntime initialTheme={initialOfficeTheme} storageKey="open-office.theme">
        <ThemeDocumentSync />
        <DirectoryRecovery />
        <AuthProvider>
          <App />
        </AuthProvider>
      </ThemeRuntime>
    </React.StrictMode>,
  );
  void registerOfflineShell();
}
