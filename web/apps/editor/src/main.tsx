import React, { useEffect } from "react";
import { createRoot } from "react-dom/client";

import { ThemeRuntime, useThemeRuntime, type ThemeName } from "@open-office/ui";
import { App } from "./App.js";
import { AuthProvider } from "./auth/index.js";
import { DirectoryRecovery } from "./chrome/DirectoryRecovery.js";
import { registerOfflineShell } from "./offline/registerOfflineShell.js";
import { observeRenderedFonts } from "./typography/font-loading.js";
import "./styles/index.css";
import "./styles/print.css";
import "./styles/presentation.css";

const THEME_DOCUMENT_BG: Record<ThemeName, string> = {
  "office-light": "#f6f6f7",
  "office-dark": "#121214",
  "office-soft": "#f1ede4",
};

function ThemeDocumentSync() {
  const { theme } = useThemeRuntime();
  useEffect(() => {
    document.documentElement.style.backgroundColor = THEME_DOCUMENT_BG[theme];
  }, [theme]);
  return null;
}

const container = document.getElementById("root");
if (!container) throw new Error("找不到 #root 挂载点");

observeRenderedFonts(container);

const root = createRoot(container);
root.render(
  <React.StrictMode>
    <ThemeRuntime initialTheme="office-light" storageKey="open-office.theme">
      <ThemeDocumentSync />
      <DirectoryRecovery />
      <AuthProvider>
        <App />
      </AuthProvider>
    </ThemeRuntime>
  </React.StrictMode>,
);

void registerOfflineShell();
