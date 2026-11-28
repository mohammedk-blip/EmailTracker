import * as React from "react";
import { createRoot } from "react-dom/client";
import { FluentProvider } from "@fluentui/react-components";
import App from "./components/App";
import { darkTheme, lightTheme } from "./theme";
import { installGlobalErrorReporting } from "../shared/report";

/* global document, Office, HTMLElement */

const rootElement: HTMLElement | null = document.getElementById("container");
const root = rootElement ? createRoot(rootElement) : undefined;

function isDark(): boolean {
  try {
    const bg = Office.context.officeTheme?.bodyBackgroundColor;
    if (!bg) return false;
    const n = parseInt(bg.replace("#", ""), 16);
    const lum = 0.299 * ((n >> 16) & 255) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255);
    return lum < 128;
  } catch {
    return false;
  }
}

Office.onReady(() => {
  installGlobalErrorReporting();
  root?.render(
    <FluentProvider theme={isDark() ? darkTheme : lightTheme} style={{ minHeight: "100vh" }}>
      <App />
    </FluentProvider>,
  );
});
