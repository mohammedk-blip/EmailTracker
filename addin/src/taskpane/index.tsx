import * as React from "react";
import { createRoot } from "react-dom/client";
import { FluentProvider } from "@fluentui/react-components";
import App from "./components/App";
import { darkTheme, lightTheme } from "./theme";
import { installGlobalErrorReporting } from "../shared/report";
import { inOutlook } from "../shared/config";

/* global document, window, Office, HTMLElement */

const rootElement: HTMLElement | null = document.getElementById("container");
const root = rootElement ? createRoot(rootElement) : undefined;

const darkQuery = () => (typeof window.matchMedia === "function" ? window.matchMedia("(prefers-color-scheme: dark)") : null);

/**
 * Inside Outlook the pane follows Outlook's own theme (where Outlook reports it; otherwise light,
 * because the device setting says nothing about Outlook's colours). The standalone dashboard is
 * an ordinary web page, so it follows the device's light/dark setting.
 */
function isDark(): boolean {
  try {
    if (!inOutlook()) return !!darkQuery()?.matches;
    const bg = Office.context.officeTheme?.bodyBackgroundColor;
    if (!bg) return false;
    const n = parseInt(bg.replace("#", ""), 16);
    const lum = 0.299 * ((n >> 16) & 255) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255);
    return lum < 128;
  } catch {
    return false;
  }
}

const Root: React.FC = () => {
  const [dark, setDark] = React.useState(isDark);
  React.useEffect(() => {
    const q = darkQuery();
    if (!q || inOutlook()) return undefined;
    const onChange = () => setDark(isDark());
    q.addEventListener?.("change", onChange);
    return () => q.removeEventListener?.("change", onChange);
  }, []);
  return (
    <FluentProvider theme={dark ? darkTheme : lightTheme} style={{ minHeight: "100vh" }}>
      <App />
    </FluentProvider>
  );
};

Office.onReady(() => {
  installGlobalErrorReporting();
  root?.render(<Root />);
});
