import * as React from "react";
import { createRoot } from "react-dom/client";
import App from "./components/App";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";

/* global document, Office, module, require, HTMLElement, setTimeout */

const rootElement: HTMLElement | null = document.getElementById("container");
const root = rootElement ? createRoot(rootElement) : undefined;

function renderApp() {
  root?.render(
    <FluentProvider theme={webLightTheme}>
      <App />
    </FluentProvider>
  );
}

// Render the app immediately — the ShortcutManager UI does not depend on Office APIs.
// We also register with Office.onReady for proper initialization, but we don't
// block rendering on it, because desktop Excel's WebView2 may never resolve
// Office.onReady if another script (commands.js) throws during evaluation.
renderApp();

// Still call Office.onReady for proper Office initialization
Office.onReady(() => {
  console.log("[Cutshort] Office.onReady fired successfully");
});

// Global error handler to surface any initialization errors
window.addEventListener("error", (event) => {
  console.error("[Cutshort] Global error:", event.error || event.message);
});
window.addEventListener("unhandledrejection", (event) => {
  console.error("[Cutshort] Unhandled rejection:", event.reason);
});

if ((module as any).hot) {
  (module as any).hot.accept("./components/App", () => {
    const NextApp = require("./components/App").default;
    root?.render(NextApp);
  });
}
