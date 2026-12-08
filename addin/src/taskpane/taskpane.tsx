import * as React from "react";
import { createRoot } from "react-dom/client";
import App from "./App";

/* eslint-disable no-undef */
Office.onReady((info) => {
  if (info.host === Office.HostType.PowerPoint) {
    const container = document.getElementById("container");
    if (container) {
      const root = createRoot(container);
      root.render(<App />);
    }
  } else {
    const container = document.getElementById("container");
    if (container) {
      container.innerHTML =
        '<p style="padding:20px;color:#c00">⚠️ This add-in only works in Microsoft PowerPoint.</p>';
    }
  }
});
