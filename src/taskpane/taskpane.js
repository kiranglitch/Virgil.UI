/*
 * taskpane.js
 * Entry point for the Virgil Office Add-in taskpane.
 *
 * Waits for Office.js to initialise via Office.onReady, then mounts React.
 * This mirrors exactly what `yo office` generates for a React + JS add-in.
 *
 * IMPORTANT: Nothing in the Office or PowerPoint namespace is safe to call
 * before Office.onReady resolves.
 */

import React    from "react";
import ReactDOM from "react-dom/client";
import App      from "./components/App";
import "../styles/taskpane.css";

Office.onReady((info) => {
  if (info.host === Office.HostType.PowerPoint) {
    const root = ReactDOM.createRoot(document.getElementById("root"));
    root.render(<App />);
  } else {
    document.getElementById("root").innerHTML =
      "<p style='padding:16px;color:#c0392b;font-family:sans-serif'>Virgil only works inside PowerPoint.</p>";
  }
});
