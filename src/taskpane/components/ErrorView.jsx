/*
 * ErrorView.jsx
 * Shown when the pipeline fails.
 * Includes a connectivity checklist when the error looks like a network issue.
 */

import React from "react";

export default function ErrorView({ message, onRetry, onReset }) {
  const isConnectError =
    message?.toLowerCase().includes("reach") ||
    message?.toLowerCase().includes("fetch") ||
    message?.toLowerCase().includes("network") ||
    message?.toLowerCase().includes("api");

  return (
    <div className="error-view">
      <div className="error-view__icon">⚠</div>
      <h3 className="error-view__title">Analysis Failed</h3>
      <p className="error-view__msg">{message || "An unexpected error occurred."}</p>

      {isConnectError && (
        <div className="alert alert--warn">
          <strong>Connectivity checklist:</strong>
          <ul className="error-view__list">
            <li>Is the .NET backend running? <code>dotnet run</code></li>
            <li>Is Ollama running? <code>ollama serve</code></li>
            <li>Is the model pulled? <code>ollama pull llama3.1:8b</code></li>
          </ul>
        </div>
      )}

      <div className="error-view__actions">
        <button className="btn btn--primary" onClick={onRetry}>
          Try Again
        </button>
        <button className="btn btn--ghost" onClick={onReset}>
          Start Over
        </button>
      </div>
    </div>
  );
}
