/*
 * App.jsx
 * Root component. Owns no state — just renders the correct view
 * based on the `stage` returned from useSlideProcessor.
 */

import React          from "react";
import IdleView       from "./IdleView";
import ProcessingView from "./ProcessingView";
import ResultsView    from "./ResultsView";
import ErrorView      from "./ErrorView";
import { useSlideProcessor } from "../../hooks/useSlideProcessor";

export default function App() {
  const { stage, results, error, liveProgress, analyse, cancel, reset } =
    useSlideProcessor();

  return (
    <div className="pane">
      {/* ── Header ─────────────────────────────────────────────────── */}
      <header className="pane__head">
        <div className="brand">
          <div className="brand__icon">◈</div>
          <span className="brand__name">Virgil</span>
          <span className="brand__tag">AI Layout Advisor</span>
        </div>
      </header>

      {/* ── Main content area ───────────────────────────────────────── */}
      <main className="pane__body">
        {stage === "idle" && (
          <IdleView onAnalyse={analyse} />
        )}

        {(stage === "extracting" || stage === "processing") && (
          <ProcessingView
            stage={stage}
            liveProgress={liveProgress}
            onCancel={cancel}
          />
        )}

        {stage === "results" && results && (
          <ResultsView
            results={results}
            onReset={reset}
          />
        )}

        {stage === "error" && (
          <ErrorView
            message={error}
            onRetry={analyse}
            onReset={reset}
          />
        )}
      </main>
    </div>
  );
}
