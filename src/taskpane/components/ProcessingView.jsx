/*
 * ProcessingView.jsx
 *
 * Shows real-time pipeline progress via SSE events.
 * Each stage has its own row with a status indicator.
 *
 * status values: "idle" | "running" | "done"
 */

import React from "react";

// ── Status icon ───────────────────────────────────────────────────────────
function StatusIcon({ status }) {
  if (status === "done")    return <span className="stage-row__check">✓</span>;
  if (status === "running") return <div className="spinner" />;
  return <div className="stage-row__dot" />;
}

// ── Single stage row ──────────────────────────────────────────────────────
function StageRow({ label, status, detail }) {
  return (
    <div className={`stage-row stage-row--${status}`}>
      <div className="stage-row__icon">
        <StatusIcon status={status} />
      </div>
      <div className="stage-row__body">
        <span className="stage-row__name">{label}</span>
        {detail && <div className="stage-row__detail">{detail}</div>}
      </div>
    </div>
  );
}

// ── Main component ────────────────────────────────────────────────────────
export default function ProcessingView({ stage, liveProgress, onCancel }) {
  const { schemaFilter, llm1, llm2, llm3, message, llm1Data, llm2Data } = liveProgress;

  const llm1Detail = llm1Data?.summary
    ? (llm1Data.summary.length > 80 ? llm1Data.summary.slice(0, 80) + "…" : llm1Data.summary)
    : undefined;

  const llm2Detail = llm2Data?.templates?.length
    ? `Selected: ${llm2Data.templates.join(", ")}`
    : undefined;

  return (
    <div className="processing">
      {stage === "extracting" ? (
        <div className="processing__extract">
          <div className="spinner spinner--lg" />
          <span>Reading slide content…</span>
        </div>
      ) : (
        <>
          <p className="processing__msg">{message || "Starting analysis…"}</p>

          <div className="stages">
            <StageRow
              label="Filtering compatible templates"
              status={schemaFilter}
            />
            <StageRow
              label="Understanding slide content"
              status={llm1}
              detail={llm1Detail}
            />
            <StageRow
              label="Selecting best layouts"
              status={llm2}
              detail={llm2Detail}
            />
            <StageRow
              label="Mapping content to layouts"
              status={llm3}
            />
          </div>

          <p className="processing__note">
            This may take 30–90 seconds with a local AI model.
          </p>
        </>
      )}

      <button className="btn btn--ghost btn--full" onClick={onCancel}>
        Cancel
      </button>
    </div>
  );
}
