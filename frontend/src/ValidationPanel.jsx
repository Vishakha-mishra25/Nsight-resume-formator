// ValidationPanel.jsx - drop-in panel for the existing React app (no extra dependencies).
// Shows: AI/processing error, content-validation errors, unmapped items, corrections needing review, warnings.
// It does NOT restyle your UI; it only renders when there is something to show.
//
// Props:
//   result     the JSON returned by /api/format-resume, /api/sharepoint/format or /api/apply-corrections
//              ({ error?, data?, validation? }) - keep the WHOLE `data` object (including keys starting with "_").
//   apiBase    e.g. "http://localhost:5000"
//   onUpdate   (newResult) => void   called with the rebuilt result after corrections are approved
//   reviewer   name recorded with approvals
import { useState } from "react";

export function canDownload(result) {
  return !!(result && result.data && !result.error && result.validation && result.validation.ok === true);
}

export default function ValidationPanel({ result, apiBase = "", onUpdate, reviewer = "reviewer" }) {
  const [picked, setPicked] = useState([]);
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState("");
  if (!result) return null;

  const data = result.data || {};
  const errors = (result.validation && result.validation.errors) || [];
  const review = data._review_items || [];
  const corrections = (data._corrections || []).map((c, i) => ({ ...c, index: i }));
  const pending = corrections.filter((c) => c.status === "needs_review");
  const warnings = data._warnings || [];
  const box = { border: "1px solid #ccc", borderRadius: 6, padding: 10, margin: "8px 0", fontSize: 14 };

  async function approve() {
    setBusy(true); setMsg("");
    try {
      const res = await fetch(`${apiBase}/api/apply-corrections`, {
        method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ data, approve: picked, reviewer }),
      });
      const json = await res.json();
      if (!res.ok) setMsg(json.error || "Could not apply the corrections.");
      else { setPicked([]); onUpdate && onUpdate(json); }
    } catch (e) { setMsg(String(e)); }
    setBusy(false);
  }

  return (
    <div>
      {result.error && <div style={{ ...box, borderColor: "#c00", color: "#900" }}><b>Processing error:</b> {result.error}</div>}

      {errors.length > 0 && (
        <div style={{ ...box, borderColor: "#c00" }}>
          <b style={{ color: "#900" }}>Content validation failed - download is disabled until this is resolved.</b>
          <ul>{errors.map((e, i) => (
            <li key={i}>{e.message}{e.text ? <> - <i>{String(e.text).slice(0, 120)}</i></> : null}
              {e.source_ids && e.source_ids.length ? <> ({e.source_ids.join(", ")})</> : null}</li>))}</ul>
        </div>
      )}

      {pending.length > 0 && (
        <div style={box}>
          <b>Spelling / grammar corrections that need your review ({pending.length})</b>
          <p style={{ margin: "4px 0" }}>Not applied automatically. Tick the ones you approve.</p>
          {pending.map((c) => (
            <label key={c.index} style={{ display: "block", margin: "4px 0" }}>
              <input type="checkbox" checked={picked.includes(c.index)}
                onChange={(e) => setPicked(e.target.checked ? [...picked, c.index] : picked.filter((x) => x !== c.index))} />{" "}
              <s>{c.find}</s> &rarr; <b>{c.replace}</b> <small>({c.type}; {c.note || c.reason})</small>
            </label>))}
          <button disabled={busy || picked.length === 0} onClick={approve}>Approve selected</button> {msg}
        </div>
      )}

      {corrections.some((c) => c.status === "applied" || c.status === "approved_by_reviewer") && (
        <div style={box}><b>Corrections applied (original text is kept)</b>
          <ul>{corrections.filter((c) => c.status !== "needs_review").map((c) => (
            <li key={c.index}><s>{c.find}</s> &rarr; {c.replace} <small>({c.status})</small></li>))}</ul></div>
      )}

      {review.length > 0 && (
        <div style={box}>
          <b>Source items not printed in the resume ({review.length})</b>
          <ul>{review.map((r) => (<li key={r.id}>{r.text} <small>- {r.reason} ({r.location})</small></li>))}</ul>
        </div>
      )}

      {warnings.length > 0 && (
        <div style={box}><b>Notes</b><ul>{warnings.filter((w) => w.code !== "UNMAPPED_CONTENT").map((w, i) => (<li key={i}>{w.message}</li>))}</ul></div>
      )}
    </div>
  );
}
