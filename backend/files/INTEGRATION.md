# Frontend integration (I did not receive your React files, so nothing was edited in place)

Add `ValidationPanel.jsx` next to your main component, then make these small changes where you call the API:

1. **Keep the whole `data` object** returned by `/api/format-resume` and `/api/sharepoint/format` in state
   (including keys that start with `_`: `_source`, `_plan`, `_corrections`, `_review_items`, `_validation` ...).
   Send that same object back unchanged in the body of `/api/download-file` and `/api/sharepoint/upload`
   (`{ data, filename, format, region, practice }`). If the object is rebuilt field by field, the download-time
   content check is skipped.
2. **Show errors:** when a response is not OK, read `json.error` (and `json.validation`) and show it. `/api/format-resume`
   and `/api/sharepoint/format` return **503** with a clear message when the AI step fails - nothing is generated.
3. **Render the panel** after formatting: `<ValidationPanel result={result} apiBase={API} onUpdate={setResult} />`
   (`result` = `{ error, data, validation }`).
4. **Disable download / SharePoint upload buttons** unless `canDownload(result)` is true (import it from the panel file).
   The server also refuses (HTTP 422 + `validation`) so this is a second safety net.
5. SharePoint flows need no other change: same endpoints, same response shape.
