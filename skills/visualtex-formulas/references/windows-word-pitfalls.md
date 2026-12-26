# Windows Word & Large-Document MathType Pitfalls SOP

Battle-tested engineering workarounds for VisualTeX MCP + Microsoft Word on Windows, especially for large theses/manuscripts (20+ MB, hundreds of MathType OLE objects) and batch OMML → MathType migration.

## 1. Word Process & Session Isolation

- **Symptom**: `list_documents()` returns empty, `host_unresponsive`, or Python/PowerShell `GetActiveObject("Word.Application")` fails even though Word appears running.
- **Root causes**:
  1. Background terminal sessions and COM `Dispatch` instances launched by scripts are isolated from the interactive desktop ROT; once the script exits, headless `WINWORD.EXE` ghosts remain.
  2. `win32.GetObject(path)` can attach a read-only clone whose `Save()` triggers a blocking "Save As" dialog.
  3. Killing `WINWORD.EXE` leaves `~$*.doc*` lock files and triggers AutoRecovery/template dialogs that steal active document focus.
- **Reliable SOP**:
  1. Copy the target `.doc`/`.docx` to an isolated working copy (e.g., `scratch/<name>_work.docx`) before opening so AutoRecovery never collides with the master file.
  2. Terminate stale headless `WINWORD.EXE` only after confirming no unsaved user work; delete stale `~$` lock files next to the working copy.
  3. Launch a **single editable foreground** Word window via interactive `Start-Process WINWORD.EXE "<abs_path>"` or `cua-driver launch_app`. Dismiss any recovery prompt (never restore an older temp copy over freshly edited disk XML).
  4. Verify visibility via `visualtex_status()` + `list_documents()` showing the working copy with `"active": true`.

## 2. Large-Document (>20 MB / 900+ OLE) & OMML Export Failures

- **Symptoms**:
  - `convert_formulas(from="office_equation", to="mathtype")` fails with Word's ~4,000,000-character `WordOpenXML` limit on large documents (~25 MB, 900+ MathType OLEs).
  - `convert_formulas` or `update_formula` on native Word OMML raises "无法导出本地 OMML" (cannot export native OMML).
- **Why COM `OMath.Range` deletion is unsafe**: Reading `OMath.Range.Text` leaves the equation container intact, while calling `OMath.Range.Remove()` and rewriting plain text can shift character offsets and silently swallow adjacent Chinese characters.
- **Reliable Fallback Pipeline (Disk XML → Selection Conversion)**:
  1. Close Word cleanly on the working copy.
  2. Inspect and transform the `.docx` OOXML on disk (e.g., Python `lxml`/`zipfile`): losslessly replace target `<m:oMath>` / `<m:oMathPara>` nodes with plain-text `$...$` (inline) or `\[...\]` (display) runs while preserving surrounding XML namespaces and text.
  3. **OOXML `w14:paraId` guardrail**: Any newly constructed `w14:paraId` attribute MUST be strictly less than `0x80000000` (mask with `& 0x7FFFFFFF`). Values `>= 0x80000000` fail `officecli validate` (`MaxExclusive`) and cause Word to crash on open and trigger add-in disable dialogs.
  4. Validate the edited `.docx` on disk with `officecli validate <file>` and require **0 errors** before opening Word.
  5. Open the validated working copy in foreground Word, select only the target chapter/section/range (e.g., via Word COM selection), and run:
     ```text
     latex_text_to_formulas(document_id, format="mathtype", scope="selection", number_display_formulas=false)
     ```
     (Use `number_display_formulas=true` only when the section does not already supply its own tab-aligned equation numbers.)

## 3. `\[...\]` Conversion Split & Tab-Count Repair

- **Symptom**: Converting display formulas written as `\[...\]` via `latex_text_to_formulas` can split a single equation paragraph into three paragraphs and prepend an extra `<w:tab/>` before the formula object, pushing the formula right and wrapping the equation number onto a new line.
- **Fix & Verification**:
  1. After saving and closing Word, inspect converted display-equation paragraphs in `word/document.xml` (or run `repair_display_formulas(document_id)` when appropriate).
  2. Merge split display-equation fragments back into a single paragraph and remove duplicate leading `<w:tab/>`.
  3. Assert **`tab_count == 2`** on every numbered display-equation paragraph (`<tab> [formula] <tab> (number)`).
  4. Re-run `officecli validate` (must be `0` errors).

## 4. Safe Saving Without Hanging

- **Never run `doc.Fields.Update()`** on a document containing hundreds of MathType OLE objects—Word refreshes every OLE object sequentially and stalls saving for minutes or hangs indefinitely.
- **Preferred save methods**:
  - Via `cua-driver`: `hotkey(["ctrl", "s"], delivery_mode="foreground")` (`background` delivery does not save Word).
  - Via COM (when attached to the live editable foreground instance): set `DisplayAlerts = 0`, skip `Fields.Update()`, save `.docx` directly, then export `.doc` / `.pdf` if required.
- **Pre-close gate**: Call `list_documents()` and verify `"saved": true` before closing Word and copying the file back to the main workspace.

## 5. Verification Checklist Before Delivery

Run both programmatic and visual checks on the output document:

- [ ] **No stray markers**: `has_dollar == False` (outside literal currency text) and zero leftover `\[...\]`.
- [ ] **Format purity**: `has_oMath == False` (if full MathType OLE is required) and `Equation.DSMT4` count matches expected before + delta.
- [ ] **Tab alignment**: Every numbered display equation satisfies `tab_count == 2`.
- [ ] **OOXML validity**: `officecli validate` exits with `0` errors.
- [ ] **Scale & baseline sanity**: Check Word inline/OLE bounding boxes stay at 100% scale (no VML forced stretching). If bulk-reformatting legacy MathType objects via `MT6.dll`, confirm `shared_size_conflicts == 0`.
- [ ] **Visual inspection**: Export PDF and inspect rendered pages (PNG) for centered display equations, non-wrapping right-aligned numbers, unclipped inline sub/superscripts, and stable total page count (no unintended overflow).
