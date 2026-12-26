# Standalone Formula OCR & LaTeX Pre-Rendering

Reference for document-free VisualTeX MCP tools (`recognize_formula_image`, `render_latex`). Neither tool requires Word, PowerPoint, or WPS to be open.

## 1. Pre-Rendering LaTeX (`render_latex`)

Use `render_latex` as a zero-risk sandbox before inserting complex formulas into live documents, or when producing standalone PNG/SVG formula visuals.

```text
render_latex(
  latex="...",
  display="block" | "inline",
  font_size_pt=12,
  image="png" | "svg" | "none"
)
```

- **When to use**:
  - Validate syntax of complex matrices, piecewise `cases`, multi-line `\begin{aligned}...\end{aligned}`, accents, or chemical/physics macros before touching a live Word/PPT file.
  - Check rendered aspect ratio and height (via returned dimensions + PNG) to verify a formula will fit a narrow column, table cell, or PowerPoint layout region.
  - Inspect exact renderer error messages when debugging broken LaTeX.
- **Cost tip**: Set `image="none"` when you only need syntax validation and MathML/dimensions without returning an image payload.
- **Rendering note**: `render_latex` renders with VisualTeX's own TeX layout engine and configured VisualTeX font settings (independent of MathType MTEF preferences).

## 2. Screenshot & Image Formula OCR (`recognize_formula_image`)

Use `recognize_formula_image` to transcribe screenshots, paper crops, whiteboard photos, or scanned equation blocks into LaTeX or Markdown.

```text
recognize_formula_image(image_path="C:/path/to/formula.png")
```

- **Input preference**:
  - Always pass `image_path` (PNG, JPEG, BMP, or WebP on local disk) whenever a file exists; reserve `image_base64` only for in-memory image bytes to avoid inflating context size.
  - Check `visualtex_status()` first if OCR fails, to verify whether the local OCR model or configured online OCR backend is enabled.
- **Interpreting output**:
  - `latex`: one equation row per line (mixed prose inside a line wrapped as `\text{...}`).
  - `markdown` (when returned): full page/region transcription with `$...$` inline and `$$...$$` display delimiters, suitable for review and direct `insert_rich_text` / `.tex` integration.
- **Mandatory OCR audit before writing into manuscripts**:
  1. Check visually confusable symbols: `l` / `1` / `I`, `0` / `O`, `\rho` / `p`, `\nu` / `v`, `\times` / `x`, prime `'` vs `\prime`.
  2. Check subscript/superscript grouping (`x_{ij}` vs `x_ij`) and fraction/radical delimiter scope.
  3. Round-trip ambiguous multi-line OCR output through `render_latex` and visually compare against the source screenshot before inserting into Word/PPT.
