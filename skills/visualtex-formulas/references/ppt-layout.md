# PowerPoint & WPS Presentation Formula Layout

Reference for placing, editing, and sizing formulas in PowerPoint and WPS Presentation via VisualTeX MCP without overlapping existing slide content.

## 1. Layout Inspection First (Mandatory Before Placement)

Never guess coordinates on a slide. Always run:

1. `list_documents()` → confirm `document_id`, `slide_count`, and slide canvas size in points (e.g., 16:9 widescreen is typically `960 × 540 pt` or `720 × 405 pt`).
2. `get_slide_layout(document_id, slide=n)` → inspect every existing shape in stacking order:
   - `type` (`placeholder`, `text_box`, `formula`, `picture`, `table`, `group`, `shape`)
   - `placeholder` role (`title`, `body`, etc.)
   - `frame` in points from the slide's top-left corner (`left_pt`, `top_pt`, `width_pt`, `height_pt`)
   - text preview and existing `formula_id`s on that shape.

Compute free bounding boxes with comfortable margins from all existing frames before writing.

## 2. Inserting & Moving Formulas

- **Standalone formula object**:
  - Pre-check complex LaTeX size and appearance with `render_latex(latex, display="block", font_size_pt=...)` to estimate aspect ratio before placing.
  - Insert with `insert_formula(document_id, latex, display="block"|"inline", format=..., font_size_pt=..., location={"slide": n, "left_pt": x, "top_pt": y})`.
- **Text + inline/display equations in one text box**:
  - Call `insert_rich_text(document_id, text, location={"slide": n, "left_pt": x, "top_pt": y, "width_pt": w}, font_size_pt=...)` (or `location="cursor"` when the caret is already inside a text box).
  - Supports one paragraph per line, `- ` / `1. ` lists, `#` bold headings, `**bold**`, `$...$` inline native equations, and `$$...$$` display equations.
  - **Format note**: Slide `insert_rich_text` renders equations as native `office_equation` inside the text box; they move together with the text box.
- **Reposition or update in place**:
  - Call `update_formula(document_id, formula_id, latex=..., format=..., font_size_pt=..., position={...})` to edit content and/or move/resize the object in one step.

## 3. Slide Sizing & Format Caveats

- **MathType size exemption on slides**: `set_formula_font_size(document_id, kind="inline"|"display", ...)` updates slide formulas in batch **except** `mathtype` objects, which retain their existing size. Resize slide MathType objects individually by `formula_id` (or via `update_formula`).
- **Academic slide readability**: Choose `font_size_pt` to match the presentation's body/title hierarchy (e.g., 16–24 pt for projection readability rather than 10.5–12 pt paper sizes), checking the deck's actual text sizes first.
- **Post-placement check**: Re-run `get_slide_layout(document_id, slide=n)` after inserting/moving to confirm no bounding-box intersection with titles, body text, charts, or footers, and verify `"saved": true` in `list_documents` before closing.
