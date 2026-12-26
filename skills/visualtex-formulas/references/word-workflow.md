# Word & WPS Writer Formula Workflow

Reference for authoring, inspecting, converting, numbering, resizing, and repairing formulas in Word and WPS Writer via VisualTeX MCP.

## 1. Format Selection

| `format` / `kind` | Underlying Object | When to Use |
| --- | --- | --- |
| `mathtype` | Native MathType OLE (`Equation.DSMT4`) | Chinese theses, journal submissions, and manuscripts requiring strict MathType editability and factory `Times+Symbol` proportions. |
| `visualtex_ole` | VisualTeX OLE object | Documents edited exclusively with VisualTeX; preserves permanent `formula_id` across edits and uses VisualTeX's configured `formulaLetterFont` / `formulaFaces`. |
| `office_equation` | Native Word OMML (`<m:oMath>`) | Lightweight native Word workflows where MathType OLE is not required. |
| `picture` | Rendered image formula | Legacy fallback or environments where OLE/OMML cannot render. |

## 2. Inspecting Formulas

1. Call `list_documents()` → pick `document_id`.
2. Call `get_selection(document_id)` when acting on the user's current caret, text selection, or selected formula.
3. Call `list_formulas(document_id, kinds=[...], offset=0, limit=50, context_chars=40)` to paginate formulas in reading order.
4. Call `read_formula(document_id, formula_id)` for full multi-line LaTeX, display mode, numbering, font size, and location.
5. Call `select_formula(document_id, formula_id)` only when you need to scroll and highlight a specific formula for the user.

## 3. Authoring & Editing

- **Single formula**: `insert_formula(document_id, latex, display="inline"|"block", format=..., numbered=true|false, font_size_pt=..., location=...)`.
  - Pre-validate non-trivial LaTeX with `render_latex` before inserting if syntax or line-breaking is uncertain.
  - For aligned multi-line equations, pass `\begin{aligned}...\end{aligned}` in `latex`; avoid the `lines` parameter, which can inject empty alignment columns and widen the object.
- **In-place edit**: `update_formula(document_id, formula_id, latex=..., format=..., numbered=..., font_size_pt=...)` keeps existing equation numbering and cross-references intact.
- **Delete**: `delete_formula(document_id, formula_id)` removes the formula together with its Word equation number.
- **Bulk prose + math**: `insert_rich_text(document_id, text, source_format="markdown"|"latex"|"auto", format=..., number_display_formulas=true|false, font_size_pt=..., location=...)` writes headings, lists, paragraphs, and inline/display formulas in one call.

## 4. Batch Conversion

- **Plain LaTeX text → formulas**: `latex_text_to_formulas(document_id, format=..., scope="document"|"selection", number_display_formulas=true|false)`. Converts `$...$`, `\[...\]`, and `equation` environments in place.
- **Formulas → plain LaTeX text**: `formulas_to_latex_text(document_id, from="any"|"visualtex_ole"|"office_equation"|"mathtype"|"picture", scope=...)`.
- **Format-to-format redraw**: `convert_formulas(document_id, from=..., to=..., scope=...)` redraws formulas from their LaTeX while keeping numbering and references.
  - On large Word documents (>20 MB / hundreds of OLEs) or if native OMML fails with an export error, immediately switch to the reliable XML + `scope="selection"` workflow in [`windows-word-pitfalls.md`](windows-word-pitfalls.md).

## 5. Numbering & Cross-References

Run in order when configuring a document's equation numbering:

1. `set_equation_number_format(document_id, format_id)`:
   - Built-in presets: `continuous` `(1)`, `heading1-dot` `(1.1)`, `heading1-dash` `(1-1)`, `heading2-dot` `(1.1.1)`, `heading2-dash` `(1.1-1)`.
   - Custom format (VisualTeX & MathType): `custom:<pattern>` using `#C` (chapter), `#S` (section), `#E` (equation) followed by `1` / `I` / `i` / `A` / `a`; all other characters are literal (e.g., `custom:（#C1-#E1）` for full-width brackets).
2. `number_display_formulas(document_id, scope="document"|"selection")`: adds numbers to unnumbered display formulas.
3. `update_equation_numbers(document_id)`: renumbers equations and refreshes cross-references.
4. `insert_equation_reference(document_id, number, source="mathtype"|"visualtex_ole"|"office_equation", location=...)`: inserts a live cross-reference that tracks renumbering.

## 6. Sizing, Proportions & Layout Repair

- **Sizing**:
  - Single formula: `set_formula_font_size(document_id, formula_id=..., font_size_pt=...)`.
  - Document-wide by kind: `set_formula_font_size(document_id, kind="inline"|"display", follow_text=true)` (inherits local body/table font size) or pass explicit `font_size_pt` matching the current project's specification. Note: Word remembers the kind size for subsequent insertions, and numbered display equation numbers follow the formula's size.
  - Check whether the manuscript uses distinct body vs. table formula sizes before running a document-wide fixed `font_size_pt`; if body and table differ, prefer `follow_text=true` or scope table formulas separately.
- **MathType MTEF Factory Defaults (Built into VisualTeX)**:
  - Fresh `format="mathtype"` formulas created/converted by VisualTeX embed MathType 7.8 factory `Times+Symbol` preferences:
    - **Sizes**: `Full` = requested `font_size_pt` (default `12 pt`), `Script` = `58%`, `ScriptScript` = `42%`, `Symbol` = `150%`, `SubSymbol` = `100%`, `User1` = `75%`, `User2` = `150%`.
    - **Key Spacing**: `LineSpacing` = `150%`, `MatrixRowSpacing` = `150%`, `MatrixColSpacing` = `100%`, `SuperscriptHeight` = `45%`, `SubscriptDepth` = `25%`, `SubSupGap` = `8%`, `NumerHeight` = `35%`, `DenomDepth` = `100%`, `PrimeHeight` = `45%` (all 30 spacing entries match `Times+Symbol 12.eqp`).
    - **Styles**: `Text / Function / Number / User2` = `Times New Roman`, `Variable` = `Times New Roman` (Italic), `Vector` = `Times New Roman` (Bold), `LCGreek` = `Symbol` (Italic), `UCGreek / Symbol` = `Symbol`, `User1` = `Courier New`, `MTExtra` = `MT Extra`, `TextFE` (CJK) = `宋体`.
  - **Existing MathType caveat**: `update_formula` keeps the original formula's MTEF prefix verbatim. To reset legacy custom-ratio MathType formulas back to factory defaults, redraw them with `convert_formulas` or recreate them cleanly.
- **VisualTeX-Native Font Preferences** (for `visualtex_ole` / `render_latex`, independent of MathType MTEF):
  - Configured in VisualTeX desktop Settings (`editor-preferences.json`): `formulaLetterFont` (`"katex"` vs `"times"`/`newtxmath`), `formulaFaces` (`letter`/`greek`/`digit` overrides such as `"Times New Roman"`), and `formulaChineseFont` (`"songti"`, etc.). Switching `formulaLetterFont` to `"times"` aligns VisualTeX's operators/brackets/radicals with Times-style prose.
- **Layout repair**:
  - Call `repair_display_formulas(document_id)` (single undo step) to re-center display formulas shifted by paragraph indents, style overrides, or exact line spacing and restore right-aligned numbers.
  - For inline fractions under tight fixed line spacing (e.g., 16 pt), prefer single-line slash notation (`a/b`) over tall `\frac{a}{b}` to avoid vertical clipping.
  - Check academic formatting conventions for post-equation "式中/其中" explanation paragraphs (typically flush-left with zero first-line indent, not 2-character indented).
