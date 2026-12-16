# Feasibility Validation: Editable LaTeX Formula Input

**Feature**: 003-rich-text-formula-preserve
**Date**: 2026-11-27
**Status**: evidence deliverable only — no capability, no dependency, no date

This report answers the fixed six-question set from FR-015 and plan R8. It inspects the installed editor platform and the available OMML/LaTeX conversion paths, then states a recommendation with conditions. It does not implement editable formulas, adopt a dependency, or promise a delivery date. No editable-formula capability ships in this increment.

Method: local package manifests, the installed type declarations, the product source, and `pnpm-lock.yaml` were inspected directly. Upstream npm registry metadata was read once on 2026-11-27 as research input; nothing was downloaded or installed. Every claim below names its evidence.

---

## Q1. Does the installed Univer Docs platform expose an equation node or an equation plugin?

**Answer: No.** The installed platform has a reserved enum value for an equation paragraph element, but no equation node type, importer, renderer, UI, or plugin package.

| Evidence | Result |
|---|---|
| `packages/client/ui-office-editor/package.json` | Pins `@univerjs/*` 1.4.0: `core`, `data-validation`, `drawing`, `preset-docs-core`, `preset-sheets-core`, `presets`, `sheets-conditional-formatting`, `sheets-data-validation`, `sheets-drawing`, `sheets-hyper-link`. No equation or math package. |
| `@univerjs/preset-docs-core@1.4.0` dependencies | `@univerjs/design`, `@univerjs/docs`, `@univerjs/docs-ui`, `@univerjs/engine-formula`, `@univerjs/engine-render`, `@univerjs/network`, `@univerjs/ui`. No equation plugin. |
| `@univerjs/docs@1.4.0` and `@univerjs/docs-ui@1.4.0` `lib/` | Case-insensitive search for `equation`: 0 matching files in either package. |
| `@univerjs/core@1.4.0` `lib/types/types/interfaces/i-document-data.d.ts:793-804` | `ParagraphElementType` includes `EQUATION = 6` between `HORIZONTAL_RULE` and `DRAWING`. No `IEquation` interface, no equation field on `IDocumentData`, and no other `EQUATION` reference in the installed core types. Enum membership is a reservation, not an implementation; the same enum also reserves `PERSON = 8` and `RICH_LINK = 9`. |
| `@univerjs/engine-formula@1.4.0` | The spreadsheet formula-calculation engine pulled in by `preset-sheets-core`; it is not math typesetting and has no OMML surface. |
| `packages/client/ui-office-editor/src` | No `equation` or `omml` reference. |
| npm registry, scope search `@univerjs docs` (2026-11-27) | Upstream 1.6.2 (published 2026-11-25) lists `docs`, `docs-ui`, `docs-drawing`, `docs-hyper-link`, `docs-thread-comment`, and their presets. No equation or math package, including in `preset-docs-advanced`. A search for `univer equation` returned no matching package. |

The document model does have opaque-content surfaces — `customBlocks`, `docxRawCustomBlocks`, `docxRawBlocks`, and `docxExportExcludedRanges` (`i-document-data.d.ts:187-196`; `ICustomBlock` at `:567-579`; `IDocxRawBlock` at `:580-583`). These carry bytes for lossless round-trip; they neither represent nor render an equation.

---

## Q2. Which OMML-to-LaTeX and LaTeX-to-OMML paths exist, under which licenses and maintenance, and is any installed?

**Answer: none is installed.** Every available path is either an uninstalled third-party package, an external application, or a proprietary component. The only math-related runtime in the product is a display-only TeX renderer for Markdown text.

### Installed evidence

| Evidence | Result |
|---|---|
| `packages/document/office-exchange/package.json` dependencies | `@deepseek-ai/libreoffice-kit`, `@forwork/*`, `exceljs` 4.4.0, `fast-xml-parser` 5.11.1, `fast-xml-validator` 1.4.2, `fflate` ^0.8.3. No OMML, MathML, or LaTeX converter. |
| `packages/document/office-exchange/src/provider/legacy.ts:1-15` | `libreoffice-kit` is used only to convert legacy `.doc`/`.xls`/`.ppt` binaries to editable formats. It is an application-level converter, not a per-formula OMML↔LaTeX path, and it rewrites the whole document. |
| `pnpm-lock.yaml` | `katex` 0.16.47 (via `micromark-extension-math@3.1.0`) and `katex` 0.18.7; `@types/katex`; optional `markdown-it-mathjax3`. |
| `packages/client/ui-primitives/package.json:34` | Declares `katex` `^0.18.7` as a devDependency. |
| `packages/client/ui-primitives/src/markdown/katex.tsx:20`, `src/markdown/render.tsx:432` | Imports KaTeX to render `$...$` and ```` ```math ```` fences in Markdown messages to HTML/MathML. Display only: no equation node, no OMML input or output. |

Correction to the plan's working assumption: plan R8 and `plan.md:124` state that KaTeX appears only in the documentation toolchain. Inspection shows it is also a pre-existing client dependency of `ui-primitives` for Markdown display. It still is not an OMML/LaTeX conversion path, and this feature adds neither a dependency nor a usage.

### Upstream paths (research input, not installed)

| Path | Package / component | Direction | License | Maintenance signal |
|---|---|---|---|---|
| OMML → MathML | `omml2mathml` 1.3.0 | OMML → MathML (XSLT) | Apache-2.0 | Last publish 2017-07-07; dormant. |
| MathML → OMML | `mathml2omml` 0.5.0 | MathML → OMML (XSLT) | **LGPL-3.0-or-later** | Published 2025-03-14; active fork line (`mathml2omml-plus` 0.6.4, 2026-08-21). Copyleft: adoption requires a license decision. |
| OMML → LaTeX | `dwml-ts` 0.5.3 | OMML → LaTeX, TypeScript | Apache-2.0 | Published 2026-09-03; dependencies `txml` ^6, `entities` ^8; package description claims "100% fidelity" — an author claim not verified here. |
| LaTeX → OMML | `latex-to-omml` 2.1.1 | LaTeX → OMML | MIT | Published 2026-01-07; depends on `mathjax-node` ^2.1.1 (Node-only, MathJax v2 line) and transitively on `mathml2omml` (LGPL). Engines: Node >= 12. |
| LaTeX ↔ OMML | `@quirekit/math-omml` 0.0.3 | bidirectional | MIT | Published 2026-11-11 at version 0.0.3; no engines declared; maturity unproven. |
| TeX → MathML | MathJax (Apache-2.0) / KaTeX (MIT) | TeX → MathML or HTML | permissive | Requires a second MathML → OMML step; KaTeX implements a LaTeX subset. |
| MathML → LaTeX | `mathml-to-latex` 1.8.0 | MathML → LaTeX | MIT | Active (GitHub trusted publishing); completes an OMML → MathML → LaTeX chain. |
| Whole-document conversion | Pandoc | OMML ↔ LaTeX inside DOCX | GPL ("Pandoc is free software, released under the GPL", pandoc.org) | External Haskell binary; rewrites the whole document, so it cannot preserve untouched bytes. |
| Office-internal | Microsoft `MML2OMML.XSL` | MathML → OMML | Proprietary; ships with Microsoft Office | Not redistributable and not available on the validation host. |

The practical consequence: any embeddable path is a chain (OMML → MathML → LaTeX or LaTeX → MathML → OMML), each link with its own fidelity loss, or a young single-package converter whose fidelity claim is unverified. The only permissively licensed link from MathML to OMML found in the registry is LGPL-3.0-or-later.

---

## Q3. Can an equation render and be edited without re-encoding untouched formulas?

**Answer: not with the installed platform; feasible in principle only under the conditions in Q6.**

What exists today:

1. **Untouched formulas are preserved byte-for-byte.** The DOCX save path splices at unit granularity: units outside the edit keep their source bytes; only an edited unit is rendered from the document model (`src/provider/docx.ts` `writeDocumentSourceBytes`, the `classifyCoupled` seam at `:1091-1114`). A no-edit save returns the source bytes unchanged.
2. **The model has no equation representation.** OMML is not in `WORD_CONTENT_ELEMENTS` (`src/source/splice.ts:335-351`); the only OMML token in the provider source is `oMath` inside the run-property child-order table (`src/provider/docx.ts:2297`). `m:oMath` therefore falls through `isContentElement` and is classified as a construct the renderer does not reproduce (`scanStructure` at `src/source/splice.ts:1141-1178`; `candidateDetail` fallback at `:1117-1139`). The current behavior is the existing test: editing a formula paragraph refuses with `m:oMath` named (`tests/write-postcondition.spec.ts:329-353`), while a formula in an untouched paragraph survives (`tests/ooxml-preservation.spec.ts:299-303`).
3. **The equation is not rendered or selectable in the editor.** Because there is no node, the formula contributes no text or drawing to the Univer document stream. Users see the surrounding paragraph text only.

What rendering and editing would require:

- an equation paragraph element with a renderer (nothing exists beyond the reserved enum);
- an OMML importer (`m:oMath`/`m:oMathPara` → node) and exporter (node → OMML) inside the exchange layer;
- an editing surface (linear/LaTeX input, preview, caret and selection behavior, undo/redo) that obeys Univer stream-offset invariants;
- equation-level carry for every formula that is *not* being edited inside a paragraph that *is* re-rendered; the current raw-block mechanism is paragraph/run-level, so a re-rendered paragraph must either carry each untouched formula as an anchored raw span or re-encode it.

The binding constraint: a whole-paragraph re-render defeats the byte-identity guarantee for any other formula in that paragraph unless each untouched formula is kept as source XML. That is achievable with per-formula raw spans, but it is new writer machinery and must be proved by postcondition tests; without it, editing one formula can silently re-encode its neighbors.

---

## Q4. Which fidelity and round-trip risks affect matrices, delimiters, fonts, spacing, and Office-specific math?

| # | Risk | Why it matters |
|---|---|---|
| R1 | **Matrices** (`m:m`, `m:mr`) | Column justification, inter-column spacing, and bracket style are encoded in OMML layout properties; LaTeX re-layout changes spacing and can change alignment. Converters commonly linearize or drop `m:mc`/`m:mr` properties. |
| R2 | **Delimiters** (`m:d` with `begChr`/`endChr`/`sepChr`) | Word stores the literal delimiter characters, including unmatched or empty delimiters. `\left...\right` cannot express every combination; conversion can substitute or drop custom characters. |
| R3 | **Fonts and glyph coverage** | Word lays out math in Cambria Math and stores per-run `w:rPr` font, size, and color inside `m:r`. LaTeX math fonts and metrics differ; script variants (`m:scr`, e.g. script/calligraphic/fraktur/double-struck) have no uniform LaTeX mapping. |
| R4 | **Spacing and layout** | Manual breaks (`m:brk`), alignment (`m:aln`), and control properties (`m:ctrlPr`, `m:rPr` with `m:sty`) are Word layout instructions with no direct LaTeX equivalent; a converter either drops them or approximates them. |
| R5 | **Office-specific constructs** | Equation arrays (`m:eqArr`), n-ary operators (`m:nary`), limits (`m:limLow`/`m:limUpp`), group characters (`m:groupChr`), boxes (`m:box`, `m:borderBox`), and phantom placeholders (`m:phant`) have partial or no LaTeX spelling. Word's linear-format auto-conversion adds further producer-specific shapes. |
| R6 | **Serialization identity** | Even a semantically identical conversion changes namespace prefixes, attribute order, and whitespace. Re-encoding an untouched formula would change its bytes and violate the feature's preservation guarantee; only source carry is acceptable for untouched formulas. |
| R7 | **Converter coverage and maturity** | KaTeX implements a LaTeX subset (no `\newcommand`, limited macros; `strict: 'ignore'` needed for some input). `latex-to-omml` depends on the Node-only, MathJax-v2-era `mathjax-node` and inherits LGPL `mathml2omml`. `@quirekit/math-omml` is at 0.0.3. Any fidelity claim must be independently reproduced. |
| R8 | **Application acceptance** | No desktop Word or Excel is installed on the validation host; LibreOffice is used only as an import/render smoke and reports no repair diagnostics. Word's repair-free acceptance of re-encoded OMML cannot be claimed from local evidence. |

Untouched-content preservation is a separate axis: it is proven today for units outside the edited span, and it is exactly what the equation-level carry requirement in Q3 must extend to formulas inside a re-rendered paragraph.

---

## Q5. Which building blocks exist, must be built, or are unproven?

| Building block | Status | Evidence / note |
|---|---|---|
| Byte-preserving unit splice (untouched units copied from source) | **exists** | Spec 002 architecture; `src/provider/docx.ts` line-splice writer; no-edit identity test. |
| Opaque raw carry surfaces in the document model | **exists** | `docxRawBlocks`, `docxRawCustomBlocks`, `docxExportExcludedRanges` (`i-document-data.d.ts:187-196`); `RAW_ELEMENT_TAGS` (`src/provider/docx.ts:748-754`). |
| Refusal vocabulary and provider `unsupported-feature` path | **exists** | `ConstructIntersection`, `classifyIndependentProperties`, `candidateDetail`; existing refusal tests. |
| Display-only TeX rendering (Markdown) | **exists** | KaTeX in `ui-primitives`; display only, no OMML. |
| OMML ↔ MathML XSLT converters | **exists upstream, not installed** | `omml2mathml` (Apache-2.0, dormant since 2017), `mathml2omml` (LGPL-3.0-or-later, 2025). |
| OMML ↔ LaTeX converters | **exists upstream, not installed, unverified** | `dwml-ts` (Apache-2.0, 2026), `latex-to-omml` (MIT + LGPL transitive), `@quirekit/math-omml` 0.0.3 (MIT). |
| Equation paragraph node, renderer, and editor UI in Univer Docs | **must-build** | Only `ParagraphElementType.EQUATION = 6` is reserved; no interface, renderer, plugin, or upstream package at 1.6.2. |
| OMML importer and exporter in the exchange layer | **must-build** | No `m:` handling in the provider; `m:oMath` is currently only a refusal candidate. |
| Equation-level raw carry for untouched formulas inside a re-rendered paragraph | **must-build** | Current raw blocks are paragraph/run anchored; no per-formula span carry or identity check. |
| Conversion-failure fallback that refuses rather than degrades | **must-build** | Provider currently refuses on classification only; a converter adds new failure modes that need the same postconditions. |
| Fidelity corpus and round-trip evidence (matrices, delimiters, arrays, fonts, spacing) | **must-build** | No equation-editing corpus exists; current fixtures prove preservation and refusal only. |
| Round-trip fidelity of arbitrary Word equations through any available path | **unproven** | Author claims only; no independent evidence in this repository. |
| Browser/runtime viability and licensing of a converter chain | **unproven** | LGPL link and Node-only MathJax v2 dependency; needs a dependency and license decision. |
| Word repair-free acceptance of re-encoded OMML | **unproven** | No desktop Word on the validation host; LibreOffice smoke cannot certify it. |
| Compatibility of a third-party equation node with Univer stream/offset invariants | **unproven** | No equation node exists to test; custom-block mechanics suggest a path, not a solution. |

---

## Q6. Recommendation and conditions

**Recommendation: `feasible-under-conditions`.** Editable LaTeX input is not feasible as a drop-in on the installed platform, and it is not delivered or scheduled by this increment. It becomes feasible only if the conditions below are met and evidenced.

Conditions:

1. **Equation node and editing surface.** Adopt or build an equation paragraph element with renderer, selection/caret behavior, input UI, undo/redo, and localization that satisfies Univer's document-stream invariants. Nothing installed provides this.
2. **OMML importer and exporter.** Build OMML↔node conversion in `office-exchange`, retaining the original OMML for every imported formula.
3. **Never re-encode untouched formulas.** Keep source-unit carry for untouched units and add equation-level raw carry, with a byte-identity assertion, for every unedited formula inside a re-rendered paragraph.
4. **Refuse rather than degrade.** Any conversion or carry uncertainty must refuse with the existing named-construct vocabulary before a byte is written; no partial rewrite, no fallback flattening.
5. **Dependency and license decision.** Any converter is a new dependency under Principle VII. The only permissive MathML→OMML link found is LGPL-3.0-or-later; a copyleft dependency is not acceptable without an explicit legal decision. Prefer a maintained, permissively licensed path, and record the decision separately.
6. **Fidelity corpus and acceptance evidence.** Prove round-trip behavior for matrices, delimiters, equation arrays, script fonts, spacing, and Office-specific constructs, and obtain Word (or documented equivalent) acceptance evidence before any claim of fidelity.
7. **Postconditions.** Extend the existing evidence set: source-hash unchanged on refusal, no save fact, no content-version advance, byte identity for untouched formulas, OPC validity, and application import/render.
8. **No date.** No delivery date is promised, and a future increment must re-run this validation against the then-installed platform and dependency set.

**No editable-formula capability ships in this increment. No dependency is adopted by this feature. No delivery commitment is made.**

---

## T044 verification: no dependency added and no editable-formula surface exists

| Check | Command | Result |
|---|---|---|
| Manifests and lockfile untouched | `git status --short package.json pnpm-lock.yaml pnpm-workspace.yaml packages/document/office-exchange/package.json` | Empty output. |
| Exchange dependencies unchanged | `packages/document/office-exchange/package.json` | `@deepseek-ai/libreoffice-kit`, `@forwork/*`, `exceljs`, `fast-xml-parser`, `fast-xml-validator`, `fflate`; no math package. |
| No OMML surface in client or Web app | `grep -rni "omml\|oMathPara" packages/client apps/web --include='*.ts' --include='*.tsx'` | No matches. |
| No equation surface in client or Web app | `grep -rni "equation" packages/client apps/web --include='*.ts' --include='*.tsx'` | One unrelated comment in a Web test; no product code. |
| Univer pins unchanged | `packages/client/ui-office-editor/package.json` | `@univerjs/*` 1.4.0 set as listed in Q1; no math package. |
| KaTeX is display-only and pre-existing | `packages/client/ui-primitives/package.json:34`, `src/markdown/katex.tsx` | Pre-existing devDependency; renders Markdown TeX only; not introduced by this feature. |

---

## Evidence index

- `packages/client/ui-office-editor/package.json` — installed Univer plugin set.
- `@univerjs/preset-docs-core@1.4.0` package manifest — preset dependency set.
- `@univerjs/docs@1.4.0`, `@univerjs/docs-ui@1.4.0` `lib/` — no equation symbol.
- `@univerjs/core@1.4.0` `lib/types/types/interfaces/i-document-data.d.ts:187-196`, `:567-583`, `:793-804` — document-model opaque surfaces, `ICustomBlock`, `ParagraphElementType.EQUATION`.
- `packages/document/office-exchange/package.json` — product dependencies.
- `packages/document/office-exchange/src/provider/legacy.ts:1-15` — `libreoffice-kit` scope.
- `packages/document/office-exchange/src/provider/docx.ts:748-754`, `:1091-1114`, `:2297`, `:5390-5420` — raw element tags, coupled classification seam, OMML property token, raw emission.
- `packages/document/office-exchange/src/source/splice.ts:335-351`, `:1101-1109`, `:1117-1139`, `:1141-1178` — content elements, `isContentElement`, candidate detail, structure scan.
- `packages/document/office-exchange/tests/write-postcondition.spec.ts:329-353` — formula-paragraph refusal.
- `packages/document/office-exchange/tests/ooxml-preservation.spec.ts:299-303` — formula survival outside the edit.
- `packages/client/ui-primitives/package.json:34`, `src/markdown/katex.tsx:20`, `src/markdown/render.tsx:432` — KaTeX display path.
- `pnpm-lock.yaml` — `katex` 0.16.47 and 0.18.7 entries; no OMML converter.
- npm registry metadata read 2026-11-27: `mathml2omml` 0.5.0 (LGPL-3.0-or-later), `omml2mathml` 1.3.0 (Apache-2.0), `dwml-ts` 0.5.3 (Apache-2.0), `latex-to-omml` 2.1.1 (MIT), `@quirekit/math-omml` 0.0.3 (MIT), `mathml-to-latex` 1.8.0 (MIT), `@univerjs/docs` 1.6.2 package list.
- pandoc.org — "Pandoc is free software, released under the GPL."
