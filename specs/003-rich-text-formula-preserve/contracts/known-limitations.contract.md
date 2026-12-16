# Contract: Known Limitations Record

**Feature**: 003-rich-text-formula-preserve

**Artifact**: `docs/user/guide/office-limitations.md` with `docs/user/guide/office-limitations.zh.md` and `docs/user/guide/office-limitations.i18n.yaml`.

**Audience**: Product users and support engineers. The package README remains the developer-facing contract and links this public record.

## Entry fields

Each entry is one row in the record's machine-readable block and one matching prose row.

| Field | Type | Required | Meaning |
| --- | --- | --- | --- |
| `classId` | `ResidualClassId` | Yes | Closed id from the edit-or-refuse contract |
| `construct` | `string` | Yes | The stored construct in plain language |
| `outcome` | `string` | Yes | Carried/not editable, and the condition that refuses |
| `reason` | `string` | Yes | Why a faithful edit is not available |
| `alternative` | `string` | Yes | What the user can do instead |
| `elements` | `readonly string[]` | Yes | Exact refusal tokens for the class: XML element names (`w:drawing`, `w:sdt`, `m:oMath`, ...) or the XLSX prose names (`rich-text shared string`, `rich inline text`); at least one |
| `fixture` | `string` | Yes | Corpus fixture that demonstrates the class |
| `test` | `string` | Yes | Test name that asserts the outcome |
| `editable` | `false` | Yes | No residual class is editable in this increment |

## Closed coverage

The record MUST contain exactly these class ids, once each:

1. `rich-text-shared-string-cell`
2. `rich-text-inline-string-cell`
3. `mixed-text-and-image`
4. `mixed-text-and-object`
5. `mixed-text-and-field`
6. `body-content-control`
7. `inline-content-control`
8. `field`
9. `formula`

A class absent from the record is a missing documented outcome. A record class not in this list is an untested or out-of-scope claim.

## Rules

1. **One home.** The public record is the only user-facing limitations page for these constructs. The package README may keep implementation-level constraints and links the public page instead of duplicating its rows.
2. **Outcome matches behavior.** Each entry's `outcome` matches the refusal or carry behavior asserted by its `test`; every refusal element token for the class appears in that entry's `elements` list.
3. **Evidence required.** Every fixture exists in `packages/document/office-exchange/tests/fixtures/`; every test name exists in the referenced spec file and covers the entry's construct.
4. **No untested claim.** The record does not describe a construct or behavior that no fixture and test cover. A construct absent from the corpus may still be preserved, but the record makes no claim about it.
5. **No editable-formula claim.** The formula entry states that Office Math is preserved when untouched and refused when its paragraph is edited. It names the feasibility assessment as supporting evidence and does not describe editable LaTeX as delivered or scheduled. The public page does not link an unpublished spec file; the developer package README links the feature-local report.
6. **Update together.** A change to a documented outcome, a refusal element name, or a class membership updates the record, its Chinese pair, the package README link, and the evidence in the same change.
7. **Localized pair.** The English and Chinese pages carry the same class ids and rows; `verify-translation-pairing` records the pair.
8. **Reachable.** The page is linked from the package README and from the user guide's navigation, and registered in `homeAndGuide` in `website/docs.ts` so the documentation website publishes the `root` and `en` pair.

## Verification

- `pnpm exec tsx scripts/verify-office-limitations.ts` checks the closed class set, duplicate and missing ids, fixture existence, test reference, and the no-editable-formula rule.
- `packages/document/office-exchange/tests/write-postcondition.spec.ts` and `ooxml-preservation.spec.ts` assert the outcomes the record describes.
- `pnpm run verify-translation-pairing` and `pnpm run doc-sync` check the bilingual pair, links, and documentation gates.
- A new refused-save step in `apps/web/tests/document-preview.e2e.ts`, captured as a keyless Web snapshot, confirms the user-visible refusal path.

## Compatibility

The record is a documentation artifact. It adds no API, event, persisted field, or dependency, and it does not change `SESSION_FORMAT_VERSION` or the editable format set. Removing a class from the record requires deleting its behavior and its evidence in the same reviewed change; adding a class requires a fixture, a test, and a closed-list update first.
