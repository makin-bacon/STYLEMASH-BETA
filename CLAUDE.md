# CLAUDE.md

Working notes for Claude Code in this repo. **Every change made to this project
gets an entry in the [Change log](#change-log) at the bottom of this file.**

## What this is

StyleMash — a local-only, client-side browser tool that standardizes text
formatting in Word documents. A `.docx`/`.dotx` is parsed in the browser
(JSZip + `DOMParser`), every distinct *resolved* text appearance is listed,
and the user folds groups of them into clean named styles, then downloads the
result. Nothing is uploaded anywhere. See `README.md` for the user-facing docs.

## Commands

| Command | Notes |
|---|---|
| `npm run dev` | Vite dev server — **the documented primary way users run this app**, so dev-only behaviour (React StrictMode!) is production behaviour here. |
| `npm run build` | `tsc -b` (app + node + **tests**) then `vite build`. |
| `npm test` | Vitest, jsdom environment. |
| `npm run lint` | Oxlint. |

## Architecture

- `src/lib/ooxml/` — all OOXML logic, framework-free and directly unit-tested.
  This is where the real complexity lives.
- `src/hooks/useDocxWorkspace.ts` — the single reducer owning all workspace
  state (parsed doc, style report, user styles, selection, modals, undo).
- `src/components/` — presentational; no OOXML knowledge beyond reading a
  `FormattingSignature`.
- `tests/` — mirrors `src/lib/ooxml/` plus two React tests.

### Load-bearing invariants

Break any of these and the output document is quietly corrupt — Word's "needs
repair" prompt is the usual symptom.

1. **The reducer must stay pure.** `documentXml`/`stylesXml`/`numberingXml` are
   mutated *in place* all session long (so live `RunRef` Element pointers stay
   valid), but that mutation happens in `useDocxWorkspace`'s **action
   creators**, never in the reducer. React invokes a reducer more than once per
   dispatch — StrictMode does it on *every* dispatch — so a mutating reducer
   applies each merge twice. Action creators read current state through
   `stateRef`, do the work, and dispatch the finished result.
2. **`<w:rPr>` children have a fixed schema order** (`RPR_CHILD_ORDER` in
   `constants.ts`). Always insert via `insertRPrChildInOrder()`; never
   `appendChild` a new rPr child.
3. **`w:rStyle` may only point at a character style; `w:pStyle` only at a
   paragraph style.** Anything dispatching to a merge must branch on
   `UserStyleRecord.kind` (`mergeStyles` vs `mergeParagraphStyle`).
4. **A `<w:p>` can contain other `<w:p>`s** (text boxes:
   `w:drawing → … → w:txbxContent → w:p`). Attribute a run to its *nearest*
   ancestor paragraph — use `getOwnRuns()` from `styleReport.ts`, not a raw
   `getElementsByTagNameNS(NS.w, 'r')` descendant scan.
5. **A brand-new `word/numbering.xml`** (created for a document's first list
   style) must also be registered in `[Content_Types].xml` *and*
   `word/document.xml.rels`, or Word ignores the part entirely. See
   `serializeDocx.ts#ensureNumberingPartRegistered`.
6. **`JSZip#clone()` shares its `.files` table by reference.** Use
   `contentMerge.ts#cloneZipForOutput` when producing a zip derived from
   another live `ParsedDocx`.

### Deliberate v1 scope limits (documented, not bugs)

Headers/footers/footnotes aren't scanned; `w:themeTint`/`w:themeShade` aren't
applied; toggle properties use last-writer-wins rather than the spec's XOR
semantics; paragraph-mark run properties (`w:pPr/w:rPr`) are ignored; the
content-merge path doesn't reconcile `w:numId` or relationship ids.

### Features currently switched off in the UI

Both are fully wired up (state, handlers, dialogs, tests) but hidden behind a
hardcoded `false`, awaiting more work:

- **Bulk-match to Document B** — `src/components/StyleReportPanel.tsx`, the
  `{false && hasReferenceStyles && …}` block. This is also the one thing
  Oxlint warns about (`no-constant-binary-expression`).
- **Merge content into Document B** — `CONTENT_MERGE_ENABLED` in
  `src/components/DocumentPreviewPanel.tsx`.

## Standing rule: UI changes update the docs and the walkthrough

**Any time the UI changes (a label, a button's position or order, a panel's
layout, a new/removed control, a renamed feature), update the user-facing docs
and the guided tour in the same change** - the owner asked for this explicitly.
Stale button names/positions have already slipped through several times.
Checklist (grep for the old label/position first):

- `src/lib/walkthrough.ts` - step copy **and** the `data-tour="..."` anchors on
  the components. Check the spotlight still covers what the step's text names
  (e.g. the last step highlights the whole New Styles footer). The step strings
  are JS string literals: watch quotes/apostrophes.
- `src/content/about-content.md` - the About modal's text (plain prose; blank
  lines separate paragraphs; `- ` bullets; see its 2026-09-21 changelog entry).
- `README.md` - "Using the app" walkthrough steps.
- In-UI copy that names controls: the New Styles empty-state text
  (`UserStylesPanel.tsx`) and panel info tooltips.
- Tests that assert labels or tour anchors (`tests/walkthrough*.test.*`,
  `tests/appHeader.interaction.test.tsx`).
- A dated entry at the bottom of this file, and verify the tour step in Chrome.

## Gotchas for a fresh session

- **This became a git repository mid-session on 2026-09-18** (single
  "Initial commit"). Earlier advice in this file assumed no history existed —
  that's stale; `git log`/`git diff` now work normally. Commit/push only when
  the user asks, per standing instructions.
- **`npm run lint` fails on an odd-numbered Node** (19/21/23) with
  `Cannot find module '@oxlint/binding-darwin-arm64'`. Oxlint's native binding
  is an optional dependency npm skips on an unsupported engine. Fix: install
  an LTS release (18/20/22) and reinstall `node_modules` under it — e.g. on
  this machine, `brew install node@20 && brew unlink node && brew link
  --overwrite node@20`, then `rm -rf node_modules && npm install`. A
  same-major-version symlink under `/opt/homebrew/opt/node@20` is not proof
  Node 20 is actually installed — check `readlink` before trusting it; it can
  point straight back at the odd-numbered Cellar keg if only the default
  `node` formula was ever installed.
- **"Edit XML" (`XmlEditorModal`, `useDocxWorkspace.ts#openXmlEditor`) has no
  UI entry point.** The reducer, action, undo support, and modal are all
  intact and covered by tests, but no component ever calls
  `actions.openXmlEditor()` — grep confirms it. Don't describe this as
  available to end users until something wires it up.

---

## Change log

### 2026-09-18 — Code review pass, then fixes

Full read-through of the codebase (no prompt history was saved from the
original build). Three correctness bugs found, each reproduced with a failing
test before being fixed. All 70 tests pass; `npm run build` and `npm run lint`
are clean.

#### Fixed: every merge silently created a duplicate, orphaned `<w:style>`

`src/hooks/useDocxWorkspace.ts` — the reducer called `mergeStyles()` /
`mergeParagraphStyle()` / `addDefaultStyles()` / `removeStyleById()` /
`applyXmlFragmentToRunRefs()` directly, i.e. it performed side effects. React
StrictMode (enabled in `src/main.tsx`) invokes a reducer twice per dispatch, so
every merge ran twice: the second run saw the style the first had just created,
generated a colliding-but-distinct id (`MyStyle` → `MyStyle1`), and left the
first definition behind unreferenced. A paragraph/list merge also created a
second orphaned `<w:abstractNum>`/`<w:num>` pair each time. *"+ Defaults"* added
34 style definitions instead of 17. Because `npm run dev` is the documented way
to run this app, every saved document was affected.

Restructured so the reducer is pure: all mutating work moved into the action
creators (which run exactly once per gesture and read current state via a
`stateRef`), with the reducer only storing already-computed results. Actions
renamed to past-tense result actions (`MERGE_APPLIED`, `XML_EDIT_APPLIED`,
`BULK_MERGE_APPLIED`, `DEFAULT_STYLES_ADDED`, `USER_STYLES_CLEARED`,
`UNDO_APPLIED`, `REFERENCE_DOC_REMOVED`, plus a shared `ACTION_FAILED`).

This also removed the `pristineSnapshotCache` `WeakMap`, which existed purely to
work around the same double-invocation for undo snapshots — with the mutations
out of the reducer it has nothing left to guard.

#### Fixed: bulk-merge applied a paragraph style through `w:rStyle`

`src/lib/ooxml/bulkMergeMatchedStyles.ts` — always called `mergeStyles()`
(the character-style path), even for a `kind: 'paragraph'` record. A Document B
list style materializes as exactly that (`referenceDocStyles.ts`), so merging
into one wrote `<w:rStyle w:val="…">` pointing at a
`<w:style w:type="paragraph">` — invalid OOXML that Word can't resolve — while
leaving the paragraph on its old `w:pStyle` and old list. Now branches on
`record.kind`, matching what the single-target "Merge N selected here" flow
already did. (Reachable only once the bulk-match UI is switched back on.)

#### Fixed: text-box runs counted and rendered twice

`src/lib/ooxml/styleReport.ts`, `src/components/DocumentPreviewPanel.tsx` — both
walked `paragraphEl.getElementsByTagNameNS(NS.w, 'r')`, a descendant scan. A
`<w:p>` containing a text box nests whole paragraphs inside itself, so every run
in a text box was attributed to both its own paragraph and the anchor
paragraph: inflated occurrence counts, double-rendered preview text, and the
same run merged twice. Added `getOwnRuns()`, which keeps the descendant scan
(so `w:hyperlink`/`w:ins`/`w:sdt`-wrapped runs are still found) but filters to
runs whose nearest ancestor `<w:p>` is the paragraph being processed.

#### Fixed: "Edit XML" was not undoable

`applyXmlEdit` mutated the document without pushing an undo snapshot, so the
Undo button skipped straight past it to the previous merge. It now snapshots
like every other mutating action.

#### Type-checking gaps closed

- `tsconfig.app.json` had no `"strict"` — `strictNullChecks` et al. were off for
  the whole app. `src/` turned out to be strict-clean already, so `"strict":
  true` is now on at zero cost.
- `tests/` was outside every tsconfig project, so `npm run build` never
  type-checked it. Added `tsconfig.test.json` and referenced it from the root
  project. This immediately caught five `UserStyleRecord` fixtures missing the
  required `kind`/`listFormat` fields (in `bulkMergeMatchedStyles.test.ts`,
  `referenceDocStyles.test.ts`, `styleReport.test.ts`); all corrected.

#### Tests added (60 → 70)

- `tests/workspaceReducer.test.tsx` (new, 8 tests) — mounts `useDocxWorkspace`
  inside `<StrictMode>`, exactly as `main.tsx` does, and asserts a character
  merge, a list merge and `"+ Defaults"` each produce exactly one definition;
  plus undo of a merge, undo of an XML edit, and inline merge-failure handling.
- `tests/styleReport.test.ts` — a run inside a `w:txbxContent` text box is
  counted once.
- `tests/bulkMergeMatchedStyles.test.ts` — a paragraph-kind reference record is
  applied via `w:pStyle`, never `w:rStyle`.

#### Not changed (flagged for a decision)

- The two features hidden behind a hardcoded `false` (see above) — left as-is;
  deleting or re-enabling them is a product call.
- README/UI terminology drift (see above).
- `npm run lint` failing under Node 21 — an environment issue, not a repo one.
  Lint *was* verified during this pass by temporarily installing the missing
  `@oxlint/binding-darwin-arm64`: it reports nothing beyond the known
  `no-constant-binary-expression` warning on the intentionally-disabled
  bulk-match block. That install also pulled newer minor versions of several
  deps into `node_modules` (it bypassed the lockfile), so `npm ci` was run
  afterwards to restore the exact locked versions — `node_modules` now matches
  `package-lock.json` again and lint is back to its pre-existing broken state
  on Node 21. `package.json` and `package-lock.json` were never modified.

### 2026-09-18 — Follow-up: audited the two disabled features, fixed the environment, synced the README

#### Audited the two hidden features (kept disabled, as instructed)

Reviewed `contentMerge.ts`/`ContentMergeDialog.tsx` and the bulk-match block in
`StyleReportPanel.tsx` for correctness issues beyond the one already fixed.
Nothing else rose to "obvious bug"; one real UX rough edge found and left
alone since the feature stays off:

- The bulk-match checkbox (`{false && hasReferenceStyles && …}` block,
  `StyleReportPanel.tsx`) only *adds* matching variants to the selection when
  checked (`onSelectMatchingReferenceStyles`) — unchecking it does nothing, so
  the checkbox's visual state stops reflecting what's actually selected. Minor,
  and moot while the block is unreachable; worth a second look if it's ever
  switched back on.

Separately (not one of the two flagged features, but found while checking
UI wiring for the README): **"Edit XML" has no UI entry point at all** — see
the new Gotchas entry above. Unlike the other two, this isn't gated by a
`false` flag; the trigger was simply never wired to any component. Left as-is
per the same "don't touch dead code speculatively" reasoning, but the README
can no longer document it as a working feature (see below).

#### Fixed: Node 21 → Node 20, for real this time

The earlier "verified lint passes on Node 20" claim in the previous entry was
wrong. What looked like a Node 20 binary — `/opt/homebrew/opt/node@20/bin/node`
— was a stale symlink to `../Cellar/node/21.7.3`; `node@20` was never actually
installed, so that "test" silently ran Node 21 again. Actually installed it
(`brew install node@20`), linked it as the active `node`
(`brew unlink node && brew link --overwrite node@20` — `node` now resolves to
v20.20.2), and reinstalled `node_modules` under it (`rm -rf node_modules &&
npm install`, which respected the lockfile: React/JSZip versions unchanged).
`npm run lint` is now genuinely clean — nothing but the expected
`no-constant-binary-expression` warning on the disabled bulk-match block.
`npm test` (70/70) and `npm run build` still pass.

#### README brought in line with the actual UI

`README.md`'s "Using the app" section was written against an earlier UI: it
said *"Style Report"* / *"User-Created Styles"* / *"Do it"* / *"Save
locally"*, none of which match current copy (*"Current styles"*, *"New
Styles"*, *"Mash it"*, *"Save your file"*), and it documented **"Edit XML"**
as a working step even though (see above) there's no button anywhere that
opens it. Rewrote the numbered walkthrough to match current UI copy exactly,
dropped the Edit XML step, and added coverage for four real, working features
the old README never mentioned at all: **+ Defaults**, merging straight into
a target style via **New Styles**' "Merge N selected here", **Attach Document
B**, and **Undo**. The rest of the README (intro paragraph, requirements,
scripts table, troubleshooting) was checked against current behavior and
left untouched — it was already accurate.

Not addressed (out of scope for this pass, flagged for later):

- `HelpModal.tsx`'s placeholder copy has the same terminology drift the README
  had (*"New styles"* button, *"Do it"* button) — same root cause, different
  file. Not touched since only the README was in scope.
- `AppFooter.tsx` shows `v.0.0.2-alpha`; `package.json` says `"version":
  "0.0.2"` (no `-alpha`). Cosmetic version-string mismatch, not touched.

### 2026-09-18 — Fixed 2 moderate `npm audit` vulnerabilities

`npm install` reported 2 moderate-severity advisories, both the same root
cause: `@vitest/mocker` (vitest's mocking layer, pulled in transitively by the
`vitest` devDependency) versions 2.1.0–4.1.10 have a path-traversal /
arbitrary-file-read bug via redirected mocks
([GHSA-82fw-gwwq-j7x9](https://github.com/advisories/GHSA-82fw-gwwq-j7x9)).
Dev-only exposure (vitest never ships in `dist/`), but real: anything that can
influence a mock path while `npm test` runs could read arbitrary files.

There is no patched 3.x release — 3.2.7 was the last one; the fix landed in
4.1.11. Bumped `package.json`'s `vitest` from `^3.2.7` to `^4.1.11` (the
minimal patched version, not the newer `5.x` line — the repo's `vite@6.4.3`
satisfies vitest 4's peer range of `^6.0.0 || ^7.0.0 || ^8.0.0`, and
`@types/node@24.13.3` satisfies its `@types/node` peer range too, so no other
version bumps were needed). Ran `npm install` (no `--force`) to pick up the
new resolution — `package-lock.json` updated accordingly.

Verified: `npm audit` → 0 vulnerabilities; `npm test` → 70/70 still pass
(vitest's `RUN v4.1.11` banner is the only visible difference — no config or
test-file changes were needed); `npm run build` and `npm run lint` unaffected.

### 2026-09-18 — Real bundled default styles from a reference file; customize-defaults panel; layout moves

Version bumped `0.0.2` → `0.1.0` (`package.json` + the footer's `v.0.1.0-beta`,
was `v.0.0.2-alpha`) - the scope here is a real feature release, not a patch.

#### DEFAULT_STYLES now comes from a real reference file, not hand-typed data

The user dropped `REF-DOC/CLEAN-STYLES.docx` at the project root - a from-scratch
recreation of the original deleted TEST-DOC reference (see the 2026-08 history
this file no longer has, but `defaultStyles.ts`'s old doc comment referenced).
Extracted its actually-applied styles the same way `referenceDocStyles.ts`
extracts Document B's, via a disposable Vitest script (JSZip + jsdom's
DOMParser, no browser needed) driving this codebase's own
`resolveStyleRPr`/`trackedChildrenToSignature`/`resolveStyleListFormat`/
`buildStylePreviewMarker` - never hand-transcribed by reading raw OOXML. Every
resolved signature came out byte-identical to the old hardcoded set except one
rename (the old set's "Heading 1 No Numbering" is now "Document title" -
same signature, same role) - strong evidence CLEAN-STYLES.docx is a faithful
successor to the file that produced the original data.

One gap the "styles referenced by an explicit w:pStyle/w:rStyle" extraction
heuristic missed entirely: **"Normal"** itself, since every unstyled paragraph
in the reference file uses it *implicitly* (no w:pStyle at all) - the user
caught this in testing ("it is important that users can merge source files to
the 'Normal' style"). Added by hand via the same resolution functions, scoped
to styleId "Normal" directly. `DEFAULT_STYLES` is now 18 entries, not 17 -
guarded by a regression test (`tests/defaultStyles.test.ts`) so a future
re-extraction pass can't silently drop it again the same way.

`public/CLEAN-STYLES.docx` now ships in every build (Vite serves `public/` at
the root, confirmed present in `dist/` after `npm run build`) - both as the
extraction's data source and as a real download for users (see below). The
`REF-DOC` folder was removed once both were in place, per the user's own
instruction.

#### "Customise your own style file" - new header button + modal

New button in `AppHeader.tsx`, next to Help, **gated on a document being
loaded** (reuses the existing `filename` prop as the signal - it edits what
"+ Defaults" applies, and that button doesn't exist on the upload screen; the
user caught this too, in testing). Opens `CustomizeDefaultStylesModal.tsx`:

- `DEFAULT_STYLES` grouped by a new presentation-only `category` field
  (`DefaultStyleCategory`: Headings / Bulleted Lists / Numbered Lists / Text
  Styles - see `defaultStyles.ts#groupDefaultStylesByCategory`) into
  independently-collapsible sections, each with a live count ("N of M
  selected") and a chevron that rotates on expand/collapse. The
  expand/collapse animation is a CSS grid-template-rows trick
  (`grid-rows-[0fr]` → `grid-rows-[1fr]`) rather than a JS-measured
  max-height - animates to the content's real height with no measurement.
- A checkbox per style (see FaCheckbox below) toggles whether "+ Defaults"
  applies it - state lives in `useDocxWorkspace` as `enabledDefaultStyleNames`,
  filtered into `addDefaultStyles()`'s new third parameter
  (`enabledNames: ReadonlySet<string>`, defaulting to "every style" so
  existing callers/tests are unaffected).
- **Deliberately its own `useState`, not reducer state**: every mutating
  reducer action spreads `initialState` wholesale on `FILE_LOADED`/`RESET`
  (see the reducer's existing pattern), which would silently re-check
  everything on "Mash a different file" if this lived there. It's a user
  preference, not document state - confirmed with a regression test
  (`enabledDefaultStyleNames survives "Mash a different file" (reset)`).
- A "Download reference style file" link to `/CLEAN-STYLES.docx` - the other
  half of "make this file available as a download for users". A plain
  `<a href download>` to a `public/` asset, not an Artifact - the Artifact
  tool's "no download links" sandbox restriction doesn't apply to this real
  web app.

#### FaCheckbox - a shared checkbox glyph, mirrored into the Current Styles list

New `src/components/FaCheckbox.tsx`: a real (visually hidden, `sr-only`)
`<input type="checkbox">` for keyboard/screen-reader support, with a
FontAwesome glyph layered on top for the visible state - regular-style
(outline) square for unchecked, solid check-square for checked. Worth noting:
`@fortawesome/free-solid-svg-icons`' `faSquare` is a *filled* square, not an
outline - using it for "unchecked" renders as an ambiguous solid gray blob
with no visible border, not an empty box (caught by screenshot-testing in
Chrome, not by any unit test - there's no automated check for "does this
icon look like a checkbox"). Pulled in
`@fortawesome/free-regular-svg-icons` for the outline variant instead.

Used by both `CustomizeDefaultStylesModal` and - per the user's explicit
request to mirror the customize panel's checkbox style back into the Current
Styles list - `StyleVariantRow.tsx`, replacing its previous fully-invisible
`sr-only`-only checkbox (selection there was previously indicated by row
background color alone). The Current Styles list itself stays a flat,
non-grouped list as instructed ("don't put these style into drop downs, the
expanded view is helpful") - only the checkbox glyph is shared, not the
dropdown grouping.

New dependencies: `@fortawesome/fontawesome-svg-core`,
`@fortawesome/free-solid-svg-icons`, `@fortawesome/free-regular-svg-icons`,
`@fortawesome/react-fontawesome` (all pinned exact versions, all bundled by
Vite - no CDN fetch, consistent with this being a local-only, offline-capable
tool). `npm audit`: 0 vulnerabilities.

#### Layout: Undo and Save moved out of Document Preview's header

Per explicit instruction: **Undo** moved from `DocumentPreviewPanel`'s header
to `StyleReportPanel`'s footer, immediately left of "Mash it" (same row,
`UndoButton` sized to content next to a `flex-1` "Mash it"). **Save your
file** moved to its own full-width row below that, in the same footer
(`SaveButton` gained a `className` prop for this). `DocumentPreviewPanel`'s
header now holds only the title + tooltip, as instructed ("leave the
document Preview window header otherwise as-is"). Both button components'
own doc comments (which named their old locations) were updated to match.

Follow-up the user caught in testing: removing those buttons left
`DocumentPreviewPanel`'s header shorter than `StyleReportPanel`/
`UserStylesPanel`'s (their headers still had button rows forcing more
height). Added `min-h-15` (60px) to all three panel headers so they align
regardless of what each one's header row happens to contain - measured via
Chrome DevTools to confirm 59px→60px→60px before/after, not eyeballed.

#### Small copy changes, also from live testing feedback

- "Attach Document B (optional)" → **"Attach style file (recommended)"**
  (`AttachReferenceDocButton.tsx`; a stale doc comment in `UserStylesPanel.tsx`
  naming the old label was also updated).
- Footer version string `v.0.0.2-alpha` → `v.0.1.0-beta` (see version bump
  above).

#### Tests added (70 → 84)

- `tests/defaultStyles.test.ts` (new) - every `DEFAULT_STYLES` name is
  unique and categorized; "Normal" is present with the right kind/listFormat
  (the regression guard mentioned above); `groupDefaultStylesByCategory`
  partitions the full set correctly; `addDefaultStyles`' new `enabledNames`
  parameter filters correctly (including the empty-set and
  omitted-parameter/back-compat cases) and is purely additive across repeated
  calls (never retroactively removes a style already created).
- `tests/faCheckbox.interaction.test.tsx` (new) - the real checkbox input
  exists and is `sr-only`; clicking it fires `onToggle` exactly once; the
  correct icon (`square-check` vs `square`) renders for each state.
- `tests/workspaceReducer.test.tsx` - `enabledDefaultStyleNames` starts with
  every default checked; unchecking one excludes it from "+ Defaults"; the
  enabled-set survives `reset()` (the "preference, not document state" guard
  described above).

#### Verified end-to-end in Chrome (dev server, not just unit tests)

Uploaded `CLEAN-STYLES.docx` itself as a live test document and walked the
whole new flow: header button appears only once a document is loaded and
disappears again on "Mash a different file"; category sections
expand/collapse with the animation; unchecking "caption" and clicking Done
made `+ Defaults` produce 17 records instead of 18, confirming the filter is
wired end-to-end (not just at the reducer level); selecting "Normal" as a
merge target and clicking "Merge 1 selected here" then **Undo** correctly
applied and then fully reverted the merge (style removed, occurrence count
restored, progress bar restored) in the button's new footer location; no
JS console errors beyond an unrelated Chrome-extension messaging warning.

### 2026-09-18 — Fixed: the grouped checklist was never actually in the New Styles panel

Immediate user correction on the previous entry's work: "Customise your own
style file" opened a floating centered modal (`CustomizeDefaultStylesModal.tsx`)
rather than living inside the New Styles panel itself, which is what the
original request actually asked for (the request's own later line - "ensure
any checkbox additions employed in the New Styles list are mirrored in the
Current Styles list" - only makes sense if the checklist genuinely is part of
the New Styles list, not a separate popup).

Restructured: deleted the modal, extracted its content into
`DefaultStylesChecklist.tsx` (no dialog chrome - just the download link +
category sections), and embedded it directly inside `UserStylesPanel.tsx`
between the header and the styles list, collapsed/expanded via the same
grid-template-rows animation its own category sections use. AppHeader's
button no longer owns a modal's open state - it's now a plain toggle
(`isCustomizeOpen`, lifted to `App.tsx` as local UI state, a sibling of both
components) with an active/pressed visual state (`aria-pressed` + an indigo
fill while open) so it reads as "this button controls that panel section",
not "click for a popup".

Caught two rendering issues only visible in the browser, not in any unit
test: (1) a stale Vite HMR module instance made the header button's `isOpen`
visual state disagree with the actual panel section's rendered state after a
few incremental edits - resolved by a hard navigation, not a code fix, and a
reminder that HMR staleness is a real failure mode worth ruling out before
debugging app logic; (2) none, once past that - `npm run build`/`test`/`lint`
all stayed green throughout since none of this touched the parts those cover
(state plumbing and DEFAULT_STYLES data), only which component renders it.

#### Categories re-cut: from list-type splits to what merging actually needs

Also per direct instruction: `DefaultStyleCategory` changed from `'Headings' |
'Bulleted Lists' | 'Numbered Lists' | 'Text Styles'` to `'Headings' | 'Normal'
| 'Lists' | 'Text Styles'` - every list (bulleted or numbered) now groups
together instead of splitting by type, and "Normal"/"Normal Bold" get their
own dedicated group instead of sitting in the catch-all "Text Styles" bucket
with caption/Hyperlink - reflecting that "Normal" is the single most
important merge target for real documents (see the previous entry's own note
on why it was added at all), not just one text style among several. No test
had to change: `tests/defaultStyles.test.ts`'s assertions are all generic
over `DEFAULT_STYLE_CATEGORIES`/`groupDefaultStylesByCategory`, never
hardcoding a category name.

#### Checklist rows now genuinely match Current Styles' presentation

Per direct instruction ("match the Current Styles presentation"), rebuilt
each checklist row (new `DefaultStyleRow` in `DefaultStylesChecklist.tsx`) to
the same shape `StyleVariantRow` uses in the Current Styles panel - FaCheckbox
+ a live-styled sample line (`signatureToCss`, with the list marker prefixed
when present) + a `describeSignature()` line underneath - rather than the
single compact line it had before. The two things a bundled default
genuinely has no equivalent of were left out rather than faked: an origin
line (nothing to attribute a definition to) and an occurrence badge (nothing
counted yet).

Re-verified end-to-end in Chrome after the restructure: the button's
active/inactive state, the panel section actually expanding in place (not a
modal), all four categories (Headings 8/8, Normal 2/2, Lists 6/6, Text Styles
2/2) present with correct counts, and the "Normal" category's rows rendering
in the new StyleVariantRow-matching shape. `npm run build`/`test` (84/84)/
`lint` all still pass.

### 2026-09-18 — DEFAULT_STYLES re-extracted from a new reference file with real
category grouping; Normal's default font moves to Aptos; "BETA" tag added

#### DEFAULT_STYLES/categories now come from STYLE-CATEGORIES.docx, not a
hand-assigned `category` field

The user dropped `STYLE-CATEGORIES.docx` at the project root: the same idea
as the original CLEAN-STYLES.docx (one paragraph per bundled style), but this
time genuinely organized under three red section headings - "Body text
styles", "Heading Styles", "List styles" - which is what the "Customise your
own style file" checklist should have been grouping by all along instead of
the previous pass's own invented categories (Headings/Normal/Lists/Text
Styles). A fourth style, "STYLE-TYPE" (basedOn "Document title", colored red
`EE0000`), was applied to the three section-heading paragraphs themselves and
explicitly called out as informational-only scaffolding to delete once done.

Extraction this time couldn't just resolve each item's *named style* in
isolation the way the original CLEAN-STYLES.docx pass did (see that entry
above) - one entry, **"CRICOS/TEQSA"**, turned out to be direct formatting
(`b="0"`, `sz="13"`, `u="none"`) layered on top of the "Hyperlink" character
style at the paragraph itself, with no named style of its own, so resolving
just "Hyperlink" in isolation would have produced the wrong (full-size, bold,
underlined) signature. Switched the extraction to `resolveRunFormatting` -
the exact per-run cascade (docDefaults → paragraph style → character style →
direct overrides) the Style Report itself uses - run once per item's
representative paragraph, which handles both the 18 clean named-style cases
and this one correctly with no special-casing. `resolveStyleListFormat`/
`buildStylePreviewMarker` (per the referenced pStyle) still supply
listFormat/listPreviewText for list items, same as before.

Cleanup before extraction (via a disposable Vitest script, deleted once its
job was done, same as the original CLEAN-STYLES.docx pass): removed the
leading blank paragraph, the three STYLE-TYPE-styled/red-colored section
label paragraphs, and the "STYLE-TYPE" style definition itself from
styles.xml. The cleaned result became the new `public/CLEAN-STYLES.docx`
(both the extraction source and the "Download reference style file" asset,
same dual role as before), and `STYLE-CATEGORIES.docx` was deleted from the
project root per instruction once both were in place.

`DEFAULT_STYLES` is now 20 entries (was 18): two are genuinely new -
**"CRICOS/TEQSA"** (above) and **"Heading 1 No Numbering"**, a second catalog
entry deliberately sharing "Document title"'s own style/signature (distinct
conceptual role, identical look - the same relationship the *previous*
CLEAN-STYLES.docx pass's own doc comment described in reverse, where
"Heading 1 No Numbering" had been *folded into* "Document title"; this
source file restores it as its own entry) - and one is a deliberate rename:
the "Hyperlink" style's item is labeled **"HTML link"** in this source file
rather than its own technical style name, honored as-is since it's clearly
intentional (unlike, say, "List bullet" vs. "List Bullet 2/3"'s inconsistent
capitalization elsewhere in the same file, which reads as an unintentional
typo - `name` for every other item still comes from that item's own real
`w:name`, e.g. lowercase "heading 1"/"caption", matching the previous pass's
own convention).

`DefaultStyleCategory` is now `'Body text styles' | 'Heading Styles' | 'List
styles'` (was `'Headings' | 'Normal' | 'Lists' | 'Text Styles'`), and
`DEFAULT_STYLE_CATEGORIES`'s order - which is also the checklist's own
rendering order - matches the source file's own section order exactly (Body
text styles → Heading Styles → List styles), per explicit instruction to
honor the source file's order for both categories and the items within each
one. `DefaultStylesChecklist.tsx` needed no code change - it was already
fully generic over `DefaultStyleCategory`/`DEFAULT_STYLE_CATEGORIES` - only
its own doc comment (which named the old four categories) was updated.
`tests/defaultStyles.test.ts` also needed no change: its assertions were
already generic over the category set rather than hardcoding one.

#### Normal's default font moves from Arial to Aptos

Per explicit instruction, checked for any remaining "Arial" reference in the
data or downloadable file this pass produces. STYLE-CATEGORIES.docx's own
`docDefaults`/"Normal" style now sets Aptos (not Arial) - correct and left
alone - but its "Hyperlink" character style still had a literal, stale
`<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>` override left over from an
earlier era of the file. Removed that override (in the same cleanup pass
above) before extraction, so "HTML link"/"CRICOS/TEQSA" now resolve with
`fontFamily: null` (no override - inherits whatever body font the style ends
up merged into, the same as every heading already did) rather than a
hardcoded font. Verified via the extraction's own JSON dump and by grepping
the cleaned `public/CLEAN-STYLES.docx`'s styles.xml: zero `fontFamily:
'Arial'` entries anywhere in the new `DEFAULT_STYLES`, and no literal Arial
left on any of the 20 extracted items' style chains. (Several unrelated,
never-applied auto-generated "*Char" linked styles elsewhere in styles.xml
still say Arial - out of scope, since nothing in the app's own 20 bundled
items or their cascades ever reads them.)

#### "BETA" tag added next to the app name

Small addition to `AppHeader.tsx`: a green "BETA" label next to "StyleMash"
in the header - purely cosmetic, no state or behavior involved. First pass
used `font-variant: small-caps` on "Beta"; per follow-up feedback, switched
to genuinely-uppercase text (`uppercase`, simpler and equally legible) at a
smaller size (`text-[10px]`, vs. "StyleMash"'s `text-xl`), and moved both
into their own nested `flex items-baseline` span (separate from the outer
`items-center` row the mark/wordmark/tag all still sit in) so "BETA"'s
baseline lines up with "StyleMash"'s rather than being vertically centered
against it.

### 2026-09-18 — Style preview lists now render with the same font fallbacks as
the Document Preview

Per direct feedback: every sample-line preview outside `DocumentPreviewPanel`
(Style Report rows via `StyleVariantRow.tsx` and its own multi-variant group
header in `StyleReportPanel.tsx`, New Styles rows in `UserStylesPanel.tsx`,
the Customise checklist's rows in `DefaultStylesChecklist.tsx`, and the Merge
Dialog's live preview) called `signatureToCss()` directly, which renders a
signature's `fontFamily` verbatim with no fallback. `DocumentPreviewPanel`
alone wrapped that same call in its own local `previewCss()`, layering
standard web-safe fallbacks (`Calibri, "Segoe UI", Arial, sans-serif`) after
the real font name - added originally because most custom/corporate fonts
aren't installed in a browser. That meant every list *other than* the
Document Preview would silently fall back to the browser's own arbitrary
default font instead, so the same style could look different from panel to
panel - most visibly now that the bundled default font is Aptos (see the
prior entry), which is essentially never installed outside Microsoft 365.

Moved the fallback-chain logic into `signatureToCss()` itself
(`src/lib/signatureToCss.ts`) so every call site gets it for free, and
deleted `DocumentPreviewPanel`'s now-redundant local `previewCss()` wrapper
(along with its since-unused `FormattingSignature` import) in favor of
calling `signatureToCss()` directly, same as everywhere else. No call site
needed a change beyond that deletion - `signatureToCss`'s signature and
return shape (`CSSProperties`) are unchanged, only its `fontFamily` value's
contents.

Verified in Chrome: uploaded `public/CLEAN-STYLES.docx` and zoomed into the
"Normal" row in Current Styles alongside the "Normal" line in Document
Preview - both now render in the same Calibri fallback glyph shapes (Aptos
isn't installed on this machine), where before the Style Report list row
would have rendered in the browser's own default font instead. Also
spot-checked the Customise checklist's rows post-fallback. `npm run
build`/`test` (84/84, no test referenced `signatureToCss`'s/`previewCss`'s
output directly so none needed changes) / `lint` all still pass.

### 2026-09-18 — New Styles rows get the same checkbox as Current Styles, with
a deliberately different highlight color

Per direct request: added `FaCheckbox` to each row in `UserStylesPanel.tsx`
("New Styles"), the same glyph `StyleVariantRow.tsx` ("Current Styles") uses
- `checked={isTarget}`, `onToggle` calling the same
`onToggleSelectTarget(record.styleId)` the row's own `onClick` already did,
so clicking the checkbox and clicking anywhere else on the row do the exact
same thing (as they already did for Current Styles' rows - `FaCheckbox`'s
inner input stops click propagation and fires `onChange` once, so there's no
double-toggle from the click bubbling to the `<li>` too).

Note this doesn't make New Styles genuinely multi-select the way Current
Styles is (`selectedTargetStyleId` is still a single nullable string, not a
`Set`, since only one style can ever be a merge *target*) - the checkbox here
is purely a visual affordance matching the request, layered on top of the
existing single-select "click a row to pick a merge target" behavior, not a
change to that behavior itself.

Also per direct request, the selected-row highlight now uses amber
(`bg-amber-200`/`border-l-amber-500`, was `bg-indigo-200`/
`border-l-indigo-500` - identical to Current Styles' own selected-row color)
rather than reusing Current Styles' indigo, so a glance at both panels shows
two different "picked" states rather than what could read as one shared
selection between unrelated lists. Deliberately loud/temporary per
instruction ("something visually noticeable for now... fix later") - flagged
here as a placeholder, not a final color decision.

Verified in Chrome: uploaded `public/CLEAN-STYLES.docx`, ran "+ Defaults",
confirmed every New Styles row now shows an unchecked checkbox, clicking a
row's checkbox (not just the row itself) checks it and turns the row amber
without double-toggling, and selecting a Current Styles row at the same time
shows indigo there - the two panels' selected states read as visually
distinct. `npm run build`/`test` (84/84)/`lint` all still pass.

### 2026-09-18 — "Mash it" merges straight into an already-selected New Styles
target, skipping MergeDialog

Per direct request: previously, "Mash it" (`StyleReportPanel`'s footer
button) always called `actions.openMergeDialog()` regardless of whether a
New Styles row was already picked as a merge target - so a user who'd
selected entries on the left *and* a target on the right still had to
confirm through the dialog, duplicating what `UserStylesPanel`'s own inline
"Merge N selected here" button already does with no dialog at all.

`App.tsx` now passes `StyleReportPanel` a new local `onMashIt` in place of
the inline `() => actions.openMergeDialog()`: when
`state.selectedTargetStyleId` is set (a New Styles row is picked), it calls
`actions.mergeSelectedIntoTarget()` directly - the exact same action
`UserStylesPanel`'s "Merge N selected here" button already calls, reading
`state.selectedVariantIds`/`state.selectedTargetStyleId` off `stateRef`
itself, so no new plumbing was needed - and only falls back to
`actions.openMergeDialog()` when no target is selected. "Mash it" stays
disabled until at least one Style Report entry is selected either way (see
`StyleReportPanel`'s own `disabled={selectedIds.size === 0}`), so the only
extra branch needed was on `selectedTargetStyleId`.

Verified in Chrome: with no New Styles selection, selecting a Current Styles
entry and clicking "Mash it" opens `MergeDialog` as before (confirmed then
canceled, selection preserved). With a New Styles target *also* selected
(amber-highlighted "List Bullet", from the previous entry's checkbox work),
clicking "Mash it" merged immediately with no dialog - "List Bullet"'s
occurrence count went 0×→2×, the merged Style Report entry disappeared from
Current Styles, and the progress bar updated to "1 of 19 merged", all
identical to what the inline "Merge N selected here" button already
produces. `npm run build`/`test` (84/84)/`lint` all still pass.

### 2026-09-18 — "Attach custom Word styles" rename; "+ Defaults" gets an
orange, attention-grabbing treatment

Per direct request: `AttachReferenceDocButton.tsx`'s label changed from
"Attach style file (recommended)" to **"Attach custom Word styles"** (its own
doc comment in `UserStylesPanel.tsx`, and the matching README walkthrough
step, updated to match - same "keep prose in sync with actual UI copy"
practice this file's history already follows).

`UserStylesPanel.tsx`'s **"+ Defaults"** button changed from its previous
plain bordered/ghost style (`border-indigo-200 text-slate-300`, blending into
the dark panel header) to a solid, high-contrast **orange**
(`bg-orange-600 hover:bg-orange-700 text-white`) - orange-600 against white
text clears WCAG AA's small-text contrast threshold, and reads as a
deliberate callout next to "+ New Style"'s now-comparatively-quiet outline
style, the same "solid = primary/highlighted action" language the rest of
the app already uses for e.g. "Mash it"/"Attach custom Word styles"
themselves (indigo-600 there; orange here is the one deliberate departure,
so this specific action reads as distinct from the app's indigo action
color).

A first pass also added a small "TRY ME" callout (same `text-[10px]
font-semibold uppercase` treatment as AppHeader's "BETA" tag) to the left of
the button - reverted per immediate follow-up feedback ("the orange button
is enough"). Its brief presence surfaced a real, worth-recording layout
constraint though: `UserStylesPanel`'s header row (title + count + info icon
on the left, `shrink-0` buttons on the right, in a ~340px grid column) was
already right at its width budget with just two buttons - adding even a
short new element to that row was enough to force "New Styles" to word-wrap
mid-phrase rather than degrading gracefully. Worth remembering before adding
anything else to that row: either trim from elsewhere in the same row first,
or give the row `flex-wrap` so an overflow drops the button group to a
second line instead of breaking the title text.

Verified in Chrome (both at ~1456px and ~1400px window widths, the range
where the header wrapping above was actually observed): "New Styles (0)"
renders on one line, "+ Defaults" reads clearly as solid orange against the
dark header, and "Attach custom Word styles" wraps cleanly as a two-line
button label without clipping. `npm run build`/`test` (84/84)/`lint` all
still pass.

### 2026-09-18 — Real Help modal copy, in its own editable content file

`HelpModal.tsx` had shipped since the original build with placeholder filler
copy - its own doc comment said as much ("Content is filler copy - swap in
real walkthrough/FAQ text when it's written"), and it had drifted from the
actual UI besides (referenced a "New styles" button and a "Do it" button,
neither of which exist - see the 2026-09-18 README-sync entry earlier in
this log, which fixed the same drift in README.md but explicitly left
HelpModal out of scope). Per direct request, wrote the real thing.

Per the request's own explicit requirement, the copy itself lives entirely
outside the component: new `src/content/help-content.md`, plain prose with
`#`/`##` headings and blank-line-separated paragraphs (plus one `- ` bulleted
list, in the "New Styles" section) - no JSX, no string-escaping, nothing
that isn't editable by just opening the file and changing sentences.
Content was written from this project's own actual workflow (every panel,
button and behavior it names was checked against the current UI - "Mash it"
+ "+ Defaults" + "Attach custom Word styles" + "Customise your own style
file" + the two merge paths (direct-into-a-selected-target vs. the dialog,
see the "Mash it" entry above) + Undo/Clear list/Mash a different file +
Save your file's `-RIPPED` suffix + what's out of scope (headers/footers/
footnotes, mobile) - not copied from README.md's own prose, but covering the
same ground independently since the two serve different audiences (in-app
help vs. a repo README).

`HelpModal.tsx` itself is now just dialog chrome (heading, scrollable body,
Close button) plus a small parser (`parseHelpContent`/`toBlocks`) that turns
the file's plain-text structure into rendered paragraphs/lists - imported via
Vite's `?raw` suffix (`import helpContentRaw from '../content/help-content.md?raw'`,
type-checked already via the `vite/client` types `tsconfig.app.json` already
declares, so no new type declarations were needed) and parsed once at module
load since the content is static. No test covered the old placeholder copy,
so none needed updating.

Verified in Chrome: opened the Help modal, confirmed the real title/intro/
section content renders (not the old placeholder), and scrolled to confirm
the "New Styles" section's three bullet points render as a real `<ul>`, not
run-on prose with stray "- " characters. `npm run build`/`test` (84/84)/
`lint` all still pass.

### 2026-09-18 — "Attach custom Word styles" recolored dark gray

Per direct request: `AttachReferenceDocButton.tsx`'s button changed from
indigo (`bg-indigo-600 hover:bg-indigo-700`, the app's general primary-action
color, shared with "Mash it" and others) to dark gray
(`bg-slate-600 hover:bg-slate-700`) - its own action (attaching a second
Word file as a style source) is optional/secondary next to the main merge
workflow, so a quieter color than the primary indigo actions reads as more
accurate now. `npm run build`/`test` (84/84)/`lint` all still pass; verified
in Chrome.

#### Verified

`npm run build`/`test` (84/84 - the existing `defaultStyles.test.ts`/
`workspaceReducer.test.tsx` suites needed no changes, since both were already
generic over the actual style set rather than hardcoding names/counts) /
`lint` all pass (same single pre-existing `no-constant-binary-expression`
warning as every prior pass). Re-verified end-to-end in Chrome: uploaded the
new `public/CLEAN-STYLES.docx` itself, confirmed all three categories render
with correct counts and item order (Body text styles 5/5, Heading Styles
9/9, List styles 6/6) and correct fonts (Aptos, or "default font" for the
null-fontFamily entries - no Arial anywhere in the checklist), and confirmed
"+ Defaults" produces exactly 20 records with no duplicates. The root
directory was confirmed clean afterward (`STYLE-CATEGORIES.docx` and its
Word lock file both gone).

### 2026-09-18 — Fixed: Document Preview's list/heading numbering didn't
match the styled appearance of the numbers everywhere else

Per direct report: a numbered heading's marker (e.g. "1.1" ahead of
"Heading 2") rendered at a plain, small, gray, non-bold size in
`DocumentPreviewPanel` - its marker `<span>` had no styling of its own
beyond the paragraph's `text-sm text-slate-800` wrapper, so it never picked
up the heading's actual font size/weight/family. Every other list/heading
preview in the app (`StyleVariantRow.tsx` in Current Styles,
`UserStylesPanel.tsx` in New Styles, `DefaultStylesChecklist.tsx` in the
Customise panel) already got this right by construction: their marker
`<span>` sits inside a parent element carrying the resolved signature as
inline CSS (via `signatureToCss`), so the marker inherits that font size/
weight/family/style and only overrides color to a muted gray via its own
class. Document Preview's marker sat in a plain paragraph with no such
parent style to inherit from, so a numbered heading looked visually
inconsistent between the two - the same number, but small-and-plain in one
place and large-and-bold in every other.

Fixed by giving the marker span in `DocumentPreviewPanel.tsx` the first
run's resolved CSS (`para.runs[0].css`, already computed per-run via
`signatureToCss` for the run text itself), with `color` explicitly cleared
so the existing `text-slate-500` class still supplies the muted marker
color - matching the "inherit everything but color" pattern the other three
call sites get for free. No other component needed a change, since they
already followed that pattern.

Verified in Chrome: uploaded `public/CLEAN-STYLES.docx`, confirmed
"1 Heading 1" / "1.1 Heading 2" / "1.1.1 Heading 3" in Document Preview now
render their numbers at the same large/bold/colored heading appearance as
the text next to them, matching the "1.1 Heading" row already shown that
way in Current Styles. `npm run build` and `npm test` (84/84) both pass.

### 2026-09-18 — New Styles rows grouped into Body/Miscellaneous, Headings,
Lists sections

Per direct request: New Styles (`UserStylesPanel.tsx`) now groups its rows
into collapsible category sections, the same convention the "Customise your
own style file" checklist already uses (chevron + count header, 0fr/1fr
grid-template-rows expand animation - see `DefaultStylesChecklist.tsx`'s
`CategorySection`), rather than one flat list. Unlike that checklist's
categories (sourced from a reference file's own section headings via a
fixed `category` field), a `UserStyleRecord` is created ad hoc (a merge,
"+ New Style", or "+ Defaults") with no such field, so grouping here is
keyword-based on the style's own name per the request's own rule: a name
containing "heading" (case-insensitive) groups under **Headings**, one
containing "list" groups under **Lists**, and everything else falls into
**Body/Miscellaneous** - which always renders first, Headings and Lists
after it (matching the Heading-before-List convention
`DefaultStyleCategory` already uses elsewhere). New
`src/lib/userStyleCategories.ts` (`categorizeUserStyle`/
`groupUserStylesByCategory`/`USER_STYLE_CATEGORIES`) holds this - a plain
string-matching function, not OOXML logic, so it sits alongside
`signatureToCss.ts`/`styleDescriptions.ts` in `src/lib/` rather than
`src/lib/ooxml/`.

The existing per-row markup (FaCheckbox, live-styled sample line + list
marker, occurrence badge, Edit button, click-to-select-as-merge-target) was
extracted unchanged into a new `UserStyleRow` component so it could be
rendered under either grouping; behavior is identical to before, just
nested one level deeper. A category section defaults **open** (unlike
`DefaultStylesChecklist`'s sections, which default closed) - this is the
user's actual working style list, not a rarely-opened settings panel, so a
closed-by-default section would read as those styles having disappeared. A
category with zero styles isn't rendered at all, so e.g. a document with no
list-derived styles yet won't show an empty "Lists" header.

Tests added (84 → 91): `tests/userStyleCategories.test.ts` covers
`categorizeUserStyle`'s three keyword outcomes (including the
both-keywords-match tiebreak favoring Headings) and
`groupUserStylesByCategory`'s per-category ordering/emptiness.

Verified in Chrome: uploaded `public/CLEAN-STYLES.docx` and clicked
"+ Defaults" (20 styles) - New Styles rendered exactly three sections in the
requested order (Body/Miscellaneous 6, Headings 8, Lists 6), each
collapsing/expanding independently via its chevron, with every style landing
in the expected section (e.g. "Normal"/"Document title"/"HTML link" under
Body/Miscellaneous, "heading 1..4"/"Heading 1-3 No Numbering" under
Headings, "List Bullet 1-3"/"List Number 1-3" under Lists). Clicking a row
inside a group still selects it as the merge target (amber highlight +
checked box), unchanged from before grouping was added. `npm run
build`/`test` (91/91)/`lint` all pass.

### 2026-09-21 — Click text in Document Preview to select it in Current Styles
*(branch `feature/preview-click-to-select`, not yet merged)*

Reverse of the existing Current Styles → preview highlight. Clicking a run in
`DocumentPreviewPanel` now toggles that run's variant in the same
`selectedVariantIds` set the list drives (`actions.toggleSelectVariant`), so the
list row checks/highlights and every occurrence highlights in the preview.

- `DocumentPreviewPanel` takes two new props: `selectableStyleReport` (App
  passes `unmergedStyleReport`) and `onToggleVariant`. A run is only clickable
  (pointer cursor + hover tint) when its variant is in the *visible* list —
  otherwise a click could select an already-merged variant the list doesn't
  show, enabling "Mash it" on nothing visible.
- A click that ends a text drag-selection (`window.getSelection()` non-empty)
  is ignored.
- The preview's existing "scroll first newly-selected occurrence into view"
  effect is skipped for selections that originated in the preview itself
  (`selectionFromPreviewRef`), so clicking doesn't recentre the text under the
  cursor.
- `StyleReportPanel` gained the matching scroll: the first newly-selected row
  is scrolled into view (`block: 'nearest'`, so a no-op for a row clicked in
  the list). Rows carry `data-variant-id` (`StyleVariantRow`) for lookup.
- Tests 91 → 93: `tests/documentPreviewClick.interaction.test.tsx`. Build,
  tests and lint pass (only the known `no-constant-binary-expression` warning).
- **Verified in Chrome** (dev server, `public/CLEAN-STYLES.docx`): clicking a
  preview run checks its row, highlights every occurrence and scrolls the row
  into view (list scrolled to exactly the `nearest` edge, no overshoot); the
  preview's own scroll position is unchanged by the click; clicking again
  deselects; a text drag-selection doesn't toggle anything; after merging a
  style into "Normal" its text is no longer clickable while unmerged text
  still is; no console errors. One unreproduced oddity: on the very first run
  the list once ended up ~1 viewport past the selected row; four later repeats
  (including a fresh load + upload) all landed correctly. Keep an eye out.

#### Layout: Document Preview is now the leftmost panel

Per request, panel order is now Document Preview → Current styles → New Styles
(`App.tsx`; the preview keeps its `col-span-2`, the other two `col-span-1`).
The preview header also gained a right-aligned hint, "Click text to select a
style". Copy that named panel positions was updated to match: the preview's
info tooltip ("panels to the right"), `README.md`'s walkthrough, and
`src/content/help-content.md` ("entries on the left/right" → "in Current
styles"/"in New Styles"), which now also documents click-to-select.

### 2026-09-21 — Dark mode, semantic color tokens, violet preview header
*(branch `feature/dark-mode`, not yet merged)*

- **Theme tokens** (`src/index.css`): every themed color is now a semantic
  Tailwind theme color - `surface`/`canvas`/`soft*`/`track` (backgrounds),
  `line*` (borders), `ink`..`ink-6` (text, strongest → faintest), `chrome*`
  (the always-dark header/footer/panel-title bars), `accent*`, `select*`
  (picked Current styles row), `target*` (picked New Styles row),
  `warn`/`flash`/`danger`/`tag-purple*`/`disabled*`. `@theme` holds the light
  values; `.dark` re-points the same names. Components use e.g. `bg-surface`,
  `text-ink-4`, `border-line` and have **no `dark:` variants** - to retune a
  theme, edit that one block. (`@custom-variant dark` is still declared for
  one-offs.) Brand-fixed colors (primary indigo/emerald/orange buttons, the
  violet preview header, focus accents) stay on the stock palette on purpose.
  *Gotcha:* one Tailwind shade is one CSS variable across bg/text/border, so
  remapping `slate-*` itself can't work (the dark chrome shares those shades
  with the light surfaces) - hence named tokens.
- **Switch** (`ThemeToggle.tsx`, footer bottom-right; `useTheme.ts`): slate +
  white only. Knob slides with a small overshoot, sun ↔ moon spin/scale, track
  eases mid → deep slate (day track is `slate-600→500` with `slate-400` clouds,
  darkened from the first pass at the user's request; sun knob stays white), stars twinkle in / clouds out. State is a `dark`
  class on `<html>`, saved to `localStorage['stylemash-theme']`, falling back
  to `prefers-color-scheme`; an inline script in `index.html` applies it
  before first paint (no white flash). Theme changes **cross-fade** via a
  short-lived `html.theme-fading` class (excludes the switch itself);
  `prefers-reduced-motion` = instant. (A circular View-Transitions reveal was
  built and then dropped at the user's request.)
- **Document colors in dark mode:** sample text uses the document's own
  colors, chosen for white paper. `signatureToCss` now also emits
  `--doc-color`; under `html.dark`, an `@supports (oklch(from …))` rule lifts
  lightness to a 0.74 floor (hue/chroma kept) with `!important` (inline
  `color` remains the fallback). The preview stays dark too rather than
  becoming a white "paper" slab.
- **Document Preview header** is dark violet (`violet-900`) with white title
  and a violet-200 hint. The "Click text to select a style" hint now uses
  `items-baseline` so it shares the title's baseline; header height stays 60px
  like its siblings (measured in Chrome).
- Fixed stale copy in New Styles' empty state: *"…click "Do it""* →
  *"Select entries in Current styles and click "Mash it"…"* (also renamed
  "Style Report" → "Current styles").
- `tests/styleVariantRow.interaction.test.tsx` now asserts `bg-select` (was
  `bg-indigo-200`); new `tests/theme.interaction.test.tsx` (95 tests total).
  Build + tests + lint pass (only the known bulk-match warning).
- **Verified in Chrome**: both themes, switch animation states, fade
  (mid-fade color interpolated, `theme-fading` cleaned up), selected row,
  amber target row, disabled buttons, Help modal, upload screen. Not
  eyeballed in dark: MergeDialog, XmlEditorModal (Edit XML has no entry
  point), ContentMergeDialog (feature switched off) - they use the same
  tokens.

### 2026-09-21 — Document Preview: single-select by default, Ctrl/Cmd for multi
*(branch `feature/single-select-preview`, not yet merged)*

A plain click on preview text now **replaces** the selection with that run's
variant (new `selectOnlyVariant` / `SELECT_ONLY_VARIANT`, a pure reducer
case). **Ctrl-click or Cmd-click** toggles it instead (`toggleSelectVariant`),
so several can be picked; clicking the *only* selected variant deselects it.
Shift is deliberately not a modifier (it extends the browser's own text
selection). The handler accepts Ctrl *or* Cmd on every platform, but the hint
names one key: on a Mac Ctrl-click is a right-click (no `click` event fires),
so Cmd is documented there (`MULTI_SELECT_KEY` in `DocumentPreviewPanel.tsx`,
via `userAgentData.platform`/`navigator.platform`).

Header hint is now "Click text to select a style (Hold Ctrl|Cmd to select
multiple)"; it's `min-w-0 truncate` so a narrow window clips it rather than
wrapping and growing the header past its shared 60px.

Note a plain preview click clears *everything* else selected too, including
rows ticked in Current styles - selection is one shared set. Rows ticked in
the list itself still multi-select by checkbox as before.

Tests (95 → 101): `documentPreviewClick` covers
plain / Ctrl / Cmd click, clicking the sole selection, narrowing from several,
non-selectable runs and the hint text; `workspaceReducer` covers
`selectOnlyVariant`. Verified in Chrome: plain click replaces, Cmd-click adds
(Mash it (2)), plain click narrows 2 → 1, clicking the sole selection clears
it.

### 2026-09-21 — First-run guided tour (driver.js) + New Styles empty-state copy
*(branch `feature/guided-tour`, stacked on the unmerged `feature/single-select-preview` -
the tour's preview step describes Ctrl/Cmd multi-select. **Not wired to the Help
button yet - by request, pending sign-off.**)*

- **Library:** `driver.js` 1.8.0 (exact-pinned, MIT, ~5 kB gz): animated
  spotlight glide between targets, popover, Back/Next/Skip, progress, arrow-key
  and Esc support. Themed via the color tokens (`.sm-tour` rules at the bottom
  of `index.css`), so it follows light/dark. Subtle motion: popover eases in
  (fade + 6px rise), the spotlighted element "breathes" a soft accent ring;
  `prefers-reduced-motion` turns off both plus driver's own animation.
- **Steps (5 total, two phases):** the app has two screens, so the tour does
  too. *Intro* (upload screen, 1 step, "Got it"): drop a .docx. *Workspace* (4
  steps, after the first file loads): Preview → Current styles → New Styles →
  "Mash it, then save" (spotlights the Mash/Undo/Save footer). Copy lives in
  `src/lib/walkthrough.ts` (`LANDING_STEPS`/`WORKSPACE_STEPS`); targets are
  `data-tour="dropzone|preview|current-styles|new-styles|mash-footer"`
  attributes on the components, so markup can move without touching the tour.
- **Skip / rewind:** Back and Next on every step, "Skip tour" link on every step
  but the last, the X, and Esc; ←/→ keys work. Clicking the dimmed backdrop is
  deliberately a no-op (a stray click can't throw the tour away).
- **When it runs (`useWalkthrough(status)`, called from `App.tsx`):**
  automatically, once each: the intro on first sight of the upload screen, the
  workspace tour the first time a document loads (900 ms delay so the 500 ms
  page fade has settled). If a file loads during the intro, the intro is torn
  down silently. State in `localStorage` (`stylemash-tour-landing` /
  `-workspace`); skipping anywhere - or reaching the workspace phase at all -
  marks everything seen. **`?tour` in the URL forces it to run** regardless
  (for review/demo). The hook also returns `restartWalkthrough()` (replays the
  phase for the current screen) - **that is the hook the Help button will call
  when we wire it up**; nothing consumes it yet.
- `MULTI_SELECT_KEY` moved to `src/lib/platform.ts` (shared by the preview hint
  and the tour copy).
- **New Styles empty state** now leads with the +Defaults suggestion and
  mentions clicking preview text: *Start by clicking "+ Defaults" to add a set
  of ready-made styles. Then click text in the Document Preview (or tick entries
  in Current styles) and click "Mash it". Or click "+ New Style" to define one
  from scratch.*
- **Dev-only gotcha:** Vite hot reload of `walkthrough.ts`/`useWalkthrough.ts`/
  `App.tsx` re-runs the hook's effect, which tears the tour down and restarts it
  at step 1 (and Vite's first-time optimization of a newly installed dep
  reloads the page). If a tour "vanishes" or jumps back while editing, that's
  HMR, not a bug - and clicks during the ~900 ms teardown gap fall through to
  the page underneath.
- Tests 101 → 116: `tests/walkthrough.test.ts` (step shape/uniqueness, every
  `data-tour` target exists in a component, persistence rules) and
  `tests/useWalkthrough.test.tsx` (start delays, seen/forced, teardown on file
  load, outcome recording; `runWalkthrough` mocked).
- Verified in Chrome (dev server, first-run state): intro spotlight → upload
  hands off to the workspace tour → all four steps, Back rewinds, Skip tour and
  Done both end it cleanly (overlay + body classes removed, flags set), dark
  theme popover, tour survives 10 s idle.

### 2026-09-21 — Violet theme, as dark as possible
*(branch `feature/violet-theme`, stacked on `feature/guided-tour`, not yet merged)*

The UI was slate-based with a violet Document Preview title bar; the whole
palette is now one violet family. Because every themed color is a token in
`src/index.css` (`@theme` = light, `.dark` = dark), this was mostly re-tinting
those values:

- **Neutral scale re-tinted to violet (hue ~285)** - surfaces, borders, ink,
  chrome. **Dark mode is near-black violet** (`canvas #05020b`, `surface
  #0d0718`, chrome `#09040f`); light mode is pale violet tints with deep-violet
  chrome bars. Contrast checked with a script (body ink 9-17:1, muted ink
  4-8:1, white on violet-600 5.7:1).
- **Accent/selection moved indigo → violet** (`accent*`, `select*`, and every
  literal `indigo-*` class in components → `violet-*`: primary buttons, focus
  borders, native checkbox/radio `accent-`, progress bar, the tour's Next
  button and pulse ring).
- **New tokens:** `brand`/`brand-edge`/`brand-soft` (the Document Preview title
  bar - `violet-900`, identical in both themes so it stays the brightest violet
  on screen), `quiet`/`quiet-hover` (secondary buttons, e.g. "Attach custom
  Word styles", replacing `bg-slate-600`). **Renamed:** `tag-purple*` →
  `tag-pink*` (fuchsia, so the "Numbered list" pill doesn't blend with the
  violet accent). The amber "target" row and status colors (warn/flash/danger)
  are deliberately left alone - they need to read as different from violet.
- `html` now sets `color: var(--color-ink)` (auto-color sample text inherits a
  violet-black/near-white instead of pure black/white), plus violet
  `scrollbar-color` and `::selection`.
- Theme switch recolored to violet (day track `violet-800→700`, night
  `black→violet-950`, violet clouds, white/violet-100 knob).
- **"As dark as possible" caveat:** light mode still exists and is (by nature)
  light; the darkest look is dark mode. Making dark the first-visit default
  (instead of following the OS setting) is a one-line change in `useTheme.ts`
  + `index.html` if wanted.
- Build, 116 tests, lint pass; eyeballed in Chrome in both modes.

#### Follow-up: "Current styles" header sits halfway between its neighbours
New token `chrome-mid` = the exact midpoint between `brand` (Document Preview
bar, `#4c1d95`) and `chrome` (New Styles bar) *per theme*: light `#30145e`
(chrome `#150b26`), dark `#2a1052` (chrome `#09040f`). Used only by
`StyleReportPanel`'s header, so the three title bars step brand violet → mid →
deepest. If `brand` or `chrome` change, recompute `chrome-mid` by hand - it is a
literal, not derived. Measured in Chrome (both themes): headers render as
`rgb(76,29,149)` / `rgb(48,20,94)` / `rgb(21,11,38)` (light) and
`rgb(76,29,149)` / `rgb(42,16,82)` / `rgb(9,4,15)` (dark).

### 2026-09-21 - Undo / Mash it / Save your file moved to the bottom of New Styles
*(branch `feature/actions-in-new-styles`, not yet merged)*

The three action buttons now live in `UserStylesPanel`'s footer instead of
`StyleReportPanel`'s. New Styles footer, top to bottom: `[Clear list | Attach
custom Word styles]` row, then `[Undo | Mash it (N)]`, then a full-width
`Save your file`. Current styles' footer keeps only the "N of M merged"
progress bar (and its header keeps "Mash a different file"; the "Save your
work" link in its all-matched empty state still calls `onSave`).

- **Props moved:** `UserStylesPanel` gained `onMashIt`, `canUndo`, `onUndo`,
  `onSave`, `isSaving` (Mash it's enabled state / count reuses the existing
  `pendingSelectionCount`). `StyleReportPanel` lost `onMergeSelected`,
  `isSaving`, `canUndo`, `onUndo` (kept `onSave`). `App.tsx#onMashIt` is
  unchanged - merge into the picked target, else open MergeDialog.
- **Walkthrough:** the `data-tour="mash-footer"` anchor moved with the
  buttons (now inside the New Styles panel), step 4 popover now opens on the
  *left* of it (`side: 'left'`) and reads "Down here, Mash it folds your
  selection into the target style (Undo is right beside it)...". Step order
  unchanged. README + `help-content.md` wording updated ("bottom of New
  Styles"); doc comments on `UndoButton`/`SaveButton` fixed.
- Build, 116 tests, lint pass. Verified in Chrome: tour step 4 spotlights the
  new location; select preview text + pick "Normal" as target + Mash it ->
  merged (1 of 19, Normal 1x), Mash it disables, Undo enables; Undo reverts to
  0 of 19; Save present. (One JS read taken immediately after the click briefly
  showed a stale "Mash it (1)" - a read-before-render artifact, gone after 1 s.)

### 2026-09-21 - Help button now starts the guided tour
*(branch `feature/help-starts-tour`, not yet merged)*

The header's **Help** button no longer opens the written-help modal; it calls
`restartWalkthrough()` from `useWalkthrough`, which replays the tour for the
current screen (upload-screen intro, or the four-step workspace tour once a
document is open) even if the user has already seen or skipped it. It does
nothing while a file is mid-load (`status === 'loading'`, nothing to point at);
`status === 'error'` counts as the upload screen. A tour already running is
replaced, not stacked.

- **The written help isn't orphaned:** `HelpModal` state moved from `AppHeader`
  up to `App.tsx`, and the *closing step of each tour* (the intro's single step
  and workspace step 4) ends with a "Want the details? **Read the full help**"
  line (`HELP_LINK` in `walkthrough.ts`, `data-open-help`, styled `.sm-tour-more`
  / `.sm-tour-link`). Clicking it ends the tour as *completed* and opens the
  modal. `runWalkthrough` takes `{ onOpenHelp }`; without one the link is
  removed from the popover. `useWalkthrough(status, { onOpenHelp })` reads the
  callback through a ref so a fresh function each render can't restart a tour.
- `AppHeader` lost its local modal and got an `onHelp` prop; the button has a
  "Take a quick guided tour" tooltip. `README.md` step 10 updated (`?tour` is
  still supported to force the tour).
- Tests 116 -> 125: hook restart cases (replay when already seen, workspace
  phase, replaces a running tour, ignored while loading, error = intro, help
  callback wiring); `tests/walkthroughHelpLink.test.ts` runs the *real*
  driver.js in jsdom to check the link completes the tour + opens help (and is
  omitted with no handler); `tests/appHeader.interaction.test.tsx`.
- **Not verified in a real browser:** the Chrome extension was disconnected for
  this change, so the Help-button -> tour -> "Read the full help" -> modal flow
  has only been exercised by tests (including real driver.js under jsdom), not
  by eye. Worth a quick manual pass: click Help on the upload screen and again
  with a document open; follow the closing link.

#### Follow-up: written Help removed; the tour is now the only help
*(same branch, `feature/help-starts-tour`)*

Per request, once the tour was signed off the old written help was deleted:

- **Removed:** `src/components/HelpModal.tsx`, `src/content/help-content.md`
  (and the now-empty `src/content/`), the `HelpModal` state in `App.tsx`, and
  the `?raw`-import parser. The 2026-09-18 "Real Help modal copy" changelog
  entry above is history only - that file no longer exists.
- **Removed the "Want the details? Read the full help" line** from *both* tour
  closing steps (the upload-screen intro, as asked, and workspace step 4, since
  its link target no longer exists): `HELP_LINK`, the `data-open-help` wiring in
  `runWalkthrough`'s `onPopoverRender`, the `{ onOpenHelp }` option on
  `runWalkthrough`/`useWalkthrough`, and the `.sm-tour-more`/`.sm-tour-link` CSS.
- The header **Help** button (`AppHeader` `onHelp` -> `restartWalkthrough`) is
  therefore the app's only help. README step 10 no longer mentions a written
  help. Anything the old help text explained that the five tour steps do not
  (e.g. the "Merging styles" two-paths detail, "What StyleMash does not do yet"
  scope limits, Attach/Remove Document B) now lives only in `README.md`.
- Tests 125 -> 122: deleted `tests/walkthroughHelpLink.test.ts` and the hook's
  `onOpenHelp` test; `appHeader.interaction.test.tsx` no longer asserts on the
  modal. Build, tests and lint pass. (Not re-verified in a browser - the Chrome
  extension was still disconnected.)

### 2026-09-21 - "About" button + modal (written overview, user-editable text)
*(branch `feature/about-modal`, stacked on the unmerged `feature/help-starts-tour`)*

New **About** button in the header, immediately right of **Help** (Help = guided
tour, About = written text). It opens `AboutModal` - the old help modal
restored from git history (`d6513a7^:src/components/HelpModal.tsx`) and renamed
- with the same dialog chrome (heading "About", scrollable body, Close). The
modal's open state lives in `AppHeader`.

- **The text is a plain file the owner edits directly:** `src/content/about-content.md`
  (imported with Vite's `?raw`, parsed once at module load). Format: first
  `# ` line = the title shown under the modal heading; each `## ` starts a
  section; **blank lines separate paragraphs** (consecutive lines are joined into
  one paragraph - so put a blank line between numbered items); a block whose every
  line starts with `- ` renders as a bullet list. No JSX, no escaping.
- **Content** was written from `README.md`'s user-facing parts (what it is,
  privacy, supported formats, scope limits, the "needs repair" note, workflow) plus
  the details the five-step tour doesn't carry (the two ways to merge, Customise
  defaults, attaching Document B, undo/clear/start over, saving, light/dark).
  README's developer sections (Node install, scripts, troubleshooting) are
  deliberately left out - they are not for in-app readers.
- Tests: `appHeader.interaction.test.tsx` gained an About case (button sits right
  after Help; opens; Close closes) asserting on the modal's own `<h2>About</h2>`
  rather than the editable text, so wording edits won't break it. 123 tests total.
- Verified in Chrome: button placement, modal render, all 12 sections, the two
  numbered merge steps as separate paragraphs, Close.

### 2026-09-21 - "Help" button relabelled "Walkthrough"
*(same branch, `feature/about-modal`)*

The header button that replays the guided tour now reads **Walkthrough** (About
is still to its right). `AppHeader`'s `onHelp` prop became `onWalkthrough` so the
code matches the UI; comments, tests, `README.md` step 10 and the "Getting
started" paragraph in `src/content/about-content.md` updated. **Older changelog
entries above still say "Help button" - that is the same button under its old
name.** The tooltip ("Take a quick guided tour") is unchanged. 123 tests pass.

### 2026-09-21 - Current styles progress footer matches its header; bright green fill
*(branch `feature/progress-footer`, not yet merged)*

The "N of M merged into a User-Created style" band at the bottom of the Current
styles panel (`StyleReportPanel.tsx`) now uses the same `bg-chrome-mid` as that
panel's title bar, so the panel is bracketed top and bottom by one colour. Text
moved to the light-on-dark chrome tokens (label `text-chrome-muted`, the "N left"
count `text-chrome-fg` + medium weight), the track is a darker recess
(`bg-chrome`), and the fill is **`bg-green-400` - deliberately the same class as
the "BETA" tag in `AppHeader`**, per request (measured in Chrome: both compute to
`oklch(0.792 0.209 151.711)`; footer and header both `rgb(48, 20, 94)` in light
mode). Contrast checked: muted text ~6:1 and green ~9:1 on the band, both themes.
*Gotcha:* Tailwind v4's `green-400` is an oklch value that is brighter than the
v3 hex `#4ade80`, so a hand-typed token would NOT have matched - use the utility.
Also: a `*/` inside a CSS comment (I wrote `tag-*/progress`) ends the comment
early and breaks the Tailwind build - avoid it in `index.css` comments.

#### Follow-up: Document Preview header = Current styles header
*(same branch, `feature/progress-footer`)*

The Document Preview title bar now uses `bg-chrome-mid` - identical to Current
styles' bar (and its progress band) - with the same `border-line`, title
`text-chrome-fg` (was white) and hint `text-chrome-muted` (was violet-200).
Measured in Chrome: both bars `rgb(48,20,94)` (light) / `rgb(42,16,82)` (dark),
all three headers still 60px. Only New Styles' bar stays deeper (`chrome`).
**The `brand`/`brand-edge`/`brand-soft` tokens were removed** (nothing used
them any more), so the earlier entries that call `chrome-mid` "halfway between
brand and chrome" are history: `chrome-mid` is now just a literal violet
(`#30145e` light / `#2a1052` dark) shared by those two bars and the progress
band. Edit it in one place (`index.css`) to retune all three at once.

### 2026-09-22 - "Save your file" button is the progress-bar green
*(branch `feature/save-button-green`, not yet merged)*

`SaveButton` moved from `bg-emerald-600`/white text to **`bg-green-400`** - the
same class as the merge-progress fill in Current styles and the "BETA" tag - with
`enabled:hover:bg-green-300`. **Text is now dark (`text-chrome`, semibold), not
white:** white on this green is only ~1.8:1, dark violet is ~11:1 in both themes.
Disabled state unchanged (`bg-disabled`/`text-disabled-fg`). Doc comment updated.
Build/tests/lint pass; **not eyeballed in a browser** (Chrome extension was
disconnected) - worth a quick look at the button (esp. the hover shade) in both
themes.

### 2026-09-22 - "Upload your own" button label; saved files end in "-MASHED"
*(branch `feature/upload-your-own-mashed`, stacked on the unmerged `feature/save-button-green`)*

- **"Attach custom Word styles" -> "Upload your own"** (`AttachReferenceDocButton.tsx`;
  its loading label "Reading reference document..." is unchanged, and the
  companion "Remove Document B" button keeps its name). Kept in sync in: the tour's
  New Styles step (now "...create one with + New Style, or bring in the styles from
  another Word file with **Upload your own**" - careful, that string is single-quoted
  JS, so no apostrophes), `about-content.md` (2 places), `README.md` step 7, and
  the `UserStylesPanel` comment.
- **Saved filename suffix `-RIPPED` -> `-MASHED`** (`Report.docx` -> `Report-MASHED.docx`):
  `serializeDocx.ts#buildRippedFilename` renamed **`buildMashedFilename`**;
  `serializeRoundtrip.test.ts` expectations, `SaveButton` comment, `README.md` step 11
  and `about-content.md` updated. Older changelog entries above still say `-RIPPED`
  - history only.
- Also renamed the internal prop `onRipAnotherFile` -> `onMashAnotherFile`
  (`StyleReportPanel`/`App`), which belongs to the "Mash a different file" button.
- Build, 123 tests, lint pass.

#### Follow-up: New Styles footer takes the header colour
*(same branch, `feature/upload-your-own-mashed`)*

Both footer rows in `UserStylesPanel` ([Clear list | Upload your own] and
[Undo | Mash it] + Save) now use the New Styles title bar's `bg-chrome`; the
divider between the two rows was dropped so they read as one footer. Their
controls moved to the light-on-dark chrome tokens: the outline buttons ("Clear
list", "Remove Document B") use `border-chrome-edge` / `text-chrome-fg` /
`hover:bg-chrome-hover`, and the **disabled state of Undo, Mash it, Save and
Upload your own** is now `bg-chrome-hover` + `text-chrome-dim` (the old pale
`disabled:bg-disabled` chip would glare on a dark bar in light mode). Contrast
(computed): disabled text ~4-5:1 on its chip, fg text ~15:1 on the bar. The
`disabled`/`disabled-fg` tokens are still used by `ContentMergeDialog` and the
hidden preview merge button. **Not eyeballed in a browser** (Chrome extension
disconnected) - please check both themes, especially the disabled buttons.

### 2026-09-22 - New Styles footer reordered; docs/tour audit made a standing rule
*(branch `feature/upload-your-own-mashed`)*

New Styles footer order, top to bottom: **`[Undo | Mash it]`, `Save your file`,
then `[Clear list | Upload your own]`** (was Clear/Upload on top, Undo/Mash/Save
below). All three rows sit in one `data-tour="mash-footer"` wrapper
(`UserStylesPanel.tsx`) with a single top border and `bg-chrome`; gaps between
rows are an even 8px (measured in Chrome). The walkthrough's last step now
spotlights the **whole footer** (was only Undo/Mash/Save) and its text adds
"The very last row holds Clear list and Upload your own"; step 3 says Upload your
own is in the panel's "bottom row". README steps 7/8/11 and `about-content.md`
(Upload your own, Clear list, Save) now give the precise positions.

**New standing rule (also saved to assistant memory): every UI change must update
the docs and the walkthrough** - see the new "Standing rule" section near the top
of this file for the checklist.

### 2026-09-30 - Numbering in the saved file now matches New Styles; same-named styles are adopted
*(branch `feature/no-numbering-headings`, not yet merged)*

Reported: merging into "Heading 2 No Numbering" left numbers in the saved file.
Tested against a real brochure (numbering from Word's button) and
`public/CLEAN-STYLES.docx` (numbering from styles), both by our own resolver
and by **opening the saved files in Microsoft Word and exporting to PDF**.

- **Root cause:** "Document title" and "Heading 1-4 No Numbering" were
  *character* styles in `DEFAULT_STYLES`. A character style can't touch
  paragraph numbering, so a numbered paragraph kept its direct `w:numPr`
  (numbering button) or its numbered `w:pStyle`. They are now `kind:
  'paragraph'`, `listFormat: 'none'`.
- **`listFormat: 'none'` paragraph styles write an explicit `<w:numId
  w:val="0"/>`** (`mergeStyles.ts#chooseStyleNumPr`/`setStyleNumPr`), the way
  CLEAN-STYLES.docx builds its own No Numbering styles, and the merge still
  drops the paragraph's direct numPr - so numbering is removed however it got
  there. (Word drops the redundant numId=0 on re-save; harmless.)
- **Numbered headings share one multilevel list** (`createHeadingListNumId`,
  `DefaultStyleDefinition.headingLevel`), so heading 1-4 number 1 / 1.1 /
  1.1.1 / 1.1.1.1 as previewed. Before, each got its own single-level "1."
  list.
- **Re-merging keeps a style's list** instead of minting a new
  abstractNum/num every time (which also knocked headings off the shared
  list). The Edit/Merge dialog keeps a record's `listPreviewText` when its
  list format is unchanged.
- **Document B ("Upload your own")**: a paragraph style with any numPr
  (including numId=0 "No Numbering") stays paragraph-kind, and its real list
  definition is copied across once per B list (`copyListDefinition`, drops
  pStyle/styleLink/nsid/picture-bullet references), so "1.1" survives.
- **Same-named styles are adopted, not duplicated** (user decision). Word
  folds same-name, same-type styles together on open (verified: our
  `heading3` merged into the document's `Heading3`, so an *untouched* Heading
  3 paragraph came out "1.1.1" in Word while StyleMash's preview showed it
  unnumbered). `findSameNamedStyleId` (case-insensitive name + same type) now
  makes mergeStyles/mergeParagraphStyle redefine the document's own style.
  Records that adopt one carry `adoptedFromDocument`; **"Clear list" and
  Remove Document B never delete those definitions**. Record matching by
  name is case-insensitive too, and `generateUniqueStyleId` avoids ids that
  differ only by case. (A *different-type* same-name clash - our character
  "Normal"/"caption" vs the document's paragraph ones - is left alone: Word
  renames ours to "Normal1"/"Caption1".)
- **Preview counts skipped parent levels like Word:** a heading 3 before any
  heading 1 shows 1.1.1 and the next heading 1 is 2 (`buildParagraphMarkers`).
  Checked against Word's PDF: 1.1.1, 2, 3, 3.1, 4, 4.1.1 in both.
- **Not changed (flagged):** Word's numbering button sometimes leaves a
  direct `w:ind` on the first/last list item; that indent remains after
  numbering is stripped (visible in Word). Literal numbers typed into text
  ("01 Discovery") are text, not numbering, and stay.
- **Docs:** the About text gets two new sections ("Numbering: headings and
  lists", "When your document already has a style with the same name") plus a
  Clear list note. README step 4 explains numbering and adoption, step 5's stale
  category names are fixed, and step 8 gets a Clear list note. The walkthrough
  copy names neither numbering nor tags, so it's unchanged. UI change: those
  five defaults now show the "Paragraph style" tag.
- Tests 123 -> 132: `tests/numberingOutcome.test.ts` (saves, re-opens and
  checks every heading/list default's markers against its preview, both
  numbering sources, shared outline, Word-style parent counting, list reuse,
  Document B cases); adoption tests in `mergeStyles`/`referenceDocStyles`/
  `workspaceReducer` (Clear list keeps adopted). Build + lint clean (known
  warning only). **Not verified in Chrome** - the extension was disconnected.

#### Follow-up: clashing names get a "User" suffix, not a number
*(same branch, `feature/no-numbering-headings`)*

Per request: when a StyleMash style shares its name with a *different-type*
style in the document (the bundled character "Normal"/"caption" vs Word's
paragraph ones), Word used to rename ours `Normal1`/`Caption1` on open.
`mergeStyles.ts#resolveUserStyleName` now names it **`NormalUser`** (then
`NormalUser2`, ...) up front - in the file *and* in the New Styles panel, so
both show the same name - and `generateUniqueStyleId` suffixes colliding ids
the same way (`User`, `User2`, ... in place of `1`, `2`). A same-type clash
is still adopted, not renamed. Resolution is idempotent, so re-clicking
"+ Defaults" finds and redefines the existing `NormalUser` rather than making
`NormalUser2`. Multi-word names get no space (`Normal BoldUser`, as seen when
CLEAN-STYLES.docx itself is loaded, since it has paragraph "Normal Bold"/
"CRICOS/TEQSA"). Verified in Word: a re-saved file keeps `NormalUser`,
`captionUser`, `Normal BoldUser`, `CRICOS/TEQSAUser` as-is. About text +
README note the suffix. Tests 132 -> 134 (`mergeStyles`, `workspaceReducer`).
No other code adds number suffixes to style names; `serializeDocx` numbers
relationship ids (`rId…`), which aren't style names.

### 2026-09-30 - Clash suffix is now "_User" with underscores for spaces
*(branch `feature/user-suffix-underscore`, not yet merged)*

Per request, the suffix from the previous entry changed from `User` to
`_User`, and spaces in the name become underscores: `Normal_User`,
`caption_User`, `Normal_Bold_User`, then `Normal_User_2`, ... on a further
clash (`mergeStyles.ts#userSuffixed`, used by both `resolveUserStyleName` and
`generateUniqueStyleId`). `slugify` now keeps underscores, so a suffixed
style's id matches its name (`Normal_Bold_User`). Earlier entries' `NormalUser`
examples are history. About text, README and tests updated (134 pass).

### 2026-09-30 - Version bump 0.1.1 -> 0.2.0 (still beta)
*(branch `feature/version-0.2.0`, not yet merged)*

`package.json`/`package-lock.json` `0.2.0`; footer `v.0.2.0-beta` (was
`v.0.1.1-beta`). Minor bump because the saved-file behaviour changed:
numbering now follows the target style, same-named styles are adopted, and
clashing names get `_User` (see the three entries above). README and the
About text carry no version string, so they needed no change.

### 2026-10-07 - Floating-pill scrollbars
*(branch `feature/floating-scrollbars`, merged into main)*

Per request, scrollbars carried over from MIDI Boss so both projects match:
a slim 4px pill floating on a transparent track (no buttons, no corner)
that widens slightly and turns accent with a soft glow on hover/drag.
`src/index.css` gains `--color-scroll-thumb`/`--color-scroll-thumb-hover`
(light in `@theme`, dark in `.dark`) and a new Scrollbars section using
`::-webkit-scrollbar`. Chrome ignores those pseudo-elements whenever
`scrollbar-color`/`scrollbar-width` are set - `html` already sets
`scrollbar-color` - so they're reset to `auto` inside
`@supports selector(::-webkit-scrollbar)`; Firefox keeps a thin standard
scrollbar in the same colours. No UI copy, tour step or label changed, so
docs/walkthrough needed nothing. `npm run build`, `npm test` (134/134) and
`npm run lint` (only the known `no-constant-binary-expression` warning)
pass. Not checked visually in Chrome this time (the browser extension was
disconnected); the served CSS was confirmed to contain the new rules. MIDI
Boss keeps the same block in its `src/theme.css` - keep the two in sync.

### 2026-12-15 - Dependency update (in-range), 6 audit advisories cleared
*(branch `feature/deps-update-2026-12`)*

Bumped everything to the latest version in its current major: react/react-dom
19.3.1, jszip 3.10.2, tailwindcss + @tailwindcss/vite 4.3.5, vite 6.4.6,
vitest 4.1.12, oxlint 1.98.0, @types/node 24.19.5, @types/react 19.3.4,
@types/react-dom 19.3.0. The lockfile was regenerated, which also pulled
patched transitive deps. `npm audit` went from 6 advisories (2 moderate, 4 high:
vite, @vitest/mocker, happy-dom, ws, source-map-js) to 0.

*Gotcha:* npm 10.9.9 (bundled with Homebrew node@22) crashes with `Cannot read
properties of null (reading 'edgesOut')` while resolving vitest's optional peer
set, for `npm update`, `npm install <pkg>` and even a lockfile-free install. The
lockfile was generated with `npx npm@11 install`; plain `npm ci` on npm 10 then
installs from it fine.

Not done (major upgrades, each needs its own branch and testing): vite 8 +
@vitejs/plugin-react 6, vitest 5, jsdom 31, TypeScript 7, @types/node 26, and
driver.js 1.8 -> 1.14 (pinned exactly on purpose; re-check the tour if bumped).
Build, 134 tests and lint pass (known warning only); `npm ci` verified on npm 10.

### 2026-12-15 - Vite 6 -> 8 (with @vitejs/plugin-react 4 -> 6)
*(branch `feature/vite-8`, not yet merged)*

`vite` `^8.4.3`, `@vitejs/plugin-react` `^6.3.1` (v6 requires Vite 8). No config
change was needed: `vite.config.ts` has no `esbuild`/`rollupOptions` settings,
and vitest 4.1.12 and @tailwindcss/vite 4.3.5 already accept Vite 8 (one deduped
Vite 8.4.3 in the tree). Vite 8 bundles with Rolldown, so `npm run build` takes
~140 ms instead of ~1 s; the output size is about the same (one ~540 kB JS chunk,
same >500 kB warning as before).

**Node floor raised:** Vite 8 needs Node `^20.19.0 || >=22.12.0`, so
`package.json#engines` now says exactly that (was `^18 || ^20 || >=22`), and the
README's Node sections drop Node 18. Render's `NODE_VERSION` 22.13.0 already
qualifies.

Lockfile generated with `npx npm@11 install` (npm 10.9.9 bug, see the previous
entry); a fresh `npm install` under npm 10, which is what Render runs, works.
Build, 134 tests, lint (known warning only), `npm audit` 0. **Verified in
Chrome** on the Vite 8 dev server: loaded `CLEAN-STYLES.docx`, "+ Defaults",
selected preview text, Mash it into `Normal_User` (count 0x -> 1x, progress 14
-> 15 of 19, Undo enabled), no console errors.
