#!/usr/bin/env node
/**
 * Watch the sibling project for findings nobody here has answered.
 *
 * Most of what this repo knows about the PowerPoint host was learned by
 * PowerChart over its real-host rounds, and until now it arrived by somebody
 * happening to read that repo. That is not a process; it is luck with a good
 * afternoon attached, and `docs/SIBLING.md` records what the luck already cost
 * — 44 hand-copied citations, five of them carrying a counter that goes stale
 * the next time a round runs.
 *
 * So: look every week, automatically, and say only what is NEW.
 *
 * **`TRIAGED` is the load-bearing half**, exactly as `KNOWN_ISSUES` is for
 * `office-js-watch.mjs`. Without it the sweep reports the same seventy findings
 * every Monday and is filtered within a month. With it the report is precisely
 * "here is something nobody here has looked at", and the table doubles as the
 * record of what was decided — which is the question a reader actually has when
 * they meet a finding referenced in a comment.
 *
 * Usage:
 *   node scripts/sibling-watch.mjs                  # fetch and report
 *   node scripts/sibling-watch.mjs --from dir/      # report from saved copies
 *   node scripts/sibling-watch.mjs --json           # machine-readable output
 *
 * Exit 0 when everything is answered, 3 when something is not, anything else
 * when the sweep itself broke. A broken run must never read as a quiet week.
 *
 * **Raw file reads only, never the GitHub API.** Both repositories are public,
 * so `raw.githubusercontent.com` answers without a token — which means this
 * runs in CI and in an agent session alike. `office-js-watch.mjs` reaches the
 * office-js API and says in its own docstring that the fetch half cannot run
 * everywhere; this one has no such half, deliberately.
 */
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { isMain } from "./is-main.mjs";

const RAW = "https://raw.githubusercontent.com/dannbleeker/powerchart/main";

/**
 * The sibling's curated tables, and nothing else.
 *
 * Its `CLAUDE.md` is the fullest record and the worst feed: over a thousand
 * lines of prose that diffs into noise. These four files are keyed, small, and
 * already worded for a machine to compare — they are what that project uses to
 * gate its own fake against a real host.
 */
export const SOURCES = [
  { path: "scripts/office-js-watch.mjs", table: "KNOWN_ISSUES", kind: "issue" },
  { path: "scripts/host-baseline.mjs", table: "FAKE_BASELINE", kind: "question" },
  { path: "scripts/host-baseline.mjs", table: "KNOWN_DIVERGENCES", kind: "question" },
  { path: "scripts/host-baseline.mjs", table: "UNSTABLE_ANSWERS", kind: "question" },
  { path: "scripts/host-baseline.mjs", table: "PENDING_QUESTIONS", kind: "question" },
  /**
   * `RENAMED_ANSWERS` is keyed by probe id like the rest, and it is worth being
   * exact about what it holds, because the first note written here was wrong.
   *
   * It does NOT rename questions. It renames a probe's ANSWER VOCABULARY: the
   * one entry says `all` and `none` were that probe's way of reporting its
   * question did not arise, and that they had been ranking as named answers.
   * Its cost is recorded there — **87 rounds of agreement about which end a
   * short read drops, on a question neither side had answered**, retracted
   * upstream on 2026-09-01.
   *
   * Adding it therefore reports nothing today: its only key is one this repo
   * triaged long ago. It earns its place anyway, because the NEXT entry will
   * arrive under a probe id, and a new id here is a finding by the same
   * definition as one appearing anywhere else.
   *
   * What it cannot do is tell us a MEANING changed under a key we already hold,
   * because `untriaged` compares keys and nothing else. That is a real limit of
   * this sweep and is stated rather than papered over: the retraction above was
   * found by READING the table, not by the sweep reporting it.
   */
  { path: "scripts/host-baseline.mjs", table: "RENAMED_ANSWERS", kind: "question" },
];

/**
 * `FATAL_SCENARIO_RATE` is deliberately NOT a source, and the reason belongs
 * next to the list rather than in a commit message.
 *
 * It is keyed by the sibling's own RENDERING SCENARIOS — "a big chart on a
 * slide of its own", "stop a run mid-draw" — and its values are crash-rate
 * thresholds per thousand runs. It is a regression gate on their product, not a
 * register of findings about the host, and this add-in draws no charts, runs no
 * per-shape loop and performs one insert. Every one of its nine keys would
 * enter `TRIAGED` as "NO EXPOSURE — their renderer's scenario", which is nine
 * rows of noise in the table whose whole value is that a row means something.
 *
 * If this add-in ever grows a drawing loop, this is the first table to add.
 */

/**
 * The keys of one `export const NAME = { … }` table.
 *
 * A regex over two-space-indented keys rather than an import, because importing
 * would run the sibling's code — a weekly job that executes a file fetched over
 * the network is a supply chain, not a sweep. Both quoted and bare keys, since
 * that repo uses both.
 *
 * Returns null when the table is not there at all, which is a BROKEN SWEEP and
 * not an empty one. A rename upstream would otherwise report "nothing new"
 * forever, which is the failure this whole file exists to prevent, committed by
 * the file itself.
 *
 * **Null for a table this can no longer READ, too.** The key pattern is anchored
 * on two-space indentation, so a reindent upstream — a formatter run, a nesting
 * change — yields an empty array, which is not null and would therefore be read
 * as "nothing new". The protection above covered a rename and not a reformat,
 * which is the identical silence by a likelier route.
 *
 * **But an EMPTY table is not an unreadable one, and treating them alike was a
 * defect this file carried from 2026-09-02 to 2026-09-11.** The rule used to be
 * "no keys means null", argued on the grounds that a genuinely empty curated
 * table is rare and that reporting it as broken "costs a person a minute". That
 * reasoning does not survive contact with `PENDING_QUESTIONS`, which is a WORK
 * QUEUE: the sibling's own comment says an id belongs there only between the
 * commit that adds it and the round that answers it. **Empty is its resting
 * state.** It emptied on 2026-09-01 and the weekly sweep went red every run
 * afterwards — not once, and not for a minute.
 *
 * So the two states are told apart by asking a second question. No keys at the
 * anchored indentation, but key-shaped lines somewhere else in the body, means
 * the indentation moved: unreadable, null. No key-shaped lines anywhere means
 * the table really is empty: `[]`, and the sweep reports a quiet week honestly.
 * Comment lines are stripped before that second look, or a table whose prose
 * happens to contain `something:` would read as code.
 *
 * The key charset takes `_` and `.` as well. It matched `[A-Za-z0-9-]` only, so
 * `brand_new_question` and `another.new.question` were dropped in silence —
 * from a sweep whose entire job is noticing something new. The sibling's ids
 * happen to use hyphens today, which is what made it latent.
 *
 * @param {string} source
 * @param {string} table
 * @returns {string[] | null}
 */
export function tableKeys(source, table) {
  const at = source.indexOf(`export const ${table}`);
  if (at < 0) return null;
  const rest = source.slice(at);
  const end = rest.search(/^\};/m);
  const body = end < 0 ? rest : rest.slice(0, end);
  const keys = [...body.matchAll(/^ {2}"?([A-Za-z0-9][A-Za-z0-9._-]*)"?:/gm)].map((m) => String(m[1]));
  if (keys.length > 0) return keys;
  // Nothing at two spaces. Look again at ANY indentation, past the opening
  // brace and with comment lines removed: a hit means the table is populated
  // and this parser has lost it, which is unreadable rather than empty.
  const inner = body.slice(body.indexOf("{") + 1);
  const code = inner.split("\n").filter((line) => !line.trim().startsWith("//"));
  return /^\s*"?[A-Za-z0-9][A-Za-z0-9._-]*"?:/m.test(code.join("\n")) ? null : [];
}

/**
 * What this repo has answered about the sibling's findings.
 *
 * Every key carries its reason, and **"no exposure" is a real answer** — the
 * most common one worth writing down, because an untriaged finding is
 * indistinguishable from an unnoticed one. Seeded by running this sweep against
 * the live tables and triaging what it reported, so the first Monday is quiet
 * rather than a wall of seventy rows nobody reads.
 *
 * Keys are `issue:<number>` and `question:<id>`, matching the sibling's own
 * spelling so a rename there surfaces as a new finding rather than silently
 * matching nothing.
 */
export const TRIAGED = {
  "issue:1650":
    "ADOPTED — a slide add whose sync never resolves though the slide lands. ADOPTED as doctrine rather than as a guard for a call we make: we never call `slides.add`, but `insertSlidesFromBase64` is the same shape, and the answer is the same one — the deck DELTA is the evidence, never the absence of an error. `insertDeck` counts before and after.",
  "issue:2328":
    "NO EXPOSURE — slideMaster.shapes throws GeneralException on the web. NO EXPOSURE — nothing here reads a master. Our cloned slides carry their layout relationship inside the package; the API is never asked.",
  "issue:2699":
    "NO EXPOSURE — a blank slide that is only blank to the eye. NO EXPOSURE — nothing here inspects whether a slide is blank.",
  "issue:2775":
    "RELEVANT — addTextBox deletes the SELECTED shape, web only. NO EXPOSURE to the call — this add-in never adds a text box. The CLASS matters though: the preview inserts at a moment when the user may have something selected, so `insertWhileSelectedProbe` asks whether an insert survives a standing selection rather than assuming it does.",
  "issue:2172":
    "NO EXPOSURE — addGeometricShape refused on a completely blank slide. NO EXPOSURE — no shape is ever added through the API.",
  "issue:2780":
    "NO EXPOSURE — a documented caveat with no code depending on it, in the sibling and here alike. NO EXPOSURE.",
  "issue:2881":
    "NO EXPOSURE — complex SVG renders wrong through the picture path. NO EXPOSURE — nothing here inserts a picture.",
  "issue:2903":
    "ADOPTED — a stale shape proxy answers `InvalidParam passed to GetItem(id)`, and that is the architecture here: it is the reason merge metadata is written into `ppt/tags/tagN.xml` before the insert rather than through a proxy afterwards. Its wait-two-seconds workaround is separately REJECTED — see the backlog.",
  "issue:3014": "NO EXPOSURE — powerPoint's API has no grouping story. NO EXPOSURE — no shape-level work at all.",
  "issue:3083":
    "NO EXPOSURE — setSelectedShapes([]) does not clear the selection on the web. NO EXPOSURE — this add-in never calls `setSelectedShapes`, which is what puts `getSelectedSlides` on the safe part of that surface.",
  "issue:3269":
    "NO EXPOSURE — office.js cannot read speaker notes at all. NO EXPOSURE, and worth saying why rather than leaving it to the label: `clone.ts` gives every copied slide its own notes page, which happens INSIDE the package. The API gap is real and we never reach for the API.",
  "issue:3309": "NO EXPOSURE — sVG cannot be read back out of a shape. NO EXPOSURE.",
  "issue:3698":
    "RELEVANT — a picture cannot be inserted while a shape is selected, and setSelectedShapes([]) may never resolve. NO EXPOSURE to the picture half. The selection half is why `insertWhileSelectedProbe` exists: we insert SLIDES, which is neither case, and nobody has established that it is safe.",
  "issue:3826":
    "NO EXPOSURE — a freshly-added slide's layout shapes throw GeneralException. NO EXPOSURE — nothing here reads a slide's layout through the API.",
  "issue:4272":
    "ADOPTED — a collection load of more than ~50 items answers short. ADOPTED — `ID_PAGE = 20` in `src/office/powerpoint.ts`, the same number for the same reason, and asked directly by the `deckRead` probe question.",
  "issue:4906":
    "NO EXPOSURE — slideLayout.shapes throws on decks built from a custom template. NO EXPOSURE — see #3826.",
  "issue:5455":
    "NO EXPOSURE — generalException reading ParagraphFormat.horizontalAlignment. NO EXPOSURE — text is replaced in the package, never through a text range.",
  "issue:6079":
    "RELEVANT — powerPoint on the WEB uppercases tag keys internally and then requires the uppercased spelling to read them back. RELEVANT AND ALREADY SAFE, by luck rather than by design until now: every key this engine writes (`SSF_MERGE_RUN`, `SSF_MERGE_RECORD`, `SSF_MERGE_BLOCK`) is already uppercase. `test/pptx.test.ts` should keep it that way — a lowercase key would be written into the package fine and be unreadable on the web.",
  "issue:2474":
    "ADOPTED — `SlideRange.id` lacks the `#XYZ` suffix the deck's own list carries. ADOPTED — `deckIdForSelectedSlide` matches by prefix and refuses two matches rather than guessing.",
  "issue:3565":
    "NO EXPOSURE — context.sync taking progressively longer every run. NO EXPOSURE, and the sibling's own note says why: it is WORD FOR MAC, not PowerPoint web, so it is not evidence about this host either.",
  "issue:6867":
    "RELEVANT — `Slide.exportAsBase64` omits modern comments and `ppt/authors.xml` from the exported deck. **A FINDING FOR US THAT THE SIBLING CORRECTLY MARKED NO EXPOSURE.** It calls that API for a PICTURE of a slide; we call `exportAsBase64Presentation` to read the TEMPLATE we then clone, so a part the export drops is a part the merged slides never get. Different call in the same family; ANSWERED 2026-08-28 by the sixth probe sheet: the presentation-level export drops them too, and `cloneSlide` drops comments on the file route so the two routes agree.",
  "issue:3784":
    "RELEVANT — shape TAGS are lost when a shape is cut and pasted on PowerPoint web. RELEVANT and documented rather than guarded: a merged slide cut and pasted into another deck loses its run tag, so undo cannot find it. Already carried as a caveat in `docs/MANUAL.md`. Detecting it is refused for the sibling's reason — the count would be swamped by tag writes the host refuses anyway.",
  "issue:6266":
    "NO EXPOSURE — getImageAsBase64 differs between Mac and Windows for content add-ins. NO EXPOSURE — nothing here rasterises anything.",
  "issue:6498":
    "RELEVANT — shapes inserted on the web may appear in the slide PREVIEW but not the main view without a refresh. RELEVANT as a support answer rather than as a defect to fix: a user reporting that merged slides are missing may be seeing this, and the deck delta will say the slides landed. Nothing here can read the canvas to tell them apart.",
  "issue:5022":
    "NO EXPOSURE — context.sync runs indefinitely when shapes are re-read after an image insert. NO EXPOSURE — no image inserts and no shape re-reads.",
  "issue:5101":
    "NO EXPOSURE — a placeholder keeps `type: Placeholder` when reused. NO EXPOSURE — nothing here reads a shape's type.",
  "issue:5264":
    "NO EXPOSURE — a part of the object model Office.js cannot reach. NO EXPOSURE — recorded as a limitation on both sides.",
  "issue:5849": "NO EXPOSURE — shape.group throws GeneralException. NO EXPOSURE — no grouping.",
  "issue:5896": "NO EXPOSURE — reported alongside another SVG defect. NO EXPOSURE.",
  "issue:6363":
    "RELEVANT — `PowerPoint.run`'s batching fails to load properties reliably — properties not available after `context.sync()`, web only. HIGHLY RELEVANT: `deckSlideIds` batches a `load(\"id\")` across up to twenty `getItemAt` handles and reads them all after one sync, which is precisely the shape this describes. Asked by the `deckRead` probe question's `empty` arm.",
  "issue:2714":
    "NO EXPOSURE — setSelectedDataAsync converts points to pixels. NO EXPOSURE — the pane calls it to type a field into a text box, as text and with no position or size.",
  "issue:6329":
    "RELEVANT — PowerPoint on the WEB forces a full presentation save on every `context.sync()`, read-only syncs included. " +
    "THIS IS OUR HOST AND OUR EXACT CALL SHAPE, so it is live exposure rather than a recorded curiosity. `deckSlideIds` " +
    "costs `1 + ceil(slides / 20)` syncs — one for `slideCount`, one per page of `ID_PAGE` — and every one of them is " +
    "READ-ONLY: it loads `id` and writes nothing. On a 200-slide deck that is eleven syncs, and if this issue is right it " +
    "is also eleven forced full saves, on the merge path, for a scan the user did not ask for. " +
    "Nothing to change today, and the reason is worth writing down rather than leaving implicit: the paging design " +
    "adopted for office-js#4272 already gives us the fewest syncs this read can be done in, one per twenty slides " +
    "instead of one per slide, so the exposure is bounded by a constant we picked for another reason. " +
    "**The status is CONTESTED and must not be built on either way** — Microsoft marked it fixed on 2026-08-10 and the " +
    "reporter rebutted with video the same hour; it carries both `Status: fixed` and `Needs: author feedback`. The thing " +
    "that would settle it here is a measurement, not a reading: sync count against wall-clock on a large deck.",
  "question:getcount-populates-same-sync":
    "RELEVANT: `deckSlideIds` calls `getCount()` and then reads `getItemAt` handles, and the sibling has recorded a host whose count is right while the list is empty. This is why the paging loop trusts the scalar count and not a collection load.",
  "question:getitemat-past-end":
    "RELEVANT: both `deckSlideIds` (paging by index) and `undoInsert` (deleting by index, highest first) index into the collection. What the host does past the end bounds both.",
  "question:which-end-a-short-read-drops":
    "RELEVANT: office-js#4272 again. Our own probe asks the same thing as `prefixOk` — whether a short read is the first n IN DECK ORDER — because a short read that is not a prefix makes a slide NUMBER wrong rather than merely a list shorter. " +
    "**THE SIBLING HAS SINCE RETRACTED ITS ANSWER, and reading that retraction found the same defect in ours (2026-09-11).** Its `RENAMED_ANSWERS` records that `all` and `none` were the probe's way of saying the question DID NOT ARISE, that they ranked as named answers, and that `all` matched the fake's `all` — so 87 rounds recorded agreement on a question neither side had answered. " +
    "Ours was the mirror image: `prefixOk` was `loaded.every((id, i) => id === positional[i])`, and `positional` is a SECOND read that can come back short for the very reason this arm exists (office-js#6363). When it did, the comparison ran against `undefined`, returned false, and `deckReadVerdict` reported 'NOT in deck order — the merge would clone slides nobody chose' about a check that never ran. `prefixOk` is now left undefined in that case and the verdict names the condition, reading the `byPosition` count that was already being recorded and consulted by nothing.",
  "question:how-many-collection-reads-a-context-survives":
    "RELEVANT: `deckSlideIds` makes one `PowerPoint.run` per page, deliberately, so no context accumulates reads. Recorded so the reason survives if anyone tries to make it one batch.",
  "question:delete-then-lookup":
    "RELEVANT as doctrine: undo deletes by position, highest index first, and re-counts the deck rather than believing the call. Whether a deleted slide still resolves is exactly the question that made by-id clean-up unsafe.",
  "question:scratch-slides-returned":
    "ADOPTED as doctrine. The sibling's by-id clean-up left 45 blank slides; our probe's sweep is positional and triple-clamped, and each clamp is proven load-bearing in `test/undo.test.ts`.",
  "question:shapes-by-index-vs-items": "NO EXPOSURE — a question about a SHAPE collection. Nothing here reads shapes.",
  "question:creationid-on-fresh-shape":
    "NO EXPOSURE, and worth saying why: we do write `p14:creationId`, but on a cloned SLIDE and inside the package. These three questions are about a shape's creation id read back through the API.",
  "question:creationid-survives-a-sync": "NO EXPOSURE — see `creationid-on-fresh-shape`.",
  "question:creationid-survives-grouping":
    "NO EXPOSURE — see `creationid-on-fresh-shape`; there is no grouping here either.",
  "question:load-isnullobject-populates":
    "RELEVANT, contained — `runTagsAt` is the one place this is called, on a slide's TAGS, and it names `isNullObject` in " +
    "its load rather than trusting the sync to fill it. A wrong answer reads as no evidence, which `provenSweep` already handles.",
  "question:load-id-populates-isnullobject": "RELEVANT, contained — see `load-isnullobject-populates`.",
  "question:getitemornullobject-missing": "RELEVANT, contained — see `load-isnullobject-populates` and office-js#6948.",
  "question:shape-add-fresh-slide-proxy": "NO EXPOSURE — adds a shape to a slide proxy. No shape work here.",
  "question:shape-add-held-slide-proxy":
    "NO EXPOSURE — see `shape-add-fresh-slide-proxy`. Also in UNSTABLE_ANSWERS, so nothing may be built on its answer in either repo.",
  "question:shape-add-held-slide-proxy-again": "NO EXPOSURE — the partner of `shape-add-held-slide-proxy`.",
  "question:shape-resolve-held-slide-proxy": "NO EXPOSURE — resolving a held shape proxy.",
  "question:shape-add-fresh-getitem-slide": "NO EXPOSURE — see `shape-add-fresh-slide-proxy`.",
  "question:shape-add-positional-slide-proxy": "NO EXPOSURE — see `shape-add-fresh-slide-proxy`.",
  "question:shape-proxy-survives-one-sync":
    "NO EXPOSURE — no proxy is held across a sync here; a merge holds only slide indices.",
  "question:shapes-items-count-honest":
    "NO EXPOSURE to the SHAPE collection. The equivalent question about the SLIDE collection is the one that matters here, and our own probe asks it as `deckRead`.",
  "question:shapes-items-via-positional-slide": "NO EXPOSURE — see `shapes-items-count-honest`.",
  "question:tags-add-same-key-twice":
    "NO EXPOSURE to the API question. The package equivalent is real and already handled: `tags.ts` finds the next free `tagN` rather than overwriting `tag1.xml`, which would destroy another tool's tags.",
  "question:tags-on-fresh-shape":
    "NO EXPOSURE — tags are written into the package, never onto a shape through the API.",
  "question:tag-through-refetched-shape": "NO EXPOSURE — see `tags-on-fresh-shape`.",
  "question:how-many-syncs-a-creation-handle-survives":
    "NO EXPOSURE — no handle from a creation call is ever held here; an insert returns nothing we keep.",
  "question:collection-read-poisons-the-creation-handle":
    "NO EXPOSURE — see `how-many-syncs-a-creation-handle-survives`.",
  "question:does-a-failed-group-poison-the-tag": "NO EXPOSURE — no grouping.",
  "question:addgroup-returns-usable": "NO EXPOSURE — no grouping.",
  "question:group-children-via-getcount": "NO EXPOSURE — no grouping.",
  "question:group-reports-its-children": "NO EXPOSURE — no grouping.",
  "question:group-of-existing-shape-readable": "NO EXPOSURE — no grouping.",
  "question:binding-names-shape-later":
    "NO EXPOSURE, and the route is REJECTED rather than merely unused: the sibling's probe showed the host rejects the batch carrying the binding, with a control arm proving it was the binding. See the backlog's rejected list.",
  "question:picture-then-shape-read": "NO EXPOSURE — no picture inserts.",
  "question:slide-layout-readable": "NO EXPOSURE — nothing here reads a layout through the API.",
  "question:layouts-readable": "NO EXPOSURE — see `slide-layout-readable`.",
  "question:untrack-available":
    "NO EXPOSURE — a merge holds a handful of proxies for one batch, so there is nothing to untrack. The sibling measured it unavailable on this host anyway.",
  "question:untrack-available-on-shape": "NO EXPOSURE — see `untrack-available`.",
  "question:rotation-keeps-the-unrotated-box":
    "NO EXPOSURE — whether the host keeps reporting a shape's UNROTATED bounding box after `rotation` is set. Nothing " +
    "here reads a shape's geometry, rotated or not; a merge copies slide parts wholesale and never asks the API about a " +
    "shape. Worth noting what the sibling's own evidence says, because it is about the API surface we avoid rather than " +
    "about rotation: the host would not answer AT ALL for a just-added shape in 31 of 36 passes. That is the same " +
    "just-added-proxy wall as `shape-add-fresh-slide-proxy` and the rest, and it is the wall this engine is built to " +
    "stay behind.",
  "question:named-preset-resolves":
    "NO EXPOSURE — whether a named `GeometricShapeType` preset resolves and draws. This add-in adds no shapes and names " +
    "no presets. Surfaced here only because it was retired from the sibling's `PENDING_QUESTIONS` into its committed " +
    "sheet, which moves the key rather than removing it.",
  "question:group-members-report-geometry":
    "NO EXPOSURE — whether the members of a group, read back through the API, report their own position and size. " +
    "This add-in never groups shapes and never reads a shape's geometry; a merge copies slide parts wholesale. The " +
    "sibling's own backlog says its `threw` answer is about the probe's ROUTE (a group read through the scratch slide) " +
    "and not about the host's members, so it is not evidence for anything here either way.",
  "issue:6658":
    "RELEVANT — there is no supported way to narrow a manifest to some PLATFORMS, and Partner Center derives the " +
    "certified platform list from what the manifest declares. Not a runtime defect; a certification fact, and ours as " +
    'much as the sibling\'s. `<Host Name="Presentation" />` is web, Windows, Mac and iPad as one unit, and our manifest ' +
    "declares no `<Requirements>` at all (the floor is checked at runtime by `checkFloor`), so nothing in it narrows the " +
    "surface a reviewer may test on. That is why `docs/PUBLISHING.md` treats touch-only, Gecko and WebKit as items to " +
    "close rather than platforms to exclude. The reporter's own attempt to narrow the block produced `No Supported Office " +
    "Products`, so there is no escape to reach for. Nothing to change.",
  "issue:6183":
    "NO EXPOSURE — PowerPoint on the web applies `left` and not `top` when both are set on a shape in one sync. Nothing " +
    "here moves a shape through the API: a merge writes slide parts into the package and inserts them whole.",
  "issue:6948":
    "RELEVANT — `customXmlParts.getByNamespace(...).getItemOrNullObject` THROWS for a missing id instead of returning a " +
    "null object (desktop). NO EXPOSURE to that call: custom XML lives in the package here and is never read through " +
    "the API. The CLASS reaches us once: `runTagsAt` reads `slide.tags.getItemOrNullObject(TAG_RUN)`, and a slide the run " +
    "did not make has no such tag, which is exactly the case this issue says can throw rather than answer null. " +
    "ALREADY CONTAINED, and by design rather than luck: the whole batch is in a try/catch that returns no evidence, and " +
    "`provenSweep` reads no evidence as it did before tags existed — the size-clamped plan on a first press, and NOTHING " +
    "on a repeat press, which is what `requireProof` is for. What the host " +
    "answers has been measured only for a tag that IS there; a missing key is unmeasured, and the guard must not be " +
    "removed on the grounds that OrNullObject is documented not to throw.",
  "issue:4121":
    "NO EXPOSURE — `addLine` comes out bent when given a zero height or width. No line, and no shape of any kind, is ever " +
    "added through the API here.",
  "issue:4222":
    "RELEVANT — `getSelectedShapes()` sometimes answers an EMPTY array while a shape is selected, web and desktop. The " +
    "add-in itself never calls it (the block comes from `getSelectedSlides`, a different call), but the probe's " +
    "`insertWhileSelectedProbe` does, to learn whether a slide insert survives a standing selection. A false empty " +
    "answer there already FAILS SAFE: `selectedInsertVerdict` grades zero selected shapes as NOT ASKED, never as a pass. " +
    "What it got wrong was the sentence: it said nothing WAS selected, which is the host's answer restated as a fact. It " +
    "now says the host REPORTED nothing selected and names this issue, so a tester who did click a shape is told why the " +
    "sheet disagrees with them.",
  "issue:3552":
    "NO EXPOSURE — `setSelectedSlides` throws when the notes pane holds the selection, desktop only. This add-in never " +
    "calls `setSelectedSlides`; it READS the selection with `getSelectedSlides` and moves nothing.",
  "issue:3715":
    "NO EXPOSURE on the path we take — `insertSlidesFromBase64` loses centre alignment on inserted text boxes, but the " +
    "repro passes `UseDestinationTheme` and `insertDeck` passes `KeepSourceFormatting`. The probe's " +
    "`insertFreshDestTheme` arm does use `UseDestinationTheme`, and it asks only whether the insert lands, never how the " +
    "text looks, so its answer is not evidence either way. If the product's insert is ever switched to follow the " +
    "deck's theme, this issue is part of the price: a mail-merge template's centred title would come out left-aligned on " +
    "every merged slide.",
  "issue:6130":
    "NO EXPOSURE — PowerPoint table cells read back no fill or border colour. Nothing here reads a table through the " +
    "API; text in a template's table cells is merged in the package like any other text.",
  "issue:6933":
    "NO EXPOSURE — setting `font.color` or `font.underline` does not visually override hyperlink theme formatting " +
    "(desktop). Nothing here writes font properties through the API; a hyperlink in a template is copied with its " +
    "slide, untouched.",
  "issue:4988":
    "NO EXPOSURE — Excel table creation slows down while heavy workbooks are open. EXCEL, not PowerPoint; it reaches the " +
    "sibling's sweep on a shared search term.",
  "issue:5537":
    "NO EXPOSURE — `Document.insertFileFromBase64()` strips web extension settings, WORD ON MAC. We call " +
    "`Presentation.insertSlidesFromBase64`, a different method on a different host, and store nothing in document " +
    "settings.",
  // Triaged 2026-12-15 from the sibling's own one-line summaries and this repo's
  // code. The office-js threads were NOT read: that repository is outside what
  // this session could reach. Each row says what would reopen it.
  "issue:7015":
    "RELEVANT — on PowerPoint for the web, `context.sync()` never resolves or rejects after " +
    "`exportAsBase64Presentation()` on large presentations (about 4MB and up). THAT IS OUR CALL ON OUR HOST: it is the " +
    "subset route of `readTemplate`, which every 1.10 host takes to read the template block. The sibling never calls it, " +
    "which is why it marked this no exposure. FALLBACK BUILT 2026-12-15: when the export batch runs out of `BUDGET.file`, " +
    "`afterExportFailed` moves the read to the file route — `getFileAsync`, the whole deck, `templateOffset` placing the " +
    "block — on a Timeout ONLY, since anything that raised is an answer. `RouteMemory` keeps that route for the rest of " +
    "the pane's life, so the wait is paid once. Built on the issue's report, not a measurement: " +
    "whether the threshold is the deck or the export, and whether the web serves `getFileAsync` while an abandoned batch " +
    "is outstanding, are unmeasured. A probe arm on a deck over 4MB would settle both.",
  "issue:6891":
    "RELEVANT, harmless by construction — `insertSlidesFromBase64` does not preserve the source theme or fonts when " +
    "called from an add-in (closed; thread unread). We insert with `KeepSourceFormatting`, and unlike the sibling our " +
    "merged runs use whatever the template used, theme fonts included. But the source IS the destination: both template " +
    "routes read the user's own presentation, so a host that applied the destination theme would apply the same theme " +
    "the template was drawn in. REOPEN if the thread shows explicit run-level formatting being dropped, or if a merge " +
    "ever writes into a presentation other than the one its template came from.",
  "issue:6740":
    "RELEVANT — PowerPoint Online: `context.sync()` on read-only operations triggers autosave. The independent " +
    "duplicate of office-js#6329, which is the row to read: same mechanism, same exposure (the read-only syncs of " +
    "`deckSlideIds`), nothing separate to do.",
  "issue:6414":
    "RELEVANT, contained — Windows versus Mac performance discrepancy around `getItemOrNullObject` (closed; title only). " +
    "`runTagsAt` queues one `slide.tags.getItemOrNullObject` per slide of the undo range in a single sync. A slow Mac " +
    "answer lands in its `BUDGET.read` timeout and its catch, which `provenSweep` reads as no evidence — position alone, " +
    "as before tags existed. No Mac has ever answered a probe sheet, so a Mac-specific slowness is unmeasured rather " +
    "than ruled out.",
  "issue:7049":
    "RELEVANT as a support answer — on PowerPoint for the web, when one `context.sync()` changes several slides, only " +
    "the last is redrawn (thread unread). A merge lands every slide in ONE `insertSlidesFromBase64`, and undo deletes " +
    "its whole range in one sync, so both are that shape. Neither DECIDES anything from the canvas: the insert is " +
    "judged by the deck delta and the undo by a re-count. A user who sees stale slides after either is in the same " +
    "place as office-js#6498 — the deck is right, the view is behind.",
  "issue:6237":
    "NO EXPOSURE — loading the tags of a DATE PLACEHOLDER throws `InvalidParam passed to GetItem(id)` on the web. Every " +
    "tag this add-in reads is a SLIDE tag (`runTagsAt`); it never reads a shape's tags, placeholder or otherwise. Were " +
    "the class to reach slide tags, the read is the one already contained for office-js#6948.",
  "issue:6195":
    "NO EXPOSURE — `Table.mergeCells` and `TableCell.resize` behave unlike the documentation. No table is created or " +
    "changed through the API here; a template's table is copied with its slide and its cell text merged in the package.",
  "issue:6129":
    "NO EXPOSURE — TextRuns inside PowerPoint table cells are read-only through the API. Table cell text is merged in " +
    "the package, at the run level, before the insert; the API is never asked to write it.",
  "issue:6906":
    "NO EXPOSURE — `Shape.textFrame` throws for table shapes, and table cell text cannot be reached. Nothing here reads " +
    "or writes a `textFrame` on a user's shape; the product adds no text box at all.",
  "issue:7040":
    "NO EXPOSURE — `presentation.customXmlParts` omits parts not referenced from `p:custDataLst`, such as SharePoint " +
    "document properties. This add-in reads and writes no custom XML part; its metadata is slide tags in " +
    "`ppt/tags/tagN.xml`, related from the slide's own `custDataLst`, and read back by `runTagsAt`.",
  "issue:7098":
    "NO EXPOSURE — `setSelectedShapes` hangs on the web when the selection moves to another shape. This add-in never " +
    "calls `setSelectedShapes`, in the pane or the probe; it only READS the selection (`getSelectedSlides`, and the " +
    "probe's `getSelectedShapes`), which is the same line office-js#3083 and #3698 are held to.",
  "issue:7111":
    'NO EXPOSURE — `setSelectedSlides()` leaves `context.sync()` pending on the web ("SlideType is none"). The sibling ' +
    "calls it and bounds it; this add-in never calls `setSelectedSlides` and moves no selection, as for office-js#3552.",
};

/**
 * The closed vocabulary every `TRIAGED` reason opens with.
 *
 * A prefix rather than prose, because something has to be able to ASK which
 * findings we acted on. `docs/SIBLING.md` is the human record and it can fall
 * behind this table silently — which is the exact drift this whole apparatus
 * exists to stop, and it would be embarrassing to build it with the flaw
 * inside. `test/sibling.test.ts` asserts the ledger mentions every finding that
 * is not NO EXPOSURE.
 *
 * `NO EXPOSURE` is first because it is the answer nobody writes down and the
 * one that makes the sweep quiet enough to read.
 */
export const VERDICTS = ["NO EXPOSURE", "ADOPTED", "RELEVANT"];

/**
 * The verdict a reason opens with, or undefined when it opens with none.
 *
 * @param {unknown} reason
 * @returns {string | undefined}
 */
export function verdictOf(reason) {
  return VERDICTS.find((v) => typeof reason === "string" && reason.startsWith(v));
}

/**
 * Findings present upstream with no row in `TRIAGED`.
 *
 * @param {{kind: string, table: string, keys: string[]}[]} tables
 * @param {Record<string, string>} [triaged]
 * @returns {{id: string, kind: string, key: string, tables: string[]}[]}
 */
export function untriaged(tables, triaged = TRIAGED) {
  /** @type {Map<string, {id: string, kind: string, key: string, tables: string[]}>} */
  const seen = new Map();
  for (const { kind, table, keys } of tables) {
    for (const key of keys) {
      const id = `${kind}:${key}`;
      if (Object.prototype.hasOwnProperty.call(triaged, id)) continue;
      const hit = seen.get(id);
      if (hit) hit.tables.push(table);
      else seen.set(id, { id, kind, key, tables: [table] });
    }
  }
  return [...seen.values()];
}

/**
 * Every table, from whatever `read` hands back for a path.
 *
 * @param {(path: string) => string} read
 * @returns {{path: string, table: string, kind: string, keys: string[]}[]}
 */
export function tablesFrom(read) {
  /** @type {Map<string, string>} */
  const cache = new Map();
  /** @type {{path: string, table: string, kind: string, keys: string[]}[]} */
  const out = [];
  for (const { path, table, kind } of SOURCES) {
    if (!cache.has(path)) cache.set(path, read(path));
    const keys = tableKeys(cache.get(path), table);
    if (keys === null)
      throw new Error(
        // Names the CONDITION — this parser cannot read the table — and offers
        // the causes as candidates rather than as a finding. It used to assert
        // "emptied" among them, which stopped being true when an empty table
        // became a legitimate answer, and a wrong cause in an error message is
        // read as a diagnosis: this one sent a later session looking upstream
        // for a rename that had not happened.
        `${path}: no keys could be read from ${table} — it is missing, renamed, moved, or ` +
          `reindented past this parser. (A table that is genuinely EMPTY is NOT this error: ` +
          `that reports zero findings and a quiet week.) ` +
          `A sweep that cannot read the table must say so rather than report a quiet week.`,
      );
    out.push({ path, table, kind, keys });
  }
  return out;
}

/**
 * @param {{id: string, kind: string, key: string, tables: string[]}[]} found
 * @returns {string}
 */
function report(found) {
  if (!found.length) return "Nothing new: every finding in the sibling's curated tables has a row in `TRIAGED`.\n";
  const issues = found.filter((f) => f.kind === "issue");
  const questions = found.filter((f) => f.kind === "question");
  const lines = [
    "## Sibling findings nobody here has answered",
    "",
    "Each needs a row in `TRIAGED` in `scripts/sibling-watch.mjs` and a line in",
    "`docs/SIBLING.md`. **“No exposure” is a real answer** — say it rather than",
    "leaving the row out, or this comes back next Monday looking identical.",
    "",
  ];
  if (issues.length) {
    lines.push(`### office-js issues (${issues.length})`, "");
    for (const f of issues) lines.push(`- [#${f.key}](https://github.com/OfficeDev/office-js/issues/${f.key})`);
    lines.push("");
  }
  if (questions.length) {
    lines.push(`### Host questions (${questions.length})`, "");
    // Which table a question sits in IS information: `UNSTABLE_ANSWERS` means
    // the sibling has seen it answer two ways, so building on it is a mistake
    // whatever it says today.
    for (const f of questions) lines.push(`- \`${f.key}\` — ${f.tables.join(", ")}`);
    lines.push("");
  }
  return lines.join("\n");
}

async function main(argv) {
  const json = argv.includes("--json");
  const fromAt = argv.indexOf("--from");
  const dir = fromAt >= 0 ? argv[fromAt + 1] : undefined;
  const read = dir
    ? (/** @type {string} */ path) => readFileSync(join(dir, String(path.split("/").pop())), "utf8")
    : await (async () => {
        /** @type {Map<string, string>} */
        const bodies = new Map();
        for (const path of [...new Set(SOURCES.map((s) => s.path))]) {
          const res = await fetch(`${RAW}/${path}`);
          if (!res.ok) throw new Error(`${path}: the sibling repo answered ${res.status}`);
          bodies.set(path, await res.text());
        }
        return (/** @type {string} */ path) => String(bodies.get(path));
      })();

  const tables = tablesFrom(read);
  const found = untriaged(tables);
  process.stdout.write(
    json
      ? `${JSON.stringify({ found, tables: tables.map((t) => ({ ...t, keys: t.keys.length })) }, null, 2)}\n`
      : report(found),
  );
  return found.length ? 3 : 0;
}

if (isMain(import.meta.url)) {
  main(process.argv.slice(2)).then(
    (code) => process.exit(code),
    (err) => {
      process.stderr.write(`sibling-watch: ${err instanceof Error ? err.message : String(err)}\n`);
      process.exit(1);
    },
  );
}
