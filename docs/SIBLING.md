# What we know from PowerChart, and how it gets here

Most of what this repo knows about the PowerPoint host was not learned here. It
was learned by [PowerChart](https://github.com/dannbleeker/powerchart), a
sibling add-in by the same author, over 174 real-host rounds against
PowerPoint on the web (counted 2026-08-27). SSF Merge had run zero real merges
at that point. Every host rule in
`CLAUDE.md` is a recording from that project.

That is a large and continuing debt, and it does not settle itself. This file is
how it gets paid: the single place PowerChart-derived knowledge lives, what was
done about each item, and the rules that stop a borrowed fact quietly going bad.

## Why this file exists — the drift, measured

On 2026-08-27 there were **44 citations of PowerChart across 24 source, script
and doc files**, every one hand-copied with no link back. Sorting them found two
kinds, and only one of them is a problem:

- **A single run's observation is durable.** "A by-id clean-up reported 45
  successful deletes having removed nothing" happened once, in one round, and
  will be true forever. Most citations are this. Leave them alone.
- **A live counter is a snapshot.** Four places said "174 consecutive archived
  rounds" and one said "passed 174 of 174". PowerChart's archive held exactly
  174 rounds that morning, so all five were right — and round 175 makes every
  one of them wrong, with nothing anywhere to say so.

One had already drifted. `docs/BACKLOG.md` read "of 327 answered batches the
slowest took 31s". The 327 comes from the measurement that reported **29.2s**;
the 31.1s figure comes from a later round with a larger population. A count from
one measurement and a maximum from another, in one sentence, both correct
separately.

## The rule

**A number copied from a live counter carries the date it was taken.**

That single change turns a claim into a recording. "174 of 174" rots the moment
another round runs. "174 of 174, measured 2026-08-27" never becomes false — it
only becomes older, and a reader can judge that for themselves. This is what
every durable citation here already does implicitly by describing one run.

Two corollaries:

- **Where the number adds nothing, drop it.** "Every rung answered in every
  archived round" is stronger than "in all 174" and cannot decay at all.
- **Never pair figures from two measurements.** They read as one finding and
  are not. This is what the batch-timeout sentence did.

PowerChart applies the same rule to itself and states the cost of breaking it:
its own memory file spent several rounds claiming "five sheets" while the table
it referred to held eight.

## How a fact gets here

1. Something is learned in PowerChart — a round, an upstream issue, a reverted
   fix.
2. It is triaged against **this** add-in's surface. The bar is PowerChart's own,
   and it is what keeps a report readable: not "this is interesting about
   Office.js" but **"if this were true, code in this repo would be wrong."**
3. It gets a row below — **including when the answer is "no exposure"**, which
   records that somebody checked. An untriaged item is indistinguishable from an
   unnoticed one.

Anything without a row is unanswered, and comes back.

### The precondition nobody should have to rediscover

Step 2 needs **both repositories checked out in the same session**. A session
holding only SSF Merge cannot read PowerChart's tables, cannot verify a
citation, and cannot do any of this by hand. It can read a sweep's output and
nothing else. Say so when starting work that depends on it.

### Where to read, in order of signal

PowerChart's `CLAUDE.md` is the fullest record and the worst feed — it is over a
thousand lines of prose and diffs into noise. The curated, machine-readable
surfaces are the ones worth watching:

| Source | What it holds |
| --- | --- |
| `scripts/office-js-watch.mjs` → `KNOWN_ISSUES` | Every office-js issue PowerChart has triaged, with what it did about each. We call a subset of the same APIs. |
| `scripts/host-baseline.mjs` → `FAKE_BASELINE`, `KNOWN_DIVERGENCES`, `UNSTABLE_ANSWERS`, `PENDING_QUESTIONS` | What that project knows about this host, already keyed and worded for a diff. |
| `docs/BACKLOG.md` rejected list | Decisions not to do things, with reasons. Cheaper to read than to re-derive. |
| `rounds/*.json` | One file per real-host round. Most say nothing new; the pooling tools are what read them. |

## The ledger

Every row is a PowerChart finding and what SSF Merge did about it. `no exposure`
is a real answer and the most common one worth writing down.

| PowerChart finding | Source | What we did |
| --- | --- | --- |
| A slide the run just added does not resolve by `slides.getItem(id)`; a by-id clean-up reported 45 deletes and removed nothing | field rounds; `deleteSlideByPosition` | **Adopted as architecture.** Merge metadata goes into the package before the insert; undo is positional with clamps (`src/host/undo.ts`). |
| Tag writes through a shape proxy are refused — 46 `InvalidParam passed to GetItem(id)` in one run | field round | **Adopted as architecture.** Tags are written into `ppt/tags/tagN.xml` before the insert, so nothing is asked (`src/core/pptx/tags.ts`). |
| `insertSlidesFromBase64` without `targetSlideId` inserts at the FRONT — 37 slides ahead of a title slide | field round | **Guarded.** `insertDeck` reads `lastSlideId()` first (`src/office/powerpoint.ts`). |
| A queued call that raises nothing has not necessarily happened | field rounds | **Adopted.** Every write is verified by a deck delta, never by the absence of an error. |
| A stall is death, not slowness: no abandoned call ever answered late | 17 abandoned calls over 9 rounds | **Adapted, and it points the other way here.** Our probe's third sheet timed out on an insert whose delta showed both slides had landed, so budgets differ per call and the DELTA decides. See `src/host/timeout.ts`. |
| Collection loads over ~50 items answer short (office-js#4272); PowerChart pages every collection read at 20 | `ID_PAGE` in its renderer | **Adopted.** `ID_PAGE = 20` in `src/office/powerpoint.ts`, same number for the same reason. Asked directly by the `deckRead` probe question. |
| A `SlideRange` id lacks the deck's `#suffix` (office-js#2474) | its selection code | **Adopted.** `deckIdForSelectedSlide` matches by prefix and refuses two matches (`src/host/capability.ts`). |
| `setSelectedShapes` wedges the web host's selection subsystem (office-js#3083, #3698) | its selection ladder | **Avoided entirely.** This add-in never calls it. `getSelectedSlides` is read-only and measured safe. |
| Setting shape text through Office.js re-authors it (office-js#5858); a shape-by-shape run took 680 seconds and shipped duplicate slides | its own architecture note | **Adopted as architecture.** The whole package-merge design is the answer to this. |
| A contract gate read "never asked" as an answer | its `no-scratch-slide` handling | **Guarded before we could repeat it.** `tagVerdict` returns `unknown` with a detail saying the read fell on a slide the probe did not write (`src/host/verdicts.ts`). |
| `import.meta.url.endsWith(...)` never splits a backslashed path — three tool CLIs silently exited 0 on Windows for months | its `is-main` fix | **Adopted.** `scripts/is-main.mjs` compares file URLs. |
| A manifest below `<Version>1.0` is rejected by Office; four manifests shipped `0.1.0` for the life of that repo | its manifest job | **Guarded offline.** `scripts/manifest-rules.mjs` fails below 1.0; version is `1.0.0.0`, independent of the npm package. |
| Every gate reads the working tree; a user downloads the RELEASE, and the two diverged for twelve days | its v0.1.0 release | **Guarded.** `scripts/release-assets.mjs` checks the attached assets against the docs. |
| `npm audit`'s proposed remedy moved a runtime dependency back three major versions | its dependency log | **Adopted as a rule.** `docs/DEPENDENCY-ALERTS.md` step 3. |
| One answer sheet is evidence about the host *in that minute*; the same build answers differently minutes apart | its `UNSTABLE_ANSWERS` | **Adopted as doctrine.** `docs/PROBE.md` says to run the probe twice when an answer decides something expensive. |
| A trace line named for an outcome it is written before knowing is false on exactly the runs that matter | its `batch committed` → `batch issued` | **Adopted.** The run record writes `issued` before a call and `answered` after it (`src/host/timeout.ts`). |
| A value recorded only on failures cannot discriminate | its `idleMs`, `afterAnswering` | **Adopted.** `withTimeout` names and times every call, the ones that answered included. |
| Two time series in one artefact must share one clock origin | its probe stamping 7.9s off the trace | **Adopted.** One clock origin for the whole run, in `src/core/trace.ts`. |
| Duplicate `<p:cNvPr id>` within a slide triggers PowerPoint's repair dialog and is invisible to schema validation | its `verify-deck.mjs` | **No exposure today, and worth stating why.** We clone whole slide parts, so ids stay unique within a slide. It becomes exposure the moment anything edits a shape tree, and it is on the list for the package self-check. |
| `getImageAsBase64` on a freshly added slide has killed the tab five distinct ways | its rasterise rules | **No exposure.** Nothing here rasterises anything. |
| Two `slides.add()` calls in quick succession kill PowerPoint on the web | field round | **No exposure.** This add-in never calls `slides.add`; slides arrive through one `insertSlidesFromBase64`. |
| Drawing cost grows quadratically with the shapes already on a slide | its degradation experiment | **No exposure.** There is no per-shape draw loop; a merge is one insert. |
| Grouping, tag-settle and id-refusal recovery | most of its renderer | **No exposure.** No shape-level work here at all. |
| Waiting after `slides.add()` (office-js#2903) cost 18 of 19 probe answers in one round | tried and reverted there | **Rejected before trying.** `docs/BACKLOG.md` rejected list. |
| Bindings as a route around id refusals — the host rejects the batch carrying the binding | its probe, with a control arm | **Rejected before trying.** `docs/BACKLOG.md` rejected list. |
| A slide add whose sync never resolves though the slide lands (office-js#1650) | its bounded slide-adds | **Adopted as doctrine.** We never call `slides.add`, but `insertSlidesFromBase64` is the same shape and gets the same answer: the deck delta decides. |
| `addTextBox` deletes the SELECTED shape on the web (office-js#2775) | its `dropShapeSelection` | **No exposure to the call, but the class is ours.** The preview inserts when the user may have something selected, so `insertWhileSelectedProbe` asks rather than assuming. |
| The web uppercases tag KEYS internally and needs the uppercased spelling to read them back (office-js#6079) | its tag writer | **Relevant, and already safe by luck.** Every key we write is uppercase (`SSF_MERGE_RUN`, `SSF_MERGE_RECORD`, `SSF_MERGE_BLOCK`). A lowercase key would go into the package fine and be unreadable on the web. |
| `Slide.exportAsBase64` omits modern comments and `ppt/authors.xml` (office-js#6867) | its round evidence | **A finding for us that the sibling correctly marked no exposure. ANSWERED 2026-08-28: the presentation-level call drops them too, and chasing it found a real defect in `cloneSlide` — see below.** |
| Shape tags are lost on cut/paste on the web (office-js#3784) | its triage | **No exposure to the reported call, and the caveat it produced was wrong about why.** The sibling keeps its config in a SHAPE tag; every tag we write is on the SLIDE, in `ppt/tags/tagN.xml` related from `<p:cSld><p:custDataLst>`, so the loss this issue reports is not the mechanism. What is true, and stays in `docs/MANUAL.md`, is that a merged slide moved into another deck is beyond undo — because the offer is scoped to the presentation the merge ran in and sweeps by position, not because a tag went missing. Whether a slide's own tag part survives cut/paste on the web is unmeasured, and nothing turns on it. |
| Inserted content may appear in the slide PREVIEW but not the main view (office-js#6498) | its visibility gate | **Relevant as a support answer.** A user reporting missing merged slides may be seeing this, and the deck delta will say they landed. Nothing here can read the canvas to tell them apart. |
| `PowerPoint.run` batching fails to load properties reliably after `sync()` (office-js#6363) | its central failure | **Highly relevant.** `deckSlideIds` batches `load("id")` across twenty `getItemAt` handles and reads them after one sync — precisely this shape. Asked by our `deckRead` probe's `empty` arm. |
| `getcount-populates-same-sync` — the count is right while the list is empty | its `FAKE_BASELINE` | **Relevant.** Why the paging loop trusts the scalar `getCount()` and never a collection load. |
| `getitemat-past-end` — what the host does past the end of the collection | its `FAKE_BASELINE` | **Relevant.** Bounds both `deckSlideIds` (paging by index) and `undoInsert` (deleting by index). |
| `which-end-a-short-read-drops` | its `FAKE_BASELINE`, then its `RENAMED_ANSWERS` | **Relevant — and the sibling has RETRACTED its answer, which found the same defect in ours.** See below. |
| `how-many-collection-reads-a-context-survives` | its `PENDING_QUESTIONS` | **Relevant.** `deckSlideIds` takes one `PowerPoint.run` per page deliberately, so no context accumulates reads. Recorded so the reason survives a refactor. |
| `delete-then-lookup` — whether a deleted slide still resolves | its `FAKE_BASELINE` | **Relevant as doctrine.** Exactly what made by-id clean-up unsafe. Undo deletes by position, highest index first, and re-counts rather than believing the call. |
| `scratch-slides-returned` — whether a probe gets its slides back | its positional sweep | **Adopted.** Our probe's sweep is positional and triple-clamped, each clamp proven load-bearing in `test/undo.test.ts`. |
| PowerPoint on the WEB forces a full presentation save on every `context.sync()`, read-only syncs included (office-js#6329) | its `syncsSoFar` | **Relevant, and ours by call shape.** `deckSlideIds` costs `1 + ceil(slides / 20)` read-only syncs — eleven on a 200-slide deck — on the merge path. Nothing to change: the paging adopted for office-js#4272 already gives the fewest syncs this read can take. **Status is contested** (marked fixed 2026-08-10, rebutted with video the same hour), so it must not be built on either way; what would settle it here is a measurement, not a reading. |
| A manifest cannot be narrowed to some platforms, and Partner Center derives the certified list from it (office-js#6658) | its `KNOWN_ISSUES`, behind its manifest floor | **Relevant to certification, nothing to change.** `<Host Name="Presentation" />` is web, Windows, Mac and iPad as one unit, and our manifest declares no `<Requirements>` (the floor is checked at runtime by `checkFloor`), so nothing narrows what a reviewer may test on. That is why `docs/PUBLISHING.md` closes touch-only, Gecko and WebKit as items rather than excluding them. The reporter's attempt to narrow the block produced `No Supported Office Products`. |
| `getItemOrNullObject` THROWS for a missing custom XML part instead of answering null (office-js#6948) | its deck-style read | **No exposure to the call, and the class is already contained.** `runTagsAt` reads `slide.tags.getItemOrNullObject(TAG_RUN)`, and only a tag that IS there has been measured on this host. A throw on a missing key lands in its try/catch as "no evidence", which `provenSweep` treats as it did before tags existed: the size-clamped plan on a first press, nothing on a repeat press (`requireProof`). Keep the catch. |
| `getSelectedShapes()` can answer EMPTY while a shape is selected (office-js#4222) | its "edit the chart the user selected" | **Relevant to the probe only.** The add-in reads `getSelectedSlides`, a different call. `insertWhileSelectedProbe` reads shapes, and a false empty already grades as NOT ASKED rather than a pass. The sentence was wrong, though: it said nothing WAS selected. It now says the host REPORTED nothing and names this issue, so a tester who did click a shape knows why the sheet disagrees. |
| `rotation-keeps-the-unrotated-box` and `named-preset-resolves` | its `KNOWN_DIVERGENCES` and committed sheet | **No exposure.** Both are about shapes added and read back through the API — geometry and preset names. A merge copies slide parts wholesale and never asks the API about a shape. Worth keeping the first one's evidence in view: the host would not answer at all for a just-added shape in 31 of 36 passes, which is the wall this engine is built to stay behind. |
| `context.sync()` never settles after `exportAsBase64Presentation()` on decks of about 4MB and up, on the web (office-js#7015) | its `KNOWN_ISSUES`, marked no exposure there because it never makes the call | **Relevant — it is our template read, and it now has a fallback.** Every 1.10 host reads the block through that call. When the export batch runs out of `BUDGET.file`, `afterExportFailed` moves the read to the file route (`getFileAsync`, whole deck, `templateOffset` placing the block) — on a TIMEOUT only, because anything that raised is an answer and a second route would hide it. `RouteMemory` keeps that route for the rest of the pane's life, so the wait is paid once, not once per read, and the run record's `deckSource` names the route the run actually takes. Built on the issue's report, not a measurement (2026-12-15): whether the 4MB is the deck or the export, and whether the web serves `getFileAsync` while an abandoned batch is outstanding, are both unmeasured. A probe arm on a deck over 4MB is what would settle them. Thread unread. |
| `insertSlidesFromBase64` does not preserve the source theme or fonts from an add-in (office-js#6891) | its `KNOWN_ISSUES` | **Relevant, harmless by construction.** Merged runs keep the template's theme fonts, but both template routes read the user's own presentation, so source and destination theme are the same theme. Reopen if a merge ever writes into a presentation other than the one its template came from. |
| Read-only syncs trigger autosave on the web (office-js#6740) | its `KNOWN_ISSUES` | **Relevant — a duplicate of office-js#6329.** Same mechanism, same exposure, nothing separate to do. |
| `getItemOrNullObject` slower on Mac than Windows (office-js#6414) | its `KNOWN_ISSUES` | **Relevant, contained.** `runTagsAt` makes this call once per slide of the undo range; a slow answer lands in its timeout and catch, and `provenSweep` falls back to position. No Mac has answered a probe sheet, so this is unmeasured, not ruled out. |
| One sync that changes several slides redraws only the last, on the web (office-js#7049) | its `KNOWN_ISSUES` | **Relevant as a support answer, like office-js#6498.** A merge inserts every slide in one call and undo deletes its range in one sync. Neither reads the canvas — the delta and a re-count decide — so a stale view after either means the deck is right and the view is behind. |
| `setSelectedShapes` hangs moving the selection, and `setSelectedSlides` leaves its sync pending, on the web (office-js#7098, #7111) | its `KNOWN_ISSUES` (no exposure there for #7098, exposed and bounded for #7111) | **No exposure.** Nothing here moves a selection: the pane and the probe only read it (`getSelectedSlides`, the probe's `getSelectedShapes`), and neither setter is called anywhere. |
| `load-isnullobject-populates`, `load-id-populates-isnullobject`, `getitemornullobject-missing` — what an OrNull read answers | its `FAKE_BASELINE` | **Relevant, contained.** `runTagsAt` is the one caller, on slide tags. It names `isNullObject` in its load, and a wrong or thrown answer reads as no evidence, which `provenSweep` handles by position. |
| Tags of a date placeholder, tables through the API, `customXmlParts` missing unreferenced parts (office-js#6237, #6195, #6129, #6906, #7040) | its `KNOWN_ISSUES` | **No exposure.** We read only SLIDE tags, never a shape's; tables are merged in the package, never through the API; and we keep no custom XML part. |
| `group-members-report-geometry` — whether a group's members report their own geometry | its `FAKE_BASELINE` and `PENDING_QUESTIONS` | **No exposure.** Nothing here groups shapes or reads geometry through the API; a merge copies slide parts wholesale. The sibling's backlog (2026-12) reads its `threw` as an answer about the probe's route, not about the host, so it is not a finding about this add-in. |

### A retraction upstream that found the same defect here

**`which-end-a-short-read-drops` was answered for 87 rounds by a value that
meant "the question did not arise".**

The sibling's `RENAMED_ANSWERS` records the correction: `all` and `none` were
that probe's way of reporting that nothing was dropped, or that the collection
listed shapes which were not its own. Both ranked as named answers and locked
the row, and `all` matched the fake's `all` — so 87 rounds recorded *agreement*
about which end a short read drops, on a question neither side had put.

**Reading that retraction is what found ours, on 2026-09-11.** It is the mirror
image rather than the same slip. `prefixOk` was:

```js
out.prefixOk = loaded.every((id, i) => id === positional[i]);
```

`positional` is a SECOND read, taken by `getItemAt`, and it can come back short
for the very reason the arm exists — office-js#6363, on the other code path.
When it did, `positional[i]` was `undefined`, every comparison failed, `every`
returned `false`, and `deckReadVerdict` reported the worst of its three
sentences: *"NOT in deck order — indexOf on these ids returns the wrong slide
number, silently, so the merge would clone slides nobody chose."* A definite,
alarming claim about deck ordering, produced by a check that never ran.

`byPosition` — the count that separates the two — was already being recorded by
the probe and was read by **nothing**. `prefixOk` is now left `undefined` when
the positional read did not cover the ids being checked, the verdict has three
outcomes instead of two, and the did-not-arise case names itself and cites the
count.

Worth stating the limit this exposes: `sibling-watch` compares KEYS. It cannot
see a meaning change under a key we already hold, which is exactly what a
retraction is. This one was found by reading the table, not by the sweep
reporting it.

### The risk this sweep surfaced — ANSWERED, and it found a real defect

**`exportAsBase64Presentation` does drop parts. Answered 2026-08-28, on the
sixth sheet, and the entry below stayed marked "still open" until 2026-09-11.**

office-js#6867 reports that `Slide.exportAsBase64` omits modern comments and
`ppt/authors.xml`. PowerChart marked it no exposure and was right to: it calls
that API to get a PICTURE of a slide. We call the presentation-level export to
read the TEMPLATE WE THEN CLONE, so any part the export drops is a part every
merged slide is missing — silently, in a file that opens cleanly.

Different call in the same family, and nobody had tested the presentation-level
one. The probe asks it as `exportParts` (added 2026-08-27): it exports every
slide and diffs the part list against the same deck read through `getFileAsync`.
It needs a deck with comments in it, and `exportPartsVerdict` says NOT ASKED on
one that has none rather than reading the absence as a clean bill — which is why
three sheets in a row could not answer it.

**The sixth sheet carried four comments. Four comment parts and
`ppt/authors.xml` went in and NONE came out**, so office-js#6867 reaches the
presentation-level call as well. See `docs/host-answers/2026-08-28T05-30-11-703Z.json`.

**The drop is harmless. What it exposed was not.** The two template routes
disagreed: the subset route produced comment-free clones because the host had
already dropped them, while the file route — every host below 1.10 — copies the
slide's relationships wholesale, so **every clone got a relationship to the
TEMPLATE's comment part.** Measured on real bytes before anything changed: three
slides, one shared `modernComment_101_AEAB9DA1.xml`. A reviewer's "check this
with Legal" would have appeared on all 240 merged slides as one thread.

Copying the part per clone would have been worse — the same note 240 times, on
purpose. A comment is an annotation about the template, not content the template
produces, which is the answer the 1.10 host had already made for us and what
makes the two routes agree. `cloneSlide` drops comment relationships in both
spellings, the classic `commentN.xml` and the modern
`modernComment_<id>_<hash>.xml` PowerPoint on the web writes under a Microsoft
namespace, and `removeSlide` takes a comment part away with its slide as it
already did for notes. The user's own comments are untouched: this drops a
COPY's inherited reference, never the template's own.

**Why this heading was wrong for a fortnight, which is the lesson worth keeping.**
The answer landed in `CHANGELOG.md`, in `docs/PROBE.md` and in the code on
2026-08-28. This file was the only place that still said "still open until a
round answers it", and on 2026-09-11 it was read back as a live risk and
reported as outstanding — a stale doc is not inert, it is an instrument that
keeps printing its old conclusion. **An
answered question has to be closed everywhere it was asked.**

### What reading it found in OUR code

The archaeology was aimed at instruments and turned up a product defect. **On
every host below PowerPointApi 1.10 the merge would have inserted the user's
entire presentation a second time** — the `file` route returns the whole deck
and only the template block was being removed from it. Fixed, with both routes
now held by `test/office-merge.test.ts`.

Worth recording as a transfer even though no PowerChart finding names it,
because the rule that caught it is one of theirs: **measure the artefact you
hand over, not your intent.** The count sent to the host was `result.slides.length`
— what the plan believed it built — where the package's own `sldIdLst` was the
only honest answer, and on that route the two disagreed by the size of the
user's deck.

## What we learned that PowerChart has not

PowerChart is read-only by the owner's instruction, so findings that run the
other way wait here. These are ours, from this project's answer sheets and its
own design work.

- **A malformed fixture answers `InvalidArgument`, not "the scheme is wrong".**
  Our first sheet reported that the metadata scheme needed rethinking, on the
  strength of a read that had landed on the user's own title slide because the
  insert in front of it threw. The fix was two control arms, not reasoning. The
  general form — *an arm that proves the question was asked* — is a probe
  design rule PowerChart's sheets would also benefit from.
- **On the insert path the DELTA points the opposite way to "a stall is
  death".** An insert that timed out at thirty seconds had landed both slides.
  Reading the raise as decisive produced three false statements in one run.
- **The package-insert surface is almost unmeasured.** `getFileAsync` slicing on
  a large deck, `exportAsBase64Presentation`'s ceiling, and what
  `insertSlidesFromBase64` does with a 400-slide package are questions
  PowerChart has never had to ask.

## Keeping this file honest

It is subject to its own rule. The 44-citation count and the 174-round figure
above are dated because they are counters, and they will be stale rather than
wrong. Re-count before quoting either.

**The sweep runs weekly** (`.github/workflows/sibling-watch.yml`, Mondays, an
hour after PowerChart's own office-js sweep so a finding it triages that morning
is in its tables before this looks). `scripts/sibling-watch.mjs` reads the
curated tables above and reports anything with no row in its `TRIAGED` map —
one issue, reopened and updated, never one per sweep. Run it yourself with
`npm run sibling-watch`.

Raw file reads only, never the GitHub API: both repositories are public, so it
needs no token and runs in CI and in an agent session alike. It never imports
the sibling's code — a weekly job that executes a file fetched over the network
is a supply chain, not a sweep.

Three exit codes, and the third is the one that matters: 0 when everything has a
row, 3 when something does not, and anything else when the sweep itself broke. A
table renamed upstream throws by name rather than matching nothing, because
"nothing new, every Monday, forever" is indistinguishable from a quiet week and
is exactly the failure this file exists to prevent.

**`TRIAGED` is the source of truth and this prose is downstream of it.** Every
reason opens with a verdict from a closed vocabulary — `NO EXPOSURE`, `ADOPTED`,
`RELEVANT` — and `test/sibling.test.ts` fails when a finding we ACTED on has no
line here. It found thirteen missing rows the first time it ran, against a
ledger written the same morning.
