/**
 * The merge run: the seam where the pane, the host layer and the engine meet.
 *
 * It orchestrates and decides nothing. Reading the template, inserting and
 * undoing are `powerpoint.ts`; which slides the block is and whether the run may
 * proceed is `prepareBlock`; what the plan is and what it produces is the
 * engine. Every one of those is checked in the suite; this file is the wiring
 * between them and is deliberately small enough to read in one go.
 *
 * The shape it follows is the one the answer sheets earned:
 *
 * 1. count the deck FIRST, because undo is positional and the count taken
 *    before anything was added is the floor that keeps a sweep off the user's
 *    own slides;
 * 2. read the template's bytes;
 * 3. do the whole merge in the package, where nothing can be refused;
 * 4. hand PowerPoint one deck, in one call, anchored after the last slide;
 * 5. read the DELTA to find out what happened, never the absence of an error.
 */
import { runPlan } from "../core/merge/run.js";
import { buildPlan, slidesByRecord } from "../core/merge/plan.js";
import { prepareBlock } from "../core/merge/prepare.js";
import { keepOnly } from "../core/merge/links.js";
import { Pkg } from "../core/pptx/pkg.js";
import type { ImageOutcome } from "../core/merge/images.js";
import type { NumberOutcome } from "../core/merge/numbers.js";
import type { RecordSet } from "../core/data/recordset.js";
import type { EmptyPolicy } from "../core/merge/resolve.js";
import { insertDeck, readTemplate, slideCount, undoInsert, type UndoOutcome } from "./powerpoint.js";
import { readable } from "../host/errors.js";
import { tornInsert } from "../host/verdicts.js";
import { trace } from "../core/trace.js";
import { slideRange } from "../core/phrase.js";

export interface MergeRequest {
  /** The template block, in the numbering the thumbnail rail shows. */
  from: number;
  to: number;
  records: RecordSet;
  conditions?: Record<number, string>;
  onEmpty?: EmptyPolicy;
  runId?: string;
  /**
   * The picture files behind any image fields, by file name.
   *
   * Read in the pane from the user's own picker and passed straight through.
   * Absent is not an error: a template with a picture frame and no files
   * supplied keeps its placeholders, which is the rule an unmatched text field
   * already follows.
   */
  images?: Map<string, Uint8Array>;
}

export interface MergeOutcome {
  ok: boolean;
  /** What to show the user, as it stands. */
  detail: string;
  /** Slides added, measured from the deck rather than assumed. */
  added: number;
  /**
   * Whether the deck's change is one this run can account for.
   *
   * False when MORE slides arrived than the package held, or the deck shrank —
   * a co-author or AutoSave landing a slide across the insert. The slides are
   * there and some of them are ours, but nothing here can say which, so the
   * offer to take them back must not be made: `sweepPlan` refuses that shape
   * deliberately, and an offer its own sweep will decline is a dead end with a
   * slide-deleting button on it.
   */
  accountable: boolean;
  /** The deck's size before the insert — what an undo is clamped against. */
  deckAtStart: number;
  /**
   * The deck's size when the insert actually went out.
   *
   * The same as `deckAtStart` on every ordinary run — the whole path between
   * the two reads is package work with no Office write in it — and different in
   * exactly the case `accountable` is false for. It is the anchor the pane's
   * sentence names, because `deckAtStart` names the wrong slide there.
   *
   * Optional because the early refusals — no template, an empty block, a
   * package the engine would not build — never reached an insert, and there is
   * no such moment to name. `describeMerge` falls back to `deckAtStart`.
   */
  landedAfter?: number;
  /**
   * Whether this outcome is one the pane has already swept once.
   *
   * Set by ANY press that returned, whatever it achieved. It is the one thing
   * `undoMerge` needs in order to refuse the pre-tags fall-through on a repeat
   * press — see `provenSweep`.
   *
   * "Whatever it achieved" is load-bearing and was learned the hard way. It was
   * set only where a press removed something, so a press that removed NOTHING
   * left the next one looking like a first: no proof required, the whole
   * positional window taken, and a slide the user made in between deleted. A
   * press having happened is what the flag means, and a press that moved
   * nothing is still a press — the deck has had time to change either way.
   */
  pressed?: boolean;
  /**
   * How many presses in a row have proved nothing.
   *
   * A press that removes nothing and disowns everything may still be worth
   * repeating — a host that failed one tag read, or accepted a delete and
   * performed none, both answer that way and both can succeed next time. A host
   * STUCK in that mode never will, and the offer then stands over slides no
   * press can take. Counting the fruitless ones bounds the difference: two, and
   * the pane stops offering. Reset by any press that removes something.
   */
  fruitless?: number;

  runId: string;
  /** Placeholders found in the block, for the pane to report on. */
  fields: string[];
  /** Of those, the ones written as a picture. */
  imageFields: string[];
  /** The fields on each slide of the block, in order. See `BlockReport`. */
  slideFields: string[][];
  /** Conditions naming a column the data does not have. */
  unknownConditions: string[];
  /**
   * How many PLACEHOLDERS the merge actually filled, in the text passes.
   *
   * `runPlan` has always returned this, with a docstring saying "a zero here on
   * a real template means the fields never matched", and this file threw it
   * away. So a merge over a template whose placeholders are spelled differently
   * — the single likeliest way a first real run goes wrong — inserted every
   * slide, changed nothing on any of them, and reported unqualified success.
   *
   * The deck delta says how much the deck GREW. This says whether the merge
   * did anything, and they are not the same question.
   */
  paragraphsMerged?: number;
  /** Charts whose embedded workbook the merge could not open. See `describeMerge`. */
  workbooksUnreadable?: number;
  /**
   * Placeholders filled inside the workbooks behind charts.
   *
   * Its own field because no other counter can see them: a chart label written
   * as `{{Name}}` lives in the workbook's shared strings, fills there, and
   * appears in neither `paragraphsMerged` nor `chartValues`. The pane read that
   * silence as "nothing matched" and told the author to check their spelling on
   * a merge that had just filled every placeholder in the deck.
   */
  workbookText?: number;
  /** Links to slides that are not in the package, which `keepOnly` took off. */
  linksDropped?: number;
  /**
   * What became of the PICTURES.
   *
   * `runPlan` has always returned this, and every field on `ImageOutcome`
   * carries a comment saying it is named rather than left silent — "a
   * stretched photo reads as a broken image, not as a fact about the
   * template", "the second field was dropped in silence". Named to nobody:
   * this file threw the whole object away, so the only readers were tests.
   *
   * Exactly what `paragraphsMerged` was written for, one half of the merge
   * over. A run that adds 720 slides and places no picture at all arrives
   * looking like a success — and the pane's own pre-merge tally cannot catch
   * it, because that matches file NAMES and never reads a byte.
   */
  pictures?: ImageOutcome;
  /**
   * What became of the chart VALUES.
   *
   * The same shape as `pictures`, and the sharpest of the three, because a
   * chart that kept the template's numbers under the merged labels is wrong
   * and looks right. `mergeChartNumbers` writes nothing when a cell's
   * placeholder does not resolve to a number — deliberately, since guessing
   * zero would draw a chart the data never said — and counted the refusals for
   * a reader that did not exist.
   */
  chartValues?: NumberOutcome;
  /**
   * Rows dropped whole, so "8 rows" and "6 slides" reconcile.
   *
   * By `onEmpty: "skip"` and nothing else — `buildPlan` fills this only there,
   * when a field on one of the record's slides has no value. A CONDITION
   * leaves out a slide, and that is `skippedSlides` below.
   */
  skippedRecords?: number;
  /** Individual slides skipped by a condition. */
  skippedSlides?: number;
  /**
   * Rows whose every slide landed.
   *
   * On BOTH outcomes, not only the partial one. A first version carried these
   * on the failure path alone, which is the defect this project has recorded
   * four times over: a value present only when something went wrong cannot be
   * compared against anything and is not yet a measurement.
   *
   * The SENTENCE still says nothing about rows on a whole insert — "240 of 240
   * rows" is noise beside "720 slides added" — but the numbers are there for
   * the run log and for anything that reports later.
   */
  rowsComplete?: number;
  /** Rows that got some slides but not all — the ones that LOOK finished. */
  rowsTorn?: number;
  /** Rows that got nothing at all. */
  rowsAbsent?: number;
}

/** A run id that does not need a clock, so the engine stays deterministic. */
function newRunId(deckAtStart: number, rows: number): string {
  return `r${deckAtStart}-${rows}-${Math.random().toString(36).slice(2, 8)}`;
}

export interface BlockReport {
  ok: boolean;
  /** What to show the user, as it stands. */
  detail: string;
  /** Placeholders found in the block, in the order they appear. */
  fields: string[];
  /** Of those, the ones written as a picture. The pane's picker needs these. */
  imageFields: string[];
  /**
   * Picture fields written where no picture can be placed.
   *
   * `placeImages` fills a SHAPE on a slide. A `{{Photo|image}}` on a notes page,
   * in a chart's text or inside SmartArt is filled by nothing and printed
   * verbatim — so the raw placeholder reaches presenter view and every handout,
   * and if it is the block's only picture field the pane never offers the file
   * picker at all. Reported so the user hears it before the merge rather than
   * finding it on a printout.
   */
  imageFieldsOffSlide?: string[];
  /**
   * The fields on each slide of the block, in order.
   *
   * The pane needs the per-slide breakdown, not just the flat set, to answer
   * "will this row be skipped" the way `buildPlan` answers it. See
   * `Prepared.slideFields`.
   */
  slideFields: string[][];
}

/**
 * What a template block holds, without merging anything.
 *
 * The same read and the same preparation `runMerge` does, stopping before the
 * plan. It exists because the pane's fields step is otherwise a guess: the
 * placeholders are in the slides' XML and nothing but reading them says what
 * they are, so a pane that listed nothing would be telling the user their
 * template has no fields when it has six.
 *
 * It costs one template read per press of "Use slides N to M", not one per
 * keystroke — which is why the pane commits the block on the button rather
 * than as the boxes are typed in.
 */
export async function inspectBlock(req: { from: number; to: number }): Promise<BlockReport> {
  // The WHOLE read, not just `readTemplate`. The first version wrapped that one
  // call and awaited `Pkg.open` and `prepareBlock` outside — and both raise: a
  // host that answers the export with bytes JSZip cannot open, or a package
  // with no `ppt/presentation.xml`, which `Pkg.doc` throws for by name. Past
  // the catch those rejections reached `void useBlock()` in the pane with no
  // handler, leaving it saying "Reading the slides…" for the rest of the
  // session with the real error in a console the user cannot open.
  try {
    const template = await readTemplate({ from: req.from, to: req.to });
    const pkg = await Pkg.open(template.base64);
    const prepared = await prepareBlock(
      pkg,
      {
        from: req.from,
        to: req.to,
        offsetInPackage: template.offset,
        // Inspection ANSWERS for a block with nothing on it; the merge still
        // refuses one. The pane picks the slides before the fields are typed —
        // the names to type are the data's own column headers — so a template
        // read that refused an empty block left the user at step 1 being told
        // to type names nobody had yet. See `allowEmpty`.
        allowEmpty: true,
      },
      "inspect",
    );
    if (!prepared.ok) return { ok: false, detail: prepared.why, fields: [], imageFields: [], slideFields: [] };
    return {
      ok: true,
      detail: `${prepared.fields.length} placeholder${prepared.fields.length === 1 ? "" : "s"} in ${slideRange(req.from, req.to)}.`,
      fields: prepared.fields,
      imageFields: prepared.imageFields,
      imageFieldsOffSlide: prepared.imageFieldsOffSlide,
      slideFields: prepared.slideFields,
    };
  } catch (e) {
    // `readTemplate` throws its refusals — `blockIds` produced the sentence and
    // it is already the one to show. A raise here is the host declining to
    // name or export the slides, or a package that came back unreadable, and
    // both are things the user can act on.
    return { ok: false, detail: readable(e), fields: [], imageFields: [], slideFields: [] };
  }
}

export async function runMerge(req: MergeRequest): Promise<MergeOutcome> {
  // Before anything is added. Undo is positional and clamped against this
  // number, so it is taken first and carried through even on the failure
  // paths — a caller that cannot say what the deck was cannot safely take
  // anything back.
  const deckAtStart = await slideCount();
  const runId = req.runId ?? newRunId(deckAtStart, req.records.rows.length);
  // `accountable: true` — nothing was inserted, so there is nothing about the
  // deck this run cannot account for. The field means "the change is one this
  // run can explain", not "the run succeeded".
  const nothing = {
    added: 0,
    accountable: true,
    deckAtStart,
    runId,
    fields: [],
    imageFields: [],
    slideFields: [],
    unknownConditions: [],
  };

  if (req.records.rows.length === 0) {
    return { ok: false, detail: "There are no rows to merge.", ...nothing };
  }

  // Read and prepare inside a catch, the same way `inspectBlock` does. These
  // were awaited bare, so `readTemplate`'s refusal — a throw this file's own
  // `blockIds` change introduced — escaped `runMerge` entirely and reached the
  // pane's `void merge()` with nothing to catch it. A refusal is an OUTCOME
  // here, like every other one: the caller gets `ok: false` and a sentence, and
  // `deckAtStart` survives so an undo still has its clamps.
  let prepared: Awaited<ReturnType<typeof prepareBlock>>;
  let pkg: Pkg;
  try {
    const template = await readTemplate({ from: req.from, to: req.to });
    pkg = await Pkg.open(template.base64);
    prepared = await prepareBlock(
      pkg,
      {
        from: req.from,
        to: req.to,
        offsetInPackage: template.offset,
        ...(req.conditions ? { conditions: req.conditions } : {}),
      },
      runId,
    );
  } catch (e) {
    return { ok: false, detail: readable(e), ...nothing };
  }
  if (!prepared.ok) return { ok: false, detail: prepared.why, ...nothing };

  const plan = buildPlan(prepared.block, req.records, { runId, ...(req.onEmpty ? { onEmpty: req.onEmpty } : {}) });
  if (plan.steps.length === 0) {
    return {
      ok: false,
      detail: "Every row was skipped, so there is nothing to add.",
      ...nothing,
      fields: prepared.fields,
      imageFields: prepared.imageFields,
      slideFields: prepared.slideFields,
      unknownConditions: plan.unknownConditions,
      skippedRecords: plan.skippedRecords.length,
      skippedSlides: plan.skippedSlides.length,
    };
  }

  const result = await runPlan(pkg, plan, req.records, {
    ...(req.onEmpty ? { onEmpty: req.onEmpty } : {}),
    ...(req.images ? { images: req.images } : {}),
  });

  // Everything that is not a merged slide comes out, and the set is computed
  // from the PACKAGE rather than from the block.
  //
  // Removing `prepared.block.slides` was enough on the `subset` route, where
  // `exportAsBase64Presentation` hands back a package holding only the template
  // block — take the block out and the clones are all that is left. On the
  // `file` route it was not: `getFileAsync` hands back the USER'S ENTIRE
  // PRESENTATION, so the package went to the host as their whole deck, minus
  // the template block, plus the clones. Three rows merged into a forty-slide
  // deck would have inserted forty-six slides, a second copy of everything they
  // had. That route is every host below PowerPointApi 1.10 and this add-in's
  // floor is 1.2, so it is supported and was never exercised.
  //
  // Keeping the clones rather than removing the block makes the two routes one
  // case: on `subset` the difference is exactly the block, so nothing changed
  // there, and `test/office-merge.test.ts` holds both.
  const linksDropped = await keepOnly(pkg, result.slides);

  // What the package HOLDS, not what the plan believed it built. `insertVerdict`
  // grades the deck delta against this number, so taking it from anywhere but
  // the artefact makes the verdict a statement about the wrong thing — and on
  // the file route the two disagreed by the size of the user's deck.
  const sending = await pkg.slidePaths();
  const base64 = await pkg.toBase64();

  // MEASURE THE ARTEFACT BEFORE IT IS GONE.
  //
  // `insertSlidesFromBase64` is handed this string and nothing keeps it: the
  // package goes out of scope the moment the call returns, so when PowerPoint
  // answers `InvalidArgument` the file that caused it no longer exists
  // anywhere. Handing the bytes back is not available either — blob downloads
  // from a task pane do not work (office-js#1511) — so what survives has to be
  // measurements taken while the package is still here.
  //
  // Size especially. A 400-row merge is tens of megabytes of base64 held as a
  // JS string in a task-pane WebView, and it is the number most likely to
  // explain an insert that died inside `BUDGET.insert`. Nothing recorded it.
  //
  // On BOTH populations, not only when the insert fails: a byte count with no
  // successful run to compare it against cannot say whether this one was
  // unusual.
  trace("merge", "handing the package over", {
    slides: sending.length,
    parts: pkg.partNames().length,
    bytes: base64.length,
    rows: req.records.rows.length,
    block: `${req.from}-${req.to}`,
  });

  const insert = await insertDeck(base64, sending.length);
  // The delta, but never more than the package HELD.
  //
  // Measuring from the deck is right, and deliberately so: when the host lands
  // fewer slides than it was given, the deck knows and the plan does not. It is
  // wrong in the other direction. `sweepPlan` refuses to sweep when the deck
  // grew by more than the run added — that is the clamp keeping an undo off a
  // stranger's slides — and an uncapped `added` absorbs the excess, so `grew`
  // and `added` are equal by construction and the clamp can never fire.
  //
  // Six slides arriving across an insert of three would have authorised
  // deleting six. Capped, the same case leaves `grew > added` true at undo time
  // and the sweep refuses, which is the answer that rule was written to give.
  const added = Math.max(0, Math.min(insert.landed, sending.length));

  /**
   * Why this run cannot say which of the deck's new slides are its own, or
   * undefined when it can.
   *
   * From the DELTAS, not from the verdict string. It read
   * `insert.verdict !== "unknown"`, and `insertVerdict` only grades `unknown`
   * when the call did not raise — so an insert that timed out AND over-grew,
   * which is the case its own docstring describes ("a call can raise and still
   * have done the work"), came back `threw` and was treated as accountable.
   * Both halves of the defect this was written for survived on that branch: the
   * undo card offered over slides the sweep would decline, and the sentence
   * that says a merge landed partly and completely at once.
   *
   * The FIRST term is about the window before the insert, and it was the one
   * missing. `deckAtStart` is measured when the run is planned; `insert.before`
   * when the call goes out, and the package is built in between. A slide
   * arriving in that window leaves `landed` exactly equal to what was sent —
   * every later term says accountable — while the indices an undo would sweep
   * have moved onto somebody else's slide. `sweepPlan` then declines, which is
   * correct and arrives too late: the outcome has already offered the card.
   */
  const unaccounted =
    insert.before !== deckAtStart
      ? `the deck was ${deckAtStart} slide(s) when this run was planned and ${insert.before} when it inserted, so this run cannot say which of them are its own`
      : insert.landed > sending.length
        ? `the deck grew by ${insert.landed} while the package held ${sending.length} slide(s), so this run cannot say which of them are its own`
        : insert.landed < 0
          ? `the deck SHRANK by ${-insert.landed} slide(s) across an insert of ${sending.length}, so something else changed it`
          : undefined;

  // How many slides each ROW produced, in plan order — the unit a torn insert
  // has to be read in.
  const rows = tornInsert(slidesByRecord(plan.steps), added);

  /**
   * What the run PRODUCED, shared by the two outcomes below.
   *
   * They differ in exactly two fields — `ok` and the sentence — and carried
   * sixteen identical ones each, written out twice. The comments this replaces
   * are the argument for sharing them: `paragraphsMerged` and `pictures` each
   * had a paragraph explaining that they are carried "on the SUCCESS path
   * too", because a merge that adds every slide and fills nothing arrives
   * looking exactly like a success. Those are notes about an asymmetry
   * somebody had already had to go back and close, on a pair nothing kept in
   * step.
   *
   * A seventeenth field now lands on both paths or on neither. `nothing`
   * further up is the same technique for the early returns; this is the pair it
   * had never been applied to.
   */
  const landed = {
    added,
    accountable: unaccounted === undefined,
    deckAtStart,
    // The anchor and the reason, carried so the PANE can say them. The engine's
    // own `detail` is discarded on the success path — `main.ts` shows
    // `describeMerge(outcome)` there — so a sentence composed here and not
    // carried is a sentence nobody reads.
    landedAfter: insert.before,
    runId,
    fields: prepared.fields,
    imageFields: prepared.imageFields,
    slideFields: prepared.slideFields,
    unknownConditions: plan.unknownConditions,
    paragraphsMerged: result.paragraphsMerged,
    workbooksUnreadable: result.graphics.unreadable.length,
    workbookText: result.graphics.workbookText,
    linksDropped,
    pictures: result.images,
    chartValues: result.graphics.numbers,
    skippedRecords: plan.skippedRecords.length,
    skippedSlides: plan.skippedSlides.length,
    rowsComplete: rows.complete,
    rowsTorn: rows.torn,
    rowsAbsent: rows.absent,
  };

  if (insert.verdict !== "yes") {
    // The RECIPE, so the package can be rebuilt without another round.
    //
    // The engine is pure and package-only — `Pkg.open` → `prepareBlock` →
    // `buildPlan` → `runPlan` → `toBase64` reproduces the exact package in
    // Node with no PowerPoint anywhere. So the way to examine a package
    // PowerPoint rejected is not to keep its bytes (which cannot leave a task
    // pane anyway, office-js#1511) but to keep what MADE it. The template is
    // the user's own deck, which they still have.
    //
    // STRUCTURE ONLY, and that is a rule rather than an oversight. A mail
    // merge's rows are the user's confidential data — names, salaries,
    // customer lists — and this record is written to be copied out of the pane
    // and pasted into an issue. Column names and types describe the shape well
    // enough to rebuild a package of the right structure; the values do not
    // change the parts, the relationships or the content types, which is where
    // a rejected package goes wrong.
    trace("merge", "the host refused the package", {
      verdict: insert.verdict,
      block: `${req.from}-${req.to}`,
      rowsPasted: req.records.rows.length,
      columns: req.records.columns.map((c) => `${c.name}:${c.type}`),
      conditions: Object.keys(req.conditions ?? {}).length,
      slides: sending.length,
      landed: added,
      rowsLanded: `${rows.complete} whole, ${rows.torn} torn, ${rows.absent} absent`,
      bytes: base64.length,
      runId,
    });
    return {
      ok: false,
      // In ROWS. `insert.detail` grades slides — "719 of 720 slides landed" is
      // true and tells the user nothing they can act on, because every row
      // after the torn one still looks correct.
      // On the VERDICT, not on whether anything landed. `unknown` means the
      // deck changed in a way this run cannot account for — more slides than
      // the package held, or fewer than it started with — and it took the torn
      // branch, which produced a sentence that cannot be true: "PowerPoint took
      // only part of the merge: all 3 row(s) landed complete." It then told the
      // user to take the slides back, and the undo refuses exactly this shape,
      // so the advice was a dead end.
      //
      // The verdict's own sentence was written for this reading and names the
      // condition; passing it through is all that was needed.
      detail:
        unaccounted !== undefined
          ? `The deck changed in a way this run cannot account for: ${unaccounted}. Nothing has been taken back — check the deck before running the merge again.`
          : added > 0
            ? `PowerPoint took only part of the merge: ${rows.detail}. Take the slides back and run it again.`
            : `The merge was built but PowerPoint did not take it: ${insert.detail}`,
      ...landed,
    };
  }

  return {
    ok: true,
    // Anchored on `insert.before`, the deck's size when the call actually went
    // out, NOT on `deckAtStart`. The two are the same on every ordinary run and
    // differ in exactly the case below, where `deckAtStart` names the wrong
    // slide — "6 slides added after slide 12" when they landed after 13.
    //
    // And a deck that changed under the merge is said out loud on the SUCCESS
    // path too. The slides all landed, so this is not a failure; what is gone
    // is the way back, because the run can no longer say which of the deck's
    // new slides are its own. `accountable` already withholds the undo card —
    // it was withholding it silently, with a success sentence above the space
    // where the card used to be and nothing to explain it.
    detail:
      unaccounted !== undefined
        ? `${added} slide${added === 1 ? "" : "s"} added after slide ${insert.before}. ${insert.detail} ` +
          `The deck also changed while the merge was being built: ${unaccounted}. ` +
          `So there is no offer to take these slides back — check the deck before running it again.`
        : `${added} slide${added === 1 ? "" : "s"} added after slide ${insert.before}. ${insert.detail}`,
    ...landed,
  };
}

/**
 * Take back what a run added.
 *
 * Positional and clamped, from the count taken before the run started, which is
 * why `MergeOutcome` carries it. Never by id: a slide the run has just added
 * does not round-trip through `slides.getItem(id)` on this host, and a sibling
 * project's by-id clean-up once reported 45 successful deletes having removed
 * nothing.
 */
export async function undoMerge(outcome: MergeOutcome): Promise<UndoOutcome> {
  // The run id travels with the numbers, because position alone cannot tell
  // this run's slides from a slide the user has since made at the same index.
  // See `provenSweep`.
  //
  // And `pressed` says which press this is. A first one may fall back to the
  // size clamps when the host will not answer for tags — that is the answer
  // this add-in gave before tags existed, and a host below PowerPointApi 1.3
  // has none. A later one may not: the deck has provably changed shape since
  // the run, so the window can hold a slide the user made in between.
  return undoInsert(outcome.deckAtStart, outcome.added, outcome.runId, {
    requireProof: outcome.pressed === true,
  });
}
