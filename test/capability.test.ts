import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import {
  API_FLOOR,
  afterExportFailed,
  KNOWN_SETS,
  blockFromSelection,
  blockIds,
  canSelectSlides,
  checkFloor,
  chooseDeckSource,
  deckIdForSelectedSlide,
  environmentLine,
  templateOffset,
} from "../src/host/capability.js";
import { Timeout } from "../src/host/timeout.js";

/** A host that supports every version up to and including `top`. */
function upTo(top: string) {
  const rank = (v: string) => v.split(".").map(Number);
  return (v: string) => {
    const [a = 0, b = 0] = rank(v);
    const [x = 0, y = 0] = rank(top);
    return a < x || (a === x && b <= y);
  };
}

describe("the version floor", () => {
  it("is 1.2 — everything this add-in requires is 1.2", () => {
    // Read off the calls the add-in MAKES rather than picked: slides,
    // getCount, getItemAt, slide.id, slide.delete, insertSlidesFromBase64 and
    // load("items/id") are all 1.2, and getFileAsync is a Common API that
    // PowerPointApi does not gate.
    //
    // This said 1.4, then 1.3, and both were wrong the same way. 1.3 was
    // justified by `slide.tags` — and nothing here calls it: merge metadata
    // goes into the PACKAGE. Declaring a floor higher than the truth turns
    // away hosts that would have run the add-in, and does it by telling the
    // user their PowerPoint is too old when it is not.
    expect(API_FLOOR).toBe("1.2");
  });

  it("requires nothing for a call that is optional", () => {
    /**
     * The class of error, not the instance. `slide.tags` is the one that got
     * through — it justified a floor of 1.3 while nothing called it — and the
     * rule it broke is that the floor must be read off the calls the add-in
     * MUST make.
     *
     * `undoInsert` reads slide tags now, to ask a slide whether this run made
     * it before deleting it. That does not move the floor, because the answer
     * is not needed: without it the sweep falls back to position, which is what
     * it did before the call existed. What makes that true rather than hoped
     * for is the version gate in the same function, and this asserts it —
     * dropping the gate would make a 1.2 host raise on an undo, which is the
     * failure the floor exists to prevent, arriving from the other direction.
     */
    const office = readFileSync("src/office/powerpoint.ts", "utf8") + readFileSync("src/office/merge.ts", "utf8");
    for (const [call, gate] of [[/\.tags\b/, /hostSupports\("1\.3"\)/]] as const) {
      const uses = office.match(new RegExp(call, "g"))?.length ?? 0;
      if (uses === 0) continue;
      expect(office, `a call above the floor must be gated: ${String(call)}`).toMatch(gate);
    }
    // And the gate has to sit with the call rather than anywhere in the file.
    const tagReader = /async function runTagsAt[\s\S]*?\n}/.exec(office)?.[0] ?? "";
    expect(tagReader, "the gate is in the function that makes the call").toMatch(/hostSupports\("1\.3"\)/);
    expect(tagReader, "and the call it guards is there too").toMatch(/\.tags\b/);
  });

  it("passes a host that has it", () => {
    expect(checkFloor(upTo("1.2")).ok).toBe(true);
  });

  it("fails a host below it, and says what that costs", () => {
    const r = checkFloor(upTo("1.1"));
    expect(r.ok).toBe(false);
    // The message has to be usable by whoever reads it in the pane: a bare
    // "unsupported" sends them nowhere.
    expect(r.detail).toContain(API_FLOOR);
    expect(r.detail).toMatch(/insert|deck|read/i);
  });

  it("treats reading the selection as an EXTRA, not a requirement", () => {
    // getSelectedSlides is 1.5. A host at the floor runs the add-in and simply
    // does not get the shortcut — which is why it must not be in checkFloor.
    expect(canSelectSlides(upTo("1.2"))).toBe(false);
    expect(canSelectSlides(upTo("1.4"))).toBe(false);
    expect(canSelectSlides(upTo("1.5"))).toBe(true);
    expect(checkFloor(upTo("1.2")).ok, "still runs without it").toBe(true);
  });

  it("passes every host above the floor", () => {
    for (const top of ["1.3", "1.4", "1.5", "1.8", "1.10"]) {
      expect(checkFloor(upTo(top)).ok, `host up to ${top}`).toBe(true);
    }
  });
});

describe("where the template's bytes come from", () => {
  it("exports just the template slides when the host has 1.10", () => {
    expect(chooseDeckSource(upTo("1.10")).source).toBe("subset");
  });

  it("falls back to reading the whole file below 1.10", () => {
    for (const top of ["1.3", "1.8", "1.9"]) {
      expect(chooseDeckSource(upTo(top)).source, `host up to ${top}`).toBe("file");
    }
  });

  it("names the call it chose, because a route nobody can see is a route nobody can debug", () => {
    expect(chooseDeckSource(upTo("1.10")).detail).toContain("exportAsBase64Presentation");
    expect(chooseDeckSource(upTo("1.3")).detail).toContain("getFileAsync");
  });
});

describe("what to read when the subset export does not answer (office-js#7015)", () => {
  it("moves a HANG to the whole-file read, and says why", () => {
    const instead = afterExportFailed(new Timeout("exporting the template slides", 90000));
    expect(instead?.source).toBe("file");
    expect(instead?.detail).toContain("getFileAsync");
    expect(instead?.detail).toContain("90000ms");
    expect(instead?.detail).toContain("office-js#7015");
  });

  it("leaves every ANSWER alone — a raise is the host saying something, and a second route would hide it", () => {
    // The refusal `blockIds` produces is thrown as a plain Error from inside the
    // export batch. Rerouting it would read the whole deck and merge from
    // slides the user was just told could not be named.
    const refusals: unknown[] = [
      new Error("PowerPoint would not name every slide between 2 and 4."),
      new Error("InvalidArgument"),
      // Shaped like a Timeout and named like one, but not one: the decision is
      // by class, so a host error whose text happens to say "Timeout" stays an
      // answer.
      Object.assign(new Error("gave up waiting for: x (after 1ms)"), { name: "Timeout", ms: 1 }),
      "a string",
      undefined,
    ];
    for (const e of refusals) expect(afterExportFailed(e), String(e)).toBeUndefined();
  });

  it("remembers the hang as a route for the rest of the pane, so the next read does not wait again", () => {
    const instead = afterExportFailed(new Timeout("exporting the template slides", 90000));
    expect(instead?.remember).toEqual({ exportHungAfterMs: 90000 });
    const next = chooseDeckSource(upTo("1.10"), instead?.remember);
    expect(next.source).toBe("file");
    // A route from memory must say so, or the run record names a call the
    // host was never asked this time.
    expect(next.detail).toContain("earlier in this session");
    expect(next.detail).toContain("office-js#7015");
  });

  it("asks the export when nothing has hung, and an older host was never going to ask it", () => {
    expect(chooseDeckSource(upTo("1.10"), {}).source).toBe("subset");
    expect(chooseDeckSource(upTo("1.9"), { exportHungAfterMs: 1 }).detail).not.toContain("earlier in this session");
  });

  it("names the route a run will TAKE in the run record, not the one the version alone picks", () => {
    const line = environmentLine({ supports: upTo("1.10"), memory: { exportHungAfterMs: 90000 } });
    expect(line.deckSource).toBe("file");
    expect(environmentLine({ supports: upTo("1.10") }).deckSource).toBe("subset");
  });

  it("puts the block where the WHOLE deck has it, not at the front", () => {
    // The fallback reads the user's entire presentation, so the subset route's
    // offset of zero would clone the deck's first slides instead of the block.
    const instead = afterExportFailed(new Timeout("exporting the template slides", 1));
    expect(instead && templateOffset(instead.source, 6)).toBe(6);
  });
});

describe("where the template block starts in the package that came back", () => {
  it("is zero for a subset export, which holds only the template", () => {
    expect(templateOffset("subset", 17)).toBe(0);
  });

  it("is the deck position for a whole-file read, which holds everything", () => {
    expect(templateOffset("file", 17)).toBe(17);
  });

  it("differs between the routes for any block that is not first", () => {
    // The whole reason this function exists. A caller that assumes either
    // answer merges the wrong slides on half the hosts, and the output looks
    // deliberate rather than broken.
    for (const start of [1, 2, 9, 200]) {
      expect(templateOffset("subset", start)).not.toBe(templateOffset("file", start));
    }
    // And they agree exactly when the block is first, which is the case that
    // would hide the bug in every hand test somebody runs.
    expect(templateOffset("subset", 0)).toBe(templateOffset("file", 0));
  });
});

describe("the host's own ids for a block of slides", () => {
  // A slide id on this host looks like "256#3561048925". The first merge run
  // never asked: it counted, and handed exportAsBase64Presentation
  // ["4", "5", "6"] — strings on both sides, so tsc saw nothing and the typings
  // say it throws InvalidArgument for an id it cannot find. All three answer
  // sheets report PowerPointApi 1.10, so that was the owner's own host on the
  // first press of the merge button.
  const deck = ["256#3561048925", "257#1897035307", "258#2230304510", "259#4123571115"];

  it("takes the ids the host listed, never numbers", () => {
    const chosen = blockIds(deck, 2, 3);
    expect(chosen.ok && chosen.ids).toEqual(["257#1897035307", "258#2230304510"]);
  });

  it("counts BOTH ends of the block", () => {
    // Slides 1 to 4 is four slides. The off-by-one that would export three.
    const chosen = blockIds(deck, 1, 4);
    expect(chosen.ok && chosen.ids).toHaveLength(4);
  });

  it("takes a one-slide block", () => {
    const chosen = blockIds(deck, 3, 3);
    expect(chosen.ok && chosen.ids).toEqual(["258#2230304510"]);
  });

  it("refuses a block that runs past what the host listed, and says both numbers", () => {
    const chosen = blockIds(deck, 3, 9);
    expect(chosen.ok).toBe(false);
    expect(!chosen.ok && chosen.why).toContain("3 to 9");
    expect(!chosen.ok && chosen.why).toContain("4");
  });

  it("refuses a blank id rather than exporting whatever comes back", () => {
    // The host is documented to refuse to name things. Passed on, an empty id
    // either throws somewhere less legible or exports the wrong slides.
    expect(blockIds(["a", "", "c"], 1, 3).ok).toBe(false);
  });

  it("refuses numbers that are not whole slides", () => {
    for (const [from, to] of [
      [0, 2],
      [2, 1],
      [1.5, 3],
      [Number.NaN, 2],
    ] as const) {
      expect(blockIds(deck, from, to).ok, `${from} to ${to}`).toBe(false);
    }
  });
});

describe("the deck's own id for a slide named by a selection", () => {
  // office-js#2474: a SlideRange's id lacks the `#XYZ` suffix the same slide
  // carries when read from `presentation.slides`, so `getItem(rangeId)`
  // answers InvalidArgument where the deck's id works. Closed `not planned`.
  const deck = ["256#3561048925", "257#1897035307", "258#2230304510"];

  it("takes an id that is already the deck's", () => {
    expect(deckIdForSelectedSlide("257#1897035307", deck)).toBe("257#1897035307");
  });

  it("matches a suffix-less range id by its prefix", () => {
    expect(deckIdForSelectedSlide("257", deck)).toBe("257#1897035307");
  });

  it("refuses when two slides answer to one prefix", () => {
    // Guessing between them would name the wrong slide, which is worse than
    // refusing — and it means the assumption behind the whole repair is wrong
    // on that host.
    expect(deckIdForSelectedSlide("25", ["25#a", "25#b"])).toBeUndefined();
  });

  it("refuses an id the deck does not carry at all", () => {
    expect(deckIdForSelectedSlide("999", deck)).toBeUndefined();
  });
});

describe("the template block a selection names", () => {
  const deck = ["256#a", "257#b", "258#c", "259#d", "260#e"];

  it("reads contiguous slides as a block, in the rail's numbering", () => {
    expect(blockFromSelection(["257#b", "258#c", "259#d"], deck)).toEqual({ ok: true, from: 2, to: 4 });
  });

  it("does not care what order the host listed them in", () => {
    expect(blockFromSelection(["259#d", "257#b", "258#c"], deck)).toEqual({ ok: true, from: 2, to: 4 });
  });

  it("reads a single slide as a one-slide block", () => {
    expect(blockFromSelection(["258#c"], deck)).toEqual({ ok: true, from: 3, to: 3 });
  });

  it("works through the suffix-less ids office-js#2474 describes", () => {
    expect(blockFromSelection(["257", "258"], deck)).toEqual({ ok: true, from: 2, to: 3 });
  });

  it("REFUSES a selection with a gap rather than closing it up", () => {
    // The whole product is "these slides repeat together". Closing the gap
    // would silently add a slide the user did not pick, to every row.
    const read = blockFromSelection(["257#b", "259#d"], deck);
    expect(read.ok).toBe(false);
    expect(!read.ok && read.why).toContain("next to each other");
    expect(!read.ok && read.why).toContain("2 to 4");
  });

  it("refuses an empty selection", () => {
    expect(blockFromSelection([], deck)).toEqual({ ok: false, why: "No slides are selected." });
  });

  it("refuses rather than dropping a slide the deck will not name", () => {
    // Quietly skipping it would build a block out of whichever slides happened
    // to resolve — a block the user never selected.
    const read = blockFromSelection(["257#b", "999#z"], deck);
    expect(read.ok).toBe(false);
    expect(!read.ok && read.why).toContain("would not say");
  });
});

describe("the environment line", () => {
  it("lists EVERY set the host publishes, not only the ones we gate on", () => {
    // The gap between what a host HAS and what this add-in uses is where the
    // next unusable API is hiding, and a list filtered to what we already call
    // could never show it.
    const env = environmentLine({ supports: upTo("1.10") });
    expect(env.sets).toContain("1.1");
    expect(env.sets).toContain("1.10");
    expect(env.sets.length).toBe(KNOWN_SETS.length);
  });

  it("carries which route the template will come from", () => {
    // The two routes return different things, so a run log that does not say
    // which one was taken cannot be read at all.
    expect(environmentLine({ supports: upTo("1.10") }).deckSource).toBe("subset");
    expect(environmentLine({ supports: upTo("1.9") }).deckSource).toBe("file");
  });

  it("says unknown rather than blank for a reading the host would not give", () => {
    // A blank in a run log reads as a field nobody wrote. This one was written
    // and had no answer, which is a different fact.
    const env = environmentLine({ supports: upTo("1.5") });
    expect(env.build).toBe("unknown");
    expect(env.platform).toBe("unknown");
    expect(env.host).toBe("unknown");
  });

  it("carries the build stamp when there is one", () => {
    // PowerPoint caches the pane's HTML for ten minutes, so a round can test
    // code the host never fetched with nothing saying so.
    expect(environmentLine({ build: "0009a7d", supports: upTo("1.10") }).build).toBe("0009a7d");
  });

  it("says whether the host clears the floor, and what the floor is", () => {
    expect(environmentLine({ supports: upTo("1.10") })).toMatchObject({ floor: "1.2", clearsFloor: true });
    expect(environmentLine({ supports: upTo("1.1") }).clearsFloor).toBe(false);
  });
});

describe("a selection that names the same slide twice", () => {
  /**
   * Contiguity was decided by comparing `to - from + 1` against HOW MANY
   * numbers the selection produced. A count is not an alignment: name one slide
   * twice and the count covers a gap it was supposed to catch.
   *
   * The silent direction is the one that matters. Slides 1 and 3 selected, with
   * slide 1 named twice, counted three numbers spanning three slides and came
   * back "slides 1 to 3" — putting slide 2 into the template block, which the
   * user never selected. `blockFromSelection`'s own comment says a gap is
   * refused "because closing it up would silently add slides the user did not
   * pick", and this closed one up.
   *
   * Whether a host ever names a slide twice, I do not know — `getSelectedSlides`
   * is not documented to. It is the same API whose ids are not roundtrippable
   * (office-js#2474, handled a few lines above), so it is not an API to leave a
   * count standing in for a check on.
   */
  const deck = ["256#a", "257#b", "258#c", "259#d"];

  it("still reads as the block the user actually selected", () => {
    expect(blockFromSelection(["256#a", "256#a", "257#b"], deck)).toEqual({ ok: true, from: 1, to: 2 });
    expect(blockFromSelection(["257#b", "257#b"], deck)).toEqual({ ok: true, from: 2, to: 2 });
  });

  it("does not let a repeat close a gap", () => {
    // The one that would have merged a slide nobody picked.
    for (const ids of [
      ["256#a", "258#c", "256#a"],
      ["256#a", "259#d", "256#a", "256#a"],
    ]) {
      const got = blockFromSelection(ids, deck);
      expect(got.ok, ids.join(",")).toBe(false);
      expect(got.ok || got.why).toContain("not all selected");
    }
  });

  it("and a genuine gap is still refused, repeat or no repeat", () => {
    expect(blockFromSelection(["256#a", "258#c"], deck).ok).toBe(false);
  });
});
