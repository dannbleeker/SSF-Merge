/**
 * Hyperlinks between slides, through a merge.
 *
 * A "go to slide" link is a relationship from one slide to another, so a clone
 * inherits it and the template it names then leaves the package. These read the
 * finished package, because that is the only place the damage shows: every
 * slide says the right thing and one of them names a part that is not there.
 */
import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { Pkg } from "../src/core/pptx/pkg.js";
import { prepareBlock } from "../src/core/merge/prepare.js";
import { buildPlan } from "../src/core/merge/plan.js";
import { runPlan } from "../src/core/merge/run.js";
import { keepOnly } from "../src/core/merge/links.js";
import { parseDelimited, toRecordSet } from "../src/core/data/recordset.js";
import { REL_TYPE } from "../src/core/pptx/parts.js";
import { A_NS, elements } from "../src/core/pptx/xml.js";
import { danglingRels } from "./fixtures/dangling.js";
import { makeDeck } from "./fixtures/deck.js";

const RECORDS = toRecordSet(parseDelimited("Name\tMore\nAda\tyes\nGrace\tno"));
const slide = (n: number) => `ppt/slides/slide${n}.xml`;

/** Cover, a two-slide block, and one slide after it. */
async function deck(): Promise<Pkg> {
  return Pkg.open(
    await makeDeck([
      { paragraphs: [["Cover"]] },
      { paragraphs: [["{{Name}} contents"]], smartArt: ["{{Name}}"] },
      { paragraphs: [["{{Name}} detail"]], notes: "Call {{Name}}" },
      { paragraphs: [["Appendix"]] },
    ]),
  );
}

/** Put a link on every run of a part, to `target`, the way PowerPoint writes one. */
async function link(pkg: Pkg, part: string, target: string, element = "hlinkClick"): Promise<string> {
  const id = await pkg.addRel(part, REL_TYPE.slide, target);
  const doc = await pkg.doc(part);
  for (const rPr of elements(doc, A_NS, "rPr")) {
    const node = doc.createElementNS(A_NS, `a:${element}`);
    node.setAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "r:id", id);
    node.setAttribute("action", "ppaction://hlinksldjump");
    rPr.appendChild(node);
  }
  return id;
}

async function merge(pkg: Pkg, conditions?: Record<number, string>) {
  const prepared = await prepareBlock(
    pkg,
    { from: 2, to: 3, offsetInPackage: 1, ...(conditions ? { conditions } : {}) },
    "links",
  );
  if (!prepared.ok) throw new Error(prepared.why);
  const result = await runPlan(pkg, buildPlan(prepared.block, RECORDS, { runId: "links" }), RECORDS);
  return { slides: result.slides, dropped: await keepOnly(pkg, result.slides) };
}

const targets = async (pkg: Pkg, part: string) =>
  (await pkg.relatedParts(part)).filter((p) => p.startsWith("ppt/slides/"));
const dangling = async (pkg: Pkg) => danglingRels(await JSZip.loadAsync(await pkg.toBytes()));

describe("a link between two slides of the block", () => {
  it("leads to the SAME record's copy, in both directions", async () => {
    const pkg = await deck();
    await link(pkg, slide(2), "slide3.xml");
    await link(pkg, slide(3), "slide2.xml");
    const { slides, dropped } = await merge(pkg);
    expect(slides).toHaveLength(4);
    expect(await targets(pkg, slides[0]!)).toEqual([slides[1]]);
    expect(await targets(pkg, slides[1]!)).toEqual([slides[0]]);
    expect(await targets(pkg, slides[2]!), "Grace's contents, not Ada's").toEqual([slides[3]]);
    expect(await targets(pkg, slides[3]!)).toEqual([slides[2]]);
    expect(dropped).toBe(0);
    expect(await dangling(pkg)).toEqual([]);
  });

  it("is taken off where that record's copy was never made", async () => {
    // Slide 3 only when More: Grace says no, so her contents slide links to a
    // slide that does not exist while Ada's still has one.
    const pkg = await deck();
    await link(pkg, slide(2), "slide3.xml");
    const { slides, dropped } = await merge(pkg, { 3: "More" });
    expect(slides).toHaveLength(3);
    expect(await targets(pkg, slides[0]!)).toEqual([slides[1]]);
    expect(await targets(pkg, slides[2]!)).toEqual([]);
    expect(dropped).toBeGreaterThan(0);
    expect(await dangling(pkg)).toEqual([]);
  });
});

describe("a link out of the block", () => {
  it.each(["hlinkClick", "hlinkHover"])("is taken off, %s and relationship both, and the text stays", async (name) => {
    const pkg = await deck();
    await link(pkg, slide(2), "slide4.xml", name);
    const { slides, dropped } = await merge(pkg);
    expect(dropped).toBe(2);
    for (const [i, who] of [
      [0, "Ada"],
      [2, "Grace"],
    ] as const) {
      const xml = await pkg.text(slides[i]!);
      expect(xml).not.toContain("hlink");
      expect(xml).toContain(`${who} contents`);
    }
    expect(await dangling(pkg)).toEqual([]);
  });

  it("is taken off a SmartArt too, whose links are its own relationships", async () => {
    const pkg = await deck();
    await link(pkg, "ppt/diagrams/data2.xml", "/ppt/slides/slide1.xml");
    await merge(pkg);
    expect(await dangling(pkg)).toEqual([]);
  });

  it("leaves a link to the web alone", async () => {
    const pkg = await deck();
    const id = await link(pkg, slide(2), "https://example.com/");
    for (const rel of elements(
      await pkg.doc(Pkg.relsPathFor(slide(2))),
      "http://schemas.openxmlformats.org/package/2006/relationships",
      "Relationship",
    )) {
      if (rel.getAttribute("Id") !== id) continue;
      rel.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink");
      rel.setAttribute("TargetMode", "External");
    }
    const { slides, dropped } = await merge(pkg);
    expect(dropped).toBe(0);
    expect(await pkg.text(slides[0]!)).toContain("hlinkClick");
  });

  it("never leaves a reference with no relationship behind it", async () => {
    // Something that is not a hyperlink and names the relationship anyway. It
    // points at its own slide rather than at nothing.
    const pkg = await deck();
    const id = await pkg.addRel(slide(2), REL_TYPE.slide, "slide4.xml");
    const doc = await pkg.doc(slide(2));
    const odd = doc.createElementNS("http://example.invalid/vendor", "v:jump");
    odd.setAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "r:id", id);
    doc.documentElement.appendChild(odd);
    const { slides } = await merge(pkg);
    expect(await targets(pkg, slides[0]!)).toEqual([slides[0]]);
    expect(await dangling(pkg)).toEqual([]);
  });
});

it("holds no more documents for more records", async () => {
  const held = async (rows: number) => {
    const pkg = await deck();
    await link(pkg, slide(2), "slide3.xml");
    const records = toRecordSet([["Name"], ...Array.from({ length: rows }, (_, i) => [`N${i}`])]);
    const prepared = await prepareBlock(pkg, { from: 2, to: 3, offsetInPackage: 1 }, "links");
    if (!prepared.ok) throw new Error(prepared.why);
    await runPlan(pkg, buildPlan(prepared.block, records, { runId: "links" }), records);
    return pkg.cachedParts();
  };
  expect(await held(12)).toBe(await held(3));
});
