/**
 * Hyperlinks from one slide to another, through a merge.
 *
 * "Go to slide 5" on a shape is `<a:hlinkClick r:id="rId4"
 * action="ppaction://hlinksldjump"/>`, and `rId4` is a relationship from the
 * slide to the OTHER slide's part. A clone inherits it with everything else, so
 * every merged copy pointed at the template's slide — and the template goes out
 * of the package before it is sent. What PowerPoint was handed named a part
 * that was not there, which is what it calls a damaged file: a contents slide
 * in a template block was enough.
 *
 * Two answers, because there are two kinds of link. One that stays inside the
 * block means "the other slide of THIS set", so each record's copy points at
 * its own record's copy. One that leaves the block names a slide the package
 * will not hold; nothing in a file can link to a slide of the deck it is about
 * to be inserted into, so the link is taken off and the text it was on stays.
 */
import { fieldSites } from "./sites.js";
import { Pkg } from "../pptx/pkg.js";
import { REL_TYPE } from "../pptx/parts.js";
import { A_NS, PKG_REL_NS, R_NS, elements, relationshipIdsIn } from "../pptx/xml.js";

/** One slide and the copy made from it. */
export interface Copied {
  source: string;
  copy: string;
}

/** The part names of slides are siblings, so a target from any other folder is written from the root. */
function slideTarget(owner: string, slide: string): string {
  return owner.startsWith("ppt/slides/") ? slide.slice("ppt/slides/".length) : `/${slide}`;
}

/**
 * The parts of a slide that can carry a link to a slide: itself, its charts
 * and its SmartArt. Not its notes page, whose one slide relationship is the
 * back-reference `cloneNotesSlide` has already pointed at the copy.
 */
async function linkingParts(pkg: Pkg, slide: string): Promise<string[]> {
  return (await fieldSites(pkg, slide)).filter((site) => site.kind !== "notes").map((site) => site.part);
}

/** This part's relationships to slides, or an empty list. Read without holding the part. */
async function slideRels(pkg: Pkg, part: string): Promise<{ id: string; slide: string }[]> {
  const path = Pkg.relsPathFor(part);
  if (!pkg.has(path)) return [];
  return pkg.peek(path, (doc) =>
    elements(doc, PKG_REL_NS, "Relationship")
      .filter((r) => r.getAttribute("Type") === REL_TYPE.slide && r.getAttribute("TargetMode") !== "External")
      .map((r) => ({ id: r.getAttribute("Id") ?? "", slide: pkg.resolved(part, r.getAttribute("Target") ?? "") })),
  );
}

/** Point the links BETWEEN one record's slides at that record's own copies. */
export async function linkWithinRecord(pkg: Pkg, copies: Copied[]): Promise<void> {
  const copyOf = new Map(copies.map((c) => [c.source, c.copy]));
  for (const { copy } of copies) {
    for (const part of await linkingParts(pkg, copy)) {
      const moves = new Map<string, string>();
      for (const { id, slide } of await slideRels(pkg, part)) {
        const own = copyOf.get(slide);
        if (own !== undefined) moves.set(id, slideTarget(part, own));
      }
      if (moves.size === 0) continue;
      const path = Pkg.relsPathFor(part);
      for (const rel of elements(await pkg.doc(path), PKG_REL_NS, "Relationship")) {
        const to = moves.get(rel.getAttribute("Id") ?? "");
        if (to !== undefined) rel.setAttribute("Target", to);
      }
      pkg.release(path);
    }
    // `fieldSites` parses the relationships it walks, and one held document per
    // record is what `release` exists to prevent.
    await releaseRels(pkg, copy);
  }
}

/** Take off every link this slide holds to a slide that is no longer in the package. */
async function dropDeadLinks(pkg: Pkg, slide: string): Promise<number> {
  let dropped = 0;
  for (const part of await linkingParts(pkg, slide)) {
    const dead = new Set((await slideRels(pkg, part)).filter((r) => !pkg.has(r.slide)).map((r) => r.id));
    if (dead.size === 0) continue;
    const doc = await pkg.doc(part);
    for (const name of ["hlinkClick", "hlinkHover", "hlinkMouseOver"]) {
      for (const link of elements(doc, A_NS, name)) {
        const id = link.getAttributeNS(R_NS, "id");
        if (!dead.has(id ?? link.getAttribute("r:id") ?? "")) continue;
        link.parentNode?.removeChild(link);
        dropped++;
      }
    }
    const named = relationshipIdsIn(doc);
    const path = Pkg.relsPathFor(part);
    for (const rel of elements(await pkg.doc(path), PKG_REL_NS, "Relationship")) {
      const id = rel.getAttribute("Id") ?? "";
      if (!dead.has(id)) continue;
      // Something other than a hyperlink still names it. Removing the
      // relationship would leave that reference dangling and keeping it leaves
      // the relationship dangling, so it points at the slide it sits on.
      if (named.has(id)) rel.setAttribute("Target", slideTarget(part, slide));
      else rel.parentNode?.removeChild(rel);
    }
    pkg.release(part);
    pkg.release(path);
  }
  await releaseRels(pkg, slide);
  return dropped;
}

async function releaseRels(pkg: Pkg, slide: string): Promise<void> {
  for (const site of await fieldSites(pkg, slide)) pkg.release(Pkg.relsPathFor(site.part));
}

/**
 * Reduce the package to these slides, and answer how many links went with the
 * rest.
 *
 * The removal and the unlinking are one operation because either alone is a
 * broken file. The links go LAST: only once everything is out is it known which
 * of them lead nowhere.
 */
export async function keepOnly(pkg: Pkg, slides: string[]): Promise<number> {
  const keep = new Set(slides);
  for (const path of await pkg.slidePaths()) if (!keep.has(path)) await pkg.removeSlide(path);
  let dropped = 0;
  for (const slide of slides) dropped += await dropDeadLinks(pkg, slide);
  return dropped;
}
