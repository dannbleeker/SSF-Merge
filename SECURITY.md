# Security

## Reporting

Report a vulnerability privately through GitHub's
[security advisories](https://github.com/dannbleeker/SSF-Merge/security/advisories/new)
rather than in a public issue.

## What this add-in touches

Worth stating plainly, because merge data is usually personal: names,
addresses, salaries, patient identifiers.

- **The merge runs on the user's own machine.** The engine is client-side
  TypeScript. Rows arrive one way only — pasted into the box on step 2; there is
  no file route for them at all. Pictures are the one thing read from disk, and
  they go through the browser's own file picker. Neither is ever uploaded.
- **It makes no network calls at all.** There is no `fetch`, no
  `XMLHttpRequest` and no socket anywhere in `src/`. The pane and its assets are
  served from `ssf-merge.struktureretsundfornuft.dk` and nothing else is
  requested after that.
- **The add-in has no backend.** There is no server to breach and no log to
  leak.
- **The manifest asks for nothing beyond its own host.** No `AppDomains`, so the
  pane cannot navigate off it, and no `WebApplicationInfo`, so it requests no
  Microsoft identity or Graph scope.

This is now a decision rather than a state the project happens to be in. The
two backlog items that would each have added a network destination and a token
— an Excel table through Microsoft Graph, and saving one file per recipient to
OneDrive — were both dropped by the owner, the second of them on 2026-08-30 and
explicitly on the strength of this page: Microsoft publishes no read-only
permission for the Excel API, so reading a table would have meant asking the
user for write access to their files. `docs/BACKLOG.md` has the full reasoning
and what would make either worth revisiting.

Anything that changes that stands as a change to this section as much as to the
code. This page said both features existed, in the present tense, until
2026-08-29 — which is the failure to watch for here: a security page is read by
people deciding whether to trust the tool, and it is the last page anyone thinks
to update.

## Handling untrusted input

A .pptx and a pasted table both arrive from outside, and a user can be sent
either. What the code does about it:

- **A pasted value reaches XML as text and only as text.** It is assigned to a
  DOM node's `textContent` and escaped by the serialiser on the way out. There
  is no `escape()` for a caller to forget, and nothing builds markup by string
  concatenation.
- **A column name is data, not a property.** Rows are objects with a null
  prototype and every read goes through `hasOwnProperty`, so a column called
  `__proto__` or `constructor` merges like any other.
- **A relationship target is not trusted to name a part for deletion.** Removing
  a slide collects that slide's notes page and comments; a target that resolves
  outside `ppt/`, or to a part that is neither declared as a notes page or a
  comment nor kept in their folder, is left alone.

Each of those is executable, and each is executed: `test/security.test.ts`. A
claim only a document makes is a claim nobody re-checks.

## The sweep of 2026-08-29

What was looked at, and what it said. Filed from
[the backlog item](docs/BACKLOG.md) asking for exactly this.

| Surface | Finding |
| --- | --- |
| Hostile values through a merge | **Sound.** `<b>bold</b>`, `a & b`, `]]>break`, a comment, a processing instruction and an already-escaped entity all round trip exactly once. |
| Injection into the package | **Sound.** A value closing its own `<a:t>` and opening a new element arrives as text; every part still parses and no injected element appears. |
| `__proto__` as a column name | **Sound.** Own property on a null-prototype row, merges onto the slide, pollutes nothing. |
| Relationship targets → part paths | **Three findings, all fixed below.** |
| Traversal out of the package | **Not possible.** `..` past the root is clamped, and the result is always a package-relative name. Nothing here touches a real filesystem. |
| Pasted text into the pane | **Sound.** `render.ts` writes `textContent` and never `innerHTML`; held by a test in `pane-render.test.ts`. |
| Dependency surface | **Two runtime dependencies**, `@xmldom/xmldom` and `jszip`. Alerts are triaged and recorded in `docs/DEPENDENCY-ALERTS.md`. |

### What it found

The first two are the same shape: **removing a slide decides what to delete from
relationships that came out of the deck**, and a deck can be sent to somebody.
The third is why the second worked.

**One — the slide's own notes and comment relationships.** `resolveTarget`
honours a leading `/` and any number of `..`, which is what the format requires.
Removing a slide fed its answer straight to `removePart`, so a slide carrying a
`notesSlide` target of `/[Content_Types].xml` had the merge delete the one part
a presentation cannot open without. Fixed by refusing to remove a part
resolving outside `ppt/`, where a notes page and a comment part always live.

**Two — a chart's or diagram's own relationships.** Found by looking for
siblings of the first, which is the step that gets skipped. Removing a slide
also sweeps the parts its charts and diagrams own. The top of that list was held
to an allowlist; the **children were not**, so a chart whose relationships named
`/ppt/presentation.xml` had that part counted as something the chart owned.
Nothing else in the package refers to it — its only referrer is the root
`_rels/.rels`, which the referrer scan did not read at the time — so it was
swept.

This one is worse than the first. `/ppt/presentation.xml` was deleted
**silently**: the merge finished, reported success, and produced a file that
cannot open. `/[Content_Types].xml` was deleted and then threw. Fixed by holding
the children to the same allowlist as the parent — a chart or diagram owns its
styling, its workbook, its diagram parts and its media, and nothing else.

Severity for both is low: they corrupt the user's own output, with no execution,
no persistence and nothing exfiltrated. Both tests were checked by removing the
guard and watching them go red, so they fail for the reason they claim.

**Three — the referrer scan could not see the package's own relationships.** The
reason the second finding worked. That scan tested every `.rels` whose path
contained `/_rels/`, which is all of them **except** `_rels/.rels` — the root has
no directory in front of it. So the only referrer of `ppt/presentation.xml` and
of docProps was invisible, and a part named just from there looked unreferenced.

Underneath it sat a second cause: `resolveTarget` mishandled a part at the
package root, the same `lastIndexOf` trap `relsPathFor` already documented. An
empty base dropped a character and prefixed every answer with a slash, so the
root's relationships could not have been read even if the scan had looked.

Both fixed, and the scan now reads the root. Not a vulnerability once the
allowlist is in place — it is a wrong answer that the allowlist was hiding, and
the kind that comes back the day somebody widens one.

### What this sweep did not cover

- **The host.** Office.js, WebView2 and PowerPoint itself are outside it.
- **Delivery.** How the pane is served and how the manifest reaches a tenant
  were not examined.
- **The two unbuilt network features** above. They have no code to read yet.
- **Denial of service.** A deliberately enormous or deeply nested package was
  not tried; the failure there is a slow or failed merge on the user's own
  machine, which is why it ranked below the rest rather than being dismissed.
  **Picked up by the sweep of 2026-08-30 below, which found one** — and the
  entry ranked it right: a frozen tab on the user's own machine.

## The sweep of 2026-08-30

The second pass, aimed at what the first one listed as not covered — denial of
service — and at the parser surfaces it took on trust.

| Surface | Finding |
| --- | --- |
| XML external entities (XXE) | **Not possible, measured.** `@xmldom/xmldom` does not resolve them: `<!ENTITY x SYSTEM "file:///etc/passwd">` comes through as the literal text `&x;` with a parse error logged, and no file is read. |
| Entity expansion (billion laughs) | **Not possible, measured.** Custom internal entities are not expanded at all — a four-level bomb answers `entity not found` and yields three characters. |
| HTML injection in the pane | **Not possible.** No `innerHTML`, `outerHTML`, `insertAdjacentHTML`, `document.write`, `eval` or `new Function` anywhere in `src/`. |
| Network egress | **None.** No `fetch`, `XMLHttpRequest`, `WebSocket` or `sendBeacon` in `src/`, which is what the top of this page claims. |
| User data into an XML **attribute** | **Did not happen at the time.** Every `setAttribute` value was engine-generated — a content type, a part path, a relationship id, a number. One exception since 2026-12-24, described in that sweep. |
| A picture's file extension | **Not from the file name.** It comes from a fixed table keyed by the kind `readImage` decides from the file's MAGIC BYTES, so a file called `x".png` cannot reach `[Content_Types].xml`. |
| Dependencies | `npm audit` clean, with and without dev dependencies. |
| Prototype reach through a data cell | **One finding, fixed below.** |
| Backtracking on hostile template text | **One finding, measured and fixed — see below.** |

### One — a date cell could reach `Object.prototype`

`monthFromName` looked a month word up in `MONTH_NAMES`, a frozen object,
keyed by the cell's own text. `Object.freeze` does not remove the prototype
chain, and `dateShape`'s `NAMED_DATE` accepts **any** word of three letters or
more — so `1 constructor 2026` passes the gate, and the lookup answers the
`Object` function. `__proto__` answers `Object.prototype` the same way.

**The outcome was already correct, and only by luck.** A function reaches
`Date.UTC` as a month, the arithmetic is NaN, the date is invalid, and the rule
that an unreadable cell is printed as it stands catches it. Guarded with
`hasOwnProperty` now, because this repo's rule is to guard any table keyed by a
config or data string and the luck was one refactor deep.

The tests beside it are **characterisation tests, not a proof**: with the guard
reverted they still pass, which was checked rather than assumed. They pin the
outcome for the day the luck runs out.

### Two — quadratic backtracking in the placeholder pattern, fixed

`FIELD` in `src/core/merge/text.ts` backtracked super-linearly on template text
that opens a placeholder and never closes it. Measured, on a single paragraph:

| input | the pattern | the scan that replaced it |
| --- | --- | --- |
| `{{` + 5,000 letters | 70 ms | 0.3 ms |
| `{{` + 10,000 letters | 285 ms | 0.3 ms |
| `{{` + 20,000 letters | 1,125 ms | 0.9 ms |
| `{{` + 40,000 letters | 4,498 ms | 0.3 ms |
| `{{` + 40,000 spaces | 2,742 ms | 0.5 ms |
| `{{a\|` + 2,000 spaces | 4,185 ms | under 0.1 ms |
| `{{a\|` + 4,000 spaces | 33,339 ms | 0.3 ms |
| `{{a\|` + 40,000 spaces | over two minutes, not waited out | 0.3 ms |
| 216,000 characters, 6,000 real placeholders | 3.4 ms | 5.1 ms |

Four times the work for twice the input, and past the pipe rather worse than
that. Ordinary slide text was never affected — the last row of that table is a
paragraph nobody would write, and it matched in milliseconds — and neither was
a paragraph with many unclosed `{{`, because the character class stops at the
next brace. It needed one long unbroken run inside one paragraph.

**Reachable** from a deck somebody was sent: an `<a:t>` run of forty thousand
characters is legal, and the pattern ran over every paragraph of the template
during the step-1 read as well as during the merge. **The impact was a frozen
tab** — the match is synchronous, so the pane's own call timeouts could not save
it. No data loss, no escalation, nothing that reached another user.

**What the fix had to be.** Three replacement patterns were written and measured
against a corpus for exact equivalence, and each fixed one shape and made
another worse: a lookahead removing the letters case took `{{` + 40,000 spaces
from 28 ms to 3,447 ms, and bounding the trim that fixes the pipe case left the
leading one. The blowup is structural rather than a slip in how the pattern was
written — a capture that skips leading whitespace, may contain whitespace and
must not END in whitespace is inherently ambiguous to a backtracking engine, and
that ambiguity IS the trimming behaviour. You cannot keep the trim and remove
the ambiguity.

So the reader is no longer a regular expression. `fieldsInText` scans for `{{`,
scans for the closing `}}`, gives up at anything that cannot be inside a
placeholder, and splits on the first `|` — linear by construction, and linear
across a whole paragraph however many `{{` it holds, because every character
that ends one search is the earliest possible start of the next. Ordinary text
costs about half as much again as the pattern did — the last row of the table
above — which is the whole price.

**That is a change to the library's public surface**, taken deliberately rather
than worked around: `fieldPattern()` handed a `RegExp` to six call sites that
iterated it themselves, so no fix inside this file could have reached them. It
is replaced by `fieldsInText(text): FieldHit[]`, and the placeholder syntax is
now something the engine reads rather than something it publishes.

**Equivalence is asserted, not claimed.** `test/text.test.ts` keeps the old
pattern and runs both readers over ~26,000 generated strings — every atom in
every position, plus randomly assembled tokens — comparing name, format, offset
and length. One difference is declared: a format made of nothing but whitespace,
`{{Total|  }}`, reported `" "` and now reports none. Which spans are
placeholders is unchanged, corners included — `{{Name|}}` and `{{a{{b}}` still
behave exactly as they did — and the deviation is invisible to the product,
because `applyFormat` and `imageMode` both answer a whitespace format the way
they answer no format. That last sentence is a test rather than a claim.

### What this sweep did not cover

- **A decompression bomb in an embedded workbook.** A chart's `.xlsx` is
  inflated by `jszip` with no size guard. The deck reaching that code was
  exported by PowerPoint from a presentation the user already had open, so the
  bytes are host-produced; the residual case is a hostile chart in a deck
  somebody was sent, and the impact is the same frozen tab as above.
- **The host, delivery, and the two unbuilt network features**, all as before.

## The sweep of 2026-09-01

A fuzz run against the pure engine: 1,239 end-to-end cases through
`Pkg.open` → `prepareBlock` → `buildPlan` → `runPlan` → re-parse, plus about 1.2
million direct calls into the parsers, each in a forked child under a watchdog.
Inputs were built rather than reasoned about — truncated archives, corrupt
parts, duplicate zip entries, paths escaping the root, entity bombs, external
entities, 20,000 levels of nesting, `__proto__` as a column name, lone
surrogates, and 800 randomised merges.

### One — a chart's cell range could exhaust memory, fixed

`cellsOfFormula` reads the range a chart series names. Its pattern bounds the
SHAPE of an address (`A1`, `$B$2`) and not its magnitude, so the one range shape
it accepts had no ceiling: `Sheet1!A1:A99999999` built one string per cell until
the process died. Not a hang and not an exception the pane could show — a fatal
out-of-memory abort. `A1:ZZZZZZ1` is the same defect along the column axis.

**Reachable from a deck, before the user does anything.** It runs when the
template block is picked, and again per row during a merge. The deck reaching it
is exported by PowerPoint from a presentation the user already had open, so the
realistic case is a deck somebody was sent, or a chart pasted from one.

A range longer than a chart series can hold is refused now, which is what
already happens for any range this engine cannot read: the series keeps its
cached numbers and the run counts it. The bound is Excel's own ceiling of 32,000
points in a 2-D data series. It is checked before the loop rather than by
capping it — a truncated range is a different range, and pairing a cache index
with the wrong cell is the outcome that whole pass exists to avoid.

### Two — a legal deck could take thirteen minutes, fixed

`Sheet1!$A$1:$A$1048576` is what Excel writes when somebody selects a whole
column as a chart's series. Reading it walked the entire worksheet once per
address: 67 seconds over twenty rows of data, against 194 ms for the same chart
with a two-cell range, and a 240-row merge of it extrapolates past thirteen
minutes with nothing on screen. Not memory exhaustion and not a crash, but the
same denial of service from the same input. The sheet is indexed once now.

### Three — a part number could collide, fixed

Above 2^53, "the highest existing number plus one" stops being that: `max + 1
=== max`. A deck carrying a part with such a number in its name made the merge
answer a number already in use, and the copy overwrote it — leaving two slides
sharing one chart, in a file that still opens and reports nothing. It needs an
adversarial part name; no producer writes one. Digit runs too large to count
exactly are ignored now, and the answer is checked against the numbers actually
in use.

### What this sweep did not cover

- **The decompression bomb above**, which is bounded but not eliminated.
- **The host, delivery, and the two unbuilt network features**, all as before.
- **Timing, memory-residency and side channels.** Nothing here measures them,
  and the threat model has not asked for it.

## The sweep of 2026-12-24

The whole repository read again, workflows and scripts included, which the
earlier sweeps did not cover.

### One — a notes relationship could delete almost any part, fixed

The first finding of 2026-08-29 was closed by refusing to remove a part outside
`ppt/`. Nearly everything a presentation needs is inside `ppt/`. A slide whose
notes or comment relationship named `/ppt/presentation.xml`, another slide or a
layout still had that part deleted, and the merge reported success. The part now
has to be a notes page or a comment, by the package's own content types or by the
folder they are kept in, and a notes page that names another slide is left to
that slide. Low severity, as before: it damages the user's own output and nothing
else.

### Two — the inflation budget could be walked round, fixed

An embedded workbook may inflate to 64 MB of XML and no more. The budget counted
parts called `.xml` or `.rels`, and the workbook names its own parts, so a sheet
declared as `xl/data.bin` was read in full and counted by nothing. A name the
budget does not count is not read now.

What is left: the budget believes the size each zip entry DECLARES. An entry
that lies is caught by `jszip`, and only once it has been inflated.

### Three — a release ran unpinned code beside a write token, fixed

The release job holds `contents: write`, left that token in `.git/config`, and
ran `npx --yes office-addin-manifest`, which is whatever was published last. The
version is pinned, in CI too, and the token is not persisted. A test holds every
workflow to a pinned `npx`. The site's own deploy had a smaller version of this:
its test job held the right to publish. Only the deploying job does now, and no
workflow that can write anything leaves its token on disk.

### Four — a workflow could write to somebody else's issue, fixed

`sibling-watch.yml` picked its issue by search rank, so an issue a stranger
opened with a similar title could be commented on and reopened. It matches the
exact title and its own authorship now, as `floor-audit.yml` already did.

### One new route for user data, by design

A chart's data table repeats its column headers in `<tableColumn name>`, so a
merged header cell is now written to that attribute. It is set through the DOM
and escaped by the serialiser like every text node, and `test/chart-table.test.ts`
merges a value holding `&` and quotes through it.
