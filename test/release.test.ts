import { readFileSync, readdirSync } from "node:fs";
import { describe, expect, it } from "vitest";
// @ts-expect-error — plain .mjs tools with no types. The rules live THERE so the
// workflow and this test cannot read different ones.
import { RELEASE_ASSETS, assetsPromisedByDocs, releaseProblems, versionProblems } from "../scripts/release-assets.mjs";
// @ts-expect-error — as above.
import { withoutHashComments } from "../scripts/without-prose.mjs";
// @ts-expect-error — as above. Imported so the mutation below anchors on the
// version the manifest ACTUALLY carries. It was the literal "1.0.0.0", and the
// first bump made that replace match nothing: the mutation stopped being
// applied and the check then ran against an unbroken file. Both tests noticed,
// which is the only reason this was caught during a release rather than after.
import { DEFINITION } from "../scripts/manifest-source.mjs";

/**
 * What a release ships.
 *
 * Every other gate in this repo reads the WORKING TREE; a user downloads the
 * RELEASE. A sibling project had those diverge twice — once shipping the dev
 * manifests, once with the README pointing at a `manifest-prod.xml` that was
 * not in the release at all, for twelve days, with a correct release workflow
 * sitting un-run. Both directions are checked here.
 */
const read = (name: string) => readFileSync(name, "utf8");
const assets = RELEASE_ASSETS as string[];

describe("the release as it stands", () => {
  it("has nothing wrong with it", () => {
    expect(releaseProblems(read)).toEqual([]);
  });

  it("ships the manifests and nothing else, because the pane is hosted", () => {
    // A release of this repo is small on purpose: the only thing a user
    // downloads is a manifest. Anything else here would be a second copy of
    // something Pages already serves.
    expect(assets).toEqual(["manifest-prod.xml", "manifest-prod.json"]);
  });
});

describe("the documentation and the release cannot disagree", () => {
  it("attaches every production manifest the docs tell people to download", () => {
    // Read out of the PROSE, not from a list — the failure being guarded
    // against is exactly a second list that drifts from the first.
    const promised = (assetsPromisedByDocs() as string[]).filter((n) => n.includes("-prod"));
    expect(promised.length).toBeGreaterThan(0);
    for (const name of promised) expect(assets, `${name} is promised by the docs`).toContain(name);
  });

  it("catches the docs promising something the release does not carry", () => {
    // The twelve-day failure, in one line.
    expect(releaseProblems(read, ["manifest-prod.xml"], ["manifest-prod.xml", "manifest-prod.json"])).toEqual([
      expect.stringContaining("does not attach it"),
    ]);
  });

  it("does not demand a DEV manifest just because the docs mention one", () => {
    // `manifest.xml` appears in contributor documentation. It is for people
    // running the pane locally, and shipping it would point every installer at
    // a localhost port nothing is listening on.
    expect(releaseProblems(read, assets, ["manifest.xml", "manifest-prod.xml", "manifest-prod.json"])).toEqual([]);
  });
});

describe("what a release must never ship", () => {
  it("refuses a development manifest outright", () => {
    expect(releaseProblems(read, ["manifest.xml"], [])).toEqual([expect.stringContaining("not a production manifest")]);
  });

  it("refuses a production manifest that points at localhost", () => {
    // A release can be perfectly current and still be built from an origin that
    // stopped being the production one.
    const localhost = (name: string) =>
      read(name).replaceAll("https://ssf-merge.struktureretsundfornuft.dk", "https://localhost:3000");
    expect(releaseProblems(localhost, ["manifest-prod.xml"], [])).toEqual([expect.stringContaining("localhost")]);
  });

  it("refuses a manifest Office would reject", () => {
    // Every rule the offline checker holds applies to the file being shipped,
    // not only to the one in the tree.
    const broken = (name: string) =>
      read(name).replace(`<Version>${DEFINITION.version}</Version>`, "<Version>0.1.0</Version>");
    expect(releaseProblems(broken, ["manifest-prod.xml"], [])).toEqual([
      expect.stringContaining("must be a number from 1.0 up"),
    ]);
  });

  it("refuses an asset that is not there at all", () => {
    const missing = () => {
      throw new Error("no such file");
    };
    expect(releaseProblems(missing, ["manifest-prod.xml"], [])).toEqual([expect.stringContaining("is not there")]);
  });
});

describe("the version a release is cut as", () => {
  /**
   * The workflow takes it as free text from a dispatch box, and nothing ever
   * looked at it — so `v9.9.9` would have been tagged, published and attached
   * to manifests saying something else, reconcilable afterwards only by
   * deleting a released tag.
   *
   * Both questions are arithmetic rather than judgement: does it match the
   * version this repo is at, and is there a changelog section to read. A
   * release nobody can read the changes of is a release that gets asked about.
   */
  const read = (name: string) => readFileSync(name, "utf8");

  it("says nothing when no version is being cut", () => {
    // `npm run release:check` stays a useful thing to run by hand.
    expect(versionProblems(read, "")).toEqual([]);
  });

  it("agrees with the version this repo is at", () => {
    const pkg = JSON.parse(readFileSync("package.json", "utf8")) as { version: string };
    expect(versionProblems(read, pkg.version), "the repo as it stands is releasable").toEqual([]);
    // A leading v is what somebody types; it is the same version.
    expect(versionProblems(read, `v${pkg.version}`)).toEqual([]);
  });

  it("refuses a version this repo has never heard of", () => {
    expect(versionProblems(read, "9.9.9")).toEqual([
      expect.stringContaining("package.json says"),
      expect.stringContaining('no "## [9.9.9]" section'),
    ]);
  });

  it("refuses something that is not a version at all", () => {
    for (const bad of ["draft", "0.3", "1.0.0-rc1", "latest"]) {
      expect(versionProblems(read, bad), bad).toEqual([expect.stringContaining("is not a version")]);
    }
  });

  it("is asked by the pre-flight, from the workflow's own input", () => {
    // The wiring, because a check nothing calls is not a check. Both halves:
    // the script reads the variable, and the workflow sets it from the box.
    expect(readFileSync("scripts/check-release.mjs", "utf8")).toContain("RELEASE_VERSION");
    const workflow = readFileSync(".github/workflows/release.yml", "utf8");
    expect(workflow).toMatch(/RELEASE_VERSION:\s*\$\{\{\s*inputs\.version\s*\}\}/);
  });
});

describe("the release workflow", () => {
  // Stripped of its comments: the header explains why the tag is created by
  // `gh release create`, and the first version of these tests matched that
  // sentence instead of the step — so the ORDER check compared the comment's
  // position with the check's and reported it backwards.
  const workflow = withoutHashComments(read(".github/workflows/release.yml")) as string;

  it("is manual only — a release is a decision, not a consequence of merging", () => {
    expect(workflow).toContain("workflow_dispatch");
    expect(workflow).not.toMatch(/^\s+push:/m);
  });

  it("runs the pre-flight before it creates anything", () => {
    // The order is the guarantee. A tag created before the checks is a release
    // that has to be yanked rather than refused.
    const check = workflow.indexOf("scripts/check-release.mjs");
    const create = workflow.indexOf("gh release create");
    expect(check).toBeGreaterThan(-1);
    expect(create).toBeGreaterThan(check);
  });

  it("strips the leading v its own pre-flight accepts, so the tag is not vv0.3.0", () => {
    // `versionProblems` takes `v0.3.0` on purpose — it is what somebody types —
    // and this step put a `v` in front of whatever it was given.
    const strip = workflow.indexOf('VERSION="${VERSION#v}"');
    expect(strip).toBeGreaterThan(-1);
    expect(workflow.indexOf("gh release create")).toBeGreaterThan(strip);
  });

  it("leaves no token behind for the code it downloads", () => {
    // `contents: write`, and `npm ci` runs next.
    expect(workflow).toMatch(/actions\/checkout@[^\n]+\n\s+with:\s+persist-credentials: false/);
  });

  it("regenerates the manifests and fails if the tree was stale", () => {
    expect(workflow).toContain("scripts/build-manifests.mjs");
    expect(workflow).toContain("git diff --exit-code");
  });

  it("validates with Microsoft's own tool, on EVERY file it is shipping", () => {
    // Both, not just the XML. The release attaches `manifest-prod.json` too and
    // the note points administrators deploying to a whole tenant at it, so the
    // highest-consequence artifact here was the one no external authority read.
    expect(workflow).toMatch(/office-addin-manifest@\S+ validate/);
    for (const asset of RELEASE_ASSETS) {
      expect(workflow, `${asset} is shipped and not validated`).toMatch(
        new RegExp(`for m in[^\\n]*${asset.replace(".", "\\.")}`),
      );
    }
  });

  it("fetches the URLs the manifest points at, so a release cannot ship a dead host", () => {
    // `checkManifest` asks whether a production manifest points at localhost,
    // which is a different question and passes cleanly for one pointing at a
    // domain that 404s — an add-in that installs perfectly and shows a blank
    // ribbon button and an empty pane.
    expect(workflow).toContain("scripts/manifest-urls.mjs");
    expect(workflow).toContain("curl --fail");
    // Into a variable, never `… | while read`: a loop on the right of a pipe
    // runs in a subshell, and a curl that fails inside one is a step that goes
    // green while the host is down.
    expect(workflow, "a piped loop swallows the failure").not.toMatch(/manifest-urls\.mjs[^\n]*\|\s*while/);
    // And an empty list is a failure rather than a silent pass.
    expect(workflow).toContain('test -n "$urls"');
  });

  it("keeps the URL check OUT of CI, where a third-party outage would block merges", () => {
    // The same reasoning that already keeps Microsoft's validator out of the
    // `test` job. A gate that fails for somebody else's uptime is a gate that
    // gets switched off after the first bad week.
    expect(readFileSync(".github/workflows/ci.yml", "utf8")).not.toContain("manifest-urls.mjs");
  });

  it("attaches exactly the assets the rules name", () => {
    // The workflow's own upload list, against the list every check above used.
    const upload = workflow.slice(workflow.indexOf("gh release create"));
    expect(upload.length, "the create step is in the file").toBeGreaterThan(20);
    for (const name of assets) expect(upload, `${name} is uploaded`).toContain(name);
  });
});

describe("the deploy waits for the same gate CI runs", () => {
  /**
   * Pages ran on every push to `main` with nothing between the push and the
   * live add-in. CI ran too, but CONCURRENTLY — so a commit could be serving
   * from the production origin before its tests had finished, and if they then
   * failed, the broken pane was already what PowerPoint loaded.
   *
   * Every commit on main has in fact been green on both, checked over the run
   * history rather than assumed. It is the ORDERING that was missing, not the
   * tests.
   *
   * The five checks are listed in both workflows rather than wrapped in one
   * `npm run gate`, because a script chaining `npm run a && npm run b` cannot
   * run on the maintainer's own machine: npm spawns a shell for the `&&` and
   * AppLocker refuses it. Two lists is a drift risk, so this holds them against
   * each other.
   */

  /** The `npm run` commands of ONE job, bounded by the next job at the same indent. */
  const commands = (yaml: string, job: string): string[] => {
    const lines = yaml.split("\n");
    const at = lines.findIndex((l) => l === `  ${job}:`);
    expect(at, `${job} is not a job in this workflow`).toBeGreaterThan(-1);
    // The next sibling job, or the end. Without this the deploy job's own
    // `npm run build` reads as one of the gate's checks, which is how the
    // first version of this test failed against a workflow that was correct.
    const rest = lines.slice(at + 1);
    const until = rest.findIndex((l) => /^ {2}[A-Za-z0-9_-]+:$/.test(l));
    const body = (until === -1 ? rest : rest.slice(0, until)).join("\n");
    // EVERY `run:` command, not only the `npm run` ones. Narrowed to those, a
    // step that is not an npm script — the check that the test-count floor was
    // actually committed — could be in one gate and not the other and this
    // would say they agreed.
    return [...body.matchAll(/run: (.+)/g)].map((m) => (m[1] as string).trim());
  };

  it("runs the same checks, in the same order, in both", () => {
    const ci = readFileSync(".github/workflows/ci.yml", "utf8");
    const pages = readFileSync(".github/workflows/pages.yml", "utf8");

    const inCi = commands(ci, "test");
    expect(inCi.length, "the CI gate stopped naming any checks").toBeGreaterThan(3);
    expect(commands(pages, "gate"), "the deploy gate and CI have drifted").toEqual(inCi);
  });

  it("and the deploy will not start without it", () => {
    // The ordering itself. Without `needs`, both jobs start together and the
    // artifact can be live before the checks finish.
    const pages = readFileSync(".github/workflows/pages.yml", "utf8");
    expect(pages, "deploy does not wait for the gate").toMatch(/deploy:\s*\n\s*needs: gate/);
  });
});

describe("every workflow", () => {
  const files = readdirSync(".github/workflows").map((f) => `.github/workflows/${f}`);

  it("runs only a version of a downloaded tool that somebody chose", () => {
    // A bare `npx --yes name` runs whatever was published last, by whoever can
    // publish it, inside a job that holds a token.
    const runs = files.flatMap((f) =>
      [...(withoutHashComments(read(f)) as string).matchAll(/npx --yes (\S+)/g)].map((m) => `${f}: ${m[1]}`),
    );
    expect(runs.length, "the pattern still matches something").toBeGreaterThan(1);
    expect(runs.filter((r) => !/@\d+\.\d+\.\d+$/.test(r))).toEqual([]);
  });

  it("leaves no token on disk where it holds the right to write", () => {
    // `npm ci` and every script run after the checkout, and a persisted token
    // sits in `.git/config` for all of them to read.
    const writers = files.filter((f) => /^\s+[\w-]+: write$/m.test(withoutHashComments(read(f)) as string));
    expect(writers).toContain(".github/workflows/release.yml");
    expect(writers).toContain(".github/workflows/pages.yml");
    for (const f of writers) {
      const checkouts = (withoutHashComments(read(f)) as string).split(/actions\/checkout@\S+/).slice(1);
      expect(checkouts.length, f).toBeGreaterThan(0);
      for (const after of checkouts) expect(after, f).toMatch(/^\s+with:\s+persist-credentials: false/);
    }
  });

  it("gives the right to publish the site to the job that publishes it, and no other", () => {
    const pages = withoutHashComments(read(".github/workflows/pages.yml")) as string;
    const [before, deploy = ""] = pages.split(/^ {2}deploy:$/m);
    expect(before, "the gate runs every script in the repo").not.toContain(": write");
    expect(deploy).toMatch(/pages: write\s+id-token: write/);
  });

  it("finds its own issue by exact title and author, never by search rank", () => {
    const filing = files.filter((f) => read(f).includes("gh issue comment"));
    expect(filing.length).toBeGreaterThan(1);
    for (const f of filing) {
      const text = withoutHashComments(read(f)) as string;
      expect(text, f).not.toContain("--search");
      expect(text, f).toContain('test("github-actions")');
    }
  });
});
