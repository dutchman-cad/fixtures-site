# Creo Fixture Builder kit

Everything needed to build the Creo fixtures, by script or by hand, from the Creo page of our Fixture Builders
site. Download these into one folder:
[KIT.md](https://fixtures.dutchmancad.xyz/builders/creo/KIT.md),
[creo_fixtures.json](https://fixtures.dutchmancad.xyz/builders/creo/creo_fixtures.json),
[build_creo.html](https://fixtures.dutchmancad.xyz/builders/creo/build_creo.html),
[creo_recipes.creojs](https://fixtures.dutchmancad.xyz/builders/creo/creo_recipes.creojs).
Everything runs inside Creo: no PowerShell, no terminal, nothing to install.

| File | What it is | Yours to edit? |
|---|---|---|
| `creo_fixtures.json` | <!-- builder-counts -->Every Creo design (172, in 11 batches)<!-- /builder-counts -->: file name, template, booklet steps, the Creo tools, the expected values, and for a twin the one number that changes | no (generated) |
| `build_creo.html` | The builder: a Creo.JS page that checks your setup once, makes or opens each design, checks it against the answer key, blanks personal parameters, saves, exports STEP, writes `results.json` and `FixtureBuilder.log`, and makes the zip for us | no (generated) |
| `creo_recipes.creojs` | One function per design. This is where your code goes | **yes** |
| `pack_creo.ps1` | Optional: the same zip from Windows PowerShell, only if the page can't save files on your PC | no (generated) |
| `probe_creo.html`, `probe_creo.ps1` | What your Creo can script (Creo.JS, VB API) | no |

The answer key is the recipe booklet (<https://fixtures.dutchmancad.xyz/booklet.pdf>, Creo section and tool table) and
its expected values; `creo_fixtures.json` carries both, so you need nothing else.

## Run it

The kit is <!-- builder-counts -->split into 11 batches of about 20<!-- /builder-counts --> designs each. Run one batch, send its zip, then run the next. A short
run loses little if Creo or the PC stops, and you never have to start over.

1. Make a new, empty folder outside your user folder: `C:\Users\Public\FixtureOut\creo-1`. Creo writes the folder
   it saves in into every file, so the builder refuses a folder inside your user folder, OneDrive or a network
   share. Use the same folder for every batch: a twin finds its base there.
2. Put `build_creo.html` and `creo_recipes.creojs` in it, and copy `creojs.js` from your Creo.JS setup next to them
   (we don't ship PTC's files).
3. Start Creo. **File → Manage Session → Select Working Directory**, and pick that folder.
4. Open `build_creo.html` in Creo's browser, the way you open your other Creo.JS pages.
5. Type your Creo release (for example `10.0.3.0`). **Run** shows the next batch to do (<!-- builder-counts -->`Batch 1 of 11: P01a to …`<!-- /builder-counts -->).
   Click **Run** and leave Creo alone until the line under the buttons changes.
6. Under **Make the zip**, click the file picker, choose the working folder (all of it), and click **Make the
   zip**. When Creo asks where to save it, pick your **Desktop**.
7. The page says <!-- builder-counts -->`Attach this file in the DM to Dutchy: Creo-10.0.3.0-…-part-1-of-11.zip`<!-- /builder-counts -->. Attach that file in a
   Discord direct message to **Dutchy**, and say which Creo release you used. Then run the next batch.

The page remembers which batches are done (in Creo's browser, so a reset PC starts again at batch 1). To run only some
designs, list them in **Only these designs** (`P01a P01b`) instead of a part.

**Before the first design**, the builder checks once that Creo can make a part in millimeters, save it in your
folder and export STEP (it uses a throwaway `fixture_precheck` part). If one of those can't work, it stops there
with a single message saying what to change, instead of failing every design the same way. Likewise, if three
designs in a row fail with the same error, it stops and says so: that is your setup, not the designs.

**Millimeters:** a new part uses Creo's default part template (`template_solidpart`). If that is an inch template
or missing, the builder tries, in order: the template you typed in **Part template**, its millimeter sibling
(`mmns_part_solid_abs.prt`), Creo's own templates folder, and a `mmns_part_solid_abs.prt` in the working folder.
Failing those, it makes the part from any template and switches it to millimeters, keeping its numbers. Your
setting is put back when the run ends. If Creo has no templates at all, the message says how to add them (Creo
installer → Modify).

**Time budget:** each design gets 120 seconds, checked between its steps. A design over it is stopped, marked
`failed` with the step it reached, and skipped in later runs (tick **Retry slow designs** to try it again). A
call that hangs inside Creo itself can't be cut short from a page; running in batches is what limits that.

If **Make the zip** saves nothing on your PC, tell Dutchy. Meanwhile, if your PC allows PowerShell: click **Save
results** and **Save log**, put both in the folder, and run `pack_creo.ps1` there, which makes the same zip.

## What the builder does with each design

In booklet order, for each design in `creo_fixtures.json`:

1. **A file in the folder:** if `p01a.prt` (or `.asm`) is already there, made by hand or by an earlier run, it
   opens it. Untick **Use files already in the folder** to skip this.
2. **Your function:** otherwise it calls `RECIPES.P01a(ctx)` from `creo_recipes.creojs`, if you wrote one.
3. **A twin with one number changed:** otherwise, if the design's `single_change` is set (P01b: the extrude depth
   10 → 12) and its base was built in this run or is in the folder, it copies the base and changes the one dimension whose value is
   `from` (it refuses when none or several match).
4. **A small changed copy (V01 to V05):** it copies the source part from the folder and makes the one change (see the end of this page).
5. Otherwise the design is `not_scripted`, with the reason, never skipped silently.

Then it checks a part against the answer key: volume within 1e-4 (relative) and bounding box within 0.01 mm,
where the key has them. An assembly from A11 on is checked against its entry in the answer key's `assemblies`
(`expect.assembly` in `creo_fixtures.json`):
- the number of active parts and of assembly levels;
- the bounding box (0.01 mm, or the key's `bbox_tol`);
- every part's position `t` (0.01 mm) and turn `R` (1e-4) in the top assembly, where the key scores them.

Creo has no instance names, so parts are matched to the key by part file and position. A family-table member or a
new mirrored part carries its own name and is matched by position. A suppressed part must be there and suppressed.
Motion keys (`free`, `dof`, `limits`, `pose`, `probes`) are not read by this builder; they are listed under
`measured.not_checked`. A10 and earlier assemblies have no key: we check those from the zip.

A design that doesn't match is `failed` with the numbers and is not saved. A design the booklet's Creo tool table
says Creo cannot make as written (A19c, A23b, S02h, S02i, S04e, S06c, P17b, P17d) is `not_scripted` with that
reason. Then it blanks personal parameters (`MODELED_BY`, `AUTHOR`, `CREATED_BY` and the like), saves, and exports `p01a.stp` next to it.

`results.json` rows: <!-- builder-counts -->`{"id": "P01a", "status": "ok" | "failed" | "not_scripted", "error": "<Creo's exact error
text>", "files": ["p01a.prt", "p01a.step"], "app": "Creo", "version": "10.0.3.0", "build": "", "builder":
"<builder version>", "part": "1/11", "seconds": 1.2, "made": "scripted" | "opened" | "twin of P01a", "measured":
{...}}`<!-- /builder-counts -->. V designs add `"source": "p01a.prt"` and `"change": "extrude depth 10 to 14 mm"`.
File names only, never a path.

## Writing a design function

```js
var RECIPES = {
  // Template route: a block you made once by hand, saved as template_block.prt in the run folder.
  P01a: (ctx) => ctx.fromTemplate('template_block.prt', [[10, 10]]),
  // A design this Creo can't make: say which Creo fact stops it.
  P15b: (ctx) => ctx.notScripted('<the Creo.JS call that is missing, and what you tried>'),
};
```

A function returns the finished model, in the session, named after the design (`ctx.copyAs(model)` does that). It
gets `ctx`:

| `ctx.` | does |
|---|---|
| `design` | this design's row from `creo_fixtures.json` (`id`, `file`, `kind`, `template`, `steps`, `ops`, `expect`, `single_change`, `uses`) |
| `session` | the Creo session (`pfcGetCurrentSession()`) |
| `built` | the models already built in this run, by design id (`ctx.built.P01a`) |
| `open(file)` | retrieves a file from the working folder, or returns null |
| `newPart(name?)`, `newAssembly(name?)` | a new, empty part or assembly in millimeters (named after the design unless you give a name) |
| `copyAs(model)` | a copy of `model` under this design's name |
| `setDimension(model, from, to)` | changes the one dimension whose value is `from`, then regenerates |
| `setParameter(model, name, value)` | sets or creates a parameter |
| `fromTemplate(file, [[from, to], ...])` | copies a template part and changes its dimensions |
| `mapkey(text)` | runs a mapkey (Creo runs it after control returns to it, so it is not finished when the call returns) |
| `log(step)` | a line in `FixtureBuilder.log`; also where the time budget is checked |
| `check(step)` | checks the time budget without logging |
| `notScripted(reason)` | stops this design as `not_scripted` with your reason |

What Creo.JS can and can't do (PTC's public Creo.JS reference): `Solid.CreateFeature` is listed as "Not implemented
in the current release" (only the paid Object TOOLKIT builds features from element trees), so a function can't
draw a sketch and extrude it from scratch. What it can do: open files, copy them (`CopyAndRetrieve`), change
dimensions and parameters, suppress or resume features (`ExecuteFeatureOps`), place a UDF (`CreateUDFGroup`), run a
mapkey (`RunMacro`), assemble components (`AssembleComponent`), regenerate, measure, save and export. Build with
those, or make a design by hand and let the builder check and pack it.

The rules each design follows (from the booklet):

- Real Creo features, as the steps and the Creo tool table say; fully constrained sketches; millimeters.
- Start from the design's `template` (`mmns_part_solid_abs`, `mmns_part_sheetmetal_abs`, `mmns_asm_design_abs`).
- A twin is its base with the one change in `twin_change`, nothing else.
- Assemblies use the part files named in `uses`, from the same folder.
- If a step has no exact Creo match, use the closest tool and say what you did (a `ctx.log` line is enough).

## Making designs by hand

Make the part from its `steps` in `creo_fixtures.json` (or the booklet), save it in the run folder as its `file`
name, and run the builder. It opens your file, checks it against the answer key, exports STEP and packs it. A
`failed` row tells you which number is off. Mix freely: some designs scripted, some by hand.

[The hand guides](https://fixtures.dutchmancad.xyz/builders/creo/hand-guides/) give the steps in Creo 10 for the sheet metal, datum plane, path, blend, thread and
pattern designs, one short guide per design.

## Privacy

Nothing in `results.json` or the log is a path or a name. The builder runs only in a folder outside your user
folder (Creo writes the folder it saves in into every file), and blanks personal parameters before each save.
**Make the zip** scans every file before it goes in, raw and inside its compressed streams, for a user folder,
OneDrive, network share, and your user and PC name where Creo can tell the page. A design whose file has one is
marked `failed` in the zipped `results.json`, and its files are left out (the page names them). The log and
`results.json` go in with those replaced by `%USERPROFILE%`, `%USERNAME%` and `%COMPUTERNAME%`. Each STEP copy in
the zip carries only its bare file name in its header, `Fixture Builder` as author and no organization; the copy in
your folder is unchanged. The zip is made in the page and saved where you choose; nothing is uploaded. Your files
stay private unless you tell us they may join the public test collection (CC0).

## Sending work back

Native CAD files (.prt, .asm…) carry your Windows user and computer name inside them; we keep native files private and publish only STEP and files we've checked clean.

- **Fixtures:** each batch's zip from **Make the zip**, attached in a Discord direct message to **Dutchy**.
- **Code:** your `creo_recipes.creojs`, zipped, to Dutchy in a Discord direct message or in your Creo thread.
  Contributions are CC0 (public domain). Original code only: no PTC sample code, no `creojs.js`, no other PTC
  files. We fold your functions into the published kit, so the next person with another Creo release runs the
  same thing. If the parent itself needs a change, say what and why; we change its generator so every release
  gets it.

## Prompts for your own agent

Paste one into your coding agent, in the folder where you downloaded the kit files.

**1. Script the designs in Creo.JS**

```text
You are writing Creo.JS code for the Creo Fixture Builder. Read these first, in this folder (downloaded next to
https://fixtures.dutchmancad.xyz/builders/creo/KIT.md): KIT.md (the contract), creo_fixtures.json (every
design, its steps, its Creo tools, its expected values), creo_recipes.creojs (where your code goes) and
build_creo.html (the parent; read it, never edit it). Work only in creo_recipes.creojs.
Goal: as many designs as possible built with real Creo features and passing the parent's check (volume within 1e-4
relative, bounding box within 0.01 mm). Creo.JS cannot create features (Solid.CreateFeature is not implemented), so
use the routes KIT.md lists: template parts I make once by hand, dimension and parameter changes, feature
suppress/resume, UDFs, mapkeys, assembling components. Start with P01a and its twin P01b, then the other P designs,
then S (sheet metal), then A (assemblies). Each round: write a few functions, I run build_creo.html in Creo and
give you results.json and FixtureBuilder.log; fix the failures from Creo's exact error text. New parts come from
ctx.newPart() (millimeters guaranteed). A design you cannot
build must call ctx.notScripted with the Creo fact that stops it, never a vague reason. If you need a template part
or a mapkey recorded, give me numbered click-by-click steps. Original code only: never copy PTC sample code or
files. Never write my name, my PC name or a path into any file. Keep everything inside Creo: no PowerShell or
other scripts outside the page. When a round is done, I click Make the zip on the page and send the zip, and
creo_recipes.creojs, to Dutchy in a Discord direct message.
```

**2. Make the designs by hand, with the builder as the checker**

```text
Help me make the Creo fixtures by hand. Read KIT.md and creo_fixtures.json in this folder
(downloaded next to https://fixtures.dutchmancad.xyz/builders/creo/KIT.md). For each design in order (P first, then S,
then A), give me numbered click-by-click steps for my Creo release from its "steps", the Creo tool table
("creo_tools") and its "template": which template, which plane, which values, the file name to save as, and for
a twin, which one value to change from its base. Keep each design to one short list. After every few designs I
run build_creo.html with "Use files already in the folder" ticked and give you results.json; for a failed row,
tell me what to fix from the measured numbers. Twins with a "single_change" are made by the builder itself, so
skip those once their base passes. After each batch I click Make the zip on the page and send the zip to Dutchy in
a Discord direct message.
```

## Probe run

In the builder page, tick **Probe run**, then click Run. Leave Creo alone while it tries P01a and P01b, then checks the unfinished revolve (P02a) and hole (P03a) routes. Send `probe-results.json` from the working folder. It records each command and check, including failures, and continues to the next step. These commands have never been tried in Creo; the first run tells us which ones need correcting. Normal runs guard each step and stop a recipe if its check fails.

## Build the assemblies

1. Build the required part files with the trails (or by hand). Keep the `.prt` files in one public working folder with `build_creo.html` and your own `creojs.js`.
2. In Creo, select that parts folder with **File → Manage Session → Select Working Directory**, then open `build_creo.html` in Creo's browser.
3. Choose an A-family run in the Run selector and press **Run**. A missing file reports, for example, `needs p01a.prt; build it first`. Build it in this folder and retry.
4. Pick the working folder on the page, make the zip and send the zip. It contains the saved assemblies, STEP exports and check results.

The generic route places fixed components at the answer key's millimeter translations and rotations; it does not create mechanism joints, motion limits or configuration relationships. Those checks remain explicitly unverified. Paths such as `Pair1/Pin` are flattened unless `levels` requires a hierarchy; in that case intermediate assemblies use identity transforms and leaves keep their root-frame transforms. Intermediate assemblies are saved in the working folder and included in the zip with the native assembly.

A11–A26 have placement keys. A12, A13, A15, A17 and A25 need p02a.prt, the full ring, which its trail file makes (`P02a-trail.txt`). A25b and A25c also need a part suppressed by hand; the page says how. A01–A10 lack instance answer keys and stay blocked. A19c and A23b retain their Creo capability blockers. Suppressed instances currently report not scripted. Other keyed designs build fixed geometry from existing parts, subject to these limitations and the existing checks.

`AssembleComponent` is covered by the probe. `pfcMatrix3D.Set`, `pfcTransform3D.Create`, `pfcComponentConstraint.Create(ASM_CONSTRAINT_FIX)`, `pfcComponentConstraints.Append` and `SetConstraints` are unconfirmed on a real Creo installation. The probe's builder_api inventory includes the new method names, including Set and Append. The placement/fix route needs real Creo verification before relying on it. PTC's public pfc reference was unavailable from the build environment; no vendor code is included.

## Small changed copies (V01 to V05)

The builder can copy a part you already have, make one change, check it and save it under its own name. Your part is not changed.

1. Put `p01a.prt`, `p03a.prt`, `p04a.prt` and `p05a.prt` from the trail run in one working folder with `build_creo.html` and your own `creojs.js`.
2. In Creo, select that folder with **File → Manage Session → Select Working Directory**, then open `build_creo.html` in Creo's browser.
3. In **Only these designs**, type `V01a V01b V02a V02b V03a V03b V04a V04b V05a V05b`, or only the ones you want. Click **Run**.
4. Make the zip and send it. A missing part only skips its own copies: `needs p03a.prt from the trail run`.

| Copy | Made from | The one change | Volume (mm³) | Faces | cadmpeg open item |
|---|---|---|---|---|---|
| V01a | P01a | extrude depth 10 to 14 mm | 20·30·14 = 8400 | 6 | DE-52 |
| V01b | P01a | extrude depth 10 to 17.5 mm | 20·30·17.5 = 10500 | 6 | DE-52 |
| V02a | P03a | hole moved 3 mm along X | 6000 − π·2.5²·10 = 5803.65, as P03a | 7 or 8 | DE-55 |
| V02b | P03a | hole moved 4 mm along Y | 5803.65, as P03a | 7 or 8 | DE-55 |
| V03a | P03a | hole suppressed | 6000 | 6 | DE-56 |
| V03b | P03a | hole suppressed, then resumed | 5803.65, as P03a | 7 or 8 | DE-56 |
| V04a | P04a | round radius 2 to 4 mm | 6000 − (4² − π·4²/4)·10 = 5965.66 | 7 | DE-40, DE-53 |
| V04b | P05a | chamfer distance 1 to 2 mm | 6000 − 2²/2·20 = 5960 | 7 | DE-53 |
| V05a | P04a | round suppressed | 6000 | 6 | DE-41, DE-53 |
| V05b | P05a | chamfer suppressed | 6000 | 6 | DE-53 |

A round hole counts as one face, or as two if Creo splits the cylinder in halves. Every copy except V03a, V05a and V05b must also have as many faces as its source.

The builder finds a dimension by its feature and its present value. If none or several match, it stops that copy and lists the feature's dimensions. It never guesses. A copy with the same volume as its source fails with `the change did nothing`. V02 and V03b keep the volume on purpose: V02 is checked by its center of gravity, which moves 0.1015 mm (a) or 0.1353 mm (b) away from the hole, and V03b is measured once while the hole is suppressed.

**V02 tries both hole offsets.** In P03a the hole is 0 mm from both reference planes, so the value alone cannot tell them apart. The builder changes one at a time in the copy, keeps the one that moves the center of gravity along the wanted axis, and sets the other back to 0. If neither fits, it stops with the list of dimensions. Send that list: it has the names we need.

`results.json` and the log give each copy's source part and its change, also for a copy that was skipped or failed.

Calls the probe has made on a real Creo: `CopyAndRetrieve`, `Save`, `GetMassProperty` (volume), `ExportIntf3D`, and `ListFeaturesByType` without a feature type. Still unproven on a real Creo for these copies:

- finding things: `RetrieveModel`, `ListFeaturesByType` with a feature type, `Feature.ListSubItems`, `Dimension.Symbol`, `ListItems` for faces;
- changing things: setting `Dimension.DimValue`, `Solid.Regenerate`, `Feature.CreateSuppressOp`, `Feature.CreateResumeOp`, `pfcFeatureOperations`, `Solid.ExecuteFeatureOps`;
- checking things: `Feature.Status`, `MassProperty.GravityCenter`, `GeomOutline`.

No copy needs a new feature or a new edge pick. The probe's `builder_api` check now looks up the new method names.
