# FamiGen ← Claude 3D Builds

`famigen_import_3d_build` turns a design made in Claude's **3D Builds** artifact into a
FamiGen family (`docs/famigen-ai.md`). It reads the design's own text, not a mesh.

Code: `lib/FamilyGen/partdown_import.py` (pure Python, IronPython-safe) ·
tool spec: `lib/core/tools/families.py` · test: `python lite_guard/test_famigen_3d_build.py`.

## One call, and updates without the text

`famigen_build_3d_design` (write tool, `dry_run`) = the conversion below + the build + the load
into the project, when nothing needs a decision (`ready`: no `unconverted`, no
`void_conflicts`, sizes match). Otherwise it builds nothing and returns the report.

Every import keeps the design text with its proposal (`design` in the proposal file, up to
400,000 characters). Both tools take `proposal_id` in place of `files`: the design is
converted again with the options of that import, `values` laid over the earlier ones, and the
answer is the short one (size, `ready`, problems only). A changed size costs about 30 tokens
of arguments, not the whole design again. The family name stays, so the build is loaded over
the family in the project and placed instances update. `famigen_patch_family` carries the
design to its new proposal; a re-conversion starts from the design, so those edits are not
in it (`patches_dropped`).

`send_code_to_revit` refuses code that creates a DirectShape or imports a solid
(`core/code_guard.py`, test `lite_guard/test_code_guard.py`): an AI app built designs that way and
nobody could edit them (2026-12-25).

## Why text, not STL / STEP

A 3D Builds design is a set of text files in the *Partdown* language
(`project/main.asm.txt`, `project/*.part.txt`). An STL export is triangles: in Revit it
becomes one imported lump with no parameters, no materials per part and no clean edges.
The text still knows every sketch, size, param, material and joint, so each feature maps to
the Revit form a family author would have drawn by hand.

| Partdown | FamiGen form |
|----------|--------------|
| `extrude(sketch, h)` (`down`, `both`, `from`) | Extrusion on `sketch_plane_x/y/z` |
| `rect` (with `corner`), `circle`, `slot`, `polygon`, `ngon`, `ellipse`, `path(line, arc)` | profile of Line / Arc3P / Circle / Ellipse segments (arcs stay arcs) |
| shape `-` shape, through `hole(...)` / `cut(...)` of a parallel extrude | `inner_loops` of that Extrusion (no void) |
| blind `hole` / `cut(depth:)`, counterbore | void Cylinder / void Extrusion (`is_solid: false`) |
| `revolve(sketch, axis:)` (full turn), `cut(sketch, axis:)` | Revolution (solid / void) |
| `tube(along:, d:, bend:, wall:)`, `spline`, `helix` | Tube (`bend_radius`, `wall`, `smooth`) |
| `loft([a, b])` of two parallel outlines | Blend |
| `shell(open:, wall:)` of one plain extrude | void Extrusion inset by the wall |
| `repeat` / `spin` / `mirror` of features, `row` / `grid` / `ring` / `mirrored` points | copies written out |
| `param` | family parameter (name = its label; value in mm, degrees or a count) |
| `material` + `color` | `materials[]` (a default shading colour when the part gives none) |
| part title | `subcategory` of its forms |
| `use` + `joint` (`fixed`, `revolute`, `prismatic`, … with `at:`, `same_way:`) | every part placed in family coordinates |

## Parameters: always complete

`lib/FamilyGen/param_complete.py` runs after the conversion (no AI; switch it
off with `complete_parameters: false`). The result lists it under `parameters`.

| Added | How |
|-------|-----|
| Family origin | geometry moved so the footprint centre is on the origin and the base on Ref. Level (`origin_shift_mm`) |
| Category sizes | every required size of the category's profile (`docs/famigen-param-profiles.md`: Width / Depth / Height, Length, Diameter …) with the measured overall value |
| Driven, not loose | planes `Size Left/Right`, `Size Front/Back`, `Size Top` + one labelled dimension per size (Height from `Ref. Level`) |
| Face locks | only on a main-body Extrusion (≥ 50 % of the overall size) with a flat face on the outer plane. `sizes[].resizes` names the parts; a size with a `note` is measured and dimensioned but moves no part yet |
| Design parameters | every `param` of the design, by its label. One whose name is a profile name with another value is renamed after its part (`Width` of the top → `Table top Width`) |
| Identity | `Description` (design title), `Model`, `Manufacturer`, `Type Comments`, `URL` always listed; values from `identity` |
| Materials | one `<name> Material` type parameter per material (added by the builder) |

**Size variants**: `values: {"Leg length": 600}` converts the design again with that design
parameter changed. The design text is the parametric model, so the variant is exact; design
parameters are data in the family (they do not stretch it — `parameter_effects[]` says what
each one would move, for wiring by hand or by the AI).

The AI-side recipe is the skill `lib/Intelligence/skills/3d-build-to-revit.md`
("build it to Revit").

## Parts as nested families

`lib/FamilyGen/nested.py` · builder: `create_family` in `FamilyGen/builder.py` ·
tests: `lite_guard/test_famigen_builder.py` (`NestedTests`), `lite_guard/test_famigen_3d_build.py`.

For an assembly the tool sets `"nested": true` (switch off with `nested: false`). The family
JSON stays **flat** — every form in host coordinates — so the validator, the preview and
FamiGen Studio are unchanged. Each form only carries
`"component": {"name", "instance", "origin"}`, and `components[]` holds each part's own data.

| 3D Builds *Parts* list | In Revit |
|---|---|
| a part | one nested family `<family> - <part>` saved under `<family> parts\`, marked Shared |
| `× 4` (copies, or the same part used 4 times) | one nested family, 4 instances |
| size | `Width` / `Depth` / `Height` of that nested family, with planes and dimensions |
| material | the part's material and its `<name> Material` parameter |
| process (`made by saw then bend`) | `Type Comments` = "Made by saw then bend" |
| bought part, `designation` | `Type Comments` = "Bought part", `Model` = the designation |
| the part's `param`s | parameters of the nested family |

Instances are placed **by translation only**: the part's orientation is built into its
nested family, and a copy of the same part turned another way becomes a second family
(`Leg 2`). So no instance rotation has to be right in Revit. A void sits inside its own
nested family and cuts only its own part, as in 3D Builds (`void_conflicts` is then empty).
If a nested family cannot be built, loaded or placed, its forms are built in the host
family instead and the report says so — the family is never left incomplete.

## Fillet, chamfer, sweep, sub-assemblies

| Partdown | FamiGen forms | Limits |
|---|---|---|
| `fillet / chamfer(edges(body, vertical), r)` | no new form: the Extrusion's **outline** gets the arcs / bevels | extrudes along Z; corners between two lines |
| `fillet / chamfer(edges(body.top, body.sides), r)` — also `bottom`, `start`, `end`, any end face, or `edges(body.top)` | two **void Sweeps** along that end's outline (a sweep path must be open, so it is cut in two mid-side); section = the waste corner | extrudes only; under `min_feature_mm` it is left out and listed in `simplified[]` |
| `fillet / chamfer(edges(body), r)` | both of the above (rounded outline + both rims) | cut-out corners stay sharp (noted) |
| `sweep(sketch, along: [points], bend: r)` | one **Sweep** (`profile_local`), path = Lines + an Arc3P of radius `r` at each corner; a hollow section adds a void Sweep | the path must lie in one plane, square to X, Y or Z after placement |
| `sweep(..., bend: 0)` on a path that ends at its start | two open Sweeps with mitred corners | — |
| `sweep(sketch, along: spline(points))` | Sweep along a Spline through the same points | Revit draws its own curve through them (noted) |
| a straight `sweep` | Extrusion | — |
| `fillet / chamfer` on a `revolve` — `edges(body.top, body.sides)`, `bottom`, or `edges(body)` | no new form: the **half section** of the Revolution gets the arc / bevel | corners between two lines; a point on the axis is no edge |
| `sweep(sketch, along: helix(pitch:, turns:))`, rectangular section | a stack of short **twisted Blends** (22.5° each or less) between flat ring sectors | sketch on a plane through the axis; rectangle square to the axis and lower than the pitch; up to 240 pieces |
| the same with a round section | a **Tube** along the helix | — |
| `revolve(..., angle: 90 deg)` | Revolution with `start_angle` 0 and `end_angle`, drawn on the sketch's own plane | the sketch plane must be square to X, Y or Z after placement |
| a cut-out drawn in the same sketch (`rect(...) - rect(...)`) | `edges(body, vertical)` rounds its corners too; a rim fillet / chamfer follows it too | a hole cut by a later feature is not one of the body's edges, as in 3D Builds |
| `chamfer(edges(a.top, a.sides), [3 mm, 7 mm], along: a.top)` | the same void Sweeps with an uneven section | end rims of extrudes |
| `extrude(sketch, to: lid.bottom)` | Extrusion up to that face | one flat face square to the extrude |
| `thread(...)` | left out: the plain rod or hole stays, and `simplified[]` lists it with `thread_pitch_mm` | — |
| `tube(along: helix(turns: [..], pitch: [..]))` | Tube along a helix whose pitch changes | — |
| `use arm = assembly("arm.asm")` | its parts are placed by its own joints, then the whole by the outer joint (`arm.post.foot`); each part is a nested family named `arm.post` | up to 8 levels; no options on `assembly(...)` |

Still reported, not guessed: a fillet or chamfer on a loft, tube or between two
features (`edges(foot.top, wall, concave)`), `between:`, `near:`, variable or uneven sizes,
`vertical` edges of an extrude that does not run along Z; `sweep(to:)`, `sweep(guide:)`,
a non-flat path, a helix with another section or a changing pitch; STEP / STL assemblies.

Revit has no helical form. A twisted Blend is flat on top and bottom and ruled on its
sides, so a screw blade is exact at each piece's two levels and within a fraction of a
millimetre between them; it is many forms (52 for a 3-turn blade), so use it where the
screw matters. Each Blend's loops start at the vertex the builder pairs correctly.

The rim void reaches up to 1 mm past the two faces it trims, so no sliver is left. In a
nested family (the default) it can only cut its own part. In one flat family
(`nested: false`) it is listed in `void_conflicts[]` when another part touches that rim.

`FamilyGen/preview_mesh.py` now carries a local Sweep / SweptBlend section along the path
without twisting and stretches it in the mitre plane at a corner (before, a path that passed
through vertical flipped its section in the preview). Paths in a horizontal plane look as before.
A Blend whose two loops have the same number of edges is now drawn edge to edge, with the
vertices paired as the builder pairs them (before, both loops were resampled evenly, which
cut the corners); other Blends are drawn as before.

## What it does not convert

Reported in `unconverted[]` with the part, the feature name, the reason and what to model
instead — never guessed, never dropped silently:

- `rib`, `flange`, `draft`, `sculpt`, `skin`, `sew`, `thicken`, `fill`, `lip`, `split`,
  `cut(where:)`, `extrude(wrap:)`, and the fillet / chamfer / sweep cases listed above.
- Mirrored parts, imported STEP / STL parts and assemblies, closed joint loops (`close`).
- An outline that ends up **tilted** (not square to X, Y or Z) after its joint. A round one
  still becomes a Cylinder; others are reported (FamiGen sketches are axis-aligned).
- `keep` constraints are not solved: guessed points (`~`) are used as written.
- Holes, pockets and rim fillets / chamfers under `min_feature_mm` (default 5) are left out on purpose and listed in
  `simplified[]`; parts smaller than 4 × that value show at Fine detail only.

A Revit void cuts **every** solid it overlaps; a Partdown cut only its own part. A void that
would also cut a part of another component is listed in `void_conflicts[]` (in the sample,
the tray's cup recess would cut the cup's base) — fix it with `famigen_patch_family`.

There is no mesh fallback: a design that is mostly organic (`sculpt`) is better rebuilt
from its overall sizes.

## Workflow for the AI client

1. Read the design's text files from the artifact (`project/main.asm.txt`, every
   `project/*.part.txt`) and pass them as `files`. Pass the overall size from the 3D Builds
   check as `expect_size_mm` to have it compared.
2. The tool validates the family, stores a **proposal** and returns `proposal_id`,
   `size_mm`, `unconverted[]`, `simplified[]`, `void_conflicts[]`, `parameter_effects[]`. Nothing is built and
   Revit is not touched; no open project is needed.
3. Add what matters from `unconverted[]`, the real `family_category` and the `concept`
   with `famigen_patch_family` (`proposal_id`) — small edits, the family JSON is never
   resent. With FamiGen Studio open the patched proposal shows there.
4. The category sizes are already parameters with planes and dimensions (see above). For
   another size of the design, call the tool again with `values`.
5. After the user approves: `famigen_create_family` with the last `proposal_id`.

## How it was checked

The plane, face and joint conventions were measured against the 3D Builds kernel
(2026-12-25) on the designs in `dev/fixtures/3d_builds/`: a windmill (octagon base, lofted
tower, crossed tilted rods, closed bent rail), a side table (8 parts; revolved
legs, bent rod, swinging tray on a revolute joint, shelled cup) and a probe (xz / yz
sketches, face sketches, side holes, hole grid, mirror, loft, `same_way`, revolute and
prismatic joints, frames without `x:`). Every part's bounding box matches the kernel's
within 0.5 mm; the test keeps those figures.

Fillets, chamfers, sweeps, helices and the sub-assembly (`bracket`, `edges`, `screw`, `more`) are checked harder:
the kernel was asked whether 280 points per part are inside or outside the part
(`probe.tsv`, points 0.5 mm or more from the surface), and `dev/famigen_probe.py` asks the
converted family the same (solid forms minus void forms, from the shared preview meshes).
All of them agree (about 5,400 points); with the rim voids taken out the check fails, as it should.

## Built in Revit (2026.5, 2026-12-25)

The designs in `dev/fixtures/3d_builds/` were converted and built with `famigen_create_family`
into a scratch folder (nothing loaded into a project).

| Design | Flat family | Nested |
|---|---|---|
| windmill | 34 of 34 forms, 27 s | (one part) |
| probe | 12 of 12, 24 s | built, 4 part families, 77 s |
| side_table | 31 of 31, 3 locked faces, 25 s | not run |
| edges | built; the rim void Sweeps refused | built, 95 s |
| bracket | built; the rim void Sweeps refused | built, over 120 s |
| more | built, over 120 s (report lost) | built, about 6 min |
| screw (105 forms) | not run | not run |

Found and fixed: **every Blend failed** (`internal error code 1`) because both loops were on
the sketch plane, and the offsets were set as `BaseOffset` (the property is `BottomOffset`).
The top loop is now built at its real height.

Long builds: at first the server answered `still_running` after 120 s and the report was
lost while Revit went on. Now `famigen_create_family` and `famigen_build_3d_design` are
`server._LONG_WRITE_TOOLS` (the server waits up to 30 min) and `bridge.LONG_TOOLS`: the bridge
answers within 90 s, with the result or with a `job_id` that `t3lab_job` reads; the command
line waits for the answer. Test: `python lite_guard/test_long_builds.py`.

Still open:
- A rim fillet / chamfer (void Sweep along an end outline) is refused by `NewSweep`:
  "One of the conditions for the inputs was not satisfied". The family is built without it
  (sharp rim) and the form is listed in `skipped`.
- A nested build is slow: each part is its own family document (15-40 s each).
- Not looked at in a project yet: which `Size` plane moves when Width or Depth changes, how a
  locked outline with rounded corners stretches, the helix Blends of the screw.
