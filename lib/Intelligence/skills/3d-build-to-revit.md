---
name: 3d-build-to-revit
description: Chuyển một thiết kế Claude 3D Builds (artifact 3D) thành Revit family bằng form gốc, đủ parameter, qua FamiGen
triggers: 3d build, 3d builds, 3d builder, build it to revit, build to revit, import to revit, chuyen sang revit, dua vao revit, tao family tu 3d, artifact to family, partdown, 3d model to family, convert 3d to family
agents: modeling, revit_action, general
tools: famigen_build_3d_design, famigen_import_3d_build, famigen_patch_family, famigen_validate_family, famigen_create_family, famigen_get_studio_state
---
# 3D Builds → Revit family (T3Lab FamiGen)

Use this when the user has a design in Claude's **3D Builds** artifact and says "build it to Revit",
"import to Revit", "make a family from this".

## Fast path (use it first)
`famigen_build_3d_design` with `files`, `category`, `expect_size_mm`: converts, builds the
family and loads it into the project in ONE call when nothing needs a decision. If it
answers `built: false`, continue from step 3 below with its `proposal_id`.
Later change or another size: the same tool with `proposal_id` + `values` — never resend
`files`. The family name stays, so the family in the project is replaced and every placed
instance updates.

## Steps
1. Take the design's own text files: `project/main.asm.txt` (or `main.part.txt`) and every
   `project/*.part.txt`. Do NOT export STL / STEP and do NOT redraw the shape by hand.
2. Call `famigen_import_3d_build` ONCE with:
   - `files`: `{file name: text}`;
   - `category`: the real Revit category (Furniture, Lighting Fixture, Plumbing Fixture …) — it
     decides which sizes the family gets. Only use Generic Model when nothing fits;
   - `identity`: Description / Model / Manufacturer / URL when the user gave them;
   - `expect_size_mm`: the overall size from the 3D Builds check, to have it compared.
3. Read the result before anything else:
   - `size_check.match` false → stop and tell the user the sizes differ;
   - `unconverted[]` → add what is visible with `famigen_patch_family` (use the `advice`); small
     edge rounds can stay out — say so;
   - `void_conflicts[]` → check each one, fix with `famigen_patch_family`;
   - `parameters.sizes[]` → the category sizes (Width / Depth / Height …) are already parameters
     with reference planes and labelled dimensions. A row with a `note` is measured but resizes
     no part yet: tell the user, do not claim it flexes.
4. Tell the user in 3–5 lines: size, number of parts, parameters added, what was left out.
5. After the user says yes: `famigen_create_family` with the last `proposal_id`.

## Parts = nested families
An assembly is imported with `nested: true` by default: every part of the design becomes its
own nested family (its sizes, material parameter, design parameters, `Type Comments` =
how it is made, `Model` = its order designation), marked Shared so it schedules on its own,
and placed once per copy in the host family. `nested_families[]` lists them with counts —
show that list to the user (it is the 3D Builds *Parts* list). Pass `nested: false` only when
the user wants one single family.

## Edges, sweeps, sub-assemblies
Fillets and chamfers of an extrude or a revolve, sweeps along a flat path or a helix
(rectangle or circle) and assemblies inside assemblies are converted. A helical blade is many
short Blends: tell the user the count from `notes`. A rim fillet or chamfer smaller than
`min_feature_mm` (default 5) is left out and listed in `simplified[]`: pass
`min_feature_mm: 0` only when the user wants every edge break in the family. Anything else
of these is in `unconverted[]` with its reason.

## Rules
- Native forms only. Never build the design with `send_code_to_revit`, a DirectShape, or an
  STL / SAT / STEP import: that is a hard lump the user cannot edit (the server refuses it).
- A shape edit of a family already in the project: `famigen_patch_family` on its last
  `proposal_id`, then `famigen_create_family` (`load_into_project: true`) with the SAME
  family name. It is loaded over the old one, so every placed instance updates.
- Never resend the family JSON: every edit is a `famigen_patch_family` on the `proposal_id`.
- Another size (e.g. "make it 700 wide") = `proposal_id` + `values: {"<design parameter>": 700}`
  on `famigen_build_3d_design` (or `famigen_import_3d_build`), without `files`. The design
  text is the parametric model, so the new family is exact. Do not stretch the old one by
  hand. Edits made with `famigen_patch_family` are not carried into a re-conversion
  (`patches_dropped`): apply them again.
- Parameters must be complete: the category sizes, the design's own parameters, one material
  parameter per material (added by the builder), Description / Model / Manufacturer / Type
  Comments / URL. If `parameters.all` misses something the user asked for, add it with
  `famigen_patch_family`.
- An answer with `still_running` + `job_id` means Revit is still building (many parts take
  minutes): do NOT call again. Read the answer with
  `t3lab_job(action="result", job_id=...)` every 30-60 s until it is there.
- `skipped` in the build answer = forms Revit refused (often a rim fillet): tell the user.
- Never say the family was created until `famigen_create_family` returned success.
