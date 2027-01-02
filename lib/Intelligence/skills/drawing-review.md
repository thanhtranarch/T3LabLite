---
name: drawing-review
description: Finish a drawing - find what a view lacks, why each dimension is there, fix overlapping and misaligned annotations
triggers: review drawing, check drawing, kiem tra ban ve, ra soat ban ve, hoan thien ban ve, ban ve thieu gi, thieu thong tin, chong lan, de len nhau, can chu, align text, text lech, dim de len nhau, tag de len nhau, overlap, tai sao dim, ban ve dep hon, don ban ve, finish drawing, drawing qa
agents: revit_action, qa_check, general
tools: review_drawing, tidy_annotations, auto_dimension, tag_elements, tag_all_rooms, tag_all_walls, move_elements, export_image, revit_list_views
standard: project
---
# Drawing review (T3Lab)

A drawing is finished when a person can build or check from it without asking. `review_drawing`
measures that; you never judge a view "looks fine" from its name or a count of elements.

## 1. Measure first
1. `review_drawing` on the view(s) (default: active view). Read `findings`: four counts.
2. The office has views it already issued? Pass 2 to 5 of them as `reference_view_ids` (same
   kind: plans for a plan). The tool then asks for what those views carry, and each finding says
   `basis: learned from N reference view(s)`. Without them the basis is `default`: say so.
3. Project BEP / drawing standard in the knowledge base wins over both.

## 2. What is missing - `missing`
Each row has `why` (the reason in plain words) and `fix` (the tool). Report them as they are:
"6 of 10 doors have no tag: they cannot be found in the door schedule".
- `grids_not_dimensioned`, `levels_not_dimensioned`, `no_dimensions` -> `auto_dimension` (`dry_run` first).
- `doors_not_tagged`, `windows_not_tagged` -> `tag_elements`; `rooms_not_tagged` -> `tag_all_rooms`.
- `no_grids`, `not_on_sheet`: tell the user; do not create grids or sheets on your own.
The tool does not know what the drawing is for. Ask once when it matters: a fire plan needs
different information from a setting-out plan.

## 3. Why a dimension is there - `dimension_strings`
Every string has a `purpose`. From the building outward, a plan reads:
| Order | Purpose | Answers |
|---|---|---|
| 1 (nearest) | `openings` / `wall` | where doors, windows and wall faces sit - for the builder |
| 2 | `grid` | the structural module every trade sets out from |
| 3 (outermost) | `overall` | total size; the inner strings must add up to it |
Sections and elevations: `level` (storey heights) replaces the wall strings.
A string whose purpose you cannot name is a candidate to delete, not to keep "just in case".
Do not add a dimension that repeats one already readable on the same view.

## 4. Placement - `overlaps`, `near_aligned`, `dimension_problems`
Lengths are paper mm. `move_elements` takes metres of model: metres = paper mm x scale / 1000.
- `overlaps` and `near_aligned`: `tidy_annotations(dry_run=true)` shows the moves, the same call
  without `dry_run` applies them in one undo and returns `before` / `after`. It moves tags, text
  notes and symbols; it never moves a dimension. `fix=["align"]` or `["overlaps"]` does one only.
- `cannot_clear`: overlaps between two dimension texts. Those boxes are estimated: look at
  `export_image`, then tell the user which strings to adjust; do not guess a move.
- After any fix: `review_drawing` again, then `export_image` of the view and look at it. The counts
  say what the rules see; the picture says what the reader of the drawing sees.
- One element by hand: `move_elements` (metres of model = paper mm x scale / 1000).
- `strings_too_close` (< 6 mm), `uneven_string_spacing`: strings of one stack sit 8 to 10 mm apart,
  every gap equal. `string_order`: swap so detail is inside and overall outside.
- `segment_too_short_for_text`: the text cannot fit at this scale. Say it; the fix is a leader or
  a larger-scale detail view, both by hand today.
- `zero_segment`, `duplicate_dimension`: ask before deleting.
Order of work: add what is missing, then clear overlaps, then align. Adding tags creates new
overlaps, so the other order wastes moves.

## 5. Check again, then report
Run `review_drawing` again after the edits. Report per view: the four counts before and after,
what you changed, what is left and why (needs a person, needs a larger scale, estimated box).
Only four zeros may be called clean. Never say "the drawing is complete": the tool checks
dimensions, tags, sheet placement, clashes and alignment - not line weights, hatches, notes'
wording, view range or code compliance.
