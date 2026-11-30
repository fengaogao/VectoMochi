# Two-page fidelity workflow

Use this for image reconstruction. The default pair is an editable native-vector slide followed by its source-icon fidelity copy. An explicit user request for one page, pure vectors only, or a different treatment overrides this default. Existing diagram photos/data imagery must be declared separately; the pure-vector pair helpers deliberately reject a source page containing pictures.

## 1. Plan and build the vector page

Inventory complex icons before drawing: robots, people, buildings, devices and repeated illustrations. Record source pixel bounds and intended native target names. Inspect local details rather than substituting a familiar generic icon. For repeated symbols, check whether the source changes pose, face, clothing or proportions; reuse only matching instances. Match the source as far as practical with native paths. Keep labels/formulas and connectors outside icon groups.

Use unique names for each top-level native icon group, or list all its component names. SVG group IDs may not survive as native groups: inspect the actual shape names or the source-to-object mapping. Replacement targets must be contiguous in paint order; if interleaved with unrelated objects, group/reorganize the icon in the vector drawing before review. Never delete by a broad rectangle or cover a wrong icon with an opaque white shape.

## 2. Render and compare

Export the actual native slide in the selected editor at the source aspect ratio. Inspect both the original and render at normal size, then enlarge every complex icon. A render of the authored SVG alone is insufficient. Compare:

- Overall layout, readable text/formulas, arrow endpoints and hierarchy.
- Icon silhouette, body/head proportions, pose, face, color blocks, outline weight and small details.
- Repeated icons for consistency with their corresponding source instances.

Fix layout/text/connection errors and straightforward vector geometry errors before making the copy. Refresh the native preview after changes. Do not declare a match because two icons share a semantic category. The current agent makes visual decisions; the helper performs no automatic image recognition and no similarity score is an acceptance criterion.

Create a UTF-8 manifest. Coordinates use the actual EXIF-oriented original image dimensions, not the resized image displayed in chat. `target_bbox` uses slide `view_box` units; it defaults to the proportional source rectangle when omitted. Use the actual render location if the reconstruction moved an icon.

```json
{
  "schema_version": 1,
  "source_image": "original.png",
  "vector_preview": "native-page-1.png",
  "view_box": [0, 0, 1969, 799],
  "slide_index": 1,
  "review": {"layout": "pass", "text": "pass", "connections": "pass"},
  "icons": [
    {
      "id": "robot-main",
      "source_bbox": [530, 139, 111, 134],
      "target_bbox": [530, 139, 111, 134],
      "target_names": ["robot-main-head", "robot-main-body"],
      "decision": "replace_raster",
      "comparison": "mismatch",
      "observation": "The native body is rectangular; the source shoulders are curved.",
      "background_reviewed": true,
      "contains_diagram_text": false,
      "allowed_icon_text": []
    }
  ]
}
```

Example coordinates and names are illustrative; measure and inspect each real input. Register all complex icons, including matching ones. Use `decision: pending` while inspecting, `refine_vector` while fixing, `keep_vector` with `comparison: match` for a reviewed match, or `replace_raster` with `comparison: mismatch` for remaining differences. Every icon needs a concrete observation. Keep overall review fields pending until actually checked.

Run with the skill's configured Python executable:

```text
python scripts/fidelity.py prepare --manifest fidelity-manifest.json --output-dir review
```

This produces `overall-comparison.png`, `icon-comparison.png`, exact original-pixel PNG crops, and `prepared-fidelity.json`. Inspect these boards and, for small details, full-resolution source/render crops. Update decisions and run prepare again. `ready_for_apply` must be true before application. The script does not know whether every icon was inventoried; the agent is responsible for completeness and truthful review fields. It verifies hashes so changed source/preview/manifest/crop files require preparation again.

## 3. Crop quality and replacement boundaries

Crop directly from the highest-resolution original file. Do not capture the chat thumbnail, redraw the crop with image generation, upscale it as a fidelity fix, or rasterize a whole panel. Crop tightly with enough antialiasing margin; exclude captions, formulas, arrows, unrelated decorations and neighboring objects. Embedded decorative lettering such as HOTEL is permitted only when explicitly listed in `allowed_icon_text`; the helper checks exact removed native text against this list. Never use this allowance to rasterize diagram labels.

Preserve original RGB pixels and existing alpha. A rectangular crop is acceptable only where its background blends with the destination. On a gradient, patterned background, or where shapes cross behind the icon, use a separately prepared, visually verified alpha mask if reliable extraction is possible. Supply its path as `alpha_mask`; it must be a grayscale PNG exactly the crop's pixel dimensions (white keeps, black removes). Never globally remove all white pixels: robots' faces, highlights and eye whites must remain. Check edge halos and thin outlines. If accurate separation is unavailable, refine the vector or retain and disclose the mismatch; do not silently insert a visible background block.

The helper fits the crop proportionally within `target_bbox`, never stretches it. Verify size/alignment in the final render. It removes the named native icon only on the duplicate, inserts the crop at that icon's paint position and retains all other shapes. The first page is not patched. For overlapping regions, inspect the final composite carefully.

## 4. Create the second slide

For a completed live session:

```text
python scripts/fidelity.py apply-live --prepared review/prepared-fidelity.json --session <session_dir>
```

The helper attaches only to the exact already-open document recorded by that session, in the previously selected editor. It duplicates the reviewed slide immediately after it and applies the registered crops. It neither saves the presentation nor starts/switches applications. It exports both native page previews and a report into the session directory. Leave the document open for manual saving. If the chosen editor cannot perform this operation, report the specific failure; do not silently switch applications.

For an explicitly selected file-only workflow:

```text
python scripts/fidelity.py apply-file --prepared review/prepared-fidelity.json --input-pptx vector.pptx --output-pptx vector-and-fidelity.pptx
```

The input file remains unchanged. Output must be a new path. This route copies the native shape tree, replaces registered icons and writes a structural report next to the new PPTX. Open/render both output slides in the selected editor before visual acceptance. No live drawing claim applies to file-only creation. Existing slides after the source are preserved and shift by one index.

Both routes reject missing/ambiguous target names, noncontiguous icon parts, unapproved removed text, pictures on the supposed pure-vector page, animated source pages and a second fidelity copy for the same slide. A failure after duplication may leave a named incomplete copy: inspect it, fix the cause and remove only that task-owned partial copy before retrying. Never delete another user slide. With zero replacements the duplicate is still created and stays vector-only.

## 5. Accept and deliver

Structural success returns `needs_final_visual_review`, not visual completion. Inspect native renders of both pages. Confirm:

1. Page 1 is unchanged by second-page creation, has zero pictures, and retains editable text and geometry.
2. Page 2 contains exactly the registered local crops; other text and shapes remain editable. Compare replaced regions with the source at magnified scale and inspect the whole slide for seams, overlap and alignment.
3. All layout, text, formula and arrow checks still pass. A crop cannot excuse a non-icon discrepancy.

Record `final-visual-review.json` next to the report with the checked page preview paths, `status: pass` or `needs_revision`, replaced icon IDs, remaining differences and a brief observation per replaced region. The agent writes this after actual inspection; do not automatically manufacture a pass from structural counts. If changes are needed, inspect/edit the task-owned duplicate and rerender; do not apply blindly to create another duplicate.

Deliver page 1 as “可编辑矢量版” and page 2 as “原图图例保真版（局部位图混合）”; state which icons remain images and any unresolved differences. If all icons matched, say the second page is an identical vector copy with no raster patches. Do not add version labels over the supplied artwork; use slide names, the report and the delivery message.
