---
name: vectomochi
description: "作者：fengao。图片转可编辑矢量PPT，支持微软PowerPoint和WPS PPT，无需配置API，依靠所用智能体的多模态模型进行识图。"
---

# VectoMochi

Use the model serving this conversation to read images and design geometry. Recognition stays in the conversation; local helpers create native objects. No additional recognition service, key, fixed model or subprocess agent is needed.

## Default image reconstruction: two versions

For an image-to-PPT task, produce two adjacent slides by default unless the user requests a different scope:

1. **Editable vector version**: reconstruct the diagram with native shapes and live text. Match each source icon's silhouette, proportions, face, colors and details; a generic robot/person with the same meaning is not a visual match. Reuse geometry only for genuinely identical source icons. Preserve this page when making the second version.
2. **Source-icon fidelity version**: duplicate the first page, then replace only clearly mismatched complex icons with tightly cropped original pixels. Keep labels, formulas, arrows, frames and other vector objects editable. This is a mixed vector/bitmap page, not a fully editable vector page. If no icons require replacement, retain the identical duplicate and report zero patches.

During planning, inventory complex/repeated icons and give their native components stable names. After native rendering, compare the whole figure and enlarged icon regions against the original. Correct layout, text and connector errors in vectors first; refine simple icon errors directly. Use the source-backed second page for remaining illustration differences. Object counts and valid SVG do not establish visual fidelity.

Read [visual fidelity and local replacement](references/visual-fidelity.md) before drawing image jobs. It defines the mandatory review manifest, exact native target mapping, crop/background handling, two-page creation and final visual checks. Use `scripts/fidelity.py`; its checks assist review but do not perform vision inference or replace the agent's inspection.

## Choose the drawing application

For each new invocation that draws a PPT, ask the user to choose before starting an application:

1. 微软 PowerPoint
2. WPS PPT

Use a concise choice question and wait for the answer. If the user already explicitly names one editor in the current task, that is their selection; do not ask again. Reuse that choice within the same ongoing drawing. Do not infer a new task's choice from a previous unrelated drawing, registry availability or the active window. Never fall back from the selected editor to the other one without asking.

Translate choice 1 to --host-application powerpoint and choice 2 to --host-application wps. Scripts return needs_host_selection and start no application when the choice is missing. Detection reports available applications; it does not choose for the user.

## Live drawing on Windows

The default is actual incremental authoring in a new visible document in the selected editor. Start an empty canvas before composing the complete figure; submit new shapes and text as each part is ready. The slide's native object count grows while the agent works. Do not substitute animation, a prebuilt hidden deck, a slideshow or visibility toggles for live drawing.

Use the Python executable in runtime-profile.json or .venv/Scripts/python.exe:

1. Inspect the source canvas and labels. Start the live session with `scripts/live_session.py start --output-root <output> --view-box 0 0 <width> <height> --host-application <powerpoint|wps>`. It opens a blank slide, returns session_dir, and keeps a local worker waiting for geometry.
2. Author a small SVG fragment containing only the next new objects, with the same viewBox and unique IDs. Send it with `scripts/live_session.py append-svg --session <session_dir> --svg <fragment.svg>`. Continue constructing and submitting the figure in paint order. Do not resend previously submitted objects in cumulative fragments.
3. Submit `scripts/live_session.py finish --session <session_dir>`. If the worker is still drawing, inspect status until it reports completed. This completes native geometry, not visual acceptance. Export a native slide preview without saving the presentation. For image jobs, complete the local comparison and second-page workflow in [visual-fidelity.md](references/visual-fidelity.md), then inspect both native page renders before delivery. Leave the document open for the user to save.

Live mode defaults to manual saving. Do not call Save, SaveAs, checkpoint saves, final saves or failure/partial saves. Leave the document open; the user saves it. Do not change either editor's global AutoSave/AutoRecover settings. Only an explicit request to save permits --save-mode final or checkpoints. A completed unsaved drawing is not a saved PPTX; return its open presentation name and an optional suggested save path without claiming the file exists.

Read [live authoring details](references/live-authoring.md) for the queue schema, checkpoints and failure handling. Read [the SVG contract](references/workflow.md) before composing fragments. Figure planning and recognition may precede drawing; describe only actual object creation as live drawing.

If a complete approved SVG already exists, `scripts/run_vectomochi.py --input-svg <master.svg> --output-root <output> --mode live --host-application <powerpoint|wps>` creates its native objects one by one in a visible new document in the selected editor. This is live construction from a plan; it does not claim recognition occurred during construction.

## Other output routes

- `--mode file` uses local OOXML for editable PPTX without desktop automation. It preserves compound contours and holes. Use it when PowerPoint is unavailable, on macOS/Linux, for unsupported live contours, or with `--input-pptx <saved-deck>` and optional `--slide-index <1-based-index>`; 0 appends a blank slide. Preserve the original file. File-only output does not show live drawing.
- For image jobs, `run_vectomochi.py --input-image <reference> --recognized-svg <agent-authored.svg> --output-root <output> --host-application <powerpoint|wps>` records provenance. Without --recognized-svg it returns needs_codex_vision, a handoff for this agent; no recognition or completed PPTX has occurred.
- `--text-manifest <json>` merges live labels into geometry-only SVG. Do not merge the same labels twice.
- `--application ai` retains optional local Illustrator output. Read [backend notes](references/backends.md) before using it. Support depends on the installed application; Microsoft PowerPoint live drawing and the two-page fidelity workflow have been verified in this version. The WPS compatibility route is retained; verify it in the target environment. WPS uses bounded-error editable polylines for curves; see [WPS compatibility](references/wps-compatibility.md).

## Editable output and verification

Keep diagram paths, arrows, shapes and text editable. Preserve source order, aspect ratio, transparency and genuine holes. The live bridge converts strokes and necessary complex fills to editable vector outlines, recording its 0.02 source-unit approximation budget and source-to-object mapping. Do not hide holes with white paint or flatten the diagram to an image. The registered original-icon crops belong only on the separate fidelity page. SEM, photographs and measured heatmaps retain genuine image data where vector replacement would invent information; distinguish these from editable annotations and do not label a page containing them pure vector.

Never modify an unrelated open presentation. Live sessions create a new document and retain partial work visibly in memory on error, without automatic saving. Explicit recovery may attach only to the exact already-open document identified by its FullName. Unsupported live geometry must stop with an explicit reason; explain any file-only fallback. Compare geometry and labels with the source, check native object counts and confirm that live output contains no animation timeline used to fake drawing.

Report the two versions separately, which icons were replaced, and remaining differences. Verify page 1 has zero pictures and is unchanged by duplication; page 2 has only registered crops and preserves other editable content. A helper result of `needs_final_visual_review` is not completion: inspect the generated page renders, fix seams/occlusion/alignment, and record the outcome before delivery. Never promise pixel-identical vectors or claim crops are editable paths.

Read or regenerate runtime-profile.json with scripts/configure_runtime.py when the runtime changes. Keep the included MIT license with redistributed code.
