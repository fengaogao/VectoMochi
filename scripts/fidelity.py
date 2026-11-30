"""Source-backed icon review and a second, explicitly mixed, fidelity slide.

No recognition service is used. Visual decisions are supplied by the current
agent after inspecting the comparison board; structural checks are separate.
"""
from __future__ import annotations

import argparse
from collections import Counter
from copy import deepcopy
import hashlib
import json
import math
import os
from pathlib import Path
import re
import subprocess
import sys

from PIL import Image, ImageChops, ImageDraw, ImageFont, ImageOps


def read_json(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'))


def write_json(path, value):
    Path(path).write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding='utf-8')


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def resolve_path(value, base):
    path = Path(value).expanduser()
    return (path if path.is_absolute() else base / path).resolve()


def box(value, bounds, label):
    if not isinstance(value, list) or len(value) != 4:
        raise ValueError(f'{label}: expected [x, y, width, height]')
    x, y, w, h = map(float, value)
    if not all(math.isfinite(v) for v in (x, y, w, h)) or min(w, h) <= 0:
        raise ValueError(f'{label}: non-finite or non-positive rectangle')
    bx, by, bw, bh = bounds
    if x < bx or y < by or x + w > bx + bw + .001 or y + h > by + bh + .001:
        raise ValueError(f'{label}: rectangle exceeds its canvas')
    return [x, y, w, h]


def contain_box(source_size, target):
    x, y, w, h = target
    scale = min(w / source_size[0], h / source_size[1])
    pw, ph = source_size[0] * scale, source_size[1] * scale
    return [x + (w - pw) / 2, y + (h - ph) / 2, pw, ph]


def crop_box(image, xywh):
    x, y, w, h = xywh
    return image.crop((round(x), round(y), round(x + w), round(y + h)))


def board_image(rows, path):
    width, row_h = 1040, 260
    board = Image.new('RGB', (width, 54 + row_h * max(1, len(rows))), 'white')
    draw = ImageDraw.Draw(board)
    try:
        font = ImageFont.truetype('C:/Windows/Fonts/msyh.ttc', 18)
    except OSError:
        font = ImageFont.load_default()
    for x, label in [(12, 'Original source'), (355, 'Native vector render'), (700, 'Proposed original-pixel patch')]:
        draw.text((x, 12), label, fill='#24374A', font=font)
    for index, (label, images) in enumerate(rows):
        y = 54 + index * row_h
        draw.line((0, y, width, y), fill='#BBC9D5')
        draw.text((12, y + 6), label, fill='#24374A', font=font)
        for col, image in enumerate(images):
            area = Image.new('RGBA', (320, 205), '#F1F3F6')
            for xx in range(0, 320, 16):
                for yy in range(0, 205, 16):
                    if (xx // 16 + yy // 16) % 2:
                        ImageDraw.Draw(area).rectangle((xx, yy, xx + 15, yy + 15), fill='white')
            fitted = ImageOps.contain(image.convert('RGBA'), area.size, Image.Resampling.LANCZOS)
            area.alpha_composite(fitted, ((320 - fitted.width) // 2, (205 - fitted.height) // 2))
            board.paste(area.convert('RGB'), (12 + col * 344, y + 40))
    board.save(path)


def overall_board(source, preview, path):
    # Keep whole figures large enough to compare their layout; local boards
    # serve a separate purpose and must not shrink the entire diagram to an icon.
    size = (max(source.width, preview.width), max(source.height, preview.height))
    panels = [ImageOps.contain(im, (min(size[0], 2000), min(size[1], 1600)))
              for im in (source, preview)]
    width = max(im.width for im in panels)
    height = max(im.height for im in panels)
    board = Image.new('RGB', (width + 24, 2 * (height + 38)), 'white')
    draw = ImageDraw.Draw(board)
    for index, (label, im) in enumerate(zip(('ORIGINAL SOURCE', 'NATIVE VECTOR RENDER'), panels)):
        y = index * (height + 38)
        draw.text((12, y + 8), label, fill='#24374A')
        board.paste(im.convert('RGB'), (12, y + 28))
    board.save(path)


def prepare(manifest_path, output_dir):
    manifest_path = Path(manifest_path).resolve()
    m = read_json(manifest_path)
    if m.get('schema_version') != 1:
        raise ValueError('Expected fidelity manifest schema_version 1')
    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    source_path = resolve_path(m['source_image'], manifest_path.parent)
    preview_path = resolve_path(m['vector_preview'], manifest_path.parent)
    if source_path == preview_path:
        raise ValueError('vector_preview must be a render of the native slide, not the reference file')
    with Image.open(source_path) as im:
        source = ImageOps.exif_transpose(im).convert('RGBA')
    with Image.open(preview_path) as im:
        preview = ImageOps.exif_transpose(im).convert('RGBA')
    canvas = list(map(float, m.get('view_box', [0, 0, *source.size])))
    if len(canvas) != 4 or not all(math.isfinite(v) for v in canvas) or min(canvas[2:]) <= 0:
        raise ValueError('Invalid view_box')
    if abs(preview.width / preview.height / (canvas[2] / canvas[3]) - 1) > .01:
        raise ValueError('Vector preview and slide view_box must have the same aspect ratio')
    index = m.get('slide_index', 1)
    if not isinstance(index, int) or index < 1:
        raise ValueError('slide_index must be a positive integer')
    pending = []
    for field in ('layout', 'text', 'connections'):
        if m.get('review', {}).get(field) != 'pass':
            pending.append(f'Overall {field} review is not pass')
    seen_ids, seen_names, rows, patches = set(), set(), [], []
    icons = m.get('icons', [])
    if not isinstance(icons, list):
        raise ValueError('icons must be a list, including an empty list when there are no icons')
    for icon in icons:
        ident = icon['id']
        if not isinstance(ident, str) or not re.fullmatch(r'[A-Za-z0-9_-]+', ident) or ident in seen_ids:
            raise ValueError(f'Invalid or duplicate icon id: {ident}')
        seen_ids.add(ident)
        src = box(icon['source_bbox'], [0, 0, *source.size], ident + ' source_bbox')
        if any(v != int(v) for v in src):
            raise ValueError('source_bbox must use integer, EXIF-oriented source pixels')
        default_target = [canvas[0] + src[0] / source.width * canvas[2],
                          canvas[1] + src[1] / source.height * canvas[3],
                          src[2] / source.width * canvas[2], src[3] / source.height * canvas[3]]
        target = box(icon.get('target_bbox', default_target), canvas, ident + ' target_bbox')
        source_crop = crop_box(source, src)
        preview_rect = [(target[0] - canvas[0]) / canvas[2] * preview.width,
                        (target[1] - canvas[1]) / canvas[3] * preview.height,
                        target[2] / canvas[2] * preview.width, target[3] / canvas[3] * preview.height]
        vector_crop = crop_box(preview, preview_rect)
        asset = source_crop.copy()
        mask_path = icon.get('alpha_mask')
        if mask_path:
            mask_path = resolve_path(mask_path, manifest_path.parent)
            with Image.open(mask_path) as im:
                mask = im.convert('L')
            if mask.size != asset.size:
                raise ValueError(f'{ident}: alpha mask must exactly match crop pixel dimensions')
            asset.putalpha(ImageChops.multiply(asset.getchannel('A'), mask))
            if asset.getchannel('A').getextrema()[1] == 0:
                raise ValueError(f'{ident}: completely transparent patch')
        decision = icon.get('decision', 'pending')
        if decision not in ('pending', 'refine_vector', 'keep_vector', 'replace_raster'):
            raise ValueError(f'{ident}: unknown decision {decision}')
        observation = icon.get('observation', '').strip()
        if not observation or decision in ('pending', 'refine_vector'):
            pending.append(f'{ident}: local visual comparison/refinement is incomplete')
        if decision == 'keep_vector' and icon.get('comparison') != 'match':
            pending.append(f'{ident}: keep_vector requires a reviewed match')
        if decision == 'replace_raster':
            if icon.get('comparison') != 'mismatch' or icon.get('background_reviewed') is not True:
                pending.append(f'{ident}: mismatch and crop background must be reviewed')
            if icon.get('contains_diagram_text') is not False:
                pending.append(f'{ident}: confirm that the crop excludes diagram labels/formulas/arrows')
            if src[2] * src[3] >= source.width * source.height * .9:
                raise ValueError(f'{ident}: whole-page raster substitution is not a local icon replacement')
            names = icon.get('target_names', [])
            if not names or not all(isinstance(n, str) and n for n in names) or len(set(names)) != len(names):
                raise ValueError(f'{ident}: provide unique top-level native icon/group names')
            if seen_names.intersection(names):
                raise ValueError(f'{ident}: target object is registered for more than one replacement')
            seen_names.update(names)
            allowed_text = icon.get('allowed_icon_text', [])
            if not isinstance(allowed_text, list) or not all(isinstance(t, str) for t in allowed_text):
                raise ValueError('allowed_icon_text must list exact decorative text inside the icon')
            asset_path = output_dir / f'icon-{ident}.png'
            asset.save(asset_path)
            patches.append({'id': ident, 'source_bbox': src, 'target_names': names,
                            'allowed_icon_text': allowed_text, 'observation': observation,
                            'asset': str(asset_path), 'asset_sha256': digest(asset_path),
                            'placement': contain_box(asset.size, target)})
        rows.append((f'{ident}: {decision}', [source_crop, vector_crop, asset]))
    board_path = output_dir / 'icon-comparison.png'
    board_image(rows, board_path)
    overall = output_dir / 'overall-comparison.png'
    overall_board(source, preview, overall)
    prepared = {'schema_version': 1, 'ready_for_apply': not pending, 'pending': pending,
                'source_image': str(source_path), 'source_sha256': digest(source_path),
                'vector_preview': str(preview_path), 'vector_preview_sha256': digest(preview_path),
                'view_box': canvas, 'slide_index': index, 'patches': patches,
                'manifest': str(manifest_path), 'manifest_sha256': digest(manifest_path),
                'comparison_board': str(board_path), 'overall_board': str(overall),
                'visual_decisions_supplied_by': 'current-agent; not inferred by this script'}
    prepared['review_id'] = hashlib.sha256(json.dumps(prepared, sort_keys=True).encode()).hexdigest()[:16]
    target = output_dir / 'prepared-fidelity.json'
    write_json(target, prepared)
    return {'status': 'ready_for_apply' if not pending else 'needs_visual_review',
            'prepared': str(target), 'comparison_board': str(board_path), 'overall_board': str(overall),
            'patch_count': len(patches), 'pending': pending}


def verified_prepared(path):
    p = read_json(path)
    if p.get('schema_version') != 1 or p.get('ready_for_apply') is not True or p.get('pending'):
        raise ValueError('Inspect the comparison board, resolve all reviews, then prepare again')
    for name, key in [('source_image', 'source_sha256'), ('vector_preview', 'vector_preview_sha256'),
                      ('manifest', 'manifest_sha256')]:
        if digest(p[name]) != p[key]:
            raise ValueError(f'{name} changed after preparation; review and prepare again')
    for patch in p['patches']:
        if digest(patch['asset']) != patch['asset_sha256']:
            raise ValueError(f'Patch {patch["id"]} changed after review')
    return p


def leaves(shapes):
    for shape in shapes:
        if shape.shape_type == 6:
            yield from leaves(shape.shapes)
        else:
            yield shape


def text_values(shapes):
    return [s.text for s in leaves(shapes) if s.has_text_frame and s.text]


def picture_count(shapes):
    return sum(s.shape_type in (11, 13) for s in leaves(shapes))


def duplicate_vector_slide(prs, original, index):
    from pptx.oxml.ns import qn
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    new = prs.slides.add_slide(original.slide_layout)
    tree = new.shapes._spTree
    for child in list(tree):
        tree.remove(child)
    for child in original.shapes._spTree:
        tree.append(deepcopy(child))
    bg = original._element.cSld.find(qn('p:bg'))
    if bg is not None:
        new._element.cSld.insert(0, deepcopy(bg))
    color_map = original._element.find(qn('p:clrMapOvr'))
    if color_map is not None:
        old_map = new._element.find(qn('p:clrMapOvr'))
        if old_map is not None:
            new._element.remove(old_map)
        new._element.append(deepcopy(color_map))
    id_map = {}
    for relation in original.part.rels.values():
        if relation.reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
            continue
        target = relation.target_ref if relation.is_external else relation.target_part
        id_map[relation.rId] = new.part.relate_to(target, relation.reltype, relation.is_external)
    rel_ns = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
    for node in new._element.iter():
        for attr, value in list(node.attrib.items()):
            if attr.startswith(rel_ns) and value in id_map:
                node.set(attr, id_map[value])
    slide_id = prs.slides._sldIdLst[-1]
    prs.slides._sldIdLst.remove(slide_id)
    prs.slides._sldIdLst.insert(index + 1, slide_id)
    return new


def file_pair(prepared_path, input_path, output_path):
    from pptx import Presentation
    from pptx.oxml.ns import qn
    p = verified_prepared(prepared_path)
    input_path, output_path = Path(input_path).resolve(), Path(output_path).resolve()
    if input_path == output_path or output_path.exists():
        raise ValueError('Use a new output PPTX path; the original deck is never overwritten')
    prs = Presentation(input_path)
    index = p['slide_index'] - 1
    source = prs.slides[index]
    if picture_count(source.shapes):
        raise ValueError('The source vector page contains pictures; do not label it pure vector')
    if source._element.find(qn('p:timing')) is not None:
        raise ValueError('Animated source slides are not supported by this figure workflow')
    marker = f'vectomochi:fidelity:{source.slide_id}'
    if any(s._element.cSld.get('name', '').startswith(marker) for s in prs.slides):
        raise ValueError('A fidelity copy already exists for this source slide')
    canvas = p['view_box']
    if abs(prs.slide_width / prs.slide_height / (canvas[2] / canvas[3]) - 1) > .001:
        raise ValueError('Prepared canvas and native slide aspect ratio differ')
    shapes = list(source.shapes)
    names = [s.name for s in shapes]
    plans, removed_text = [], []
    for patch in p['patches']:
        if any(names.count(n) != 1 for n in patch['target_names']):
            raise ValueError(f'{patch["id"]}: missing or ambiguous top-level target name')
        indices = sorted(names.index(n) for n in patch['target_names'])
        if indices != list(range(indices[0], indices[-1] + 1)):
            raise ValueError(f'{patch["id"]}: group interleaved icon parts before replacing them')
        texts = text_values([shapes[i] for i in indices])
        if Counter(texts) != Counter(patch['allowed_icon_text']):
            raise ValueError(f'{patch["id"]}: target contains unapproved text; keep labels editable')
        removed_text.extend(texts)
        plans.append((indices[0], patch))
    before_xml = source._element.xml
    before_text = Counter(text_values(source.shapes))
    duplicate = duplicate_vector_slide(prs, source, index)
    duplicate._element.cSld.set('name', marker + ':' + p['review_id'])
    for _, patch in sorted(plans, key=lambda item: item[0], reverse=True):
        targets = [s for s in duplicate.shapes if s.name in patch['target_names']]
        insertion = min(list(duplicate.shapes._spTree).index(s._element) for s in targets)
        for target in targets:
            duplicate.shapes._spTree.remove(target._element)
        x, y, w, h = patch['placement']
        picture = duplicate.shapes.add_picture(patch['asset'],
            round((x - canvas[0]) / canvas[2] * prs.slide_width),
            round((y - canvas[1]) / canvas[3] * prs.slide_height),
            round(w / canvas[2] * prs.slide_width), round(h / canvas[3] * prs.slide_height))
        picture.name = 'FIDELITY_PATCH_' + patch['id']
        picture._element.nvPicPr.cNvPr.set('descr', 'Original-pixel icon crop: ' + patch['id'])
        duplicate.shapes._spTree.remove(picture._element)
        duplicate.shapes._spTree.insert(insertion, picture._element)
    if source._element.xml != before_xml:
        raise RuntimeError('The source slide changed unexpectedly')
    expected_text = before_text - Counter(removed_text)
    if Counter(text_values(duplicate.shapes)) != expected_text:
        raise RuntimeError('Non-icon text changed in the fidelity slide')
    if picture_count(duplicate.shapes) != len(p['patches']):
        raise RuntimeError('Unexpected raster content in fidelity slide')
    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(output_path)
    reopened = Presentation(output_path)
    if reopened.slides[index]._element.xml != before_xml:
        raise RuntimeError('The original slide did not survive the saved-file round trip')
    report = {'status': 'needs_final_visual_review', 'structural_pass': True,
              'mode': 'file', 'pptx': str(output_path), 'source_slide_index': index + 1,
              'fidelity_slide_index': index + 2, 'patch_count': len(p['patches']),
              'page1_unchanged': True, 'page1_picture_count': 0,
              'page2_picture_count': len(p['patches']), 'text_preserved': True,
              'review_id': p['review_id']}
    target = output_path.with_suffix('.fidelity.json')
    write_json(target, report)
    return {**report, 'report': str(target)}


def live_pair(prepared_path, session):
    if os.name != 'nt':
        raise RuntimeError('Live native fidelity copies require Windows; use apply-file')
    verified_prepared(prepared_path)
    session = Path(session).resolve()
    meta = read_json(session / 'live-session.json')
    state = read_json(session / 'live-status.json')
    if state.get('status') != 'completed' or meta.get('host_application') not in ('powerpoint', 'wps'):
        raise ValueError('The selected live session must be completed before making its fidelity copy')
    report_path = session / 'fidelity-result.json'
    command = ['powershell.exe', '-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass', '-File',
               str(Path(__file__).with_name('build_fidelity_slide.ps1')),
               '-PreparedPath', str(Path(prepared_path).resolve()), '-SessionDir', str(session),
               '-ReportPath', str(report_path)]
    with (session / 'fidelity-worker.log').open('wb') as log:
        proc = subprocess.run(command, stdin=subprocess.DEVNULL, stdout=log, stderr=subprocess.STDOUT,
                              creationflags=subprocess.CREATE_NO_WINDOW, timeout=180)
    if proc.returncode:
        raise RuntimeError(f'Fidelity copy failed; inspect {session / "fidelity-worker.log"}. No presentation was saved.')
    return {**read_json(report_path), 'report': str(report_path)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest='command', required=True)
    prepare_parser = sub.add_parser('prepare')
    prepare_parser.add_argument('--manifest', required=True, type=Path)
    prepare_parser.add_argument('--output-dir', required=True, type=Path)
    file_parser = sub.add_parser('apply-file')
    file_parser.add_argument('--prepared', required=True, type=Path)
    file_parser.add_argument('--input-pptx', required=True, type=Path)
    file_parser.add_argument('--output-pptx', required=True, type=Path)
    live_parser = sub.add_parser('apply-live')
    live_parser.add_argument('--prepared', required=True, type=Path)
    live_parser.add_argument('--session', required=True, type=Path)
    args = parser.parse_args()
    if args.command == 'prepare':
        result = prepare(args.manifest, args.output_dir)
    elif args.command == 'apply-file':
        result = file_pair(args.prepared, args.input_pptx, args.output_pptx)
    else:
        result = live_pair(args.prepared, args.session)
    print(json.dumps(result, ensure_ascii=False))


if __name__ == '__main__':
    try:
        main()
    except Exception as error:
        print(json.dumps({'status': 'failed', 'error': str(error)}, ensure_ascii=False), file=sys.stderr)
        raise SystemExit(1)
