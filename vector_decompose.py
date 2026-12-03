import io
import math
import re
from xml.sax.saxutils import escape

import numpy as np
import pymupdf
from PIL import Image

PT_TO_EMU = 12700


def _emu(pt: float) -> int:
    return int(round(pt * PT_TO_EMU))


def _rgb_to_hex(rgb) -> str:
    if not rgb or len(rgb) < 3:
        return "000000"
    r = max(0, min(255, int(round(float(rgb[0]) * 255))))
    g = max(0, min(255, int(round(float(rgb[1]) * 255))))
    b = max(0, min(255, int(round(float(rgb[2]) * 255))))
    return f"{r:02X}{g:02X}{b:02X}"


def _alpha_tag(op: float) -> str:
    if op is None or op >= 0.995:
        return ""
    val = max(1000, min(100000, int(round(float(op) * 100000))))
    return f'<a:alpha val="{val}"/>'


def _dash_xml(dashes, width_pt: float) -> str:
    if not dashes or not isinstance(dashes, str):
        return ""
    m = re.search(r"\[([^\]]+)\]", dashes)
    if not m:
        return ""
    nums = [float(x) for x in m.group(1).split() if re.match(r"^[-+]?\d*\.?\d+$", x)]
    if not nums or all(v <= 0 for v in nums):
        return ""
    w = max(0.5, float(width_pt or 1.0))
    if len(nums) == 1:
        nums = [nums[0], nums[0]]
    pairs = []
    for i in range(0, len(nums) - 1, 2):
        d = max(50000, min(2000000, int(round((nums[i] / w) * 100000))))
        sp = max(50000, min(2000000, int(round((nums[i + 1] / w) * 100000))))
        pairs.append(f'<a:ds d="{d}" sp="{sp}"/>')
    if not pairs:
        return '<a:prstDash val="dash"/>'
    return f'<a:custDash>{"".join(pairs)}</a:custDash>'


def _make_solid_fill_xml(rgb, op: float) -> str:
    if rgb is None or op < 0.005:
        return "<a:noFill/>"
    return f'<a:solidFill><a:srgbClr val="{_rgb_to_hex(rgb)}">{_alpha_tag(op)}</a:srgbClr></a:solidFill>'


def _make_stroke_xml(rgb, op: float, width_pt: float, dashes=None, line_cap=None, line_join=None) -> str:
    if rgb is None or op < 0.005:
        return "<a:ln><a:noFill/></a:ln>"
    w_emu = max(3175, _emu(max(0.25, float(width_pt or 0.75))))
    cap_val = "flat"
    if isinstance(line_cap, (tuple, list)) and line_cap:
        c0 = line_cap[0]
        cap_val = "rnd" if c0 == 1 else ("sq" if c0 == 2 else "flat")
    elif line_cap == 1:
        cap_val = "rnd"
    elif line_cap == 2:
        cap_val = "sq"

    join_xml = "<a:round/>" if line_join == 1 else ("<a:bevel/>" if line_join == 2 else "<a:miter/>")
    d_xml = _dash_xml(dashes, width_pt or 0.75)
    return (
        f'<a:ln w="{w_emu}" cap="{cap_val}" cmpd="sng">'
        f'<a:solidFill><a:srgbClr val="{_rgb_to_hex(rgb)}">{_alpha_tag(op)}</a:srgbClr></a:solidFill>'
        f'{d_xml}{join_xml}'
        f'</a:ln>'
    )


def _make_rect_shape_anchor(
    doc_id: int,
    name: str,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
    rel_height: int,
    fill_rgb=None,
    fill_op: float = 1.0,
    stroke_rgb=None,
    stroke_op: float = 1.0,
    stroke_w: float = 0.0,
    dashes=None,
    line_cap=None,
    line_join=None,
) -> str:
    cx = max(1270, _emu(w_pt))
    cy = max(1270, _emu(h_pt))
    ox = _emu(x_pt)
    oy = _emu(y_pt)
    fill_xml = _make_solid_fill_xml(fill_rgb, fill_op)
    ln_xml = _make_stroke_xml(stroke_rgb, stroke_op, stroke_w, dashes, line_cap, line_join)
    return (
        f'<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>'
        f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="{rel_height}" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>{ox}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{oy}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:wrapNone/>'
        f'<wp:docPr id="{doc_id}" name="{escape(name)}"/>'
        f'<wp:cNvGraphicFramePr/>'
        f'<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        f'<wps:wsp><wps:cNvSpPr/><wps:spPr>'
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'{fill_xml}{ln_xml}'
        f'</wps:spPr><wps:bodyPr/></wps:wsp>'
        f'</a:graphicData></a:graphic>'
        f'</wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>'
    )


def _make_line_shape_anchor(
    doc_id: int,
    name: str,
    p1,
    p2,
    rel_height: int,
    stroke_rgb=None,
    stroke_op: float = 1.0,
    stroke_w: float = 0.75,
    dashes=None,
    line_cap=None,
    line_join=None,
) -> str:
    if stroke_rgb is None or stroke_op < 0.005:
        return ""
    x0 = min(float(p1.x), float(p2.x))
    y0 = min(float(p1.y), float(p2.y))
    dx = abs(float(p2.x) - float(p1.x))
    dy = abs(float(p2.y) - float(p1.y))
    cx = max(0, _emu(dx))
    cy = max(0, _emu(dy))
    if cx == 0 and cy == 0:
        cx = 1270
    ox = _emu(x0)
    oy = _emu(y0)
    flip_h = ' flipH="1"' if float(p2.x) < float(p1.x) else ""
    flip_v = ' flipV="1"' if float(p2.y) < float(p1.y) else ""
    ln_xml = _make_stroke_xml(stroke_rgb, stroke_op, stroke_w, dashes, line_cap, line_join)
    return (
        f'<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>'
        f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="{rel_height}" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>{ox}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{oy}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:wrapNone/>'
        f'<wp:docPr id="{doc_id}" name="{escape(name)}"/>'
        f'<wp:cNvGraphicFramePr/>'
        f'<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        f'<wps:wsp><wps:cNvSpPr/><wps:spPr>'
        f'<a:xfrm{flip_h}{flip_v}><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
        f'<a:noFill/>{ln_xml}'
        f'</wps:spPr><wps:bodyPr/></wps:wsp>'
        f'</a:graphicData></a:graphic>'
        f'</wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>'
    )


def _make_custgeom_shape_anchor(
    doc_id: int,
    name: str,
    rect: pymupdf.Rect,
    items: list,
    rel_height: int,
    fill_rgb=None,
    fill_op: float = 1.0,
    stroke_rgb=None,
    stroke_op: float = 1.0,
    stroke_w: float = 0.0,
    dashes=None,
    line_cap=None,
    line_join=None,
    close_path: bool = False,
) -> str:
    x0, y0 = float(rect.x0), float(rect.y0)
    w_pt = max(0.1, float(rect.width))
    h_pt = max(0.1, float(rect.height))
    w_emu = max(1270, _emu(w_pt))
    h_emu = max(1270, _emu(h_pt))

    def _px(vx: float) -> int:
        return max(0, min(w_emu, _emu(vx - x0)))

    def _py(vy: float) -> int:
        return max(0, min(h_emu, _emu(vy - y0)))

    has_fill = (fill_rgb is not None and fill_op >= 0.005)
    cmds = []
    cur = None
    sub_start = None

    def _close_if_needed():
        nonlocal cur, sub_start
        if sub_start is not None and (close_path or has_fill):
            cmds.append("<a:close/>")
        sub_start = None

    for it in items:
        op = it[0]
        if op == "l":
            p1, p2 = it[1], it[2]
            if cur is None or abs(cur[0] - p1.x) > 0.08 or abs(cur[1] - p1.y) > 0.08:
                _close_if_needed()
                cmds.append(f'<a:moveTo><a:pt x="{_px(p1.x)}" y="{_py(p1.y)}"/></a:moveTo>')
                sub_start = (p1.x, p1.y)
            cmds.append(f'<a:lnTo><a:pt x="{_px(p2.x)}" y="{_py(p2.y)}"/></a:lnTo>')
            cur = (p2.x, p2.y)
        elif op == "c":
            p1, p2, p3, p4 = it[1], it[2], it[3], it[4]
            if cur is None or abs(cur[0] - p1.x) > 0.08 or abs(cur[1] - p1.y) > 0.08:
                _close_if_needed()
                cmds.append(f'<a:moveTo><a:pt x="{_px(p1.x)}" y="{_py(p1.y)}"/></a:moveTo>')
                sub_start = (p1.x, p1.y)
            cmds.append(
                f'<a:cubicBezTo>'
                f'<a:pt x="{_px(p2.x)}" y="{_py(p2.y)}"/>'
                f'<a:pt x="{_px(p3.x)}" y="{_py(p3.y)}"/>'
                f'<a:pt x="{_px(p4.x)}" y="{_py(p4.y)}"/>'
                f'</a:cubicBezTo>'
            )
            cur = (p4.x, p4.y)
        elif op == "re":
            _close_if_needed()
            rr = it[1]
            cmds.append(
                f'<a:moveTo><a:pt x="{_px(rr.x0)}" y="{_py(rr.y0)}"/></a:moveTo>'
                f'<a:lnTo><a:pt x="{_px(rr.x1)}" y="{_py(rr.y0)}"/></a:lnTo>'
                f'<a:lnTo><a:pt x="{_px(rr.x1)}" y="{_py(rr.y1)}"/></a:lnTo>'
                f'<a:lnTo><a:pt x="{_px(rr.x0)}" y="{_py(rr.y1)}"/></a:lnTo>'
                f'<a:close/>'
            )
            cur = None
            sub_start = None
        elif op == "qu":
            _close_if_needed()
            q = it[1]
            cmds.append(
                f'<a:moveTo><a:pt x="{_px(q.ul.x)}" y="{_py(q.ul.y)}"/></a:moveTo>'
                f'<a:lnTo><a:pt x="{_px(q.ur.x)}" y="{_py(q.ur.y)}"/></a:lnTo>'
                f'<a:lnTo><a:pt x="{_px(q.lr.x)}" y="{_py(q.lr.y)}"/></a:lnTo>'
                f'<a:lnTo><a:pt x="{_px(q.ll.x)}" y="{_py(q.ll.y)}"/></a:lnTo>'
                f'<a:close/>'
            )
            cur = None
            sub_start = None

    if sub_start is not None and (
        close_path
        or has_fill
        or (cur is not None and abs(cur[0] - sub_start[0]) <= 0.25 and abs(cur[1] - sub_start[1]) <= 0.25)
    ):
        cmds.append("<a:close/>")

    if not cmds:
        return ""

    fill_xml = _make_solid_fill_xml(fill_rgb, fill_op)
    ln_xml = _make_stroke_xml(stroke_rgb, stroke_op, stroke_w, dashes, line_cap, line_join)
    ox = _emu(x0)
    oy = _emu(y0)
    return (
        f'<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>'
        f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="{rel_height}" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>{ox}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{oy}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{w_emu}" cy="{h_emu}"/>'
        f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:wrapNone/>'
        f'<wp:docPr id="{doc_id}" name="{escape(name)}"/>'
        f'<wp:cNvGraphicFramePr/>'
        f'<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        f'<wps:wsp><wps:cNvSpPr/><wps:spPr>'
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{w_emu}" cy="{h_emu}"/></a:xfrm>'
        f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
        f'<a:pathLst><a:path w="{w_emu}" h="{h_emu}">{"".join(cmds)}</a:path></a:pathLst></a:custGeom>'
        f'{fill_xml}{ln_xml}'
        f'</wps:spPr><wps:bodyPr/></wps:wsp>'
        f'</a:graphicData></a:graphic>'
        f'</wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>'
    )


def _merge_collinear_grid_lines(grid_items: list, gap_tol: float = 4.0) -> list:
    """Merge collinear segments into individual continuous editable lines."""
    if not grid_items:
        return []
    groups = {}
    for g in grid_items:
        r = g["vis_rect"]
        is_vert = r.height > r.width
        if is_vert:
            coord = (r.x0 + r.x1) * 0.5
            thick = max(0.35, r.width)
            lo, hi = r.y0, r.y1
            orient = "V"
        else:
            coord = (r.y0 + r.y1) * 0.5
            thick = max(0.35, r.height)
            lo, hi = r.x0, r.x1
            orient = "H"
        rgb = g["fill"] if g["fill_op"] >= g["stroke_op"] else g["stroke"]
        op = max(g["fill_op"], g["stroke_op"])
        key = (orient, _rgb_to_hex(rgb), int(round(op * 25)))
        groups.setdefault(key, []).append((coord, thick, lo, hi, g["seqno"], rgb, op))

    merged = []
    for (orient, _, _), segs in groups.items():
        # Cluster by coordinate & thickness within 0.6 pt, then sort along axis
        segs.sort(key=lambda x: (x[0], x[2]))
        coord_clusters = []
        for seg in segs:
            placed = False
            for cc in coord_clusters:
                c0, t0 = cc[0][0], cc[0][1]
                if abs(seg[0] - c0) <= 0.6 and abs(seg[1] - t0) <= 0.6:
                    cc.append(seg)
                    placed = True
                    break
            if not placed:
                coord_clusters.append([seg])

        for cc in coord_clusters:
            cc.sort(key=lambda x: x[2])
            cur_c, cur_t, cur_lo, cur_hi, cur_seq, cur_rgb, cur_op = cc[0]
            for c, t, lo, hi, seq, rgb, op in cc[1:]:
                if lo <= cur_hi + gap_tol:
                    cur_hi = max(cur_hi, hi)
                    cur_seq = min(cur_seq, seq)
                    cur_t = max(cur_t, t)
                else:
                    if orient == "V":
                        rect = pymupdf.Rect(cur_c - cur_t * 0.5, cur_lo, cur_c + cur_t * 0.5, cur_hi)
                    else:
                        rect = pymupdf.Rect(cur_lo, cur_c - cur_t * 0.5, cur_hi, cur_c + cur_t * 0.5)
                    merged.append({"seqno": cur_seq, "rect": rect, "rgb": cur_rgb, "op": cur_op})
                    cur_c, cur_t, cur_lo, cur_hi, cur_seq, cur_rgb, cur_op = c, t, lo, hi, seq, rgb, op
            if orient == "V":
                rect = pymupdf.Rect(cur_c - cur_t * 0.5, cur_lo, cur_c + cur_t * 0.5, cur_hi)
            else:
                rect = pymupdf.Rect(cur_lo, cur_c - cur_t * 0.5, cur_hi, cur_c + cur_t * 0.5)
            merged.append({"seqno": cur_seq, "rect": rect, "rgb": cur_rgb, "op": cur_op})
    return merged


def _render_isolated_vector_cluster(cluster_draws: list, page_rect: pymupdf.Rect, dpi: int):
    """Render ONLY a cluster of complex vector paths onto a pure transparent RGBA canvas."""
    ux0 = min(d["vis_rect"].x0 for d in cluster_draws)
    uy0 = min(d["vis_rect"].y0 for d in cluster_draws)
    ux1 = max(d["vis_rect"].x1 for d in cluster_draws)
    uy1 = max(d["vis_rect"].y1 for d in cluster_draws)
    pad = 1.5
    clip_r = pymupdf.Rect(
        max(page_rect.x0, ux0 - pad),
        max(page_rect.y0, uy0 - pad),
        min(page_rect.x1, ux1 + pad),
        min(page_rect.y1, uy1 + pad),
    )
    if clip_r.width < 0.5 or clip_r.height < 0.5:
        return None

    tdoc = pymupdf.open()
    try:
        tp = tdoc.new_page(width=clip_r.width, height=clip_r.height)
        ox, oy = clip_r.x0, clip_r.y0
        for d in sorted(cluster_draws, key=lambda item: item["seqno"]):
            sh = tp.new_shape()
            for it in d["items"]:
                op = it[0]
                if op == "l":
                    sh.draw_line((it[1].x - ox, it[1].y - oy), (it[2].x - ox, it[2].y - oy))
                elif op == "c":
                    sh.draw_bezier(
                        (it[1].x - ox, it[1].y - oy),
                        (it[2].x - ox, it[2].y - oy),
                        (it[3].x - ox, it[3].y - oy),
                        (it[4].x - ox, it[4].y - oy),
                    )
                elif op == "re":
                    rr = it[1]
                    sh.draw_rect(pymupdf.Rect(rr.x0 - ox, rr.y0 - oy, rr.x1 - ox, rr.y1 - oy))
                elif op == "qu":
                    q = it[1]
                    sh.draw_quad(
                        pymupdf.Quad(
                            (q.ul.x - ox, q.ul.y - oy),
                            (q.ur.x - ox, q.ur.y - oy),
                            (q.ll.x - ox, q.ll.y - oy),
                            (q.lr.x - ox, q.lr.y - oy),
                        )
                    )
            fill_c = d["fill"] if d["fill_op"] >= 0.005 else None
            stroke_c = d["stroke"] if d["stroke_op"] >= 0.005 else None
            sh.finish(
                color=stroke_c,
                fill=fill_c,
                width=float(d["width"] or 1.0) if stroke_c else 0.0,
                fill_opacity=d["fill_op"] if fill_c else 1.0,
                stroke_opacity=d["stroke_op"] if stroke_c else 1.0,
                even_odd=bool(d.get("even_odd", False)),
                closePath=bool(d.get("closePath", False)),
            )
            sh.commit()
        pix = tp.get_pixmap(dpi=dpi, alpha=True)
        pil = Image.frombytes("RGBA", [pix.width, pix.height], pix.samples)
        return (clip_r.x0, clip_r.y0, clip_r.x1, clip_r.y1), pil
    finally:
        tdoc.close()


def _apply_non_rect_clip_mask(pil_rgba: Image.Image, img_rect: pymupdf.Rect, clip_items: list) -> Image.Image:
    """Apply a vector clip path (e.g. rounded corners / circle) to an RGBA image's alpha channel."""
    if not clip_items or pil_rgba.width < 2 or pil_rgba.height < 2:
        return pil_rgba
    w_pt, h_pt = float(img_rect.width), float(img_rect.height)
    if w_pt < 0.5 or h_pt < 0.5:
        return pil_rgba
    tdoc = pymupdf.open()
    try:
        tp = tdoc.new_page(width=w_pt, height=h_pt)
        sh = tp.new_shape()
        ox, oy = img_rect.x0, img_rect.y0
        for it in clip_items:
            op = it[0]
            if op == "l":
                sh.draw_line((it[1].x - ox, it[1].y - oy), (it[2].x - ox, it[2].y - oy))
            elif op == "c":
                sh.draw_bezier(
                    (it[1].x - ox, it[1].y - oy),
                    (it[2].x - ox, it[2].y - oy),
                    (it[3].x - ox, it[3].y - oy),
                    (it[4].x - ox, it[4].y - oy),
                )
            elif op == "re":
                rr = it[1]
                sh.draw_rect(pymupdf.Rect(rr.x0 - ox, rr.y0 - oy, rr.x1 - ox, rr.y1 - oy))
        sh.finish(color=None, fill=(1, 1, 1), fill_opacity=1.0, closePath=True)
        sh.commit()
        mat = pymupdf.Matrix(pil_rgba.width / w_pt, pil_rgba.height / h_pt)
        mpix = tp.get_pixmap(matrix=mat, alpha=True)
        mask_img = Image.frombytes("RGBA", [mpix.width, mpix.height], mpix.samples).resize(
            (pil_rgba.width, pil_rgba.height), Image.Resampling.BILINEAR
        )
        m_alpha = np.asarray(mask_img)[:, :, 3].astype(np.float32) / 255.0
        arr = np.array(pil_rgba)
        arr[:, :, 3] = np.clip(arr[:, :, 3].astype(np.float32) * m_alpha, 0, 255).astype(np.uint8)
        return Image.fromarray(arr, mode="RGBA")
    except Exception:
        return pil_rgba
    finally:
        tdoc.close()


def _strip_vector_paints_for_type3(data: bytes, type3_refs: set) -> bytes:
    """Keep ONLY Type3 text visible; suppress non-Type3 text, images, and vector fills/strokes."""
    text = data.decode("latin1")
    parts = re.split(r"((?<![A-Za-z0-9_])BT(?![A-Za-z0-9_]).*?(?<![A-Za-z0-9_])ET(?![A-Za-z0-9_]))", text, flags=re.S)
    out = []
    for idx, chunk in enumerate(parts):
        if idx % 2 == 1:
            def _tf_repl(m):
                fname = m.group(1)
                tr_val = "0 Tr" if fname in type3_refs else "3 Tr"
                return f"{tr_val} {m.group(0)}"

            c2 = re.sub(r"(?<![A-Za-z0-9_])BT(?![A-Za-z0-9_])", "BT 3 Tr", chunk)
            c2 = re.sub(r"(?<![A-Za-z0-9_])[0-7]\s+Tr(?![A-Za-z0-9_])", "3 Tr", c2)
            c2 = re.sub(r"/([A-Za-z0-9_]+)\s+[-+]?\d*\.?\d+\s+Tf(?![A-Za-z0-9_])", _tf_repl, c2)
            out.append(c2)
        else:
            c2 = re.sub(r"(?<![A-Za-z0-9_/\.\-])(f\*|B\*|b\*|f|F|S|s|B|b)(?![A-Za-z0-9_\.\-])", "n", chunk)
            out.append(c2)
    return "".join(out).encode("latin1")


def _render_type3_halos_isolated(
    orig_doc: pymupdf.Document,
    page_idx: int,
    type3_entries: list,
    remove_image_do_fn,
    dpi: int,
) -> list:
    """Render each Type3 outline/halo group onto its own pure-transparent RGBA image."""
    if not type3_entries:
        return []

    clusters = []
    for bbox, seqno in type3_entries:
        r = pymupdf.Rect(bbox)
        merged = False
        for cl in clusters:
            if (cl["rect"] + (-6, -6, 6, 6)).intersects(r):
                cl["rect"] |= r
                cl["seqno"] = min(cl["seqno"], seqno)
                merged = True
                break
        if not merged:
            clusters.append({"rect": pymupdf.Rect(r), "seqno": seqno})

    t3_doc = pymupdf.open()
    try:
        t3_doc.insert_pdf(orig_doc, from_page=page_idx, to_page=page_idx)
        page = t3_doc[0]
        type3_refs = {f[4] for f in page.get_fonts(full=True) if f[2] == "Type3"}
        if not type3_refs:
            return []

        img_names = {im[7] for im in page.get_images(full=True) if im[7]}
        mod = set()
        all_streams = list(page.get_contents()) + [xo[0] for xo in page.get_xobjects()]
        for xref in all_streams:
            if xref in mod:
                continue
            s = t3_doc.xref_stream(xref)
            if s:
                s2 = _strip_vector_paints_for_type3(s, type3_refs)
                for nm in img_names:
                    s2, _ = remove_image_do_fn(s2, nm)
                t3_doc.update_stream(xref, s2)
            mod.add(xref)

        results = []
        pr = page.rect
        for cl in clusters:
            pad_r = pymupdf.Rect(
                max(pr.x0, cl["rect"].x0 - 8.0),
                max(pr.y0, cl["rect"].y0 - 8.0),
                min(pr.x1, cl["rect"].x1 + 8.0),
                min(pr.y1, cl["rect"].y1 + 8.0),
            )
            if pad_r.width < 1.0 or pad_r.height < 1.0:
                continue
            pix = page.get_pixmap(dpi=dpi, clip=pad_r, alpha=True)
            pil = Image.frombytes("RGBA", [pix.width, pix.height], pix.samples)
            alpha = np.asarray(pil)[:, :, 3]
            ys, xs = np.where(alpha > 4)
            if len(xs) == 0:
                continue
            x0_px, x1_px = int(xs.min()), int(xs.max()) + 1
            y0_px, y1_px = int(ys.min()), int(ys.max()) + 1
            pil_trim = pil.crop((x0_px, y0_px, x1_px, y1_px))
            sx = pad_r.width / float(pil.width)
            sy = pad_r.height / float(pil.height)
            tb = (
                pad_r.x0 + x0_px * sx,
                pad_r.y0 + y0_px * sy,
                pad_r.x0 + x1_px * sx,
                pad_r.y0 + y1_px * sy,
            )
            results.append((cl["seqno"], tb, pil_trim))
        return results
    except Exception:
        return []
    finally:
        t3_doc.close()


def _cluster_rects(items: list, pad: float = 1.5, max_seq_gap: int = None) -> list:
    """Connected-component clustering of dicts with 'vis_rect' (and optional seqno gap limit)."""
    n = len(items)
    visited = [False] * n
    clusters = []
    for i in range(n):
        if visited[i]:
            continue
        comp = []
        queue = [i]
        visited[i] = True
        while queue:
            u = queue.pop()
            comp.append(items[u])
            ru = items[u]["vis_rect"] + (-pad, -pad, pad, pad)
            su = items[u].get("seqno", 0)
            for v in range(n):
                if not visited[v] and ru.intersects(items[v]["vis_rect"]):
                    if max_seq_gap is not None and abs(su - items[v].get("seqno", 0)) > max_seq_gap:
                        continue
                    visited[v] = True
                    queue.append(v)
        clusters.append(comp)
    return clusters


def decompose_page_visuals(
    orig_doc: pymupdf.Document,
    orig_page: pymupdf.Page,
    bg_page: pymupdf.Page,
    page_idx: int,
    dpi: int,
    id_gen,
    media_blobs: list,
    doc_rels: list,
    extract_raster_fn,
    make_pic_anchor_fn,
    remove_image_do_fn,
    type3_entries: list,
    skip_rasters: bool = False,
) -> tuple:
    """
    Decompose a PDF page into individually editable Word objects:
      - Editable non-white paper background rectangle (when PDF has a custom background fill)
      - Individual merged editable grid lines (<wps:wsp>)
      - Individual merged editable hairline / underline segments (<wps:wsp>)
      - Individual native editable Word lines (<wps:wsp> prst="line") & vector shapes (<wps:wsp>)
      - Individual isolated transparent-PNG complex clipart / brush strokes (<pic:pic>)
      - Individual embedded raster pictures with exact opacity & clip masks (<pic:pic>)
      - Individual Type3 outline/halo transparent images (<pic:pic>)
    All emitted strictly in PDF Z-order (seqno) with behindDoc=1.
    Returns (anchors_xml_list, pic_count, shape_count).
    """
    pno = page_idx + 1
    pr = orig_page.rect
    pw, ph = float(pr.width), float(pr.height)

    def _is_large_bg(d: dict) -> bool:
        vr = d["vis_rect"]
        return (vr.width >= pw * 0.55 and vr.height >= ph * 0.55) or (vr.get_area() >= 0.35 * pw * ph)

    def _is_hairline_or_line(d: dict) -> bool:
        its = d["items"]
        if len(its) == 1:
            op0 = its[0][0]
            if op0 == "l":
                return True
            if op0 == "re":
                vr = d["vis_rect"]
                return min(vr.width, vr.height) <= 3.5
        if len(its) == 2 and its[0][0] == "l" and its[1][0] == "l":
            return True
        return False

    def _single_line_endpoints(items: list):
        if len(items) == 1 and items[0][0] == "l":
            return items[0][1], items[0][2]
        if len(items) == 2 and items[0][0] == "l" and items[1][0] == "l":
            p1, p2 = items[0][1], items[0][2]
            q1, q2 = items[1][1], items[1][2]
            if abs(p1.x - q2.x) <= 0.05 and abs(p1.y - q2.y) <= 0.05 and abs(p2.x - q1.x) <= 0.05 and abs(p2.y - q1.y) <= 0.05:
                return p1, p2
        return None

    # 1. Walk extended drawings with (group, clip) stack
    ext_draws = orig_page.get_drawings(extended=True)
    stack = []
    has_custom_page_bg = False
    page_bg_rgb = (1.0, 1.0, 1.0)
    page_bg_seq = -10
    grid_segs = []
    hairline_segs = []
    native_draws = []
    complex_draws = []
    transparent_groups = []
    non_rect_clips = []

    for d in ext_draws:
        lvl = d.get("level", 0)
        while stack and stack[-1].get("level", 0) >= lvl:
            stack.pop()
        tp = d.get("type")
        if tp == "group":
            op = float(d.get("opacity", 1.0))
            if op < 0.995 and d.get("rect") is not None:
                transparent_groups.append((d["rect"], op))
            stack.append(d)
            continue
        if tp == "clip":
            c_items = d.get("items") or []
            if c_items and not (len(c_items) == 1 and c_items[0][0] == "re"):
                sc = d.get("scissor")
                if sc is not None:
                    non_rect_clips.append((sc, c_items))
            stack.append(d)
            continue
        if tp not in ("f", "s", "fs"):
            continue

        gop = 1.0
        clip_r = pymupdf.Rect(pr)
        inner_non_rect_clip = None
        for s in stack:
            if s.get("type") == "group":
                gop *= float(s.get("opacity", 1.0))
            elif s.get("type") == "clip":
                sc = s.get("scissor")
                if sc is not None:
                    clip_r &= sc
                c_items = s.get("items") or []
                if c_items and not (len(c_items) == 1 and c_items[0][0] == "re") and len(c_items) <= 200:
                    inner_non_rect_clip = (sc, c_items)

        fop = (float(d["fill_opacity"]) if d.get("fill_opacity") is not None else 1.0) * gop if d.get("fill") is not None else 0.0
        sop = (float(d["stroke_opacity"]) if d.get("stroke_opacity") is not None else 1.0) * gop if d.get("color") is not None else 0.0
        if fop < 0.005 and sop < 0.005:
            continue

        raw_r = pymupdf.Rect(d["rect"])
        is_axis_line = (raw_r.width < 0.1 and raw_r.height >= 0.1) or (raw_r.height < 0.1 and raw_r.width >= 0.1)
        if is_axis_line:
            if not (raw_r + (-0.5, -0.5, 0.5, 0.5)).intersects(clip_r):
                continue
            vis_r = pymupdf.Rect(
                max(clip_r.x0, raw_r.x0),
                max(clip_r.y0, raw_r.y0),
                min(clip_r.x1, raw_r.x1),
                min(clip_r.y1, raw_r.y1),
            )
            if vis_r.x1 < vis_r.x0 or vis_r.y1 < vis_r.y0 or (vis_r.width < 0.1 and vis_r.height < 0.1):
                continue
        else:
            vis_r = raw_r & clip_r
            if vis_r.is_empty or (vis_r.width < 0.1 and vis_r.height < 0.1):
                continue

        items = d.get("items") or []
        seqno = int(d.get("seqno", 0))

        # Full-page solid fill -> capture as editable page background only if non-white
        if vis_r.width >= pw * 0.95 and vis_r.height >= ph * 0.95 and d.get("fill") is not None and fop >= 0.95 and sop < 0.005:
            if seqno <= 4:
                fr = d["fill"]
                if not (len(fr) >= 3 and fr[0] >= 0.985 and fr[1] >= 0.985 and fr[2] >= 0.985):
                    has_custom_page_bg = True
                    page_bg_rgb = fr
                    page_bg_seq = min(page_bg_seq, seqno)
                continue

        # Substitute non-rectangular clip geometry when a filled 're' covers the entire clip
        if tp == "f" and len(items) == 1 and items[0][0] == "re" and inner_non_rect_clip is not None:
            c_sc, c_items = inner_non_rect_clip
            if c_sc is not None:
                inter = raw_r & c_sc
                if not inter.is_empty and inter.get_area() >= 0.92 * max(1e-3, c_sc.get_area()):
                    items = c_items
                    vis_r = c_sc & clip_r

        rec = {
            "seqno": seqno,
            "type": tp,
            "items": items,
            "rect": raw_r,
            "vis_rect": vis_r,
            "fill": d.get("fill") if fop >= 0.005 else None,
            "fill_op": fop,
            "stroke": d.get("color") if sop >= 0.005 else None,
            "stroke_op": sop,
            "width": float(d.get("width") or 0.75),
            "dashes": d.get("dashes"),
            "lineCap": d.get("lineCap"),
            "lineJoin": d.get("lineJoin"),
            "closePath": bool(d.get("closePath", False)),
            "even_odd": bool(d.get("even_odd", False)),
        }

        min_dim = min(vis_r.width, vis_r.height)
        max_dim = max(vis_r.width, vis_r.height)

        # Classify into translucent grid segment, opaque/thin hairline segment, complex clipart, or native shape
        if (
            len(items) == 1
            and items[0][0] in ("re", "l")
            and min_dim <= 1.5
            and max_dim >= 8.0
            and max(fop, sop) <= 0.35
        ):
            grid_segs.append(rec)
        elif (
            len(items) == 1
            and items[0][0] == "re"
            and rec["fill"] is not None
            and rec["stroke"] is None
            and min_dim <= 3.5
            and max_dim >= 4.0
            and max_dim >= 3.0 * max(0.1, min_dim)
        ):
            hairline_segs.append(rec)
        elif len(items) > 400:
            complex_draws.append(rec)
        else:
            native_draws.append(rec)

    # Pull tiny companion paths that sit inside non-background complex clipart (nearby in seqno)
    if complex_draws:
        c_boxes = [
            (cd["vis_rect"] + (-2.0, -2.0, 2.0, 2.0), cd["seqno"])
            for cd in complex_draws
            if not _is_large_bg(cd)
        ]
        if c_boxes:
            kept_native = []
            for nd in native_draws:
                nr = nd["vis_rect"]
                area = nr.width * nr.height
                if (
                    area < 3600.0
                    and nr.width < 90.0
                    and nr.height < 90.0
                    and not _is_hairline_or_line(nd)
                    and any(
                        abs(nd["seqno"] - cseq) <= 20
                        and (cb.contains(nr) or (cb.intersects(nr) and (cb & nr).get_area() >= 0.75 * max(1e-3, area)))
                        for cb, cseq in c_boxes
                    )
                ):
                    complex_draws.append(nd)
                else:
                    kept_native.append(nd)
            native_draws = kept_native

    # 2. Match embedded rasters to bboxlog seqnos + transparent groups + non-rect clips
    raster_objects = []
    if not skip_rasters:
        bboxlog = orig_page.get_bboxlog()
        img_seq_pool = [(sq, pymupdf.Rect(bb)) for sq, (kind, bb) in enumerate(bboxlog) if kind == "fill-image"]
        used_img_seqs = set()

        imgs_full = {im[0]: im for im in orig_page.get_images(full=True)}
        inline_rects = []
        for r_info in orig_page.get_image_info(xrefs=True):
            rb = pymupdf.Rect(r_info["bbox"])
            vis_rb = rb & pr
            if vis_rb.is_empty or vis_rb.width < 0.5 or vis_rb.height < 0.5:
                continue
            best_sq = 1
            best_idx = -1
            best_dist = 1e9
            for bi, (sq, bbr) in enumerate(img_seq_pool):
                if bi in used_img_seqs:
                    continue
                dist = abs(bbr.x0 - rb.x0) + abs(bbr.y0 - rb.y0) + abs(bbr.x1 - rb.x1) + abs(bbr.y1 - rb.y1)
                if dist < best_dist:
                    best_dist = dist
                    best_sq = sq
                    best_idx = bi
            if best_idx >= 0 and best_dist < 40.0:
                used_img_seqs.add(best_idx)

            if r_info["xref"] == 0:
                inline_rects.append({"seqno": best_sq, "vis_rect": vis_rb})
                continue

            try:
                r_pil = extract_raster_fn(orig_doc, orig_page, r_info, imgs_full)
            except Exception:
                continue

            for c_sc, c_items in non_rect_clips:
                inter = rb & c_sc
                if not inter.is_empty and inter.get_area() >= 0.65 * max(1e-3, vis_rb.get_area()) and c_sc.get_area() <= 1.35 * max(1e-3, rb.get_area()):
                    r_pil = _apply_non_rect_clip_mask(r_pil, rb, c_items)
                    break

            if rb.width > 0.5 and rb.height > 0.5 and (rb.x0 < pr.x0 - 0.5 or rb.y0 < pr.y0 - 0.5 or rb.x1 > pr.x1 + 0.5 or rb.y1 > pr.y1 + 0.5):
                cx0 = max(0, int(round((vis_rb.x0 - rb.x0) * r_pil.width / rb.width)))
                cy0 = max(0, int(round((vis_rb.y0 - rb.y0) * r_pil.height / rb.height)))
                cx1 = min(r_pil.width, int(round((vis_rb.x1 - rb.x0) * r_pil.width / rb.width)))
                cy1 = min(r_pil.height, int(round((vis_rb.y1 - rb.y0) * r_pil.height / rb.height)))
                if cx1 > cx0 and cy1 > cy0:
                    r_pil = r_pil.crop((cx0, cy0, cx1, cy1))

            eff_op = 1.0
            for g_rect, g_op in transparent_groups:
                inter = vis_rb & g_rect
                if not inter.is_empty and inter.get_area() >= 0.80 * max(1e-3, vis_rb.get_area()):
                    eff_op = min(eff_op, g_op)
            if eff_op < 0.995:
                arr = np.array(r_pil)
                arr[:, :, 3] = np.clip(arr[:, :, 3].astype(np.float32) * eff_op, 0, 255).astype(np.uint8)
                r_pil = Image.fromarray(arr, mode="RGBA")

            raster_objects.append((best_sq, (vis_rb.x0, vis_rb.y0, vis_rb.x1, vis_rb.y1), r_pil, f"pic_p{pno:03d}"))

        if inline_rects:
            for cl in _cluster_rects(inline_rects, pad=1.0):
                ux0 = min(x["vis_rect"].x0 for x in cl)
                uy0 = min(x["vis_rect"].y0 for x in cl)
                ux1 = max(x["vis_rect"].x1 for x in cl)
                uy1 = max(x["vis_rect"].y1 for x in cl)
                sq = min(x["seqno"] for x in cl)
                clip_r = pymupdf.Rect(ux0, uy0, ux1, uy1) & pr
                if clip_r.width >= 1.0 and clip_r.height >= 1.0:
                    pix = bg_page.get_pixmap(dpi=dpi, clip=clip_r, alpha=False)
                    pil = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    raster_objects.append((sq, (clip_r.x0, clip_r.y0, clip_r.x1, clip_r.y1), pil, f"inl_p{pno:03d}"))

    # 3. Render complex vector clipart clusters as isolated transparent PNGs
    complex_objects = []
    if complex_draws:
        large_complex = [cd for cd in complex_draws if _is_large_bg(cd)]
        small_complex = [cd for cd in complex_draws if not _is_large_bg(cd)]
        clusters = [[cd] for cd in large_complex]
        if small_complex:
            clusters.extend(_cluster_rects(small_complex, pad=1.0, max_seq_gap=25))
        for cl in clusters:
            res = _render_isolated_vector_cluster(cl, pr, dpi=dpi)
            if res is not None:
                c_bbox, c_pil = res
                sq = min(d["seqno"] for d in cl)
                complex_objects.append((sq, c_bbox, c_pil, f"art_p{pno:03d}"))

    # 4. Render Type3 outline/halo objects as isolated transparent PNGs
    t3_objects = []
    if type3_entries:
        for sq, tb, tpil in _render_type3_halos_isolated(orig_doc, page_idx, type3_entries, remove_image_do_fn, dpi=dpi):
            t3_objects.append((sq, tb, tpil, f"halo_p{pno:03d}"))

    # 5. Merge grid lines & split hairlines
    merged_grids = _merge_collinear_grid_lines(grid_segs, gap_tol=4.0)
    merged_hairlines = _merge_collinear_grid_lines(hairline_segs, gap_tol=1.5)

    # 6. Build unified Z-ordered scene list (all strictly behindDoc=1)
    scene = []  # (seqno, kind, payload)
    if has_custom_page_bg:
        scene.append((page_bg_seq, "page_bg", page_bg_rgb))
    for mg in merged_grids:
        scene.append((mg["seqno"], "grid_line", mg))
    for mh in merged_hairlines:
        scene.append((mh["seqno"], "hairline", mh))
    for nd in native_draws:
        scene.append((nd["seqno"], "vec_shape", nd))
    for sq, bb, pil, tag in raster_objects:
        scene.append((sq, "image", (bb, pil, tag)))
    for sq, bb, pil, tag in complex_objects:
        scene.append((sq, "image", (bb, pil, tag)))
    for sq, bb, pil, tag in t3_objects:
        scene.append((sq, "image", (bb, pil, tag)))

    scene.sort(key=lambda item: item[0])

    anchors = []
    pic_count = 0
    shape_count = 0
    img_counter = 0

    for z_idx, (seqno, kind, payload) in enumerate(scene):
        rel_h = 251658240 + z_idx * 64
        if kind == "page_bg":
            anchors.append(
                _make_rect_shape_anchor(
                    doc_id=id_gen.next_doc_id(),
                    name=f"page_bg_p{pno:03d}",
                    x_pt=0.0,
                    y_pt=0.0,
                    w_pt=pw,
                    h_pt=ph,
                    rel_height=rel_h,
                    fill_rgb=payload,
                    fill_op=1.0,
                )
            )
            shape_count += 1
        elif kind == "grid_line":
            gr = payload["rect"]
            anchors.append(
                _make_rect_shape_anchor(
                    doc_id=id_gen.next_doc_id(),
                    name=f"grid_p{pno:03d}_{shape_count}",
                    x_pt=gr.x0,
                    y_pt=gr.y0,
                    w_pt=gr.width,
                    h_pt=gr.height,
                    rel_height=rel_h,
                    fill_rgb=payload["rgb"],
                    fill_op=payload["op"],
                )
            )
            shape_count += 1
        elif kind == "hairline":
            hr = payload["rect"]
            anchors.append(
                _make_rect_shape_anchor(
                    doc_id=id_gen.next_doc_id(),
                    name=f"line_p{pno:03d}_{shape_count}",
                    x_pt=hr.x0,
                    y_pt=hr.y0,
                    w_pt=hr.width,
                    h_pt=hr.height,
                    rel_height=rel_h,
                    fill_rgb=payload["rgb"],
                    fill_op=payload["op"],
                )
            )
            shape_count += 1
        elif kind == "vec_shape":
            nd = payload
            items = nd["items"]
            vr = nd["vis_rect"]
            line_pts = _single_line_endpoints(items) if nd["fill"] is None else None
            if line_pts is not None:
                xml_s = _make_line_shape_anchor(
                    doc_id=id_gen.next_doc_id(),
                    name=f"vec_line_p{pno:03d}_{shape_count}",
                    p1=line_pts[0],
                    p2=line_pts[1],
                    rel_height=rel_h,
                    stroke_rgb=nd["stroke"],
                    stroke_op=nd["stroke_op"],
                    stroke_w=nd["width"],
                    dashes=nd["dashes"],
                    line_cap=nd["lineCap"],
                    line_join=nd["lineJoin"],
                )
            elif len(items) == 1 and items[0][0] == "re":
                xml_s = _make_rect_shape_anchor(
                    doc_id=id_gen.next_doc_id(),
                    name=f"rect_p{pno:03d}_{shape_count}",
                    x_pt=vr.x0,
                    y_pt=vr.y0,
                    w_pt=vr.width,
                    h_pt=vr.height,
                    rel_height=rel_h,
                    fill_rgb=nd["fill"],
                    fill_op=nd["fill_op"],
                    stroke_rgb=nd["stroke"],
                    stroke_op=nd["stroke_op"],
                    stroke_w=nd["width"],
                    dashes=nd["dashes"],
                    line_cap=nd["lineCap"],
                    line_join=nd["lineJoin"],
                )
            else:
                frame_r = (
                    nd["rect"]
                    if (
                        nd["rect"].x0 >= -50
                        and nd["rect"].y0 >= -50
                        and nd["rect"].x1 <= pw + 50
                        and nd["rect"].y1 <= ph + 50
                    )
                    else vr
                )
                xml_s = _make_custgeom_shape_anchor(
                    doc_id=id_gen.next_doc_id(),
                    name=f"shape_p{pno:03d}_{shape_count}",
                    rect=frame_r,
                    items=items,
                    rel_height=rel_h,
                    fill_rgb=nd["fill"],
                    fill_op=nd["fill_op"],
                    stroke_rgb=nd["stroke"],
                    stroke_op=nd["stroke_op"],
                    stroke_w=nd["width"],
                    dashes=nd["dashes"],
                    line_cap=nd["lineCap"],
                    line_join=nd["lineJoin"],
                    close_path=nd["closePath"],
                )
            if xml_s:
                anchors.append(xml_s)
                shape_count += 1
        elif kind == "image":
            bb, pil_img, tag = payload
            buf = io.BytesIO()
            pil_img.save(buf, format="PNG", optimize=True)
            img_counter += 1
            fname = f"{tag}_{img_counter}.png"
            rid = id_gen.next_rel_id()
            media_blobs.append((f"word/media/{fname}", buf.getvalue()))
            doc_rels.append(
                f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{fname}"/>'
            )
            bx0, by0, bx1, by1 = bb
            anchors.append(
                make_pic_anchor_fn(
                    doc_id=id_gen.next_doc_id(),
                    name=f"{tag}_{img_counter}",
                    rel_id=rid,
                    x_pt=bx0,
                    y_pt=by0,
                    w_pt=bx1 - bx0,
                    h_pt=by1 - by0,
                    rel_height=rel_h,
                    behind_doc=1,
                )
            )
            pic_count += 1

    return anchors, pic_count, shape_count
