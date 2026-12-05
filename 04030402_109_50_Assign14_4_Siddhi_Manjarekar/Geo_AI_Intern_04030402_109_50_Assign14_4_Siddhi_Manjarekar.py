import math
import random
from pathlib import Path
import xlsxwriter

CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "04030402",
    "variation_number": "109",
    "assign_no": 14,
    "variety": "4",
    "your_name": "Siddhi_Manjarekar",
    "total_questions": 50,
    "time_in_seconds": 150,
    "difficulty": 2,
}

COLUMNS = [
    "Sr. No", "Question Type", "Answer Type", "Topic Number", "Question (Text Only)",
    "Correct Answer 1", "Correct Answer 2", "Correct Answer 3", "Correct Answer 4",
    "Wrong Answer 1", "Wrong Answer 2", "Wrong Answer 3", "Time in seconds",
    "Difficulty Level", "Question (Image/ Audio/ Video)", "Contributor's Registered mailId",
    "Solution (Text Only)", "Solution (Image/ Audio/ Video)", "Variation Number"
]

def pt(bx, by, r, deg):
    rad = math.radians(deg)
    return round(bx + r * math.cos(rad), 2), round(by - r * math.sin(rad), 2)

def arrowhead_polygon_svg(tip_x, tip_y, deg):
    rad = math.radians(deg)
    p1x = tip_x - 8 * math.cos(rad - math.radians(25))
    p1y = tip_y + 8 * math.sin(rad - math.radians(25))
    p2x = tip_x - 8 * math.cos(rad + math.radians(25))
    p2y = tip_y + 8 * math.sin(rad + math.radians(25))
    return f"<polygon points='{tip_x:.1f},{tip_y:.1f} {p1x:.1f},{p1y:.1f} {p2x:.1f},{p2y:.1f}' fill='black'/>"

def _minor_arc_flags(deg1, deg2):
    diff = (deg2 - deg1) % 360
    return (0, 0) if diff <= 180 else (0, 1)

def _arc_bisector_deg(deg1, deg2):
    diff = (deg2 - deg1) % 360
    return deg1 + diff / 2.0 if diff <= 180 else deg1 - (360 - diff) / 2.0

def _arc_label_point(cx, cy, deg1, deg2, label_r):
    return pt(cx, cy, label_r, _arc_bisector_deg(deg1, deg2))

def ray_len_to_margin(cx, cy, deg, width=300, height=250, margin=30):
    rad = math.radians(deg)
    cos_a = math.cos(rad)
    sin_a = -math.sin(rad)
    cand = []
    if abs(cos_a) > 1e-4:
        cand.append((width - margin - cx) / cos_a if cos_a > 0 else (margin - cx) / cos_a)
    if abs(sin_a) > 1e-4:
        cand.append((height - margin - cy) / sin_a if sin_a > 0 else (margin - cy) / sin_a)
    pos_cand = [c for c in cand if c > 0]
    return min(pos_cand) if pos_cand else 75.0

LABEL_FONT_SIZE = 14
ANGLE_FONT_SIZE = 12
FONT_WEIGHT = "bold"
HALO = " paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'"

def clamp_label(lx, ly, width=300, height=250, margin=18):
    return max(margin, min(width - margin, lx)), max(margin, min(height - margin, ly))

def angle_mark_svg(cx, cy, deg1, deg2, label, dashed=False, arc_r=16, label_pt=None, label_r=28, show_arc=True):
    large, sweep = _minor_arc_flags(deg1, deg2)
    sx, sy = pt(cx, cy, arc_r, deg1)
    ex, ey = pt(cx, cy, arc_r, deg2)
    dash_attr = " stroke-dasharray='2,2'" if dashed else ""
    if label_pt:
        lx, ly = label_pt
    else:
        lx, ly = _arc_label_point(cx, cy, deg1, deg2, label_r)
    arc_path = f"<path d='M {sx:.1f},{sy:.1f} A {arc_r:.1f},{arc_r:.1f} 0 {large},{sweep} {ex:.1f},{ey:.1f}' fill='none' stroke='black' stroke-width='1'{dash_attr}/>" if show_arc else ""
    fs = 10 if label == "●" else ANGLE_FONT_SIZE
    y_off = 3.3 if label == "●" else 4.0
    text_path = f"<text x='{lx:.1f}' y='{ly + y_off:.1f}' font-size='{fs}' font-weight='{FONT_WEIGHT}'{HALO} text-anchor='middle'>{label}</text>" if label else ""
    return f"{arc_path}{text_path}"

def _seg_point_dist(px, py, ax, ay, bx, by):
    dx, dy = bx - ax, by - ay
    if dx == 0 and dy == 0:
        return math.hypot(px - ax, py - ay)
    t = max(0.0, min(1.0, ((px - ax) * dx + (py - ay) * dy) / (dx * dx + dy * dy)))
    cx, cy = ax + t * dx, ay + t * dy
    return math.hypot(px - cx, py - cy)

def _angle_in_sector(deg, deg1, deg2):
    d1 = deg1 % 360
    d2 = deg2 % 360
    diff = (d2 - d1) % 360
    if diff <= 180:
        start, span = d1, diff
    else:
        start, span = d2, 360 - diff
    test = (deg - start) % 360
    return test <= span

def _point_arc_dist(px, py, cx, cy, deg1, deg2, r_arc):
    r_cand = math.hypot(px - cx, py - cy)
    cand_deg = math.degrees(math.atan2(-(py - cy), px - cx)) % 360
    if _angle_in_sector(cand_deg, deg1, deg2):
        return abs(r_cand - r_arc)
    else:
        e1x, e1y = pt(cx, cy, r_arc, deg1)
        e2x, e2y = pt(cx, cy, r_arc, deg2)
        return min(math.hypot(px - e1x, py - e1y), math.hypot(px - e2x, py - e2y))

def _label_bbox(lx, ly, label, font_size):
    if label == "●":
        r = 3.0
        return (lx - r, ly - r, lx + r, ly + r)
    w = sum((0.52 if ch == "°" else 0.70) * font_size for ch in label)
    hw = w / 2.0
    y_base = ly + 4.0
    return (lx - hw, y_base - 0.82 * font_size, lx + hw, y_base + 0.14 * font_size)

def _rect_point_dist(px, py, rect):
    x0, y0, x1, y1 = rect
    dx = max(x0 - px, 0.0, px - x1)
    dy = max(y0 - py, 0.0, py - y1)
    return math.hypot(dx, dy)

def _rect_rect_dist(r1, r2):
    dx = max(r1[0] - r2[2], r2[0] - r1[2], 0.0)
    dy = max(r1[1] - r2[3], r2[1] - r1[3], 0.0)
    return math.hypot(dx, dy)

def _rect_seg_dist(rect, ax, ay, bx, by):
    x0, y0, x1, y1 = rect
    dx, dy = bx - ax, by - ay
    t0, t1 = 0.0, 1.0
    for p, q in ((-dx, ax - x0), (dx, x1 - ax), (-dy, ay - y0), (dy, y1 - ay)):
        if abs(p) < 1e-9:
            if q < 0:
                break
        else:
            r = q / p
            if p < 0:
                if r > t1:
                    break
                if r > t0:
                    t0 = r
            else:
                if r < t0:
                    break
                if r < t1:
                    t1 = r
    else:
        if t0 <= t1:
            return 0.0
    return min(
        _rect_point_dist(ax, ay, rect),
        _rect_point_dist(bx, by, rect),
        _seg_point_dist(x0, y0, ax, ay, bx, by),
        _seg_point_dist(x1, y0, ax, ay, bx, by),
        _seg_point_dist(x0, y1, ax, ay, bx, by),
        _seg_point_dist(x1, y1, ax, ay, bx, by),
    )

def _sample_arc_points(cx, cy, deg1, deg2, r_arc, step_deg=4.0):
    d1 = deg1 % 360
    d2 = deg2 % 360
    diff = (d2 - d1) % 360
    if diff <= 180:
        start, span = d1, diff
    else:
        start, span = d2, 360.0 - diff
    steps = max(4, int(math.ceil(span / step_deg)))
    return [pt(cx, cy, r_arc, start + span * k / steps) for k in range(steps + 1)]

def _rect_arcs_dist(rect, arc_point_sets):
    if not arc_point_sets:
        return 999.0
    best = 999.0
    for pts in arc_point_sets:
        for px, py in pts:
            d = _rect_point_dist(px, py, rect)
            if d < best:
                best = d
    return best

def _arrowhead_segs(tip_x, tip_y, deg):
    rad = math.radians(deg)
    p1x = tip_x - 8 * math.cos(rad - math.radians(25))
    p1y = tip_y + 8 * math.sin(rad - math.radians(25))
    p2x = tip_x - 8 * math.cos(rad + math.radians(25))
    p2y = tip_y + 8 * math.sin(rad + math.radians(25))
    return [(tip_x, tip_y, p1x, p1y), (tip_x, tip_y, p2x, p2y), (p1x, p1y, p2x, p2y)]

def _label_pos(bx, by, candidate_dirs, segments, label_text="A", font_size=LABEL_FONT_SIZE, arc_point_sets=None, min_clear=5.0, placed_bboxes=None):
    dirs = list(candidate_dirs) + [d for d in range(0, 360, 30) if d not in candidate_dirs]
    best_pt, best_clear = None, -1.0
    for dist in (16, 20, 24, 28, 34, 40):
        for side_deg in dirs:
            cand = pt(bx, by, dist, side_deg)
            rect = _label_bbox(cand[0], cand[1], label_text, font_size)
            clear_seg = min(_rect_seg_dist(rect, ax, ay, bxp, byp) for ax, ay, bxp, byp in segments)
            clear_arc = _rect_arcs_dist(rect, arc_point_sets)
            clear_lbl = min((_rect_rect_dist(rect, b) for b in placed_bboxes), default=999.0) if placed_bboxes else 999.0
            clearance = min(clear_seg, clear_arc, clear_lbl)
            if clearance >= min_clear:
                return cand
            if clearance > best_clear:
                best_clear, best_pt = clearance, cand
    return best_pt

def sector_cand(cx, cy, a, r, off):
        """Return a candidate point strictly inside the angle sector at radius r."""
        bis = _arc_bisector_deg(a["deg1"], a["deg2"])
        span = (a["deg2"] - a["deg1"]) % 360
        if span > 180:
            span = 360 - span
        # Keep offset well within the sector bounds (leave 5° margin from edges)
        limit = max(0.0, span / 2.0 - 5.0)
        off = max(-limit, min(limit, off))
        return pt(cx, cy, r, bis + off)

def generate_parallel_transversal_svg(t1, t2, b1, b2, v1, v2, o_pt, n_pt, transversal_slope_deg, tilt_deg=0, arcs=None):
    width, height = 300, 280
    xc, yc = 150, 140
    half_len = 56.0
    ox, oy = pt(xc, yc, half_len, transversal_slope_deg)
    nx, ny = pt(xc, yc, half_len, transversal_slope_deg + 180)
    trans_deg_no = transversal_slope_deg % 360
    margin_line = 22.0
    len_t1 = min(85.0, ray_len_to_margin(ox, oy, tilt_deg + 180, width, height, margin_line))
    len_t2 = min(85.0, ray_len_to_margin(ox, oy, tilt_deg, width, height, margin_line))
    t1x, t1y = pt(ox, oy, len_t1, tilt_deg + 180)
    t2x, t2y = pt(ox, oy, len_t2, tilt_deg)
    b1x, b1y = pt(nx, ny, len_t1, tilt_deg + 180)
    b2x, b2y = pt(nx, ny, len_t2, tilt_deg)
    len_v1 = min(46.0, ray_len_to_margin(ox, oy, trans_deg_no, width, height, margin_line))
    len_v2 = min(46.0, ray_len_to_margin(nx, ny, trans_deg_no + 180, width, height, margin_line))
    v1x, v1y = pt(ox, oy, len_v1, trans_deg_no)
    v2x, v2y = pt(nx, ny, len_v2, trans_deg_no + 180)
    segs = [(t1x, t1y, t2x, t2y), (b1x, b1y, b2x, b2y), (v2x, v2y, v1x, v1y)]
    obstacle_segs = list(segs)
    for tip_x, tip_y, d_deg in (
        (t2x, t2y, tilt_deg),
        (t1x, t1y, tilt_deg + 180),
        (b2x, b2y, tilt_deg),
        (b1x, b1y, tilt_deg + 180),
        (v1x, v1y, trans_deg_no),
        (v2x, v2y, trans_deg_no + 180),
    ):
        obstacle_segs.extend(_arrowhead_segs(tip_x, tip_y, d_deg))

    arcs = arcs or []
    arcs_by_vertex = {"O": [], "N": []}
    for a in arcs:
        arcs_by_vertex[a["vertex"]].append(a)
    arc_label_pt = {}
    arc_radius = {}
    arc_point_sets = []
    placed_bboxes = []
    for vertex, vlist in arcs_by_vertex.items():
        cx, cy = (ox, oy) if vertex == "O" else (nx, ny)
        for a in vlist:
            arc_radius[id(a)] = 16
            if a.get("show_arc", True):
                arc_point_sets.append(_sample_arc_points(cx, cy, a["deg1"], a["deg2"], arc_radius[id(a)]))

    def place_and_reserve(bx, by, dirs, label_text, min_clear=5.0):
        p = _label_pos(
            bx, by, dirs, obstacle_segs,
            label_text=label_text, font_size=LABEL_FONT_SIZE,
            arc_point_sets=arc_point_sets, min_clear=min_clear,
            placed_bboxes=placed_bboxes,
        )
        placed_bboxes.append(_label_bbox(p[0], p[1], label_text, LABEL_FONT_SIZE))
        return p

    # Place arc labels (bullets and angle values) using bbox-aware sector-safe positioning
    for a in arcs:
        lbl = a["label"]
        if not lbl:
            arc_label_pt[id(a)] = None
            continue
        cx, cy = (ox, oy) if a["vertex"] == "O" else (nx, ny)
        is_bullet = lbl == "●"
        if is_bullet:
            search_passes = [
                ((10.5, 10.0, 11.0, 9.5, 11.5, 9.0, 8.5), (0, 3, -3, 6, -6, 10, -10)),
            ]
            need_lbl, need_seg, need_arc = 5.0, 1.8, 2.2
        else:
            search_passes = [
                ((26, 28, 30, 32, 34, 36, 39, 42, 46), (0, 3, -3)),
                ((26, 28, 30, 32, 34, 36, 39, 42, 46, 50, 54), (0, 4, -4, 8, -8, 12, -12, 16, -16, 20, -20, 25, -25)),
            ]
            need_lbl, need_seg, need_arc = 8.0, 4.5, 4.5

        best, best_score, done = None, -1e9, False
        for radii, offsets in search_passes:
            for r_try in radii:
                for off in offsets:
                    trial = sector_cand(cx, cy, a, r_try, off)
                    rect = _label_bbox(trial[0], trial[1], lbl, ANGLE_FONT_SIZE)
                    clear_lbl = min((_rect_rect_dist(rect, b) for b in placed_bboxes), default=999.0)
                    clear_seg = min(_rect_seg_dist(rect, ax, ay, bx, by) for ax, ay, bx, by in obstacle_segs)
                    clear_arc = _rect_arcs_dist(rect, arc_point_sets)
                    if is_bullet and clear_arc < 1.8:
                        continue
                    score = min(clear_lbl / need_lbl, clear_seg / need_seg, clear_arc / need_arc)
                    if clear_lbl >= need_lbl and clear_seg >= need_seg and clear_arc >= need_arc:
                        best, done = trial, True
                        break
                    if score > best_score:
                        best_score, best = score, trial
                if done:
                    break
            if done:
                break
        arc_label_pt[id(a)] = best
        placed_bboxes.append(_label_bbox(best[0], best[1], lbl, ANGLE_FONT_SIZE))

    def place_vertex_label(cx, cy, v_arcs, tilt_d, trans_d, label_text):
        quadrant_dirs = [
            (tilt_d + 45) % 360,
            (tilt_d + 135) % 360,
            (tilt_d + 225) % 360,
            (tilt_d + 315) % 360,
        ]
        all_dirs = quadrant_dirs + [d for d in range(0, 360, 15) if d not in quadrant_dirs]
        best_cand = None
        best_score = -999999.0

        for dist in (16.0, 20.0, 24.0, 28.0):
            for side_deg in all_dirs:
                cand_x, cand_y = pt(cx, cy, dist, side_deg)
                rect = _label_bbox(cand_x, cand_y, label_text, LABEL_FONT_SIZE)

                clear_seg = min(_rect_seg_dist(rect, ax, ay, bxp, byp) for ax, ay, bxp, byp in obstacle_segs)
                clear_arc = _rect_arcs_dist(rect, arc_point_sets)
                clear_lbl = min((_rect_rect_dist(rect, b) for b in placed_bboxes), default=999.0)

                min_clear = min(clear_seg, clear_arc, clear_lbl)

                in_arc_penalty = 0.0
                for a in v_arcs:
                    if _angle_in_sector(side_deg, a["deg1"], a["deg2"]):
                        in_arc_penalty += 15.0

                score = min_clear * 2.0 - in_arc_penalty - dist * 0.1

                if clear_seg >= 4.0 and clear_arc >= 5.0 and clear_lbl >= 5.0 and in_arc_penalty == 0.0:
                    placed_bboxes.append(rect)
                    return (cand_x, cand_y)

                if score > best_score:
                    best_score = score
                    best_cand = (cand_x, cand_y)

        if best_cand:
            placed_bboxes.append(_label_bbox(best_cand[0], best_cand[1], label_text, LABEL_FONT_SIZE))
        return best_cand or (cx, cy)

    # Endpoint letters placed after angle labels so they can dodge them
    lbl_t1 = place_and_reserve(t1x, t1y, [tilt_deg + 90, tilt_deg - 90], t1, min_clear=5.0)
    lbl_t2 = place_and_reserve(t2x, t2y, [tilt_deg + 90, tilt_deg - 90], t2, min_clear=5.0)
    lbl_b1 = place_and_reserve(b1x, b1y, [tilt_deg + 90, tilt_deg - 90], b1, min_clear=5.0)
    lbl_b2 = place_and_reserve(b2x, b2y, [tilt_deg + 90, tilt_deg - 90], b2, min_clear=5.0)
    lbl_v1 = place_and_reserve(v1x, v1y, [trans_deg_no + 90, trans_deg_no - 90], v1, min_clear=5.0)
    lbl_v2 = place_and_reserve(v2x, v2y, [trans_deg_no + 90, trans_deg_no - 90], v2, min_clear=5.0)

    lbl_o = place_vertex_label(ox, oy, arcs_by_vertex.get("O", []), tilt_deg, trans_deg_no, o_pt)
    lbl_n = place_vertex_label(nx, ny, arcs_by_vertex.get("N", []), tilt_deg, trans_deg_no, n_pt)
    arcs_svg = ""
    for a in arcs:
        cx, cy = (ox, oy) if a["vertex"] == "O" else (nx, ny)
        arcs_svg += angle_mark_svg(cx, cy, a["deg1"], a["deg2"], a["label"], dashed=a.get("dashed", False), arc_r=arc_radius[id(a)], label_pt=arc_label_pt[id(a)], show_arc=a.get("show_arc", True))
    xs = [t1x, t2x, b1x, b2x, v1x, v2x, ox, nx]
    ys = [t1y, t2y, b1y, b2y, v1y, v2y, oy, ny]
    for bx0, by0, bx1, by1 in placed_bboxes:
        xs.extend([bx0 - 4, bx1 + 4])
        ys.extend([by0 - 4, by1 + 4])
    for pts in arc_point_sets:
        for ex, ey in pts:
            xs.append(ex)
            ys.append(ey)

    pad = 14.0
    x0, x1 = min(xs) - pad, max(xs) + pad
    y0, y1 = min(ys) - pad, max(ys) + pad
    aspect = width / height
    if (x1 - x0) / (y1 - y0) < aspect:
        need = (y1 - y0) * aspect
        mid = (x0 + x1) / 2.0
        x0, x1 = mid - need / 2.0, mid + need / 2.0
    else:
        need = (x1 - x0) / aspect
        mid = (y0 + y1) / 2.0
        y0, y1 = mid - need / 2.0, mid + need / 2.0
    view_box = f"{x0:.0f} {y0:.0f} {x1 - x0:.0f} {y1 - y0:.0f}"

    return (
        f"<svg width='{width}' height='{height}' viewBox='{view_box}' xmlns='http://www.w3.org/2000/svg'>"
        f"<line x1='{t1x:.1f}' y1='{t1y:.1f}' x2='{t2x:.1f}' y2='{t2y:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{b1x:.1f}' y1='{b1y:.1f}' x2='{b2x:.1f}' y2='{b2y:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{v2x:.1f}' y1='{v2y:.1f}' x2='{v1x:.1f}' y2='{v1y:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{arrowhead_polygon_svg(t2x, t2y, tilt_deg)}{arrowhead_polygon_svg(t1x, t1y, tilt_deg + 180)}"
        f"{arrowhead_polygon_svg(b2x, b2y, tilt_deg)}{arrowhead_polygon_svg(b1x, b1y, tilt_deg + 180)}"
        f"{arrowhead_polygon_svg(v1x, v1y, trans_deg_no)}{arrowhead_polygon_svg(v2x, v2y, trans_deg_no + 180)}"
        f"<circle cx='{ox:.1f}' cy='{oy:.1f}' r='1.0' fill='black'/>"
        f"<circle cx='{nx:.1f}' cy='{ny:.1f}' r='1.0' fill='black'/>"
        f"<text x='{lbl_o[0]:.1f}' y='{lbl_o[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}'{HALO} text-anchor='middle'>{o_pt}</text>"
        f"<text x='{lbl_n[0]:.1f}' y='{lbl_n[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}'{HALO} text-anchor='middle'>{n_pt}</text>"
        f"<text x='{lbl_t1[0]:.1f}' y='{lbl_t1[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}'{HALO} text-anchor='middle'>{t1}</text>"
        f"<text x='{lbl_t2[0]:.1f}' y='{lbl_t2[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}'{HALO} text-anchor='middle'>{t2}</text>"
        f"<text x='{lbl_b1[0]:.1f}' y='{lbl_b1[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}'{HALO} text-anchor='middle'>{b1}</text>"
        f"<text x='{lbl_b2[0]:.1f}' y='{lbl_b2[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}'{HALO} text-anchor='middle'>{b2}</text>"
        f"<text x='{lbl_v1[0]:.1f}' y='{lbl_v1[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}'{HALO} text-anchor='middle'>{v1}</text>"
        f"<text x='{lbl_v2[0]:.1f}' y='{lbl_v2[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}'{HALO} text-anchor='middle'>{v2}</text>"
        f"{arcs_svg}</svg><br>"
    )

def generate_row_data(i):
    letter_sets = [
        ("A", "B", "C", "D", "P", "S", "M", "N"),
        ("C", "D", "E", "F", "R", "U", "X", "Y"),
        ("K", "L", "M", "N", "T", "W", "P", "Q"),
        ("W", "X", "Y", "Z", "C", "F", "A", "B"),
        ("P", "Q", "R", "S", "E", "H", "M", "N"),
        ("A", "B", "C", "D", "X", "Z", "K", "L"),
        ("E", "F", "G", "H", "M", "P", "Q", "R"),
        ("S", "T", "U", "V", "Y", "B", "X", "Z"),
        ("J", "K", "L", "M", "Q", "T", "P", "R"),
        ("B", "C", "D", "E", "H", "K", "F", "G"),
    ]
    set_idx = (i - 1) % len(letter_sets)
    t1, t2, b1, b2, v1, v2, o_pt, n_pt = letter_sets[set_idx]

    # Varying sum values for the given angle pair across 50 questions
    given_sums_list = [
        154, 140, 130, 160, 120, 110, 100, 148, 156, 134,
        144, 136, 152, 126, 158, 116, 164, 108, 168, 104,
        210, 220, 230, 240, 250, 216, 228, 244, 252, 204,
        214, 222, 236, 242, 248, 142, 146, 150, 138, 132,
        218, 226, 232, 238, 246, 114, 122, 128, 162, 166
    ]
    given_sum = given_sums_list[i - 1]
    ans_val = 360 - given_sum

    single_angle = given_sum // 2
    single_supp = 180 - single_angle

    tilt_deg = ((i - 1) * 7 - 14) % 25 - 12
    q_subtype = (i - 1) % 4 + 1

    # Match drawn transversal slope to the exact measure of the given angles:
    # Subtypes 1 & 2 place g1/g2 on the (180 - theta) sectors, so theta = single_supp.
    # Subtypes 3 & 4 place g1/g2 on the (theta) sectors, so theta = single_angle.
    if q_subtype in (1, 2):
        transversal_slope = (tilt_deg + single_supp - 180) % 360
    else:
        transversal_slope = (tilt_deg + single_angle - 180) % 360

    # Naming angles based on geometry layout
    if q_subtype == 1:
        # Given: AMN + DNM = given_sum (alternate interior), find AMP + DNQ
        g1_name = f"{t1}{o_pt}{n_pt}"
        g2_name = f"{b2}{n_pt}{o_pt}"
        req1_name = f"{t1}{o_pt}{v1}"
        req2_name = f"{b2}{n_pt}{v2}"

        q_arcs = [
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": ""},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope, "label": ""},
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": "●", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope + 180, "label": "●", "dashed": True},
        ]
        sol_arcs = [
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": f"{single_angle}°"},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"{single_angle}°"},
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": f"{single_supp}°", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope + 180, "label": f"{single_supp}°", "dashed": True},
        ]
        rel_en = "being alternate interior angles by transversal of two parallel lines.."
        rel_mr = "दोन समांतर रेषांच्या छेदिकेने तयार होणारे आंतर व्युत्क्रम कोन."
        lin_line1 = f"transversal line ${v1}{v2}$"
        lin_line2 = f"transversal line ${v1}{v2}$"
        lin_line1_mr = f"छेदिका रेषा ${v1}{v2}$"
        lin_line2_mr = f"छेदिका रेषा ${v1}{v2}$"
    elif q_subtype == 2:
        # Given: BMP + CNQ = given_sum (alternate exterior), find AMP + DNQ
        g1_name = f"{t2}{o_pt}{v1}"
        g2_name = f"{b1}{n_pt}{v2}"
        req1_name = f"{t1}{o_pt}{v1}"
        req2_name = f"{b2}{n_pt}{v2}"

        q_arcs = [
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope, "label": ""},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": ""},
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": "●", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope + 180, "label": "●", "dashed": True},
        ]
        sol_arcs = [
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"{single_angle}°"},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": f"{single_angle}°"},
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": f"{single_supp}°", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope + 180, "label": f"{single_supp}°", "dashed": True},
        ]
        rel_en = "being alternate exterior angles by transversal of two parallel lines.."
        rel_mr = "दोन समांतर रेषांच्या छेदिकेने तयार होणारे बाह्य व्युत्क्रम कोन."
        lin_line1 = f"line ${t1}{t2}$"
        lin_line2 = f"line ${b1}{b2}$"
        lin_line1_mr = f"रेषा ${t1}{t2}$"
        lin_line2_mr = f"रेषा ${b1}{b2}$"
    elif q_subtype == 3:
        # Given: AMP + CNM = given_sum (corresponding), find BMP + DNM
        g1_name = f"{t1}{o_pt}{v1}"
        g2_name = f"{b1}{n_pt}{o_pt}"
        req1_name = f"{t2}{o_pt}{v1}"
        req2_name = f"{b2}{n_pt}{o_pt}"

        q_arcs = [
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": ""},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": ""},
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope, "label": "●", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope, "label": "●", "dashed": True},
        ]
        sol_arcs = [
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": f"{single_angle}°"},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": f"{single_angle}°"},
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"{single_supp}°", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"{single_supp}°", "dashed": True},
        ]
        rel_en = "being corresponding angles by transversal of two parallel lines.."
        rel_mr = "दोन समांतर रेषांच्या छेदिकेने तयार होणारे संगत कोन."
        lin_line1 = f"line ${t1}{t2}$"
        lin_line2 = f"line ${b1}{b2}$"
        lin_line1_mr = f"रेषा ${t1}{t2}$"
        lin_line2_mr = f"रेषा ${b1}{b2}$"
    else:
        # Given: BMN + CNM = given_sum (alternate interior, pair 2), find AMN + DNM
        g1_name = f"{t2}{o_pt}{n_pt}"
        g2_name = f"{b1}{n_pt}{o_pt}"
        req1_name = f"{t1}{o_pt}{n_pt}"
        req2_name = f"{b2}{n_pt}{o_pt}"

        q_arcs = [
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope + 180, "label": ""},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": ""},
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": "●", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope, "label": "●", "dashed": True},
        ]
        sol_arcs = [
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope + 180, "label": f"{single_angle}°"},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": f"{single_angle}°"},
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": f"{single_supp}°", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"{single_supp}°", "dashed": True},
        ]
        rel_en = "being alternate interior angles by transversal of two parallel lines.."
        rel_mr = "दोन समांतर रेषांच्या छेदिकेने तयार होणारे आंतर व्युत्क्रम कोन."
        lin_line1 = f"line ${t1}{t2}$"
        lin_line2 = f"line ${b1}{b2}$"
        lin_line1_mr = f"रेषा ${t1}{t2}$"
        lin_line2_mr = f"रेषा ${b1}{b2}$"

    q_en = f"Refer the figure given below with two parallel lines and their transversal.<br>If $\\angle {g1_name} + \\angle {g2_name} = {given_sum}^\\circ$, what will be the value of $\\angle {req1_name} + \\angle {req2_name}$?<br>"
    q_mr = f"सोबतच्या आकृतीमध्ये दोन समांतर रेषा आणि त्यांची छेदिका दाखविली आहे.<br>जर $\\angle {g1_name} + \\angle {g2_name} = {given_sum}^\\circ$ असेल तर, $\\angle {req1_name} + \\angle {req2_name}$ चे माप किती?<br>"

    sol_en_steps = (
        f"$1)$ Line ${t1}{t2} \\parallel$ line ${b1}{b2}$ and line ${v1}{v2}$ is the transversal.<br>\n"
        f"$2)$ Given: $\\angle {g1_name} + \\angle {g2_name} = {given_sum}^\\circ$.<br>\n"
        f"$3)$ $\\angle {g1_name} = \\angle {g2_name} . . . .$ {rel_en}<br>\n"
        f"$\\therefore \\angle {g1_name} = \\angle {g2_name} = \\dfrac{{{given_sum}^\\circ}}{{2}} = {single_angle}^\\circ$.<br>\n"
        f"$4)$ $\\angle {req1_name}$ and $\\angle {g1_name}$ form a linear pair of angles on {lin_line1}.<br>\n"
        f"$\\therefore \\angle {req1_name} + \\angle {g1_name} = 180^\\circ$<br>\n"
        f"$\\therefore \\angle {req1_name} + {single_angle}^\\circ = 180^\\circ . . . . $ by putting the value of $\\angle {g1_name}$ from $(3)$.<br>\n"
        f"$\\therefore \\angle {req1_name} = 180^\\circ - {single_angle}^\\circ = {single_supp}^\\circ$.<br>\n"
        f"$5)$ $\\angle {req2_name}$ and $\\angle {g2_name}$ form a linear pair of angles on {lin_line2}.<br>\n"
        f"$\\therefore \\angle {req2_name} + \\angle {g2_name} = 180^\\circ$<br>\n"
        f"$\\therefore \\angle {req2_name} + {single_angle}^\\circ = 180^\\circ . . . . $ by putting the value of $\\angle {g2_name}$ from $(3)$.<br>\n"
        f"$\\therefore \\angle {req2_name} = 180^\\circ - {single_angle}^\\circ = {single_supp}^\\circ$.<br>\n"
        f"$6)$ Calculating the required sum of the two angles from steps $(4)$ and $(5)$ above:<br>\n"
        f"$\\angle {req1_name} + \\angle {req2_name} = {single_supp}^\\circ + {single_supp}^\\circ = {ans_val}^\\circ$.<br>\n"
    )

    sol_mr_steps = (
        f"$1)$ रेषा ${t1}{t2} \\parallel$ रेषा ${b1}{b2}$ असून रेषा ${v1}{v2}$ ही त्यांची छेदिका आहे.<br>\n"
        f"$2)$ दिलेले आहे: $\\angle {g1_name} + \\angle {g2_name} = {given_sum}^\\circ$.<br>\n"
        f"$3)$ $\\angle {g1_name} = \\angle {g2_name} . . . .$ {rel_mr}<br>\n"
        f"$\\therefore \\angle {g1_name} = \\angle {g2_name} = \\dfrac{{{given_sum}^\\circ}}{{2}} = {single_angle}^\\circ$.<br>\n"
        f"$4)$ $\\angle {req1_name}$ आणि $\\angle {g1_name}$ हे {lin_line1_mr} वरील रेषीय जोडीतील कोन आहेत.<br>\n"
        f"$\\therefore \\angle {req1_name} + \\angle {g1_name} = 180^\\circ$<br>\n"
        f"$\\therefore \\angle {req1_name} + {single_angle}^\\circ = 180^\\circ . . . . $ $(3)$ वरून $\\angle {g1_name}$ ची किंमत ठेवून.<br>\n"
        f"$\\therefore \\angle {req1_name} = 180^\\circ - {single_angle}^\\circ = {single_supp}^\\circ$.<br>\n"
        f"$5)$ $\\angle {req2_name}$ आणि $\\angle {g2_name}$ हे {lin_line2_mr} वरील रेषीय जोडीतील कोन आहेत.<br>\n"
        f"$\\therefore \\angle {req2_name} + \\angle {g2_name} = 180^\\circ$<br>\n"
        f"$\\therefore \\angle {req2_name} + {single_angle}^\\circ = 180^\\circ . . . . $ $(3)$ वरून $\\angle {g2_name}$ ची किंमत ठेवून.<br>\n"
        f"$\\therefore \\angle {req2_name} = 180^\\circ - {single_angle}^\\circ = {single_supp}^\\circ$.<br>\n"
        f"$6)$ वरील पायरी $(4)$ आणि $(5)$ वरून विचारलेल्या दोन कोनांची बेरीज करू:<br>\n"
        f"$\\angle {req1_name} + \\angle {req2_name} = {single_supp}^\\circ + {single_supp}^\\circ = {ans_val}^\\circ$.<br>\n"
    )

    # Generate SVGs
    q_svg = generate_parallel_transversal_svg(
        t1, t2, b1, b2, v1, v2, o_pt, n_pt, transversal_slope, tilt_deg, arcs=q_arcs
    )
    sol_svg = generate_parallel_transversal_svg(
        t1, t2, b1, b2, v1, v2, o_pt, n_pt, transversal_slope, tilt_deg, arcs=sol_arcs
    )

    full_question = f"{q_en}#{q_mr}{q_svg}"
    correct_ans = f"${ans_val}^\\circ$.<br>"

    # Misconception-based wrong answers
    distractor_candidates = [
        given_sum,
        180,
        360,
        180 + single_angle,
        360 - single_angle,
        2 * given_sum,
        abs(ans_val - 30),
        ans_val + 30,
    ]

    filtered_d = []
    for d in distractor_candidates:
        if d > 0 and d != ans_val and f"${d}^\\circ$.<br>" not in filtered_d:
            filtered_d.append(f"${d}^\\circ$.<br>")

    fallback = [f"${ans_val+20}^\\circ$.<br>", f"${abs(ans_val-20)}^\\circ$.<br>", f"${360-ans_val}^\\circ$.<br>", f"$150^\\circ$.<br>"]
    for fb in fallback:
        if len(filtered_d) >= 5:
            break
        if fb not in filtered_d and fb != f"${ans_val}^\\circ$.<br>":
            filtered_d.append(fb)

    rng = random.Random(i * 1009 + 53)
    if i == 1:
        wa1, wa2, wa3 = f"${given_sum}^\\circ$.<br>", f"$180^\\circ$.<br>", f"${given_sum + 20}^\\circ$.<br>"
    else:
        chosen_wa = rng.sample(filtered_d, 3)
        wa1, wa2, wa3 = chosen_wa[0], chosen_wa[1], chosen_wa[2]

    sol_en = (
        f"Ans : ${ans_val}^\\circ$.<br>\n"
        f"In the given figure, line ${t1}{t2}$ is parallel to line ${b1}{b2}$, and line ${v1}{v2}$ is their transversal intersecting line ${t1}{t2}$ at point ${o_pt}$ and line ${b1}{b2}$ at point ${n_pt}$.<br>\n"
        f"{sol_svg}"
        f"{sol_en_steps}"
        f"Therefore, ${ans_val}^\\circ$ is the answer.<br>\n"
        f"<span style='color: blue;'>Note : There are many other ways to find this answer by using the properties of angles created due to transversal of two parallel lines. You can explore them yourself.<br></span>\n"
    )

    sol_mr = (
        f"उत्तर : ${ans_val}^\\circ$.<br>\n"
        f"दिलेल्या आकृतीमध्ये, रेषा ${t1}{t2}$ आणि रेषा ${b1}{b2}$ या समांतर रेषा असून रेषा ${v1}{v2}$ ही त्यांची छेदिका आहे, जी रेषा ${t1}{t2}$ ला बिंदू ${o_pt}$ मध्ये आणि रेषा ${b1}{b2}$ ला बिंदू ${n_pt}$ मध्ये छेदते.<br>\n"
        f"{sol_svg}"
        f"{sol_mr_steps}"
        f"म्हणून, ${ans_val}^\\circ$ हे उत्तर.<br>\n"
        f"<span style='color: blue;'>टीप - या प्रश्नाचे उत्तर, दोन समांतर रेषा आणि त्यांची छेदिका यामुळे तयार होणाऱ्या कोनांचे गुणधर्म वापरून इतर पद्धतीने सुद्धा शोधता येऊ शकते.  तुम्ही स्वतः असा प्रयत्न करून पहा.<br></span>\n"
    )

    full_solution = f"{sol_en}#{sol_mr}"

    return [
        i,                                      # Sr. No
        "Text",                                 # Question Type
        1,                                      # Answer Type
        CONFIG["topic_number"],                 # Topic Number
        full_question,                          # Question (Text Only)
        correct_ans,                            # Correct Answer 1
        None,                                   # Correct Answer 2
        None,                                   # Correct Answer 3
        None,                                   # Correct Answer 4
        wa1,                                    # Wrong Answer 1
        wa2,                                    # Wrong Answer 2
        wa3,                                    # Wrong Answer 3
        CONFIG["time_in_seconds"],              # Time in seconds
        CONFIG["difficulty"],                   # Difficulty Level
        None,                                   # Question Image
        CONFIG["contributor_email"],            # Email
        full_solution,                          # Solution Text
        None,                                   # Solution Image
        int(CONFIG["variation_number"])         # Variation Number
    ]

def build_excel():
    output_dir = Path(__file__).parent
    output_filename = (
        f"Geo_AI_Intern_{CONFIG['topic_number']}_{CONFIG['variation_number']}_50_"
        f"Assign{CONFIG['assign_no']}_{CONFIG['variety']}_{CONFIG['your_name']}.xlsx"
    )
    output_path = output_dir / output_filename

    rows = [generate_row_data(i) for i in range(1, CONFIG["total_questions"] + 1)]

    wb = xlsxwriter.Workbook(str(output_path))

    # Sheet 0: Completely empty Instruction sheet
    ws_inst = wb.add_worksheet("Instruction")

    # Sheet 1: Main Questions sheet
    ws_q = wb.add_worksheet("Questions")

    fmt_header = wb.add_format({
        'bold': True, 'font_name': 'Calibri', 'font_size': 11,
        'align': 'left', 'valign': 'top', 'text_wrap': False,
    })
    fmt_general = wb.add_format({
        'font_name': 'Calibri', 'font_size': 11,
        'align': 'left', 'valign': 'top', 'text_wrap': True,
    })
    fmt_topic = wb.add_format({
        'num_format': 49, 'font_name': 'Calibri', 'font_size': 11,
        'align': 'left', 'valign': 'top', 'text_wrap': False,
    })

    # Header row
    ws_q.set_row(0, None, fmt_header)
    for c_idx, col_name in enumerate(COLUMNS):
        ws_q.write_string(0, c_idx, col_name, fmt_header)

    ws_q.freeze_panes(1, 0)

    col_widths = {
        "A": 3, "B": 3, "C": 3, "D": 13, "E": 60, "F": 15,
        "G": 2, "H": 2, "I": 2, "J": 15, "K": 15, "L": 15,
        "M": 5, "N": 3, "O": 3, "P": 5, "Q": 75, "R": 3, "S": 10,
    }
    for col_letter, width in col_widths.items():
        if col_letter == "D":
            ws_q.set_column(3, 3, width, fmt_topic)
        else:
            ws_q.set_column(f"{col_letter}:{col_letter}", width)

    for r_idx, r_data in enumerate(rows, start=1):
        for c_idx, val in enumerate(r_data):
            if val is None:
                continue
            # Column D (index 3) = Topic Number: text format 49, stored in sharedStrings.xml (t='s')
            if c_idx == 3:
                ws_q.write_string(r_idx, c_idx, str(val), fmt_topic)
            elif isinstance(val, bool):
                ws_q.write_string(r_idx, c_idx, str(val), fmt_general)
            elif isinstance(val, (int, float)):
                ws_q.write_number(r_idx, c_idx, val, fmt_general)
            else:
                ws_q.write_string(r_idx, c_idx, str(val), fmt_general)

    # Marker row at Excel row 52 (zero-based index 51): ['****', None, None, '****'] + [None] * 17
    marker_row = ['****', None, None, '****'] + [None] * (len(COLUMNS) - 4)
    for c_idx, val in enumerate(marker_row):
        if val is None:
            continue
        ws_q.write_string(51, c_idx, val, fmt_general)

    # Questions is the active tab (activeTab = 1)
    ws_q.activate()
    wb.close()
    print(f"Successfully generated workbook at: {output_path}")

if __name__ == "__main__":
    build_excel()
