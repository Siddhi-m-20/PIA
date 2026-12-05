# -*- coding: utf-8 -*-
import math
import random
from pathlib import Path
import xlsxwriter

CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "04030402",
    "variation_number": "110",
    "assign_no": 15,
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

DEG = "\u00b0"
LDEG = "^\\circ"

def pt(bx, by, r, deg):
    rad = math.radians(deg)
    return round(bx + r * math.cos(rad), 2), round(by - r * math.sin(rad), 2)

def get_angle_label_pos(vx, vy, ray1_deg, ray2_deg, clearance=32):
    diff = (ray2_deg - ray1_deg) % 360
    bisector_deg = (ray1_deg + diff / 2.0) % 360
    bisector_rad = math.radians(bisector_deg)
    lx = vx + clearance * math.cos(bisector_rad)
    ly = vy - clearance * math.sin(bisector_rad)
    return round(lx, 2), round(ly, 2)

def _minor_arc_flags(deg1, deg2):
    diff = (deg2 - deg1) % 360
    return (0, 0) if diff <= 180 else (0, 1)

def _arc_bisector_deg(deg1, deg2):
    diff = (deg2 - deg1) % 360
    return deg1 + diff / 2.0 if diff <= 180 else deg1 - (360 - diff) / 2.0

def _arc_label_point(cx, cy, deg1, deg2, label_r):
    return get_angle_label_pos(cx, cy, deg1, deg2, clearance=label_r)

def ray_len_to_margin(cx, cy, deg, width=300, height=300, margin=20):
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

LABEL_FONT_SIZE = 16
ANGLE_FONT_SIZE = 12
FONT_WEIGHT = "normal"

def clamp_label(lx, ly, width=300, height=300, margin=18):
    return max(margin, min(width - margin, lx)), max(margin, min(height - margin, ly))

def text_with_halo(x, y, text, font_size=14, font_weight='normal', text_anchor='middle', dominant_baseline='central', fill='black'):
    return (
        f"<text x='{x:.1f}' y='{y:.1f}' font-size='{font_size}' font-weight='{font_weight}' "
        f"fill='{fill}' text-anchor='{text_anchor}' dominant-baseline='{dominant_baseline}' "
        f"paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{text}</text>"
    )

def angle_mark_svg(cx, cy, deg1, deg2, label, dashed=False, arc_r=14, label_pt=None, label_r=24, show_arc=True):
    large, sweep = _minor_arc_flags(deg1, deg2)
    sx, sy = pt(cx, cy, arc_r, deg1)
    ex, ey = pt(cx, cy, arc_r, deg2)
    dash_attr = " stroke-dasharray='2,2'" if dashed else ""
    if label_pt:
        lx, ly = label_pt
    else:
        lx, ly = _arc_label_point(cx, cy, deg1, deg2, label_r)
    arc_path = f"<path d='M {sx:.1f},{sy:.1f} A {arc_r:.1f},{arc_r:.1f} 0 {large},{sweep} {ex:.1f},{ey:.1f}' fill='none' stroke='black' stroke-width='1'{dash_attr}/>" if show_arc else ""
    text_path = text_with_halo(lx, ly, label, font_size=ANGLE_FONT_SIZE, font_weight=FONT_WEIGHT) if label else ""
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
    w = sum((0.50 if ch in ("°", "(", ")", "+", "-") else 0.68) * font_size for ch in label)
    hw = w / 2.0
    hh = 0.52 * font_size
    return (lx - hw, ly - hh, lx + hw, ly + hh)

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
    size = 8
    p1x = tip_x - size * math.cos(rad - math.radians(25))
    p1y = tip_y + size * math.sin(rad - math.radians(25))
    p2x = tip_x - size * math.cos(rad + math.radians(25))
    p2y = tip_y + size * math.sin(rad + math.radians(25))
    return [(tip_x, tip_y, p1x, p1y), (tip_x, tip_y, p2x, p2y), (p1x, p1y, p2x, p2y)]

def _label_pos(bx, by, candidate_dirs, segments, label_text="A", font_size=LABEL_FONT_SIZE, arc_point_sets=None, min_clear=5.0, placed_bboxes=None):
    dirs = list(candidate_dirs) + [d for d in range(0, 360, 15) if d not in candidate_dirs]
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

def _sector_cand(cx, cy, deg1, deg2, r, off):
    bis = _arc_bisector_deg(deg1, deg2)
    span = (deg2 - deg1) % 360
    if span > 180:
        span = 360 - span
    limit = max(0.0, span / 2.0 - 5.0)
    off = max(-limit, min(limit, off))
    return pt(cx, cy, r, bis + off)

def get_best_arc_label_pos(cx, cy, deg1, deg2, r_arc, obstacle_segs, arc_point_sets, placed_bboxes, label_text, width=300, height=300):
    search_passes = [
        ((30, 34, 38, 42, 46, 50, 54, 58), (0, 3, -3)),
        ((30, 34, 38, 42, 46, 50, 54, 58, 62, 68, 74), (0, 5, -5, 10, -10, 15, -15, 22, -22, 30, -30)),
    ]
    need_lbl, need_seg, need_arc = 6.0, 4.5, 4.5
    best_cand, best_score = None, -1e9
    for radii, offsets in search_passes:
        for r_try in radii:
            for off in offsets:
                cand_x, cand_y = _sector_cand(cx, cy, deg1, deg2, r_try, off)
                rect = _label_bbox(cand_x, cand_y, label_text, ANGLE_FONT_SIZE)
                clear_seg = min(_rect_seg_dist(rect, ax, ay, bxp, byp) for ax, ay, bxp, byp in obstacle_segs)
                clear_arc = _rect_arcs_dist(rect, arc_point_sets)
                clear_lbl = min((_rect_rect_dist(rect, b) for b in placed_bboxes), default=999.0)
                score = min(clear_seg / need_seg, clear_arc / need_arc, clear_lbl / need_lbl) - r_try * 0.002
                if clear_seg >= need_seg and clear_arc >= need_arc and clear_lbl >= need_lbl:
                    return (cand_x, cand_y)
                if score > best_score:
                    best_score = score
                    best_cand = (cand_x, cand_y)
    return best_cand or pt(cx, cy, 44.0, _arc_bisector_deg(deg1, deg2))

def generate_parallel_transversal_svg(t1, t2, b1, b2, v1, v2, o_pt, n_pt, transversal_slope_deg, tilt_deg=0, arcs=None):
    width, height = 300, 300
    xc, yc = 150, 150
    half_len = 61.0
    ox, oy = pt(xc, yc, half_len, transversal_slope_deg)
    nx, ny = pt(xc, yc, half_len, transversal_slope_deg + 180)
    trans_deg_no = transversal_slope_deg % 360
    margin_line = 22.0
    len_t1 = min(88.0, ray_len_to_margin(ox, oy, tilt_deg + 180, width, height, margin_line))
    len_t2 = min(88.0, ray_len_to_margin(ox, oy, tilt_deg, width, height, margin_line))
    t1x, t1y = pt(ox, oy, len_t1, tilt_deg + 180)
    t2x, t2y = pt(ox, oy, len_t2, tilt_deg)
    b1x, b1y = pt(nx, ny, len_t1, tilt_deg + 180)
    b2x, b2y = pt(nx, ny, len_t2, tilt_deg)
    len_v1 = min(48.0, ray_len_to_margin(ox, oy, trans_deg_no, width, height, margin_line))
    len_v2 = min(48.0, ray_len_to_margin(nx, ny, trans_deg_no + 180, width, height, margin_line))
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
        for idx, a in enumerate(vlist):
            r_arc = 14 + idx * 5
            arc_radius[id(a)] = r_arc
            if a.get("show_arc", True):
                arc_point_sets.append(_sample_arc_points(cx, cy, a["deg1"], a["deg2"], r_arc))

    for vertex, vlist in arcs_by_vertex.items():
        cx, cy = (ox, oy) if vertex == "O" else (nx, ny)
        for a in vlist:
            lbl = a.get("label", "")
            if lbl:
                lx, ly = get_best_arc_label_pos(
                    cx, cy, a["deg1"], a["deg2"], arc_radius[id(a)],
                    obstacle_segs, arc_point_sets, placed_bboxes, lbl, width, height
                )
                arc_label_pt[id(a)] = (lx, ly)
                placed_bboxes.append(_label_bbox(lx, ly, lbl, ANGLE_FONT_SIZE))
            else:
                arc_label_pt[id(a)] = None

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

    def place_and_reserve(bx, by, dirs, label_text, min_clear=5.0):
        p = _label_pos(
            bx, by, dirs, obstacle_segs,
            label_text=label_text, font_size=LABEL_FONT_SIZE,
            arc_point_sets=arc_point_sets, min_clear=min_clear,
            placed_bboxes=placed_bboxes,
        )
        placed_bboxes.append(_label_bbox(p[0], p[1], label_text, LABEL_FONT_SIZE))
        return p

    lbl_t1 = place_and_reserve(t1x, t1y, [tilt_deg + 90, tilt_deg - 90], t1)
    lbl_t2 = place_and_reserve(t2x, t2y, [tilt_deg + 90, tilt_deg - 90], t2)
    lbl_b1 = place_and_reserve(b1x, b1y, [tilt_deg + 90, tilt_deg - 90], b1)
    lbl_b2 = place_and_reserve(b2x, b2y, [tilt_deg + 90, tilt_deg - 90], b2)
    lbl_v1 = place_and_reserve(v1x, v1y, [trans_deg_no + 90, trans_deg_no - 90], v1)
    lbl_v2 = place_and_reserve(v2x, v2y, [trans_deg_no + 90, trans_deg_no - 90], v2)

    lbl_o = place_vertex_label(ox, oy, arcs_by_vertex.get("O", []), tilt_deg, trans_deg_no, o_pt)
    lbl_n = place_vertex_label(nx, ny, arcs_by_vertex.get("N", []), tilt_deg, trans_deg_no, n_pt)

    arcs_svg = ""
    for a in arcs:
        cx, cy = (ox, oy) if a["vertex"] == "O" else (nx, ny)
        arcs_svg += angle_mark_svg(cx, cy, a["deg1"], a["deg2"], a["label"], dashed=a.get("dashed", False), arc_r=arc_radius[id(a)], label_pt=arc_label_pt[id(a)], show_arc=a.get("show_arc", True))

    # Padded viewBox with guaranteed headroom so no labels are clipped
    xs = [0.0, float(width), t1x, t2x, b1x, b2x, v1x, v2x, ox, nx]
    ys = [0.0, float(height), t1y, t2y, b1y, b2y, v1y, v2y, oy, ny]
    for bx0, by0, bx1, by1 in placed_bboxes:
        xs.extend([bx0 - 16.0, bx1 + 16.0])
        ys.extend([by0 - 16.0, by1 + 16.0])
    for pts in arc_point_sets:
        for ex, ey in pts:
            xs.append(ex)
            ys.append(ey)
    x0, x1 = min(xs), max(xs)
    y0, y1 = min(ys), max(ys)
    side = max(x1 - x0, y1 - y0, 300.0)
    mx, my = (x0 + x1) / 2.0, (y0 + y1) / 2.0
    view_box = f"{mx - side / 2.0:.0f} {my - side / 2.0:.0f} {side:.0f} {side:.0f}"

    return (
        f"<svg width='{width}' height='{height}' viewBox='{view_box}' xmlns='http://www.w3.org/2000/svg'>"
        f"<line x1='{t1x:.1f}' y1='{t1y:.1f}' x2='{t2x:.1f}' y2='{t2y:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{b1x:.1f}' y1='{b1y:.1f}' x2='{b2x:.1f}' y2='{b2y:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{v2x:.1f}' y1='{v2y:.1f}' x2='{v1x:.1f}' y2='{v1y:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{arrowhead_polygon_svg(t2x, t2y, tilt_deg)}{arrowhead_polygon_svg(t1x, t1y, tilt_deg + 180)}"
        f"{arrowhead_polygon_svg(b2x, b2y, tilt_deg)}{arrowhead_polygon_svg(b1x, b1y, tilt_deg + 180)}"
        f"{arrowhead_polygon_svg(v1x, v1y, trans_deg_no)}{arrowhead_polygon_svg(v2x, v2y, trans_deg_no + 180)}"
        f"<circle cx='{ox:.1f}' cy='{oy:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{nx:.1f}' cy='{ny:.1f}' r='1.8' fill='black'/>"
        f"{text_with_halo(lbl_o[0], lbl_o[1], o_pt, font_size=LABEL_FONT_SIZE, font_weight=FONT_WEIGHT)}"
        f"{text_with_halo(lbl_n[0], lbl_n[1], n_pt, font_size=LABEL_FONT_SIZE, font_weight=FONT_WEIGHT)}"
        f"{text_with_halo(lbl_t1[0], lbl_t1[1], t1, font_size=LABEL_FONT_SIZE, font_weight=FONT_WEIGHT)}"
        f"{text_with_halo(lbl_t2[0], lbl_t2[1], t2, font_size=LABEL_FONT_SIZE, font_weight=FONT_WEIGHT)}"
        f"{text_with_halo(lbl_b1[0], lbl_b1[1], b1, font_size=LABEL_FONT_SIZE, font_weight=FONT_WEIGHT)}"
        f"{text_with_halo(lbl_b2[0], lbl_b2[1], b2, font_size=LABEL_FONT_SIZE, font_weight=FONT_WEIGHT)}"
        f"{text_with_halo(lbl_v1[0], lbl_v1[1], v1, font_size=LABEL_FONT_SIZE, font_weight=FONT_WEIGHT)}"
        f"{text_with_halo(lbl_v2[0], lbl_v2[1], v2, font_size=LABEL_FONT_SIZE, font_weight=FONT_WEIGHT)}"
        f"{arcs_svg}</svg><br>"
    )

def arrowhead_polygon_svg(tip_x, tip_y, deg):
    rad = math.radians(deg)
    size = 8
    p1x = tip_x - size * math.cos(rad - math.radians(25))
    p1y = tip_y + size * math.sin(rad - math.radians(25))
    p2x = tip_x - size * math.cos(rad + math.radians(25))
    p2y = tip_y + size * math.sin(rad + math.radians(25))
    return f"<polygon points='{tip_x:.1f},{tip_y:.1f} {p1x:.1f},{p1y:.1f} {p2x:.1f},{p2y:.1f}' fill='black'/>"

def get_equal_angle_problem(ans_x, alg_pattern):
    for _ in range(50):
        if alg_pattern == 1:
            pairs = [(2, 1), (3, 1), (4, 1), (3, 2), (4, 2), (4, 3), (5, 2), (5, 3)]
            a, c = random.choice(pairs)
            diff = a - c
            b = random.randint(5, 30)
            d = b + diff * ans_x
            actual = a * ans_x + b
            if 35 <= actual <= 145:
                a_str = f"{a}x" if a > 1 else "x"
                c_str = f"{c}x" if c > 1 else "x"
                expr1_str = f"{a_str}+{b}"
                expr2_str = f"{c_str}+{d}"

                step_eq_en = f"$2)$ Equating both expressions:<br>\n$({expr1_str}){LDEG} = ({expr2_str}){LDEG}$<br>\n"
                step_eq_mr = f"$2)$ दोन्ही समीकरणे समान मांडून:<br>\n$({expr1_str}){LDEG} = ({expr2_str}){LDEG}$<br>\n"

                step_rearrange = f"$\\therefore {a_str} - {c_str} = {d}{LDEG} - {b}{LDEG}$<br>\n"
                rem = d - b
                if diff == 1:
                    step_solve = f"$\\therefore x = {ans_x}{LDEG}$.<br>\n"
                    return expr1_str, expr2_str, actual, step_eq_en + step_rearrange + step_solve, step_eq_mr + step_rearrange + step_solve
                else:
                    step_combine = f"$\\therefore {diff}x = {rem}{LDEG}$<br>\n"
                    step_solve = f"$\\therefore x = \\dfrac{{{rem}{LDEG}}}{{{diff}}} = {ans_x}{LDEG}$.<br>\n"
                    return expr1_str, expr2_str, actual, step_eq_en + step_rearrange + step_combine + step_solve, step_eq_mr + step_rearrange + step_combine + step_solve

        elif alg_pattern == 2:
            pairs = [(2, 1), (3, 1), (4, 1), (3, 2), (4, 2), (4, 3)]
            a, c = random.choice(pairs)
            diff = a - c
            if diff * ans_x <= 10:
                continue
            b = random.randint(5, min(35, diff * ans_x - 3))
            d = diff * ans_x - b
            actual = a * ans_x - b
            if 35 <= actual <= 145 and d > 0:
                a_str = f"{a}x" if a > 1 else "x"
                c_str = f"{c}x" if c > 1 else "x"
                expr1_str = f"{a_str}-{b}"
                expr2_str = f"{c_str}+{d}"

                step_eq_en = f"$2)$ Equating both expressions:<br>\n$({expr1_str}){LDEG} = ({expr2_str}){LDEG}$<br>\n"
                step_eq_mr = f"$2)$ दोन्ही समीकरणे समान मांडून:<br>\n$({expr1_str}){LDEG} = ({expr2_str}){LDEG}$<br>\n"

                step_rearrange = f"$\\therefore {a_str} - {c_str} = {d}{LDEG} + {b}{LDEG}$<br>\n"
                rem = d + b
                if diff == 1:
                    step_solve = f"$\\therefore x = {ans_x}{LDEG}$.<br>\n"
                    return expr1_str, expr2_str, actual, step_eq_en + step_rearrange + step_solve, step_eq_mr + step_rearrange + step_solve
                else:
                    step_combine = f"$\\therefore {diff}x = {rem}{LDEG}$<br>\n"
                    step_solve = f"$\\therefore x = \\dfrac{{{rem}{LDEG}}}{{{diff}}} = {ans_x}{LDEG}$.<br>\n"
                    return expr1_str, expr2_str, actual, step_eq_en + step_rearrange + step_combine + step_solve, step_eq_mr + step_rearrange + step_combine + step_solve

        elif alg_pattern == 3:
            pairs = [(1, 1), (2, 1), (3, 1), (1, 2), (2, 2), (3, 2)]
            a, c = random.choice(pairs)
            coeff = c + a
            n = random.randint(10, 45)
            m = n + coeff * ans_x
            actual = c * ans_x + n
            if 35 <= actual <= 145 and m <= 180:
                a_str = f"{a}x" if a > 1 else "x"
                c_str = f"{c}x" if c > 1 else "x"
                expr1_str = f"{m}-{a_str}"
                expr2_str = f"{c_str}+{n}"

                step_eq_en = f"$2)$ Equating both expressions:<br>\n$({expr1_str}){LDEG} = ({expr2_str}){LDEG}$<br>\n"
                step_eq_mr = f"$2)$ दोन्ही समीकरणे समान मांडून:<br>\n$({expr1_str}){LDEG} = ({expr2_str}){LDEG}$<br>\n"

                step_rearrange = f"$\\therefore {m}{LDEG} - {n}{LDEG} = {c_str} + {a_str}$<br>\n"
                rem = m - n
                step_combine = f"$\\therefore {rem}{LDEG} = {coeff}x$<br>\n"
                step_solve = f"$\\therefore x = \\dfrac{{{rem}{LDEG}}}{{{coeff}}} = {ans_x}{LDEG}$.<br>\n"
                return expr1_str, expr2_str, actual, step_eq_en + step_rearrange + step_combine + step_solve, step_eq_mr + step_rearrange + step_combine + step_solve

        elif alg_pattern == 4:
            pairs = [(1, 2), (1, 3), (1, 4), (2, 3), (2, 4)]
            a, c = random.choice(pairs)
            diff = c - a
            m = random.randint(70, 130)
            n = m + diff * ans_x
            actual = m - a * ans_x
            if 35 <= actual <= 145 and n <= 180:
                a_str = f"{a}x" if a > 1 else "x"
                c_str = f"{c}x" if c > 1 else "x"
                expr1_str = f"{m}-{a_str}"
                expr2_str = f"{n}-{c_str}"

                step_eq_en = f"$2)$ Equating both expressions:<br>\n$({expr1_str}){LDEG} = ({expr2_str}){LDEG}$<br>\n"
                step_eq_mr = f"$2)$ दोन्ही समीकरणे समान मांडून:<br>\n$({expr1_str}){LDEG} = ({expr2_str}){LDEG}$<br>\n"

                step_rearrange = f"$\\therefore {c_str} - {a_str} = {n}{LDEG} - {m}{LDEG}$<br>\n"
                rem = n - m
                if diff == 1:
                    step_solve = f"$\\therefore x = {ans_x}{LDEG}$.<br>\n"
                    return expr1_str, expr2_str, actual, step_eq_en + step_rearrange + step_solve, step_eq_mr + step_rearrange + step_solve
                else:
                    step_combine = f"$\\therefore {diff}x = {rem}{LDEG}$<br>\n"
                    step_solve = f"$\\therefore x = \\dfrac{{{rem}{LDEG}}}{{{diff}}} = {ans_x}{LDEG}$.<br>\n"
                    return expr1_str, expr2_str, actual, step_eq_en + step_rearrange + step_combine + step_solve, step_eq_mr + step_rearrange + step_combine + step_solve

    a, c = 2, 1
    diff = 1
    b = 10
    d = b + ans_x
    actual = 2 * ans_x + b
    expr1_str = f"2x+{b}"
    expr2_str = f"x+{d}"
    step_eq_en = f"$2)$ Equating both expressions:<br>\n$({expr1_str}){LDEG} = ({expr2_str}){LDEG}$<br>\n"
    step_eq_mr = f"$2)$ दोन्ही समीकरणे समान मांडून:<br>\n$({expr1_str}){LDEG} = ({expr2_str}){LDEG}$<br>\n"
    step_rearrange = f"$\\therefore 2x - x = {d}{LDEG} - {b}{LDEG}$<br>\n"
    step_solve = f"$\\therefore x = {ans_x}{LDEG}$.<br>\n"
    return expr1_str, expr2_str, actual, step_eq_en + step_rearrange + step_solve, step_eq_mr + step_rearrange + step_solve

def get_supp_angle_problem(ans_x, alg_pattern):
    for _ in range(50):
        if alg_pattern == 1:
            pairs = [(1, 1), (2, 1), (1, 2), (3, 1), (2, 2), (3, 2)]
            a, c = random.choice(pairs)
            coeff = a + c
            rem_sum = 180 - coeff * ans_x
            if rem_sum < 10:
                continue
            b = random.randint(5, max(6, rem_sum - 5))
            d = rem_sum - b
            actual = a * ans_x + b
            if 35 <= actual <= 145:
                a_str = f"{a}x" if a > 1 else "x"
                c_str = f"{c}x" if c > 1 else "x"
                expr1_str = f"{a_str}+{b}"
                expr2_str = f"{c_str}+{d}"

                step_eq_en = f"$2)$ Adding both expressions:<br>\n$({expr1_str}){LDEG} + ({expr2_str}){LDEG} = 180{LDEG}$<br>\n"
                step_eq_mr = f"$2)$ दोन्ही समीकरणांची बेरीज करून:<br>\n$({expr1_str}){LDEG} + ({expr2_str}){LDEG} = 180{LDEG}$<br>\n"

                step_group = f"$\\therefore ({a_str} + {c_str}) + ({b}{LDEG} + {d}{LDEG}) = 180{LDEG}$<br>\n"
                step_combine = f"$\\therefore {coeff}x + {b+d}{LDEG} = 180{LDEG}$<br>\n"
                step_sub = f"$\\therefore {coeff}x = 180{LDEG} - {b+d}{LDEG}$<br>\n"
                step_rem = f"$\\therefore {coeff}x = {180-(b+d)}{LDEG}$<br>\n"
                step_solve = f"$\\therefore x = \\dfrac{{{180-(b+d)}{LDEG}}}{{{coeff}}} = {ans_x}{LDEG}$.<br>\n"

                steps_en = step_eq_en + step_group + step_combine + step_sub + step_rem + step_solve
                steps_mr = step_eq_mr + step_group + step_combine + step_sub + step_rem + step_solve
                return expr1_str, expr2_str, actual, steps_en, steps_mr

        elif alg_pattern == 2:
            pairs = [(1, 1), (2, 1), (1, 2), (3, 1), (2, 2)]
            a, c = random.choice(pairs)
            coeff = a + c
            diff = 180 - coeff * ans_x
            if diff > 0:
                b = random.randint(5, 25)
                d = b + diff
            elif diff < 0:
                d = random.randint(5, 25)
                b = d - diff
            else:
                b = d = 15
            actual = a * ans_x - b
            if 35 <= actual <= 145 and b > 0 and d > 0:
                a_str = f"{a}x" if a > 1 else "x"
                c_str = f"{c}x" if c > 1 else "x"
                expr1_str = f"{a_str}-{b}"
                expr2_str = f"{c_str}+{d}"

                step_eq_en = f"$2)$ Adding both expressions:<br>\n$({expr1_str}){LDEG} + ({expr2_str}){LDEG} = 180{LDEG}$<br>\n"
                step_eq_mr = f"$2)$ दोन्ही समीकरणांची बेरीज करून:<br>\n$({expr1_str}){LDEG} + ({expr2_str}){LDEG} = 180{LDEG}$<br>\n"

                if d > b:
                    delta = d - b
                    step_group = f"$\\therefore ({a_str} + {c_str}) + ({d}{LDEG} - {b}{LDEG}) = 180{LDEG}$<br>\n"
                    step_combine = f"$\\therefore {coeff}x + {delta}{LDEG} = 180{LDEG}$<br>\n"
                    step_sub = f"$\\therefore {coeff}x = 180{LDEG} - {delta}{LDEG}$<br>\n"
                    step_rem = f"$\\therefore {coeff}x = {180-delta}{LDEG}$<br>\n"
                    step_solve = f"$\\therefore x = \\dfrac{{{180-delta}{LDEG}}}{{{coeff}}} = {ans_x}{LDEG}$.<br>\n"
                    steps_en = step_eq_en + step_group + step_combine + step_sub + step_rem + step_solve
                    steps_mr = step_eq_mr + step_group + step_combine + step_sub + step_rem + step_solve
                elif b > d:
                    delta = b - d
                    step_group = f"$\\therefore ({a_str} + {c_str}) - ({b}{LDEG} - {d}{LDEG}) = 180{LDEG}$<br>\n"
                    step_combine = f"$\\therefore {coeff}x - {delta}{LDEG} = 180{LDEG}$<br>\n"
                    step_sub = f"$\\therefore {coeff}x = 180{LDEG} + {delta}{LDEG}$<br>\n"
                    step_rem = f"$\\therefore {coeff}x = {180+delta}{LDEG}$<br>\n"
                    step_solve = f"$\\therefore x = \\dfrac{{{180+delta}{LDEG}}}{{{coeff}}} = {ans_x}{LDEG}$.<br>\n"
                    steps_en = step_eq_en + step_group + step_combine + step_sub + step_rem + step_solve
                    steps_mr = step_eq_mr + step_group + step_combine + step_sub + step_rem + step_solve
                else:
                    step_group = f"$\\therefore {coeff}x = 180{LDEG}$<br>\n"
                    step_solve = f"$\\therefore x = \\dfrac{{180{LDEG}}}{{{coeff}}} = {ans_x}{LDEG}$.<br>\n"
                    steps_en = step_eq_en + step_group + step_solve
                    steps_mr = step_eq_mr + step_group + step_solve
                return expr1_str, expr2_str, actual, steps_en, steps_mr

        elif alg_pattern == 3:
            pairs = [(1, 2), (1, 3), (2, 3), (2, 1), (3, 1)]
            a, c = random.choice(pairs)
            if c > a:
                diff = c - a
                rem = 180 - diff * ans_x
                if rem < 15:
                    continue
                n = random.randint(5, max(6, rem - 5))
                m = rem - n
                actual = m - a * ans_x
                if 35 <= actual <= 145 and m > 0 and n > 0:
                    a_str = f"{a}x" if a > 1 else "x"
                    c_str = f"{c}x" if c > 1 else "x"
                    expr1_str = f"{m}-{a_str}"
                    expr2_str = f"{c_str}+{n}"

                    step_eq_en = f"$2)$ Adding both expressions:<br>\n$({expr1_str}){LDEG} + ({expr2_str}){LDEG} = 180{LDEG}$<br>\n"
                    step_eq_mr = f"$2)$ दोन्ही समीकरणांची बेरीज करून:<br>\n$({expr1_str}){LDEG} + ({expr2_str}){LDEG} = 180{LDEG}$<br>\n"

                    if diff == 1:
                        step_group = f"$\\therefore ({c_str} - {a_str}) + ({m}{LDEG} + {n}{LDEG}) = 180{LDEG}$<br>\n"
                        step_combine = f"$\\therefore x + {m+n}{LDEG} = 180{LDEG}$<br>\n"
                        step_sub = f"$\\therefore x = 180{LDEG} - {m+n}{LDEG}$<br>\n"
                        step_solve = f"$\\therefore x = {ans_x}{LDEG}$.<br>\n"
                        steps_en = step_eq_en + step_group + step_combine + step_sub + step_solve
                        steps_mr = step_eq_mr + step_group + step_combine + step_sub + step_solve
                    else:
                        step_group = f"$\\therefore ({c_str} - {a_str}) + ({m}{LDEG} + {n}{LDEG}) = 180{LDEG}$<br>\n"
                        step_combine = f"$\\therefore {diff}x + {m+n}{LDEG} = 180{LDEG}$<br>\n"
                        step_sub = f"$\\therefore {diff}x = 180{LDEG} - {m+n}{LDEG}$<br>\n"
                        step_rem = f"$\\therefore {diff}x = {180-(m+n)}{LDEG}$<br>\n"
                        step_solve = f"$\\therefore x = \\dfrac{{{180-(m+n)}{LDEG}}}{{{diff}}} = {ans_x}{LDEG}$.<br>\n"
                        steps_en = step_eq_en + step_group + step_combine + step_sub + step_rem + step_solve
                        steps_mr = step_eq_mr + step_group + step_combine + step_sub + step_rem + step_solve
                    return expr1_str, expr2_str, actual, steps_en, steps_mr
            elif a > c:
                diff = a - c
                rem = 180 + diff * ans_x
                n = random.randint(20, 60)
                m = rem - n
                actual = m - a * ans_x
                if 35 <= actual <= 145 and m > 0 and n > 0:
                    a_str = f"{a}x" if a > 1 else "x"
                    c_str = f"{c}x" if c > 1 else "x"
                    expr1_str = f"{m}-{a_str}"
                    expr2_str = f"{c_str}+{n}"

                    step_eq_en = f"$2)$ Adding both expressions:<br>\n$({expr1_str}){LDEG} + ({expr2_str}){LDEG} = 180{LDEG}$<br>\n"
                    step_eq_mr = f"$2)$ दोन्ही समीकरणांची बेरीज करून:<br>\n$({expr1_str}){LDEG} + ({expr2_str}){LDEG} = 180{LDEG}$<br>\n"

                    if diff == 1:
                        step_group = f"$\\therefore ({m}{LDEG} + {n}{LDEG}) - ({a_str} - {c_str}) = 180{LDEG}$<br>\n"
                        step_combine = f"$\\therefore {m+n}{LDEG} - x = 180{LDEG}$<br>\n"
                        step_sub = f"$\\therefore {m+n}{LDEG} - 180{LDEG} = x$<br>\n"
                        step_solve = f"$\\therefore x = {ans_x}{LDEG}$.<br>\n"
                        steps_en = step_eq_en + step_group + step_combine + step_sub + step_solve
                        steps_mr = step_eq_mr + step_group + step_combine + step_sub + step_solve
                    else:
                        step_group = f"$\\therefore ({m}{LDEG} + {n}{LDEG}) - ({a_str} - {c_str}) = 180{LDEG}$<br>\n"
                        step_combine = f"$\\therefore {m+n}{LDEG} - {diff}x = 180{LDEG}$<br>\n"
                        step_sub = f"$\\therefore {m+n}{LDEG} - 180{LDEG} = {diff}x$<br>\n"
                        step_rem = f"$\\therefore {m+n-180}{LDEG} = {diff}x$<br>\n"
                        step_solve = f"$\\therefore x = \\dfrac{{{m+n-180}{LDEG}}}{{{diff}}} = {ans_x}{LDEG}$.<br>\n"
                        steps_en = step_eq_en + step_group + step_combine + step_sub + step_rem + step_solve
                        steps_mr = step_eq_mr + step_group + step_combine + step_sub + step_rem + step_solve
                    return expr1_str, expr2_str, actual, steps_en, steps_mr

        elif alg_pattern == 4:
            pairs = [(2, 2), (3, 1), (1, 3), (3, 2), (2, 3)]
            a, c = random.choice(pairs)
            coeff = a + c
            bd_sum = coeff * ans_x - 180
            if bd_sum > 10:
                b = random.randint(5, max(6, bd_sum - 5))
                d = bd_sum - b
                actual = a * ans_x - b
                if 35 <= actual <= 145 and b > 0 and d > 0:
                    a_str = f"{a}x" if a > 1 else "x"
                    c_str = f"{c}x" if c > 1 else "x"
                    expr1_str = f"{a_str}-{b}"
                    expr2_str = f"{c_str}-{d}"

                    step_eq_en = f"$2)$ Adding both expressions:<br>\n$({expr1_str}){LDEG} + ({expr2_str}){LDEG} = 180{LDEG}$<br>\n"
                    step_eq_mr = f"$2)$ दोन्ही समीकरणांची बेरीज करून:<br>\n$({expr1_str}){LDEG} + ({expr2_str}){LDEG} = 180{LDEG}$<br>\n"

                    step_group = f"$\\therefore ({a_str} + {c_str}) - ({b}{LDEG} + {d}{LDEG}) = 180{LDEG}$<br>\n"
                    step_combine = f"$\\therefore {coeff}x - {b+d}{LDEG} = 180{LDEG}$<br>\n"
                    step_sub = f"$\\therefore {coeff}x = 180{LDEG} + {b+d}{LDEG}$<br>\n"
                    step_rem = f"$\\therefore {coeff}x = {180+(b+d)}{LDEG}$<br>\n"
                    step_solve = f"$\\therefore x = \\dfrac{{{180+(b+d)}{LDEG}}}{{{coeff}}} = {ans_x}{LDEG}$.<br>\n"

                    steps_en = step_eq_en + step_group + step_combine + step_sub + step_rem + step_solve
                    steps_mr = step_eq_mr + step_group + step_combine + step_sub + step_rem + step_solve
                    return expr1_str, expr2_str, actual, steps_en, steps_mr

    a, c = 2, 1
    coeff = 3
    rem_sum = 180 - 3 * ans_x
    b = 10
    d = max(1, rem_sum - b)
    actual = 2 * ans_x + b
    expr1_str = f"2x+{b}"
    expr2_str = f"x+{d}"
    step_eq_en = f"$2)$ Adding both expressions:<br>\n$({expr1_str}){LDEG} + ({expr2_str}){LDEG} = 180{LDEG}$<br>\n"
    step_eq_mr = f"$2)$ दोन्ही समीकरणांची बेरीज करून:<br>\n$({expr1_str}){LDEG} + ({expr2_str}){LDEG} = 180{LDEG}$<br>\n"
    step_group = f"$\\therefore (2x + x) + ({b}{LDEG} + {d}{LDEG}) = 180{LDEG}$<br>\n"
    step_combine = f"$\\therefore 3x + {b+d}{LDEG} = 180{LDEG}$<br>\n"
    step_sub = f"$\\therefore 3x = 180{LDEG} - {b+d}{LDEG}$<br>\n"
    step_rem = f"$\\therefore 3x = {180-(b+d)}{LDEG}$<br>\n"
    step_solve = f"$\\therefore x = \\dfrac{{{180-(b+d)}{LDEG}}}{{3}} = {ans_x}{LDEG}$.<br>\n"
    return expr1_str, expr2_str, actual, step_eq_en + step_group + step_combine + step_sub + step_rem + step_solve, step_eq_mr + step_group + step_combine + step_sub + step_rem + step_solve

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
    t1, t2, b1, b2, v1, v2, o_pt, n_pt = random.choice(letter_sets)

    ans_x = random.randint(10, 40)

    q_subtype = (i - 1) % 4 + 1
    alg_pattern = random.choice([1, 2, 3, 4])
    tilt_deg = random.choice([-15, -10, -5, 0, 5, 10, 15])

    if q_subtype == 1:
        g1_name = f"{t1}{o_pt}{v1}"
        g2_name = f"{b1}{n_pt}{o_pt}"
        expr1_str, expr2_str, actual_angle, step2_calc_en, step2_calc_mr = get_equal_angle_problem(ans_x, alg_pattern)

        transversal_slope = (tilt_deg + actual_angle - 180) % 360

        q_arcs = [
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": f"({expr1_str}){DEG}"},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": f"({expr2_str}){DEG}"},
        ]
        sol_arcs = list(q_arcs)

        rel_en = "being corresponding angles formed by parallel lines and a transversal."
        rel_mr = "समांतर रेषांच्या छेदिकेने तयार होणारे संगत कोन."

        step1_eq = f"$1)$ $\\angle {g1_name} = \\angle {g2_name} . . . .$ {rel_en}<br>\n"
        step1_eq_mr = f"$1)$ $\\angle {g1_name} = \\angle {g2_name} . . . .$ {rel_mr}<br>\n"

    elif q_subtype == 2:
        g1_name = f"{t1}{o_pt}{n_pt}"
        g2_name = f"{b2}{n_pt}{o_pt}"
        expr1_str, expr2_str, actual_angle, step2_calc_en, step2_calc_mr = get_equal_angle_problem(ans_x, alg_pattern)

        transversal_slope = (tilt_deg + actual_angle - 180) % 360

        q_arcs = [
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": f"({expr1_str}){DEG}"},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"({expr2_str}){DEG}"},
        ]
        sol_arcs = list(q_arcs)

        rel_en = "being alternate interior angles formed by parallel lines and a transversal."
        rel_mr = "समांतर रेषांच्या छेदिकेने तयार होणारे आंतर व्युत्क्रम कोन."

        step1_eq = f"$1)$ $\\angle {g1_name} = \\angle {g2_name} . . . .$ {rel_en}<br>\n"
        step1_eq_mr = f"$1)$ $\\angle {g1_name} = \\angle {g2_name} . . . .$ {rel_mr}<br>\n"

    elif q_subtype == 3:
        g1_name = f"{t2}{o_pt}{n_pt}"
        g2_name = f"{b2}{n_pt}{o_pt}"
        expr1_str, expr2_str, actual_angle, step2_calc_en, step2_calc_mr = get_supp_angle_problem(ans_x, alg_pattern)

        transversal_slope = (tilt_deg + actual_angle - 180) % 360

        q_arcs = [
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope + 180, "label": f"({expr1_str}){DEG}"},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"({expr2_str}){DEG}"},
        ]
        sol_arcs = list(q_arcs)

        rel_en = "being interior angles on the same side of transversal of two parallel lines."
        rel_mr = "समांतर रेषांच्या छेदिकेने तयार होणारे एकाच बाजूचे आंतरकोन."

        step1_eq = f"$1)$ $\\angle {g1_name} + \\angle {g2_name} = 180{LDEG} . . . .$ {rel_en}<br>\n"
        step1_eq_mr = f"$1)$ $\\angle {g1_name} + \\angle {g2_name} = 180{LDEG} . . . .$ {rel_mr}<br>\n"

    else:
        g1_name = f"{t1}{o_pt}{v1}"
        g2_name = f"{b1}{n_pt}{v2}"
        expr1_str, expr2_str, actual_angle, step2_calc_en, step2_calc_mr = get_supp_angle_problem(ans_x, alg_pattern)

        transversal_slope = (tilt_deg + actual_angle - 180) % 360

        q_arcs = [
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": f"({expr1_str}){DEG}"},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": f"({expr2_str}){DEG}"},
        ]
        sol_arcs = list(q_arcs)

        rel_en = "being exterior angles on the same side of transversal of two parallel lines."
        rel_mr = "समांतर रेषांच्या छेदिकेने तयार होणारे एकाच बाजूचे बाह्यकोन."

        step1_eq = f"$1)$ $\\angle {g1_name} + \\angle {g2_name} = 180{LDEG} . . . .$ {rel_en}<br>\n"
        step1_eq_mr = f"$1)$ $\\angle {g1_name} + \\angle {g2_name} = 180{LDEG} . . . .$ {rel_mr}<br>\n"

    q_en = f"Refer the figure given below with two parallel lines and their transversal.<br>If $\\angle {g1_name} = ({expr1_str}){LDEG}$ and $\\angle {g2_name} = ({expr2_str}){LDEG}$, what will be the value of $x$?<br>"
    q_mr = f"सोबतच्या आकृतीमध्ये दोन समांतर रेषा आणि त्यांची छेदिका दाखविली आहे.<br>जर $\\angle {g1_name} = ({expr1_str}){LDEG}$ आणि $\\angle {g2_name} = ({expr2_str}){LDEG}$ असेल तर, $x$ ची किंमत किती?<br>"

    sol_en_steps = (
        f"{step1_eq}"
        f"{step2_calc_en}"
    )

    sol_mr_steps = (
        f"{step1_eq_mr}"
        f"{step2_calc_mr}"
    )

    q_svg = generate_parallel_transversal_svg(
        t1, t2, b1, b2, v1, v2, o_pt, n_pt, transversal_slope, tilt_deg, arcs=q_arcs
    )

    full_question = f"{q_en}#{q_mr}{q_svg}"
    correct_ans = f"${ans_x}{LDEG}$.<br>"

    distractor_candidates = [
        ans_x + 5,
        abs(ans_x - 5),
        ans_x + 10,
        abs(ans_x - 10),
        ans_x + 4,
        abs(ans_x - 4),
        ans_x + 6,
        ans_x + 2,
        ans_x + 8,
        ans_x + 12,
        abs(ans_x - 3),
        abs(ans_x - 7),
    ]

    filtered_d = []
    for d in distractor_candidates:
        if d > 0 and d != ans_x and f"${d}{LDEG}$.<br>" not in filtered_d:
            filtered_d.append(f"${d}{LDEG}$.<br>")

    chosen_wa = random.sample(filtered_d, 3)
    wa1, wa2, wa3 = chosen_wa[0], chosen_wa[1], chosen_wa[2]

    sol_en = (
        f"Ans : ${ans_x}{LDEG}$.<br>\n"
        f"In the given figure, line ${t1}{t2}$ is parallel to line ${b1}{b2}$, and line ${v1}{v2}$ is their transversal intersecting line ${t1}{t2}$ at point ${o_pt}$ and line ${b1}{b2}$ at point ${n_pt}$.<br>\n"
        f"From the given information,<br>\n"
        f"$\\angle {g1_name} = ({expr1_str}){LDEG}$ and $\\angle {g2_name} = ({expr2_str}){LDEG}$.<br>\n"
        f"{sol_en_steps}"
        f"Therefore, ${ans_x}{LDEG}$ is the answer.<br>\n"
        f"<span style='color: blue;'>Note : There are many other ways to find this answer by using the properties of angles created due to transversal of two parallel lines. You can explore them yourself.<br></span>\n"
    )

    sol_mr = (
        f"उत्तर : ${ans_x}{LDEG}$.<br>\n"
        f"दिलेल्या आकृतीमध्ये, रेषा ${t1}{t2}$ आणि रेषा ${b1}{b2}$ या समांतर रेषा असून रेषा ${v1}{v2}$ ही त्यांची छेदिका आहे, जी रेषा ${t1}{t2}$ ला बिंदू ${o_pt}$ मध्ये आणि रेषा ${b1}{b2}$ ला बिंदू ${n_pt}$ मध्ये छेदते.<br>\n"
        f"दिलेल्या माहितीनुसार,<br>\n"
        f"$\\angle {g1_name} = ({expr1_str}){LDEG}$ आणि $\\angle {g2_name} = ({expr2_str}){LDEG}$.<br>\n"
        f"{sol_mr_steps}"
        f"म्हणजेच, ${ans_x}{LDEG}$ हे उत्तर.<br>\n"
        f"<span style='color: blue;'>टीप - या प्रश्नाचे उत्तर, दोन समांतर रेषा आणि त्यांची छेदिका यामुळे तयार होणाऱ्या कोनांचे गुणधर्म वापरून इतर पद्धतीने सुद्धा शोधता येऊ शकते.  तुम्ही स्वतः असा प्रयत्न करून पहा.<br></span>\n"
    )

    full_solution = f"{sol_en}#{sol_mr}"

    return [
        i,                                      # Sr. No (number)
        "Text",                                 # Question Type
        1,                                      # Answer Type (number)
        CONFIG["topic_number"],                 # Topic Number (string, will be written with write_string)
        full_question,                          # Question (Text Only)
        correct_ans,                            # Correct Answer 1
        None,                                   # Correct Answer 2 (empty -> None)
        None,                                   # Correct Answer 3 (empty -> None)
        None,                                   # Correct Answer 4 (empty -> None)
        wa1,                                    # Wrong Answer 1
        wa2,                                    # Wrong Answer 2
        wa3,                                    # Wrong Answer 3
        CONFIG["time_in_seconds"],              # Time in seconds (number)
        CONFIG["difficulty"],                   # Difficulty Level (number)
        None,                                   # Question Image (empty -> None)
        CONFIG["contributor_email"],            # Email
        full_solution,                          # Solution Text
        None,                                   # Solution Image (empty -> None)
        int(CONFIG["variation_number"])         # Variation Number (number)
    ]

def build_excel():
    output_dir = Path(__file__).parent
    output_filename = f"Geo_AI_Intern_{CONFIG['topic_number']}_{CONFIG['variation_number']}_50_Assign{CONFIG['assign_no']}_{CONFIG['variety']}_{CONFIG['your_name']}.xlsx"
    output_path = output_dir / output_filename

    wb = xlsxwriter.Workbook(str(output_path))

    # Sheet 0: Instruction (completely empty)
    ws_inst = wb.add_worksheet("Instruction")

    # Sheet 1: Questions
    ws_q = wb.add_worksheet("Questions")

    # Formats
    fmt_header = wb.add_format({
        'bold': True, 'font_name': 'Calibri', 'font_size': 11,
        'align': 'left', 'valign': 'top', 'text_wrap': False,
    })
    fmt_wrap = wb.add_format({
        'font_name': 'Calibri', 'font_size': 11,
        'align': 'left', 'valign': 'top', 'text_wrap': True,
    })
    fmt_nowrap = wb.add_format({
        'font_name': 'Calibri', 'font_size': 11,
        'align': 'left', 'valign': 'top', 'text_wrap': False,
    })
    # Format 49 (@ text format) with applyNumberFormat=1
    fmt_topic = wb.add_format({
        'num_format': 49, 'font_name': 'Calibri', 'font_size': 11,
        'align': 'left', 'valign': 'top', 'text_wrap': False,
    })

    # Header Row
    for c_idx, col_name in enumerate(COLUMNS):
        ws_q.write_string(0, c_idx, col_name, fmt_header)

    # Freeze panes at row 1 (below header)
    ws_q.freeze_panes(1, 0)

    # Column D (Topic Number) width 13 with fmt_topic
    ws_q.set_column(3, 3, 13, fmt_topic)

    # Standard column widths for other columns
    col_widths = {
        0: 3,   # A
        1: 3,   # B
        2: 3,   # C
        4: 60,  # E
        5: 15,  # F
        6: 2,   # G
        7: 2,   # H
        8: 2,   # I
        9: 15,  # J
        10: 15, # K
        11: 15, # L
        12: 5,  # M
        13: 3,  # N
        14: 3,  # O
        15: 5,  # P
        16: 75, # Q
        17: 3,  # R
        18: 10, # S
    }
    for col_idx, width in col_widths.items():
        ws_q.set_column(col_idx, col_idx, width)

    wrap_cols = {4, 5, 9, 10, 11, 16}

    # Data Rows (1 to 50)
    for i in range(1, CONFIG["total_questions"] + 1):
        row_data = generate_row_data(i)
        for c_idx, val in enumerate(row_data):
            if val is None:
                continue
            cell_fmt = fmt_wrap if c_idx in wrap_cols else fmt_nowrap
            if c_idx == 3:  # Topic Number column (D)
                ws_q.write_string(i, c_idx, str(val), fmt_topic)
            elif isinstance(val, (int, float)) and not isinstance(val, bool):
                ws_q.write_number(i, c_idx, val, cell_fmt)
            else:
                ws_q.write_string(i, c_idx, str(val), cell_fmt)

    # Row 52 (index 51): End Marker
    marker_row = ['****', None, None, '****'] + [None] * 17
    for c_idx, val in enumerate(marker_row):
        if val is None:
            continue
        if c_idx == 3:
            ws_q.write_string(51, c_idx, str(val), fmt_topic)
        elif isinstance(val, (int, float)) and not isinstance(val, bool):
            ws_q.write_number(51, c_idx, val, fmt_nowrap)
        else:
            ws_q.write_string(51, c_idx, str(val), fmt_nowrap)

    # Activate Questions tab
    ws_q.activate()

    wb.close()
    print(f"Successfully generated workbook at: {output_path}")

if __name__ == "__main__":
    build_excel()