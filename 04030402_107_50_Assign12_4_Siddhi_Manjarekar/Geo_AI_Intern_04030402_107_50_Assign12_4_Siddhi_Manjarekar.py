import math
import random
from pathlib import Path
import xlsxwriter

CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "04030402",
    "variation_number": "107",
    "assign_no": 12,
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

LABEL_FONT_SIZE = 12
ANGLE_FONT_SIZE = 12
FONT_WEIGHT = "bold"

def clamp_label(lx, ly, width=300, height=250, margin=18):
    return max(margin, min(width - margin, lx)), max(margin, min(height - margin, ly))

def angle_mark_svg(cx, cy, deg1, deg2, label, dashed=False, arc_r=18, label_pt=None, label_r=25, width=450, height=400):
    large, sweep = _minor_arc_flags(deg1, deg2)
    sx, sy = pt(cx, cy, arc_r, deg1)
    ex, ey = pt(cx, cy, arc_r, deg2)
    dash_attr = " stroke-dasharray='3,2'" if dashed else ""
    if label_pt:
        lx, ly = label_pt
    else:
        lx, ly = pt(cx, cy, label_r, _arc_bisector_deg(deg1, deg2))
    lx, ly = clamp_label(lx, ly, width, height)
    return (
        f"<path d='M {sx:.1f},{sy:.1f} A {arc_r:.1f},{arc_r:.1f} 0 {large},{sweep} {ex:.1f},{ey:.1f}' "
        f"fill='none' stroke='black' stroke-width='1'{dash_attr}/>"
        f"<text x='{lx:.1f}' y='{ly + 4:.1f}' font-size='{ANGLE_FONT_SIZE}' font-weight='{FONT_WEIGHT}' text-anchor='middle'>{label}</text>"
    )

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

def _label_pos(bx, by, candidate_dirs, segments, arc_curves=None, min_clear=14, label_pts=None):
    dirs = list(candidate_dirs) + [d for d in range(0, 360, 30) if d not in candidate_dirs]
    best_pt, best_clear = None, -1
    for dist in (16, 20, 26, 32, 38):
        for side_deg in dirs:
            cand = pt(bx, by, dist, side_deg)
            clear_seg = min(_seg_point_dist(cand[0], cand[1], ax, ay, bxp, byp) for ax, ay, bxp, byp in segments)
            clear_arc = 999.0
            if arc_curves:
                clear_arc = min(_point_arc_dist(cand[0], cand[1], cx, cy, d1, d2, r) for cx, cy, d1, d2, r in arc_curves)
            clear_lbl = 999.0
            if label_pts:
                clear_lbl = min(math.hypot(cand[0] - lx, cand[1] - ly) for lx, ly in label_pts)
            clearance = min(clear_seg, clear_arc, clear_lbl)
            if clearance >= min_clear:
                return cand
            if clearance > best_clear:
                best_clear, best_pt = clearance, cand
    return best_pt

def generate_parallel_transversal_svg(t1, t2, b1, b2, v1, v2, o_pt, n_pt, transversal_slope_deg, tilt_deg=0, arcs=None):
    width, height = 300, 250
    xc, yc = 150, 125
    half_len = 40.0
    ox, oy = pt(xc, yc, half_len, transversal_slope_deg)
    nx, ny = pt(xc, yc, half_len, transversal_slope_deg + 180)
    trans_deg_no = transversal_slope_deg % 360

    margin_line = 30.0
    len_t1 = min(75.0, ray_len_to_margin(ox, oy, tilt_deg + 180, width, height, margin_line))
    len_t2 = min(75.0, ray_len_to_margin(ox, oy, tilt_deg, width, height, margin_line))
    t1x, t1y = pt(ox, oy, len_t1, tilt_deg + 180)
    t2x, t2y = pt(ox, oy, len_t2, tilt_deg)

    len_b1 = min(75.0, ray_len_to_margin(nx, ny, tilt_deg + 180, width, height, margin_line))
    len_b2 = min(75.0, ray_len_to_margin(nx, ny, tilt_deg, width, height, margin_line))
    b1x, b1y = pt(nx, ny, len_b1, tilt_deg + 180)
    b2x, b2y = pt(nx, ny, len_b2, tilt_deg)

    len_v1 = min(45.0, ray_len_to_margin(ox, oy, trans_deg_no, width, height, margin_line))
    len_v2 = min(45.0, ray_len_to_margin(nx, ny, trans_deg_no + 180, width, height, margin_line))
    v1x, v1y = pt(ox, oy, len_v1, trans_deg_no)
    v2x, v2y = pt(nx, ny, len_v2, trans_deg_no + 180)

    pt_t1_x, pt_t1_y = pt(ox, oy, len_t1 * 0.7, tilt_deg + 180)
    pt_t2_x, pt_t2_y = pt(ox, oy, len_t2 * 0.7, tilt_deg)
    pt_b1_x, pt_b1_y = pt(nx, ny, len_b1 * 0.7, tilt_deg + 180)
    pt_b2_x, pt_b2_y = pt(nx, ny, len_b2 * 0.7, tilt_deg)
    pt_v1_x, pt_v1_y = pt(ox, oy, len_v1 * 0.65, trans_deg_no)
    pt_v2_x, pt_v2_y = pt(nx, ny, len_v2 * 0.65, trans_deg_no + 180)

    segs = [(t1x, t1y, t2x, t2y), (b1x, b1y, b2x, b2y), (v2x, v2y, v1x, v1y)]
    arcs = arcs or []
    arcs_by_vertex = {"O": [], "N": []}
    for a in arcs:
        arcs_by_vertex[a["vertex"]].append(a)

    arc_radius = {}
    arc_curves = []
    label_pts_all = []
    for a in arcs:
        r_arc = 14
        arc_radius[id(a)] = r_arc
        cx, cy = (ox, oy) if a["vertex"] == "O" else (nx, ny)
        arc_curves.append((cx, cy, a["deg1"], a["deg2"], r_arc))

    def place_and_reserve(bx, by, dirs, min_clear=10):
        p = _label_pos(bx, by, dirs, segs, arc_curves=arc_curves, min_clear=min_clear, label_pts=label_pts_all)
        cx, cy = clamp_label(p[0], p[1], width, height)
        label_pts_all.append((cx, cy))
        return cx, cy

    lbl_t1 = place_and_reserve(t1x, t1y, [tilt_deg + 90, tilt_deg - 90])
    lbl_t2 = place_and_reserve(t2x, t2y, [tilt_deg + 90, tilt_deg - 90])
    lbl_b1 = place_and_reserve(b1x, b1y, [tilt_deg + 90, tilt_deg - 90])
    lbl_b2 = place_and_reserve(b2x, b2y, [tilt_deg + 90, tilt_deg - 90])
    lbl_v1 = place_and_reserve(v1x, v1y, [trans_deg_no + 90, trans_deg_no - 90])
    lbl_v2 = place_and_reserve(v2x, v2y, [trans_deg_no + 90, trans_deg_no - 90])

    arc_label_pt = {}
    for a in arcs:
        cx, cy = (ox, oy) if a["vertex"] == "O" else (nx, ny)
        bis = _arc_bisector_deg(a["deg1"], a["deg2"])
        offsets = (0, 12, -12, 24, -24, 36, -36, 48, -48)
        best_pt = None
        best_clear = -1e9
        accepted = False
        for r_try in (22, 27, 32, 38, 44, 50):
            for off in offsets:
                trial = pt(cx, cy, r_try, bis + off)
                trial = clamp_label(trial[0], trial[1], width, height)
                clear_lbl = 999.0
                for px, py in label_pts_all:
                    d_l = math.hypot(trial[0] - px, trial[1] - py)
                    if d_l < clear_lbl:
                        clear_lbl = d_l
                clear_seg = min(
                    _seg_point_dist(trial[0], trial[1], ax, ay, bx, by) for ax, ay, bx, by in segs
                )
                clear_arc = _point_arc_dist(trial[0], trial[1], cx, cy, a["deg1"], a["deg2"], 14.0)
                score = min(clear_lbl, clear_seg + 3.0, clear_arc + 8.0)
                if clear_lbl >= 22.0 and clear_seg >= 12.0 and clear_arc >= 8.0:
                    best_pt, accepted = trial, True
                    break
                if score > best_clear:
                    best_clear, best_pt = score, trial
            if accepted:
                break
        lx, ly = best_pt
        arc_label_pt[id(a)] = (lx, ly)
        label_pts_all.append((lx, ly))

    def get_best_vertex_label_pos(cx, cy, v_arcs, tilt_d, trans_d):
        candidate_dirs = [
            (tilt_d + 90) % 360,
            (tilt_d - 90) % 360,
            (trans_d + 90) % 360,
            (trans_d - 90) % 360,
            (tilt_d + 135) % 360,
            (tilt_d + 45) % 360,
            (tilt_d + 225) % 360,
            (tilt_d + 315) % 360,
        ]
        candidate_dirs += [d for d in range(0, 360, 15) if d not in candidate_dirs]
        best_cand = None
        best_min_dist = -1
        for dist in (13.0, 15.0, 17.0, 19.0, 21.0, 24.0, 27.0, 30.0):
            for side_deg in candidate_dirs:
                cand_x, cand_y = pt(cx, cy, dist, side_deg)
                cand_x, cand_y = clamp_label(cand_x, cand_y, width, height, margin=15)
                min_dist_to_label = 999.0
                for a in v_arcs:
                    lx, ly = arc_label_pt.get(id(a), _arc_label_point(cx, cy, a["deg1"], a["deg2"], 22))
                    d = math.hypot(cand_x - lx, cand_y - ly)
                    if d < min_dist_to_label:
                        min_dist_to_label = d
                min_dist_to_arc = 999.0
                for a in v_arcs:
                    d_arc = _point_arc_dist(cand_x, cand_y, cx, cy, a["deg1"], a["deg2"], 14.0)
                    if d_arc < min_dist_to_arc:
                        min_dist_to_arc = d_arc
                min_dist_to_seg = min(
                    _seg_point_dist(cand_x, cand_y, ax, ay, bx, by) for ax, ay, bx, by in segs
                )
                min_dist_to_other = 999.0
                for lx, ly in label_pts_all:
                    d_o = math.hypot(cand_x - lx, cand_y - ly)
                    if d_o < min_dist_to_other:
                        min_dist_to_other = d_o
                total_clearance = min(min_dist_to_label, min_dist_to_arc, min_dist_to_seg, min_dist_to_other)
                if (min_dist_to_label >= 14.0 and min_dist_to_seg >= 12.0
                        and min_dist_to_other >= 12.0 and min_dist_to_arc >= 7.0):
                    return (cand_x, cand_y)
                if total_clearance > best_min_dist:
                    best_min_dist = total_clearance
                    best_cand = (cand_x, cand_y)
        return best_cand

    lbl_o = get_best_vertex_label_pos(ox, oy, arcs_by_vertex.get("O", []), tilt_deg, trans_deg_no)
    lbl_n = get_best_vertex_label_pos(nx, ny, arcs_by_vertex.get("N", []), tilt_deg, trans_deg_no)

    arcs_svg = ""
    for a in arcs:
        cx, cy = (ox, oy) if a["vertex"] == "O" else (nx, ny)
        arcs_svg += angle_mark_svg(
            cx, cy, a["deg1"], a["deg2"], a["label"],
            dashed=a.get("dashed", False),
            arc_r=arc_radius[id(a)],
            label_pt=arc_label_pt[id(a)],
        )

    xs = [t1x, t2x, b1x, b2x, v1x, v2x, ox, nx,
          pt_t1_x, pt_t2_x, pt_b1_x, pt_b2_x, pt_v1_x, pt_v2_x,
          lbl_t1[0], lbl_t2[0], lbl_b1[0], lbl_b2[0], lbl_v1[0], lbl_v2[0],
          lbl_o[0], lbl_n[0]]
    ys = [t1y, t2y, b1y, b2y, v1y, v2y, oy, ny,
          pt_t1_y, pt_t2_y, pt_b1_y, pt_b2_y, pt_v1_y, pt_v2_y,
          lbl_t1[1], lbl_t2[1], lbl_b1[1], lbl_b2[1], lbl_v1[1], lbl_v2[1],
          lbl_o[1], lbl_n[1]]
    for a in arcs:
        cx, cy = (ox, oy) if a["vertex"] == "O" else (nx, ny)
        for d in (a["deg1"], a["deg2"]):
            ex, ey = pt(cx, cy, arc_radius[id(a)], d)
            xs.append(ex)
            ys.append(ey)
        lx, ly = arc_label_pt[id(a)]
        xs.extend([lx - 12, lx + 12])
        ys.extend([ly - 10, ly + 6])

    pad = 12.0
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

    svg = (
        f"<svg width='{width}' height='{height}' viewBox='{view_box}' xmlns='http://www.w3.org/2000/svg'>"
        f"<line x1='{t1x:.1f}' y1='{t1y:.1f}' x2='{t2x:.1f}' y2='{t2y:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{b1x:.1f}' y1='{b1y:.1f}' x2='{b2x:.1f}' y2='{b2y:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{v2x:.1f}' y1='{v2y:.1f}' x2='{v1x:.1f}' y2='{v1y:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{arrowhead_polygon_svg(t2x, t2y, tilt_deg)}"
        f"{arrowhead_polygon_svg(t1x, t1y, tilt_deg + 180)}"
        f"{arrowhead_polygon_svg(b2x, b2y, tilt_deg)}"
        f"{arrowhead_polygon_svg(b1x, b1y, tilt_deg + 180)}"
        f"{arrowhead_polygon_svg(v1x, v1y, trans_deg_no)}"
        f"{arrowhead_polygon_svg(v2x, v2y, trans_deg_no + 180)}"
        f"<circle cx='{ox:.1f}' cy='{oy:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{nx:.1f}' cy='{ny:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{pt_t1_x:.1f}' cy='{pt_t1_y:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{pt_t2_x:.1f}' cy='{pt_t2_y:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{pt_b1_x:.1f}' cy='{pt_b1_y:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{pt_b2_x:.1f}' cy='{pt_b2_y:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{pt_v1_x:.1f}' cy='{pt_v1_y:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{pt_v2_x:.1f}' cy='{pt_v2_y:.1f}' r='1.8' fill='black'/>"
        f"<text x='{lbl_o[0]:.1f}' y='{lbl_o[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}' text-anchor='middle'>{o_pt}</text>"
        f"<text x='{lbl_n[0]:.1f}' y='{lbl_n[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}' text-anchor='middle'>{n_pt}</text>"
        f"<text x='{lbl_t1[0]:.1f}' y='{lbl_t1[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}' text-anchor='middle'>{t1}</text>"
        f"<text x='{lbl_t2[0]:.1f}' y='{lbl_t2[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}' text-anchor='middle'>{t2}</text>"
        f"<text x='{lbl_b1[0]:.1f}' y='{lbl_b1[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}' text-anchor='middle'>{b1}</text>"
        f"<text x='{lbl_b2[0]:.1f}' y='{lbl_b2[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}' text-anchor='middle'>{b2}</text>"
        f"<text x='{lbl_v1[0]:.1f}' y='{lbl_v1[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}' text-anchor='middle'>{v1}</text>"
        f"<text x='{lbl_v2[0]:.1f}' y='{lbl_v2[1]+4:.1f}' font-size='{LABEL_FONT_SIZE}' font-weight='{FONT_WEIGHT}' text-anchor='middle'>{v2}</text>"
        f"{arcs_svg}"
        f"</svg><br>"
    )
    return svg

def generate_row_data(i):
    letter_sets = [
        ("A", "B", "P", "Q", "L", "M", "O", "N"),
        ("C", "D", "E", "F", "R", "S", "X", "Y"),
        ("K", "L", "M", "N", "T", "U", "P", "Q"),
        ("W", "X", "Y", "Z", "C", "D", "A", "B"),
        ("P", "Q", "R", "S", "E", "F", "M", "N"),
        ("A", "B", "C", "D", "X", "Y", "K", "L"),
        ("E", "F", "G", "H", "M", "N", "P", "Q"),
        ("S", "T", "V", "W", "Y", "Z", "U", "X"),
        ("J", "K", "N", "P", "Q", "S", "M", "R"),
        ("B", "C", "D", "F", "H", "K", "E", "G"),
    ]
    
    set_idx = (i - 1) % len(letter_sets)
    t1, t2, b1, b2, v1, v2, o_pt, n_pt = letter_sets[set_idx]
    
    given_angles = [
        70, 65, 75, 80, 60, 55, 50, 45, 40, 85,
        72, 68, 78, 52, 58, 110, 115, 120, 125, 130,
        105, 100, 135, 140, 95, 108, 112, 118, 122, 128,
        132, 138, 142, 145, 150, 35, 38, 42, 46, 48,
        54, 56, 62, 64, 66, 74, 76, 82, 84, 86
    ]
    given_deg = given_angles[i - 1]
    supp_deg = 180 - given_deg
    
    tilt_deg = ((i - 1) * 7 - 14) % 25 - 12
    transversal_slope = (tilt_deg + given_deg - 180) % 360

    use_counterpart = (i % 2 == 0)
    if use_counterpart:
        given_angle_name = f"{t2}{o_pt}{n_pt}"
        given_arc = {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope + 180}
    else:
        given_angle_name = f"{b2}{n_pt}{v2}"
        given_arc = {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope + 180}

    q_type = 1 if i == 1 else ((i - 1) % 4 + 1)
    
    if q_type == 1:
        ang1_name = f"{t2}{o_pt}{v1}"
        ang2_name = f"{b1}{n_pt}{v2}"
        
        ang1_val = supp_deg
        ang2_val = supp_deg
        ans_val = ang1_val + ang2_val

        target_arcs = [
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"{ang1_val}°", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": f"{ang2_val}°", "dashed": True},
        ]
        
        q_en = f"Refer the figure given below with two parallel lines and their transversal.<br>If $\\angle {given_angle_name} = {given_deg}^o$, what will be the measure of $\\angle {ang1_name}+\\angle {ang2_name}$?<br>"
        q_mr = f"सोबतच्या आकृती मध्ये दोन समांतर रेषा आणि त्यांची छेदिका दाखविली आहे.<br>जर $\\angle {given_angle_name} = {given_deg}^o$ असेल तर, $\\angle {ang1_name}+\\angle {ang2_name}$ चे माप किती?<br>"
        
        if use_counterpart:
            sol_en_steps = (
                f"$1)$ $\\angle {ang1_name}$ and $\\angle {given_angle_name}$ form a linear pair of angles on line ${v1}{v2}$.<br>\n"
                f"$\\therefore \\angle {ang1_name} + \\angle {given_angle_name} = 180^o$<br>\n"
                f"$\\therefore \\angle {ang1_name} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {ang1_name} = 180^o - {given_deg}^o = {ang1_val}^o$.<br>\n"
                f"$2)$ Line ${t1}{t2} \\parallel$ line ${b1}{b2}$ and line ${v1}{v2}$ is the transversal.<br>\n"
                f"Angles $\\angle {ang2_name}$ and $\\angle {ang1_name}$ are alternate exterior angles.<br>\n"
                f"Since alternate exterior angles formed by parallel lines and a transversal are equal:<br>\n"
                f"$\\angle {ang2_name} = \\angle {ang1_name} = {ang2_val}^o$.<br>\n"
                f"$3)$ Now, we calculate the required addition:<br>\n"
                f"$\\angle {ang1_name} + \\angle {ang2_name} = {ang1_val}^o + {ang2_val}^o = {ans_val}^o$.<br>\n"
            )
            sol_mr_steps = (
                f"$1)$ $\\angle {ang1_name}$ आणि $\\angle {given_angle_name}$ हे रेषा ${v1}{v2}$ वर रेषीय जोडीतील कोन आहेत.<br>\n"
                f"$\\therefore \\angle {ang1_name} + \\angle {given_angle_name} = 180^o$<br>\n"
                f"$\\therefore \\angle {ang1_name} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {ang1_name} = 180^o - {given_deg}^o = {ang1_val}^o$.<br>\n"
                f"$2)$ रेषा ${t1}{t2} \\parallel$ रेषा ${b1}{b2}$ आणि रेषा ${v1}{v2}$ ही छेदिका आहे.<br>\n"
                f"$\\angle {ang2_name}$ आणि $\\angle {ang1_name}$ हे बाह्य व्युत्क्रम कोन आहेत.<br>\n"
                f"समांतर रेषा आणि छेदिकेमुळे तयार होणारे बाह्य व्युत्क्रम कोन समान मापाचे असतात:<br>\n"
                f"$\\angle {ang2_name} = \\angle {ang1_name} = {ang2_val}^o$.<br>\n"
                f"$3)$ आता, विचारलेली बेरीज करू:<br>\n"
                f"$\\angle {ang1_name} + \\angle {ang2_name} = {ang1_val}^o + {ang2_val}^o = {ans_val}^o$.<br>\n"
            )
        else:
            sol_en_steps = (
                f"$1)$ $\\angle {b1}{n_pt}{v2}$ and $\\angle {given_angle_name}$ form a linear pair of angles on line ${b1}{b2}$.<br>\n"
                f"$\\therefore \\angle {b1}{n_pt}{v2} + \\angle {given_angle_name} = 180^o$<br>\n"
                f"$\\therefore \\angle {b1}{n_pt}{v2} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {b1}{n_pt}{v2} = 180^o - {given_deg}^o = {ang2_val}^o$.<br>\n"
                f"$2)$ Line ${t1}{t2} \\parallel$ line ${b1}{b2}$ and line ${v1}{v2}$ is the transversal.<br>\n"
                f"Angles $\\angle {ang1_name}$ and $\\angle {b1}{n_pt}{v2}$ are alternate exterior angles.<br>\n"
                f"Since alternate exterior angles formed by parallel lines and a transversal are equal:<br>\n"
                f"$\\angle {ang1_name} = \\angle {b1}{n_pt}{v2} = {ang1_val}^o$.<br>\n"
                f"$3)$ Now, we calculate the required addition:<br>\n"
                f"$\\angle {ang1_name} + \\angle {ang2_name} = {ang1_val}^o + {ang2_val}^o = {ans_val}^o$.<br>\n"
            )
            sol_mr_steps = (
                f"$1)$ $\\angle {b1}{n_pt}{v2}$ आणि $\\angle {given_angle_name}$ हे रेषा ${b1}{b2}$ वर रेषीय जोडीतील कोन आहेत.<br>\n"
                f"$\\therefore \\angle {b1}{n_pt}{v2} + \\angle {given_angle_name} = 180^o$<br>\n"
                f"$\\therefore \\angle {b1}{n_pt}{v2} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {b1}{n_pt}{v2} = 180^o - {given_deg}^o = {ang2_val}^o$.<br>\n"
                f"$2)$ रेषा ${t1}{t2} \\parallel$ रेषा ${b1}{b2}$ आणि रेषा ${v1}{v2}$ ही छेदिका आहे.<br>\n"
                f"$\\angle {ang1_name}$ आणि $\\angle {b1}{n_pt}{v2}$ हे बाह्य व्युत्क्रम कोन आहेत.<br>\n"
                f"समांतर रेषा आणि छेदिकेमुळे तयार होणारे बाह्य व्युत्क्रम कोन समान मापाचे असतात:<br>\n"
                f"$\\angle {ang1_name} = \\angle {b1}{n_pt}{v2} = {ang1_val}^o$.<br>\n"
                f"$3)$ आता, विचारलेली बेरीज करू:<br>\n"
                f"$\\angle {ang1_name} + \\angle {ang2_name} = {ang1_val}^o + {ang2_val}^o = {ans_val}^o$.<br>\n"
            )
        
    elif q_type == 2:
        ang1_name = f"{t1}{o_pt}{v1}"
        ang2_name = f"{b1}{n_pt}{v2}"
        
        ang1_val = given_deg
        ang2_val = supp_deg
        ans_val = 180

        target_arcs = [
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": f"{ang1_val}°", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": f"{ang2_val}°", "dashed": True},
        ]
        
        q_en = f"Refer the figure given below with two parallel lines and their transversal.<br>If $\\angle {given_angle_name} = {given_deg}^o$, what will be the measure of $\\angle {ang1_name}+\\angle {ang2_name}$?<br>"
        q_mr = f"सोबतच्या आकृती मध्ये दोन समांतर रेषा आणि त्यांची छेदिका दाखविली आहे.<br>जर $\\angle {given_angle_name} = {given_deg}^o$ असेल तर, $\\angle {ang1_name}+\\angle {ang2_name}$ चे माप किती?<br>"
        
        if use_counterpart:
            sol_en_steps = (
                f"$1)$ $\\angle {ang1_name}$ and $\\angle {given_angle_name}$ are vertically opposite angles.<br>\n"
                f"Therefore, $\\angle {ang1_name} = \\angle {given_angle_name} = {ang1_val}^o$.<br>\n"
                f"$2)$ Line ${t1}{t2} \\parallel$ line ${b1}{b2}$ and line ${v1}{v2}$ is the transversal.<br>\n"
                f"$\\angle {b2}{n_pt}{v2}$ and $\\angle {given_angle_name}$ are corresponding angles.<br>\n"
                f"Therefore, $\\angle {b2}{n_pt}{v2} = \\angle {given_angle_name} = {given_deg}^o$.<br>\n"
                f"$\\angle {ang2_name}$ and $\\angle {b2}{n_pt}{v2}$ form a linear pair of angles on line ${b1}{b2}$.<br>\n"
                f"$\\therefore \\angle {ang2_name} + \\angle {b2}{n_pt}{v2} = 180^o$<br>\n"
                f"$\\therefore \\angle {ang2_name} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {ang2_name} = 180^o - {given_deg}^o = {ang2_val}^o$.<br>\n"
                f"$3)$ Now, we calculate the required addition:<br>\n"
                f"$\\angle {ang1_name} + \\angle {ang2_name} = {ang1_val}^o + {ang2_val}^o = {ans_val}^o$.<br>\n"
            )
            sol_mr_steps = (
                f"$1)$ $\\angle {ang1_name}$ आणि $\\angle {given_angle_name}$ हे परस्पर विरुद्ध कोन आहेत.<br>\n"
                f"म्हणून, $\\angle {ang1_name} = \\angle {given_angle_name} = {ang1_val}^o$.<br>\n"
                f"$2)$ रेषा ${t1}{t2} \\parallel$ रेषा ${b1}{b2}$ आणि रेषा ${v1}{v2}$ ही छेदिका आहे.<br>\n"
                f"$\\angle {b2}{n_pt}{v2}$ आणि $\\angle {given_angle_name}$ हे संगत कोन आहेत.<br>\n"
                f"म्हणून, $\\angle {b2}{n_pt}{v2} = \\angle {given_angle_name} = {given_deg}^o$.<br>\n"
                f"$\\angle {ang2_name}$ आणि $\\angle {b2}{n_pt}{v2}$ हे रेषा ${b1}{b2}$ वर रेषीय जोडीतील कोन आहेत.<br>\n"
                f"$\\therefore \\angle {ang2_name} + \\angle {b2}{n_pt}{v2} = 180^o$<br>\n"
                f"$\\therefore \\angle {ang2_name} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {ang2_name} = 180^o - {given_deg}^o = {ang2_val}^o$.<br>\n"
                f"$3)$ आता, विचारलेली बेरीज करू:<br>\n"
                f"$\\angle {ang1_name} + \\angle {ang2_name} = {ang1_val}^o + {ang2_val}^o = {ans_val}^o$.<br>\n"
            )
        else:
            sol_en_steps = (
                f"$1)$ Line ${t1}{t2} \\parallel$ line ${b1}{b2}$ and line ${v1}{v2}$ is the transversal.<br>\n"
                f"Angles $\\angle {ang1_name}$ and $\\angle {given_angle_name}$ are alternate exterior angles.<br>\n"
                f"Therefore, $\\angle {ang1_name} = \\angle {given_angle_name} = {ang1_val}^o$.<br>\n"
                f"$2)$ $\\angle {ang2_name}$ and $\\angle {given_angle_name}$ form a linear pair of angles on line ${b1}{b2}$.<br>\n"
                f"$\\therefore \\angle {ang2_name} + \\angle {given_angle_name} = 180^o$<br>\n"
                f"$\\therefore \\angle {ang2_name} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {ang2_name} = 180^o - {given_deg}^o = {ang2_val}^o$.<br>\n"
                f"$3)$ Now, we calculate the required addition:<br>\n"
                f"$\\angle {ang1_name} + \\angle {ang2_name} = {ang1_val}^o + {ang2_val}^o = {ans_val}^o$.<br>\n"
            )
            sol_mr_steps = (
                f"$1)$ रेषा ${t1}{t2} \\parallel$ रेषा ${b1}{b2}$ आणि रेषा ${v1}{v2}$ ही छेदिका आहे.<br>\n"
                f"$\\angle {ang1_name}$ आणि $\\angle {given_angle_name}$ हे बाह्य व्युत्क्रम कोन आहेत.<br>\n"
                f"म्हणून, $\\angle {ang1_name} = \\angle {given_angle_name} = {ang1_val}^o$.<br>\n"
                f"$2)$ $\\angle {ang2_name}$ आणि $\\angle {given_angle_name}$ हे रेषा ${b1}{b2}$ वर रेषीय जोडीतील कोन आहेत.<br>\n"
                f"$\\therefore \\angle {ang2_name} + \\angle {given_angle_name} = 180^o$<br>\n"
                f"$\\therefore \\angle {ang2_name} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {ang2_name} = 180^o - {given_deg}^o = {ang2_val}^o$.<br>\n"
                f"$3)$ आता, विचारलेली बेरीज करू:<br>\n"
                f"$\\angle {ang1_name} + \\angle {ang2_name} = {ang1_val}^o + {ang2_val}^o = {ans_val}^o$.<br>\n"
            )

    elif q_type == 3:
        ang1_name = f"{t1}{o_pt}{n_pt}"
        ang2_name = f"{t2}{o_pt}{v1}"
        
        ang1_val = supp_deg
        ang2_val = supp_deg
        ans_val = ang1_val + ang2_val

        target_arcs = [
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": f"{ang1_val}°", "dashed": True},
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"{ang2_val}°", "dashed": True},
        ]
        
        q_en = f"Refer the figure given below with two parallel lines and their transversal.<br>If $\\angle {given_angle_name} = {given_deg}^o$, what will be the measure of $\\angle {ang1_name}+\\angle {ang2_name}$?<br>"
        q_mr = f"सोबतच्या आकृती मध्ये दोन समांतर रेषा आणि त्यांची छेदिका दाखविली आहे.<br>जर $\\angle {given_angle_name} = {given_deg}^o$ असेल तर, $\\angle {ang1_name}+\\angle {ang2_name}$ चे माप किती?<br>"
        
        if use_counterpart:
            sol_en_steps = (
                f"$1)$ $\\angle {ang1_name}$ and $\\angle {given_angle_name}$ form a linear pair of angles on line ${t1}{t2}$.<br>\n"
                f"$\\therefore \\angle {ang1_name} + \\angle {given_angle_name} = 180^o$<br>\n"
                f"$\\therefore \\angle {ang1_name} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {ang1_name} = 180^o - {given_deg}^o = {ang1_val}^o$.<br>\n"
                f"$2)$ $\\angle {ang2_name}$ and $\\angle {given_angle_name}$ form a linear pair of angles on line ${v1}{v2}$.<br>\n"
                f"$\\therefore \\angle {ang2_name} + \\angle {given_angle_name} = 180^o$<br>\n"
                f"$\\therefore \\angle {ang2_name} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {ang2_name} = 180^o - {given_deg}^o = {ang2_val}^o$.<br>\n"
                f"$3)$ Now, we calculate the required addition:<br>\n"
                f"$\\angle {ang1_name} + \\angle {ang2_name} = {ang1_val}^o + {ang2_val}^o = {ans_val}^o$.<br>\n"
            )
            sol_mr_steps = (
                f"$1)$ $\\angle {ang1_name}$ आणि $\\angle {given_angle_name}$ हे रेषा ${t1}{t2}$ वर रेषीय जोडीतील कोन आहेत.<br>\n"
                f"$\\therefore \\angle {ang1_name} + \\angle {given_angle_name} = 180^o$<br>\n"
                f"$\\therefore \\angle {ang1_name} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {ang1_name} = 180^o - {given_deg}^o = {ang1_val}^o$.<br>\n"
                f"$2)$ $\\angle {ang2_name}$ आणि $\\angle {given_angle_name}$ हे रेषा ${v1}{v2}$ वर रेषीय जोडीतील कोन आहेत.<br>\n"
                f"$\\therefore \\angle {ang2_name} + \\angle {given_angle_name} = 180^o$<br>\n"
                f"$\\therefore \\angle {ang2_name} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {ang2_name} = 180^o - {given_deg}^o = {ang2_val}^o$.<br>\n"
                f"$3)$ आता, विचारलेली बेरीज करू:<br>\n"
                f"$\\angle {ang1_name} + \\angle {ang2_name} = {ang1_val}^o + {ang2_val}^o = {ans_val}^o$.<br>\n"
            )
        else:
            sol_en_steps = (
                f"$1)$ $\\angle {b1}{n_pt}{v2}$ and $\\angle {given_angle_name}$ form a linear pair of angles on line ${b1}{b2}$.<br>\n"
                f"$\\therefore \\angle {b1}{n_pt}{v2} + \\angle {given_angle_name} = 180^o$<br>\n"
                f"$\\therefore \\angle {b1}{n_pt}{v2} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {b1}{n_pt}{v2} = 180^o - {given_deg}^o = {supp_deg}^o$.<br>\n"
                f"$2)$ Line ${t1}{t2} \\parallel$ line ${b1}{b2}$ and line ${v1}{v2}$ is the transversal.<br>\n"
                f"$\\angle {ang1_name}$ and $\\angle {b1}{n_pt}{v2}$ are corresponding angles.<br>\n"
                f"Therefore, $\\angle {ang1_name} = \\angle {b1}{n_pt}{v2} = {ang1_val}^o$.<br>\n"
                f"$3)$ $\\angle {ang2_name}$ and $\\angle {b1}{n_pt}{v2}$ are alternate exterior angles.<br>\n"
                f"Therefore, $\\angle {ang2_name} = \\angle {b1}{n_pt}{v2} = {ang2_val}^o$.<br>\n"
                f"$4)$ Now, we calculate the required addition:<br>\n"
                f"$\\angle {ang1_name} + \\angle {ang2_name} = {ang1_val}^o + {ang2_val}^o = {ans_val}^o$.<br>\n"
            )
            sol_mr_steps = (
                f"$1)$ $\\angle {b1}{n_pt}{v2}$ आणि $\\angle {given_angle_name}$ हे रेषा ${b1}{b2}$ वर रेषीय जोडीतील कोन आहेत.<br>\n"
                f"$\\therefore \\angle {b1}{n_pt}{v2} + \\angle {given_angle_name} = 180^o$<br>\n"
                f"$\\therefore \\angle {b1}{n_pt}{v2} + {given_deg}^o = 180^o$<br>\n"
                f"$\\therefore \\angle {b1}{n_pt}{v2} = 180^o - {given_deg}^o = {supp_deg}^o$.<br>\n"
                f"$2)$ रेषा ${t1}{t2} \\parallel$ रेषा ${b1}{b2}$ आणि रेषा ${v1}{v2}$ ही छेदिका आहे.<br>\n"
                f"$\\angle {ang1_name}$ आणि $\\angle {b1}{n_pt}{v2}$ हे संगत कोन आहेत.<br>\n"
                f"म्हणून, $\\angle {ang1_name} = \\angle {b1}{n_pt}{v2} = {ang1_val}^o$.<br>\n"
                f"$3)$ $\\angle {ang2_name}$ आणि $\\angle {b1}{n_pt}{v2}$ हे बाह्य व्युत्क्रम कोन आहेत.<br>\n"
                f"म्हणून, $\\angle {ang2_name} = \\angle {b1}{n_pt}{v2} = {ang2_val}^o$.<br>\n"
                f"$4)$ आता, विचारलेली बेरीज करू:<br>\n"
                f"$\\angle {ang1_name} + \\angle {ang2_name} = {ang1_val}^o + {ang2_val}^o = {ans_val}^o$.<br>\n"
            )

    else:
        ang1_name = f"{t1}{o_pt}{n_pt}"
        ang2_name = f"{b1}{n_pt}{o_pt}"
        
        ang1_val = supp_deg
        ang2_val = given_deg
        ans_val = 180

        target_arcs = [
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": f"{ang1_val}°", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": f"{ang2_val}°", "dashed": True},
        ]
        
        q_en = f"Refer the figure given below with two parallel lines and their transversal.<br>If $\\angle {given_angle_name} = {given_deg}^o$, what will be the measure of $\\angle {ang1_name}+\\angle {ang2_name}$?<br>"
        q_mr = f"सोबतच्या आकृती मध्ये दोन समांतर रेषा आणि त्यांची छेदिका दाखविली आहे.<br>जर $\\angle {given_angle_name} = {given_deg}^o$ असेल तर, $\\angle {ang1_name}+\\angle {ang2_name}$ चे माप किती?<br>"
        
        sol_en_steps = (
            f"$1)$ Line ${t1}{t2} \\parallel$ line ${b1}{b2}$ and line ${v1}{v2}$ is the transversal.<br>\n"
            f"$\\angle {ang1_name}$ and $\\angle {ang2_name}$ are interior angles on the same side of transversal line ${v1}{v2}$.<br>\n"
            f"The interior angles formed on the same side of a transversal of two parallel lines are supplementary (their sum is $180^o$).<br>\n"
            f"$2)$ Therefore, the required addition is:<br>\n"
            f"$\\angle {ang1_name} + \\angle {ang2_name} = 180^o$.<br>\n"
        )
        sol_mr_steps = (
            f"$1)$ रेषा ${t1}{t2} \\parallel$ रेषा ${b1}{b2}$ आणि रेषा ${v1}{v2}$ ही छेदिका आहे.<br>\n"
            f"$\\angle {ang1_name}$ आणि $\\angle {ang2_name}$ हे छेदिका रेषा ${v1}{v2}$ च्या एकाच बाजूचे आंतरकोन आहेत.<br>\n"
            f"समांतर रेषांना छेदिकेने छेदल्यावर तयार होणारे एकाच बाजूचे आंतरकोन परस्परांचे पूरक कोन असतात (त्यांच्या मापांची बेरीज $180^o$ असते).<br>\n"
            f"$2)$ आता, विचारलेली बेरीज करू:<br>\n"
            f"$\\angle {ang1_name} + \\angle {ang2_name} = 180^o$.<br>\n"
        )

    given_arc_labeled = {**given_arc, "label": f"{given_deg}°", "dashed": False}

    svg_code_q = generate_parallel_transversal_svg(
        t1, t2, b1, b2, v1, v2, o_pt, n_pt, transversal_slope, tilt_deg,
        arcs=[given_arc_labeled]
    )
    svg_code_sol = generate_parallel_transversal_svg(
        t1, t2, b1, b2, v1, v2, o_pt, n_pt, transversal_slope, tilt_deg,
        arcs=[given_arc_labeled] + target_arcs
    )

    q_text = f"{q_en}#{q_mr}{svg_code_q}"
    
    correct_ans = f"${ans_val}^o$.<br>"
    
    # Distractors modeled on common student misconceptions
    comp_val = abs(90 - given_deg)  # complement, often confused with the supplement
    if ans_val == 180:
        # q_type 2/4: one acute + one obtuse angle, correctly summing to 180
        distractor_candidates = [
            2 * given_deg,        # added the given angle to itself, skipped finding the supplement
            2 * supp_deg,         # took the supplement for both angles instead of just one
            given_deg + comp_val, # confused supplementary (180) with complementary (90)
            supp_deg,             # applied the linear pair but reported only that one angle
            given_deg,            # reported only the given angle itself
        ]
    else:
        # q_type 1/3: two linear-pair-derived angles, correctly summing to 2 x supp_deg
        distractor_candidates = [
            2 * given_deg,             # directly added the given angles, skipped the supplement step
            given_deg + supp_deg,      # applied the linear pair rule to only one of the two angles
            2 * comp_val,              # confused supplementary (180) with complementary (90)
            abs(180 - 2 * given_deg),  # subtracted the sum of the given angles from 180 in one step,
                                       # instead of finding each linear pair separately
        ]

    filtered_d = []
    for d in distractor_candidates:
        if d > 0 and d != ans_val and f"${d}^o$.<br>" not in filtered_d:
            filtered_d.append(f"${d}^o$.<br>")

    # top up with generic fallbacks if fewer than 3 misconception-based options survive filtering
    fallback = [f"${ans_val+20}^o$.<br>", f"${abs(ans_val-20)}^o$.<br>", f"${360-ans_val}^o$.<br>", f"$150^o$.<br>"]
    for fb in fallback:
        if len(filtered_d) >= 5:
            break
        if fb not in filtered_d and fb != f"${ans_val}^o$.<br>":
            filtered_d.append(fb)

    rng = random.Random(i * 1007 + 43)
    if i == 1:
        wa1, wa2, wa3 = f"$140^o$.<br>", f"$180^o$.<br>", f"$250^o$.<br>"
    else:
        chosen_wa = rng.sample(filtered_d, 3)
        wa1, wa2, wa3 = chosen_wa[0], chosen_wa[1], chosen_wa[2]

    sol_en = (
        f"Ans : ${ans_val}^o$.<br>\n"
        f"In the given figure, line ${t1}{t2}$ is parallel to line ${b1}{b2}$, and line ${v1}{v2}$ is their transversal intersecting line ${t1}{t2}$ at point ${o_pt}$ and line ${b1}{b2}$ at point ${n_pt}$.<br>\n"
        f"{svg_code_sol}"
        f"From the given information,<br>\n"
        f"$\\angle {given_angle_name} = {given_deg}^o$.<br>\n"
        f"{sol_en_steps}"
        f"Therefore, ${ans_val}^o$ is the answer.<br>\n"
        f"<span style='color: blue;'>Note : There are many other ways to find this answer by using the properties of angles created due to transversal of two parallel lines. You can explore them yourself.<br></span>\n"
    )
    
    sol_mr = (
        f"उत्तर : ${ans_val}^o$.<br>\n"
        f"दिलेल्या आकृतीमध्ये, रेषा ${t1}{t2}$ आणि रेषा ${b1}{b2}$ या समांतर रेषा असून रेषा ${v1}{v2}$ ही त्यांची छेदिका आहे, जी रेषा ${t1}{t2}$ ला बिंदू ${o_pt}$ मध्ये आणि रेषा ${b1}{b2}$ ला बिंदू ${n_pt}$ मध्ये छेदते.<br>\n"
        f"{svg_code_sol}"
        f"दिलेल्या माहितीनुसार,<br>\n"
        f"$\\angle {given_angle_name} = {given_deg}^o$.<br>\n"
        f"{sol_mr_steps}"
        f"म्हणून, ${ans_val}^o$ हे उत्तर.<br>\n"
        f"<span style='color: blue;'>टीप - या प्रश्नाचे उत्तर, दोन समांतर रेषा आणि त्यांची छेदिका यामुळे तयार होणाऱ्या कोनांचे गुणधर्म वापरून इतर पद्धतीने सुद्धा शोधता येऊ शकते.  तुम्ही स्वतः असा प्रयत्न करून पहा.<br></span>\n"
    )

    sol_text = f"{sol_en}#{sol_mr}"
    
    return {
        "q_text": q_text,
        "correct_ans": correct_ans,
        "wa1": wa1,
        "wa2": wa2,
        "wa3": wa3,
        "sol_text": sol_text,
    }

def main():
    target_dir = Path(__file__).parent
    
    file_basename = Path(__file__).stem
    excel_path = target_dir / f"{file_basename}.xlsx"
    
    rows = []
    for i in range(1, CONFIG["total_questions"] + 1):
        data = generate_row_data(i)
        row = [
            i,
            "Text",
            1,
            str(CONFIG["topic_number"]),
            data["q_text"],
            data["correct_ans"],
            None,
            None,
            None,
            data["wa1"],
            data["wa2"],
            data["wa3"],
            int(CONFIG["time_in_seconds"]),
            int(CONFIG["difficulty"]),
            None,
            str(CONFIG["contributor_email"]),
            data["sol_text"],
            None,
            int(CONFIG["variation_number"])
        ]
        rows.append(row)
        
    marker_row = ["****"] + [None] * 2 + ["****"] + [None] * (len(COLUMNS) - 4)
    rows.append(marker_row)
    
    wb = xlsxwriter.Workbook(str(excel_path))
    
    # 1. Sheet Index 0 (First Tab): Instruction Sheet (completely empty)
    ws_inst = wb.add_worksheet("Instruction")
    
    # 2. Sheet Index 1 (Second Tab): Questions Sheet (main dataset)
    ws_q = wb.add_worksheet("Questions")
    
    # Formats matching OpenXML specifications
    fmt_header = wb.add_format({
        'bold': True,
        'font_name': 'Calibri',
        'font_size': 11,
        'align': 'left',
        'valign': 'top',
        'text_wrap': False  # Overflow first header (no wrap)
    })
    
    fmt_general = wb.add_format({
        'font_name': 'Calibri',
        'font_size': 11,
        'align': 'left',
        'valign': 'top',
        'text_wrap': False
    })
    
    fmt_wrap = wb.add_format({
        'font_name': 'Calibri',
        'font_size': 11,
        'align': 'left',
        'valign': 'top',
        'text_wrap': True
    })
    
    # Text format (built-in format 49 / '@') with applyNumberFormat=1
    fmt_topic = wb.add_format({
        'num_format': 49,
        'font_name': 'Calibri',
        'font_size': 11,
        'align': 'left',
        'valign': 'top',
        'text_wrap': False
    })
    
    # Set row 0 format (Header Row: Bold, Wrapped, Left/Top aligned)
    ws_q.set_row(0, None, fmt_header)
    
    # Write Header row
    for c_idx, col_name in enumerate(COLUMNS):
        ws_q.write(0, c_idx, col_name, fmt_header)
        
    # Freeze Header Row (Row 1 frozen, so data scrolls under header at A2)
    ws_q.freeze_panes(1, 0)
    
    # Standard column widths
    col_widths = {
        "A": 3, "B": 3, "C": 3, "D": 13, "E": 60, "F": 15,
        "G": 2, "H": 2, "I": 2, "J": 15, "K": 15, "L": 15,
        "M": 5, "N": 3, "O": 3, "P": 5, "Q": 75, "R": 3, "S": 10,
    }
    for col_letter, width in col_widths.items():
        col_idx = ord(col_letter) - ord('A')
        if col_letter == "D":
            ws_q.set_column(col_idx, col_idx, width, fmt_topic)
        else:
            ws_q.set_column(col_idx, col_idx, width)
            
    wrap_cols = {4, 5, 9, 10, 11, 16}
    
    # Write data rows
    for r_idx, r_data in enumerate(rows, start=1):
        for c_idx, val in enumerate(r_data):
            if val is None:
                continue
            if c_idx == 3 and val != "****":
                ws_q.write_string(r_idx, c_idx, str(val), fmt_topic)
            elif isinstance(val, (int, float)):
                ws_q.write_number(r_idx, c_idx, val, fmt_general)
            elif c_idx in wrap_cols:
                ws_q.write_string(r_idx, c_idx, str(val), fmt_wrap)
            else:
                ws_q.write_string(r_idx, c_idx, str(val), fmt_general)
                
    # Activate Questions sheet so activeTab=1
    ws_q.activate()
    wb.close()
    print(f"Successfully generated Excel workbook at: {excel_path}")

if __name__ == "__main__":
    main()