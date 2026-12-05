import math
import random
from pathlib import Path
import xlsxwriter

CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "04030402",
    "variation_number": "108",
    "assign_no": 13,
    "variety": "3",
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

def angle_mark_svg(cx, cy, deg1, deg2, label, dashed=False, arc_r=20, label_pt=None, label_r=28, show_arc=True):
    large, sweep = _minor_arc_flags(deg1, deg2)
    sx, sy = pt(cx, cy, arc_r, deg1)
    ex, ey = pt(cx, cy, arc_r, deg2)
    dash_attr = " stroke-dasharray='2,2'" if dashed else ""
    if label_pt:
        lx, ly = label_pt
    else:
        lx, ly = _arc_label_point(cx, cy, deg1, deg2, label_r)
    arc_path = f"<path d='M {sx:.1f},{sy:.1f} A {arc_r:.1f},{arc_r:.1f} 0 {large},{sweep} {ex:.1f},{ey:.1f}' fill='none' stroke='black' stroke-width='1'{dash_attr}/>" if show_arc else ""
    return (
        f"{arc_path}"
        f"<text x='{lx:.1f}' y='{ly + 4:.1f}' font-size='{ANGLE_FONT_SIZE}' font-weight='{FONT_WEIGHT}'{HALO} text-anchor='middle'>{label}</text>"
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
    for dist in (16, 22, 28, 34, 40, 46):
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
    b1x, b1y = pt(nx, ny, len_t1, tilt_deg + 180)
    b2x, b2y = pt(nx, ny, len_t2, tilt_deg)
    len_v1 = min(45.0, ray_len_to_margin(ox, oy, trans_deg_no, width, height, margin_line))
    len_v2 = min(45.0, ray_len_to_margin(nx, ny, trans_deg_no + 180, width, height, margin_line))
    v1x, v1y = pt(ox, oy, len_v1, trans_deg_no)
    v2x, v2y = pt(nx, ny, len_v2, trans_deg_no + 180)
    segs = [(t1x, t1y, t2x, t2y), (b1x, b1y, b2x, b2y), (v2x, v2y, v1x, v1y)]
    arcs = arcs or []
    arcs_by_vertex = {"O": [], "N": []}
    for a in arcs: arcs_by_vertex[a["vertex"]].append(a)
    arc_radius = {}
    arc_curves = []
    label_pts_all = []
    for vertex, vlist in arcs_by_vertex.items():
        cx, cy = (ox, oy) if vertex == "O" else (nx, ny)
        for a in vlist:
            arc_radius[id(a)] = 14
            arc_curves.append((cx, cy, a["deg1"], a["deg2"], 14))

    def place_and_reserve(bx, by, dirs, min_clear=10):
        p = _label_pos(bx, by, dirs, segs, arc_curves=arc_curves, min_clear=min_clear, label_pts=label_pts_all)
        cx, cy = clamp_label(p[0], p[1], width, height)
        label_pts_all.append((cx, cy))
        return cx, cy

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

    arc_label_pt = {}
    for a in arcs:
        cx, cy = (ox, oy) if a["vertex"] == "O" else (nx, ny)
        is_bullet = a["label"] == "●"
        # Use radii strictly inside the arc (arc_radius=14), max 11 for bullets
        radii = (6, 8, 10, 11) if is_bullet else (22, 26, 30, 35, 40, 45, 50, 55)
        need_lbl = 15.0 if is_bullet else 20.0
        need_seg = 6.0 if is_bullet else 11.0
        offsets = [0]
        for step in (5, 10, 15, 20, 25, 30):
            offsets.extend([step, -step])
        best, best_score, done = None, -1e9, False
        for r_try in radii:
            for off in offsets:
                trial = sector_cand(cx, cy, a, r_try, off)
                trial = clamp_label(trial[0], trial[1], width, height)
                clear_lbl = 999.0
                for px, py in label_pts_all:
                    d_l = math.hypot(trial[0] - px, trial[1] - py)
                    if d_l < clear_lbl:
                        clear_lbl = d_l
                clear_seg = min(
                    _seg_point_dist(trial[0], trial[1], ax, ay, bx, by) for ax, ay, bx, by in segs
                )
                # Ensure bullet stays well inside the arc (at least 3px from arc line)
                clear_arc = _point_arc_dist(trial[0], trial[1], cx, cy, a["deg1"], a["deg2"], 14)
                if is_bullet and clear_arc < 3.0:
                    continue  # Skip positions too close to arc
                score = min(clear_lbl / need_lbl, clear_seg / need_seg)
                if clear_lbl >= need_lbl and clear_seg >= need_seg:
                    best, done = trial, True
                    break
                if score > best_score:
                    best_score, best = score, trial
            if done:
                break
        arc_label_pt[id(a)] = best
        label_pts_all.append(best)

    # Endpoint letters are placed after the angle labels so they can dodge them
    lbl_t1 = place_and_reserve(t1x, t1y, [tilt_deg + 90, tilt_deg - 90], min_clear=15)
    lbl_t2 = place_and_reserve(t2x, t2y, [tilt_deg + 90, tilt_deg - 90], min_clear=15)
    lbl_b1 = place_and_reserve(b1x, b1y, [tilt_deg + 90, tilt_deg - 90], min_clear=15)
    lbl_b2 = place_and_reserve(b2x, b2y, [tilt_deg + 90, tilt_deg - 90], min_clear=15)
    lbl_v1 = place_and_reserve(v1x, v1y, [trans_deg_no + 90, trans_deg_no - 90], min_clear=15)
    lbl_v2 = place_and_reserve(v2x, v2y, [trans_deg_no + 90, trans_deg_no - 90], min_clear=15)

    def get_best_vertex_label_pos(cx, cy, tilt_d, trans_d):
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
        best_score = -1e9
        for dist in (13.0, 15.0, 17.0, 19.0, 21.0, 24.0, 27.0, 30.0):
            for side_deg in candidate_dirs:
                cand_x, cand_y = pt(cx, cy, dist, side_deg)
                cand_x, cand_y = clamp_label(cand_x, cand_y, width, height, margin=15)
                clear_lbl = 999.0
                for lx, ly in label_pts_all:
                    d_l = math.hypot(cand_x - lx, cand_y - ly)
                    if d_l < clear_lbl:
                        clear_lbl = d_l
                clear_seg = min(
                    _seg_point_dist(cand_x, cand_y, ax, ay, bx, by) for ax, ay, bx, by in segs
                )
                clear_arc = 999.0
                for ax0, ay0, d1, d2, r_arc in arc_curves:
                    d_arc = _point_arc_dist(cand_x, cand_y, ax0, ay0, d1, d2, r_arc)
                    if d_arc < clear_arc:
                        clear_arc = d_arc
                score = min(clear_lbl, clear_seg, clear_arc + 4.0)
                if clear_lbl >= 14.0 and clear_seg >= 10.0 and clear_arc >= 6.0:
                    return (cand_x, cand_y)
                if score > best_score:
                    best_score, best_cand = score, (cand_x, cand_y)
        return best_cand

    lbl_o = get_best_vertex_label_pos(ox, oy, tilt_deg, trans_deg_no)
    lbl_n = get_best_vertex_label_pos(nx, ny, tilt_deg, trans_deg_no)
    arcs_svg = ""
    for a in arcs:
        cx, cy = (ox, oy) if a["vertex"] == "O" else (nx, ny)
        arcs_svg += angle_mark_svg(cx, cy, a["deg1"], a["deg2"], a["label"], dashed=a.get("dashed", False), arc_r=arc_radius[id(a)], label_pt=arc_label_pt[id(a)], show_arc=a.get("show_arc", True))
    xs = [t1x, t2x, b1x, b2x, v1x, v2x, ox, nx]
    ys = [t1y, t2y, b1y, b2y, v1y, v2y, oy, ny]
    for lx, ly in (lbl_t1, lbl_t2, lbl_b1, lbl_b2, lbl_v1, lbl_v2, lbl_o, lbl_n):
        xs.extend([lx - 12, lx + 12])
        ys.extend([ly - 12, ly + 12])
    for a in arcs:
        acx, acy = (ox, oy) if a["vertex"] == "O" else (nx, ny)
        for d in (a["deg1"], a["deg2"]):
            ex, ey = pt(acx, acy, arc_radius[id(a)], d)
            xs.append(ex)
            ys.append(ey)
        alx, aly = arc_label_pt[id(a)]
        xs.extend([alx - 14, alx + 14])
        ys.extend([aly - 12, aly + 12])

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

    q_subtype = (i - 1) % 3 + 1
    given_angle_name = f"{b2}{n_pt}{v2}"

    if q_subtype == 1:
        ang1_name = f"{t2}{o_pt}{v1}"
        ang2_name = f"{b1}{n_pt}{v2}"
        ang3_name = f"{t1}{o_pt}{v1}"
        ang4_name = f"{o_pt}{n_pt}{b2}"
        ans_val = 540 - 2 * given_deg
        q_arcs = [
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope + 180, "label": f"{given_deg}°", "dashed": False},
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope, "label": "●", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": "●", "dashed": True},
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": "●", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope, "label": "●", "dashed": True},
        ]
        sol_arcs = [
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"{supp_deg}°", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": f"{supp_deg}°", "dashed": True},
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": f"{given_deg}°", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"{supp_deg}°", "dashed": True},
        ]
        q_en = f"Refer the figure given below with two parallel lines and their transversal.<br>If $\\angle {given_angle_name} = {given_deg}^\\circ$, what will be the measure of $\\angle {ang1_name} + \\angle {ang2_name} + \\angle {ang3_name} + \\angle {ang4_name}$?<br>"
        q_mr = f"सोबतच्या आकृतीमध्ये दोन समांतर रेषा आणि त्यांची छेदिका दाखविली आहे.<br>जर $\\angle {given_angle_name} = {given_deg}^\\circ$ असेल, तर $\\angle {ang1_name} + \\angle {ang2_name} + \\angle {ang3_name} + \\angle {ang4_name}$ चे माप किती?<br>"
        sol_en_steps = (
            f"$1)$ Line ${t1}{t2} \\parallel$ line ${b1}{b2}$ and line ${v1}{v2}$ is the transversal.<br>\n"
            f"$2)$ Given $\\angle {given_angle_name} = {given_deg}^\\circ$.<br>\n"
            f"$3)$ $\\angle {ang3_name} = \\angle {given_angle_name} = {given_deg}^\\circ$ (these are alternate exterior angles).<br>\n"
            f"$4)$ $\\angle {ang1_name}$ and $\\angle {ang3_name}$ form a linear pair of angles on line ${t1}{t2}$.<br>\n"
            f"$\\therefore \\angle {ang1_name} + \\angle {ang3_name} = 180^\\circ$<br>\n"
            f"$\\therefore \\angle {ang1_name} + {given_deg}^\\circ = 180^\\circ . . . . $ by putting the value of $\\angle {ang3_name}$ from $(3)$.<br>\n"
            f"$\\therefore \\angle {ang1_name} = 180^\\circ - {given_deg}^\\circ = {supp_deg}^\\circ . . . . $ by putting the given value of $\\angle {given_angle_name}$.<br>\n"
            f"$5)$ $\\angle {ang2_name}$ and $\\angle {given_angle_name}$ form a linear pair of angles on line ${b1}{b2}$.<br>\n"
            f"$\\therefore \\angle {ang2_name} + \\angle {given_angle_name} = 180^\\circ$<br>\n"
            f"$\\therefore \\angle {ang2_name} + {given_deg}^\\circ = 180^\\circ . . . . $ by putting the given value of $\\angle {given_angle_name}$.<br>\n"
            f"$\\therefore \\angle {ang2_name} = 180^\\circ - {given_deg}^\\circ = {supp_deg}^\\circ$.<br>\n"
            f"$6)$ $\\angle {ang4_name}$ and $\\angle {given_angle_name}$ form a linear pair of angles on line ${b1}{b2}$.<br>\n"
            f"$\\therefore \\angle {ang4_name} + \\angle {given_angle_name} = 180^\\circ$<br>\n"
            f"$\\therefore \\angle {ang4_name} + {given_deg}^\\circ = 180^\\circ . . . . $ by putting the given value of $\\angle {given_angle_name}$.<br>\n"
            f"$\\therefore \\angle {ang4_name} = 180^\\circ - {given_deg}^\\circ = {supp_deg}^\\circ$.<br>\n"
            f"$7)$ Calculating the required sum of the four angles from $3, 4, 5$ and $6$ above:<br>\n"
            f"$\\angle {ang1_name} + \\angle {ang2_name} + \\angle {ang3_name} + \\angle {ang4_name} = {supp_deg}^\\circ + {supp_deg}^\\circ + {given_deg}^\\circ + {supp_deg}^\\circ = {ans_val}^\\circ$.<br>\n"
        )
        sol_mr_steps = (
            f"$1)$ रेषा ${t1}{t2} \\parallel$ रेषा ${b1}{b2}$ असून रेषा ${v1}{v2}$ ही त्यांची छेदिका आहे.<br>\n"
            f"$2)$ दिलेले आहे: $\\angle {given_angle_name} = {given_deg}^\\circ$.<br>\n"
            f"$3)$ $\\angle {ang3_name} = \\angle {given_angle_name} = {given_deg}^\\circ$ (बाह्य व्युत्क्रम कोन).<br>\n"
            f"$4)$ $\\angle {ang1_name}$ आणि $\\angle {ang3_name}$ हे रेषा ${t1}{t2}$ वरील रेषीय जोडीतील कोन आहेत.<br>\n"
            f"$\\therefore \\angle {ang1_name} + \\angle {ang3_name} = 180^\\circ$<br>\n"
            f"$\\therefore \\angle {ang1_name} + {given_deg}^\\circ = 180^\\circ . . . . $ $(3)$ वरून $\\angle {ang3_name}$ ची किंमत ठेवून.<br>\n"
            f"$\\therefore \\angle {ang1_name} = 180^\\circ - {given_deg}^\\circ = {supp_deg}^\\circ . . . . $ $\\angle {given_angle_name}$ ची दिलेली किंमत ठेवून.<br>\n"
            f"$5)$ $\\angle {ang2_name}$ आणि $\\angle {given_angle_name}$ हे रेषा ${b1}{b2}$ वरील रेषीय जोडीतील कोन आहेत.<br>\n"
            f"$\\therefore \\angle {ang2_name} + \\angle {given_angle_name} = 180^\\circ$<br>\n"
            f"$\\therefore \\angle {ang2_name} + {given_deg}^\\circ = 180^\\circ . . . . $ $\\angle {given_angle_name}$ ची दिलेली किंमत ठेवून.<br>\n"
            f"$\\therefore \\angle {ang2_name} = 180^\\circ - {given_deg}^\\circ = {supp_deg}^\\circ$.<br>\n"
            f"$6)$ $\\angle {ang4_name}$ आणि $\\angle {given_angle_name}$ हे रेषा ${b1}{b2}$ वरील रेषीय जोडीतील कोन आहेत.<br>\n"
            f"$\\therefore \\angle {ang4_name} + \\angle {given_angle_name} = 180^\\circ$<br>\n"
            f"$\\therefore \\angle {ang4_name} + {given_deg}^\\circ = 180^\\circ . . . . $ $\\angle {given_angle_name}$ ची दिलेली किंमत ठेवून.<br>\n"
            f"$\\therefore \\angle {ang4_name} = 180^\\circ - {given_deg}^\\circ = {supp_deg}^\\circ$.<br>\n"
            f"$7)$ विचारलेल्या चार कोनांची बेरीज करू $3, 4, 5$ आणि $6$ वरून:<br>\n"
            f"$\\angle {ang1_name} + \\angle {ang2_name} + \\angle {ang3_name} + \\angle {ang4_name} = {supp_deg}^\\circ + {supp_deg}^\\circ + {given_deg}^\\circ + {supp_deg}^\\circ = {ans_val}^\\circ$.<br>\n"
        )

    elif q_subtype == 2:
        ang1_name = f"{t1}{o_pt}{v1}"
        ang2_name = f"{o_pt}{n_pt}{b1}"
        ang3_name = f"{t2}{o_pt}{v1}"
        ang4_name = f"{t2}{o_pt}{n_pt}"
        ans_val = 180 + 2 * given_deg
        q_arcs = [
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope + 180, "label": f"{given_deg}°", "dashed": False},
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": "●", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": "●", "dashed": True},
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope, "label": "●", "dashed": True},
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope + 180, "label": "●", "dashed": True},
        ]
        sol_arcs = [
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": f"{given_deg}°", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope, "label": f"{given_deg}°", "dashed": True},
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"{supp_deg}°", "dashed": True},
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope + 180, "label": f"{given_deg}°", "dashed": True},
        ]
        q_en = f"Refer the figure given below with two parallel lines and their transversal.<br>If $\\angle {given_angle_name} = {given_deg}^\\circ$, what will be the measure of $\\angle {ang1_name} + \\angle {ang2_name} + \\angle {ang3_name} + \\angle {ang4_name}$?<br>"
        q_mr = f"सोबतच्या आकृतीमध्ये दोन समांतर रेषा आणि त्यांची छेदिका दाखविली आहे.<br>जर $\\angle {given_angle_name} = {given_deg}^\\circ$ असेल, तर $\\angle {ang1_name} + \\angle {ang2_name} + \\angle {ang3_name} + \\angle {ang4_name}$ चे माप किती?<br>"

        sol_en_steps = (
            f"$1)$ Line ${t1}{t2} \\parallel$ line ${b1}{b2}$ and line ${v1}{v2}$ is the transversal.<br>\n"
            f"$2)$ Given $\\angle {given_angle_name} = {given_deg}^\\circ$.<br>\n"
            f"$3)$ $\\angle {ang1_name} = \\angle {given_angle_name} = {given_deg}^\\circ$ (these are alternate exterior angles).<br>\n"
            f"$4)$ $\\angle {ang2_name} = \\angle {given_angle_name} = {given_deg}^\\circ$ (these are vertically opposite angles).<br>\n"
            f"$5)$ $\\angle {ang3_name}$ and $\\angle {ang1_name}$ form a linear pair of angles on line ${t1}{t2}$.<br>\n"
            f"$\\therefore \\angle {ang3_name} + \\angle {ang1_name} = 180^\\circ$<br>\n"
            f"$\\therefore \\angle {ang3_name} + {given_deg}^\\circ = 180^\\circ . . . . $ by putting the value of $\\angle {ang1_name}$ from $(3)$.<br>\n"
            f"$\\therefore \\angle {ang3_name} = 180^\\circ - {given_deg}^\\circ = {supp_deg}^\\circ . . . . $ by putting the given value of $\\angle {given_angle_name}$.<br>\n"
            f"$6)$ $\\angle {ang4_name} = \\angle {given_angle_name} = {given_deg}^\\circ$ (these are corresponding angles).<br>\n"
            f"$7)$ Calculating the required sum of the four angles from $3, 4, 5$ and $6$ above:<br>\n"
            f"$\\angle {ang1_name} + \\angle {ang2_name} + \\angle {ang3_name} + \\angle {ang4_name} = {given_deg}^\\circ + {given_deg}^\\circ + {supp_deg}^\\circ + {given_deg}^\\circ = {ans_val}^\\circ$.<br>\n"
        )
        sol_mr_steps = (
            f"$1)$ रेषा ${t1}{t2} \\parallel$ रेषा ${b1}{b2}$ असून रेषा ${v1}{v2}$ ही त्यांची छेदिका आहे.<br>\n"
            f"$2)$ दिलेले आहे: $\\angle {given_angle_name} = {given_deg}^\\circ$.<br>\n"
            f"$3)$ $\\angle {ang1_name} = \\angle {given_angle_name} = {given_deg}^\\circ$ (बाह्य व्युत्क्रम कोन).<br>\n"
            f"$4)$ $\\angle {ang2_name} = \\angle {given_angle_name} = {given_deg}^\\circ$ (परस्परांचे विरुद्ध कोन).<br>\n"
            f"$5)$ $\\angle {ang3_name}$ आणि $\\angle {ang1_name}$ हे रेषा ${t1}{t2}$ वरील रेषीय जोडीतील कोन आहेत.<br>\n"
            f"$\\therefore \\angle {ang3_name} + \\angle {ang1_name} = 180^\\circ$<br>\n"
            f"$\\therefore \\angle {ang3_name} + {given_deg}^\\circ = 180^\\circ . . . . $ $(3)$ वरून $\\angle {ang1_name}$ ची किंमत ठेवून.<br>\n"
            f"$\\therefore \\angle {ang3_name} = 180^\\circ - {given_deg}^\\circ = {supp_deg}^\\circ . . . . $ $\\angle {given_angle_name}$ ची दिलेली किंमत ठेवून.<br>\n"
            f"$6)$ $\\angle {ang4_name} = \\angle {given_angle_name} = {given_deg}^\\circ$ (संगत कोन).<br>\n"
            f"$7)$ विचारलेल्या चार कोनांची बेरीज करू $3, 4, 5$ आणि $6$ वरून:<br>\n"
            f"$\\angle {ang1_name} + \\angle {ang2_name} + \\angle {ang3_name} + \\angle {ang4_name} = {given_deg}^\\circ + {given_deg}^\\circ + {supp_deg}^\\circ + {given_deg}^\\circ = {ans_val}^\\circ$.<br>\n"
        )

    else:
        ang1_name = f"{t2}{o_pt}{v1}"
        ang2_name = f"{t1}{o_pt}{n_pt}"
        ang3_name = f"{o_pt}{n_pt}{b2}"
        ang4_name = f"{b1}{n_pt}{v2}"
        ans_val = 4 * supp_deg
        q_arcs = [
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope + 180, "label": f"{given_deg}°", "dashed": False},
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope, "label": "●", "dashed": True},
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": "●", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope, "label": "●", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": "●", "dashed": True},
        ]
        sol_arcs = [
            {"vertex": "O", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"{supp_deg}°", "dashed": True},
            {"vertex": "O", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": f"{supp_deg}°", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope, "label": f"{supp_deg}°", "dashed": True},
            {"vertex": "N", "deg1": tilt_deg + 180, "deg2": transversal_slope + 180, "label": f"{supp_deg}°", "dashed": True},
        ]
        q_en = f"Refer the figure given below with two parallel lines and their transversal.<br>If $\\angle {given_angle_name} = {given_deg}^\\circ$, what will be the measure of $\\angle {ang1_name} + \\angle {ang2_name} + \\angle {ang3_name} + \\angle {ang4_name}$?<br>"
        q_mr = f"सोबतच्या आकृतीमध्ये दोन समांतर रेषा आणि त्यांची छेदिका दाखविली आहे.<br>जर $\\angle {given_angle_name} = {given_deg}^\\circ$ असेल, तर $\\angle {ang1_name} + \\angle {ang2_name} + \\angle {ang3_name} + \\angle {ang4_name}$ चे माप किती?<br>"

        sol_en_steps = (
            f"$1)$ Line ${t1}{t2} \\parallel$ line ${b1}{b2}$ and line ${v1}{v2}$ is the transversal.<br>\n"
            f"$2)$ Given $\\angle {given_angle_name} = {given_deg}^\\circ$.<br>\n"
            f"$3)$ $\\angle {ang3_name}$ and $\\angle {given_angle_name}$ form a linear pair of angles on line ${b1}{b2}$.<br>\n"
            f"$\\therefore \\angle {ang3_name} + \\angle {given_angle_name} = 180^\\circ$<br>\n"
            f"$\\therefore \\angle {ang3_name} + {given_deg}^\\circ = 180^\\circ . . . . $ by putting the given value of $\\angle {given_angle_name}$.<br>\n"
            f"$\\therefore \\angle {ang3_name} = 180^\\circ - {given_deg}^\\circ = {supp_deg}^\\circ$.<br>\n"
            f"$4)$ $\\angle {ang4_name}$ and $\\angle {given_angle_name}$ form a linear pair of angles on line ${v1}{v2}$.<br>\n"
            f"$\\therefore \\angle {ang4_name} + \\angle {given_angle_name} = 180^\\circ$<br>\n"
            f"$\\therefore \\angle {ang4_name} + {given_deg}^\\circ = 180^\\circ . . . . $ by putting the given value of $\\angle {given_angle_name}$.<br>\n"
            f"$\\therefore \\angle {ang4_name} = 180^\\circ - {given_deg}^\\circ = {supp_deg}^\\circ$.<br>\n"
            f"$5)$ $\\angle {ang1_name} = \\angle {ang3_name} = {supp_deg}^\\circ$ (these are corresponding angles).<br>\n"
            f"$6)$ $\\angle {ang2_name} = \\angle {ang4_name} = {supp_deg}^\\circ$ (these are corresponding angles).<br>\n"
            f"$7)$ Calculating the required sum of the four angles from $3, 4, 5$ and $6$ above:<br>\n"
            f"$\\angle {ang1_name} + \\angle {ang2_name} + \\angle {ang3_name} + \\angle {ang4_name} = {supp_deg}^\\circ + {supp_deg}^\\circ + {supp_deg}^\\circ + {supp_deg}^\\circ = {ans_val}^\\circ$.<br>\n"
        )
        sol_mr_steps = (
            f"$1)$ रेषा ${t1}{t2} \\parallel$ रेषा ${b1}{b2}$ असून रेषा ${v1}{v2}$ ही त्यांची छेदिका आहे.<br>\n"
            f"$2)$ दिलेले आहे: $\\angle {given_angle_name} = {given_deg}^\\circ$.<br>\n"
            f"$3)$ $\\angle {ang3_name}$ आणि $\\angle {given_angle_name}$ हे रेषा ${b1}{b2}$ वरील रेषीय जोडीतील कोन आहेत.<br>\n"
            f"$\\therefore \\angle {ang3_name} + \\angle {given_angle_name} = 180^\\circ$<br>\n"
            f"$\\therefore \\angle {ang3_name} + {given_deg}^\\circ = 180^\\circ . . . . $ $\\angle {given_angle_name}$ ची दिलेली किंमत ठेवून.<br>\n"
            f"$\\therefore \\angle {ang3_name} = 180^\\circ - {given_deg}^\\circ = {supp_deg}^\\circ$.<br>\n"
            f"$4)$ $\\angle {ang4_name}$ आणि $\\angle {given_angle_name}$ हे छेदिका रेषा ${v1}{v2}$ वरील रेषीय जोडीतील कोन आहेत.<br>\n"
            f"$\\therefore \\angle {ang4_name} + \\angle {given_angle_name} = 180^\\circ$<br>\n"
            f"$\\therefore \\angle {ang4_name} + {given_deg}^\\circ = 180^\\circ . . . . $ $\\angle {given_angle_name}$ ची दिलेली किंमत ठेवून.<br>\n"
            f"$\\therefore \\angle {ang4_name} = 180^\\circ - {given_deg}^\\circ = {supp_deg}^\\circ$.<br>\n"
            f"$5)$ $\\angle {ang1_name} = \\angle {ang3_name} = {supp_deg}^\\circ$ (संगत कोन).<br>\n"
            f"$6)$ $\\angle {ang2_name} = \\angle {ang4_name} = {supp_deg}^\\circ$ (संगत कोन).<br>\n"
            f"$7)$ विचारलेल्या चार कोनांची बेरीज करू $3, 4, 5$ आणि $6$ वरून:<br>\n"
            f"$\\angle {ang1_name} + \\angle {ang2_name} + \\angle {ang3_name} + \\angle {ang4_name} = {supp_deg}^\\circ + {supp_deg}^\\circ + {supp_deg}^\\circ + {supp_deg}^\\circ = {ans_val}^\\circ$.<br>\n"
        )

    # Generate SVGs
    q_svg = generate_parallel_transversal_svg(
        t1, t2, b1, b2, v1, v2, o_pt, n_pt, transversal_slope, tilt_deg, arcs=q_arcs
    )
    sol_svg_given_arc = {"vertex": "N", "deg1": tilt_deg, "deg2": transversal_slope + 180, "label": f"{given_deg}°", "show_arc": True}
    sol_svg = generate_parallel_transversal_svg(
        t1, t2, b1, b2, v1, v2, o_pt, n_pt, transversal_slope, tilt_deg, arcs=[sol_svg_given_arc] + sol_arcs
    )

    full_question = f"{q_en}#{q_mr}{q_svg}"
    correct_ans = f"${ans_val}^\\circ$.<br>"

    # Misconception-based wrong answers logic from Assign 12
    comp_val = abs(90 - given_deg)
    if ans_val == 180 + 2 * given_deg:
        distractor_candidates = [
            180,
            360,
            540 - 2 * given_deg,
            2 * supp_deg,
            180 + given_deg,
        ]
    elif ans_val == 4 * supp_deg:
        distractor_candidates = [
            360,
            180,
            540 - 2 * given_deg,
            180 + 2 * given_deg,
            360 + given_deg,
        ]
    else:  # ans_val == 540 - 2 * given_deg
        distractor_candidates = [
            360,
            180,
            180 + 2 * given_deg,
            2 * supp_deg,
            360 - given_deg,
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

    rng = random.Random(i * 1007 + 43)
    if i == 1:
        wa1, wa2, wa3 = f"$360^\\circ$.<br>", f"$180^\\circ$.<br>", f"${180 + 2 * given_deg}^\\circ$.<br>"
    else:
        chosen_wa = rng.sample(filtered_d, 3)
        wa1, wa2, wa3 = chosen_wa[0], chosen_wa[1], chosen_wa[2]

    sol_en = (
        f"Ans : ${ans_val}^\\circ$.<br>\n"
        f"In the given figure, line ${t1}{t2}$ is parallel to line ${b1}{b2}$, and line ${v1}{v2}$ is their transversal intersecting line ${t1}{t2}$ at point ${o_pt}$ and line ${b1}{b2}$ at point ${n_pt}$.<br>\n"
        f"{sol_svg}"
        f"From the given information,<br>\n"
        f"$\\angle {given_angle_name} = {given_deg}^\\circ$.<br>\n"
        f"{sol_en_steps}"
        f"Therefore, ${ans_val}^\\circ$ is the answer.<br>\n"
        f"<span style='color: blue;'>Note : There are many other ways to find this answer by using the properties of angles created due to transversal of two parallel lines. You can explore them yourself.<br></span>\n"
    )
    
    sol_mr = (
        f"उत्तर : ${ans_val}^\\circ$.<br>\n"
        f"दिलेल्या आकृतीमध्ये, रेषा ${t1}{t2}$ आणि रेषा ${b1}{b2}$ या समांतर रेषा असून रेषा ${v1}{v2}$ ही त्यांची छेदिका आहे, जी रेषा ${t1}{t2}$ ला बिंदू ${o_pt}$ मध्ये आणि रेषा ${b1}{b2}$ ला बिंदू ${n_pt}$ मध्ये छेदते.<br>\n"
        f"{sol_svg}"
        f"दिलेल्या माहितीनुसार,<br>\n"
        f"$\\angle {given_angle_name} = {given_deg}^\\circ$.<br>\n"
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
            if c_idx == 3:
                ws_q.write_string(r_idx, c_idx, str(val), fmt_topic)
            elif isinstance(val, bool):
                ws_q.write_string(r_idx, c_idx, str(val), fmt_general)
            elif isinstance(val, (int, float)):
                ws_q.write_number(r_idx, c_idx, val, fmt_general)
            else:
                ws_q.write_string(r_idx, c_idx, str(val), fmt_general)

    # Marker row at Excel row 52 (zero-based index 51)
    marker_row = ['****', None, None, '****'] + [None] * (len(COLUMNS) - 4)
    for c_idx, val in enumerate(marker_row):
        if val is None:
            continue
        ws_q.write_string(51, c_idx, val, fmt_general)

    # Questions is the active tab
    ws_q.activate()
    wb.close()
    print(f"Successfully generated workbook at: {output_path}")

if __name__ == "__main__":
    build_excel()
