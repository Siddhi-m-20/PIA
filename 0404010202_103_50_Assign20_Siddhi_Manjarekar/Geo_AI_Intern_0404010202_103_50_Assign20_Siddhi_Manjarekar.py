import math
import random
from pathlib import Path
import xlsxwriter

CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "0404010202",
    "variation_number": "103",
    "assign_no": 20,
    "your_name": "Siddhi_Manjarekar",
    "total_questions": 50,
    "time_in_seconds": 90,
    "difficulty": 1,
}

MASTER_SEED = 20260817

COLUMNS = [
    "Sr. No", "Question Type", "Answer Type", "Topic Number",
    "Question (Text Only)", "Correct Answer 1", "Correct Answer 2",
    "Correct Answer 3", "Correct Answer 4", "Wrong Answer 1",
    "Wrong Answer 2", "Wrong Answer 3", "Time in seconds",
    "Difficulty Level", "Question (Image/ Audio/ Video)",
    "Contributor's Registered mailId", "Solution (Text Only)",
    "Solution (Image/ Audio/ Video)", "Variation Number",
]

SVG_W = 300
SVG_H = 300
TARGET_MAX_SIDE = 220.0

SCALENE_BANK = [
    (5, 7, 9), (4, 6, 8), (5, 8, 10), (6, 7, 11), (3, 4, 6),
    (7, 9, 12), (5, 6, 8), (4, 7, 10), (8, 11, 14), (6, 10, 13),
]

ISOSCELES_BANK = [
    (5, 7, 5), (8, 8, 6), (6, 4, 6), (5, 9, 9), (7, 10, 7), (4, 4, 3),
]

EQUILATERAL_BANK = [
    (4, 4, 4), (5, 5, 5), (6, 6, 6), (7, 7, 7), (8, 8, 8), (9, 9, 9),
]

ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"

def is_valid_triangle(a, b, c):
    return a + b > c and a + c > b and b + c > a

def generate_unique_triangle_labels(used_signatures):
    while True:
        letters = random.sample(ALPHABET, 12)
        random.shuffle(letters)
        chosen_labels = [letters[0:3], letters[3:6], letters[6:9], letters[9:12]]
        signature = tuple("".join(group) for group in chosen_labels)
        if signature not in used_signatures:
            used_signatures.add(signature)
            return chosen_labels

def build_normalized_triangle(s12, s23, s13, target_max_side=TARGET_MAX_SIDE):
    max_s = max(s12, s23, s13)
    sc = target_max_side / max_s
    n12, n23, n13 = s12 * sc, s23 * sc, s13 * sc
    cos_a = (n12 ** 2 + n13 ** 2 - n23 ** 2) / (2 * n12 * n13)
    cos_a = max(-1.0, min(1.0, cos_a))
    angle_a = math.acos(cos_a)
    return [(0.0, 0.0), (float(n12), 0.0), (n13 * math.cos(angle_a), n13 * math.sin(angle_a))]

def transform_to_canvas(vertices, rot_deg, cw=SVG_W, ch=SVG_H, scale=1.0):
    """Rotate, scale and center a triangle on the SVG canvas.

    The scale is applied after rotation so the final bounding box is controlled
    directly. Annotation fitting is handled by the caller.
    """
    gx = sum(v[0] for v in vertices) / 3.0
    gy = sum(v[1] for v in vertices) / 3.0
    centered = [(v[0] - gx, v[1] - gy) for v in vertices]

    rad = math.radians(rot_deg)
    cos_r, sin_r = math.cos(rad), math.sin(rad)
    rotated = [
        ((x * cos_r - y * sin_r) * scale,
         (x * sin_r + y * cos_r) * scale)
        for x, y in centered
    ]

    min_x = min(x for x, _ in rotated)
    max_x = max(x for x, _ in rotated)
    min_y = min(y for _, y in rotated)
    max_y = max(y for _, y in rotated)
    bbox_cx = (min_x + max_x) / 2.0
    bbox_cy = (min_y + max_y) / 2.0

    cx, cy = cw / 2.0, ch / 2.0
    return [
        (round(cx + (x - bbox_cx), 1),
         round(cy - (y - bbox_cy), 1))
        for x, y in rotated
    ]

def clamp_label(lx, ly, cw=SVG_W, ch=SVG_H, margin=14):
    return (round(max(margin, min(cw - margin, lx)), 1), round(max(margin, min(ch - margin, ly)), 1))

def _get_exterior_label_pos(vx, vy, adj1_x, adj1_y, adj2_x, adj2_y, offset=22.0, cw=SVG_W, ch=SVG_H):
    d1x, d1y = adj1_x - vx, adj1_y - vy
    m1 = math.hypot(d1x, d1y)
    u1x, u1y = (d1x / m1, d1y / m1) if m1 > 0 else (0.0, -1.0)
    d2x, d2y = adj2_x - vx, adj2_y - vy
    m2 = math.hypot(d2x, d2y)
    u2x, u2y = (d2x / m2, d2y / m2) if m2 > 0 else (0.0, 1.0)
    bx, by = u1x + u2x, u1y + u2y
    mb = math.hypot(bx, by)
    if mb == 0:
        ext_x, ext_y = -u1y, u1x
    else:
        ext_x, ext_y = -bx / mb, -by / mb
    lx = vx + ext_x * offset
    ly = vy + ext_y * offset
    return clamp_label(lx, ly, cw, ch, margin=14)

HALO = " paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'"

def _get_side_measurement_svg(p1, p2, opposite, measurement):
    mx = (p1[0] + p2[0]) / 2.0
    my = (p1[1] + p2[1]) / 2.0
    dx = p2[0] - p1[0]
    dy = p2[1] - p1[1]
    length = math.hypot(dx, dy)
    if length == 0:
        return ""
    nx, ny = -dy / length, dx / length
    to_opposite_x = opposite[0] - mx
    to_opposite_y = opposite[1] - my
    if nx * to_opposite_x + ny * to_opposite_y > 0:
        nx, ny = -nx, -ny
    offset = 17.0
    lx = mx + nx * offset
    ly = my + ny * offset
    angle = math.degrees(math.atan2(dy, dx))
    if angle > 90 or angle < -90:
        angle += 180
    return (
        f"<text x='{round(lx, 1)}' y='{round(ly, 1)}' font-size='13' "
        f"font-family='Arial, sans-serif' font-weight='normal' fill='black' "
        f"text-anchor='middle' dominant-baseline='central'{HALO} "
        f"transform='rotate({round(angle, 1)} {round(lx, 1)} {round(ly, 1)})'>"
        f"{measurement} cm / {measurement} सेमी</text>"
    )

def _annotation_bounds(pts, labels, measurements):
    """Return approximate x/y bounds of all labels and side measurements."""
    p0, p1, p2 = pts
    label_pts = [
        _get_exterior_label_pos(p0[0], p0[1], p1[0], p1[1], p2[0], p2[1], offset=22.0, cw=SVG_W, ch=SVG_H),
        _get_exterior_label_pos(p1[0], p1[1], p0[0], p0[1], p2[0], p2[1], offset=22.0, cw=SVG_W, ch=SVG_H),
        _get_exterior_label_pos(p2[0], p2[1], p0[0], p0[1], p1[0], p1[1], offset=22.0, cw=SVG_W, ch=SVG_H),
    ]

    boxes = []
    for (lx, ly), lab in zip(label_pts, labels):
        half_w = max(7.0, len(lab) * 5.0)
        boxes.append((lx - half_w, ly - 9.0, lx + half_w, ly + 9.0))

    sides = [(pts[0], pts[1], pts[2]), (pts[1], pts[2], pts[0]), (pts[0], pts[2], pts[1])]
    for (p1, p2, opposite), measurement in zip(sides, measurements):
        mx = (p1[0] + p2[0]) / 2.0
        my = (p1[1] + p2[1]) / 2.0
        dx = p2[0] - p1[0]
        dy = p2[1] - p1[1]
        length = math.hypot(dx, dy)
        if length == 0:
            continue
        nx, ny = -dy / length, dx / length
        to_opposite_x = opposite[0] - mx
        to_opposite_y = opposite[1] - my
        if nx * to_opposite_x + ny * to_opposite_y > 0:
            nx, ny = -nx, -ny
        lx = mx + nx * 21.0
        ly = my + ny * 21.0
        angle = math.degrees(math.atan2(dy, dx))
        if angle > 90 or angle < -90:
            angle += 180
        half_w = max(20.0, len(f"{measurement} cm / {measurement} सेमी") * 3.5)
        half_h = 8.0
        ca = abs(math.cos(math.radians(angle)))
        sa = abs(math.sin(math.radians(angle)))
        half_x = half_w * ca + half_h * sa
        half_y = half_w * sa + half_h * ca
        boxes.append((lx - half_x, ly - half_y, lx + half_x, ly + half_y))

    # Include the triangle itself.
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    boxes.append((min(xs), min(ys), max(xs), max(ys)))

    return (min(b[0] for b in boxes), min(b[1] for b in boxes),
            max(b[2] for b in boxes), max(b[3] for b in boxes))


def _fit_triangle_to_canvas(vertices, rot_deg, labels, measurements):
    """Use the largest possible triangle scale while keeping all annotations inside."""
    lo, hi = 0.55, 1.0
    best = None
    safe_margin = 8.0

    for _ in range(28):
        mid = (lo + hi) / 2.0
        pts = transform_to_canvas(vertices, rot_deg, SVG_W, SVG_H, scale=mid)
        min_x, min_y, max_x, max_y = _annotation_bounds(pts, labels, measurements)
        fits = (min_x >= safe_margin and min_y >= safe_margin and
                max_x <= SVG_W - safe_margin and max_y <= SVG_H - safe_margin)
        if fits:
            best = pts
            lo = mid
        else:
            hi = mid

    if best is None:
        best = transform_to_canvas(vertices, rot_deg, SVG_W, SVG_H, scale=lo)
    return best


def generate_triangle_svg(labels, s12, s23, s13, rot_deg):
    measurements = (s12, s23, s13)
    base_vertices = build_normalized_triangle(s12, s23, s13, target_max_side=255.0)
    pts = _fit_triangle_to_canvas(base_vertices, rot_deg, labels, measurements)

    min_x, min_y, max_x, max_y = _annotation_bounds(pts, labels, measurements)
    x0 = min(0.0, min_x - 14.0)
    y0 = min(0.0, min_y - 14.0)
    x1 = max(float(SVG_W), max_x + 14.0)
    y1 = max(float(SVG_H), max_y + 14.0)
    side = max(x1 - x0, y1 - y0, float(SVG_W))
    mx, my = (x0 + x1) / 2.0, (y0 + y1) / 2.0
    view_box = f"{mx - side / 2.0:.0f} {my - side / 2.0:.0f} {side:.0f} {side:.0f}"

    poly = ' '.join(f'{p[0]},{p[1]}' for p in pts)
    svg = f"<svg width='{SVG_W}' height='{SVG_H}' viewBox='{view_box}' xmlns='http://www.w3.org/2000/svg'>"
    svg += f"<polygon points='{poly}' fill='none' stroke='black' stroke-width='1.2'/>"
    for p in pts:
        svg += f"<circle cx='{p[0]}' cy='{p[1]}' r='1.8' fill='black'/>"

    p0, p1, p2 = pts[0], pts[1], pts[2]
    l0 = _get_exterior_label_pos(p0[0], p0[1], p1[0], p1[1], p2[0], p2[1], offset=22.0, cw=SVG_W, ch=SVG_H)
    l1 = _get_exterior_label_pos(p1[0], p1[1], p0[0], p0[1], p2[0], p2[1], offset=22.0, cw=SVG_W, ch=SVG_H)
    l2 = _get_exterior_label_pos(p2[0], p2[1], p0[0], p0[1], p1[0], p1[1], offset=22.0, cw=SVG_W, ch=SVG_H)

    for (lx, ly), lab in zip([l0, l1, l2], labels):
        svg += f"<text x='{lx}' y='{ly}' font-size='16' font-family='Arial, sans-serif' font-weight='normal' fill='black' text-anchor='middle' dominant-baseline='central'{HALO}>{lab}</text>"

    svg += _get_side_measurement_svg(pts[0], pts[1], pts[2], s12)
    svg += _get_side_measurement_svg(pts[1], pts[2], pts[0], s23)
    svg += _get_side_measurement_svg(pts[0], pts[2], pts[1], s13)
    svg += "</svg><br>"
    return svg

def _make_solution(scl_labels, scl_meas):
    tri = ''.join(scl_labels)
    side_a = f"{scl_labels[0]}{scl_labels[1]}"
    side_b = f"{scl_labels[1]}{scl_labels[2]}"
    side_c = f"{scl_labels[0]}{scl_labels[2]}"
    m_a, m_b, m_c = scl_meas
    sol_en = (
        f"Ans: $\\triangle {tri}$.<br>\n"
        f"$1)$ A triangle in which all three sides are of different lengths (none of the sides are equal) is called a scalene triangle.<br>\n"
        f"$2)$ Observe the side measurements given on each triangle.<br>\n"
        f"$3)$ In $\\triangle {tri}$, side ${side_a}$ has a length of ${m_a}$ cm, side ${side_b}$ has a length of ${m_b}$ cm, and side ${side_c}$ has a length of ${m_c}$ cm.<br>\n"
        f"This means $l({side_a}) \\neq l({side_b}) \\neq l({side_c})$.<br>\n"
        f"$4)$ In the remaining triangles, at least two sides are equal in length.<br>\n"
        f"Hence, $\\triangle {tri}$ is the answer.<br>\n"
    )
    sol_mr = (
        f"उत्तर: $\\triangle {tri}$.<br>\n"
        f"$1)$ ज्या त्रिकोणाच्या कोणत्याही दोन बाजू समान लांबीच्या नसतात, त्या त्रिकोणास विषमभुज त्रिकोण म्हणतात.<br>\n"
        f"$2)$ दिलेल्या त्रिकोणांमधील बाजूंच्या मोजमापांचे निरीक्षण करा.<br>\n"
        f"$3)$ $\\triangle {tri}$ मध्ये बाजू ${side_a}$ ची लांबी ${m_a}$ सेमी, बाजू ${side_b}$ ची लांबी ${m_b}$ सेमी आणि बाजू ${side_c}$ ची लांबी ${m_c}$ सेमी आहे.<br>\n"
        f"म्हणजेच $l({side_a}) \\neq l({side_b}) \\neq l({side_c})$.<br>\n"
        f"$4)$ इतर सर्व त्रिकोणांमध्ये कमीत कमी दोन बाजू समान लांबीच्या आहेत.<br>\n"
        f"म्हणून, $\\triangle {tri}$ हे उत्तर.<br>\n"
    )
    return f"{sol_en}#\n{sol_mr}"

def generate_dataset_rows():
    rows = []
    scl_indices = []
    while len(scl_indices) < 50:
        batch = list(range(len(SCALENE_BANK)))
        random.shuffle(batch)
        scl_indices.extend(batch)
    scl_indices = scl_indices[:50]
    used_sigs = set()
    used_label_signatures = set()
    for i in range(50):
        scl_idx = scl_indices[i]
        scl_meas = SCALENE_BANK[scl_idx]
        equi_meas = random.choice(EQUILATERAL_BANK)
        iso_indices = random.sample(range(len(ISOSCELES_BANK)), 2)
        iso_meas_list = [ISOSCELES_BANK[j] for j in iso_indices]
        chosen_labels = generate_unique_triangle_labels(used_label_signatures)
        scl_labels = chosen_labels[0]
        ns_labels = chosen_labels[1:]
        rots = []
        while len(rots) < 4:
            candidate = random.uniform(0, 360)
            if all(min(abs(candidate - r), 360 - abs(candidate - r)) >= 45 for r in rots):
                rots.append(candidate)
        sig = (scl_idx, tuple(sorted(iso_indices)), tuple(tuple(l) for l in chosen_labels))
        attempt = 0
        while sig in used_sigs and attempt < 100:
            equi_meas = random.choice(EQUILATERAL_BANK)
            iso_indices = random.sample(range(len(ISOSCELES_BANK)), 2)
            iso_meas_list = [ISOSCELES_BANK[j] for j in iso_indices]
            chosen_labels = generate_unique_triangle_labels(used_label_signatures)
            scl_labels = chosen_labels[0]
            ns_labels = chosen_labels[1:]
            sig = (scl_idx, tuple(sorted(iso_indices)), tuple(tuple(l) for l in chosen_labels))
            attempt += 1
        used_sigs.add(sig)
        scl_svg = generate_triangle_svg(scl_labels, *scl_meas, rots[0])
        equi_svg = generate_triangle_svg(ns_labels[0], *equi_meas, rots[1])
        iso_svgs = [generate_triangle_svg(ns_labels[j + 1], *iso_meas_list[j], rots[j + 2]) for j in range(2)]
        scl_name = "".join(scl_labels)
        equi_name = "".join(ns_labels[0])
        iso_names = ["".join(nl) for nl in ns_labels[1:]]
        q_text = (
            "From the given triangles, identify the triangle "
            "in which no two sides are equal in length.<br>#\n"
            "खाली दिलेल्या त्रिकोणांपैकी ज्या त्रिकोणाच्या कोणत्याही दोन बाजूंची लांबी समान नाही, तो त्रिकोण ओळखा.<br>\n"
        )
        display_items = [
            (scl_name, scl_svg, True),
            (equi_name, equi_svg, False),
            (iso_names[0], iso_svgs[0], False),
            (iso_names[1], iso_svgs[1], False),
        ]
        random.shuffle(display_items)
        correct = ""
        wrongs = ["", "", ""]
        for name, svg, is_correct in display_items:
            option_text = f"$\\triangle {name}$<br>{svg}"
            if is_correct:
                correct = option_text
            else:
                for w in range(3):
                    if wrongs[w] == "":
                        wrongs[w] = option_text
                        break
        wrong1, wrong2, wrong3 = wrongs
        wrong3 += "<br>"
        solution = _make_solution(scl_labels, scl_meas)
        row = [
            i + 1,
            "Text",
            1,
            CONFIG["topic_number"],
            q_text,
            correct,
            None,
            None,
            None,
            wrong1,
            wrong2,
            wrong3,
            CONFIG["time_in_seconds"],
            CONFIG["difficulty"],
            None,
            CONFIG["contributor_email"],
            solution,
            None,
            int(CONFIG["variation_number"]),
        ]
        rows.append(row)
    return rows

def build_excel():
    out_dir = Path(__file__).parent
    out_name = f"Geo_AI_Intern_{CONFIG['topic_number']}_{CONFIG['variation_number']}_50_Assign{CONFIG['assign_no']}_{CONFIG['your_name']}.xlsx"
    out_path = out_dir / out_name

    wb = xlsxwriter.Workbook(str(out_path))
    ws_inst = wb.add_worksheet("Instruction")
    ws_q = wb.add_worksheet("Questions")

    fmt_header = wb.add_format({
        "bold": True, "font_name": "Calibri", "font_size": 11,
        "align": "left", "valign": "top", "text_wrap": False,
    })
    fmt_wrap = wb.add_format({
        "font_name": "Calibri", "font_size": 11,
        "align": "left", "valign": "top", "text_wrap": True,
    })
    fmt_nowrap = wb.add_format({
        "font_name": "Calibri", "font_size": 11,
        "align": "left", "valign": "top", "text_wrap": False,
    })
    fmt_topic = wb.add_format({
        "num_format": 49, "font_name": "Calibri", "font_size": 11,
        "align": "left", "valign": "top", "text_wrap": False,
    })

    for c_idx, col_name in enumerate(COLUMNS):
        ws_q.write_string(0, c_idx, col_name, fmt_header)

    ws_q.freeze_panes(1, 0)
    ws_q.set_column(3, 3, 13, fmt_topic)

    col_widths = {
        0: 3, 1: 3, 2: 3, 4: 60, 5: 15, 6: 2, 7: 2, 8: 2,
        9: 15, 10: 15, 11: 15, 12: 5, 13: 3, 14: 3, 15: 5, 16: 75, 17: 3, 18: 10,
    }
    for col_idx, width in col_widths.items():
        ws_q.set_column(col_idx, col_idx, width)

    wrap_cols = {4, 5, 9, 10, 11, 16}

    rows = generate_dataset_rows()
    for r_idx, row in enumerate(rows, start=1):
        for c_idx, val in enumerate(row):
            if val is None:
                continue
            cell_fmt = fmt_wrap if c_idx in wrap_cols else fmt_nowrap
            if c_idx == 3:
                ws_q.write_string(r_idx, c_idx, str(val), fmt_topic)
            elif isinstance(val, (int, float)) and not isinstance(val, bool):
                ws_q.write_number(r_idx, c_idx, val, cell_fmt)
            else:
                ws_q.write_string(r_idx, c_idx, str(val), cell_fmt)

    marker_row = ["****", None, None, "****"] + [None] * 17
    for c_idx, val in enumerate(marker_row):
        if val is None:
            continue
        if c_idx == 3:
            ws_q.write_string(51, c_idx, str(val), fmt_topic)
        elif isinstance(val, (int, float)) and not isinstance(val, bool):
            ws_q.write_number(51, c_idx, val, fmt_nowrap)
        else:
            ws_q.write_string(51, c_idx, str(val), fmt_nowrap)

    ws_q.activate()
    wb.close()
    print(f"Successfully generated workbook at: {out_path}")

if __name__ == "__main__":
    build_excel()