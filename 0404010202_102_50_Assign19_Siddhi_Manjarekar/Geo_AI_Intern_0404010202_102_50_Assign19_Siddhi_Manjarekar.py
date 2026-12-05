import math
import random
import itertools
from pathlib import Path
import xlsxwriter


CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "0404010202",
    "variation_number": "102",
    "assign_no": 19,
    "your_name": "Siddhi_Manjarekar",
    "total_questions": 50,
    "time_in_seconds": 90,
    "difficulty": 1,
}

COLUMNS = [
    "Sr. No", "Question Type", "Answer Type", "Topic Number",
    "Question (Text Only)", "Correct Answer 1", "Correct Answer 2",
    "Correct Answer 3", "Correct Answer 4", "Wrong Answer 1",
    "Wrong Answer 2", "Wrong Answer 3", "Time in seconds",
    "Difficulty Level", "Question (Image/ Audio/ Video)",
    "Contributor's Registered mailId", "Solution (Text Only)",
    "Solution (Image/ Audio/ Video)", "Variation Number",
]


ISO_BANK = [
    (5, 7, 5),
    (8, 8, 6),
    (6, 4, 6),
    (5, 9, 9),
    (7, 10, 7),
    (4, 4, 3),
]

EQUILATERAL_BANK = [
    (4, 4, 4),
    (5, 5, 5),
    (6, 6, 6),
    (7, 7, 7),
    (8, 8, 8),
    (9, 9, 9),
]


SCALENE_BANK = [
    (5, 7, 9),
    (4, 6, 8),
    (5, 8, 10),
    (6, 7, 11),
    (3, 4, 6),
    (7, 9, 12),
    (5, 6, 8),
    (4, 7, 10),
    (8, 11, 14),
    (6, 10, 13),
]

ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"


def generate_unique_triangle_labels(used_signatures):
    while True:
        letters = random.sample(ALPHABET, 12)
        random.shuffle(letters)

        chosen_labels = [
            letters[0:3],
            letters[3:6],
            letters[6:9],
            letters[9:12],
        ]

        signature = tuple("".join(group) for group in chosen_labels)

        if signature not in used_signatures:
            used_signatures.add(signature)
            return chosen_labels


def build_normalized_triangle(s12, s23, s13, target_max_side=155.0):
    max_s = max(s12, s23, s13)
    sc = target_max_side / max_s
    n12, n23, n13 = s12 * sc, s23 * sc, s13 * sc

    cos_a = (n12 ** 2 + n13 ** 2 - n23 ** 2) / (2 * n12 * n13)
    cos_a = max(-1.0, min(1.0, cos_a))
    angle_a = math.acos(cos_a)
    return [
        (0.0, 0.0),
        (float(n12), 0.0),
        (n13 * math.cos(angle_a), n13 * math.sin(angle_a)),
    ]


def transform_to_canvas(vertices, rot_deg, cw=300, ch=200):
    gx = sum(v[0] for v in vertices) / 3.0
    gy = sum(v[1] for v in vertices) / 3.0
    centered = [(v[0] - gx, v[1] - gy) for v in vertices]

    rad = math.radians(rot_deg)
    cos_r, sin_r = math.cos(rad), math.sin(rad)
    rotated = [
        (x * cos_r - y * sin_r, x * sin_r + y * cos_r)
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
        (round(cx + (x - bbox_cx), 1), round(cy - (y - bbox_cy), 1))
        for x, y in rotated
    ]


def clamp_label(lx, ly, cw=300, ch=200, margin=10):
    return (round(max(margin, min(cw - margin, lx)), 1),
            round(max(margin, min(ch - margin, ly)), 1))


HALO = " paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'"


def _get_exterior_label_pos(vx, vy, adj1_x, adj1_y, adj2_x, adj2_y, offset=25.0, cw=300, ch=200):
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

    lx = round(vx + ext_x * offset, 1)
    ly = round(vy + ext_y * offset, 1)
    return lx, ly


def _get_side_measurement_svg(p1, p2, opposite, measurement):
    mx = (p1[0] + p2[0]) / 2.0
    my = (p1[1] + p2[1]) / 2.0

    dx = p2[0] - p1[0]
    dy = p2[1] - p1[1]
    length = math.hypot(dx, dy)
    if length == 0:
        return "", None

    nx, ny = -dy / length, dx / length
    to_opposite_x = opposite[0] - mx
    to_opposite_y = opposite[1] - my

    if nx * to_opposite_x + ny * to_opposite_y > 0:
        nx, ny = -nx, -ny

    offset = 17.0
    lx = mx + nx * offset
    ly = my + ny * offset

    # Rotate the measurement so it follows the direction of the triangle side,
    # like a textbook diagram. Keep the text upright/readable rather than
    # allowing it to appear upside-down.
    angle = math.degrees(math.atan2(dy, dx))
    if angle > 90 or angle < -90:
        angle += 180

    txt = f"{measurement} cm / {measurement} सेमी"
    half_w = max(24.0, len(txt) * 3.6)
    half_h = 8.0
    ca = abs(math.cos(math.radians(angle)))
    sa = abs(math.sin(math.radians(angle)))
    hx = half_w * ca + half_h * sa
    hy = half_w * sa + half_h * ca
    bbox = (lx - hx, ly - hy, lx + hx, ly + hy)

    svg_piece = (
        f"<text x='{round(lx, 1)}' y='{round(ly, 1)}' font-size='13' "
        f"font-family='Arial, sans-serif' font-weight='normal' fill='black' "
        f"text-anchor='middle' dominant-baseline='central'{HALO} "
        f"transform='rotate({round(angle, 1)} {round(lx, 1)} {round(ly, 1)})'>"
        f"{txt}</text>"
    )
    return svg_piece, bbox


def generate_triangle_svg(labels, s12, s23, s13, rot_deg, is_isosceles=False):
    W, H = 300, 200

    pts = transform_to_canvas(build_normalized_triangle(s12, s23, s13, target_max_side=155.0), rot_deg, W, H)

    p0, p1, p2 = pts[0], pts[1], pts[2]
    l0 = _get_exterior_label_pos(p0[0], p0[1], p1[0], p1[1], p2[0], p2[1], offset=25.0, cw=W, ch=H)
    l1 = _get_exterior_label_pos(p1[0], p1[1], p0[0], p0[1], p2[0], p2[1], offset=25.0, cw=W, ch=H)
    l2 = _get_exterior_label_pos(p2[0], p2[1], p0[0], p0[1], p1[0], p1[1], offset=25.0, cw=W, ch=H)

    s_svg1, bb1 = _get_side_measurement_svg(pts[0], pts[1], pts[2], s12)
    s_svg2, bb2 = _get_side_measurement_svg(pts[1], pts[2], pts[0], s23)
    s_svg3, bb3 = _get_side_measurement_svg(pts[0], pts[2], pts[1], s13)

    # Padded viewBox preserving 300x200 aspect ratio so no labels or side measurements are clipped
    xs = [0.0, float(W)] + [p[0] for p in pts]
    ys = [0.0, float(H)] + [p[1] for p in pts]
    for lx, ly in (l0, l1, l2):
        xs.extend([lx - 18.0, lx + 18.0])
        ys.extend([ly - 18.0, ly + 18.0])
    for bb in (bb1, bb2, bb3):
        if bb:
            xs.extend([bb[0] - 10.0, bb[2] + 10.0])
            ys.extend([bb[1] - 10.0, bb[3] + 10.0])
    x0, x1 = min(xs), max(xs)
    y0, y1 = min(ys), max(ys)
    aspect = W / H
    if (x1 - x0) / (y1 - y0) < aspect:
        need = (y1 - y0) * aspect
        mid = (x0 + x1) / 2.0
        x0, x1 = mid - need / 2.0, mid + need / 2.0
    else:
        need = (x1 - x0) / aspect
        mid = (y0 + y1) / 2.0
        y0, y1 = mid - need / 2.0, mid + need / 2.0
    view_box = f"{x0:.0f} {y0:.0f} {x1 - x0:.0f} {y1 - y0:.0f}"

    poly = ' '.join(f'{p[0]},{p[1]}' for p in pts)
    svg = (f"<svg width='{W}' height='{H}' viewBox='{view_box}' "
           f"xmlns='http://www.w3.org/2000/svg'>")
    svg += (f"<polygon points='{poly}' fill='none' stroke='black' "
            f"stroke-width='1.2'/>")

    for p in pts:
        svg += f"<circle cx='{p[0]}' cy='{p[1]}' r='1.8' fill='black'/>"

    for (lx, ly), lab in zip([l0, l1, l2], labels):
        svg += (f"<text x='{lx}' y='{ly}' font-size='16' "
                f"font-family='Arial, sans-serif' font-weight='normal' fill='black' "
                f"text-anchor='middle' dominant-baseline='central'{HALO}>"
                f"{lab}</text>")

    svg += s_svg1 + s_svg2 + s_svg3
    svg += "</svg><br>"
    return svg


def _make_solution(iso_labels, iso_meas):
    tri = ''.join(iso_labels)
    s12, s23, s13 = iso_meas

    if s12 == s13:
        side_a = f"{iso_labels[0]}{iso_labels[1]}"
        side_b = f"{iso_labels[0]}{iso_labels[2]}"
        side_c = f"{iso_labels[1]}{iso_labels[2]}"
        equal_measurement = s12
    elif s12 == s23:
        side_a = f"{iso_labels[0]}{iso_labels[1]}"
        side_b = f"{iso_labels[1]}{iso_labels[2]}"
        side_c = f"{iso_labels[0]}{iso_labels[2]}"
        equal_measurement = s12
    else:
        side_a = f"{iso_labels[1]}{iso_labels[2]}"
        side_b = f"{iso_labels[0]}{iso_labels[2]}"
        side_c = f"{iso_labels[0]}{iso_labels[1]}"
        equal_measurement = s23

    sol_en = (
        f"Ans: $\\triangle {tri}$.<br>\n"
        f"$1)$ A triangle in which the lengths of only $2$ sides are equal is called an isosceles triangle.<br>\n"
        f"$2)$ Observe the side measurements given on each triangle.<br>\n"
        f"$3)$ In $\\triangle {tri}$, side ${side_a}$ and side ${side_b}$ both have a measurement of ${equal_measurement}$ cm, which means $l({side_a}) = l({side_b})$.<br>\n"
        f"$4)$ In remaining triangles, either all sides are equal in length or all sides are with different lengths.<br>\n"
        f"In either case, none of the remaining triangles has only $2$ equal sides.<br>\n"
        f"Hence, <span style='color: blue;'>$\\triangle {tri}$</span>  is the answer.<br>\n"
    )

    sol_mr = (
        f"उत्तर: $\\triangle {tri}$.<br>\n"
        f"$1)$ ज्या त्रिकोणाच्या फक्त $2$ बाजूंची लांबी समान असते, त्याला समद्विभुज त्रिकोण म्हणतात.<br>\n"
        f"$2)$ दिलेल्या प्रत्येक त्रिकोणाच्या बाजूंवर दिलेल्या मोजमापांचे निरीक्षण करा.<br>\n"
        f"$3)$ $\\triangle {tri}$ मध्ये बाजू ${side_a}$ आणि बाजू ${side_b}$ या दोन्हींचे मोजमाप ${equal_measurement}$ सेमी आहे, म्हणजेच $l({side_a}) = l({side_b})$.<br>\n"
        f"$4)$ इतर सर्व त्रिकोणांच्या तिन्ही बाजूंची मापे समान आहेत किंवा सर्व बाजूंच्या लांबीची मापे भिन्न आहेत.<br>\n"
        f"म्हणजेच, उरलेल्या त्रिकोणांपैकी फक्त $2$ बाजू समान असलेला एकही त्रिकोण नाही.<br>\n"
        f"म्हणून, <span style='color: blue;'>$\\triangle {tri}$</span> हे उत्तर.<br>\n"
    )

    return f"{sol_en}#\n{sol_mr}"


def generate_dataset_rows():
    rows = []

    iso_indices = []
    while len(iso_indices) < 50:
        batch = list(range(len(ISO_BANK)))
        random.shuffle(batch)
        iso_indices.extend(batch)
    iso_indices = iso_indices[:50]

    rot_bases = [(i * 360 / 50) for i in range(50)]
    random.shuffle(rot_bases)

    used_sigs = set()
    used_label_signatures = set()

    option_orders = list(itertools.permutations(range(4)))
    random.shuffle(option_orders)

    for i in range(50):
        iso_idx = iso_indices[i]
        iso_meas = ISO_BANK[iso_idx]

        equi_meas = random.choice(EQUILATERAL_BANK)

        scl_indices = random.sample(range(len(SCALENE_BANK)), 2)
        scl_meas_list = [SCALENE_BANK[j] for j in scl_indices]

        chosen_labels = generate_unique_triangle_labels(used_label_signatures)
        iso_labels = chosen_labels[0]
        scl_labels = chosen_labels[1:]

        rots = []
        while len(rots) < 4:
            candidate = random.uniform(0, 360)
            if all(
                min(abs(candidate - r), 360 - abs(candidate - r)) >= 45
                for r in rots
            ):
                rots.append(candidate)

        sig = (iso_idx,
               tuple(sorted(scl_indices)),
               tuple(tuple(l) for l in chosen_labels))
        attempt = 0
        while sig in used_sigs and attempt < 100:
            equi_meas = random.choice(EQUILATERAL_BANK)
            scl_indices = random.sample(range(len(SCALENE_BANK)), 2)
            scl_meas_list = [SCALENE_BANK[j] for j in scl_indices]
            chosen_labels = generate_unique_triangle_labels(used_label_signatures)
            iso_labels = chosen_labels[0]
            scl_labels = chosen_labels[1:]
            sig = (iso_idx,
                   tuple(sorted(scl_indices)),
                   tuple(tuple(l) for l in chosen_labels))
            attempt += 1
        used_sigs.add(sig)

        iso_s12, iso_s23, iso_s13 = iso_meas
        iso_svg = generate_triangle_svg(iso_labels, iso_s12, iso_s23, iso_s13, rots[0], is_isosceles=True)

        equi_s12, equi_s23, equi_s13 = equi_meas
        equi_svg = generate_triangle_svg(
            scl_labels[0], equi_s12, equi_s23, equi_s13, rots[1], is_isosceles=False
        )

        scl_svgs = []
        for j in range(2):
            s12, s23, s13 = scl_meas_list[j]
            scl_svgs.append(
                generate_triangle_svg(
                    scl_labels[j + 1], s12, s23, s13, rots[j + 2], is_isosceles=False
                )
            )

        iso_name = ''.join(iso_labels)
        equi_name = ''.join(scl_labels[0])
        scl_names = [''.join(sl) for sl in scl_labels[1:]]

        display_items = [
            (iso_name, iso_svg),
            (equi_name, equi_svg),
            (scl_names[0], scl_svgs[0]),
            (scl_names[1], scl_svgs[1]),
        ]

        order = option_orders[i % len(option_orders)]
        display_items = [display_items[k] for k in order]

        q_text = (
            "From the following given triangles, identify the triangle which has equal lengths for only $2$ sides.<br>#\n"
            "खाली दाखविलेल्या त्रिकोणांपैकी असा त्रिकोण ओळखा ज्याच्या फक्त $2$ बाजूंची लांबी समान आहे.<br>\n"
        )

        option_items = [
            (iso_name, iso_svg, True),
            (equi_name, equi_svg, False),
            (scl_names[0], scl_svgs[0], False),
            (scl_names[1], scl_svgs[1], False),
        ]

        option_items = [option_items[k] for k in order]

        correct = ""
        wrongs = ["", "", ""]

        for idx, (name, svg, is_correct) in enumerate(option_items):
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

        solution = _make_solution(iso_labels, iso_meas)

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
    out_name = (
        f"Geo_AI_Intern_{CONFIG['topic_number']}_{CONFIG['variation_number']}"
        f"_50_Assign{CONFIG['assign_no']}_{CONFIG['your_name']}.xlsx"
    )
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