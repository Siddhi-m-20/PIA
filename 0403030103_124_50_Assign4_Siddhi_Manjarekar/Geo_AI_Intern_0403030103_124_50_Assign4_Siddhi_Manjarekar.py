import math
import os
import random
from pathlib import Path
import xlsxwriter

CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "0403030103",
    "variation_number": 124,
    "assign_no": 4,
    "your_name": "Siddhi_Manjarekar",
    "total_questions": 50,
    "answer_type": 1,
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

LETTER_POOLS = [
    (("M", "N", "O", "P"), ("O", "V", "R"), ("S", "T", "U")),
    (("A", "B", "C", "D"), ("C", "F", "G"), ("H", "I", "J")),
    (("P", "Q", "R", "S"), ("R", "U", "V"), ("W", "X", "Y")),
    (("K", "L", "M", "N"), ("M", "P", "Q"), ("R", "S", "T")),
    (("D", "E", "F", "G"), ("F", "I", "J"), ("K", "L", "M")),
    (("X", "Y", "Z", "W"), ("Z", "C", "D"), ("E", "F", "G")),
    (("B", "C", "D", "E"), ("D", "G", "H"), ("J", "K", "L")),
    (("F", "G", "H", "I"), ("H", "K", "L"), ("M", "N", "O")),
    (("Q", "R", "S", "T"), ("S", "V", "W"), ("X", "Y", "Z")),
    (("C", "D", "E", "F"), ("E", "H", "I"), ("J", "K", "L")),
]

UNIQUE_ANGLES = [
    32, 34, 35, 36, 38, 40, 42, 44, 45, 46,
    48, 50, 52, 54, 55, 56, 58, 60, 62, 64,
    65, 66, 68, 70, 72, 74, 75, 76, 78, 80,
    82, 84, 85, 95, 96, 98, 100, 102, 104, 105,
    108, 110, 112, 114, 115, 118, 120, 122, 124, 125,
]


def _arc_path(cx, cy, r, start_deg, end_deg):
    rad_s = math.radians(start_deg)
    rad_e = math.radians(end_deg)
    sx = cx + r * math.cos(rad_s)
    sy = cy - r * math.sin(rad_s)
    ex = cx + r * math.cos(rad_e)
    ey = cy - r * math.sin(rad_e)
    diff = (end_deg - start_deg) % 360
    large_arc = 1 if diff > 180 else 0
    return f"M {sx:.1f},{sy:.1f} A {r},{r} 0 {large_arc},0 {ex:.1f},{ey:.1f}"


def get_arrowhead_polygon(x1, y1, x2, y2, size=7.0):
    """Draws a clean inline polygon arrowhead pointing at (x2, y2) along the direction from (x1, y1)."""
    dx = x2 - x1
    dy = y2 - y1
    dist = math.hypot(dx, dy)
    if dist == 0:
        return ""
    ux, uy = dx / dist, dy / dist
    px, py = -uy, ux
    width = size * 0.55
    ax = x2 - size * ux + width * px
    ay = y2 - size * uy + width * py
    bx = x2 - size * ux - width * px
    by = y2 - size * uy - width * py
    return f"<polygon points='{x2:.1f},{y2:.1f} {ax:.1f},{ay:.1f} {bx:.1f},{by:.1f}' fill='black'/>"


def draw_single_angle_svg(col, row, vertex, ray1_name, ray2_name, angle_val, flip=False):
    """Draws a clean angle figure where rays extend beyond the named points with arrowheads.

    The figure is first built in a canonical orientation (ray 1 along +x at 0 deg,
    ray 2 at *angle_val* degrees counter-clockwise).  When flip=True the whole
    figure -- rays, endpoints, labels and arc -- is mirrored horizontally about
    the vertex so that ray 1 points to the left.  Mirroring is applied to every
    x-coordinate systematically (via :func:`mir`) instead of to a few fields,
    which keeps all labels attached to the points they name.
    """
    # Keep each diagram inside an independent 280 x 150 cell.  The slightly
    # shorter rays leave a deliberate white margin around every panel.
    vx = 140 if col == 0 else 420
    vy = 90 if row == 0 else 270
    r_tip = 92
    r_pt = 68

    def mir(x):
        return 2 * vx - x if flip else x

    rad = math.radians(angle_val)
    cos_a = math.cos(rad)
    sin_a = math.sin(rad)

    # Canonical endpoints (ray 1 at 0 deg, ray 2 at angle_val).
    hx_pt = vx + r_pt
    hy_pt = vy
    hx_tip = vx + r_tip
    hy_tip = vy
    sx_pt = vx + r_pt * cos_a
    sy_pt = vy - r_pt * sin_a
    sx_tip = vx + r_tip * cos_a
    sy_tip = vy - r_tip * sin_a

    # Mirror every x-coordinate together with its point.
    hx_pt = mir(hx_pt)
    hx_tip = mir(hx_tip)
    sx_pt = mir(sx_pt)
    sx_tip = mir(sx_tip)

    halo = "paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'"

    # Ray-1 is horizontal, so its label sits just below its endpoint.
    h_lbl_x = hx_pt
    h_lbl_y = hy_pt + 16

    # Offset the second label both outward and away from the angle interior.
    norm_dist = 11.0
    radial_dist = 6.0
    if flip:
        s_lbl_x = sx_pt - radial_dist * cos_a + norm_dist * sin_a
    else:
        s_lbl_x = sx_pt + radial_dist * cos_a - norm_dist * sin_a
    s_lbl_y = sy_pt - radial_dist * sin_a - norm_dist * cos_a

    # The vertex label remains below the vertex, clear of both rays.
    v_lbl_x = vx
    v_lbl_y = vy + 16

    # Angle arc.
    r_arc = 32 if angle_val <= 90 else 35
    if flip:
        arc_d = _arc_path(vx, vy, r_arc, 180 - angle_val, 180)
    else:
        arc_d = _arc_path(vx, vy, r_arc, 0, angle_val)

    # Measurement label on the angle bisector, with a fixed visual gap from
    # the arc rather than a fixed screen offset.
    bis = angle_val / 2.0
    rad_bis = math.radians(bis)
    r_lbl = r_arc + 18
    if flip:
        mx = vx - r_lbl * math.cos(rad_bis)
    else:
        mx = vx + r_lbl * math.cos(rad_bis)
    my = vy - r_lbl * math.sin(rad_bis)
    m_anchor = "middle"

    h_arrow = get_arrowhead_polygon(vx, vy, hx_tip, hy_tip, size=7.0)
    s_arrow = get_arrowhead_polygon(vx, vy, sx_tip, sy_tip, size=7.0)

    return (
        f"<line x1='{vx:.1f}' y1='{vy:.1f}' x2='{hx_tip:.1f}' y2='{hy_tip:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{h_arrow}"
        f"<line x1='{vx:.1f}' y1='{vy:.1f}' x2='{sx_tip:.1f}' y2='{sy_tip:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{s_arrow}"
        f"<path d='{arc_d}' fill='none' stroke='black' stroke-width='1.2'/>"
        f"<circle cx='{vx:.1f}' cy='{vy:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{hx_pt:.1f}' cy='{hy_pt:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{sx_pt:.1f}' cy='{sy_pt:.1f}' r='1.8' fill='black'/>"
        f"<text x='{v_lbl_x:.1f}' y='{v_lbl_y:.1f}' font-family='Arial' font-size='12' text-anchor='middle' dominant-baseline='middle' {halo}>{vertex}</text>"
        f"<text x='{h_lbl_x:.1f}' y='{h_lbl_y:.1f}' font-family='Arial' font-size='12' text-anchor='middle' dominant-baseline='middle' {halo}>{ray1_name}</text>"
        f"<text x='{s_lbl_x:.1f}' y='{s_lbl_y:.1f}' font-family='Arial' font-size='12' text-anchor='middle' dominant-baseline='middle' {halo}>{ray2_name}</text>"
        f"<text x='{mx:.1f}' y='{my:.1f}' font-family='Arial' font-size='12' text-anchor='{m_anchor}' dominant-baseline='middle' {halo}>{angle_val}°</text>"
    )


def generate_four_individual_angles_svg(angle1, angle2, angle3, angle4, letters1, letters2, letters3):
    m, n, o, p = letters1
    q, v, r = letters2
    s, t, u = letters3

    angle_defs = [
        (n, p, o, angle1, False),
        (n, m, o, angle2, True),
        (v, r, q, angle3, False),
        (t, u, s, angle4, True),
    ]
    random.shuffle(angle_defs)

    grid_positions = [(0, 0), (1, 0), (0, 1), (1, 1)]

    svg_parts = [
        "<svg width='560' height='360' viewBox='0 0 560 360' xmlns='http://www.w3.org/2000/svg' style='display:block; width:min(100%,560px); height:auto; margin:auto; overflow:visible;'>"
        "<rect x='1' y='1' width='558' height='358' rx='8' fill='white' stroke='#e2e8f0' stroke-width='1'/>"
        "<line x1='280' y1='14' x2='280' y2='346' stroke='#d9e2ec' stroke-width='1.2' stroke-dasharray='4 5'/>"
        "<line x1='14' y1='180' x2='546' y2='180' stroke='#d9e2ec' stroke-width='1.2' stroke-dasharray='4 5'/>",
    ]

    for (col, row), (vtx, r1, r2, aval, flip) in zip(grid_positions, angle_defs):
        svg_parts.append(draw_single_angle_svg(col, row, vtx, r1, r2, aval, flip))

    svg_parts.append("</svg><br>")
    return "".join(svg_parts)


def generate_linear_pair_svg(angle1, letters1):
    """Draw the selected adjacent angles with their uncommon arms opposite.

    Vertex N is at the centre.  The opposite arms NP and NM remain horizontal
    (0 and 180 deg).  The common arm NO is drawn at *angle1* deg, so the two
    joined angles retain the orientation of the given angle while NP and NM
    form one continuous horizontal straight line.
    """
    m, n, o, p = letters1
    vx, vy = 280.0, 160.0
    ray_length = 165.0
    point_r = 112.0
    arc_r = 52.0
    label_r = 84.0
    common_angle = angle1
    first_angle = 0
    opposite_angle = 180
    halo = "paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'"

    def point(angle, length):
        rad = math.radians(angle)
        return vx + length * math.cos(rad), vy - length * math.sin(rad)

    common_tip = point(common_angle, ray_length)
    first_tip = point(first_angle, ray_length)
    opposite_tip = point(opposite_angle, ray_length)
    common_pt = point(common_angle, point_r)
    first_pt = point(first_angle, point_r)
    opposite_pt = point(opposite_angle, point_r)

    first_arc = _arc_path(vx, vy, arc_r, first_angle, common_angle)
    second_arc = _arc_path(vx, vy, arc_r, common_angle, opposite_angle)
    first_mid = point((first_angle + common_angle) / 2, label_r)
    second_mid = point((common_angle + opposite_angle) / 2, label_r)

    # Endpoint labels are positioned outside the named points along their
    # corresponding arms, with a small perpendicular lift to keep them clear
    # of the stroke and arrowhead.
    def endpoint_label(point_xy, angle, text, radial=12.0, normal=10.0):
        rad = math.radians(angle)
        ux, uy = math.cos(rad), -math.sin(rad)
        nx, ny = math.sin(rad), math.cos(rad)
        x = point_xy[0] + radial * ux + normal * nx
        y = point_xy[1] + radial * uy + normal * ny
        anchor = "start" if ux > 0.25 else "end" if ux < -0.25 else "middle"
        return (
            f"<text x='{x:.1f}' y='{y:.1f}' font-family='Arial' font-size='12' "
            f"text-anchor='{anchor}' dominant-baseline='middle' {halo}>{text}</text>"
        )

    return (
        "<svg width='560' height='340' viewBox='0 0 560 340' xmlns='http://www.w3.org/2000/svg' style='display:block; width:min(100%,560px); height:auto; margin:auto; overflow:visible;'>"
        f"<line x1='{vx}' y1='{vy}' x2='{common_tip[0]:.1f}' y2='{common_tip[1]:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{get_arrowhead_polygon(vx, vy, common_tip[0], common_tip[1])}"
        f"<line x1='{vx}' y1='{vy}' x2='{first_tip[0]:.1f}' y2='{first_tip[1]:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{get_arrowhead_polygon(vx, vy, first_tip[0], first_tip[1])}"
        f"<line x1='{vx}' y1='{vy}' x2='{opposite_tip[0]:.1f}' y2='{opposite_tip[1]:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{get_arrowhead_polygon(vx, vy, opposite_tip[0], opposite_tip[1])}"
        f"<path d='{first_arc}' fill='none' stroke='black' stroke-width='1.2'/>"
        f"<path d='{second_arc}' fill='none' stroke='black' stroke-width='1.2'/>"
        f"<circle cx='{vx}' cy='{vy}' r='1.8' fill='black'/>"
        f"<circle cx='{common_pt[0]:.1f}' cy='{common_pt[1]:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{first_pt[0]:.1f}' cy='{first_pt[1]:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{opposite_pt[0]:.1f}' cy='{opposite_pt[1]:.1f}' r='1.8' fill='black'/>"
        f"<text x='{vx:.1f}' y='{vy + 18:.1f}' font-family='Arial' font-size='12' text-anchor='middle' dominant-baseline='middle' {halo}>{n}</text>"
        f"{endpoint_label(common_pt, common_angle, o, radial=8.0, normal=-14.0)}"
        f"{endpoint_label(first_pt, first_angle, p)}"
        f"{endpoint_label(opposite_pt, opposite_angle, m)}"
        f"<text x='{first_mid[0]:.1f}' y='{first_mid[1]:.1f}' font-family='Arial' font-size='12' text-anchor='middle' dominant-baseline='middle' {halo}>{angle1}°</text>"
        f"<text x='{second_mid[0]:.1f}' y='{second_mid[1]:.1f}' font-family='Arial' font-size='12' text-anchor='middle' dominant-baseline='middle' {halo}>{180 - angle1}°</text>"
        "</svg><br>"
    )


def generate_question_data(i):
    angle1 = UNIQUE_ANGLES[(i - 1) % len(UNIQUE_ANGLES)]
    angle2 = 180 - angle1

    letters1, letters2, letters3 = LETTER_POOLS[(i - 1) % len(LETTER_POOLS)]
    m, n, o, p = letters1
    q, v, r = letters2
    s, t, u = letters3

    available_ang3 = [a for a in range(30, 150) if a not in (angle1, angle2, 90)]
    angle3 = random.choice(available_ang3)

    angle4 = angle1

    svg_code = generate_four_individual_angles_svg(angle1, angle2, angle3, angle4, letters1, letters2, letters3)

    q_eng = "Four angles are shown below along with their measures. Which two of them can be brought together so that they will form a linear pair?<br>"
    q_mar = "खाली काही कोन त्यांच्या मापांसह दिले आहेत. त्यांपैकी कोणते दोन कोन एकमेकांना योग्य पद्धतीने जोडल्यास ते रेषीय जोडीतील कोन ठरतील?<br>"
    q_text = f"{q_eng}#\n{q_mar}\n{svg_code}"

    correct_ans = f"$\\angle {o}{n}{p}$ and $\\angle {m}{n}{o}$.<br>#$\\angle {o}{n}{p}$ आणि $\\angle {m}{n}{o}$.<br>"

    wa1 = f"$\\angle {o}{n}{p}$ and $\\angle {q}{v}{r}$.<br>#$\\angle {o}{n}{p}$ आणि $\\angle {q}{v}{r}$.<br>"
    wa2 = f"$\\angle {m}{n}{o}$ and $\\angle {s}{t}{u}$.<br>#$\\angle {m}{n}{o}$ आणि $\\angle {s}{t}{u}$.<br>"
    wa3 = f"$\\angle {q}{v}{r}$ and $\\angle {s}{t}{u}$.<br>#$\\angle {q}{v}{r}$ आणि $\\angle {s}{t}{u}$.<br>"

    pair_svg = generate_linear_pair_svg(angle1, letters1)

    sol_eng = (
        f"Ans: $\\angle {o}{n}{p}$ and $\\angle {m}{n}{o}$.<br>\n"
        f"Angles which are adjacent and whose uncommon arms form a straight line are said to be angles in a linear pair. "
        f"Angles in a linear pair are supplementary, meaning their measures always add up to $180^\\circ$.<br>\n"
        f"For any two angles to form a linear pair, they must satisfy two conditions simultaneously:<br>\n"
        f"$(i)$ They must be adjacent angles, sharing a common vertex and a common side, and<br>\n"
        f"$(ii)$ The sum of their measures must be $180^\\circ$.<br>\n"
        f"Among the given angles, $\\angle {o}{n}{p}$ and $\\angle {m}{n}{o}$ is the <b>only pair</b> satisfying both conditions simultaneously, as explained below:<br>\n"
        f"$(i)$ They share the common vertex ${n}$ and the common side ${n}{o}$, and<br>\n"
        f"$(ii)$ Their measures add up to $180^\\circ$: $m\\angle {o}{n}{p} + m\\angle {m}{n}{o} = {angle1}^\\circ + {angle2}^\\circ = 180^\\circ$.<br>\n"
        f"The other options are incorrect as they do not satisfy both of these conditions simultaneously.<br>\n"
        f"Hence, $\\angle {o}{n}{p}$ and $\\angle {m}{n}{o}$ is the answer.<br>\n"
        f"{pair_svg}"
    )

    sol_mar = (
        f"उत्तर: $\\angle {o}{n}{p}$ आणि $\\angle {m}{n}{o}$.<br>\n"
        f"ज्या दोन कोनांची जोडी ही संलग्न कोनांची जोडी असते आणि त्यांच्या असामाईक भुजांनी सरळ रेषा तयार होते, त्यांना रेषीय जोडीतील कोन म्हणतात. "
        f"रेषीय जोडीतील कोन परस्परांचे पूरक कोन असतात, म्हणजेच त्यांच्या मापांची बेरीज नेहमी $180^\\circ$ असते.<br>\n"
        f"कोणत्याही दोन कोनांनी रेषीय जोडी तयार करण्यासाठी खालील दोन्ही अटी एकाच वेळी पूर्ण करणे आवश्यक आहे:<br>\n"
        f"$(i)$ ते संलग्न कोन असावेत, म्हणजेच त्यांचा शिरोबिंदू आणि एक भुजा सामाईक असावी, आणि<br>\n"
        f"$(ii)$ त्यांच्या मापांची बेरीज $180^\\circ$ असावी.<br>\n"
        f"दिलेल्या कोनांपैकी <b>केवळ</b> $\\angle {o}{n}{p}$ आणि $\\angle {m}{n}{o}$ <b>हेच कोन</b> या दोन्ही अटी एकाच वेळी पूर्ण करतात:<br>\n"
        f"$(i)$ त्यांचा शिरोबिंदू ${n}$ व भुजा ${n}{o}$ सामाईक आहे, आणि<br>\n"
        f"$(ii)$ त्यांच्या मापांची बेरीज $180^\\circ$ आहे: $m\\angle {o}{n}{p} + m\\angle {m}{n}{o} = {angle1}^\\circ + {angle2}^\\circ = 180^\\circ$.<br>\n"
        f"इतर पर्याय अयोग्य आहेत कारण ते या दोन्ही अटी एकाच वेळी पूर्ण करत नाहीत.<br>\n"
        f"म्हणजेच, $\\angle {o}{n}{p}$ आणि $\\angle {m}{n}{o}$ हे उत्तर.<br>\n"
        f"{pair_svg}"
    )

    sol_text = f"{sol_eng}#\n{sol_mar}"

    return {
        "q_text": q_text,
        "correct_ans": correct_ans,
        "wa1": wa1,
        "wa2": wa2,
        "wa3": wa3,
        "sol_text": sol_text,
    }


def build_rows(config):
    rows = []
    total = config.get("total_questions", 50)
    for i in range(1, total + 1):
        data = generate_question_data(i)
        row = [None] * len(COLUMNS)
        row[0] = int(i)
        row[1] = "Text"
        row[2] = int(config.get("answer_type", 1))
        row[3] = str(config.get("topic_number", "0403030103"))
        row[4] = data["q_text"]
        row[5] = data["correct_ans"]
        row[6] = None
        row[7] = None
        row[8] = None
        row[9] = data["wa1"]
        row[10] = data["wa2"]
        row[11] = data["wa3"]
        row[12] = int(config.get("time_in_seconds", 90))
        row[13] = int(config.get("difficulty", 1))
        row[14] = None
        row[15] = str(config.get("contributor_email", ""))
        row[16] = data["sol_text"]
        row[17] = None
        row[18] = int(config.get("variation_number", 124))
        rows.append(row)

    marker_row = ["****"] + [None] * 2 + ["****"] + [None] * (len(COLUMNS) - 4)
    rows.append(marker_row)
    return rows


def save_excel(rows, config, filepath):
    temp_path = filepath.with_name(filepath.stem + "_temp.xlsx")
    wb = xlsxwriter.Workbook(str(temp_path))

    # Sheet 0 (Tab 0): Instruction Sheet (completely empty)
    ws_inst = wb.add_worksheet("Instruction")

    # Sheet 1 (Tab 1): Questions Sheet (main dataset)
    ws_q = wb.add_worksheet("Questions")

    # Formats matching OpenXML specifications
    fmt_header = wb.add_format({
        "bold": True,
        "font_name": "Calibri",
        "font_size": 11,
        "align": "left",
        "valign": "top",
        "text_wrap": False,
    })

    fmt_general_wrap = wb.add_format({
        "align": "left",
        "valign": "top",
        "text_wrap": True,
    })

    fmt_general_nowrap = wb.add_format({
        "align": "left",
        "valign": "top",
        "text_wrap": False,
    })

    # Text format (built-in format 49 / '@') with applyNumberFormat=1
    fmt_topic = wb.add_format({
        "num_format": 49,
        "align": "left",
        "valign": "top",
        "text_wrap": True,
    })

    # Set row 0 format (Header Row: Bold & Unwrapped)
    ws_q.set_row(0, None, fmt_header)

    # Write Header row
    for c_idx, col_name in enumerate(COLUMNS):
        ws_q.write(0, c_idx, col_name, fmt_header)

    ws_q.freeze_panes(1, 0)

    # Standard Column Widths
    col_widths = {
        "A": 3, "B": 3, "C": 3, "D": 5, "E": 60, "F": 15,
        "G": 2, "H": 2, "I": 2, "J": 15, "K": 15, "L": 15,
        "M": 5, "N": 3, "O": 3, "P": 5, "Q": 75, "R": 3, "S": 10,
    }
    for col_letter, width in col_widths.items():
        c_i = ord(col_letter) - ord("A")
        if c_i < len(COLUMNS):
            if c_i == 3:
                ws_q.set_column(c_i, c_i, width, fmt_topic)
            else:
                ws_q.set_column(c_i, c_i, width, fmt_general_nowrap)

    # Write data rows
    wrap_cols = {5, 6, 10, 11, 12, 17}
    for r_idx, r_data in enumerate(rows, start=1):
        for c_idx, val in enumerate(r_data):
            if val is None:
                continue
            fmt = fmt_general_wrap if (c_idx + 1) in wrap_cols else fmt_general_nowrap
            if c_idx == 3 and val != "****":
                ws_q.write_string(r_idx, c_idx, str(val), fmt_topic)
            elif isinstance(val, (int, float)):
                ws_q.write_number(r_idx, c_idx, val, fmt)
            else:
                ws_q.write_string(r_idx, c_idx, str(val), fmt)

    # Activate Questions sheet so activeTab=1
    ws_q.activate()
    wb.close()

    try:
        if filepath.exists():
            filepath.unlink()
        temp_path.rename(filepath)
        print(f"Successfully generated workbook: {filepath}")
        return filepath
    except PermissionError:
        print(f"Notice: '{filepath.name}' is currently open in Excel. Saved updated copy to '{temp_path.name}'. Please close Excel to update the main file.")
        return temp_path


def generate_preview_gallery(rows, config):
    previews_dir = Path(__file__).parent / "previews"
    previews_dir.mkdir(parents=True, exist_ok=True)
    assign_no = config.get("assign_no", 4)
    gallery_path = previews_dir / f"gallery_assign{assign_no}.html"

    cards = []
    for row in rows:
        if not row or row[0] == "****":
            continue
        sr = row[0]
        q_full = row[4]
        ans = row[5]
        sol = row[16]

        cards.append(f"""
        <div class="card">
            <div class="card-header">Question #{sr}</div>
            <div class="card-body">
                <div class="q-content">{q_full}</div>
                <div class="ans-content"><b>Correct Answer:</b> {ans}</div>
                <div class="sol-content">
                    <h4>Pedagogical Solution:</h4>
                    <div>{sol}</div>
                </div>
            </div>
        </div>
        """)

    cards_html = "\n".join(cards)
    html_content = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="utf-8">
    <title>Assign {assign_no} Interactive Visual Gallery</title>
    <style>
        body {{ font-family: system-ui, -apple-system, sans-serif; background: #f4f6f8; margin: 0; padding: 20px; }}
        h1 {{ text-align: center; color: #1a202c; }}
        .gallery {{ display: flex; flex-direction: column; gap: 20px; max-width: 950px; margin: 0 auto; }}
        .card {{ background: white; border-radius: 8px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); border: 1px solid #e2e8f0; overflow: hidden; }}
        .card-header {{ background: #2b6cb0; color: white; padding: 10px 16px; font-weight: bold; font-size: 16px; }}
        .card-body {{ padding: 16px; display: flex; flex-direction: column; gap: 12px; }}
        .q-content {{ background: #fafafa; border: 1px dashed #cbd5e0; padding: 12px; border-radius: 6px; text-align: center; }}
        .ans-content {{ background: #e6fffa; border-left: 4px solid #319795; padding: 8px 12px; border-radius: 4px; font-size: 14px; }}
        .sol-content {{ background: #edf2f7; padding: 12px; border-radius: 6px; font-size: 14px; line-height: 1.5; }}
        .sol-content h4 {{ margin: 0 0 6px 0; color: #2d3748; }}
    </style>
</head>
<body>
    <h1>Assign {assign_no} Interactive Visual Gallery (Topic {config.get('topic_number')}, Var {config.get('variation_number')})</h1>
    <div class="gallery">
        {cards_html}
    </div>
</body>
</html>"""
    with open(gallery_path, "w", encoding="utf-8") as f:
        f.write(html_content)
    print(f"Generated interactive HTML gallery: {gallery_path}")


def main():
    rows = build_rows(CONFIG)
    output_dir = Path(__file__).parent
    excel_path = output_dir / f"Geo_AI_Intern_{CONFIG['topic_number']}_{CONFIG['variation_number']}_{CONFIG['total_questions']}_Assign{CONFIG['assign_no']}_{CONFIG['your_name']}.xlsx"
    actual_path = save_excel(rows, CONFIG, excel_path)
    generate_preview_gallery(rows, CONFIG)


if __name__ == "__main__":
    main()
