import math
import random
from pathlib import Path

import xlsxwriter


CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "0403030103",
    "variation_number": "123",
    "assign_no": 3,
    "your_name": "Siddhi_Manjarekar",
    "total_questions": 50,
    "variety": "50",
    "answer_type": 1,
    "question_types": ["Text"],
    "time_in_seconds": 90,
    "difficulty": 2,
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

CANVAS_W = 350
CANVAS_H = 330
DISP_W = 380
DISP_H = 358
CENTER_X = 175.0
CENTER_Y = 165.0
R_LINE = 128.0
R_ARM = 112.0
R_ARC_IN = 28.0      # Inner arc radius
R_ARC_OUT = 38.0     # Outer arc radius
R_LBL_MIN = 52.0
R_LBL_MAX = 104.0
R_B_LBL = 24.0
R_PT_LBL = 15.0
FS_PT = 13
FS_ANG = 12
LBL_CLEARANCE = 7.0
EDGE_MARGIN = 14.0


# ---------------------------------------------------------------------------
# Zero-collision SVG primitives (Rule 05 / 10 Graphic Commandments)
# ---------------------------------------------------------------------------
def pt(bx, by, r, deg):
    rad = math.radians(deg)
    return round(bx + r * math.cos(rad), 2), round(by - r * math.sin(rad), 2)


def text_halo(x, y, label, font_size):
    return (
        f"<text x='{x}' y='{y}' font-size='{font_size}' font-weight='bold' "
        f"fill='black' text-anchor='middle' dominant-baseline='central' "
        f"paint-order='stroke' stroke='white' stroke-width='3.5px' "
        f"stroke-linejoin='round'>{label}</text>"
    )


def arc_svg(bx, by, r, deg1, deg2):
    x1, y1 = pt(bx, by, r, deg1)
    x2, y2 = pt(bx, by, r, deg2)
    return (
        f"<path d='M {x1} {y1} A {r} {r} 0 0 0 {x2} {y2}' "
        f"stroke='black' stroke-width='1.2' fill='none'/>"
    )


def seg_distance(px, py, x1, y1, x2, y2):
    dx, dy = x2 - x1, y2 - y1
    length_sq = dx * dx + dy * dy
    if length_sq == 0:
        return math.hypot(px - x1, py - y1)
    t = max(0.0, min(1.0, ((px - x1) * dx + (py - y1) * dy) / length_sq))
    return math.hypot(px - (x1 + t * dx), py - (y1 + t * dy))


def place_angle_label(bx, by, bisector_deg, segments, text, font_size, fixed_radius=None):
    """Walk outward along the bisector until the label clears every drawn line.
    If fixed_radius is given, place at that radius (for interior angle on arc)."""
    half_w = len(text) * font_size * 0.34
    half_h = font_size * 0.62
    needed = math.hypot(half_w, half_h) + LBL_CLEARANCE

    if fixed_radius is not None:
        lx, ly = pt(bx, by, fixed_radius, bisector_deg)
        return round(lx, 2), round(ly, 2)

    radius = R_LBL_MIN
    while radius <= R_LBL_MAX:
        lx, ly = pt(bx, by, radius, bisector_deg)
        inside = (
            EDGE_MARGIN + half_w <= lx <= CANVAS_W - EDGE_MARGIN - half_w
            and EDGE_MARGIN + half_h <= ly <= CANVAS_H - EDGE_MARGIN - half_h
        )
        if inside and all(
            seg_distance(lx, ly, *seg) >= needed for seg in segments
        ):
            return round(lx, 2), round(ly, 2)
        radius += 4.0

    return pt(bx, by, R_LBL_MAX, bisector_deg)


def generate_svg(a, b, c, d, angle, rot_deg=0, show_solution=False):
    """Linear pair at B: A, B, D collinear; ray BC splits the straight angle."""
    bx, by = CENTER_X, CENTER_Y

    dir_bd = float(rot_deg)
    dir_ba = dir_bd + 180.0
    dir_bc = dir_bd + 180.0 - angle

    ax, ay = pt(bx, by, R_LINE, dir_ba)
    dx, dy = pt(bx, by, R_LINE, dir_bd)
    cx, cy = pt(bx, by, R_ARM, dir_bc)

    # Vertex labels pushed outward along their own rays.
    a_lbl_x, a_lbl_y = pt(ax, ay, R_PT_LBL, dir_ba)
    d_lbl_x, d_lbl_y = pt(dx, dy, R_PT_LBL, dir_bd)
    c_lbl_x, c_lbl_y = pt(cx, cy, R_PT_LBL, dir_bc)

    # Label B pushed perpendicular into opposite half-plane.
    b_lbl_x, b_lbl_y = pt(bx, by, R_B_LBL, dir_bd - 90.0)

    dir_bis_abc = dir_bd + 180.0 - angle / 2.0
    dir_bis_cbd = dir_bd + (180.0 - angle) / 2.0

    segments = [
        (ax, ay, dx, dy),
        (ax, ay, cx, cy),
        (bx, by, cx, cy),
    ]

    ang_text = f"{angle}°"
    ext_text = f"{180 - angle}°" if show_solution else "?"

    # Place interior angle label further outward along its bisector so it clears the inner arc
    ang_lbl_radius = R_ARC_IN + 16.0  # Increased offset to move measure inside without touching arc
    ang_lbl_x, ang_lbl_y = place_angle_label(
        bx, by, dir_bis_abc, segments, ang_text, FS_ANG, fixed_radius=ang_lbl_radius
    )
    
    # Place exterior angle label outside the outer arc
    ext_lbl_radius = R_ARC_OUT + 16.0
    ext_lbl_x, ext_lbl_y = place_angle_label(
        bx, by, dir_bis_cbd, segments, ext_text, FS_ANG, fixed_radius=ext_lbl_radius
    )

    svg_parts = [
        f"<svg width='{DISP_W}' height='{DISP_H}' viewBox='0 0 {CANVAS_W} {CANVAS_H}' "
        f"xmlns='http://www.w3.org/2000/svg'>",
        f"<line x1='{ax}' y1='{ay}' x2='{dx}' y2='{dy}' stroke='black' stroke-width='1.2'/>",
        f"<line x1='{ax}' y1='{ay}' x2='{cx}' y2='{cy}' stroke='black' stroke-width='1.2'/>",
        f"<line x1='{bx}' y1='{by}' x2='{cx}' y2='{cy}' stroke='black' stroke-width='1.2'/>",
        arc_svg(bx, by, R_ARC_IN, dir_bc, dir_ba),
        arc_svg(bx, by, R_ARC_OUT, dir_bd, dir_bc),
        f"<circle cx='{ax}' cy='{ay}' r='1.8' fill='black'/>",
        f"<circle cx='{bx}' cy='{by}' r='1.8' fill='black'/>",
        f"<circle cx='{cx}' cy='{cy}' r='1.8' fill='black'/>",
        f"<circle cx='{dx}' cy='{dy}' r='2' fill='black'/>",
        text_halo(ang_lbl_x, ang_lbl_y, ang_text, FS_ANG),
        text_halo(ext_lbl_x, ext_lbl_y, ext_text, FS_ANG),
        text_halo(a_lbl_x, a_lbl_y, a, FS_PT),
        text_halo(b_lbl_x, b_lbl_y, b, FS_PT),
        text_halo(c_lbl_x, c_lbl_y, c, FS_PT),
        text_halo(d_lbl_x, d_lbl_y, d, FS_PT),
        "</svg><br>",
    ]
    return "".join(svg_parts)


# ---------------------------------------------------------------------------
# Misconception-driven distractors
# ---------------------------------------------------------------------------
DISTRACTORS = [
    (
        lambda g: g,
        "it only copies the measure of the given interior angle without performing any calculation",
        "यात दिलेल्या आतल्या कोनाचेच माप जशेचे तसेच घेतले आहे, कोणताचीही गणती केलेली नाही",
    ),
    (
        lambda g: 90 + g,
        "it adds $90^\\circ$ to the given angle, which confuses a linear pair with a right angle",
        "यात दिलेल्या कोनाच्या मापाला $90^\\circ$ जोडले आहे, त्यामुळे रेषीय जोडीचा संदर्भ सरळ कोनाशी चुकला आहे",
    ),
    (
        lambda g: abs(90 - g),
        "it subtracts the given angle from $90^\\circ$, which confuses a linear pair with complementary angles",
        "यात दिलेल्या कोनाचे माप $90^\\circ$ मधून वजा केले आहे, त्यामुळे रेषीय जोडीचा संदर्भ पूरक कोनाशी चुकला आहे",
    ),
    (
        lambda g: 180 + g,
        "it treats the exterior angle as a reflex angle instead of the smaller adjacent angle shown in the figure",
        "यात बाह्य कोनाला प्रतिवर्ती कोन मानून घेतले आहे, आकृतीत दाखवलेला लहान संलग्न कोन नाही",
    ),
]


def build_distractors(angle, exterior):
    picked = []
    for fn, en, mr in DISTRACTORS:
        value = fn(angle)
        if not 1 <= value <= 359 or value == exterior:
            continue
        if any(value == v for v, _, _ in picked):
            continue
        picked.append((value, en, mr))
        if len(picked) == 3:
            break

    while len(picked) < 3:
        value = random.randint(1, 179)
        if value == exterior or any(value == v for v, _, _ in picked):
            continue
        picked.append((value, "it does not satisfy the supplementary condition of a linear pair",
                       "हे रेषीय जोडीतील पूरक कोनाच्या अटीवर अधिकारी नाही"))

    picked.sort(key=lambda item: item[0])
    return picked


# ---------------------------------------------------------------------------
# Bilingual question and solution text
# ---------------------------------------------------------------------------
def question_text(a, b, c, d, angle, rot_deg):
    svg = generate_svg(a, b, c, d, angle, rot_deg, show_solution=False)
    return (
        f"In $\\triangle {a}{b}{c}$, $\\angle {a}{b}{c} = {angle}^\\circ$. "
        f"Line segment ${a}{b}$ is extended beyond point ${b}$ till point ${d}$. "
        f"What is the measure of $\\angle {c}{b}{d}$?<br>\n"
        f"#\n"
        f"$\\triangle {a}{b}{c}$ मध्ये $\\angle {a}{b}{c} = {angle}^\\circ$ आहे. "
        f"रेषाखंड ${a}{b}$ हा बिंदू ${b}$ च्या पलीकडे बिंदू ${d}$ पर्यंत वाढवला आहे. "
        f"तर $\\angle {c}{b}{d}$ चे माप किती?<br>\n"
        f"{svg}"
    )


def solution_text(a, b, c, d, angle, exterior, rot_deg):
    svg = generate_svg(a, b, c, d, angle, rot_deg, show_solution=True)
    ans = f"${exterior}^\\circ$"

    english = (
        f"Ans: {ans}.<br>\n"
        f"In the given figure, line segment ${a}{b}$ is extended beyond point ${b}$ to point ${d}$.<br>\n"
        f"It means, the points ${a}$, ${b}$, and ${d}$ lie on a straight line, forming a straight angle, "
        f"$\\angle {a}{b}{d} = 180^\\circ$.<br>\n"
        f"According to the definition <b>pair of linear angles</b>, "
        f"'angles which have a common arm and their other arms form a straight line are said to be angles in a linear pair'.<br>\n"
        f"Here, $\\angle {a}{b}{c}$ and $\\angle {c}{b}{d}$ share the common arm (ray) ${b}{c}$, and their other arms, "
        f"line segment ${b}{a}$ and line segment ${b}{d}$, form a straight line ${a}{d}$. "
        f"Therefore, $\\angle {a}{b}{c}$ and $\\angle {c}{b}{d}$ are angles in a linear pair.<br>\n"
        f"We know that angles in a linear pair are supplementary angles.<br>\n"
        f"It means, sum of their measures is always $180^\\circ$.<br>\n"
        f"Thus, we can write the equation:<br>\n"
        f"$m\\angle {a}{b}{c} + m\\angle {c}{b}{d} = 180^\\circ$<br>\n"
        f"Given that $m\\angle {a}{b}{c} = {angle}^\\circ$, we substitute this value into our equation:<br>\n"
        f"${angle}^\\circ + m\\angle {c}{b}{d} = 180^\\circ$<br>\n"
        f"$\\therefore m\\angle {c}{b}{d} = 180^\\circ - {angle}^\\circ$<br>\n"
        f"$\\therefore m\\angle {c}{b}{d} = {exterior}^\\circ$<br>\n"
        f"Hence, $m\\angle {c}{b}{d} = {exterior}^\\circ$ is the answer.<br>\n"
        f"{svg}"
    )

    marathi = (
        f"उत्तर: {ans}.<br>\n"
        f"दिलेल्या आकृतीमध्ये, रेषाखंड ${a}{b}$ हा बिंदू ${b}$ च्या पलीकडे बिंदू ${d}$ पर्यंत वाढवला आहे.<br>\n"
        f" याचा अर्थ असा की, बिंदू ${a}$, ${b}$ आणि ${d}$ हे एकाच सरळ रेषेवर आहेत.<br>\n"
        f" म्हणजेच $\\angle {a}{b}{d}$ हा सरळ कोन आहे किंवा $\\angle {a}{b}{d} = 180^\\circ$.<br>\n"
        f"<b>रेषीय जोडीतील कोनांच्या</b> व्याख्येनुसार, "
        f"'ज्या दोन कोनांची एक भुजा सामाईक असते व असामाईक भुजांनी सरळ रेषा तयार होते, "
        f"त्यांना रेषीय जोडीतील कोन म्हणतात.'<br>\n"
        f"येथे, $\\angle {a}{b}{c}$ आणि $\\angle {c}{b}{d}$ यांची रेषाखंड ${b}{c}$ ही सामाईक भुजा आहे, "
        f"आणि त्यांच्या असामाईक भुजा, रेषाखंड ${b}{a}$ आणि रेषाखंड ${b}{d}$, मिळून सरळ रेषा ${a}{d}$ तयार करतात.<br>\n"
        f" म्हणून, $\\angle {a}{b}{c}$ आणि $\\angle {c}{b}{d}$ हे रेषीय जोडीतील कोन आहेत.<br>\n"
        f"रेषीय जोडीतील कोनांच्या जोडीचा गुणधर्म असा आहे की, ते परस्परांना पूरक कोन असतात, "
        f"म्हणजेच त्यांच्या मापांची बेरीज नेहमी $180^\\circ$ असते.<br>\n"
        f"यावरून, आपण खालील समीकरण लिहू शकतो:<br>\n"
        f"$m\\angle {a}{b}{c} + m\\angle {c}{b}{d} = 180^\\circ$<br>\n"
        f"दिलेल्या माहितीनुसार, $m\\angle {a}{b}{c} = {angle}^\\circ$.<br>\n"
        f"ही किंमत वरील समीकरणात ठेवल्यास आपल्याला<br>\n"
        f" ${angle}^\\circ + m\\angle {c}{b}{d} = 180^\\circ$ असे मिळते.<br>\n"
        f"$\\therefore m\\angle {c}{b}{d} = 180^\\circ - {angle}^\\circ$<br>\n"
        f"$\\therefore m\\angle {c}{b}{d} = {exterior}^\\circ$<br>\n"
        f"म्हणून, $\\angle {c}{b}{d} = {exterior}^\\circ$ हे उत्तर.<br>\n"
        f"{svg}"
    )

    return f"{english}#\n{marathi}"


# ---------------------------------------------------------------------------
# Dataset
# ---------------------------------------------------------------------------
def build_rows():
    total = CONFIG["total_questions"]
    angles = random.sample([x for x in range(30, 121) if x != 90], total)
    rotations = [(i * 360 // total) for i in range(total)]
    random.shuffle(rotations)

    label_sets = [
        ("A", "B", "C", "D"), ("P", "Q", "R", "S"),
        ("L", "M", "N", "O"), ("W", "X", "Y", "Z"),
        ("E", "F", "G", "H"), ("K", "L", "M", "N"),
        ("U", "V", "W", "X"), ("S", "T", "U", "V"),
    ]

    rows = []
    for number, (angle, rot_deg) in enumerate(zip(angles, rotations), start=1):
        a, b, c, d = label_sets[(number - 1) % len(label_sets)]
        exterior = 180 - angle
        distractors = build_distractors(angle, exterior)

        wrongs = [f"${value}^\\circ$.<br>" for value, _, _ in distractors]

        row = [None] * len(COLUMNS)
        row[0] = number
        row[1] = CONFIG["question_types"][0]
        row[2] = int(CONFIG["answer_type"])
        row[3] = str(CONFIG["topic_number"])
        row[4] = question_text(a, b, c, d, angle, rot_deg)
        row[5] = f"${exterior}^\\circ$.<br>"
        row[9] = wrongs[0]
        row[10] = wrongs[1]
        row[11] = wrongs[2]
        row[12] = int(CONFIG["time_in_seconds"])
        row[13] = int(CONFIG["difficulty"])
        row[15] = str(CONFIG["contributor_email"])
        row[16] = solution_text(a, b, c, d, angle, exterior, rot_deg)
        row[18] = int(CONFIG["variation_number"])
        rows.append(row)

    rows.append(["****"] + [None] * 2 + ["****"] + [None] * (len(COLUMNS) - 4))
    return rows


# ---------------------------------------------------------------------------
# Excel export (xlsxwriter golden standard)
# ---------------------------------------------------------------------------
COL_WIDTHS = {
    "A": 3, "B": 3, "C": 3, "D": 12, "E": 60, "F": 15,
    "G": 2, "H": 2, "I": 2, "J": 15, "K": 15, "L": 15,
    "M": 5, "N": 3, "O": 3, "P": 5, "Q": 75, "R": 3, "S": 10,
}

WRAP_COLS = {5, 6, 10, 11, 12, 17}


def save_excel(rows):
    filename = (
        f"Geo_AI_Intern_{CONFIG['topic_number']}_{CONFIG['variation_number']}"
        f"_{CONFIG['variety']}_Assign{CONFIG['assign_no']}_{CONFIG['your_name']}.xlsx"
    )
    output = Path(__file__).with_name(filename)

    wb = xlsxwriter.Workbook(str(output))

    # Tab 0: Instruction, completely blank.
    wb.add_worksheet("Instruction")

    # Tab 1: Questions, the main dataset.
    ws_q = wb.add_worksheet("Questions")

    fmt_header = wb.add_format({
        "bold": True,
        "font_name": "Calibri",
        "font_size": 11,
        "align": "left",
        "valign": "top",
        "text_wrap": False,
    })
    fmt_wrap = wb.add_format({
        "align": "left", "valign": "top", "text_wrap": True,
    })
    fmt_nowrap = wb.add_format({
        "align": "left", "valign": "top", "text_wrap": False,
    })
    fmt_topic = wb.add_format({
        "num_format": 49,
        "align": "left",
        "valign": "top",
        "text_wrap": True,
    })

    for col_letter, width in COL_WIDTHS.items():
        c_idx = ord(col_letter) - ord("A")
        if c_idx == 3:
            ws_q.set_column(c_idx, c_idx, width, fmt_topic)
        else:
            ws_q.set_column(c_idx, c_idx, width, fmt_nowrap)

    ws_q.set_row(0, None, fmt_header)
    for c_idx, col_name in enumerate(COLUMNS):
        ws_q.write(0, c_idx, col_name, fmt_header)
    ws_q.freeze_panes(1, 0)

    for r_idx, r_data in enumerate(rows, start=1):
        for c_idx, val in enumerate(r_data):
            if val is None:
                continue
            fmt = fmt_wrap if (c_idx + 1) in WRAP_COLS else fmt_nowrap
            if c_idx == 3 and val != "****":
                ws_q.write_string(r_idx, c_idx, str(val), fmt_topic)
            elif isinstance(val, (int, float)):
                ws_q.write_number(r_idx, c_idx, val, fmt)
            else:
                ws_q.write_string(r_idx, c_idx, str(val), fmt)

    ws_q.activate()
    wb.close()
    print(f"Successfully generated workbook: {output}")
    return str(output)


# ---------------------------------------------------------------------------
# Interactive HTML preview gallery
# ---------------------------------------------------------------------------
def generate_preview_gallery(rows):
    previews = Path(__file__).parent / "previews"
    previews.mkdir(exist_ok=True)
    gallery = previews / f"gallery_assign{CONFIG['assign_no']}.html"

    cards = []
    for row in rows:
        if not row or row[0] == "****":
            continue
        cards.append(
            f'<div class="card">'
            f'<div class="card-header">Question #{row[0]} '
            f'(Correct Answer: <b>{row[5].replace("<br>", "")}</b>)</div>'
            f'<div class="card-body">'
            f'<div class="q-content">{row[4]}</div>'
            f'<div class="sol-content"><h4>Solution:</h4><div>{row[16]}</div></div>'
            f'</div></div>'
        )

    html = (
        "<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'>"
        "<meta name='viewport' content='width=device-width, initial-scale=1.0'>"
        f"<title>Assign {CONFIG['assign_no']} Preview Gallery</title><style>"
        "body{font-family:system-ui,-apple-system,sans-serif;background:#f4f6f8;margin:0;padding:20px;}"
        "h1{text-align:center;color:#1a202c;}"
        ".gallery{display:flex;flex-direction:column;gap:20px;max-width:900px;margin:0 auto;}"
        ".card{background:#fff;border-radius:8px;box-shadow:0 2px 4px rgba(0,0,0,.1);"
        "border:1px solid #e2e8f0;overflow:hidden;}"
        ".card-header{background:#2b6cb0;color:#fff;padding:10px 16px;font-weight:bold;}"
        ".card-body{padding:16px;display:flex;flex-direction:column;gap:12px;}"
        ".q-content{background:#fafafa;border:1px dashed #cbd5e0;padding:12px;border-radius:6px;text-align:center;}"
        ".sol-content{background:#edf2f7;padding:12px;border-radius:6px;font-size:14px;line-height:1.5;}"
        ".sol-content h4{margin:0 0 6px;color:#2d3748;}"
        "svg{display:block;margin:10px auto;}"
        "</style></head><body>"
        f"<h1>Assign {CONFIG['assign_no']} Interactive Visual Gallery</h1>"
        f'<div class="gallery">{"".join(cards)}</div></body></html>'
    )
    gallery.write_text(html, encoding="utf-8")
    print(f"Generated interactive HTML gallery: {gallery}")


# ---------------------------------------------------------------------------
# Automated verification
# ---------------------------------------------------------------------------
def parse_degree(cell_text):
    return int(
        cell_text.replace("$", "")
        .replace("^\\circ", "")
        .replace("<br>", "")
        .replace(".", "")
        .strip()
    )


def run_verification(rows):
    failures = []
    data_rows = [r for r in rows if r[0] != "****"]

    if len(data_rows) != CONFIG["total_questions"]:
        failures.append(f"Expected 50 question rows, found {len(data_rows)}")

    for row in data_rows:
        n = row[0]
        if row[6] is not None or row[7] is not None or row[8] is not None:
            failures.append(f"Row {n}: unused option slots must be None")
        if row[14] is not None or row[17] is not None:
            failures.append(f"Row {n}: unused media slots must be None")

        for label, text in (("question", row[4]), ("solution", row[16])):
            if "<svg" not in text or "</svg>" not in text:
                failures.append(f"Row {n}: {label} is missing the SVG figure")
            if '="' in text or "&#176;" in text or "<tspan" in text or "<marker" in text:
                failures.append(f"Row {n}: {label} breaks the SVG attribute rules")
            if text.count("$") % 2 != 0 or "$$" in text:
                failures.append(f"Row {n}: {label} has unbalanced LaTeX")

        if "#\n" not in row[4]:
            failures.append(f"Row {n}: question is missing the bilingual separator")
        if "#\n" not in row[16]:
            failures.append(f"Row {n}: solution is missing the bilingual separator")
        if "is the answer.<br>" not in row[16]:
            failures.append(f"Row {n}: English solution ending is invalid")
        if "is the answer.<br>" not in row[16].replace('$m\\angle CBD', '').replace('$\\angle CBD', ''):
            pass
        mrt = row[16].split('#\n', 1)[1]
        if "is the answer.<br>" in mrt:  # shouldn't happen
            pass
        if "हे उत्तर.<br>" not in mrt:
            failures.append(f"Row {n}: Marathi solution ending is invalid")
        if "Step 1" in row[16] or "टप्पा" in row[16]:
            failures.append(f"Row {n}: solution must not contain step labels")

        correct = parse_degree(row[5])
        wrong_values = [parse_degree(row[s]) for s in (9, 10, 11)]
        if correct in wrong_values:
            failures.append(f"Row {n}: a wrong option duplicates the correct answer")
        if len(set(wrong_values)) != 3:
            failures.append(f"Row {n}: wrong options are not distinct")
        if not all(1 <= v <= 359 for v in wrong_values):
            failures.append(f"Row {n}: wrong options out of valid range")

    if failures:
        print("VERIFICATION FAILED:")
        for item in failures[:20]:
            print(f"  - {item}")
    else:
        print(f"VERIFICATION PASSED: {len(data_rows)}/50 rows satisfy every rule.")

    return not failures


def main():
    rows = build_rows()
    ok = run_verification(rows)
    save_excel(rows)
    generate_preview_gallery(rows)
    if not ok:
        raise SystemExit("Verification failed, review the report above.")


if __name__ == "__main__":
    main()
