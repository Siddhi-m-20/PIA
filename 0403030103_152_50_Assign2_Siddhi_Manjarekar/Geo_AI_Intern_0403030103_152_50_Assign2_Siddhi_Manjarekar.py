import random
import string
import math
import os
import xlsxwriter

CONFIG = {
    "contributor_email": 'siddhimanjarekar274@gmail.com',
    "topic_number": '0403030103',
    "variation_number": '152',
    "assign_no": 2,
    "your_name": 'Siddhi_Manjarekar',
    "total_questions": 50,
    "question_types": ['Text'],
    "answer_type": '1',
    "question_formats": [
        "$\\angle {p1}{v}{p2} = {angle1}^\\circ$.<br>Which of the following angles can form a linear pair with $\\angle {p1}{v}{p2}$?<br>#\n$\\angle {p1}{v}{p2} = {angle1}^\\circ$.<br>खाली दिलेल्यांपैकी कोणता कोन $\\angle {p1}{v}{p2}$ बरोबर रेषीय जोडी तयार करू शकेल?<br>"
    ],
    "time_in_seconds": '120',
    "DoD": '2',
    "append_marker": True,
    "variety": '50',
}

COLUMNS = [
    'Sr. No', 'Question Type', 'Answer Type', 'Topic Number', 'Question (Text Only)',
    'Correct Answer 1', 'Correct Answer 2', 'Correct Answer 3', 'Correct Answer 4',
    'Wrong Answer 1', 'Wrong Answer 2', 'Wrong Answer 3', 'Time in seconds',
    'Difficulty Level', 'Question (Image/ Audio/ Video)', "Contributor's Registered mailId",
    'Solution (Text Only)', 'Solution (Image/ Audio/ Video)', 'Variation Number'
]

def pick_question_type(types):
    if not types:
        return "Text"
    return random.choice(types)

def get_letters():
    pool = [c for c in string.ascii_uppercase if c != 'I' and c != 'O']
    letters = random.sample(pool, 4)
    # Sort first three to ensure alphabetical sides
    main_angle_letters = sorted(letters[:3])
    p1, v, p2 = main_angle_letters
    p_new = letters[3]
    return p1, v, p2, p_new

def generate_wrong_options(angle1, angle2, p1, v, p2, p_new):
    correct_name = f"\\angle {p_new}{v}{p2}"

    # 1. Correct name, wrong value (given angle value)
    wa1 = f"${correct_name} = {angle1}^\\circ$.<br>"

    # 2. Wrong name (wrong vertex), correct value -- the "confusing" option
    wa2 = f"$\\angle {p1}{p_new}{p2} = {angle2}^\\circ$.<br>"

    # 3. Wrong name (random letters), random value
    other_letters = [c for c in string.ascii_uppercase if c not in [p1, v, p2, p_new]]
    rl1, rl2, rl3 = random.sample(other_letters, 3)
    random_angle = random.choice([a for a in range(30, 150) if a not in (angle1, angle2)])
    wa3 = f"$\\angle {rl1}{rl2}{rl3} = {random_angle}^\\circ$.<br>"

    options = [wa1, wa2, wa3]
    random.shuffle(options)
    return options

# ---------------------------------------------------------------------------
# Figure generation
# ---------------------------------------------------------------------------
def get_arrowhead(x1, y1, x2, y2, size=7.0, fill='black'):
    dx, dy = x2 - x1, y2 - y1
    L = math.hypot(dx, dy)
    if L == 0:
        return ""
    ux, uy = dx / L, dy / L
    perp_x, perp_y = -uy, ux
    px = x2 - size * ux
    py = y2 - size * uy
    p1 = (x2, y2)
    p2 = (px + perp_x * (size * 0.45), py + perp_y * (size * 0.45))
    p3 = (px - perp_x * (size * 0.45), py - perp_y * (size * 0.45))
    return f"<polygon points='{p1[0]:.1f},{p1[1]:.1f} {p2[0]:.1f},{p2[1]:.1f} {p3[0]:.1f},{p3[1]:.1f}' fill='{fill}'/>"

def _pt(cx, cy, r, deg):
    rad = math.radians(deg)
    return cx + r * math.cos(rad), cy - r * math.sin(rad)

def _arc_path(cx, cy, r, deg1, deg2):
    x1, y1 = _pt(cx, cy, r, deg1)
    x2, y2 = _pt(cx, cy, r, deg2)
    return f"M {x1:.1f} {y1:.1f} A {r} {r} 0 0 0 {x2:.1f} {y2:.1f}"

def make_fig1_svg(angle1, angle2, p1, v, p2, p_new):
    """Correct linear pair: straight line p1-v-p_new with common arm v-p2 in 300x220 canvas."""
    cx, cy = 150.0, 160.0
    line_x1, line_x2 = 30.0, 270.0
    dot1_x, dot_new_x = 55.0, 245.0
    L = 105.0

    p2_tip = _pt(cx, cy, L, 180 - angle1)
    p2_dot = _pt(cx, cy, 82.0, 180 - angle1)
    p2_lbl = _pt(cx, cy, 88.0, 180 - angle1 + (12 if angle1 > 90 else -12))

    arc1 = _arc_path(cx, cy, 40.0, 180 - angle1, 180)
    arc2 = _arc_path(cx, cy, 55.0, 0, 180 - angle1)

    lab1 = _pt(cx, cy, 62.0, 180 - angle1 / 2)
    lab2 = _pt(cx, cy, 75.0, (180 - angle1) / 2)

    arr_left = get_arrowhead(cx, cy, line_x1, cy)
    arr_right = get_arrowhead(cx, cy, line_x2, cy)
    arr_ray = get_arrowhead(cx, cy, p2_tip[0], p2_tip[1])

    svg = (
        f"<svg viewBox='0 0 300 220' xmlns='http://www.w3.org/2000/svg' width='330' height='242'>"
        f"<line x1='{line_x1:.1f}' y1='{cy:.1f}' x2='{line_x2:.1f}' y2='{cy:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{arr_left}"
        f"{arr_right}"
        f"<line x1='{cx:.1f}' y1='{cy:.1f}' x2='{p2_tip[0]:.1f}' y2='{p2_tip[1]:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{arr_ray}"
        f"<path d='{arc1}' fill='none' stroke='black' stroke-width='1.2'/>"
        f"<path d='{arc2}' fill='none' stroke='black' stroke-width='1.2'/>"
        f"<circle cx='{dot1_x:.1f}' cy='{cy:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{cx:.1f}' cy='{cy:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{dot_new_x:.1f}' cy='{cy:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{p2_dot[0]:.1f}' cy='{p2_dot[1]:.1f}' r='1.8' fill='black'/>"
        f"<text x='{dot1_x:.1f}' y='{cy + 18.0:.1f}' font-size='15' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{p1}</text>"
        f"<text x='{cx:.1f}' y='{cy + 18.0:.1f}' font-size='15' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{v}</text>"
        f"<text x='{dot_new_x:.1f}' y='{cy + 18.0:.1f}' font-size='15' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{p_new}</text>"
        f"<text x='{p2_lbl[0]:.1f}' y='{p2_lbl[1]+4:.1f}' font-size='15' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{p2}</text>"
        f"<text x='{lab1[0]:.1f}' y='{lab1[1]+4:.1f}' font-size='13' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{angle1}°</text>"
        f"<text x='{lab2[0]:.1f}' y='{lab2[1]+4:.1f}' font-size='13' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{angle2}°</text>"
        f"</svg><br>"
    )
    return svg

def make_fig2_svg(angle1, angle2, p1, v, p2, p_new):
    """Draws angle1 (p1-v-p2) and angle2 (p1-p_new-p2) separately side-by-side with equal large dimensions and arrowheads in 470x220 canvas."""
    L = 105.0

    # Diagram 1: Angle 1 (p1-v-p2)
    cx1, cy1 = 135.0, 175.0
    tip1_1 = (cx1 - L, float(cy1))
    dot1_1 = (cx1 - 82.0, float(cy1))
    tip1_2 = _pt(cx1, cy1, L, 180 - angle1)
    dot1_2 = _pt(cx1, cy1, 82.0, 180 - angle1)
    lbl1_2 = _pt(cx1, cy1, 88.0, 180 - angle1 + (12 if angle1 > 90 else -12))

    arc1 = _arc_path(cx1, cy1, 40.0, 180 - angle1, 180)
    lab1 = _pt(cx1, cy1, 62.0, 180 - angle1 / 2)

    arr1_1 = get_arrowhead(cx1, cy1, tip1_1[0], tip1_1[1])
    arr1_2 = get_arrowhead(cx1, cy1, tip1_2[0], tip1_2[1])

    # Diagram 2: Angle 2 (p1-p_new-p2) with vertex at bottom, symmetrical V-shape
    cx2, cy2 = 345.0, 175.0
    half = angle2 / 2.0
    tip2_1 = _pt(cx2, cy2, L, 90.0 + half)
    dot2_1 = _pt(cx2, cy2, 82.0, 90.0 + half)
    lbl2_1 = _pt(cx2, cy2, 88.0, 90.0 + half + 12.0)

    tip2_2 = _pt(cx2, cy2, L, 90.0 - half)
    dot2_2 = _pt(cx2, cy2, 82.0, 90.0 - half)
    lbl2_2 = _pt(cx2, cy2, 88.0, 90.0 - half - 12.0)

    arc2 = _arc_path(cx2, cy2, 45.0, 90.0 - half, 90.0 + half)
    lab2 = _pt(cx2, cy2, 65.0, 90.0)

    arr2_1 = get_arrowhead(cx2, cy2, tip2_1[0], tip2_1[1])
    arr2_2 = get_arrowhead(cx2, cy2, tip2_2[0], tip2_2[1])

    svg = (
        f"<svg viewBox='0 0 470 220' xmlns='http://www.w3.org/2000/svg' width='470' height='220'>"
        # Diagram 1 elements
        f"<line x1='{cx1:.1f}' y1='{cy1:.1f}' x2='{tip1_1[0]:.1f}' y2='{tip1_1[1]:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{arr1_1}"
        f"<line x1='{cx1:.1f}' y1='{cy1:.1f}' x2='{tip1_2[0]:.1f}' y2='{tip1_2[1]:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{arr1_2}"
        f"<path d='{arc1}' fill='none' stroke='black' stroke-width='1.2'/>"
        f"<circle cx='{dot1_1[0]:.1f}' cy='{cy1:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{cx1:.1f}' cy='{cy1:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{dot1_2[0]:.1f}' cy='{dot1_2[1]:.1f}' r='1.8' fill='black'/>"
        f"<text x='{dot1_1[0]:.1f}' y='{cy1 + 18.0:.1f}' font-size='15' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{p1}</text>"
        f"<text x='{cx1:.1f}' y='{cy1 + 18.0:.1f}' font-size='15' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{v}</text>"
        f"<text x='{lbl1_2[0]:.1f}' y='{lbl1_2[1]+4:.1f}' font-size='15' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{p2}</text>"
        f"<text x='{lab1[0]:.1f}' y='{lab1[1]+4:.1f}' font-size='13' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{angle1}°</text>"
        # Diagram 2 elements
        f"<line x1='{cx2:.1f}' y1='{cy2:.1f}' x2='{tip2_1[0]:.1f}' y2='{tip2_1[1]:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{arr2_1}"
        f"<line x1='{cx2:.1f}' y1='{cy2:.1f}' x2='{tip2_2[0]:.1f}' y2='{tip2_2[1]:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{arr2_2}"
        f"<path d='{arc2}' fill='none' stroke='black' stroke-width='1.2'/>"
        f"<circle cx='{cx2:.1f}' cy='{cy2:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{dot2_1[0]:.1f}' cy='{dot2_1[1]:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{dot2_2[0]:.1f}' cy='{dot2_2[1]:.1f}' r='1.8' fill='black'/>"
        f"<text x='{cx2:.1f}' y='{cy2 + 18.0:.1f}' font-size='15' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{p_new}</text>"
        f"<text x='{lbl2_1[0]:.1f}' y='{lbl2_1[1]+4:.1f}' font-size='15' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{p1}</text>"
        f"<text x='{lbl2_2[0]:.1f}' y='{lbl2_2[1]+4:.1f}' font-size='15' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{p2}</text>"
        f"<text x='{lab2[0]:.1f}' y='{lab2[1]+4:.1f}' font-size='13' font-weight='normal' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{angle2}°</text>"
        f"</svg><br>"
    )
    return svg

def generate_solution(angle1, angle2, p1, v, p2, p_new):
    ang1_name = f"\\angle {p1}{v}{p2}"
    ang2_name = f"\\angle {p_new}{v}{p2}"
    confusing_name = f"\\angle {p1}{p_new}{p2}"
    side1 = f"{p1}{v}"
    side2 = f"{v}{p2}"
    side_common = f"{v}{p2}"

    fig1_tag = make_fig1_svg(angle1, angle2, p1, v, p2, p_new)
    fig2_tag = make_fig2_svg(angle1, angle2, p1, v, p2, p_new)

    english = (
        f"Ans: ${ang2_name} = {angle2}^\\circ$.<br>"
        f"We know that, for any two angles to form a linear pair, they must be adjacent angles and the sum of their measures must be $180^\\circ$.<br>"
        f"Accordingly, for any angle to form a linear pair with ${ang1_name} = {angle1}^\\circ$, it must satisfy two conditions:<br>"
        f"1) It must share a common side (either ${side1}$ or ${side2}$) with ${ang1_name}$.<br>"
        f"2) Its measure must be $180^\\circ - {angle1}^\\circ = {angle2}^\\circ$.<br>"
        f"Only ${ang2_name} = {angle2}^\\circ$ satisfies both of these conditions simultaneously, refer fig. $(i)$, because it shares the common side ${side_common}$ and has the correct measure of ${angle2}^\\circ$.<br>"
        f"{fig1_tag} Fig. (i)<br>"
        f"<b>Note : Though ${confusing_name} = {angle2}^\\circ$, it does not form a linear pair of angles with given ${ang1_name}$. Refer Fig $(ii)$. As required, they do not have a common side.</b><br>"
        f"{fig2_tag} Fig. (ii)<br>"
        f"Other options do not satisfy both conditions simultaneously.<br>"
        f"Hence, ${ang2_name} = {angle2}^\\circ$ is the answer.<br>"
    )

    marathi = (
        f"उत्तर: ${ang2_name} = {angle2}^\\circ$.<br>"
        f"आपल्याला हे माहिती आहे की, कोणत्याही दोन कोनांची जोडी रेषीय जोडी असण्यासाठी, ते दोन्ही संलग्न कोन असायला हवेत आणि त्यांच्या मापांची बेरीज $180^\\circ$ असायला हवी.<br>"
        f"यानुसार, कोणताही कोन ${ang1_name} = {angle1}^\\circ$ या कोनाशी रेषीय जोडी तयार करण्यासाठी खालील दोन अटी पूर्ण करणे आवश्यक आहे:<br>"
        f"१) त्या कोनाची ${ang1_name}$ बरोबर एक भुजा (की जी ${side1}$ किंवा ${side2}$ असेल) सामाईक असायला हवी.<br>"
        f"२) त्या कोनाचे माप $180^\\circ - {angle1}^\\circ = {angle2}^\\circ$ असायला हवे.<br>"
        f"दिलेल्या पर्यायांपैकी केवळ ${ang2_name} = {angle2}^\\circ$ हाच कोन या दोन्ही अटी एकाच वेळी पूर्ण करतो, आकृती $(i)$ पहा, कारण त्याची आणि ${ang1_name}$ ची एक भुजा ${side_common}$ सामाईक आहे आणि त्याचे माप ${angle2}^\\circ$ आहे.<br>"
        f"{fig1_tag} आकृती (i)<br>"
        f"<b>टीप : जरी ${confusing_name} = {angle2}^\\circ$ असला, तरी सुद्धा हा कोन दिलेल्या ${ang1_name}$ बरोबर रेषीय कोनांची जोडी तयार करू शकत नाही. आकृती $(ii)$ पहा. अटीनुसार त्यांची एक भुजा सामाईक नाही.</b><br>"
        f"{fig2_tag} आकृती (ii)<br>"
        f"इतर पर्यायांपैकी कोणताही कोन या दोन्ही अटी एकाच वेळी पूर्ण करत नाही.<br>"
        f"म्हणून, ${ang2_name} = {angle2}^\\circ$ हे उत्तर आहे.<br>"
    )

    return f"{english}#\n{marathi}"

def build_rows(config):
    rows = []
    total = config.get("total_questions", 50)

    angles = []
    while len(angles) < total:
        angle = random.randint(30, 150)
        if angle != 90 and angle not in angles:
            angles.append(angle)

    for i in range(1, total + 1):
        angle1 = angles[i - 1]
        angle2 = 180 - angle1
        p1, v, p2, p_new = get_letters()

        correct_name = f"\\angle {p_new}{v}{p2}"
        correct_answer = f"${correct_name} = {angle2}^\\circ$."
        wrong_answers = generate_wrong_options(angle1, angle2, p1, v, p2, p_new)

        q_text_format = config["question_formats"][0]
        q_text = q_text_format.format(p1=p1, v=v, p2=p2, angle1=angle1)

        solution_text = generate_solution(angle1, angle2, p1, v, p2, p_new)
        q_type = pick_question_type(config.get("question_types"))

        row = [None] * len(COLUMNS)
        row[0] = i
        row[1] = q_type
        row[2] = int(config.get("answer_type", 1))
        row[3] = str(config.get("topic_number", "0403030103"))
        row[4] = q_text
        row[5] = correct_answer + "<br>"
        row[6] = None
        row[7] = None
        row[8] = None
        row[9] = wrong_answers[0]
        row[10] = wrong_answers[1]
        row[11] = wrong_answers[2]
        row[12] = int(config.get("time_in_seconds", 120))
        row[13] = int(config.get("DoD", 2))
        row[14] = None
        row[15] = str(config.get("contributor_email", ""))
        row[16] = solution_text
        row[17] = None
        row[18] = int(config.get("variation_number", 152))
        rows.append(row)

    if config.get("append_marker"):
        marker_row = ["****"] + [None] * 2 + ["****"] + [None] * (len(COLUMNS) - 4)
        rows.append(marker_row)

    return rows

def save_excel(rows, config):
    assign_no = config.get("assign_no", 2)
    topic_no = str(config.get("topic_number", "0403030103"))
    var_no = config.get("variation_number", "152")
    your_name = config.get("your_name", "Siddhi_Manjarekar")
    variety = config.get("variety", "50")

    filename = f"Geo_AI_Intern_{topic_no}_{var_no}_{variety}_Assign{assign_no}_{your_name}.xlsx"

    wb = xlsxwriter.Workbook(filename)

    # Sheet 0 (Instruction): Completely empty
    ws_inst = wb.add_worksheet("Instruction")

    # Sheet 1 (Questions): Main dataset
    ws_q = wb.add_worksheet("Questions")

    # Formats matching OpenXML specifications
    fmt_header = wb.add_format({
        'bold': True,
        'font_name': 'Calibri',
        'font_size': 11,
        'align': 'left',
        'valign': 'top',
        'text_wrap': False
    })

    fmt_general_wrap = wb.add_format({
        'align': 'left',
        'valign': 'top',
        'text_wrap': True
    })

    fmt_general_nowrap = wb.add_format({
        'align': 'left',
        'valign': 'top',
        'text_wrap': False
    })

    # Text format (built-in format 49 / '@') with applyNumberFormat=1
    fmt_topic = wb.add_format({
        'num_format': 49,
        'align': 'left',
        'valign': 'top',
        'text_wrap': True
    })

    # Set row 0 format (Header Row: Bold & Unwrapped)
    ws_q.set_row(0, None, fmt_header)

    # Write Header row
    for c_idx, col_name in enumerate(COLUMNS):
        ws_q.write(0, c_idx, col_name, fmt_header)

    ws_q.freeze_panes(1, 0)

    # Standard Column Widths & Formatting
    col_widths = {
        'A': 3, 'B': 3, 'C': 3, 'D': 5, 'E': 60, 'F': 15,
        'G': 2, 'H': 2, 'I': 2, 'J': 15, 'K': 15, 'L': 15,
        'M': 5, 'N': 3, 'O': 3, 'P': 5, 'Q': 75, 'R': 3, 'S': 10
    }
    for col_letter, width in col_widths.items():
        c_i = ord(col_letter) - ord('A')
        if c_i < len(COLUMNS):
            if c_i == 3:
                ws_q.set_column(c_i, c_i, width, fmt_topic)
            else:
                ws_q.set_column(c_i, c_i, width, fmt_general_nowrap)

    # Write data rows (wrap_cols = {5, 6, 10, 11, 12, 17} -> Columns E, F, J, K, L, Q)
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
    try:
        wb.close()
        print(f"Successfully generated workbook: {filename}")
        return filename
    except Exception as e:
        print(f"Warning: Could not write file '{filename}'. If it is open in Excel, please close it and re-run. Error: {e}")
        return None

def generate_preview_gallery(rows, config):
    previews_dir = os.path.join(os.path.dirname(__file__), "previews")
    os.makedirs(previews_dir, exist_ok=True)
    assign_no = config.get("assign_no", 2)
    gallery_path = os.path.join(previews_dir, f"gallery_assign{assign_no}.html")

    cards = []
    for row in rows:
        if not row or row[0] == "****":
            continue
        sr = row[0]
        q_full = row[4]
        ans = row[5].replace("<br>", "")
        sol = row[16]

        cards.append(f'''
        <div class="card">
            <div class="card-header">Question #{sr} (Correct Answer: <b>{ans}</b>)</div>
            <div class="card-body">
                <div class="q-content">{q_full}</div>
                <div class="sol-content">
                    <h4>Solution:</h4>
                    <div>{sol}</div>
                </div>
            </div>
        </div>
        ''')

    cards_html = "\n".join(cards)
    html_content = f'''<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Assign {assign_no} Preview Gallery</title>
    <style>
        body {{ font-family: system-ui, -apple-system, sans-serif; background: #f4f6f8; margin: 0; padding: 20px; }}
        h1 {{ text-align: center; color: #1a202c; }}
        .gallery {{ display: flex; flex-direction: column; gap: 20px; max-width: 900px; margin: 0 auto; }}
        .card {{ background: white; border-radius: 8px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); border: 1px solid #e2e8f0; overflow: hidden; }}
        .card-header {{ background: #2b6cb0; color: white; padding: 10px 16px; font-weight: bold; }}
        .card-body {{ padding: 16px; display: flex; flex-direction: column; gap: 12px; }}
        .q-content {{ background: #fafafa; border: 1px dashed #cbd5e0; padding: 12px; border-radius: 6px; text-align: center; }}
        .sol-content {{ background: #edf2f7; padding: 12px; border-radius: 6px; font-size: 14px; line-height: 1.5; }}
        .sol-content h4 {{ margin: 0 0 6px 0; color: #2d3748; }}
        svg {{ display: block; margin: 10px auto; }}
    </style>
</head>
<body>
    <h1>Assign {assign_no} Interactive Visual Gallery</h1>
    <div class="gallery">
        {cards_html}
    </div>
</body>
</html>'''
    with open(gallery_path, "w", encoding="utf-8") as f:
        f.write(html_content)
    print(f"Generated interactive HTML gallery: {gallery_path}")

def main():
    rows = build_rows(CONFIG)
    save_excel(rows, CONFIG)
    generate_preview_gallery(rows, CONFIG)

if __name__ == "__main__":
    main()
