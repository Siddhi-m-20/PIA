import math
import random
from pathlib import Path
import xlsxwriter

CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "0403030103",
    "variation_number": "133",
    "assign_no": 11,
    "your_name": "Siddhi_Manjarekar",
    "total_questions": 50,
    "time_in_seconds": 120,
    "difficulty": 1,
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
    p1x, p1y = pt(tip_x, tip_y, 7, deg + 180 + 25)
    p2x, p2y = pt(tip_x, tip_y, 7, deg + 180 - 25)
    return f"<polygon points='{tip_x:.1f},{tip_y:.1f} {p1x:.1f},{p1y:.1f} {p2x:.1f},{p2y:.1f}' fill='black'/>"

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

def generate_intersecting_lines_svg(p1, p2, q1, q2, int_p, given_deg, rot_deg):
    ox, oy = 225, 190
    l_ray = 120
    supp_deg = 180 - given_deg

    dir_p1 = rot_deg
    dir_p2 = rot_deg + 180
    dir_q1 = rot_deg + given_deg
    dir_q2 = rot_deg + given_deg + 180

    p1x, p1y = pt(ox, oy, l_ray, dir_p1)
    p2x, p2y = pt(ox, oy, l_ray, dir_p2)
    q1x, q1y = pt(ox, oy, l_ray, dir_q1)
    q2x, q2y = pt(ox, oy, l_ray, dir_q2)

    p1_lbl_x, p1_lbl_y = pt(ox, oy, 150, dir_p1)
    p2_lbl_x, p2_lbl_y = pt(ox, oy, 150, dir_p2)
    q1_lbl_x, q1_lbl_y = pt(ox, oy, 150, dir_q1)
    q2_lbl_x, q2_lbl_y = pt(ox, oy, 150, dir_q2)

    int_lbl_x, int_lbl_y = pt(ox, oy, 28, rot_deg + 180 + given_deg / 2)

    arc_d = _arc_path(ox, oy, 38, dir_p1, dir_q1)
    arc_lbl_x, arc_lbl_y = pt(ox, oy, 60, rot_deg + given_deg / 2)

    arc_find1_d = _arc_path(ox, oy, 38, dir_q2, dir_p1)
    find1_mid = dir_q2 + supp_deg / 2
    find1_lbl_x, find1_lbl_y = pt(ox, oy, 60, find1_mid)

    arc_find2_d = _arc_path(ox, oy, 38, dir_p2, dir_q2)
    find2_mid = dir_p2 + given_deg / 2
    find2_lbl_x, find2_lbl_y = pt(ox, oy, 60, find2_mid)

    halo = "fill='black' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'"

    svg = (
        f"<svg width='450' height='400' viewBox='0 0 450 400' xmlns='http://www.w3.org/2000/svg'>"
        f"<line x1='{p2x:.1f}' y1='{p2y:.1f}' x2='{p1x:.1f}' y2='{p1y:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{q2x:.1f}' y1='{q2y:.1f}' x2='{q1x:.1f}' y2='{q1y:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<path d='{arc_d}' fill='none' stroke='black' stroke-width='1.2'/>"
        f"<path d='{arc_find1_d}' fill='none' stroke='black' stroke-width='1.2' stroke-dasharray='4,3'/>"
        f"<path d='{arc_find2_d}' fill='none' stroke='black' stroke-width='1.2' stroke-dasharray='4,3'/>"
        f"{arrowhead_polygon_svg(p1x, p1y, dir_p1)}"
        f"{arrowhead_polygon_svg(p2x, p2y, dir_p2)}"
        f"{arrowhead_polygon_svg(q1x, q1y, dir_q1)}"
        f"{arrowhead_polygon_svg(q2x, q2y, dir_q2)}"
        f"<circle cx='{ox:.1f}' cy='{oy:.1f}' r='1.8' fill='black'/>"
        f"<text x='{int_lbl_x:.1f}' y='{int_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{int_p}</text>"
        f"<text x='{p1_lbl_x:.1f}' y='{p1_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{p1}</text>"
        f"<text x='{p2_lbl_x:.1f}' y='{p2_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{p2}</text>"
        f"<text x='{q1_lbl_x:.1f}' y='{q1_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{q1}</text>"
        f"<text x='{q2_lbl_x:.1f}' y='{q2_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{q2}</text>"
        f"<text x='{arc_lbl_x:.1f}' y='{arc_lbl_y+4:.1f}' font-size='13' font-weight='bold' text-anchor='middle' {halo}>{given_deg}°</text>"
        f"<text x='{find1_lbl_x:.1f}' y='{find1_lbl_y+4:.1f}' font-size='13' font-weight='bold' text-anchor='middle' {halo}>{supp_deg}°</text>"
        f"<text x='{find2_lbl_x:.1f}' y='{find2_lbl_y+4:.1f}' font-size='13' font-weight='bold' text-anchor='middle' {halo}>{given_deg}°</text>"
        f"</svg><br>"
    )
    return svg


def generate_row_data(i):
    letter_sets = [
        ("A", "B", "C", "D", "M"),
        ("P", "Q", "R", "S", "O"),
        ("W", "X", "Y", "Z", "K"),
        ("E", "F", "G", "H", "P"),
        ("K", "L", "M", "N", "R"),
        ("S", "T", "U", "V", "X"),
        ("A", "B", "P", "Q", "N"),
        ("C", "D", "E", "F", "O"),
        ("Q", "R", "S", "T", "M"),
        ("W", "X", "U", "V", "P"),
    ]

    set_idx = (i - 1) % len(letter_sets)
    p1, p2, q1, q2, int_p = letter_sets[set_idx]

    given_deg_options = [
        72, 35, 42, 48, 52, 58, 62, 65, 68, 75,
        78, 80, 82, 85, 88, 95, 102, 105, 108, 112,
        115, 120, 124, 128, 132, 135, 138, 142, 145, 150,
        40, 44, 46, 50, 54, 56, 60, 64, 66, 70,
        74, 76, 84, 86, 92, 98, 104, 110, 118, 122
    ]
    given_deg = given_deg_options[i - 1]
    supp_deg = 180 - given_deg

    rot_deg = ((i - 1) * 23 + 15) % 360

    svg_code = generate_intersecting_lines_svg(p1, p2, q1, q2, int_p, given_deg, rot_deg)

    q_text = (
        f"Two lines ${p1}{p2}$ and ${q1}{q2}$ are intersecting each other at point ${int_p}$. If $\\angle {p1}{int_p}{q1} = {given_deg}^o$, what will be the <b>respective</b> measure of $\\angle {p1}{int_p}{q2}$ and $\\angle {p2}{int_p}{q2}$?<br>#"
        f"जर रेषा ${p1}{p2}$ आणि ${q1}{q2}$ या एकमेकींना बिंदू ${int_p}$ मध्ये छेदित असतील आणि $\\angle {p1}{int_p}{q1} = {given_deg}^o$ असेल, तर $\\angle {p1}{int_p}{q2}$ आणि $\\angle {p2}{int_p}{q2}$ चे माप <b>अनुक्रमे</b> किती असेल?<br>"
    )

    correct_ans = f"${supp_deg}^o$ and ${given_deg}^o$.<br>#${supp_deg}^o$ आणि ${given_deg}^o$.<br>"

    rng = random.Random(i * 997 + 101)

    cand_swapped = f"${given_deg}^o$ and ${supp_deg}^o$.<br>#${given_deg}^o$ आणि ${supp_deg}^o$.<br>"

    g_other1 = (given_deg + 20) % 180 if (given_deg + 20) % 180 not in (0, supp_deg, given_deg) else (given_deg + 35) % 180
    cand_given_other1 = f"${given_deg}^o$ and ${g_other1}^o$.<br>#${given_deg}^o$ आणि ${g_other1}^o$.<br>"

    g_other2 = (supp_deg + 15) % 180 if (supp_deg + 15) % 180 not in (0, supp_deg, given_deg) else (supp_deg + 25) % 180
    cand_given_other2 = f"${g_other2}^o$ and ${given_deg}^o$.<br>#${g_other2}^o$ आणि ${given_deg}^o$.<br>"

    s_other1 = (supp_deg - 20) % 180 if (supp_deg - 20) % 180 not in (0, given_deg, supp_deg) else (supp_deg - 35) % 180
    if s_other1 <= 0:
        s_other1 = 45
    cand_supp_other1 = f"${supp_deg}^o$ and ${s_other1}^o$.<br>#${supp_deg}^o$ आणि ${s_other1}^o$.<br>"

    s_other2 = (given_deg + 15) % 180 if (given_deg + 15) % 180 not in (0, given_deg, supp_deg) else (given_deg + 25) % 180
    cand_supp_other2 = f"${s_other2}^o$ and ${supp_deg}^o$.<br>#${s_other2}^o$ आणि ${supp_deg}^o$.<br>"

    off1_a = (supp_deg + 10) % 180 if (supp_deg + 10) % 180 != 0 else 100
    off1_b = (given_deg - 10) % 180 if (given_deg - 10) % 180 != 0 else 80
    if off1_a == off1_b:
        off1_b = (off1_b + 15) % 180
    cand_off1 = f"${off1_a}^o$ and ${off1_b}^o$.<br>#${off1_a}^o$ आणि ${off1_b}^o$.<br>"

    off2_a = (supp_deg - 10) % 180 if (supp_deg - 10) % 180 != 0 else 80
    off2_b = (given_deg + 10) % 180 if (given_deg + 10) % 180 != 0 else 100
    if off2_a == off2_b:
        off2_b = (off2_b + 15) % 180
    cand_off2 = f"${off2_a}^o$ and ${off2_b}^o$.<br>#${off2_a}^o$ आणि ${off2_b}^o$.<br>"

    wa_other_candidates = [cand_given_other1, cand_given_other2, cand_supp_other1, cand_supp_other2, cand_off1, cand_off2]
    wa_filtered = []
    for c in wa_other_candidates:
        if c != correct_ans and c != cand_swapped and c not in wa_filtered:
            wa_filtered.append(c)

    other_two = rng.sample(wa_filtered, 2)
    selected_wa = [cand_swapped] + other_two
    rng.shuffle(selected_wa)
    wa1, wa2, wa3 = selected_wa[0], selected_wa[1], selected_wa[2]

    sol_en = (
        f"Ans : ${supp_deg}^o$ and ${given_deg}^o$<br>\n"
        f"We will draw a figure showing two intersecting line ${p1}{p2}$ and ${q1}{q2}$ intersecting in point ${int_p}$ as shown below.<br>\n"
        f"{svg_code}"
        f"From the figure, we can understand that,<br>\n"
        f"$i)$ Pair $\\angle {p1}{int_p}{q1}$ and $\\angle {p1}{int_p}{q2}$ forms a linear pair of angles, and<br>\n"
        f"Hence, $\\angle {p1}{int_p}{q1} + \\angle {p1}{int_p}{q2} = 180^o . . . .  (1)$<br>\n"
        f"$ii) \\angle {p1}{int_p}{q1}$ and $\\angle {p2}{int_p}{q2}$ are opposite angles of each other.<br>\n"
        f"And, $\\angle {q1}{int_p}{p2}$ and $\\angle {q2}{int_p}{p1}$ are also opposite angles of each other.<br>\n"
        f"Hence $\\angle {p1}{int_p}{q1} =\\angle {p2}{int_p}{q2}$ and $\\angle {q1}{int_p}{p2} = \\angle {p1}{int_p}{q2} . . . . . (2)$<br>\n"
        f"But, $\\angle {p1}{int_p}{q1} = {given_deg}^o$ as given.<br>\n"
        f"By putting the value of $\\angle {p1}{int_p}{q1} = {given_deg}^o$ in $(1)$, we get,<br>\n"
        f"${given_deg} + \\angle {p1}{int_p}{q2} = 180^o$<br>\n"
        f"$\\therefore \\angle {p1}{int_p}{q2} = (180-{given_deg})^o= {supp_deg}^o . . . . (3)$<br>\n"
        f"Since,  $\\angle {p1}{int_p}{q1} =\\angle {p2}{int_p}{q2}$ from $(2)$ and $\\angle {p1}{int_p}{q1} = {given_deg}^o$.<br>\n"
        f"$\\therefore \\angle {p2}{int_p}{q2} = {given_deg}^o . . . . . (4)$.<br>\n"
        f"Hence, from $(3)$ and $(4)$, we get, $\\angle {p1}{int_p}{q2} = {supp_deg}^o$ and $\\angle {p2}{int_p}{q2} = {given_deg}^o $.<br>\n"
        f"Therefore, respectively, ${supp_deg}^o$ and ${given_deg}^o$ is the answer.<br>\n"
    )

    sol_mr = (
        f"उत्तर : ${supp_deg}^o$ आणि ${given_deg}^o$.<br>\n"
        f"एकमेकींना छेदणाऱ्या रेषा ${p1}{p2}$ आणि ${q1}{q2}$ त्यांच्या छेदन बिंदू ${int_p}$ सह सोबतच्या आकृतीमध्ये दाखविल्या आहेत.<br>\n"
        f"{svg_code}"
        f"या आकृती वरून आपल्याला हे समजते की,<br>\n"
        f"$i)$ $\\angle {p1}{int_p}{q1}$ आणि $\\angle {p1}{int_p}{q2}$ ही रेषीय कोनांची जोडी आहे <br>\n"
        f"म्हणून, $\\angle {p1}{int_p}{q1} + \\angle {p1}{int_p}{q2} = 180^o . . . .  (1)$<br>\n"
        f"$ii) \\angle {p1}{int_p}{q1}$ आणि $\\angle {p2}{int_p}{q2}$ ही विरुद्ध कोनांची जोडी आहे.<br>\n"
        f"तसेच, $\\angle {q1}{int_p}{p2}$ आणि $\\angle {q2}{int_p}{p1}$ ही सुद्धा विरुद्ध कोनांची जोडी आहे.<br> \n"
        f"म्हणून, $\\angle {p1}{int_p}{q1} =\\angle {p2}{int_p}{q2}$ आणि $\\angle {q1}{int_p}{p2} = \\angle {p1}{int_p}{q2} . . . . . (2)$<br>\n"
        f"परंतु, $\\angle {p1}{int_p}{q1} = {given_deg}^o . . . . . $ दिल्या नुसार.<br>\n"
        f"समीकरण $(1)$ मध्ये, $\\angle {p1}{int_p}{q1} = {given_deg}^o$ ही किंमत ठेवून आपल्याला,<br>\n"
        f"${given_deg} + \\angle {p1}{int_p}{q2} = 180^o$ असे मिळते.<br>\n"
        f"$\\therefore \\angle {p1}{int_p}{q2} = (180-{given_deg})^o= {supp_deg}^o . . . . (3)$<br>\n"
        f"परंतु,  $\\angle {p1}{int_p}{q1} =\\angle {p2}{int_p}{q2}$ समीकरण $(2)$ नुसार आणि $\\angle {p1}{int_p}{q1} = {given_deg}^o$.<br>\n"
        f"$\\therefore \\angle {p2}{int_p}{q2} = {given_deg}^o . . . . . (4)$.<br> \n"
        f"म्हणून $(3)$ आणि $(4)$ नुसार आपल्याला, $\\angle {p1}{int_p}{q2} = {supp_deg}^o$ आणि $\\angle {p2}{int_p}{q2} = {given_deg}^o $ असे मिळते.<br>\n"
        f"म्हणून, अनुक्रमे ${supp_deg}^o$ आणि ${given_deg}^o$ हे उत्तर.<br>\n"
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

    rows = []
    for i in range(1, CONFIG["total_questions"] + 1):
        data = generate_row_data(i)
        row = [None] * len(COLUMNS)
        row[0] = i
        row[1] = "Text"
        row[2] = 1
        row[3] = CONFIG["topic_number"]
        row[4] = data["q_text"]
        row[5] = data["correct_ans"]
        row[6] = None
        row[7] = None
        row[8] = None
        row[9] = data["wa1"]
        row[10] = data["wa2"]
        row[11] = data["wa3"]
        row[12] = CONFIG["time_in_seconds"]
        row[13] = CONFIG["difficulty"]
        row[14] = None
        row[15] = CONFIG["contributor_email"]
        row[16] = data["sol_text"]
        row[17] = None
        row[18] = int(CONFIG["variation_number"])
        rows.append(row)

    excel_path = target_dir / f"Geo_AI_Intern_{CONFIG['topic_number']}_{CONFIG['variation_number']}_{CONFIG['total_questions']}_Assign{CONFIG['assign_no']}_{CONFIG['your_name']}.xlsx"

    wb = xlsxwriter.Workbook(str(excel_path))

    # Sheet 0: Completely empty Instruction sheet
    ws_inst = wb.add_worksheet("Instruction")

    # Sheet 1: Main Questions sheet
    ws_q = wb.add_worksheet("Questions")

    # Cell formats
    fmt_header = wb.add_format({'align': 'left', 'valign': 'top'})
    fmt_general = wb.add_format({'align': 'left', 'valign': 'top', 'text_wrap': True})
    fmt_topic = wb.add_format({'num_format': 49, 'align': 'left', 'valign': 'top', 'text_wrap': True})

    # Header row
    for c_idx, col_name in enumerate(COLUMNS):
        ws_q.write_string(0, c_idx, col_name, fmt_header)

    ws_q.freeze_panes(1, 0)

    # Column widths
    col_widths = {
        "A": 3, "B": 3, "C": 3, "D": 13, "E": 60, "F": 15,
        "G": 2, "H": 2, "I": 2, "J": 15, "K": 15, "L": 15,
        "M": 5, "N": 3, "O": 3, "P": 5, "Q": 75, "R": 3, "S": 10,
    }
    for col_letter, width in col_widths.items():
        if col_letter == "D":
            ws_q.set_column(f"{col_letter}:{col_letter}", width, fmt_topic)
        else:
            ws_q.set_column(f"{col_letter}:{col_letter}", width)

    # Write data rows
    for r_idx, r_data in enumerate(rows, start=1):
        for c_idx, val in enumerate(r_data):
            if val is None:
                continue
            if c_idx == 3:
                ws_q.write_string(r_idx, c_idx, str(val), fmt_topic)
            elif isinstance(val, (int, float)) and not isinstance(val, bool):
                ws_q.write_number(r_idx, c_idx, val, fmt_general)
            else:
                ws_q.write_string(r_idx, c_idx, str(val), fmt_general)

    # Marker row at Excel row 52 (zero-based index 51)
    marker_row = ['****', None, None, '****'] + [None] * 17
    for c_idx, val in enumerate(marker_row):
        if val is None:
            continue
        ws_q.write_string(51, c_idx, val, fmt_general)

    # Set Questions as the active tab
    ws_q.activate()

    wb.close()
    print(f"Excel workbook successfully created at: {excel_path}")

if __name__ == "__main__":
    main()
