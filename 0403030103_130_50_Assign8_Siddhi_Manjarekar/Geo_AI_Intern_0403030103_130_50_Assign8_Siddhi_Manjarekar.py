import math
from pathlib import Path
import xlsxwriter

CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "0403030103",
    "variation_number": "130",
    "assign_no": 8,
    "your_name": "Siddhi_Manjarekar",
    "total_questions": 50,
    "time_in_seconds": 60,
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
    return f"<path d='M {sx:.1f},{sy:.1f} A {r:.1f},{r:.1f} 0 {large_arc},0 {ex:.1f},{ey:.1f}' fill='none' stroke='black' stroke-width='1.2'/>"

def right_angle_sign(ox, oy, sq_size, dir1, dir2, mark):
    p1x, p1y = pt(ox, oy, sq_size, dir1)
    p2x, p2y = pt(p1x, p1y, sq_size, dir2)
    p3x, p3y = pt(ox, oy, sq_size, dir2)
    path = f"<path d='M {p1x:.1f},{p1y:.1f} L {p2x:.1f},{p2y:.1f} L {p3x:.1f},{p3y:.1f}' fill='none' stroke='black' stroke-width='1.2'/>"
    diff = (dir2 - dir1) % 360
    bisector = dir1 + diff / 2.0
    # Push the symbol outward from the intersection point so quadrants stay clear
    cx_, cy_ = pt(ox, oy, sq_size * 0.72, bisector)
    if mark == 'circle':
        mark_svg = f"<circle cx='{cx_:.1f}' cy='{cy_:.1f}' r='4.9' fill='none' stroke='black' stroke-width='1.4'/>"
    else:
        mark_svg = f"<path d='M {cx_-4.0:.1f},{cy_-4.0:.1f} L {cx_+4.0:.1f},{cy_+4.0:.1f} M {cx_-4.0:.1f},{cy_+4.0:.1f} L {cx_+4.0:.1f},{cy_-4.0:.1f}' stroke='black' stroke-width='1.4'/>"
    return path + mark_svg

def generate_perpendicular_bisector_svg(l_a, l_b, s_c, s_d, p_int, seg_angle_deg):
    ox, oy = 190, 150
    l_seg = 110
    l_line = 120

    dir_d = seg_angle_deg
    dir_c = seg_angle_deg + 180

    dir_a = seg_angle_deg + 90
    dir_b = seg_angle_deg - 90

    cx, cy = pt(ox, oy, l_seg, dir_c)
    dx, dy = pt(ox, oy, l_seg, dir_d)

    ax, ay = pt(ox, oy, l_line, dir_a)
    bx, by = pt(ox, oy, l_line, dir_b)

    c_lbl_x, c_lbl_y = pt(cx, cy, 18, dir_c)
    d_lbl_x, d_lbl_y = pt(dx, dy, 18, dir_d)
    a_lbl_x, a_lbl_y = pt(ax, ay, 18, dir_a)
    b_lbl_x, b_lbl_y = pt(bx, by, 18, dir_b)
    sq_size = 25
    # Place the intersection label just beyond the right-angle sign square
    # (its far corner lies at sqrt(2) * sq_size from the intersection).
    p_lbl_x, p_lbl_y = pt(ox, oy, sq_size * 1.9, seg_angle_deg + 225)
    sign_da = right_angle_sign(ox, oy, sq_size, dir_d, dir_a, 'circle')
    sign_ac = right_angle_sign(ox, oy, sq_size, dir_a, dir_c, 'cross')
    sign_cb = right_angle_sign(ox, oy, sq_size, dir_c, dir_b, 'circle')
    sign_bd = right_angle_sign(ox, oy, sq_size, dir_b, dir_d, 'cross')

    halo = "fill='black' paint-order='stroke' stroke='white' stroke-width='4.5px' stroke-linejoin='round'"

    svg = (
        f"<svg width='380' height='300' viewBox='0 0 380 300' xmlns='http://www.w3.org/2000/svg'>"
        f"<line x1='{cx:.1f}' y1='{cy:.1f}' x2='{dx:.1f}' y2='{dy:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{ax:.1f}' y1='{ay:.1f}' x2='{bx:.1f}' y2='{by:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{sign_da}"
        f"{sign_ac}"
        f"{sign_cb}"
        f"{sign_bd}"
        f"{arrowhead_polygon_svg(ax, ay, dir_a)}"
        f"{arrowhead_polygon_svg(bx, by, dir_b)}"
        f"<circle cx='{cx:.1f}' cy='{cy:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{dx:.1f}' cy='{dy:.1f}' r='1.8' fill='black'/>"
        f"<circle cx='{ox:.1f}' cy='{oy:.1f}' r='1.8' fill='black'/>"
        f"<text x='{p_lbl_x:.1f}' y='{p_lbl_y+6:.1f}' font-size='12' font-weight='bold' text-anchor='middle' {halo}>{p_int}</text>"
        f"<text x='{a_lbl_x:.1f}' y='{a_lbl_y+6:.1f}' font-size='12' font-weight='bold' text-anchor='middle' {halo}>{l_a}</text>"
        f"<text x='{b_lbl_x:.1f}' y='{b_lbl_y+6:.1f}' font-size='12' font-weight='bold' text-anchor='middle' {halo}>{l_b}</text>"
        f"<text x='{c_lbl_x:.1f}' y='{c_lbl_y+6:.1f}' font-size='12' font-weight='bold' text-anchor='middle' {halo}>{s_c}</text>"
        f"<text x='{d_lbl_x:.1f}' y='{d_lbl_y+6:.1f}' font-size='12' font-weight='bold' text-anchor='middle' {halo}>{s_d}</text>"
        f"</svg><br>"
    )
    return svg

def generate_row_data(i):
    letter_sets = [
        ("A", "B", "C", "D", "P"),
        ("P", "Q", "R", "S", "O"),
        ("X", "Y", "W", "Z", "M"),
        ("E", "F", "G", "H", "K"),
        ("K", "L", "M", "N", "P"),
        ("U", "V", "S", "T", "O"),
        ("A", "C", "B", "D", "E"),
        ("L", "M", "P", "Q", "N"),
        ("R", "T", "S", "U", "V"),
        ("F", "G", "H", "J", "I"),
    ]

    set_idx = (i - 1) % len(letter_sets)
    l_a, l_b, s_c, s_d, p_int = letter_sets[set_idx]

    line_ab = f"{l_a}{l_b}"
    seg_cd = f"{s_c}{s_d}"

    ang1_a = f"{l_a}{p_int}{s_c}"
    ang1_b = f"{l_b}{p_int}{s_d}"

    ang2_a = f"{l_a}{p_int}{s_d}"
    ang2_b = f"{l_b}{p_int}{s_c}"

    seg_angles = [0, 15, 30, 45, 60, -15, -30, -45, 10, -20]
    seg_angle_deg = seg_angles[(i - 1) % len(seg_angles)]

    svg_code = generate_perpendicular_bisector_svg(l_a, l_b, s_c, s_d, p_int, seg_angle_deg)

    q_text = (
        f"If line ${line_ab}$ is a perpendicular bisector of line segment ${seg_cd}$, "
        f"the number of pairs of opposite angles formed are ____.<br>#"
        f"जर रेषा ${line_ab}$ ही रेषाखंड ${seg_cd}$ ची लंब दुभाजक असेल तर छेदन बिंदूपाशी आपल्याला "
        f"विरुद्ध कोनांच्या  _______ जोड्या मिळतात.<br>"
    )

    correct_ans = "$2$.<br>"

    wrong_options_pool = [
        "$1$.<br>",
        "$3$.<br>",
        "$4$.<br>",
        "$0$.<br>",
        "$6$.<br>",
    ]

    w_idx1 = (i - 1) % len(wrong_options_pool)
    w_idx2 = (i + 1) % len(wrong_options_pool)
    w_idx3 = (i + 3) % len(wrong_options_pool)

    wa1 = wrong_options_pool[w_idx1]
    wa2 = wrong_options_pool[w_idx2]
    wa3 = wrong_options_pool[w_idx3]

    sol_en = (
        f"Ans : $2$.<br>\n"
        f"Let us consider line segment ${seg_cd}$ and its perpendicular bisector ${line_ab}$ as shown in the figure.<br>\n"
        f"{svg_code}"
        f"Though, the line ${line_ab}$ is perpendicular bisector of line segment ${seg_cd}$, still, we can see them as two intersecting lines, intersecting in point ${p_int}$.<br>\n"
        f"We will select following pairs of angles as,<br>\n"
        f"$\\angle {ang1_a}$ and $\\angle {ang1_b}$,<br>\n"
        f"$\\angle {ang2_a}$ and $\\angle {ang2_b}$<br>\n"
        f"Both these pairs are forming pairs of opposite angles.<br>\n"
        f"Only $2$ such pairs of opposite angles are possible. No more such pairs can be selected.<br>\n"
        f"Hence, $2$ is the answer.<br>\n"
    )

    sol_mr = (
        f"उत्तर : $2$.<br>\n"
        f"आकृतीमध्ये दाखविल्यानुसार, आपण रेषाखंड ${seg_cd}$ आणि त्याची लंब दुभाजक रेषा ${line_ab}$ विचारात घेऊ.<br>\n"
        f"{svg_code}"
        f"रेषा ${line_ab}$ ही जरी रेषाखंड ${seg_cd}$ ची लंब दुभाजक असली तरीही, आपण या दोन रेषांकडे एकमेकींना ${p_int}$ या बिंदूत छेदणाऱ्या रेषा असे पाहू शकतो.<br>\n"
        f"यातून आपण खालील कोनांच्या जोड्या निवडू.<br>\n"
        f"$\\angle {ang1_a}$ आणि $\\angle {ang1_b}$,<br>\n"
        f"$\\angle {ang2_a}$ आणि $\\angle {ang2_b}$<br>\n"
        f"या दोन्ही विरुद्ध कोनांच्या जोड्या आहेत.<br>\n"
        f"अशा फक्त $2$ च जोड्या तयार होऊ शकतात. याशिवाय वेगळी विरुद्ध कोनांची जोडी निवडता येऊ शकत नाही.<br>\n"
        f"म्हणून, $2$ हे उत्तर.<br>"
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
    temp_excel_path = target_dir / "temp_output.xlsx"

    wb = xlsxwriter.Workbook(temp_excel_path)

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
    import shutil
    shutil.copy2(temp_excel_path, str(excel_path))
    import os
    os.remove(temp_excel_path)
    print(f"Excel workbook successfully created at: {excel_path}")

if __name__ == "__main__":
    main()
