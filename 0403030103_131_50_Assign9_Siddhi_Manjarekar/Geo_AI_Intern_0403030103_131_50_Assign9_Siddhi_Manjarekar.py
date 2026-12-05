import math
from pathlib import Path
import xlsxwriter

CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "0403030103",
    "variation_number": "131",
    "assign_no": 9,
    "your_name": "Siddhi_Manjarekar",
    "total_questions": 50,
    "time_in_seconds": 90,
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

def generate_intersecting_lines_angle_svg(l1_a, l1_b, l2_c, l2_d, p_int, given_deg, rot_deg):
    ox, oy = 190, 150
    l_ray = 120

    dir_b = rot_deg
    dir_a = rot_deg + 180
    dir_c = rot_deg + given_deg
    dir_d = rot_deg + given_deg + 180

    ax, ay = pt(ox, oy, l_ray, dir_a)
    bx, by = pt(ox, oy, l_ray, dir_b)
    cx, cy = pt(ox, oy, l_ray, dir_c)
    dx, dy = pt(ox, oy, l_ray, dir_d)

    a_lbl_x, a_lbl_y = pt(ax, ay, 20, dir_a)
    b_lbl_x, b_lbl_y = pt(bx, by, 20, dir_b)
    c_lbl_x, c_lbl_y = pt(cx, cy, 20, dir_c)
    d_lbl_x, d_lbl_y = pt(dx, dy, 20, dir_d)

    p_lbl_x, p_lbl_y = pt(ox, oy, 32, rot_deg + given_deg / 2 + 180)

    arc_d = _arc_path(ox, oy, 32, dir_b, dir_c)
    arc_lbl_x, arc_lbl_y = pt(ox, oy, 48, rot_deg + given_deg / 2)

    target_start = dir_d
    target_end = dir_b
    target_arc_d = _arc_path(ox, oy, 30, target_start, target_end)
    target_arc_d2 = _arc_path(ox, oy, 33, target_start, target_end)

    halo = "fill='black' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'"

    svg = (
        f"<svg width='380' height='300' viewBox='0 0 380 300' xmlns='http://www.w3.org/2000/svg'>"
        f"<line x1='{ax:.1f}' y1='{ay:.1f}' x2='{bx:.1f}' y2='{by:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{cx:.1f}' y1='{cy:.1f}' x2='{dx:.1f}' y2='{dy:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<path d='{arc_d}' fill='none' stroke='black' stroke-width='1.2'/>"
        f"<path d='{target_arc_d}' fill='none' stroke='black' stroke-width='1.2'/>"
        f"<path d='{target_arc_d2}' fill='none' stroke='black' stroke-width='1.2'/>"
        f"{arrowhead_polygon_svg(ax, ay, dir_a)}"
        f"{arrowhead_polygon_svg(bx, by, dir_b)}"
        f"{arrowhead_polygon_svg(cx, cy, dir_c)}"
        f"{arrowhead_polygon_svg(dx, dy, dir_d)}"
        f"<circle cx='{ox:.1f}' cy='{oy:.1f}' r='1.8' fill='black'/>"
        f"<text x='{p_lbl_x:.1f}' y='{p_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{p_int}</text>"
        f"<text x='{a_lbl_x:.1f}' y='{a_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{l1_a}</text>"
        f"<text x='{b_lbl_x:.1f}' y='{b_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{l1_b}</text>"
        f"<text x='{c_lbl_x:.1f}' y='{c_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{l2_c}</text>"
        f"<text x='{d_lbl_x:.1f}' y='{d_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{l2_d}</text>"
        f"<text x='{arc_lbl_x:.1f}' y='{arc_lbl_y+4:.1f}' font-size='13' font-weight='bold' text-anchor='middle' {halo}>{given_deg}°</text>"
        f"</svg><br>"
    )
    return svg

def generate_row_data(i):
    letter_sets = [
        ("A", "B", "C", "D", "M"),
        ("P", "Q", "R", "S", "O"),
        ("X", "Y", "W", "Z", "K"),
        ("E", "F", "G", "H", "P"),
        ("K", "L", "M", "N", "T"),
        ("U", "V", "S", "T", "O"),
        ("A", "C", "B", "D", "E"),
        ("L", "M", "P", "Q", "N"),
        ("R", "T", "S", "U", "V"),
        ("F", "G", "H", "J", "I"),
    ]

    set_idx = (i - 1) % len(letter_sets)
    l1_a, l1_b, l2_c, l2_d, p_int = letter_sets[set_idx]

    line1 = f"{l1_a}{l1_b}"
    line2 = f"{l2_c}{l2_d}"

    given_deg_options = [72, 65, 80, 55, 70, 75, 50, 60, 45, 85, 40, 68, 78, 52, 62, 74, 58, 82, 48, 66]
    given_deg = given_deg_options[(i - 1) % len(given_deg_options)]
    ans_deg = 180 - given_deg

    given_ang = f"{l1_b}{p_int}{l2_c}"
    target_ang = f"{l1_b}{p_int}{l2_d}"

    rot_deg = ((i - 1) * 18) % 360

    svg_code = generate_intersecting_lines_angle_svg(l1_a, l1_b, l2_c, l2_d, p_int, given_deg, rot_deg)

    q_text = (
        f"Two lines ${line1}$ and ${line2}$ are intersecting each other at point ${p_int}$. "
        f"If $\\angle {given_ang} = {given_deg}^\\circ$, what will be the measure of $\\angle {target_ang}$?<br>#"
        f"जर रेषा ${line1}$ आणि ${line2}$ या दोन रेषा एकमेकींना बिंदू ${p_int}$ मध्ये छेदत असतील "
        f"आणि $\\angle {given_ang} = {given_deg}^\\circ$ असेल, तर $\\angle {target_ang}$ चे माप किती असेल?<br>"
    )

    correct_ans = f"${ans_deg}^\\circ$.<br>"

    comp_deg = abs(90 - given_deg)
    wa_pool = [
        f"${given_deg}^\\circ$.<br>",
        f"${comp_deg}^\\circ$.<br>",
        f"${90}^\\circ$.<br>",
        f"${ans_deg - 10}^\\circ$.<br>",
        f"${ans_deg + 10}^\\circ$.<br>",
    ]

    w_idx1 = (i - 1) % len(wa_pool)
    w_idx2 = (i + 1) % len(wa_pool)
    w_idx3 = (i + 3) % len(wa_pool)

    wa1 = wa_pool[w_idx1]
    wa2 = wa_pool[w_idx2]
    wa3 = wa_pool[w_idx3]

    sol_en = (
        f"Ans : ${ans_deg}^\\circ$.<br>\n"
        f"Let us draw a figure showing the details as mentioned in the question.<br>\n"
        f"{svg_code}"
        f"Since, ${line1}$ and ${line2}$ are intersecting lines, $\\angle {given_ang}$ and $\\angle {target_ang}$ form a linear pair of angles.<br>\n"
        f"We know that the sum of the measures of angles in a linear pair is always $180^\\circ$.<br>\n"
        f"Hence, $\\angle {given_ang} + \\angle {target_ang} = 180^\\circ$.<br>\n"
        f"But, as given $\\angle {given_ang} = {given_deg}^\\circ$,<br>\n"
        f"Hence, $\\angle {target_ang} = 180^\\circ - {given_deg}^\\circ = {ans_deg}^\\circ$.<br>\n"
        f"Hence, ${ans_deg}^\\circ$ is the answer.<br>\n"
    )

    sol_mr = (
        f"उत्तर : ${ans_deg}^\\circ$.<br>\n"
        f"प्रश्नात दिलेल्या माहितीनुसार आकृती काढून घेऊ.<br>\n"
        f"{svg_code}"
        f"रेषा ${line1}$ आणि रेषा ${line2}$ या एकमेकींना छेदणाऱ्या रेषा असल्यामुळे, $\\angle {given_ang}$ आणि $\\angle {target_ang}$ हे रेषीय जोडीतील कोन तयार होतात.<br>\n"
        f"आपल्याला माहित आहे की, रेषीय जोडीतील कोनांच्या मापांची बेरीज नेहमी $180^\\circ$ असते.<br>\n"
        f"म्हणून, $\\angle {given_ang} + \\angle {target_ang} = 180^\\circ$.<br>\n"
        f"परंतु, दिल्याप्रमाणे $\\angle {given_ang} = {given_deg}^\\circ$,<br>\n"
        f"म्हणून, $\\angle {target_ang} = 180^\\circ - {given_deg}^\\circ = {ans_deg}^\\circ$.<br>\n"
        f"म्हणून, ${ans_deg}^\\circ$ हे उत्तर.<br>"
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
