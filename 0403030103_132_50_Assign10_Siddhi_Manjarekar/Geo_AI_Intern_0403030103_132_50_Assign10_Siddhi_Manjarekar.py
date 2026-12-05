import math
from pathlib import Path
import xlsxwriter

CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "0403030103",
    "variation_number": "132",
    "assign_no": 10,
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
    return f"M {sx:.1f},{sy:.1f} A {r},{r} 0 {large_arc},0 {ex:.1f},{ey:.1f}"

def generate_opposite_angles_svg(p, q, r, a, b, given_deg, rot_deg):
    ox, oy = 190, 150
    l_ray = 120

    dir_p = rot_deg
    dir_a = rot_deg + 180
    dir_r = rot_deg + given_deg
    dir_b = rot_deg + given_deg + 180

    px, py = pt(ox, oy, l_ray, dir_p)
    ax, ay = pt(ox, oy, l_ray, dir_a)
    rx, ry = pt(ox, oy, l_ray, dir_r)
    bx, by = pt(ox, oy, l_ray, dir_b)

    p_lbl_x, p_lbl_y = pt(px, py, 20, dir_p)
    a_lbl_x, a_lbl_y = pt(ax, ay, 20, dir_a)
    r_lbl_x, r_lbl_y = pt(rx, ry, 20, dir_r)
    b_lbl_x, b_lbl_y = pt(bx, by, 20, dir_b)

    q_lbl_x, q_lbl_y = pt(ox, oy, 28, rot_deg + 180 + given_deg / 2)

    arc_d = _arc_path(ox, oy, 32, dir_p, dir_r)
    arc_lbl_x, arc_lbl_y = pt(ox, oy, 48, rot_deg + given_deg / 2)

    halo = "fill='black' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'"

    svg = (
        f"<svg width='380' height='300' viewBox='0 0 380 300' xmlns='http://www.w3.org/2000/svg'>"
        f"<line x1='{ox:.1f}' y1='{oy:.1f}' x2='{px:.1f}' y2='{py:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{ox:.1f}' y1='{oy:.1f}' x2='{rx:.1f}' y2='{ry:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{ox:.1f}' y1='{oy:.1f}' x2='{ax:.1f}' y2='{ay:.1f}' stroke='black' stroke-width='1.2' stroke-dasharray='4,4'/>"
        f"<line x1='{ox:.1f}' y1='{oy:.1f}' x2='{bx:.1f}' y2='{by:.1f}' stroke='black' stroke-width='1.2' stroke-dasharray='4,4'/>"
        f"<path d='{arc_d}' fill='none' stroke='black' stroke-width='1.2'/>"
        f"{arrowhead_polygon_svg(px, py, dir_p)}"
        f"{arrowhead_polygon_svg(ax, ay, dir_a)}"
        f"{arrowhead_polygon_svg(rx, ry, dir_r)}"
        f"{arrowhead_polygon_svg(bx, by, dir_b)}"
        f"<circle cx='{ox:.1f}' cy='{oy:.1f}' r='1.8' fill='black'/>"
        f"<text x='{q_lbl_x:.1f}' y='{q_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{q}</text>"
        f"<text x='{p_lbl_x:.1f}' y='{p_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{p}</text>"
        f"<text x='{a_lbl_x:.1f}' y='{a_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{a}</text>"
        f"<text x='{r_lbl_x:.1f}' y='{r_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{r}</text>"
        f"<text x='{b_lbl_x:.1f}' y='{b_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{b}</text>"
        f"<text x='{arc_lbl_x:.1f}' y='{arc_lbl_y+4:.1f}' font-size='13' font-weight='bold' text-anchor='middle' {halo}>{given_deg}°</text>"
        f"</svg><br>"
    )
    return svg

def generate_row_data(i):
    letter_sets = [
        ("P", "Q", "R", "A", "B"),
        ("X", "Y", "Z", "C", "D"),
        ("A", "B", "C", "D", "E"),
        ("E", "F", "G", "H", "K"),
        ("K", "L", "M", "R", "S"),
        ("U", "V", "W", "S", "T"),
        ("L", "M", "N", "P", "R"),
        ("R", "S", "T", "U", "V"),
        ("F", "G", "H", "J", "K"),
        ("C", "D", "E", "F", "G"),
    ]

    set_idx = (i - 1) % len(letter_sets)
    p, q, r, a, b = letter_sets[set_idx]

    given_deg_options = [
        58, 35, 42, 48, 52, 62, 65, 68, 72, 75,
        78, 80, 82, 85, 88, 95, 102, 108, 112, 115,
        120, 124, 128, 132, 135, 138, 142, 145, 150, 40,
        44, 46, 50, 54, 56, 60, 64, 66, 70, 74,
        76, 84, 86, 92, 98, 104, 110, 118, 122, 126
    ]
    given_deg = given_deg_options[i - 1]

    # Keep the opposite arms horizontal, matching the orientation of the given angle.
    rot_deg = 0

    svg_code = generate_opposite_angles_svg(p, q, r, a, b, given_deg, rot_deg)

    q_text = (
        f"If arms of $\\angle {p}{q}{r}$ are extended in backward direction to form a new angle as $\\angle {a}{q}{b}$ "
        f"and $m \\angle {p}{q}{r} = {given_deg}^\\circ$, what will be the measure of $\\angle {a}{q}{b}$?<br>#"
        f"जर $\\angle {p}{q}{r}$ च्या भुजा विरुद्ध दिशेने $\\angle {a}{q}{b}$ तयार होईल अशा वाढविल्या आणि जर $m \\angle {p}{q}{r} = {given_deg}^\\circ$, "
        f"तर $\\angle {a}{q}{b}$ या कोनाचे माप किती असेल?<br>"
    )

    correct_ans = f"${given_deg}^\\circ$.<br>"

    supp_deg = 180 - given_deg
    comp_deg = abs(90 - given_deg) if abs(90 - given_deg) != 0 else 45
    offset_plus = (given_deg + 20) if (given_deg + 20) != 180 else (given_deg - 20)
    offset_minus = (given_deg - 15) if (given_deg - 15) > 0 else (given_deg + 15)

    wa_candidates = [
        f"${supp_deg}^\\circ$.<br>",
        f"${comp_deg}^\\circ$.<br>",
        f"$90^\\circ$.<br>",
        f"${offset_plus}^\\circ$.<br>",
        f"${offset_minus}^\\circ$.<br>"
    ]

    wa_pool = []
    for w in wa_candidates:
        if w != correct_ans and w not in wa_pool:
            wa_pool.append(w)

    n = len(wa_pool)
    wa1 = wa_pool[(i - 1) % n]
    wa2 = wa_pool[i % n]
    wa3 = wa_pool[(i + 1) % n]

    sol_en = (
        f"Ans: ${given_deg}^\\circ$.<br>\n"
        f"The angle $\\angle {p}{q}{r}$ is as shown in the figure.<br>\n"
        f"Its arms ${p}{q}$ and ${r}{q}$ are extended backwards (in opposite directions) to form a new angle $\\angle {a}{q}{b}$. (refer figure)<br>\n"
        f"{svg_code}"
        f"We can observe that, line segment ${p}{q}{a}$ and line segment ${r}{q}{b}$ form straight lines ${p}{a}$ and ${r}{b}$ intersecting each other at point ${q}$.<br>\n"
        f"Therefore, $\\angle {p}{q}{r}$ and $\\angle {a}{q}{b}$ are vertically opposite angles of each other.<br>\n"
        f"Since vertically opposite angles are equal in measure:<br>\n"
        f"$\\angle {p}{q}{r} = \\angle {a}{q}{b}$.<br>\n"
        f"But, as given $m\\angle {p}{q}{r} = {given_deg}^\\circ$.<br>\n"
        f"Therefore, the measure of $\\angle {a}{q}{b}$ is also ${given_deg}^\\circ$.<br>\n"
        f"Hence, ${given_deg}^\\circ$ is the answer.<br>\n"
    )

    sol_mr = (
        f"उत्तर: ${given_deg}^\\circ$.<br>\n"
        f"$\\angle {p}{q}{r}$ सोबतच्या आकृतीमध्ये दाखवला आहे.<br>\n"
        f"त्याच्या भुजा ${p}{q}$ आणि ${r}{q}$ विरुद्ध दिशेने अशा वाढविल्या आहेत की ज्यामुळे $\\angle {a}{q}{b}$ हा नवीन कोन तयार होतो (आकृती पहा).<br>\n"
        f"{svg_code}"
        f"आपण आकृतीमध्ये पाहू शकतो की, किरण ${q}{p}$ आणि किरण ${q}{a}$ हे विरुद्ध किरण आहेत, तसेच किरण ${q}{r}$ आणि किरण ${q}{b}$ हे विरुद्ध किरण आहेत. त्यामुळे रेषा ${p}{a}$ आणि रेषा ${r}{b}$ तयार होतात.<br>\n"
        f"याचाच अर्थ, रेषा ${p}{a}$ आणि रेषा ${r}{b}$ एकमेकींना बिंदू ${q}$ मध्ये छेदतात.<br>\n"
        f"त्यामुळे, $\\angle {p}{q}{r}$ आणि $\\angle {a}{q}{b}$ ही विरुद्ध कोनांची जोडी आहे.<br>\n"
        f"आपल्याला माहीत आहे की, विरुद्ध कोनांची मापे समान असतात.<br>\n"
        f"म्हणून, $\\angle {p}{q}{r} = \\angle {a}{q}{b}$.<br>\n"
        f"परंतु दिल्याप्रमाणे $\\angle {p}{q}{r} = {given_deg}^\\circ$ आहे.<br>\n"
        f"म्हणजेच, $\\angle {a}{q}{b}$ चे मापसुद्धा ${given_deg}^\\circ$ असेल.<br>\n"
        f"म्हणून, ${given_deg}^\\circ$ हे उत्तर आहे.<br>"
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
