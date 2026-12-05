import math
import random
import zipfile
from pathlib import Path
import xlsxwriter

CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "0403030103",
    "variation_number": "129",
    "assign_no": 7,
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

def angle_diff(deg1, deg2):
    # signed shortest angular difference from deg1 to deg2, in (-180, 180]
    d = (deg2 - deg1) % 360
    if d > 180:
        d -= 360
    return d

def arc_points(ox, oy, r, deg1, deg2, n=14):
    d = angle_diff(deg1, deg2)
    pts = []
    for k in range(n + 1):
        deg = deg1 + d * k / n
        x, y = pt(ox, oy, r, deg)
        pts.append(f"{x:.1f},{y:.1f}")
    return " ".join(pts)

def arc_mark_svg(ox, oy, deg1, deg2, arcs, base_r=24, gap=6):
    # arcs = 1 -> single arc (marks one vertical-angle pair)
    # arcs = 2 -> double (concentric) arc (marks the other vertical-angle pair)
    out = ""
    for k in range(arcs):
        r = base_r + k * gap
        pts = arc_points(ox, oy, r, deg1, deg2)
        out += f"<polyline points='{pts}' fill='none' stroke='black' stroke-width='1.2'/>"
    return out

def generate_intersecting_lines_svg(l1_a, l1_b, l2_c, l2_d, p_int, angle_deg, rot_deg, mark_arc_pairs):
    # Match the approved figure canvas and its centered line geometry.
    ox, oy = 190, 150
    l_ray = 115

    dir_b = rot_deg
    dir_a = rot_deg + 180
    dir_c = rot_deg + angle_deg
    dir_d = rot_deg + angle_deg + 180

    ax, ay = pt(ox, oy, l_ray, dir_a)
    bx, by = pt(ox, oy, l_ray, dir_b)
    cx, cy = pt(ox, oy, l_ray, dir_c)
    dx, dy = pt(ox, oy, l_ray, dir_d)

    a_lbl_x, a_lbl_y = pt(ax, ay, 18, dir_a)
    b_lbl_x, b_lbl_y = pt(bx, by, 18, dir_b)
    c_lbl_x, c_lbl_y = pt(cx, cy, 18, dir_c)
    d_lbl_x, d_lbl_y = pt(dx, dy, 18, dir_d)

    # Keep the intersection label beyond the outer (double) arc.  A radius of
    # 28 placed the label directly over arcs whose outer radius is 30.
    p_lbl_x, p_lbl_y = pt(ox, oy, 42, rot_deg + angle_deg / 2 + 90)

    arcs_svg = ""
    for start_deg, end_deg in mark_arc_pairs:
        arcs_svg += arc_mark_svg(ox, oy, start_deg, end_deg, arcs=1)
    halo = "paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'"
    
    svg = (
        f"<svg width='380' viewBox='0 0 380 300' xmlns='http://www.w3.org/2000/svg'>"
        f"<line x1='{ax:.1f}' y1='{ay:.1f}' x2='{bx:.1f}' y2='{by:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{cx:.1f}' y1='{cy:.1f}' x2='{dx:.1f}' y2='{dy:.1f}' stroke='black' stroke-width='1.2'/>"
        f"{arrowhead_polygon_svg(ax, ay, dir_a)}"
        f"{arrowhead_polygon_svg(bx, by, dir_b)}"
        f"{arrowhead_polygon_svg(cx, cy, dir_c)}"
        f"{arrowhead_polygon_svg(dx, dy, dir_d)}"
        f"{arcs_svg}"
        f"<circle cx='{ox:.1f}' cy='{oy:.1f}' r='1.8' fill='black'/>"
        f"<text x='{p_lbl_x:.1f}' y='{p_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{p_int}</text>"
        f"<text x='{a_lbl_x:.1f}' y='{a_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{l1_a}</text>"
        f"<text x='{b_lbl_x:.1f}' y='{b_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{l1_b}</text>"
        f"<text x='{c_lbl_x:.1f}' y='{c_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{l2_c}</text>"
        f"<text x='{d_lbl_x:.1f}' y='{d_lbl_y+5:.1f}' font-size='14' font-weight='bold' text-anchor='middle' {halo}>{l2_d}</text>"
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
    l1_a, l1_b, l2_c, l2_d, p_int = letter_sets[set_idx]
    
    use_pair1 = (i % 2 != 0)

    line1 = f"{l1_a}{l1_b}"
    line2 = f"{l2_c}{l2_d}"

    angle_deg_options = [40, 50, 60, 70, 75, 80, 100, 110, 120, 130]
    rot_deg_options = [-45, -30, -15, 0, 15, 30, 45, 60, -20, 20]

    angle_deg = angle_deg_options[(i - 1) % len(angle_deg_options)]
    rot_deg = rot_deg_options[(i * 3) % len(rot_deg_options)]

    dir_b = rot_deg
    dir_a = rot_deg + 180
    dir_c = rot_deg + angle_deg
    dir_d = rot_deg + angle_deg + 180

    if use_pair1:
        ang1 = f"{l1_a}{p_int}{l2_c}"
        ang2 = f"{l1_b}{p_int}{l2_d}"
        mark_arc_pairs = [(dir_a, dir_c), (dir_b, dir_d)]
    else:
        ang1 = f"{l1_a}{p_int}{l2_d}"
        ang2 = f"{l1_b}{p_int}{l2_c}"
        mark_arc_pairs = [(dir_a, dir_d), (dir_b, dir_c)]

    svg_code = generate_intersecting_lines_svg(l1_a, l1_b, l2_c, l2_d, p_int, angle_deg, rot_deg, mark_arc_pairs)
    
    q_text = (
        f"If line ${line1}$ is intersecting another line ${line2}$ at point ${p_int}$, "
        f"then $\\angle {ang1}$ and $\\angle {ang2}$ are called as a pair of  ____.<br>#"
        f"जर रेषा ${line1}$ ही रेषा ${line2}$ ला बिंदू ${p_int}$ मध्ये छेदत असेल, "
        f"तर $\\angle {ang1}$ आणि $\\angle {ang2}$ यांना _________ कोनांची जोडी म्हणतात.<br>"
    )
    
    correct_ans = "opposite angles.<br>#विरुद्ध कोन<br>"
    
    wrong_options_pool = [
        "linear pair of angles.<br>#रेषीय जोडीतील कोन<br>",
        "adjacent angles.<br>#संलग्न कोन<br>",
        "interior angles.<br>#आंतरकोन<br>",
        "alternate angles.<br>#व्युत्क्रम कोन<br>",
        "corresponding angles.<br>#संगत कोन<br>",
        "complementary angles.<br>#कोटीकोन<br>",
        "supplementary angles.<br>#पूरक कोन<br>",
    ]
    
    w_idx1 = (i - 1) % len(wrong_options_pool)
    w_idx2 = (i + 1) % len(wrong_options_pool)
    w_idx3 = (i + 3) % len(wrong_options_pool)
    
    wa1 = wrong_options_pool[w_idx1]
    wa2 = wrong_options_pool[w_idx2]
    wa3 = wrong_options_pool[w_idx3]
    
    sol_en = (
        f"Ans : opposite angles.<br>\n"
        f"Let us consider line ${line1}$ and line ${line2}$ intersecting each other at point ${p_int}$ as shown in the figure.<br>{svg_code}<br>\n"
        f"We can see that, $\\angle {ang1}$ and $\\angle {ang2}$ are not lying on the same side, either of line ${line1}$ or line ${line2}$.<br>\n"
        f"In fact both of these angles are lying on different sides or the opposite sides of line ${line1}$ or line ${line2}$.<br>\n"
        f"Such angles are called as <b>opposite angles</b>.<br>\n"
        f"Hence, <b>opposite angles</b> is the answer.<br>\n"
    )
    
    sol_mr = (
        f"उत्तर : विरुद्ध कोन<br>\n"
        f"आकृतीमध्ये दाखविल्यानुसार आपण रेषा ${line1}$ आणि रेषा ${line2}$ लक्षात घेऊ. या दोन्ही रेषा एकमेकींना बिंदू ${p_int}$ मध्ये छेदतात.<br>{svg_code}\n"
        f"आपण हे पाहू शकतो की, $\\angle {ang1}$ आणि $\\angle {ang2}$ हे दोन्ही कोन, रेषा ${line1}$ किंवा रेषा ${line2}$ यांपैकी कोणत्याही रेषेच्या एकाच बाजूला नाहीत.<br>\n"
        f"प्रत्यक्षात हे दोन्ही कोन रेषा ${line1}$ किंवा रेषा ${line2}$ यांच्या वेगवेगळ्या किंवा विरुद्ध बाजूंना आहेत.<br>\n"
        f"अशा कोनांना <b>विरुद्ध कोन</b> म्हणतात.<br>\n"
        f"म्हणून, <b>विरुद्ध कोन</b> हे उत्तर.<br>"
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


def normalize_topic_text_format(excel_path):
    """Make xlsxwriter's text format use the portal-required built-in format 49."""
    temp_path = excel_path.with_name(excel_path.stem + "_normalized.xlsx")
    with zipfile.ZipFile(excel_path, "r") as source, zipfile.ZipFile(
        temp_path, "w", compression=zipfile.ZIP_DEFLATED
    ) as target:
        for item in source.infolist():
            content = source.read(item.filename)
            if item.filename == "xl/styles.xml":
                styles_xml = content.decode("utf-8")
                styles_xml = styles_xml.replace(
                    '<numFmts count="1"><numFmt numFmtId="164" formatCode="@"/></numFmts>',
                    "",
                ).replace('numFmtId="164"', 'numFmtId="49"')
                content = styles_xml.encode("utf-8")
            target.writestr(item, content)
    temp_path.replace(excel_path)


def main():
    target_dir = Path(__file__).parent
    excel_path = target_dir / f"Geo_AI_Intern_{CONFIG['topic_number']}_{CONFIG['variation_number']}_{CONFIG['total_questions']}_Assign{CONFIG['assign_no']}_{CONFIG['your_name']}.xlsx"

    workbook = xlsxwriter.Workbook(str(excel_path))
    ws_instruction = workbook.add_worksheet("Instruction")
    ws_q = workbook.add_worksheet("Questions")
    ws_q.activate()
    ws_q.freeze_panes(1, 0)

    header_fmt = workbook.add_format({
        "bold": True,
        "font_name": "Calibri",
        "font_size": 11,
        "align": "left",
        "valign": "top",
    })
    cell_fmt = workbook.add_format({"align": "left", "valign": "top", "text_wrap": True})
    fmt_topic = workbook.add_format({
        "num_format": "@",
        "align": "left",
        "valign": "top",
        "text_wrap": True,
    })
    fmt_text = cell_fmt
    fmt_number = workbook.add_format({"align": "left", "valign": "top"})

    for col_idx, header in enumerate(COLUMNS):
        ws_q.write_string(0, col_idx, header, header_fmt)

    widths = {
        0: 3, 1: 3, 2: 3, 3: 13, 4: 60, 5: 15, 6: 2, 7: 2, 8: 2,
        9: 15, 10: 15, 11: 15, 12: 5, 13: 3, 14: 3, 15: 5, 16: 75, 17: 3, 18: 10,
    }
    for col_idx, width in widths.items():
        ws_q.set_column(col_idx, col_idx, width, fmt_topic if col_idx == 3 else cell_fmt)

    for i in range(1, CONFIG["total_questions"] + 1):
        data = generate_row_data(i)
        row = i
        ws_q.write_number(row, 0, i, fmt_number)
        ws_q.write_string(row, 1, "Text", fmt_text)
        ws_q.write_number(row, 2, 2, fmt_number)
        ws_q.write_string(row, 3, CONFIG["topic_number"], fmt_topic)
        ws_q.write_string(row, 4, data["q_text"], fmt_text)
        ws_q.write_string(row, 5, data["correct_ans"], fmt_text)
        ws_q.write_string(row, 9, data["wa1"], fmt_text)
        ws_q.write_string(row, 10, data["wa2"], fmt_text)
        ws_q.write_string(row, 11, data["wa3"], fmt_text)
        ws_q.write_number(row, 12, CONFIG["time_in_seconds"], fmt_number)
        ws_q.write_number(row, 13, CONFIG["difficulty"], fmt_number)
        ws_q.write_string(row, 15, CONFIG["contributor_email"], fmt_text)
        ws_q.write_string(row, 16, data["sol_text"], fmt_text)
        ws_q.write_number(row, 18, int(CONFIG["variation_number"]), fmt_number)

    marker_row = ["****", None, None, "****"] + [None] * 15
    for col_idx, value in enumerate(marker_row):
        if value is not None:
            ws_q.write_string(CONFIG["total_questions"] + 1, col_idx, value, fmt_text)

    workbook.close()
    normalize_topic_text_format(excel_path)
    print(f"Excel workbook successfully created at: {excel_path}")

if __name__ == "__main__":
    main()
