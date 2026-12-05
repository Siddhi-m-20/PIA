import math
import os
import random
from pathlib import Path
import xlsxwriter

CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "0403030103",
    "variation_number": 125,
    "assign_no": 5,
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

LINE_COMBOS = [
    (("A", "B"), ("C", "D"), "O"),
    (("P", "Q"), ("R", "S"), "T"),
    (("K", "L"), ("M", "N"), "O"),
    (("E", "F"), ("G", "H"), "P"),
    (("W", "X"), ("Y", "Z"), "O"),
    (("A", "B"), ("P", "Q"), "M"),
    (("C", "D"), ("E", "F"), "X"),
    (("L", "M"), ("N", "K"), "O"),
    (("R", "S"), ("U", "V"), "O"),
    (("F", "G"), ("H", "K"), "P"),
]

UNIQUE_ANGLES = [
    32, 34, 35, 36, 38, 40, 42, 44, 45, 46,
    48, 50, 52, 54, 55, 56, 58, 60, 62, 64,
    65, 66, 68, 70, 72, 74, 75, 76, 78, 80,
    33, 37, 39, 41, 43, 47, 49, 51, 53, 57,
    59, 61, 63, 67, 69, 71, 73, 77, 79, 81,
]


def pt(bx, by, r, deg):
    rad = math.radians(deg)
    return round(bx + r * math.cos(rad), 2), round(by - r * math.sin(rad), 2)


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


def get_arrowhead(x1, y1, x2, y2, size=8.5, fill='black'):
    """Draws a self-contained inline polygon arrowhead pointing at (x2, y2) along the ray from (x1, y1)."""
    dx = x2 - x1
    dy = y2 - y1
    dist = math.hypot(dx, dy)
    if dist == 0:
        return ""
    ux, uy = dx / dist, dy / dist
    perp_x, perp_y = -uy, ux
    px = x2 - size * ux
    py = y2 - size * uy
    p1 = (x2, y2)
    p2 = (px + perp_x * (size * 0.45), py + perp_y * (size * 0.45))
    p3 = (px - perp_x * (size * 0.45), py - perp_y * (size * 0.45))
    return f"<polygon points='{p1[0]:.1f},{p1[1]:.1f} {p2[0]:.1f},{p2[1]:.1f} {p3[0]:.1f},{p3[1]:.1f}' fill='{fill}'/>"


def generate_intersecting_lines_svg(line1_letters, line2_letters, intersection_letter, angle_deg=50, rot_alpha=5, show_arcs=True):
    a, b = line1_letters
    c, d = line2_letters
    o = intersection_letter

    # Large clear figure dimensions (360x360 canvas)
    width, height = 360, 360
    ox, oy = 180.0, 180.0
    l_ray = 120.0

    dir_b = rot_alpha
    dir_a = rot_alpha + 180.0
    dir_d = rot_alpha + angle_deg
    dir_c = rot_alpha + angle_deg + 180.0

    ax, ay = pt(ox, oy, l_ray, dir_a)
    bx, by = pt(ox, oy, l_ray, dir_b)
    cx, cy = pt(ox, oy, l_ray, dir_c)
    dx, dy = pt(ox, oy, l_ray, dir_d)

    # Position outer labels 24px beyond ray tips for zero overlap with lines or arrowheads
    a_lbl_x, a_lbl_y = pt(ax, ay, 24.0, dir_a)
    b_lbl_x, b_lbl_y = pt(bx, by, 24.0, dir_b)
    c_lbl_x, c_lbl_y = pt(cx, cy, 24.0, dir_c)
    d_lbl_x, d_lbl_y = pt(dx, dy, 24.0, dir_d)

    # Place intersection label along the bisector of obtuse sector (C, B) for zero overlap with lines and arcs
    bis_cb = rot_alpha + 270.0 + angle_deg / 2.0
    o_lbl_x, o_lbl_y = pt(ox, oy, 20.0, bis_cb)

    arcs_svg = ""
    if show_arcs:
        arc1 = _arc_path(ox, oy, 28.0, dir_b, dir_d)
        arc2 = _arc_path(ox, oy, 36.0, dir_d, dir_a)
        arc3 = _arc_path(ox, oy, 28.0, dir_a, dir_c)
        arc4 = _arc_path(ox, oy, 36.0, dir_c, dir_b + 360.0)
        arcs_svg = (
            f"<path d='{arc1}' fill='none' stroke='black' stroke-width='1.3'/>"
            f"<path d='{arc2}' fill='none' stroke='black' stroke-width='1.3'/>"
            f"<path d='{arc3}' fill='none' stroke='black' stroke-width='1.3'/>"
            f"<path d='{arc4}' fill='none' stroke='black' stroke-width='1.3'/>"
        )

    halo = "paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'"

    svg = (
        f"<svg width='{width}' height='{height}' viewBox='0 0 {width} {height}' xmlns='http://www.w3.org/2000/svg'>"
        f"<line x1='{ax:.1f}' y1='{ay:.1f}' x2='{bx:.1f}' y2='{by:.1f}' stroke='black' stroke-width='1.5'/>"
        f"<line x1='{cx:.1f}' y1='{cy:.1f}' x2='{dx:.1f}' y2='{dy:.1f}' stroke='black' stroke-width='1.5'/>"
        f"{arcs_svg}"
        f"{get_arrowhead(ox, oy, ax, ay, size=8.5)}"
        f"{get_arrowhead(ox, oy, bx, by, size=8.5)}"
        f"{get_arrowhead(ox, oy, cx, cy, size=8.5)}"
        f"{get_arrowhead(ox, oy, dx, dy, size=8.5)}"
        f"<circle cx='{ox:.1f}' cy='{oy:.1f}' r='2.5' fill='black'/>"
        f"<text x='{a_lbl_x:.1f}' y='{a_lbl_y:.1f}' font-size='15' font-weight='bold' text-anchor='middle' dominant-baseline='middle' {halo}>{a}</text>"
        f"<text x='{b_lbl_x:.1f}' y='{b_lbl_y:.1f}' font-size='15' font-weight='bold' text-anchor='middle' dominant-baseline='middle' {halo}>{b}</text>"
        f"<text x='{c_lbl_x:.1f}' y='{c_lbl_y:.1f}' font-size='15' font-weight='bold' text-anchor='middle' dominant-baseline='middle' {halo}>{c}</text>"
        f"<text x='{d_lbl_x:.1f}' y='{d_lbl_y:.1f}' font-size='15' font-weight='bold' text-anchor='middle' dominant-baseline='middle' {halo}>{d}</text>"
        f"<text x='{o_lbl_x:.1f}' y='{o_lbl_y:.1f}' font-size='15' font-weight='bold' text-anchor='middle' dominant-baseline='middle' {halo}>{o}</text>"
        f"</svg><br>"
    )
    return svg


def generate_question_data(i):
    combo_idx = (i - 1) % len(LINE_COMBOS)
    line1_letters, line2_letters, o = LINE_COMBOS[combo_idx]
    a, b = line1_letters
    c, d = line2_letters

    angle_deg = UNIQUE_ANGLES[(i - 1) % len(UNIQUE_ANGLES)]
    rot_options = [-12, -8, -5, 0, 5, 8, 12, 15]
    rot_alpha = rot_options[(i - 1) % len(rot_options)]

    q_svg = generate_intersecting_lines_svg(line1_letters, line2_letters, o, angle_deg, rot_alpha, show_arcs=False)
    sol_svg = generate_intersecting_lines_svg(line1_letters, line2_letters, o, angle_deg, rot_alpha, show_arcs=True)

    q_text = (
        f"How many linear pairs of angles will be formed by two intersecting lines ${a}{b}$ and ${c}{d}$?<br>#"
        f"एकमेकींना छेदणाऱ्या दोन रेषा ${a}{b}$ आणि ${c}{d}$ मिळून रेषीय कोनांच्या किती जोड्या तयार होतात?<br>"
        f"{q_svg}"
    )

    correct_ans = "$4$.<br>"
    misconception_distractor_pools = [
        [2, 8, 1],
        [2, 3, 6],
        [1, 8, 0],
        [3, 2, 5],
        [8, 2, 0],
        [1, 3, 6],
        [2, 0, 5],
        [3, 8, 1],
        [6, 2, 8],
        [0, 1, 2],
    ]
    pool = misconception_distractor_pools[(i - 1) % len(misconception_distractor_pools)]
    wa1 = f"${pool[0]}$.<br>"
    wa2 = f"${pool[1]}$.<br>"
    wa3 = f"${pool[2]}$.<br><br>"

    sol_text = (
        f"Ans : $4$.<br>"
        f"We know that, for any two angles to form a linear pair,<br>"
        f"$1)$ they must be adjacent angles, meaning they share a common vertex and a common side, and<br>"
        f"$2)$ their measures must add up to $180^\\circ$.<br>"
        f"We also know that,<br>"
        f"$1)$ Two intersecting lines are both straight lines.<br>"
        f"$2)$ Any pair of adjacent angles lying side-by-side along a straight line forms a linear pair.<br>"
        f"For a better understanding, refer to the figure shown below, in which lines ${a}{b}$ and ${c}{d}$ intersect each other at point ${o}$.<br>"
        f"{sol_svg}"
        f"Now, there are $4$ possible pairs of adjacent angles. They are,<br>"
        f"Pair $1.$ $\\angle {a}{o}{c}$ and $\\angle {c}{o}{b}$.<br>"
        f"Pair $2.$ $\\angle {a}{o}{d}$ and $\\angle {d}{o}{b}$.<br>"
        f"Pair $3.$ $\\angle {c}{o}{b}$ and $\\angle {b}{o}{d}$, and<br>"
        f"Pair $4.$ $\\angle {a}{o}{c}$ and $\\angle {a}{o}{d}$.<br>"
        f"We can confirm that each of these pairs of angles forms a linear pair, as:<br>"
        f"their non-common arms together form a straight line, and therefore,<br>"
        f"the sum of the measures of the angles in each pair is always $180^\\circ$.<br>"
        f"These are the $4$ linear pairs of angles, and no other such pair exists.<br>"
        f"The other options are incorrect as they do not represent the total number of linear pairs formed by two intersecting lines.<br>"
        f"Hence, $4$ is the answer.<br>#"
        f"उत्तर : $4$.<br>"
        f"आपल्याला माहीत आहे की, कोणत्याही दोन कोनांनी रेषीय जोडी तयार करण्यासाठी,<br>"
        f"$1)$ ते दोन्ही संलग्न (लगतचे) कोन असायला हवेत, म्हणजेच त्यांचा शिरोबिंदू आणि एक भुजा सामाईक असायला हवी, आणि<br>"
        f"$2)$ त्यांच्या मापांची बेरीज $180^\\circ$ असायला हवी.<br>"
        f"आपल्याला हे देखील माहीत आहे की,<br>"
        f"$1)$ एकमेकींना छेदणाऱ्या दोन्ही रेषा या सरळ रेषा असतात.<br>"
        f"$2)$ सरळ रेषेवर शेजारी-शेजारी असणारे कोणतेही दोन संलग्न कोन रेषीय जोडी तयार करतात.<br>"
        f"अधिक चांगल्या प्रकारे समजून घेण्यासाठी खालील आकृती पहा, ज्यामध्ये रेषा ${a}{b}$ आणि रेषा ${c}{d}$ परस्परांना बिंदू ${o}$ मध्ये छेदतात.<br>"
        f"{sol_svg}"
        f"आता, संलग्न कोनांच्या एकूण $4$ शक्य जोड्या मिळतात. त्या खालीलप्रमाणे आहेत,<br>"
        f"जोडी $1.$ $\\angle {a}{o}{c}$ आणि $\\angle {c}{o}{b}$.<br>"
        f"जोडी $2.$ $\\angle {a}{o}{d}$ आणि $\\angle {d}{o}{b}$.<br>"
        f"जोडी $3.$ $\\angle {c}{o}{b}$ आणि $\\angle {b}{o}{d}$, आणि<br>"
        f"जोडी $4.$ $\\angle {a}{o}{c}$ आणि $\\angle {a}{o}{d}$.<br>"
        f"आपण खात्री करू शकतो की ही प्रत्येक जोडी रेषीय कोनांची जोडी आहे, कारण:<br>"
        f"प्रत्येक जोडीमधील सामाईक नसलेल्या (असामाईक) भुजा मिळून एक सरळ रेषा तयार होते, आणि म्हणून,<br>"
        f"या जोडीतील कोनांच्या मापांची बेरीज नेहमी $180^\\circ$ असते.<br>"
        f"या रेषीय जोडीतील कोनांच्या $4$ जोड्या आहेत आणि या शिवाय आणखी कोणतीही जोडी अस्तित्वात नाही.<br>"
        f"इतर पर्याय अयोग्य आहेत कारण ते दोन छेदणाऱ्या रेषांमुळे तयार होणाऱ्या रेषीय जोड्यांची अचूक संख्या दर्शवत नाहीत.<br>"
        f"म्हणजेच, $4$ हे उत्तर.<br>"
    )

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
        row[0] = i
        row[1] = "Text"
        row[2] = int(config.get("answer_type", 1))
        row[3] = str(config["topic_number"])
        row[4] = data["q_text"]
        row[5] = data["correct_ans"]
        row[6] = None
        row[7] = None
        row[8] = None
        row[9] = data["wa1"]
        row[10] = data["wa2"]
        row[11] = data["wa3"]
        row[12] = int(config["time_in_seconds"])
        row[13] = int(config["difficulty"])
        row[14] = None
        row[15] = config["contributor_email"]
        row[16] = data["sol_text"]
        row[17] = None
        row[18] = int(config.get("variation_number", 125))
        rows.append(row)

    marker_row = ["****"] + [None] * 2 + ["****"] + [None] * (len(COLUMNS) - 4)
    rows.append(marker_row)
    return rows


def save_excel(rows, config, filepath):
    temp_path = filepath.with_name(filepath.stem + "_temp.xlsx")
    wb = xlsxwriter.Workbook(str(temp_path))

    # Sheet Index 0 (First Tab): MUST be named "Instruction" and be completely empty (max_row: 1)
    ws_inst = wb.add_worksheet("Instruction")

    # Sheet Index 1 (Second Tab): MUST be named "Questions" and contain the main dataset
    ws_q = wb.add_worksheet("Questions")

    # Header Format: Bold, Calibri 11pt, text_wrap=False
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

    # Column D / Cell D2 (Topic Number): format 49 ('@' text format) with applyNumberFormat="1"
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
        "A": 3, "B": 3, "C": 3, "D": 13, "E": 60, "F": 15,
        "G": 2, "H": 2, "I": 2, "J": 15, "K": 15, "L": 15,
        "M": 5, "N": 3, "O": 3, "P": 5, "Q": 75, "R": 3, "S": 10,
    }
    for col_letter, width in col_widths.items():
        c_i = ord(col_letter) - ord("A")
        if c_i < len(COLUMNS):
            if c_i == 3:
                ws_q.set_column(c_i, c_i, 13, fmt_topic)
            else:
                ws_q.set_column(c_i, c_i, width, fmt_general_nowrap)

    # Write data rows
    # Columns requiring wrap: E, F, J, K, L, Q (1-based cols 5, 6, 10, 11, 12, 17)
    wrap_cols = {5, 6, 10, 11, 12, 17}
    numeric_cols = {0, 2, 12, 13, 18}

    for r_idx, r_data in enumerate(rows, start=1):
        for c_idx, val in enumerate(r_data):
            if val is None:
                continue
            fmt = fmt_general_wrap if (c_idx + 1) in wrap_cols else fmt_general_nowrap
            if c_idx == 3 and val != "****":
                ws_q.write_string(r_idx, c_idx, str(val), fmt_topic)
            elif c_idx in numeric_cols and val != "****":
                ws_q.write_number(r_idx, c_idx, int(val), fmt)
            elif isinstance(val, (int, float)):
                ws_q.write_number(r_idx, c_idx, val, fmt)
            else:
                ws_q.write_string(r_idx, c_idx, str(val), fmt)

    # Active Tab: Set "Questions" as active (activeTab = 1)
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
    assign_no = config.get("assign_no", 5)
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
        <div class='card'>
            <div class='card-header'>Question #{sr}</div>
            <div class='card-body'>
                <div class='q-content'>{q_full}</div>
                <div class='ans-content'><b>Correct Answer:</b> {ans}</div>
                <div class='sol-content'>
                    <h4>Pedagogical Solution:</h4>
                    <div>{sol}</div>
                </div>
            </div>
        </div>
        """)

    cards_html = "\n".join(cards)
    html_content = f"""<!DOCTYPE html>
<html lang='en'>
<head>
    <meta charset='utf-8'>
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
    <div class='gallery'>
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
