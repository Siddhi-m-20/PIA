import math
import os
import random
import tempfile
from pathlib import Path
import xlsxwriter

CONFIG = {
    "contributor_email": "siddhimanjarekar274@gmail.com",
    "topic_number": "0403030103",
    "variation_number": 128,
    "assign_no": 6,
    "your_name": "Siddhi_Manjarekar",
    "total_questions": 50,
    "answer_type": 2,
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


def generate_originating_rays_svg(origin, ray1, ext1, ray2, ext2, angle_deg, rot_deg):
    ox, oy = 190, 160
    l_ray = 130
    l_ext = 130

    dir_r1 = rot_deg
    dir_r2 = rot_deg + angle_deg
    dir_e1 = dir_r1 + 180
    dir_e2 = dir_r2 + 180

    r1x, r1y = pt(ox, oy, l_ray, dir_r1)
    r2x, r2y = pt(ox, oy, l_ray, dir_r2)
    e1x, e1y = pt(ox, oy, l_ext, dir_e1)
    e2x, e2y = pt(ox, oy, l_ext, dir_e2)

    r1_lbl_x, r1_lbl_y = pt(r1x, r1y, 18, dir_r1)
    r2_lbl_x, r2_lbl_y = pt(r2x, r2y, 18, dir_r2)
    e1_lbl_x, e1_lbl_y = pt(e1x, e1y, 18, dir_e1)
    e2_lbl_x, e2_lbl_y = pt(e2x, e2y, 18, dir_e2)
    o_lbl_x, o_lbl_y = pt(ox, oy, 18, rot_deg + angle_deg / 2 + 180)

    svg = (
        f"<svg width='380' viewBox='0 0 380 320' xmlns='http://www.w3.org/2000/svg'>"
        f"<line x1='{ox}' y1='{oy}' x2='{r1x:.1f}' y2='{r1y:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{ox}' y1='{oy}' x2='{r2x:.1f}' y2='{r2y:.1f}' stroke='black' stroke-width='1.2'/>"
        f"<line x1='{ox}' y1='{oy}' x2='{e1x:.1f}' y2='{e1y:.1f}' stroke='black' stroke-width='1.2' stroke-dasharray='5,3'/>"
        f"<line x1='{ox}' y1='{oy}' x2='{e2x:.1f}' y2='{e2y:.1f}' stroke='black' stroke-width='1.2' stroke-dasharray='5,3'/>"
        f"{arrowhead_polygon_svg(r1x, r1y, dir_r1)}"
        f"{arrowhead_polygon_svg(r2x, r2y, dir_r2)}"
        f"{arrowhead_polygon_svg(e1x, e1y, dir_e1)}"
        f"{arrowhead_polygon_svg(e2x, e2y, dir_e2)}"
        f"<circle cx='{ox}' cy='{oy}' r='1.8' fill='black'/>"
        f"<text x='{o_lbl_x:.1f}' y='{o_lbl_y+5:.1f}' font-size='15' font-weight='bold' text-anchor='middle'>{origin}</text>"
        f"<text x='{r1_lbl_x:.1f}' y='{r1_lbl_y+5:.1f}' font-size='15' font-weight='bold' text-anchor='middle'>{ray1}</text>"
        f"<text x='{e1_lbl_x:.1f}' y='{e1_lbl_y+5:.1f}' font-size='15' font-weight='bold' text-anchor='middle'>{ext1}</text>"
        f"<text x='{r2_lbl_x:.1f}' y='{r2_lbl_y+5:.1f}' font-size='15' font-weight='bold' text-anchor='middle'>{ray2}</text>"
        f"<text x='{e2_lbl_x:.1f}' y='{e2_lbl_y+5:.1f}' font-size='15' font-weight='bold' text-anchor='middle'>{ext2}</text>"
        f"</svg><br>"
    )
    return svg


def get_unique_letters(i):
    random.seed(128 + i)
    pool = "ABCDEFGHJKLMNPQRSTUVWXYZ"
    origin = random.choice("OPQMN")
    pool_letters = [c for c in pool if c != origin]
    selected = random.sample(pool_letters, 4)
    return origin, selected[0], selected[1], selected[2], selected[3]


def generate_row_data(i):
    origin, r1, e1, r2, e2 = get_unique_letters(i)

    angle_deg = random.choice([40, 45, 50, 55, 60, 65, 70, 75, 80])
    rot_deg = random.choice([0, 15, 30, 45, 60, -15, -30, -45])

    svg_code = generate_originating_rays_svg(origin, r1, e1, r2, e2, angle_deg, rot_deg)

    q_text = (
        "Two rays originate from a common point. If we extend these rays in opposite directions, "
        "then we get a pair of _______________ lines.<br>#"
        "दोन किरण एका सामायिक बिंदूपासून निघत आहेत. जर हे किरण विरुद्ध दिशेने वाढवले, तर आपल्याला "
        "_________ रेषांची जोडी मिळते.<br>"
    )

    correct_ans = "intersecting.<br>#छेदणाऱ्या.<br>"

    wrong_options_pool = [
        "parallel.<br>#समांतर.<br>",
        "perpendicular.<br>#लंबरूप.<br>",
        "coincident.<br>#संपाती.<br>",
        "concurrent.<br>#एकसंपाती.<br>",
        "non-intersecting.<br>#न छेदणाऱ्या.<br>",
        "non-parallel.<br>#असमांतर.<br>",
        "curved.<br>#वक्र.<br>",
    ]
    random.seed(1000 + i)
    selected_wrong = random.sample(wrong_options_pool, 3)
    wa1 = selected_wrong[0]
    wa2 = selected_wrong[1]
    wa3 = selected_wrong[2] + "<br>"

    sol_en = (
        f"Ans: intersecting.<br>\n"
        f"Consider two rays ${origin}{r1}$ and ${origin}{r2}$ originating from a common point ${origin}$ as shown in the figure below.<br>\n"
        f"When ray ${origin}{r1}$ is extended in the opposite direction, it forms line ${r1}{e1}$. "
        f"Similarly, when ray ${origin}{r2}$ is extended in the opposite direction, it forms line ${r2}{e2}$.<br>\n"
        f"{svg_code}"
        f"As shown in the figure, when both rays are extended in opposite directions, we get two straight lines ${r1}{e1}$ and ${r2}{e2}$ "
        f"that cross each other at the common point ${origin}$. Such lines are called <b>intersecting lines</b>.<br>\n"
        f"Hence, <b>intersecting</b> is the answer.<br>"
    )

    sol_mr = (
        f"उत्तर: छेदणाऱ्या.<br>\n"
        f"खालील आकृतीत दाखवल्याप्रमाणे सामायिक बिंदू ${origin}$ मधून निघणाऱ्या किरण ${origin}{r1}$ आणि किरण ${origin}{r2}$ या दोन किरणांचा विचार करू.<br>\n"
        f"जेव्हा किरण ${origin}{r1}$ विरुद्ध दिशेने वाढवला जातो, तेव्हा रेषा ${r1}{e1}$ तयार होते. "
        f"त्याचप्रमाणे, जेव्हा किरण ${origin}{r2}$ विरुद्ध दिशेने वाढवला जातो, तेव्हा रेषा ${r2}{e2}$ तयार होते.<br>\n"
        f"{svg_code}"
        f"आकृतीत दाखवल्याप्रमाणे, जेव्हा दोन्ही किरण विरुद्ध दिशेने वाढविले जातात, तेव्हा आपल्याला सामायिक बिंदू ${origin}$ मध्ये "
        f"परस्परांना छेदणाऱ्या रेषा ${r1}{e1}$ आणि रेषा ${r2}{e2}$ मिळतात. अशा रेषांना <b>छेदणाऱ्या रेषा</b> म्हणतात.<br>\n"
        f"म्हणून, <b>छेदणाऱ्या</b> हे उत्तर आहे.<br>"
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


def build_rows(config):
    rows = []
    total = config.get("total_questions", 50)
    for i in range(1, total + 1):
        data = generate_row_data(i)
        row = [None] * len(COLUMNS)
        row[0] = i
        row[1] = "Text"
        row[2] = int(config.get("answer_type", 2))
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
        row[18] = int(config.get("variation_number", 128))
        rows.append(row)

    marker_row = ["****"] + [None] * 2 + ["****"] + [None] * (len(COLUMNS) - 4)
    rows.append(marker_row)
    return rows


def save_excel(rows, config, filepath):
    fd, temp_name = tempfile.mkstemp(suffix=".xlsx", prefix=filepath.stem + "_")
    os.close(fd)
    temp_path = Path(temp_name)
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
    except Exception:
        temp_path.unlink(missing_ok=True)
        raise


def generate_preview_gallery(rows, config):
    previews_dir = Path(__file__).parent / "previews"
    previews_dir.mkdir(parents=True, exist_ok=True)
    assign_no = config.get("assign_no", 6)
    gallery_path = previews_dir / f"gallery_assign{assign_no}.html"

    cards = []
    for row in rows:
        if not row or row[0] == "****":
            continue
        sr = row[0]
        q_full = row[4]
        ans = row[5]
        wa1 = row[9]
        wa2 = row[10]
        wa3 = row[11]
        sol = row[16]

        cards.append(f"""
        <div class='card'>
            <div class='card-header'>Question #{sr}</div>
            <div class='card-body'>
                <div class='q-content'>{q_full}</div>
                <div class='options-grid'>
                    <div class='ans-content'><b>Correct Answer:</b><br>{ans}</div>
                    <div class='wrong-content'><b>Wrong 1:</b><br>{wa1}</div>
                    <div class='wrong-content'><b>Wrong 2:</b><br>{wa2}</div>
                    <div class='wrong-content'><b>Wrong 3 (Last option):</b><br>{wa3}</div>
                </div>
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
        .options-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }}
        .ans-content {{ background: #e6fffa; border-left: 4px solid #319795; padding: 8px 12px; border-radius: 4px; font-size: 14px; }}
        .wrong-content {{ background: #fff5f5; border-left: 4px solid #e53e3e; padding: 8px 12px; border-radius: 4px; font-size: 14px; }}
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
