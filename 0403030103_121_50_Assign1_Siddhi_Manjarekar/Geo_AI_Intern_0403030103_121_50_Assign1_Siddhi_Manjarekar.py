import random
import string
import math
import os
import xlsxwriter

CONFIG = {
    "contributor_email": 'siddhimanjarekar274@gmail.com',
    "topic_number": '0403030103',
    "variation_number": '121',
    "assign_no": 1,
    "your_name": 'Siddhi_Manjarekar',
    "total_questions": 50,
    "question_types": ['Text'],
    "answer_type": '1',
    "question_formats": [
        "A linear pair of angles is shown in the figure below.<br>Measure of one of the angles is ${angle1}^\\circ$. What will be the measure of the other angle in the pair?<br>#\nखालील आकृतीमध्ये रेषीय कोनांची जोडी दाखविली आहे.<br>त्यातील एका कोनाचे माप ${angle1}^\\circ$ आहे, तर उरलेल्या कोनाचे माप किती असेल?<br>"
    ],
    "time_in_seconds": '60',
    "DoD": '1',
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

def generate_linear_pair_svg(angle1, labels, rotation, flip):
    p1, p2, pv, pray = labels
    angle2 = 180 - angle1

    rad = math.radians(angle1)
    
    ray_radius = 90
    cx = 125 + ray_radius * math.cos(rad)
    cy = 125 - ray_radius * math.sin(rad)
    
    rad_mid = math.radians(angle1 / 2)
    t1x = 125 + 45 * math.cos(rad_mid)
    t1y = 125 - 45 * math.sin(rad_mid)
    
    rad_mid2 = math.radians(angle1 + angle2 / 2)
    t2x = 125 + 45 * math.cos(rad_mid2)
    t2y = 125 - 45 * math.sin(rad_mid2)

    arc_radius = 30
    arc1_start_x = 125 + arc_radius
    arc1_start_y = 125
    arc1_end_x = 125 + arc_radius * math.cos(rad)
    arc1_end_y = 125 - arc_radius * math.sin(rad)
    
    arc2_start_x = arc1_end_x
    arc2_start_y = arc1_end_y
    arc2_end_x = 125 - arc_radius
    arc2_end_y = 125

    label_pts_raw = {
        p1: (15, 125),
        p2: (235, 125),
        pv: (125, 145),
    }
    c_label_radius = 105
    label_pts_raw[pray] = (
        125 + c_label_radius * math.cos(rad),
        125 - c_label_radius * math.sin(rad),
    )

    transform_str = f"translate(125, 125) rotate({rotation})"
    if flip:
        transform_str += " scale(-1, 1)"
    transform_str += " translate(-125, -125)"

    def transform_pt(x, y):
        dx = x - 125
        dy = y - 125
        if flip:
            dx = -dx
        r_rad = math.radians(rotation)
        dx_rot = dx * math.cos(r_rad) - dy * math.sin(r_rad)
        dy_rot = dx * math.sin(r_rad) + dy * math.cos(r_rad)
        return dx_rot + 125, dy_rot + 125

    t1x_final, t1y_final = transform_pt(t1x, t1y)
    t2x_final, t2y_final = transform_pt(t2x, t2y)

    label_pts_final = {
        name: transform_pt(x, y) for name, (x, y) in label_pts_raw.items()
    }

    point_labels_svg = " ".join(
        f"<text x='{px:.2f}' y='{py + 5:.2f}' font-size='16' "
        f"font-weight='bold' fill='black' text-anchor='middle' "
        f"paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{name}</text>"
        for name, (px, py) in label_pts_final.items()
    )

    svg_parts = [
        "<svg viewBox='0 0 250 250' xmlns='http://www.w3.org/2000/svg' width='250' style='display:block; margin:auto;'>",
        f"<g transform='{transform_str}'>",
        "<line x1='25' y1='125' x2='225' y2='125' stroke='black' stroke-width='1.2'/>",
        "<polygon points='225,125 217,121 217,129' fill='black'/>",
        "<polygon points='25,125 33,121 33,129' fill='black'/>",
        f"<line x1='125' y1='125' x2='{cx:.2f}' y2='{cy:.2f}' stroke='black' stroke-width='1.2'/>",
        f"<g transform='translate({cx:.2f}, {cy:.2f}) rotate({-angle1})'>",
        "<polygon points='0,0 -8,-4 -8,4' fill='black'/>",
        "</g>",
        f"<path d='M {arc1_start_x:.2f} {arc1_start_y:.2f} A {arc_radius} {arc_radius} 0 0 0 {arc1_end_x:.2f} {arc1_end_y:.2f}' fill='none' stroke='black' stroke-width='1.2'/>",
        f"<path d='M {arc2_start_x:.2f} {arc2_start_y:.2f} A {arc_radius} {arc_radius} 0 0 0 {arc2_end_x:.2f} {arc2_end_y:.2f}' fill='none' stroke='black' stroke-width='1.2'/>",
        "<circle cx='125' cy='125' r='1.8' fill='black'/>",
        "</g>",
        f"<text x='{t1x_final:.2f}' y='{t1y_final + 5:.2f}' font-size='16' font-weight='bold' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>{angle1}°</text>",
        f"<text x='{t2x_final:.2f}' y='{t2y_final + 5:.2f}' font-size='16' font-weight='bold' fill='black' text-anchor='middle' paint-order='stroke' stroke='white' stroke-width='3.5px' stroke-linejoin='round'>?</text>",
        point_labels_svg,
        "</svg><br>",
    ]
    svg = "".join(svg_parts)
    return svg

def generate_solution(angle1, angle2, labels):
    p1, p2, pv, pray = labels
    ang1_name = f"\\angle {p1}{pv}{pray}"   # given angle (= angle1)
    ang2_name = f"\\angle {pray}{pv}{p2}"   # angle to find (= angle2)
    ang1_math = f"${ang1_name}$"
    ang2_math = f"${ang2_name}$"
    m_ang1_math = f"$m\\angle {p1}{pv}{pray}$"
    m_ang2_math = f"$m\\angle {pray}{pv}{p2}$"
    straight_math = f"$\\angle {p1}{pv}{p2} = 180^\\circ$"
    common_arm_math = f"${pv}{pray}$"
    arm1_math = f"${p1}{pv}$"
    arm2_math = f"${pv}{p2}$"

    definition_en = (
        "Angles which have a common arm and whose other arms form a "
        "straight line are said to be angles in a linear pair. Angles in "
        "a linear pair are supplementary angles."
    )
    definition_mr = (
        "ज्या दोन कोनांची एक भुजा सामाईक असते व असामाईक भुजांनी सरळ रेषा "
        "तयार होते, त्यांना रेषीय जोडीतील कोन म्हणतात. रेषीय जोडीतील कोन "
        "परस्परांचे पूरक कोन असतात."
    )
    solution_text = (
        f"Ans : ${angle2}^\\circ$.<br>"
        f"{definition_en}<br>"
        f"In the figure, ray {common_arm_math} is the common arm of "
        f"{ang1_math} and {ang2_math}, and their other arms, rays "
        f"{arm1_math} and {arm2_math}, together form a straight angle, "
        f"{straight_math}.<br>"
        f"So {ang1_math} and {ang2_math} are angles in a linear pair.<br>"
        f"{m_ang1_math} is given and we are asked to find out "
        f"{m_ang2_math}.<br>"
        f"From definition of supplementary angles, "
        f"${ang1_name} + {ang2_name} = 180^\\circ$.<br>"
        f"By putting the value of {ang1_math}, we get,<br>"
        f"${angle1}^\\circ + {ang2_name} = 180^\\circ$.<br>"
        f"Therefore, ${ang2_name} = 180^\\circ - {angle1}^\\circ = {angle2}^\\circ$.<br>"
        f"The other options are incorrect because the sum of angles in a linear pair is always 180°.<br>"
        f"Hence, ${angle2}^\\circ$ is the answer.<br>"
        f"#\n"
        f"उत्तर : ${angle2}^\\circ$.<br>"
        f"{definition_mr}<br>"
        f"आकृतीत, किरण {common_arm_math} ही {ang1_math} आणि {ang2_math} "
        f"यांची सामाईक भुजा आहे, आणि त्यांच्या असामाईक भुजा, किरण "
        f"{arm1_math} व {arm2_math}, मिळून सरळ कोन {straight_math} "
        f"तयार करतात.<br>"
        f"त्यामुळे {ang1_math} आणि {ang2_math} ही रेषीय जोडीतील कोन "
        f"आहेत.<br>"
        f"{m_ang1_math} दिलेले आहे आणि आपल्याला {m_ang2_math} काढायचे "
        f"आहे.<br>"
        f"पूरक कोनांच्या व्याख्येनुसार, "
        f"${ang1_name} + {ang2_name} = 180^\\circ$.<br>"
        f"या समीकरणात {ang1_math} ची किंमत ठेवल्यास, आपल्याला<br>"
        f"${angle1}^\\circ + {ang2_name} = 180^\\circ$ असे मिळते.<br>"
        f"म्हणून, ${ang2_name} = 180^\\circ - {angle1}^\\circ = {angle2}^\\circ$.<br>"
        f"इतर पर्याय अयोग्य आहेत कारण रेषीय जोडीतील कोनांच्या मापांची बेरीज नेहमी 180° असते.<br>"
        f"म्हणजेच, ${angle2}^\\circ$ हे उत्तर.<br>"
    )
    return solution_text

def generate_wrong_options(angle1, angle2):
    correct_str = f"${angle2}^\\circ$."

    first = f"${90 - angle1}^\\circ$."

    candidate_pool = [
        f"${angle1}^\\circ$.",
        f"${angle1 + 90}^\\circ$.",
        f"${360 - angle1}^\\circ$.",
        f"${abs(2 * angle1 - 180)}^\\circ$.",
    ]
    seen = {correct_str, first}
    pool = []
    for candidate in candidate_pool:
        if candidate not in seen:
            seen.add(candidate)
            pool.append(candidate)
    random.shuffle(pool)

    rest = pool[:2]
    while len(rest) < 2:
        candidate = f"${random.randint(1, 179)}^\\circ$."
        if candidate not in seen:
            seen.add(candidate)
            rest.append(candidate)

    return [first] + rest

def random_acute_angle():
    angle1 = random.randint(30, 88)
    while angle1 == 45:
        angle1 = random.randint(30, 88)
    return angle1

LETTER_POOL = [c for c in string.ascii_uppercase if c != 'I']

def unique_angle_measures(n):
    available = [a for a in range(30, 89) if a != 45]
    if n > len(available):
        raise ValueError(f"Only {len(available)} distinct acute angles available, need {n}")
    return random.sample(available, n)

def sequential_label_quads():
    pool = LETTER_POOL
    n_pool = len(pool)
    quads = []
    for start in range(n_pool - 3):
        p1, pv, p2, pray = pool[start], pool[start + 1], pool[start + 2], pool[start + 3]
        quads.append((p1, p2, pv, pray))
    for start in range(3, n_pool):
        p1, pv, p2, pray = pool[start], pool[start - 1], pool[start - 2], pool[start - 3]
        quads.append((p1, p2, pv, pray))
    return quads

def unique_label_quads(n):
    pool_quads = sequential_label_quads()
    random.shuffle(pool_quads)
    quads = list(pool_quads)
    while len(quads) < n:
        extra = list(pool_quads)
        random.shuffle(extra)
        quads.extend(extra)
    return quads[:n]

def unique_orientations(n):
    pool = [(r, flip) for r in range(0, 360, 10) for flip in (False, True)]
    if n > len(pool):
        raise ValueError(f"Only {len(pool)} distinct orientations available, need {n}")
    random.shuffle(pool)
    return pool[:n]

def build_rows(config):
    rows = []
    total = config.get("total_questions", 50)

    angles = unique_angle_measures(total)
    label_quads = unique_label_quads(total)
    orientations = unique_orientations(total)

    for i in range(1, total + 1):
        angle1 = angles[i - 1]
        angle2 = 180 - angle1
        labels = label_quads[i - 1]
        rotation, flip = orientations[i - 1]
        
        correct_answer = f"${angle2}^\\circ$."
        wrong_answers = generate_wrong_options(angle1, angle2)
        
        q_text_format = config["question_formats"][0]
        q_text = q_text_format.format(angle1=angle1)
        
        image_code = generate_linear_pair_svg(angle1, labels, rotation, flip)
        q_text_full = q_text + image_code
        
        solution_text = generate_solution(angle1, angle2, labels)
        q_type = pick_question_type(config.get("question_types"))
        
        row = [None] * len(COLUMNS)
        row[0] = i
        row[1] = q_type
        row[2] = int(config.get("answer_type", 1))
        row[3] = str(config.get("topic_number", "0403030103"))
        row[4] = q_text_full
        row[5] = correct_answer + "<br>"
        row[6] = None
        row[7] = None
        row[8] = None
        row[9] = wrong_answers[0] + "<br>"
        row[10] = wrong_answers[1] + "<br>"
        row[11] = wrong_answers[2] + "<br>"
        row[12] = int(config.get("time_in_seconds", 60))
        row[13] = int(config.get("DoD", 1))
        row[14] = None
        row[15] = str(config.get("contributor_email", ""))
        row[16] = solution_text
        row[17] = None
        row[18] = int(config.get("variation_number", 121))
        rows.append(row)
        
    if config.get("append_marker"):
        marker_row = ["****"] + [None] * 2 + ["****"] + [None] * (len(COLUMNS) - 4)
        rows.append(marker_row)
        
    return rows

def save_excel(rows, config):
    assign_no = config.get("assign_no", 1)
    topic_no = str(config.get("topic_number", "0403030103"))
    var_no = config.get("variation_number", "121")
    your_name = config.get("your_name", "Siddhi_Manjarekar")
    variety = config.get("variety", "50")
    
    filename = f"Geo_AI_Intern_{topic_no}_{var_no}_{variety}_Assign{assign_no}_{your_name}.xlsx"

    wb = xlsxwriter.Workbook(filename)

    # Sheet 0 (First Tab): Instruction Sheet (completely empty)
    ws_inst = wb.add_worksheet("Instruction")

    # Sheet 1 (Second Tab): Questions Sheet (main dataset)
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
                ws_q.set_column(c_i, c_i, 13, fmt_topic)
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
    assign_no = config.get("assign_no", 1)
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
<html>
<head>
    <meta charset="utf-8">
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