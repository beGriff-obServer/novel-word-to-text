import os
import re
import zipfile
import xml.etree.ElementTree as ET

W_NS = "{http://" + "schemas.openxmlformats.org" + "/wordprocessingml/2006/main}"


def get_run_text(r_elem):
    texts = []
    for elem in r_elem.iter():
        if elem.tag == f"{W_NS}t":
            if elem.text:
                texts.append(elem.text)
        elif elem.tag == f"{W_NS}tab":
            texts.append("\t")
        elif elem.tag in (f"{W_NS}br", f"{W_NS}cr"):
            if elem.attrib.get(f"{W_NS}type") != "page":
                texts.append("\n")
    return "".join(texts)


def is_emphasis_run(r_elem):
    rPr = r_elem.find(f"{W_NS}rPr")
    if rPr is None:
        return False
    em = rPr.find(f"{W_NS}em")
    if em is None:
        return False
    val = em.attrib.get(f"{W_NS}val", "")
    return val not in ("", "none")


def extract_ruby_text(ruby_elem, pipe_char):
    rt_elem = ruby_elem.find(f"{W_NS}rt")
    base_elem = ruby_elem.find(f"{W_NS}rubyBase")

    rt_parts = []
    if rt_elem is not None:
        for t in rt_elem.iter(f"{W_NS}t"):
            if t.text:
                rt_parts.append(t.text)

    base_parts = []
    if base_elem is not None:
        for t in base_elem.iter(f"{W_NS}t"):
            if t.text:
                base_parts.append(t.text)

    rt_str = "".join(rt_parts)
    base_str = "".join(base_parts)

    if base_str and rt_str:
        return f"{pipe_char}{base_str}《{rt_str}》"
    return base_str


def parse_paragraph(p_elem, pipe_char):
    tokens = []

    def walk(node):
        for child in node:
            tag = child.tag
            if tag == f"{W_NS}ruby":
                tokens.append(("ruby", extract_ruby_text(child, pipe_char)))
            elif tag == f"{W_NS}r":
                if child.find(f"{W_NS}ruby") is not None:
                    walk(child)
                else:
                    txt = get_run_text(child)
                    if txt:
                        if is_emphasis_run(child):
                            tokens.append(("em", txt))
                        else:
                            tokens.append(("text", txt))
            elif tag in (
                f"{W_NS}hyperlink",
                f"{W_NS}ins",
                f"{W_NS}smartTag",
                f"{W_NS}sdt",
                f"{W_NS}sdtContent",
            ):
                walk(child)
            elif tag == f"{W_NS}del":
                continue

    walk(p_elem)

    merged = []
    for kind, val in tokens:
        if kind == "em":
            if merged and merged[-1][0] == "em":
                merged[-1] = ("em", merged[-1][1] + val)
            else:
                merged.append(("em", val))
        else:
            merged.append((kind, val))

    result = []
    for kind, val in merged:
        if kind == "em":
            result.append(f"《《{val}》》")
        else:
            result.append(val)

    return "".join(result)

def load_style_outline_levels(zf):
    raw_levels = {}
    based_on = {}
    style_names = {}

    if "word/styles.xml" not in zf.namelist():
        return raw_levels

    styles_bytes = zf.read("word/styles.xml")
    styles_root = ET.fromstring(styles_bytes)

    for style in styles_root.findall(f"{W_NS}style"):
        if style.attrib.get(f"{W_NS}type") != "paragraph":
            continue
        style_id = style.attrib.get(f"{W_NS}styleId", "")
        if not style_id:
            continue

        b_elem = style.find(f"{W_NS}basedOn")
        if b_elem is not None:
            parent_id = b_elem.attrib.get(f"{W_NS}val", "")
            if parent_id:
                based_on[style_id] = parent_id

        name_elem = style.find(f"{W_NS}name")
        if name_elem is not None:
            name_val = name_elem.attrib.get(f"{W_NS}val", "").lower()
            style_names[style_id] = name_val
            if name_val in ("heading 1", "見出し 1", "見出し1"):
                raw_levels[style_id] = 0
            elif name_val in ("heading 2", "見出し 2", "見出し2"):
                raw_levels[style_id] = 1

        if style_id.lower() in ("heading1", "1"):
            raw_levels[style_id] = 0
        elif style_id.lower() in ("heading2", "2"):
            raw_levels[style_id] = 1

        pPr = style.find(f"{W_NS}pPr")
        if pPr is not None:
            out_lvl = pPr.find(f"{W_NS}outlineLvl")
            if out_lvl is not None:
                val = out_lvl.attrib.get(f"{W_NS}val", "")
                if val.isdigit():
                    raw_levels[style_id] = int(val)

    resolved_levels = {}
    for sid in set(list(raw_levels.keys()) + list(based_on.keys()) + list(style_names.keys())):
        curr = sid
        visited = set()
        while curr and curr not in visited:
            visited.add(curr)
            if curr in raw_levels:
                resolved_levels[sid] = raw_levels[curr]
                break
            curr = based_on.get(curr)

    return resolved_levels

def get_paragraph_outline_level(p_elem, style_levels):
    pPr = p_elem.find(f"{W_NS}pPr")
    if pPr is None:
        return None

    out_lvl = pPr.find(f"{W_NS}outlineLvl")
    if out_lvl is not None:
        val = out_lvl.attrib.get(f"{W_NS}val", "")
        if val.isdigit():
            return int(val)

    pStyle = pPr.find(f"{W_NS}pStyle")
    if pStyle is not None:
        style_id = pStyle.attrib.get(f"{W_NS}val", "")
        if style_id in style_levels:
            return style_levels[style_id]
        if style_id.lower() in ("heading1", "1"):
            return 0
        if style_id.lower() in ("heading2", "2"):
            return 1

    return None

def apply_indent(line_text, indent_spaces):
    if indent_spaces <= 0:
        return line_text
    stripped = line_text.lstrip(" \t　")
    return ("　" * indent_spaces) + stripped

def sanitize_filename(name):
    clean = re.sub(r"[｜|]([^《]+)《[^》]+》", r"\1", name)
    clean = re.sub(r"《《([^》]+)》》", r"\1", clean)
    clean = clean.strip(" \t\r\n　")
    replacements = {
        "\\": "￥",
        "/": "／",
        ":": "：",
        "*": "＊",
        "?": "？",
        '"': "”",
        "<": "＜",
        ">": "＞",
        "|": "｜",
        "\t": " ",
        "\n": " ",
        "\r": "",
    }
    for k, v in replacements.items():
        clean = clean.replace(k, v)
    clean = re.sub(r"[ \t　]+", " ", clean).strip()
    if len(clean) > 60:
        clean = clean[:60].strip()
    return clean if clean else "無題"

def clean_kakuyomu_text(lines):
    text = "\n".join(lines)
    text = re.sub(r"》》\s*《《", "", text)
    return text

def natural_sort_key(text):
    return [int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", text)]

def read_text_auto_encoding(file_path):
    for enc in ("utf-8-sig", "utf-8", "cp932", "shift_jis"):
        try:
            with open(file_path, "r", encoding=enc) as f:
                return f.read()
        except UnicodeDecodeError:
            continue
    with open(file_path, "r", encoding="utf-8", errors="replace") as f:
        return f.read()

def merge_txt_folder(src_folder, out_dir):
    txt_files = [
        f for f in os.listdir(src_folder)
        if f.lower().endswith(".txt") and not f.startswith("_統合版_")
    ]
    txt_files.sort(key=natural_sort_key)

    if not txt_files:
        return 0, ""

    contents = []
    for fname in txt_files:
        fpath = os.path.join(src_folder, fname)
        if not os.path.isfile(fpath):
            continue
        text = read_text_auto_encoding(fpath)
        text = text.replace("\r\n", "\n").replace("\r", "\n").strip("\n")
        contents.append(text)

    if not contents:
        return 0, ""

    merged_text = "\n\n\n".join(contents)
    folder_name = sanitize_filename(os.path.basename(os.path.normpath(src_folder)))
    out_path = os.path.join(out_dir, f"_統合版_{folder_name}.txt")
    with open(out_path, "w", encoding="utf-8", newline="\n") as f:
        f.write(merged_text)

    return len(contents), out_path

def convert_docx_single(docx_path, pipe_char, h1_indent, h2_indent):
    with zipfile.ZipFile(docx_path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            raise ValueError("有効なWord文書（word/document.xml）が見つかりません。")
        style_levels = load_style_outline_levels(zf)
        xml_bytes = zf.read("word/document.xml")

    root = ET.fromstring(xml_bytes)
    body = root.find(f"{W_NS}body")
    if body is None:
        return ""

    lines = []
    for child in body:
        if child.tag == f"{W_NS}p":
            line_text = parse_paragraph(child, pipe_char)
            if line_text.strip(" \t\r\n　"):
                lvl = get_paragraph_outline_level(child, style_levels)
                if lvl == 0:
                    line_text = apply_indent(line_text, h1_indent)
                elif lvl == 1:
                    line_text = apply_indent(line_text, h2_indent)
            lines.append(line_text)
        elif child.tag == f"{W_NS}tbl":
            for p in child.iter(f"{W_NS}p"):
                lines.append(parse_paragraph(p, pipe_char))

    return clean_kakuyomu_text(lines)

def convert_docx_split_chapters(docx_path, pipe_char, h1_indent, h2_indent):
    with zipfile.ZipFile(docx_path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            raise ValueError("有効なWord文書（word/document.xml）が見つかりません。")
        style_levels = load_style_outline_levels(zf)
        xml_bytes = zf.read("word/document.xml")

    root = ET.fromstring(xml_bytes)
    body = root.find(f"{W_NS}body")
    if body is None:
        return []

    chapters = []
    current_title = "冒頭"
    current_lines = []
    has_started_chapter = False

    for child in body:
        if child.tag == f"{W_NS}p":
            line_text = parse_paragraph(child, pipe_char)
            has_content = bool(line_text.strip(" \t\r\n　"))
            lvl = get_paragraph_outline_level(child, style_levels) if has_content else None

            if lvl == 0:
                if has_started_chapter or any(l.strip(" \t\r\n　") for l in current_lines):
                    chapters.append((current_title, clean_kakuyomu_text(current_lines)))
                current_title = line_text.strip(" \t\r\n　")
                formatted_line = apply_indent(line_text, h1_indent)
                current_lines = [formatted_line]
                has_started_chapter = True
            else:
                if lvl == 1:
                    line_text = apply_indent(line_text, h2_indent)
                current_lines.append(line_text)
        elif child.tag == f"{W_NS}tbl":
            for p in child.iter(f"{W_NS}p"):
                current_lines.append(parse_paragraph(p, pipe_char))

    if has_started_chapter or any(l.strip(" \t\r\n　") for l in current_lines):
        chapters.append((current_title, clean_kakuyomu_text(current_lines)))

    return chapters

def process_file(docx_path, out_dir, split_mode, also_merged, pipe_char, h1_indent, h2_indent):
    base_name = os.path.splitext(os.path.basename(docx_path))[0]
    safe_base = sanitize_filename(base_name)
    work_dir = os.path.join(out_dir, safe_base)
    os.makedirs(work_dir, exist_ok=True)

    if not split_mode:
        chapters = convert_docx_split_chapters(docx_path, pipe_char, h1_indent, h2_indent)
        converted_text = "\n\n\n".join(content.strip("\n") for _, content in chapters) if chapters else ""
        out_path = os.path.join(work_dir, f"{safe_base}.txt")
        with open(out_path, "w", encoding="utf-8", newline="\n") as f:
            f.write(converted_text)
        return 1

    chapters = convert_docx_split_chapters(docx_path, pipe_char, h1_indent, h2_indent)
    if not chapters:
        return 0

    start_idx = 0 if (len(chapters) > 1 and chapters[0][0] == "冒頭") else 1
    written = 0
    merged_parts = []

    for offset, (title, content) in enumerate(chapters):
        num = start_idx + offset
        safe_title = sanitize_filename(title)
        file_name = f"{num:03d}_{safe_title}.txt"
        out_path = os.path.join(work_dir, file_name)
        with open(out_path, "w", encoding="utf-8", newline="\n") as f:
            f.write(content)
        written += 1
        if also_merged:
            merged_parts.append(content.strip("\n"))

    if also_merged and merged_parts:
        merged_path = os.path.join(work_dir, f"_統合版_{safe_base}.txt")
        with open(merged_path, "w", encoding="utf-8", newline="\n") as f:
            f.write("\n\n\n".join(merged_parts))
        written += 1

    return written