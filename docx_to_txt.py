import os
import re
import zipfile
import xml.etree.ElementTree as ET
import tkinter as tk
from tkinter import filedialog, messagebox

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

# === ここまで前半 ===
# === ここから後半 ===

def process_file(docx_path, out_dir, split_mode, pipe_char, h1_indent, h2_indent):
    base_name = os.path.splitext(os.path.basename(docx_path))[0]
    work_dir = os.path.join(out_dir, sanitize_filename(base_name))
    os.makedirs(work_dir, exist_ok=True)

    if not split_mode:
        converted_text = convert_docx_single(docx_path, pipe_char, h1_indent, h2_indent)
        out_path = os.path.join(work_dir, f"{sanitize_filename(base_name)}.txt")
        with open(out_path, "w", encoding="utf-8", newline="\n") as f:
            f.write(converted_text)
        return 1

    chapters = convert_docx_split_chapters(docx_path, pipe_char, h1_indent, h2_indent)
    if not chapters:
        return 0

    start_idx = 0 if (len(chapters) > 1 and chapters[0][0] == "冒頭") else 1
    written = 0

    for offset, (title, content) in enumerate(chapters):
        num = start_idx + offset
        safe_title = sanitize_filename(title)
        file_name = f"{num:03d}_{safe_title}.txt"
        out_path = os.path.join(work_dir, file_name)
        with open(out_path, "w", encoding="utf-8", newline="\n") as f:
            f.write(content)
        written += 1

    return written

class DocxConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Word(.docx) → カクヨム記法テキスト 一括変換ツール")
        self.root.geometry("580x560")
        self.root.resizable(False, False)

        self.split_mode_var = tk.BooleanVar(value=True)
        self.pipe_char_var = tk.StringVar(value="|")
        self.h1_indent_var = tk.IntVar(value=0)
        self.h2_indent_var = tk.IntVar(value=0)
        self.same_folder_var = tk.BooleanVar(value=True)
        self.custom_out_dir = ""

        self._build_ui()

    def _build_ui(self):
        pad_x = 20

        title_lbl = tk.Label(
            self.root,
            text="Word（.docx）→ カクヨム記法テキスト 変換ツール",
            font=("Yu Gothic UI", 13, "bold"),
        )
        title_lbl.pack(pady=(14, 4))

        desc_lbl = tk.Label(
            self.root,
            text="Wordのルビを「|親文字《ルビ》」、傍点を「《《文字》》」へ自動変換して\nUTF-8のプレーンテキスト（.txt）に出力します。",
            font=("Yu Gothic UI", 9),
            fg="#333333",
            justify="center",
        )
        desc_lbl.pack(pady=(0, 10))

        mode_frame = tk.LabelFrame(
            self.root,
            text=" 分割出力設定 ",
            font=("Yu Gothic UI", 9, "bold"),
            padx=12,
            pady=6,
        )
        mode_frame.pack(fill="x", padx=pad_x, pady=(0, 8))

        rb_split = tk.Radiobutton(
            mode_frame,
            text="アウトラインレベル1（見出し1）ごとに章別 .txt へ分割出力する（推奨）",
            variable=self.split_mode_var,
            value=True,
            font=("Yu Gothic UI", 9),
        )
        rb_split.pack(anchor="w")

        rb_single = tk.Radiobutton(
            mode_frame,
            text="分割せず、1つの .txt ファイルにまとめて出力する",
            variable=self.split_mode_var,
            value=False,
            font=("Yu Gothic UI", 9),
        )
        rb_single.pack(anchor="w", pady=(2, 0))

        pipe_frame = tk.LabelFrame(
            self.root,
            text=" ルビのパイプ記号設定 ",
            font=("Yu Gothic UI", 9, "bold"),
            padx=12,
            pady=6,
        )
        pipe_frame.pack(fill="x", padx=pad_x, pady=(0, 8))

        rb_half = tk.Radiobutton(
            pipe_frame,
            text="半角パイプを使う（例：|親文字《ルビ》）",
            variable=self.pipe_char_var,
            value="|",
            font=("Yu Gothic UI", 9),
        )
        rb_half.pack(side="left", padx=(0, 20))

        rb_full = tk.Radiobutton(
            pipe_frame,
            text="全角パイプを使う（例：｜親文字《ルビ》）",
            variable=self.pipe_char_var,
            value="｜",
            font=("Yu Gothic UI", 9),
        )
        rb_full.pack(side="left")

        indent_frame = tk.LabelFrame(
            self.root,
            text=" 見出しの自動字下げ設定（全角スペース挿入・任意） ",
            font=("Yu Gothic UI", 9, "bold"),
            padx=12,
            pady=6,
        )
        indent_frame.pack(fill="x", padx=pad_x, pady=(0, 8))

        h1_row = tk.Frame(indent_frame)
        h1_row.pack(fill="x", pady=(0, 2))
        tk.Label(h1_row, text="見出しレベル1（章）：", font=("Yu Gothic UI", 9), width=18, anchor="w").pack(side="left")
        for val, label in [(0, "なし"), (1, "1文字"), (2, "2文字"), (3, "3文字"), (4, "4文字"), (5, "5文字")]:
            tk.Radiobutton(
                h1_row,
                text=label,
                variable=self.h1_indent_var,
                value=val,
                font=("Yu Gothic UI", 9),
            ).pack(side="left", padx=(0, 6))

        h2_row = tk.Frame(indent_frame)
        h2_row.pack(fill="x")
        tk.Label(h2_row, text="見出しレベル2（節）：", font=("Yu Gothic UI", 9), width=18, anchor="w").pack(side="left")
        for val, label in [(0, "なし"), (1, "1文字"), (2, "2文字"), (3, "3文字"), (4, "4文字"), (5, "5文字")]:
            tk.Radiobutton(
                h2_row,
                text=label,
                variable=self.h2_indent_var,
                value=val,
                font=("Yu Gothic UI", 9),
            ).pack(side="left", padx=(0, 6))

        opt_frame = tk.LabelFrame(
            self.root,
            text=" 出力先フォルダ設定 ",
            font=("Yu Gothic UI", 9, "bold"),
            padx=12,
            pady=6,
        )
        opt_frame.pack(fill="x", padx=pad_x, pady=(0, 12))

        rb1 = tk.Radiobutton(
            opt_frame,
            text="元のWordファイルと同じフォルダに出力する",
            variable=self.same_folder_var,
            value=True,
            font=("Yu Gothic UI", 9),
            command=self._toggle_out_dir,
        )
        rb1.pack(anchor="w")

        sub_frame = tk.Frame(opt_frame)
        sub_frame.pack(fill="x", pady=(4, 0))

        rb2 = tk.Radiobutton(
            sub_frame,
            text="指定フォルダに出力：",
            variable=self.same_folder_var,
            value=False,
            font=("Yu Gothic UI", 9),
            command=self._toggle_out_dir,
        )
        rb2.pack(side="left")

        self.dir_label = tk.Label(
            sub_frame,
            text="（未選択）",
            font=("Yu Gothic UI", 9),
            fg="#666666",
            width=30,
            anchor="w",
        )
        self.dir_label.pack(side="left", padx=(2, 6))

        self.dir_btn = tk.Button(
            sub_frame,
            text="参照...",
            font=("Yu Gothic UI", 9),
            state="disabled",
            command=self._select_out_dir,
        )
        self.dir_btn.pack(side="left")

        btn_frame = tk.Frame(self.root)
        btn_frame.pack(fill="x", padx=pad_x, pady=(2, 8))

        btn_file = tk.Button(
            btn_frame,
            text="📄 Wordファイル（.docx）を選んで変換\n（複数選択可）",
            font=("Yu Gothic UI", 10, "bold"),
            bg="#2b5b84",
            fg="white",
            height=2,
            command=self.select_files_and_convert,
        )
        btn_file.pack(side="left", expand=True, fill="x", padx=(0, 6))

        btn_folder = tk.Button(
            btn_frame,
            text="📁 フォルダ内の .docx を一括変換\n（サブフォルダは除外）",
            font=("Yu Gothic UI", 10, "bold"),
            bg="#3b7a57",
            fg="white",
            height=2,
            command=self.select_folder_and_convert,
        )
        btn_folder.pack(side="left", expand=True, fill="x", padx=(6, 0))

        self.status_lbl = tk.Label(
            self.root,
            text="待機中：変換するWordファイルまたはフォルダを選択してください。",
            font=("Yu Gothic UI", 9),
            fg="#444444",
        )
        self.status_lbl.pack(pady=(4, 0))

    def _toggle_out_dir(self):
        if self.same_folder_var.get():
            self.dir_btn.config(state="disabled")
        else:
            self.dir_btn.config(state="normal")
            if not self.custom_out_dir:
                self._select_out_dir()

    def _select_out_dir(self):
        folder = filedialog.askdirectory(title="出力先フォルダを選択")
        if folder:
            self.custom_out_dir = folder
            short_path = folder if len(folder) <= 34 else "..." + folder[-31:]
            self.dir_label.config(text=short_path, fg="#000000")

    def _get_target_dir(self, src_file):
        if self.same_folder_var.get():
            return os.path.dirname(src_file)
        if not self.custom_out_dir:
            self._select_out_dir()
        return self.custom_out_dir if self.custom_out_dir else os.path.dirname(src_file)

    def _run_batch(self, file_list):
        if not file_list:
            return

        split_mode = self.split_mode_var.get()
        pipe_char = self.pipe_char_var.get()
        h1_indent = self.h1_indent_var.get()
        h2_indent = self.h2_indent_var.get()
        success_docx = 0
        total_txt_files = 0
        errors = []
        last_open_dir = ""

        for idx, path in enumerate(file_list, 1):
            self.status_lbl.config(
                text=f"変換中 ({idx}/{len(file_list)})：{os.path.basename(path)}"
            )
            self.root.update()
            try:
                out_dir = self._get_target_dir(path)
                count = process_file(path, out_dir, split_mode, pipe_char, h1_indent, h2_indent)
                success_docx += 1
                total_txt_files += count
                base_name = os.path.splitext(os.path.basename(path))[0]
                last_open_dir = os.path.join(out_dir, sanitize_filename(base_name))
            except Exception as e:
                errors.append(f"・{os.path.basename(path)}: {e}")

        self.status_lbl.config(
            text=f"完了：Word {success_docx}件 → テキスト {total_txt_files}ファイルを出力しました。"
        )

        if errors:
            err_msg = "\n".join(errors[:5])
            messagebox.showwarning(
                "一部エラーが発生しました",
                f"成功：{success_docx}件 / 失敗：{len(errors)}件\n\n{err_msg}",
            )
        else:
            messagebox.showinfo(
                "変換完了",
                f"すべての変換が完了しました！\nWord {success_docx}件 から 合計 {total_txt_files} 個の .txt ファイルを出力しました。",
            )

        if last_open_dir and os.path.isdir(last_open_dir):
            os.startfile(last_open_dir)

        self.root.destroy()

    def select_files_and_convert(self):
        files = filedialog.askopenfilenames(
            title="変換するWordファイルを選択（複数選択可）",
            filetypes=[("Word文書", "*.docx")],
        )
        if files:
            self._run_batch(list(files))

    def select_folder_and_convert(self):
        folder = filedialog.askdirectory(title="Wordファイルが入ったフォルダを選択")
        if not folder:
            return
        files = [
            os.path.join(folder, f)
            for f in sorted(os.listdir(folder))
            if f.lower().endswith(".docx") and not f.startswith("~$")
        ]
        if not files:
            messagebox.showinfo("ファイルなし", "選択したフォルダ内に .docx ファイルが見つかりませんでした。")
            return
        self._run_batch(files)

if __name__ == "__main__":
    root = tk.Tk()
    app = DocxConverterApp(root)
    root.mainloop()