import ctypes
import os
import tkinter as tk
from tkinter import filedialog
import docx_converter

# ダークカーキ（迷彩・ミリタリーOD色）配色パレット
KHAKI_BG = "#232B1E"        # メイン背景（深いミリタリーオリーブ）
KHAKI_PANEL = "#2E3827"     # 枠内背景（ODグリーン・カーキ）
KHAKI_BTN = "#435238"       # ボタン背景（迷彩カーキグリーン）
KHAKI_BTN_ACT = "#556847"   # ボタン押下・ホバー時
KHAKI_INPUT = "#192015"     # 入力欄・選択ボックス背景
KHAKI_FG = "#EEF2E8"        # メイン文字色（生成り白）
KHAKI_ACCENT = "#C8DBB8"    # 枠タイトル文字色（ライトオリーブ）
KHAKI_BORDER = "#566948"    # 枠線色

def apply_dark_titlebar(win):
    try:
        win.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(win.winfo_id())
        value = ctypes.c_int(2)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(value), ctypes.sizeof(value))
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 19, ctypes.byref(value), ctypes.sizeof(value))
    except Exception:
        pass

def show_khaki_msg(parent, title: str, message: str):
    dlg = tk.Toplevel(parent)
    dlg.title(title)
    w, h = 440, 185
    dlg.geometry(f"{w}x{h}+{(dlg.winfo_screenwidth()-w)//2}+{(dlg.winfo_screenheight()-h)//2}")
    dlg.resizable(False, False)
    dlg.configure(bg=KHAKI_BG)
    apply_dark_titlebar(dlg)

    tk.Label(
        dlg, text=message, font=("Yu Gothic UI", 9),
        bg=KHAKI_BG, fg=KHAKI_FG, justify="left", wraplength=400
    ).pack(expand=True, padx=20, pady=(16, 8))

    btn = tk.Button(
        dlg, text="OK", font=("Yu Gothic UI", 9, "bold"), width=12,
        bg=KHAKI_BTN, fg=KHAKI_FG, activebackground=KHAKI_BTN_ACT, activeforeground=KHAKI_FG,
        relief="groove", command=dlg.destroy
    )
    btn.pack(pady=(0, 14))
    btn.focus_set()
    dlg.bind("<Return>", lambda e: dlg.destroy())
    dlg.bind("<Escape>", lambda e: dlg.destroy())
    dlg.grab_set()
    parent.wait_window(dlg)

class DocxConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Word(.docx) → カクヨム記法テキスト 一括変換ツール")
        self.root.geometry("860x430")
        self.root.resizable(False, False)
        self.root.configure(bg=KHAKI_BG)
        apply_dark_titlebar(self.root)

        self.split_mode_var = tk.BooleanVar(value=True)
        self.also_merged_var = tk.BooleanVar(value=True)
        self.pipe_char_var = tk.StringVar(value="|")
        self.h1_indent_var = tk.IntVar(value=0)
        self.h2_indent_var = tk.IntVar(value=0)
        self.same_folder_var = tk.BooleanVar(value=True)
        self.custom_out_dir = ""

        self._build_ui()

    def _build_ui(self):
        pad_x = 18

        title_lbl = tk.Label(
            self.root,
            text="Word（.docx）→ カクヨム記法テキスト 変換ツール",
            font=("Yu Gothic UI", 13, "bold"),
            bg=KHAKI_BG,
            fg=KHAKI_ACCENT,
        )
        title_lbl.pack(pady=(12, 2))

        desc_lbl = tk.Label(
            self.root,
            text="Wordのルビを「|親文字《ルビ》」、傍点を「《《文字》》」へ自動変換してUTF-8のプレーンテキスト（.txt）に出力します。",
            font=("Yu Gothic UI", 9),
            bg=KHAKI_BG,
            fg=KHAKI_FG,
        )
        desc_lbl.pack(pady=(0, 10))

        cols_frame = tk.Frame(self.root, bg=KHAKI_BG)
        cols_frame.pack(fill="x", padx=pad_x, pady=(0, 10))

        left_col = tk.Frame(cols_frame, bg=KHAKI_BG)
        left_col.pack(side="left", fill="both", expand=True, padx=(0, 8))

        right_col = tk.Frame(cols_frame, bg=KHAKI_BG)
        right_col.pack(side="left", fill="both", expand=True, padx=(8, 0))

        mode_frame = tk.LabelFrame(
            left_col,
            text=" 分割出力設定 ",
            font=("Yu Gothic UI", 9, "bold"),
            bg=KHAKI_PANEL,
            fg=KHAKI_ACCENT,
            highlightbackground=KHAKI_BORDER,
            padx=10,
            pady=6,
        )
        mode_frame.pack(fill="x", pady=(0, 8))

        rb_split = tk.Radiobutton(
            mode_frame,
            text="見出し1ごとに章別 .txt へ分割出力する（推奨）",
            variable=self.split_mode_var,
            value=True,
            font=("Yu Gothic UI", 9),
            bg=KHAKI_PANEL,
            fg=KHAKI_FG,
            selectcolor=KHAKI_INPUT,
            activebackground=KHAKI_PANEL,
            activeforeground=KHAKI_FG,
            command=self._toggle_merged_option,
        )
        rb_split.pack(anchor="w")

        self.chk_also_merged = tk.Checkbutton(
            mode_frame,
            text="章別分割時、統合版（結合）.txt も同時出力",
            variable=self.also_merged_var,
            font=("Yu Gothic UI", 9),
            bg=KHAKI_PANEL,
            fg=KHAKI_FG,
            selectcolor=KHAKI_INPUT,
            activebackground=KHAKI_PANEL,
            activeforeground=KHAKI_FG,
            disabledforeground="#7A8273",
        )
        self.chk_also_merged.pack(anchor="w", padx=(20, 0), pady=(1, 2))

        rb_single = tk.Radiobutton(
            mode_frame,
            text="分割せず、1つの .txt ファイルにまとめて出力する",
            variable=self.split_mode_var,
            value=False,
            font=("Yu Gothic UI", 9),
            bg=KHAKI_PANEL,
            fg=KHAKI_FG,
            selectcolor=KHAKI_INPUT,
            activebackground=KHAKI_PANEL,
            activeforeground=KHAKI_FG,
            command=self._toggle_merged_option,
        )
        rb_single.pack(anchor="w", pady=(2, 0))

        pipe_frame = tk.LabelFrame(
            left_col,
            text=" ルビのパイプ記号設定 ",
            font=("Yu Gothic UI", 9, "bold"),
            bg=KHAKI_PANEL,
            fg=KHAKI_ACCENT,
            highlightbackground=KHAKI_BORDER,
            padx=10,
            pady=6,
        )
        pipe_frame.pack(fill="x")

        rb_half = tk.Radiobutton(
            pipe_frame,
            text="半角パイプ（ |親文字《ルビ》 ）",
            variable=self.pipe_char_var,
            value="|",
            font=("Yu Gothic UI", 9),
            bg=KHAKI_PANEL,
            fg=KHAKI_FG,
            selectcolor=KHAKI_INPUT,
            activebackground=KHAKI_PANEL,
            activeforeground=KHAKI_FG,
        )
        rb_half.pack(anchor="w")

        rb_full = tk.Radiobutton(
            pipe_frame,
            text="全角パイプ（ ｜親文字《ルビ》 ）",
            variable=self.pipe_char_var,
            value="｜",
            font=("Yu Gothic UI", 9),
            bg=KHAKI_PANEL,
            fg=KHAKI_FG,
            selectcolor=KHAKI_INPUT,
            activebackground=KHAKI_PANEL,
            activeforeground=KHAKI_FG,
        )
        rb_full.pack(anchor="w", pady=(2, 0))

        indent_frame = tk.LabelFrame(
            right_col,
            text=" 見出しの自動字下げ設定（全角スペース挿入・任意） ",
            font=("Yu Gothic UI", 9, "bold"),
            bg=KHAKI_PANEL,
            fg=KHAKI_ACCENT,
            highlightbackground=KHAKI_BORDER,
            padx=10,
            pady=6,
        )
        indent_frame.pack(fill="x", pady=(0, 8))

        h1_row = tk.Frame(indent_frame, bg=KHAKI_PANEL)
        h1_row.pack(fill="x", pady=(0, 2))
        tk.Label(h1_row, text="見出し1（章）：", font=("Yu Gothic UI", 9), width=13, anchor="w", bg=KHAKI_PANEL, fg=KHAKI_FG).pack(side="left")
        for val, label in [(0, "なし"), (1, "1字"), (2, "2字"), (3, "3字"), (4, "4字"), (5, "5字")]:
            tk.Radiobutton(
                h1_row,
                text=label,
                variable=self.h1_indent_var,
                value=val,
                font=("Yu Gothic UI", 9),
                bg=KHAKI_PANEL,
                fg=KHAKI_FG,
                selectcolor=KHAKI_INPUT,
                activebackground=KHAKI_PANEL,
                activeforeground=KHAKI_FG,
            ).pack(side="left", padx=(0, 2))

        h2_row = tk.Frame(indent_frame, bg=KHAKI_PANEL)
        h2_row.pack(fill="x")
        tk.Label(h2_row, text="見出し2（節）：", font=("Yu Gothic UI", 9), width=13, anchor="w", bg=KHAKI_PANEL, fg=KHAKI_FG).pack(side="left")
        for val, label in [(0, "なし"), (1, "1字"), (2, "2字"), (3, "3字"), (4, "4字"), (5, "5字")]:
            tk.Radiobutton(
                h2_row,
                text=label,
                variable=self.h2_indent_var,
                value=val,
                font=("Yu Gothic UI", 9),
                bg=KHAKI_PANEL,
                fg=KHAKI_FG,
                selectcolor=KHAKI_INPUT,
                activebackground=KHAKI_PANEL,
                activeforeground=KHAKI_FG,
            ).pack(side="left", padx=(0, 2))

        opt_frame = tk.LabelFrame(
            right_col,
            text=" 出力先フォルダ設定 ",
            font=("Yu Gothic UI", 9, "bold"),
            bg=KHAKI_PANEL,
            fg=KHAKI_ACCENT,
            highlightbackground=KHAKI_BORDER,
            padx=10,
            pady=6,
        )
        opt_frame.pack(fill="x")

        rb1 = tk.Radiobutton(
            opt_frame,
            text="元のWordファイルと同じフォルダに出力する",
            variable=self.same_folder_var,
            value=True,
            font=("Yu Gothic UI", 9),
            bg=KHAKI_PANEL,
            fg=KHAKI_FG,
            selectcolor=KHAKI_INPUT,
            activebackground=KHAKI_PANEL,
            activeforeground=KHAKI_FG,
            command=self._toggle_out_dir,
        )
        rb1.pack(anchor="w")

        sub_frame = tk.Frame(opt_frame, bg=KHAKI_PANEL)
        sub_frame.pack(fill="x", pady=(4, 0))

        rb2 = tk.Radiobutton(
            sub_frame,
            text="指定フォルダ：",
            variable=self.same_folder_var,
            value=False,
            font=("Yu Gothic UI", 9),
            bg=KHAKI_PANEL,
            fg=KHAKI_FG,
            selectcolor=KHAKI_INPUT,
            activebackground=KHAKI_PANEL,
            activeforeground=KHAKI_FG,
            command=self._toggle_out_dir,
        )
        rb2.pack(side="left")

        self.dir_label = tk.Label(
            sub_frame,
            text="（未選択）",
            font=("Yu Gothic UI", 9),
            bg=KHAKI_PANEL,
            fg="#A3B097",
            width=22,
            anchor="w",
        )
        self.dir_label.pack(side="left", padx=(2, 4))

        self.dir_btn = tk.Button(
            sub_frame,
            text="参照...",
            font=("Yu Gothic UI", 9),
            bg=KHAKI_BTN,
            fg=KHAKI_FG,
            activebackground=KHAKI_BTN_ACT,
            activeforeground=KHAKI_FG,
            disabledforeground="#7A8273",
            relief="groove",
            state="disabled",
            command=self._select_out_dir,
        )
        self.dir_btn.pack(side="left")

        btn_frame = tk.Frame(self.root, bg=KHAKI_BG)
        btn_frame.pack(fill="x", padx=pad_x, pady=(4, 8))

        btn_file = tk.Button(
            btn_frame,
            text="📄 Wordファイル（.docx）を選んで変換\n（複数選択可）",
            font=("Yu Gothic UI", 9, "bold"),
            bg=KHAKI_BTN,
            fg=KHAKI_FG,
            activebackground=KHAKI_BTN_ACT,
            activeforeground=KHAKI_FG,
            relief="groove",
            height=2,
            command=self.select_files_and_convert,
        )
        btn_file.pack(side="left", expand=True, fill="x", padx=(0, 5))

        btn_folder = tk.Button(
            btn_frame,
            text="📁 フォルダ内の .docx を一括変換\n（サブフォルダは除外）",
            font=("Yu Gothic UI", 9, "bold"),
            bg=KHAKI_BTN,
            fg=KHAKI_FG,
            activebackground=KHAKI_BTN_ACT,
            activeforeground=KHAKI_FG,
            relief="groove",
            height=2,
            command=self.select_folder_and_convert,
        )
        btn_folder.pack(side="left", expand=True, fill="x", padx=5)

        btn_merge_txt = tk.Button(
            btn_frame,
            text="📑 分割済み .txt フォルダを1本に結合\n（_統合版_フォルダ名.txt を出力）",
            font=("Yu Gothic UI", 9, "bold"),
            bg=KHAKI_BTN,
            fg=KHAKI_FG,
            activebackground=KHAKI_BTN_ACT,
            activeforeground=KHAKI_FG,
            relief="groove",
            height=2,
            command=self.select_txt_folder_and_merge,
        )
        btn_merge_txt.pack(side="left", expand=True, fill="x", padx=(5, 0))

        self.status_lbl = tk.Label(
            self.root,
            text="待機中：変換するWordファイルまたはフォルダを選択してください。",
            font=("Yu Gothic UI", 9),
            bg=KHAKI_BG,
            fg=KHAKI_ACCENT,
        )
        self.status_lbl.pack(pady=(2, 0))

    def _toggle_merged_option(self):
        if self.split_mode_var.get():
            self.chk_also_merged.config(state="normal")
        else:
            self.chk_also_merged.config(state="disabled")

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
            short_path = folder if len(folder) <= 24 else "..." + folder[-21:]
            self.dir_label.config(text=short_path, fg=KHAKI_FG)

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
        also_merged = self.also_merged_var.get()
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
                count = docx_converter.process_file(
                    path, out_dir, split_mode, also_merged, pipe_char, h1_indent, h2_indent
                )
                success_docx += 1
                total_txt_files += count
                base_name = os.path.splitext(os.path.basename(path))[0]
                last_open_dir = os.path.join(out_dir, docx_converter.sanitize_filename(base_name))
            except Exception as e:
                errors.append(f"・{os.path.basename(path)}: {e}")

        self.status_lbl.config(
            text=f"完了：Word {success_docx}件 → テキスト {total_txt_files}ファイルを出力しました。"
        )

        if errors:
            err_msg = "\n".join(errors[:5])
            show_khaki_msg(
                self.root,
                "一部エラーが発生しました",
                f"成功：{success_docx}件 / 失敗：{len(errors)}件\n\n{err_msg}",
            )
        else:
            show_khaki_msg(
                self.root,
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
            show_khaki_msg(self.root, "ファイルなし", "選択したフォルダ内に .docx ファイルが見つかりませんでした。")
            return
        self._run_batch(files)

    def select_txt_folder_and_merge(self):
        src_folder = filedialog.askdirectory(title="結合したい分割済み .txt フォルダを選択")
        if not src_folder:
            return

        if self.same_folder_var.get():
            out_dir = os.path.normpath(src_folder)
        else:
            if not self.custom_out_dir:
                self._select_out_dir()
            out_dir = self.custom_out_dir if self.custom_out_dir else os.path.normpath(src_folder)

        self.status_lbl.config(text=f"結合中：{os.path.basename(src_folder)}")
        self.root.update()

        try:
            count, out_path = docx_converter.merge_txt_folder(src_folder, out_dir)
            if count == 0:
                self.status_lbl.config(text="待機中：変換するWordファイルまたはフォルダを選択してください。")
                show_khaki_msg(self.root, "ファイルなし", "選択したフォルダ内に結合対象の .txt ファイルが見つかりませんでした。")
                return

            self.status_lbl.config(text=f"結合完了：{count}ファイルを1本にまとめました。")
            show_khaki_msg(
                self.root,
                "結合完了",
                f"{count} 個の .txt ファイルを1本に結合しました！\n\n保存先：\n{out_path}",
            )
            if os.path.isdir(out_dir):
                os.startfile(out_dir)
            self.root.destroy()
        except Exception as e:
            self.status_lbl.config(text="エラーが発生しました。")
            show_khaki_msg(self.root, "結合エラー", f"結合中にエラーが発生しました：\n{e}")

if __name__ == "__main__":
    root = tk.Tk()
    app = DocxConverterApp(root)
    root.mainloop()