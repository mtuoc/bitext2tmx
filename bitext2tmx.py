import os
import sys

if getattr(sys, "frozen", False):
    os.environ["PYTORCH_JIT"] = "0"
    os.environ["TRANSFORMERS_NO_ADVISORY_WARNINGS"] = "1"
    os.environ["HF_HUB_DISABLE_SYMLINKS_WARNING"] = "1"
    os.environ["TOKENIZERS_PARALLELISM"] = "false"

    # Força la càrrega de les DLLs de PyTorch dins de _internal
    torch_lib = os.path.join(sys._MEIPASS, "torch", "lib")
    if os.path.isdir(torch_lib):
        os.environ["PATH"] = torch_lib + os.pathsep + os.environ.get("PATH", "")
        if hasattr(os, "add_dll_directory"):
            os.add_dll_directory(torch_lib)

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import xml.etree.ElementTree as ET
from xml.dom import minidom
import zipfile
import copy
import threading
import re

try:
    import regex
    HAS_REGEX = True
except ImportError:
    regex = re
    HAS_REGEX = False

try:
    from langdetect import detect, DetectorFactory
    DetectorFactory.seed = 0
    HAS_LANGDETECT = True
except ImportError:
    HAS_LANGDETECT = False


def get_resource_path(filename):
    """Returns the absolute path to a bundled resource (PyInstaller compatible)."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        base_path = sys._MEIPASS
    else:
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, filename)


def read_document(path):
    """Reads plain text from .txt, .docx, or .odt using only the Python standard library."""
    ext = os.path.splitext(path)[1].lower()

    if ext == ".docx":
        with zipfile.ZipFile(path, "r") as z:
            xml_content = z.read("word/document.xml")
        root = ET.fromstring(xml_content)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        paragraphs = []
        for p in root.findall(".//w:p", ns):
            texts = [t.text for t in p.findall(".//w:t", ns) if t.text]
            line = "".join(texts).strip()
            if line:
                paragraphs.append(line)
        return "\n".join(paragraphs)

    elif ext == ".odt":
        with zipfile.ZipFile(path, "r") as z:
            xml_content = z.read("content.xml")
        root = ET.fromstring(xml_content)
        paragraphs = []
        for elem in root.iter():
            tag = elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag
            if tag in ("p", "h"):
                line = "".join(elem.itertext()).strip()
                if line:
                    paragraphs.append(line)
        return "\n".join(paragraphs)

    else:
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                with open(path, "r", encoding=enc) as f:
                    return f.read()
            except UnicodeDecodeError:
                continue
        with open(path, "r", encoding="utf-8", errors="replace") as f:
            return f.read()


def detect_language(text, fallback="en"):
    """Detects ISO 639-1 language code from text using langdetect."""
    if not HAS_LANGDETECT or not text.strip():
        return fallback
    try:
        return detect(text[:5000])
    except Exception:
        return fallback


class SrxSegmenter:
    """
    SRX 2.0 segmenter based on MTUOC-segmenter's set-difference algorithm:
    break_points = sorted(candidate_break_points - non_break_points)
    """

    def __init__(self, srx_filepath=None):
        self.rules = {}
        self.map_rules = []
        self.srx_path = None
        if srx_filepath and os.path.isfile(srx_filepath):
            self.load(srx_filepath)

    def load(self, srx_filepath):
        tree = ET.parse(srx_filepath)
        root = tree.getroot()

        ns_match = re.match(r"\{([^}]+)\}", root.tag)
        ns = {"ns": ns_match.group(1)} if ns_match else {}
        prefix = "ns:" if ns else ""

        rules = {}
        for languagerule in root.findall(f".//{prefix}languagerule", ns):
            rule_name = languagerule.attrib.get("languagerulename")
            if not rule_name:
                continue

            current_rule = {"breaks": [], "non_breaks": []}
            for rule in languagerule.findall(f"{prefix}rule", ns):
                is_break = rule.attrib.get("break", "yes").lower() == "yes"
                holder = current_rule["breaks"] if is_break else current_rule["non_breaks"]

                bb_el = rule.find(f"{prefix}beforebreak", ns)
                ab_el = rule.find(f"{prefix}afterbreak", ns)
                before_text = "" if (bb_el is None or bb_el.text is None) else bb_el.text
                after_text = "" if (ab_el is None or ab_el.text is None) else ab_el.text
                holder.append((before_text, after_text))

            rules[rule_name] = current_rule

        map_rules = []
        for lm in root.findall(f".//{prefix}languagemap", ns):
            pat = lm.attrib.get("languagepattern", ".*")
            rname = lm.attrib.get("languagerulename", "")
            try:
                map_rules.append((re.compile(pat), rname))
            except Exception:
                continue

        self.rules = rules
        self.map_rules = map_rules
        self.srx_path = srx_filepath

    def _resolve_rule_name(self, lang_code):
        for pat, rname in self.map_rules:
            if (pat.fullmatch(lang_code) or pat.match(lang_code)) and rname in self.rules:
                return rname
        if lang_code in self.rules:
            return lang_code
        if "Generic" in self.rules:
            return "Generic"
        if "Default" in self.rules:
            return "Default"
        return next(iter(self.rules), None)

    def _get_break_points(self, regexes, source_text):
        points = set()
        for before, after in regexes:
            try:
                pattern = f"({before})({after})"
                for match in regex.finditer(pattern, source_text):
                    points.add(match.span(1)[1])
            except Exception:
                continue
        return points

    def segment_line(self, line, rule):
        non_break_points = self._get_break_points(rule.get("non_breaks", []), line)
        candidate_break_points = self._get_break_points(rule.get("breaks", []), line)
        break_points = sorted(candidate_break_points - non_break_points)

        segments = []
        for start, end in zip([0] + break_points, break_points + [len(line)]):
            chunk = line[start:end].strip()
            if chunk:
                segments.append(chunk)
        return segments

    def segment(self, text, lang_code="en"):
        lines = [l.strip() for l in text.splitlines() if l.strip()]
        if not self.rules or not HAS_REGEX:
            segments = []
            for line in lines:
                parts = re.split(r'(?<=[.!?…])\s+', line)
                segments.extend([p.strip() for p in parts if p.strip()])
            return segments

        rule_name = self._resolve_rule_name(lang_code)
        rule = self.rules.get(rule_name, {"breaks": [], "non_breaks": []})

        segments = []
        for line in lines:
            segments.extend(self.segment_line(line, rule))
        return segments


def _second_pass_merge_gaps(aligned_src, aligned_tgt, model, max_merge=4, min_improvement=0.01):
    """
    Segona passada amb look-ahead: només s'executa si hi ha cel·les buides.
    Si una fila parella té buits adjacents (esquerra o dreta), prova d'absorbir
    1, 2 o 3 frases seguides de cop i aplica la combinació amb millor similitud LaBSE.
    """
    if not any(not s or not t for s, t in zip(aligned_src, aligned_tgt)):
        return aligned_src, aligned_tgt

    src = list(aligned_src)
    tgt = list(aligned_tgt)

    def cos_sim(text_a, text_b):
        embs = model.encode([text_a, text_b], normalize_embeddings=True, show_progress_bar=False)
        return float(embs[0] @ embs[1])

    changed = True
    while changed:
        changed = False
        i = 0
        while i < len(src):
            s_cur, t_cur = src[i], tgt[i]
            if not s_cur or not t_cur:
                i += 1
                continue

            best_score = cos_sim(s_cur, t_cur) + min_improvement
            best_action = None  # (direction, k, new_s, new_t)

            for direction in (1, -1):
                orphans_t = []
                orphans_s = []
                for step in range(1, max_merge):
                    j = i + direction * step
                    if not (0 <= j < len(src)):
                        break
                    s_adj, t_adj = src[j], tgt[j]

                    # Orfes al DESTÍ (0:1) -> provar 1:2, 1:3, 1:4
                    if not s_adj and t_adj and not orphans_s:
                        orphans_t.append(t_adj)
                        seq = [t_cur] + orphans_t if direction == 1 else list(reversed(orphans_t)) + [t_cur]
                        cand_t = " ".join(seq).strip()
                        sc = cos_sim(s_cur, cand_t)
                        if sc > best_score:
                            best_score = sc
                            best_action = (direction, len(orphans_t), s_cur, cand_t)

                    # Orfes a l'ORIGEN (1:0) -> provar 2:1, 3:1, 4:1
                    elif s_adj and not t_adj and not orphans_t:
                        orphans_s.append(s_adj)
                        seq = [s_cur] + orphans_s if direction == 1 else list(reversed(orphans_s)) + [s_cur]
                        cand_s = " ".join(seq).strip()
                        sc = cos_sim(cand_s, t_cur)
                        if sc > best_score:
                            best_score = sc
                            best_action = (direction, len(orphans_s), cand_s, t_cur)
                    else:
                        break

            if best_action is not None:
                direction, k, new_s, new_t = best_action
                src[i] = new_s
                tgt[i] = new_t
                if direction == 1:
                    del src[i + 1 : i + 1 + k]
                    del tgt[i + 1 : i + 1 + k]
                else:
                    del src[i - k : i]
                    del tgt[i - k : i]
                    i -= k
                changed = True
            else:
                i += 1

    return src, tgt


def align_with_labse(src_list, tgt_list, model):
    """
    Two-pass aligner using LaBSE embeddings:
      - Pass 1: Dynamic programming for 1:1, 2:1, 1:2, 1:0 and 0:1.
      - Pass 2: Look-ahead merge ONLY where empty cells remain (handles 1:3, 1:4, 3:1, 4:1).
    """
    import numpy as np

    src = [s.strip() for s in src_list if s.strip()]
    tgt = [t.strip() for t in tgt_list if t.strip()]
    n, m = len(src), len(tgt)
    if n == 0 or m == 0:
        return src, tgt

    src_pairs = [f"{src[i]} {src[i+1]}" for i in range(n - 1)]
    tgt_pairs = [f"{tgt[j]} {tgt[j+1]}" for j in range(m - 1)]

    emb_src = model.encode(src, normalize_embeddings=True, show_progress_bar=False)
    emb_tgt = model.encode(tgt, normalize_embeddings=True, show_progress_bar=False)
    emb_src_pairs = (
        model.encode(src_pairs, normalize_embeddings=True, show_progress_bar=False)
        if src_pairs else np.empty((0, emb_src.shape[1]))
    )
    emb_tgt_pairs = (
        model.encode(tgt_pairs, normalize_embeddings=True, show_progress_bar=False)
        if tgt_pairs else np.empty((0, emb_tgt.shape[1]))
    )

    sim_1_1 = emb_src @ emb_tgt.T
    sim_2_1 = emb_src_pairs @ emb_tgt.T
    sim_1_2 = emb_src @ emb_tgt_pairs.T

    # Valors clau ajustats perquè no deixi buits innecessaris
    SKIP_PENALTY = 0.05
    MERGE_PENALTY = 0.10

    dp = np.full((n + 1, m + 1), -1e9, dtype=np.float32)
    bt = {}
    dp[0, 0] = 0.0

    for i in range(n + 1):
        for j in range(m + 1):
            curr = dp[i, j]
            if curr <= -1e8:
                continue

            if i < n and j < m:
                score = curr + float(sim_1_1[i, j])
                if score > dp[i + 1, j + 1]:
                    dp[i + 1, j + 1] = score
                    bt[(i + 1, j + 1)] = (i, j, "1:1")

            if i + 1 < n and j < m:
                score = curr + float(sim_2_1[i, j]) + MERGE_PENALTY
                if score > dp[i + 2, j + 1]:
                    dp[i + 2, j + 1] = score
                    bt[(i + 2, j + 1)] = (i, j, "2:1")

            if i < n and j + 1 < m:
                score = curr + float(sim_1_2[i, j]) + MERGE_PENALTY
                if score > dp[i + 1, j + 2]:
                    dp[i + 1, j + 2] = score
                    bt[(i + 1, j + 2)] = (i, j, "1:2")

            if i < n:
                score = curr + SKIP_PENALTY
                if score > dp[i + 1, j]:
                    dp[i + 1, j] = score
                    bt[(i + 1, j)] = (i, j, "1:0")

            if j < m:
                score = curr + SKIP_PENALTY
                if score > dp[i, j + 1]:
                    dp[i, j + 1] = score
                    bt[(i, j + 1)] = (i, j, "0:1")

    aligned_src, aligned_tgt = [], []
    ci, cj = n, m
    while (ci, cj) != (0, 0):
        pi, pj, move = bt[(ci, cj)]
        if move == "1:1":
            aligned_src.append(src[pi])
            aligned_tgt.append(tgt[pj])
        elif move == "2:1":
            aligned_src.append(f"{src[pi]} {src[pi+1]}")
            aligned_tgt.append(tgt[pj])
        elif move == "1:2":
            aligned_src.append(src[pi])
            aligned_tgt.append(f"{tgt[pj]} {tgt[pj+1]}")
        elif move == "1:0":
            aligned_src.append(src[pi])
            aligned_tgt.append("")
        elif move == "0:1":
            aligned_src.append("")
            aligned_tgt.append(tgt[pj])
        ci, cj = pi, pj

    aligned_src.reverse()
    aligned_tgt.reverse()

    aligned_src, aligned_tgt = _second_pass_merge_gaps(
        aligned_src, aligned_tgt, model, max_merge=4, min_improvement=0.01
    )

    return aligned_src, aligned_tgt


class Bitext2TmxApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Bitext2TMX (Python Edition)")
        self.root.geometry("1080x700")

        self.src_segments = []
        self.tgt_segments = []
        self.history = []
        self.labse_model = None

        default_srx = get_resource_path("segment.srx")
        self.segmenter = SrxSegmenter(default_srx if os.path.isfile(default_srx) else None)

        self.src_lang = tk.StringVar(value="en")
        self.tgt_lang = tk.StringVar(value="es")
        self.srx_label = tk.StringVar(
            value=f"SRX: {os.path.basename(self.segmenter.srx_path)}" if self.segmenter.srx_path else "SRX: None (basic)"
        )
        self.status_var = tk.StringVar(value="Ready.")

        self._build_ui()

    def _build_ui(self):
        menubar = tk.Menu(self.root)
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="Open source & target files...", command=self.open_files)
        file_menu.add_command(label="Load SRX file...", command=self.load_srx)
        file_menu.add_command(label="Save as TMX...", command=self.save_tmx)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.root.quit)
        menubar.add_cascade(label="File", menu=file_menu)
        self.root.config(menu=menubar)

        # Top toolbar: file actions & languages only
        top_frame = ttk.Frame(self.root, padding=5)
        top_frame.pack(fill=tk.X)

        ttk.Button(top_frame, text="Open files", command=self.open_files).pack(side=tk.LEFT, padx=3)
        ttk.Button(top_frame, text="Load SRX...", command=self.load_srx).pack(side=tk.LEFT, padx=3)
        ttk.Button(top_frame, text="Save TMX", command=self.save_tmx).pack(side=tk.LEFT, padx=3)

        ttk.Label(top_frame, text="Source lang:").pack(side=tk.LEFT, padx=(18, 2))
        ttk.Entry(top_frame, textvariable=self.src_lang, width=5).pack(side=tk.LEFT)
        ttk.Label(top_frame, text="Target lang:").pack(side=tk.LEFT, padx=(10, 2))
        ttk.Entry(top_frame, textvariable=self.tgt_lang, width=5).pack(side=tk.LEFT)

        ttk.Label(top_frame, textvariable=self.srx_label, foreground="#555").pack(side=tk.RIGHT, padx=6)

        # Main table
        table_frame = ttk.Frame(self.root, padding=(5, 5, 5, 0))
        table_frame.pack(fill=tk.BOTH, expand=True)

        columns = ("id", "src", "tgt")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", selectmode="browse")
        self.tree.heading("id", text="#")
        self.tree.heading("src", text="Source")
        self.tree.heading("tgt", text="Target")
        self.tree.column("id", width=45, minwidth=45, anchor=tk.CENTER, stretch=False)
        self.tree.column("src", width=490, minwidth=150, stretch=True)
        self.tree.column("tgt", width=490, minwidth=150, stretch=True)

        scrollbar = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<<TreeviewSelect>>", self.on_select)
        self.tree.bind("<Configure>", self._on_table_resize)

        # Editor panel aligned with table columns
        edit_frame = ttk.Frame(self.root, padding=5)
        edit_frame.pack(fill=tk.X)

        edit_frame.columnconfigure(0, minsize=45)
        edit_frame.columnconfigure(1, weight=1, uniform="editor_cols")
        edit_frame.columnconfigure(2, weight=1, uniform="editor_cols")
        edit_frame.columnconfigure(3, minsize=17)

        left_frame = ttk.Frame(edit_frame, padding=(0, 0, 3, 0))
        left_frame.grid(row=0, column=1, sticky="ew")
        ttk.Label(left_frame, text="Source Editor:").pack(anchor=tk.W)
        self.txt_src = tk.Text(left_frame, height=4, wrap=tk.WORD)
        self.txt_src.pack(fill=tk.X)
        btn_left = ttk.Frame(left_frame)
        btn_left.pack(fill=tk.X, pady=3)
        ttk.Button(btn_left, text="Join with next", command=lambda: self.join_next("src")).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_left, text="Split at cursor", command=lambda: self.split_at_cursor("src")).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_left, text="Insert blank", command=lambda: self.insert_blank("src")).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_left, text="Delete & shift up", command=lambda: self.delete_cell("src")).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_left, text="Apply text", command=lambda: self.apply_edit("src")).pack(side=tk.RIGHT, padx=2)

        right_frame = ttk.Frame(edit_frame, padding=(3, 0, 0, 0))
        right_frame.grid(row=0, column=2, sticky="ew")
        ttk.Label(right_frame, text="Target Editor:").pack(anchor=tk.W)
        self.txt_tgt = tk.Text(right_frame, height=4, wrap=tk.WORD)
        self.txt_tgt.pack(fill=tk.X)
        btn_right = ttk.Frame(right_frame)
        btn_right.pack(fill=tk.X, pady=3)
        ttk.Button(btn_right, text="Join with next", command=lambda: self.join_next("tgt")).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_right, text="Split at cursor", command=lambda: self.split_at_cursor("tgt")).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_right, text="Insert blank", command=lambda: self.insert_blank("tgt")).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_right, text="Delete & shift up", command=lambda: self.delete_cell("tgt")).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_right, text="Apply text", command=lambda: self.apply_edit("tgt")).pack(side=tk.RIGHT, padx=2)

        # Bottom global operations bar
        global_ops_frame = ttk.Frame(self.root, padding=(5, 2, 5, 6))
        global_ops_frame.pack(fill=tk.X)

        inner_ops = ttk.Frame(global_ops_frame)
        inner_ops.pack(anchor=tk.CENTER)
        ttk.Button(inner_ops, text="Undo", command=self.undo).pack(side=tk.LEFT, padx=4)
        ttk.Button(inner_ops, text="Delete row", command=self.delete_row).pack(side=tk.LEFT, padx=4)
        ttk.Button(inner_ops, text="Remove empty rows", command=self.remove_empty).pack(side=tk.LEFT, padx=4)
        self.btn_align = ttk.Button(inner_ops, text="Auto-align (LaBSE)", command=self.start_auto_align)
        self.btn_align.pack(side=tk.LEFT, padx=(12, 4))

        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W, padding=(6, 2))
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)

    def _on_table_resize(self, event):
        available = event.width - 45
        if available > 200:
            half = available // 2
            self.tree.column("src", width=half)
            self.tree.column("tgt", width=available - half)

    def _save_state(self):
        self.history.append((copy.deepcopy(self.src_segments), copy.deepcopy(self.tgt_segments)))
        if len(self.history) > 30:
            self.history.pop(0)

    def undo(self):
        if not self.history:
            return
        self.src_segments, self.tgt_segments = self.history.pop()
        self._refresh_table()
        self.status_var.set("Last action undone.")

    def load_srx(self):
        srx_path = filedialog.askopenfilename(
            title="Select SRX segmentation rules file",
            filetypes=[("SRX files", "*.srx *.xml"), ("All files", "*.*")]
        )
        if not srx_path:
            return
        try:
            self.segmenter.load(srx_path)
            self.srx_label.set(f"SRX: {os.path.basename(srx_path)}")
            self.status_var.set(f"Loaded SRX rules from {os.path.basename(srx_path)}")
        except Exception as e:
            messagebox.showerror("SRX Error", f"Could not load SRX file:\n{e}")

    def open_files(self):
        file_types = [
            ("Supported files", "*.txt *.docx *.odt"),
            ("Text files", "*.txt"),
            ("Word documents", "*.docx"),
            ("OpenDocument text", "*.odt"),
            ("All files", "*.*"),
        ]
        src_path = filedialog.askopenfilename(title="Select SOURCE file", filetypes=file_types)
        if not src_path:
            return
        tgt_path = filedialog.askopenfilename(title="Select TARGET file", filetypes=file_types)
        if not tgt_path:
            return

        try:
            src_text = read_document(src_path)
            tgt_text = read_document(tgt_path)
        except Exception as e:
            messagebox.showerror("Error opening files", f"Could not read the selected files:\n{e}")
            return

        detected_src = detect_language(src_text, self.src_lang.get())
        detected_tgt = detect_language(tgt_text, self.tgt_lang.get())
        self.src_lang.set(detected_src)
        self.tgt_lang.set(detected_tgt)

        self._save_state()
        self.src_segments = self.segmenter.segment(src_text, detected_src)
        self.tgt_segments = self.segmenter.segment(tgt_text, detected_tgt)
        self._balance_lengths()
        self._refresh_table()

        notes = []
        if not HAS_LANGDETECT:
            notes.append("install langdetect")
        if not HAS_REGEX:
            notes.append("install regex")
        note_str = f" ({', '.join(notes)})" if notes else ""
        self.status_var.set(
            f"Loaded {len(self.src_segments)} rows | Detected: {detected_src} -> {detected_tgt}{note_str}"
        )

    def start_auto_align(self):
        if not self.src_segments and not self.tgt_segments:
            messagebox.showwarning("No data", "Please open source and target files first.")
            return

        self.btn_align.config(state=tk.DISABLED)
        self.status_var.set("Loading LaBSE model and aligning segments... (first run may download ~1.8 GB)")

        src_copy = copy.deepcopy(self.src_segments)
        tgt_copy = copy.deepcopy(self.tgt_segments)

        def worker():
            import traceback
            try:
                from sentence_transformers import SentenceTransformer
                if self.labse_model is None:
                    self.labse_model = SentenceTransformer("sentence-transformers/LaBSE")
                aligned_src, aligned_tgt = align_with_labse(src_copy, tgt_copy, self.labse_model)
                self.root.after(0, lambda: self._on_align_done(aligned_src, aligned_tgt))
            except Exception:
                tb = traceback.format_exc()
                print(tb)
                self.root.after(0, lambda msg=tb: self._on_align_error(msg))

        threading.Thread(target=worker, daemon=True).start()

    def _on_align_done(self, aligned_src, aligned_tgt):
        self._save_state()
        self.src_segments = aligned_src
        self.tgt_segments = aligned_tgt
        self._refresh_table()
        self.btn_align.config(state=tk.NORMAL)
        self.status_var.set(f"Auto-alignment complete: {len(self.src_segments)} rows.")

    def _on_align_error(self, msg):
        self.btn_align.config(state=tk.NORMAL)
        self.status_var.set("Auto-alignment failed.")
        messagebox.showerror("Auto-align Error", msg)

    def _balance_lengths(self):
        max_len = max(len(self.src_segments), len(self.tgt_segments))
        while len(self.src_segments) < max_len:
            self.src_segments.append("")
        while len(self.tgt_segments) < max_len:
            self.tgt_segments.append("")

    def _refresh_table(self, select_idx=None):
        self.tree.delete(*self.tree.get_children())
        self._balance_lengths()
        for i, (s, t) in enumerate(zip(self.src_segments, self.tgt_segments)):
            self.tree.insert("", tk.END, iid=str(i), values=(i + 1, s, t))
        if select_idx is not None and 0 <= select_idx < len(self.src_segments):
            self.tree.selection_set(str(select_idx))
            self.tree.see(str(select_idx))
            self.on_select(None)

    def _get_selected_idx(self):
        sel = self.tree.selection()
        if not sel:
            return None
        return int(sel[0])

    def on_select(self, event):
        idx = self._get_selected_idx()
        if idx is None:
            return
        self.txt_src.delete("1.0", tk.END)
        self.txt_src.insert("1.0", self.src_segments[idx])
        self.txt_tgt.delete("1.0", tk.END)
        self.txt_tgt.insert("1.0", self.tgt_segments[idx])

    def apply_edit(self, side):
        idx = self._get_selected_idx()
        if idx is None:
            return
        self._save_state()
        if side == "src":
            self.src_segments[idx] = self.txt_src.get("1.0", tk.END).strip()
        else:
            self.tgt_segments[idx] = self.txt_tgt.get("1.0", tk.END).strip()
        self._refresh_table(idx)

    def join_next(self, side):
        idx = self._get_selected_idx()
        if idx is None:
            return
        target = self.src_segments if side == "src" else self.tgt_segments
        if idx + 1 >= len(target):
            return
        self._save_state()
        target[idx] = f"{target[idx]} {target[idx + 1]}".strip()
        del target[idx + 1]
        self._refresh_table(idx)

    def split_at_cursor(self, side):
        idx = self._get_selected_idx()
        if idx is None:
            return
        widget = self.txt_src if side == "src" else self.txt_tgt
        target = self.src_segments if side == "src" else self.tgt_segments

        text_before = widget.get("1.0", tk.INSERT).strip()
        text_after = widget.get(tk.INSERT, tk.END).strip()
        if not text_after:
            return
        self._save_state()
        target[idx] = text_before
        target.insert(idx + 1, text_after)
        self._refresh_table(idx)

    def insert_blank(self, side):
        idx = self._get_selected_idx()
        if idx is None:
            return
        self._save_state()
        target = self.src_segments if side == "src" else self.tgt_segments
        target.insert(idx, "")
        self._refresh_table(idx)

    def delete_cell(self, side):
        idx = self._get_selected_idx()
        if idx is None:
            return
        self._save_state()
        target = self.src_segments if side == "src" else self.tgt_segments
        del target[idx]
        self._refresh_table(min(idx, max(0, len(target) - 1)))

    def delete_row(self):
        idx = self._get_selected_idx()
        if idx is None:
            return
        self._save_state()
        del self.src_segments[idx]
        del self.tgt_segments[idx]
        new_idx = min(idx, max(0, len(self.src_segments) - 1))
        self._refresh_table(new_idx if self.src_segments else None)

    def remove_empty(self):
        self._save_state()
        paired = [(s, t) for s, t in zip(self.src_segments, self.tgt_segments) if s.strip() or t.strip()]
        self.src_segments = [p[0] for p in paired]
        self.tgt_segments = [p[1] for p in paired]
        self._refresh_table()

    def save_tmx(self):
        if not self.src_segments and not self.tgt_segments:
            messagebox.showwarning("No data", "There are no segments to save.")
            return
        out_path = filedialog.asksaveasfilename(
            title="Save TMX file",
            defaultextension=".tmx",
            filetypes=[("TMX files", "*.tmx"), ("All files", "*.*")]
        )
        if not out_path:
            return

        tmx = ET.Element("tmx", version="1.4")
        ET.SubElement(tmx, "header", {
            "creationtool": "Bitext2TMX Python",
            "creationtoolversion": "2.6",
            "datatype": "PlainText",
            "segtype": "sentence",
            "adminlang": "en",
            "srclang": self.src_lang.get(),
            "o-tmf": "unknown"
        })
        body = ET.SubElement(tmx, "body")

        for s, t in zip(self.src_segments, self.tgt_segments):
            if not s.strip() and not t.strip():
                continue
            tu = ET.SubElement(body, "tu")
            tuv_s = ET.SubElement(tu, "tuv", {"xml:lang": self.src_lang.get()})
            ET.SubElement(tuv_s, "seg").text = s
            tuv_t = ET.SubElement(tu, "tuv", {"xml:lang": self.tgt_lang.get()})
            ET.SubElement(tuv_t, "seg").text = t

        raw_xml = ET.tostring(tmx, encoding="utf-8")
        pretty_xml = minidom.parseString(raw_xml).toprettyxml(indent="  ", encoding="utf-8")

        try:
            with open(out_path, "wb") as f:
                f.write(pretty_xml)
            messagebox.showinfo("Saved", f"TMX file successfully saved to:\n{out_path}")
        except Exception as e:
            messagebox.showerror("Error saving file", f"Could not save TMX file:\n{e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = Bitext2TmxApp(root)
    root.mainloop()
