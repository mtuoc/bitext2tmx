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
import csv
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

try:
    import fasttext
    HAS_FASTTEXT = True
except ImportError:
    HAS_FASTTEXT = False

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    from odf.opendocument import OpenDocumentSpreadsheet, load as odf_load
    from odf.table import Table, TableRow, TableCell
    from odf.text import P
    from odf import teletype
    HAS_ODFPY = True
except ImportError:
    HAS_ODFPY = False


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


def _write_csv(filepath, headers, rows):
    with open(filepath, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        writer.writerows(rows)


def write_spreadsheet_multilevel(filepath, headers, seg_rows, para_rows):
    """
    Exporta l'alineació en dos nivells:
      - .csv: crea dos fitxers: <nom>-seg.csv i <nom>-para.csv
      - .xlsx (openpyxl): un fitxer amb dues pestanyes: 'Segments' i 'Paragraphs'
      - .ods (odfpy): un fitxer amb dues pestanyes: 'Segments' i 'Paragraphs'
    Retorna una llista amb les rutes dels fitxers creats.
    """
    base, ext = os.path.splitext(filepath)
    ext = ext.lower()

    if ext == ".xlsx":
        if not HAS_OPENPYXL:
            raise ImportError(
                "Cal instal·lar 'openpyxl' per exportar a Excel (.xlsx):\n\npip install openpyxl"
            )
        wb = openpyxl.Workbook()

        ws_seg = wb.active
        ws_seg.title = "Segments"
        ws_seg.append(headers)
        for r in seg_rows:
            ws_seg.append(r)

        ws_para = wb.create_sheet(title="Paragraphs")
        ws_para.append(headers)
        for r in para_rows:
            ws_para.append(r)

        wb.save(filepath)
        return [filepath]

    elif ext == ".ods":
        if not HAS_ODFPY:
            raise ImportError(
                "Cal instal·lar 'odfpy' per exportar a Calc (.ods):\n\npip install odfpy"
            )
        doc = OpenDocumentSpreadsheet()

        def add_sheet(name, rows):
            table = Table(name=name)
            tr_h = TableRow()
            for h in headers:
                tc = TableCell(valuetype="string")
                tc.addElement(P(text=str(h)))
                tr_h.addElement(tc)
            table.addElement(tr_h)

            for row in rows:
                tr = TableRow()
                for cell in row:
                    tc = TableCell(valuetype="string")
                    tc.addElement(P(text="" if cell is None else str(cell)))
                    tr.addElement(tc)
                table.addElement(tr)
            doc.spreadsheet.addElement(table)

        add_sheet("Segments", seg_rows)
        add_sheet("Paragraphs", para_rows)
        doc.save(filepath)
        return [filepath]

    else:
        for suffix in ("-seg", "-para"):
            if base.endswith(suffix):
                base = base[: -len(suffix)]
        seg_path = f"{base}-seg.csv"
        para_path = f"{base}-para.csv"
        _write_csv(seg_path, headers, seg_rows)
        _write_csv(para_path, headers, para_rows)
        return [seg_path, para_path]


def read_spreadsheet(filepath):
    """
    Llegeix una taula des de .csv, .xlsx (openpyxl) o .ods (odfpy).
    En .xlsx/.ods intenta llegir la pestanya 'Segments' si existeix; si no, la primera.
    Retorna (headers, rows).
    """
    ext = os.path.splitext(filepath)[1].lower()

    if ext == ".xlsx":
        if not HAS_OPENPYXL:
            raise ImportError(
                "Cal instal·lar 'openpyxl' per obrir fitxers Excel (.xlsx):\n\npip install openpyxl"
            )
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        ws = wb["Segments"] if "Segments" in wb.sheetnames else wb.active
        all_rows = [
            ["" if c is None else str(c) for c in row]
            for row in ws.iter_rows(values_only=True)
        ]
        wb.close()

    elif ext == ".ods":
        if not HAS_ODFPY:
            raise ImportError(
                "Cal instal·lar 'odfpy' per obrir fitxers Calc (.ods):\n\npip install odfpy"
            )
        doc = odf_load(filepath)
        tables = doc.getElementsByType(Table)
        if not tables:
            return [], []
        target_table = tables[0]
        for t in tables:
            if t.getAttribute("name") == "Segments":
                target_table = t
                break
        all_rows = []
        for tr in target_table.getElementsByType(TableRow):
            row_vals = []
            for tc in tr.getElementsByType(TableCell):
                repeat = tc.getAttribute("numbercolumnsrepeated")
                repeat_count = int(repeat) if repeat else 1
                if repeat_count > 100:
                    continue
                ps = tc.getElementsByType(P)
                text = "\n".join(teletype.extractText(p) for p in ps).strip() if ps else ""
                row_vals.extend([text] * repeat_count)
            while row_vals and row_vals[-1] == "":
                row_vals.pop()
            if row_vals:
                all_rows.append(row_vals)

    else:
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                with open(filepath, "r", encoding=enc, newline="") as f:
                    all_rows = list(csv.reader(f))
                break
            except UnicodeDecodeError:
                continue
        else:
            with open(filepath, "r", encoding="utf-8", errors="replace", newline="") as f:
                all_rows = list(csv.reader(f))

    if not all_rows:
        return [], []
    return all_rows[0], all_rows[1:]


def build_aligned_paragraphs(src_segs, tgt_segs, src_pids, tgt_pids):
    """
    Reconstrueix els paràgrafs alineats a partir dels segments i els seus conjunts de para_id.
    Agrupa files consecutives fins que TAN l'origen COM el destí canvien de paràgraf.
    Els segments orfes (cel·la buida / set buit) dins d'un paràgraf queden absorbits al seu paràgraf.
    """
    para_rows = []
    cur_s_parts = []
    cur_t_parts = []
    cur_s_ids = set()
    cur_t_ids = set()

    for s, t, s_ids, t_ids in zip(src_segs, tgt_segs, src_pids, tgt_pids):
        s_clean = s.strip()
        t_clean = t.strip()
        if not s_clean and not t_clean:
            continue

        s_ids = set(s_ids) if s_ids else set()
        t_ids = set(t_ids) if t_ids else set()

        has_current = bool(cur_s_parts or cur_t_parts)
        if has_current:
            s_changed = bool(s_ids) and bool(cur_s_ids) and cur_s_ids.isdisjoint(s_ids)
            t_changed = bool(t_ids) and bool(cur_t_ids) and cur_t_ids.isdisjoint(t_ids)

            if s_changed and t_changed:
                para_rows.append([
                    len(para_rows) + 1,
                    " ".join(cur_s_parts).strip(),
                    " ".join(cur_t_parts).strip(),
                ])
                cur_s_parts, cur_t_parts = [], []
                cur_s_ids, cur_t_ids = set(), set()

        if s_clean:
            cur_s_parts.append(s_clean)
        if t_clean:
            cur_t_parts.append(t_clean)
        cur_s_ids.update(s_ids)
        cur_t_ids.update(t_ids)

    if cur_s_parts or cur_t_parts:
        para_rows.append([
            len(para_rows) + 1,
            " ".join(cur_s_parts).strip(),
            " ".join(cur_t_parts).strip(),
        ])

    return para_rows


class LanguageDetector:
    """Wrapper per detectar llengües amb langdetect o fasttext (lid.176.bin)."""

    def __init__(self):
        self._ft_model = None
        self._ft_model_path = None

    def _ensure_fasttext_model(self, model_path):
        if not HAS_FASTTEXT:
            raise ImportError(
                "fasttext no està instal·lat.\nInstal·la'l amb: pip install fasttext-wheel"
            )
        if not model_path or not os.path.isfile(model_path):
            raise FileNotFoundError(
                f"No s'ha trobat el model FastText a:\n{model_path}\n\n"
                "Revisa la ruta a la pestanya Config."
            )
        if self._ft_model is None or self._ft_model_path != model_path:
            self._ft_model = fasttext.load_model(model_path)
            self._ft_model_path = model_path

    def detect(self, text, method="langdetect", fasttext_model_path=None, fallback="en"):
        sample = text[:5000].strip()
        if not sample:
            return fallback

        if method == "fasttext":
            self._ensure_fasttext_model(fasttext_model_path)
            clean_sample = " ".join(sample.splitlines())
            try:
                labels, _ = self._ft_model.predict(clean_sample, k=1)
            except ValueError:
                import numpy as np
                orig_array = np.array
                try:
                    np.array = lambda obj, *args, **kwargs: orig_array(
                        obj, *args, **{k_arg: v_arg for k_arg, v_arg in kwargs.items() if k_arg != "copy"}
                    )
                    labels, _ = self._ft_model.predict(clean_sample, k=1)
                finally:
                    np.array = orig_array

            if labels:
                return labels[0].replace("__label__", "").strip()
            return fallback

        if not HAS_LANGDETECT:
            return fallback
        try:
            return detect(sample)
        except Exception:
            return fallback


def compute_pair_metrics(src_texts, tgt_texts, model, lang_detector, method, ft_path):
    """
    Calcula per a cada parell (src, tgt):
      - llengua detectada de src
      - llengua detectada de tgt
      - similitud cosinus LaBSE entre src i tgt (float o "" si alguna cel·la és buida)
    """
    n = len(src_texts)
    if n == 0:
        return [], [], []

    s_langs = [
        lang_detector.detect(s, method=method, fasttext_model_path=ft_path, fallback="")
        if s.strip() else ""
        for s in src_texts
    ]
    t_langs = [
        lang_detector.detect(t, method=method, fasttext_model_path=ft_path, fallback="")
        if t.strip() else ""
        for t in tgt_texts
    ]

    sims = [""] * n
    valid_indices = [
        i for i in range(n)
        if src_texts[i].strip() and tgt_texts[i].strip()
    ]
    if valid_indices:
        v_src = [src_texts[i].strip() for i in valid_indices]
        v_tgt = [tgt_texts[i].strip() for i in valid_indices]
        emb_s = model.encode(v_src, normalize_embeddings=True, show_progress_bar=False)
        emb_t = model.encode(v_tgt, normalize_embeddings=True, show_progress_bar=False)
        for pos, idx in enumerate(valid_indices):
            sims[idx] = round(float(emb_s[pos] @ emb_t[pos]), 4)

    return s_langs, t_langs, sims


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

    def segment_with_paragraphs(self, text, lang_code="en"):
        """Retorna (segments, para_ids) on cada element de para_ids és un set({idx_paragraf})."""
        lines = [l.strip() for l in text.splitlines() if l.strip()]
        segments = []
        para_ids = []

        if not self.rules or not HAS_REGEX:
            for p_idx, line in enumerate(lines):
                parts = [p.strip() for p in re.split(r'(?<=[.!?…])\s+', line) if p.strip()]
                for p in parts:
                    segments.append(p)
                    para_ids.append({p_idx})
            return segments, para_ids

        rule_name = self._resolve_rule_name(lang_code)
        rule = self.rules.get(rule_name, {"breaks": [], "non_breaks": []})

        for p_idx, line in enumerate(lines):
            parts = self.segment_line(line, rule)
            for p in parts:
                segments.append(p)
                para_ids.append({p_idx})
        return segments, para_ids

    def segment(self, text, lang_code="en"):
        segs, _ = self.segment_with_paragraphs(text, lang_code)
        return segs


def _second_pass_merge_gaps(aligned_src, aligned_tgt, src_pids, tgt_pids, model, max_merge=4, min_improvement=0.01):
    if not any(not s or not t for s, t in zip(aligned_src, aligned_tgt)):
        return aligned_src, aligned_tgt, src_pids, tgt_pids

    src = list(aligned_src)
    tgt = list(aligned_tgt)
    spids = [set(p) for p in src_pids]
    tpids = [set(p) for p in tgt_pids]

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
            best_action = None

            for direction in (1, -1):
                orphans_t, orphans_t_ids = [], []
                orphans_s, orphans_s_ids = [], []
                for step in range(1, max_merge):
                    j = i + direction * step
                    if not (0 <= j < len(src)):
                        break
                    s_adj, t_adj = src[j], tgt[j]

                    if not s_adj and t_adj and not orphans_s:
                        orphans_t.append(t_adj)
                        orphans_t_ids.append(tpids[j])
                        seq = [t_cur] + orphans_t if direction == 1 else list(reversed(orphans_t)) + [t_cur]
                        cand_t = " ".join(seq).strip()
                        sc = cos_sim(s_cur, cand_t)
                        if sc > best_score:
                            merged_ids = set(tpids[i])
                            for oid in orphans_t_ids:
                                merged_ids.update(oid)
                            best_score = sc
                            best_action = (direction, len(orphans_t), s_cur, cand_t, set(spids[i]), merged_ids)

                    elif s_adj and not t_adj and not orphans_t:
                        orphans_s.append(s_adj)
                        orphans_s_ids.append(spids[j])
                        seq = [s_cur] + orphans_s if direction == 1 else list(reversed(orphans_s)) + [s_cur]
                        cand_s = " ".join(seq).strip()
                        sc = cos_sim(cand_s, t_cur)
                        if sc > best_score:
                            merged_ids = set(spids[i])
                            for oid in orphans_s_ids:
                                merged_ids.update(oid)
                            best_score = sc
                            best_action = (direction, len(orphans_s), cand_s, t_cur, merged_ids, set(tpids[i]))
                    else:
                        break

            if best_action is not None:
                direction, k, new_s, new_t, new_s_ids, new_t_ids = best_action
                src[i] = new_s
                tgt[i] = new_t
                spids[i] = new_s_ids
                tpids[i] = new_t_ids
                if direction == 1:
                    del src[i + 1 : i + 1 + k]
                    del tgt[i + 1 : i + 1 + k]
                    del spids[i + 1 : i + 1 + k]
                    del tpids[i + 1 : i + 1 + k]
                else:
                    del src[i - k : i]
                    del tgt[i - k : i]
                    del spids[i - k : i]
                    del tpids[i - k : i]
                    i -= k
                changed = True
            else:
                i += 1

    return src, tgt, spids, tpids


def align_with_labse(src_list, tgt_list, src_pids_in, tgt_pids_in, model):
    import numpy as np

    src_pairs_data = [(s.strip(), set(p)) for s, p in zip(src_list, src_pids_in) if s.strip()]
    tgt_pairs_data = [(t.strip(), set(p)) for t, p in zip(tgt_list, tgt_pids_in) if t.strip()]

    src = [x[0] for x in src_pairs_data]
    src_p_clean = [x[1] for x in src_pairs_data]
    tgt = [x[0] for x in tgt_pairs_data]
    tgt_p_clean = [x[1] for x in tgt_pairs_data]

    n, m = len(src), len(tgt)
    if n == 0 or m == 0:
        return src, tgt, src_p_clean, tgt_p_clean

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
    aligned_spids, aligned_tpids = [], []
    ci, cj = n, m
    while (ci, cj) != (0, 0):
        pi, pj, move = bt[(ci, cj)]
        if move == "1:1":
            aligned_src.append(src[pi])
            aligned_tgt.append(tgt[pj])
            aligned_spids.append(set(src_p_clean[pi]))
            aligned_tpids.append(set(tgt_p_clean[pj]))
        elif move == "2:1":
            aligned_src.append(f"{src[pi]} {src[pi+1]}")
            aligned_tgt.append(tgt[pj])
            aligned_spids.append(src_p_clean[pi] | src_p_clean[pi + 1])
            aligned_tpids.append(set(tgt_p_clean[pj]))
        elif move == "1:2":
            aligned_src.append(src[pi])
            aligned_tgt.append(f"{tgt[pj]} {tgt[pj+1]}")
            aligned_spids.append(set(src_p_clean[pi]))
            aligned_tpids.append(tgt_p_clean[pj] | tgt_p_clean[pj + 1])
        elif move == "1:0":
            aligned_src.append(src[pi])
            aligned_tgt.append("")
            aligned_spids.append(set(src_p_clean[pi]))
            aligned_tpids.append(set())
        elif move == "0:1":
            aligned_src.append("")
            aligned_tgt.append(tgt[pj])
            aligned_spids.append(set())
            aligned_tpids.append(set(tgt_p_clean[pj]))
        ci, cj = pi, pj

    aligned_src.reverse()
    aligned_tgt.reverse()
    aligned_spids.reverse()
    aligned_tpids.reverse()

    return _second_pass_merge_gaps(
        aligned_src, aligned_tgt, aligned_spids, aligned_tpids, model, max_merge=4, min_improvement=0.01
    )


class Bitext2TmxApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Bitext2TMX (Python Edition)")
        self.root.geometry("1260x760")

        self.src_segments = []
        self.tgt_segments = []
        self.src_para_ids = []
        self.tgt_para_ids = []

        # Dades de Rescore (segments i paràgrafs)
        self.has_scores = False
        self.src_det_langs = []
        self.tgt_det_langs = []
        self.seg_sims = []
        self.para_scores = []  # llista de tuples (s_lang, t_lang, sim)

        self.history = []
        self.labse_model = None
        self.lang_detector = LanguageDetector()

        default_srx = get_resource_path("segment.srx")
        self.srx_path_var = tk.StringVar(value=default_srx)
        self.segmenter = SrxSegmenter(default_srx if os.path.isfile(default_srx) else None)

        self.src_lang = tk.StringVar(value="en")
        self.tgt_lang = tk.StringVar(value="es")
        self.lang_detect_method = tk.StringVar(value="langdetect")
        self.fasttext_model_path = tk.StringVar(value=get_resource_path("lid.176.bin"))
        self.srx_label = tk.StringVar(
            value=f"SRX: {os.path.basename(self.segmenter.srx_path)}" if self.segmenter.srx_path else "SRX: None (basic)"
        )
        self.status_var = tk.StringVar(value="Ready.")

        self._build_ui()

    def _build_ui(self):
        menubar = tk.Menu(self.root)
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="Open source & target files...", command=self.open_files)
        file_menu.add_command(label="Open project (CSV/XLSX/ODS)...", command=self.import_spreadsheet)
        file_menu.add_command(label="Close / New project", command=self.close_project)
        file_menu.add_separator()
        file_menu.add_command(label="Save as TMX...", command=self.save_tmx)
        file_menu.add_command(label="Export CSV / Excel / Calc (ODS)...", command=self.export_spreadsheet)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.root.quit)
        menubar.add_cascade(label="File", menu=file_menu)
        self.root.config(menu=menubar)

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        self.tab_aligner = ttk.Frame(self.notebook)
        self.tab_config = ttk.Frame(self.notebook, padding=14)
        self.notebook.add(self.tab_aligner, text="Aligner")
        self.notebook.add(self.tab_config, text="Config")

        self._build_aligner_tab(self.tab_aligner)
        self._build_config_tab(self.tab_config)

        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W, padding=(6, 2))
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)

    def _build_aligner_tab(self, parent):
        top_frame = ttk.Frame(parent, padding=5)
        top_frame.pack(fill=tk.X)

        ttk.Button(top_frame, text="Open files", command=self.open_files).pack(side=tk.LEFT, padx=3)
        ttk.Button(top_frame, text="Open CSV/XLSX/ODS", command=self.import_spreadsheet).pack(side=tk.LEFT, padx=3)
        ttk.Button(top_frame, text="Save TMX", command=self.save_tmx).pack(side=tk.LEFT, padx=3)
        ttk.Button(top_frame, text="Export CSV/XLSX/ODS", command=self.export_spreadsheet).pack(side=tk.LEFT, padx=3)
        ttk.Button(top_frame, text="Close / New", command=self.close_project).pack(side=tk.LEFT, padx=3)

        ttk.Label(top_frame, text="Source lang:").pack(side=tk.LEFT, padx=(16, 2))
        ttk.Entry(top_frame, textvariable=self.src_lang, width=6).pack(side=tk.LEFT)
        ttk.Label(top_frame, text="Target lang:").pack(side=tk.LEFT, padx=(8, 2))
        ttk.Entry(top_frame, textvariable=self.tgt_lang, width=6).pack(side=tk.LEFT)

        ttk.Label(top_frame, textvariable=self.srx_label, foreground="#555").pack(side=tk.RIGHT, padx=6)

        table_frame = ttk.Frame(parent, padding=(5, 5, 5, 0))
        table_frame.pack(fill=tk.BOTH, expand=True)

        columns = ("id", "src", "tgt", "slang", "tlang", "sim")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", selectmode="browse")
        self.tree.heading("id", text="#")
        self.tree.heading("src", text="Source")
        self.tree.heading("tgt", text="Target")
        self.tree.heading("slang", text="SLang")
        self.tree.heading("tlang", text="TLang")
        self.tree.heading("sim", text="Sim")

        self.tree.column("id", width=45, minwidth=45, anchor=tk.CENTER, stretch=False)
        self.tree.column("src", width=480, minwidth=150, stretch=True)
        self.tree.column("tgt", width=480, minwidth=150, stretch=True)
        self.tree.column("slang", width=55, minwidth=50, anchor=tk.CENTER, stretch=False)
        self.tree.column("tlang", width=55, minwidth=50, anchor=tk.CENTER, stretch=False)
        self.tree.column("sim", width=70, minwidth=60, anchor=tk.CENTER, stretch=False)

        scrollbar = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<<TreeviewSelect>>", self.on_select)
        self.tree.bind("<Configure>", self._on_table_resize)

        edit_frame = ttk.Frame(parent, padding=5)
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

        global_ops_frame = ttk.Frame(parent, padding=(5, 2, 5, 6))
        global_ops_frame.pack(fill=tk.X)

        inner_ops = ttk.Frame(global_ops_frame)
        inner_ops.pack(anchor=tk.CENTER)
        ttk.Button(inner_ops, text="Undo", command=self.undo).pack(side=tk.LEFT, padx=4)
        ttk.Button(inner_ops, text="Delete row", command=self.delete_row).pack(side=tk.LEFT, padx=4)
        ttk.Button(inner_ops, text="Remove empty rows", command=self.remove_empty).pack(side=tk.LEFT, padx=4)
        self.btn_align = ttk.Button(inner_ops, text="Auto-align (LaBSE)", command=self.start_auto_align)
        self.btn_align.pack(side=tk.LEFT, padx=(12, 4))
        self.btn_rescore = ttk.Button(inner_ops, text="Rescore", command=self.start_rescore)
        self.btn_rescore.pack(side=tk.LEFT, padx=4)

    def _build_config_tab(self, parent):
        ld_frame = ttk.LabelFrame(parent, text="Language Detection", padding=12)
        ld_frame.pack(fill=tk.X, anchor=tk.N, pady=(0, 12))

        ld_status = "installed" if HAS_LANGDETECT else "NOT installed (pip install langdetect)"
        ft_status = "installed" if HAS_FASTTEXT else "NOT installed (pip install fasttext-wheel)"

        ttk.Radiobutton(
            ld_frame,
            text=f"langdetect ({ld_status})",
            variable=self.lang_detect_method,
            value="langdetect",
        ).pack(anchor=tk.W, pady=3)

        ttk.Radiobutton(
            ld_frame,
            text=f"fasttext — lid.176.bin ({ft_status})",
            variable=self.lang_detect_method,
            value="fasttext",
        ).pack(anchor=tk.W, pady=3)

        ft_path_frame = ttk.Frame(ld_frame)
        ft_path_frame.pack(fill=tk.X, pady=(6, 2), padx=(22, 0))
        ttk.Label(ft_path_frame, text="FastText model path:").pack(side=tk.LEFT, padx=(0, 6))
        ttk.Entry(ft_path_frame, textvariable=self.fasttext_model_path).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))
        ttk.Button(ft_path_frame, text="Browse...", command=self._browse_fasttext_model).pack(side=tk.LEFT)

        srx_frame = ttk.LabelFrame(parent, text="SRX Segmentation", padding=12)
        srx_frame.pack(fill=tk.X, anchor=tk.N)

        srx_row = ttk.Frame(srx_frame)
        srx_row.pack(fill=tk.X, pady=2)
        ttk.Label(srx_row, text="SRX rules file:").pack(side=tk.LEFT, padx=(0, 6))
        ttk.Entry(srx_row, textvariable=self.srx_path_var).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))
        ttk.Button(srx_row, text="Browse...", command=self.load_srx).pack(side=tk.LEFT)

        srx_status = f"Loaded: {os.path.basename(self.segmenter.srx_path)}" if self.segmenter.srx_path else "Not found (using basic punctuation split)"
        self.lbl_srx_status = ttk.Label(srx_frame, text=srx_status, foreground="#555")
        self.lbl_srx_status.pack(anchor=tk.W, pady=(6, 0))

    def _browse_fasttext_model(self):
        path = filedialog.askopenfilename(
            title="Select FastText language model (e.g. lid.176.bin)",
            filetypes=[("FastText model", "*.bin *.ftz"), ("All files", "*.*")]
        )
        if path:
            self.fasttext_model_path.set(path)
            self.status_var.set(f"FastText model set to: {os.path.basename(path)}")

    def _on_table_resize(self, event):
        fixed = 45 + 55 + 55 + 70
        available = event.width - fixed
        if available > 200:
            half = available // 2
            self.tree.column("src", width=half)
            self.tree.column("tgt", width=available - half)

    def _clear_scores(self):
        self.has_scores = False
        self.src_det_langs = []
        self.tgt_det_langs = []
        self.seg_sims = []
        self.para_scores = []

    def _save_state(self):
        self.history.append((
            copy.deepcopy(self.src_segments),
            copy.deepcopy(self.tgt_segments),
            copy.deepcopy(self.src_para_ids),
            copy.deepcopy(self.tgt_para_ids),
        ))
        if len(self.history) > 30:
            self.history.pop(0)

    def undo(self):
        if not self.history:
            return
        self.src_segments, self.tgt_segments, self.src_para_ids, self.tgt_para_ids = self.history.pop()
        self._clear_scores()
        self._refresh_table()
        self.status_var.set("Last action undone.")

    def close_project(self):
        if self.src_segments or self.tgt_segments:
            if not messagebox.askyesno(
                "Close / New project",
                "Are you sure you want to close the current project and clear all segments?"
            ):
                return

        self.src_segments = []
        self.tgt_segments = []
        self.src_para_ids = []
        self.tgt_para_ids = []
        self._clear_scores()
        self.history = []
        self.txt_src.delete("1.0", tk.END)
        self.txt_tgt.delete("1.0", tk.END)
        self.src_lang.set("en")
        self.tgt_lang.set("es")
        self._refresh_table()
        self.status_var.set("Project closed. Ready to start a new one.")

    def load_srx(self):
        srx_path = filedialog.askopenfilename(
            title="Select SRX segmentation rules file",
            filetypes=[("SRX files", "*.srx *.xml"), ("All files", "*.*")]
        )
        if not srx_path:
            return
        try:
            self.segmenter.load(srx_path)
            self.srx_path_var.set(srx_path)
            self.srx_label.set(f"SRX: {os.path.basename(srx_path)}")
            self.lbl_srx_status.config(text=f"Loaded: {os.path.basename(srx_path)}")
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

        method = self.lang_detect_method.get()
        ft_path = self.fasttext_model_path.get().strip()

        try:
            detected_src = self.lang_detector.detect(
                src_text, method=method, fasttext_model_path=ft_path, fallback=self.src_lang.get()
            )
            detected_tgt = self.lang_detector.detect(
                tgt_text, method=method, fasttext_model_path=ft_path, fallback=self.tgt_lang.get()
            )
        except Exception as e:
            messagebox.showerror("Language detection error", str(e))
            return

        self.src_lang.set(detected_src)
        self.tgt_lang.set(detected_tgt)

        self._save_state()
        self.src_segments, self.src_para_ids = self.segmenter.segment_with_paragraphs(src_text, detected_src)
        self.tgt_segments, self.tgt_para_ids = self.segmenter.segment_with_paragraphs(tgt_text, detected_tgt)
        self._clear_scores()
        self._balance_lengths()
        self._refresh_table()

        notes = []
        if not HAS_REGEX:
            notes.append("install regex")
        note_str = f" ({', '.join(notes)})" if notes else ""
        self.status_var.set(
            f"Loaded {len(self.src_segments)} rows | Detected [{method}]: {detected_src} -> {detected_tgt}{note_str}"
        )

    def import_spreadsheet(self):
        in_path = filedialog.askopenfilename(
            title="Open alignment file (CSV, Excel, or Calc)",
            filetypes=[
                ("Spreadsheet files", "*.csv *.xlsx *.ods"),
                ("CSV (UTF-8)", "*.csv"),
                ("Excel Workbook", "*.xlsx"),
                ("OpenOffice / LibreOffice Calc", "*.ods"),
                ("All files", "*.*"),
            ]
        )
        if not in_path:
            return

        try:
            headers, rows = read_spreadsheet(in_path)
        except Exception as e:
            messagebox.showerror("Error opening spreadsheet", str(e))
            return

        if not rows:
            messagebox.showwarning("Empty file", "The selected file contains no alignment rows.")
            return

        has_id_col = len(headers) >= 3 and headers[0].strip() in ("#", "id", "ID", "num")
        src_col = 1 if has_id_col else 0
        tgt_col = 2 if has_id_col else 1

        if len(headers) > src_col and headers[src_col].strip():
            self.src_lang.set(headers[src_col].strip())
        if len(headers) > tgt_col and headers[tgt_col].strip():
            self.tgt_lang.set(headers[tgt_col].strip())

        new_src, new_tgt, new_spids, new_tpids = [], [], [], []
        for idx, r in enumerate(rows):
            s = r[src_col] if len(r) > src_col else ""
            t = r[tgt_col] if len(r) > tgt_col else ""
            new_src.append(s)
            new_tgt.append(t)
            new_spids.append({idx} if s.strip() else set())
            new_tpids.append({idx} if t.strip() else set())

        self._save_state()
        self.src_segments = new_src
        self.tgt_segments = new_tgt
        self.src_para_ids = new_spids
        self.tgt_para_ids = new_tpids
        self._clear_scores()
        self._balance_lengths()
        self._refresh_table()
        self.status_var.set(
            f"Opened {len(self.src_segments)} rows from {os.path.basename(in_path)} "
            f"({self.src_lang.get()} -> {self.tgt_lang.get()})"
        )

    def start_rescore(self):
        if not self.src_segments and not self.tgt_segments:
            messagebox.showwarning("No data", "Please open source and target files first.")
            return

        method = self.lang_detect_method.get()
        ft_path = self.fasttext_model_path.get().strip()

        self.btn_rescore.config(state=tk.DISABLED)
        self.btn_align.config(state=tk.DISABLED)
        self.status_var.set(f"Rescoring segments and paragraphs (lang: {method}, sim: LaBSE)...")

        src_copy = copy.deepcopy(self.src_segments)
        tgt_copy = copy.deepcopy(self.tgt_segments)
        spids_copy = copy.deepcopy(self.src_para_ids)
        tpids_copy = copy.deepcopy(self.tgt_para_ids)

        def worker():
            import traceback
            try:
                from sentence_transformers import SentenceTransformer
                if self.labse_model is None:
                    self.labse_model = SentenceTransformer("sentence-transformers/LaBSE")

                # 1) Mètriques per segment
                seg_s_langs, seg_t_langs, seg_sims = compute_pair_metrics(
                    src_copy, tgt_copy, self.labse_model, self.lang_detector, method, ft_path
                )

                # 2) Mètriques per paràgraf reconstruït
                para_rows = build_aligned_paragraphs(src_copy, tgt_copy, spids_copy, tpids_copy)
                p_src_texts = [r[1] for r in para_rows]
                p_tgt_texts = [r[2] for r in para_rows]
                p_s_langs, p_t_langs, p_sims = compute_pair_metrics(
                    p_src_texts, p_tgt_texts, self.labse_model, self.lang_detector, method, ft_path
                )
                para_scores = list(zip(p_s_langs, p_t_langs, p_sims))

                self.root.after(
                    0,
                    lambda: self._on_rescore_done(seg_s_langs, seg_t_langs, seg_sims, para_scores),
                )
            except Exception:
                tb = traceback.format_exc()
                print(tb)
                self.root.after(0, lambda msg=tb: self._on_rescore_error(msg))

        threading.Thread(target=worker, daemon=True).start()

    def _on_rescore_done(self, seg_s_langs, seg_t_langs, seg_sims, para_scores):
        self.src_det_langs = seg_s_langs
        self.tgt_det_langs = seg_t_langs
        self.seg_sims = seg_sims
        self.para_scores = para_scores
        self.has_scores = True
        self._refresh_table()
        self.btn_rescore.config(state=tk.NORMAL)
        self.btn_align.config(state=tk.NORMAL)
        self.status_var.set(
            f"Rescore complete: {len(seg_sims)} segments and {len(para_scores)} paragraphs scored."
        )

    def _on_rescore_error(self, msg):
        self.btn_rescore.config(state=tk.NORMAL)
        self.btn_align.config(state=tk.NORMAL)
        self.status_var.set("Rescore failed.")
        messagebox.showerror("Rescore Error", msg)

    def export_spreadsheet(self):
        if not self.src_segments and not self.tgt_segments:
            messagebox.showwarning("No data", "There are no segments to export.")
            return

        out_path = filedialog.asksaveasfilename(
            title="Export as CSV (-seg / -para), Excel, or OpenOffice Calc",
            defaultextension=".csv",
            filetypes=[
                ("CSV (UTF-8, creates -seg & -para)", "*.csv"),
                ("OpenOffice / LibreOffice Calc", "*.ods"),
                ("Excel Workbook", "*.xlsx"),
                ("All files", "*.*"),
            ]
        )
        if not out_path:
            return

        self._balance_lengths()
        base_headers = ["#", self.src_lang.get(), self.tgt_lang.get()]

        if self.has_scores and len(self.seg_sims) == len(self.src_segments):
            headers = base_headers + ["src_lang", "tgt_lang", "cos_sim"]
            seg_rows = [
                [i + 1, s, t, self.src_det_langs[i], self.tgt_det_langs[i], self.seg_sims[i]]
                for i, (s, t) in enumerate(zip(self.src_segments, self.tgt_segments))
                if s.strip() or t.strip()
            ]
        else:
            headers = base_headers
            seg_rows = [
                [i + 1, s, t]
                for i, (s, t) in enumerate(zip(self.src_segments, self.tgt_segments))
                if s.strip() or t.strip()
            ]

        para_rows = build_aligned_paragraphs(
            self.src_segments, self.tgt_segments, self.src_para_ids, self.tgt_para_ids
        )
        if self.has_scores and len(self.para_scores) == len(para_rows):
            para_rows = [
                r + [ps[0], ps[1], ps[2]]
                for r, ps in zip(para_rows, self.para_scores)
            ]

        try:
            created = write_spreadsheet_multilevel(out_path, headers, seg_rows, para_rows)
            files_str = "\n".join(created)
            messagebox.showinfo(
                "Exported",
                f"Export completed ({len(seg_rows)} segments, {len(para_rows)} paragraphs):\n\n{files_str}"
            )
        except Exception as e:
            messagebox.showerror("Export Error", str(e))

    def start_auto_align(self):
        if not self.src_segments and not self.tgt_segments:
            messagebox.showwarning("No data", "Please open source and target files first.")
            return

        self.btn_align.config(state=tk.DISABLED)
        self.btn_rescore.config(state=tk.DISABLED)
        self.status_var.set("Loading LaBSE model and aligning segments... (first run may download ~1.8 GB)")

        src_copy = copy.deepcopy(self.src_segments)
        tgt_copy = copy.deepcopy(self.tgt_segments)
        spids_copy = copy.deepcopy(self.src_para_ids)
        tpids_copy = copy.deepcopy(self.tgt_para_ids)

        def worker():
            import traceback
            try:
                from sentence_transformers import SentenceTransformer
                if self.labse_model is None:
                    self.labse_model = SentenceTransformer("sentence-transformers/LaBSE")
                aligned_src, aligned_tgt, aligned_spids, aligned_tpids = align_with_labse(
                    src_copy, tgt_copy, spids_copy, tpids_copy, self.labse_model
                )
                self.root.after(
                    0,
                    lambda: self._on_align_done(aligned_src, aligned_tgt, aligned_spids, aligned_tpids),
                )
            except Exception:
                tb = traceback.format_exc()
                print(tb)
                self.root.after(0, lambda msg=tb: self._on_align_error(msg))

        threading.Thread(target=worker, daemon=True).start()

    def _on_align_done(self, aligned_src, aligned_tgt, aligned_spids, aligned_tpids):
        self._save_state()
        self.src_segments = aligned_src
        self.tgt_segments = aligned_tgt
        self.src_para_ids = aligned_spids
        self.tgt_para_ids = aligned_tpids
        self._clear_scores()
        self._refresh_table()
        self.btn_align.config(state=tk.NORMAL)
        self.btn_rescore.config(state=tk.NORMAL)
        self.status_var.set(f"Auto-alignment complete: {len(self.src_segments)} rows.")

    def _on_align_error(self, msg):
        self.btn_align.config(state=tk.NORMAL)
        self.btn_rescore.config(state=tk.NORMAL)
        self.status_var.set("Auto-alignment failed.")
        messagebox.showerror("Auto-align Error", msg)

    def _balance_lengths(self):
        while len(self.src_para_ids) < len(self.src_segments):
            self.src_para_ids.append(set())
        while len(self.tgt_para_ids) < len(self.tgt_segments):
            self.tgt_para_ids.append(set())

        max_len = max(len(self.src_segments), len(self.tgt_segments))
        while len(self.src_segments) < max_len:
            self.src_segments.append("")
            self.src_para_ids.append(set())
        while len(self.tgt_segments) < max_len:
            self.tgt_segments.append("")
            self.tgt_para_ids.append(set())

    def _refresh_table(self, select_idx=None):
        self.tree.delete(*self.tree.get_children())
        self._balance_lengths()
        for i, (s, t) in enumerate(zip(self.src_segments, self.tgt_segments)):
            if self.has_scores and i < len(self.seg_sims):
                sl = self.src_det_langs[i]
                tl = self.tgt_det_langs[i]
                sm = f"{self.seg_sims[i]:.4f}" if isinstance(self.seg_sims[i], float) else self.seg_sims[i]
            else:
                sl, tl, sm = "", "", ""
            self.tree.insert("", tk.END, iid=str(i), values=(i + 1, s, t, sl, tl, sm))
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
        self._clear_scores()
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
        pids = self.src_para_ids if side == "src" else self.tgt_para_ids
        if idx + 1 >= len(target):
            return
        self._save_state()
        self._clear_scores()
        target[idx] = f"{target[idx]} {target[idx + 1]}".strip()
        pids[idx] = pids[idx] | pids[idx + 1]
        del target[idx + 1]
        del pids[idx + 1]
        self._refresh_table(idx)

    def split_at_cursor(self, side):
        idx = self._get_selected_idx()
        if idx is None:
            return
        widget = self.txt_src if side == "src" else self.txt_tgt
        target = self.src_segments if side == "src" else self.tgt_segments
        pids = self.src_para_ids if side == "src" else self.tgt_para_ids

        text_before = widget.get("1.0", tk.INSERT).strip()
        text_after = widget.get(tk.INSERT, tk.END).strip()
        if not text_after:
            return
        self._save_state()
        self._clear_scores()
        target[idx] = text_before
        target.insert(idx + 1, text_after)
        pids.insert(idx + 1, set(pids[idx]))
        self._refresh_table(idx)

    def insert_blank(self, side):
        idx = self._get_selected_idx()
        if idx is None:
            return
        self._save_state()
        self._clear_scores()
        target = self.src_segments if side == "src" else self.tgt_segments
        pids = self.src_para_ids if side == "src" else self.tgt_para_ids
        target.insert(idx, "")
        pids.insert(idx, set())
        self._refresh_table(idx)

    def delete_cell(self, side):
        idx = self._get_selected_idx()
        if idx is None:
            return
        self._save_state()
        self._clear_scores()
        target = self.src_segments if side == "src" else self.tgt_segments
        pids = self.src_para_ids if side == "src" else self.tgt_para_ids
        del target[idx]
        del pids[idx]
        self._refresh_table(min(idx, max(0, len(target) - 1)))

    def delete_row(self):
        idx = self._get_selected_idx()
        if idx is None:
            return
        self._save_state()
        self._clear_scores()
        del self.src_segments[idx]
        del self.tgt_segments[idx]
        del self.src_para_ids[idx]
        del self.tgt_para_ids[idx]
        new_idx = min(idx, max(0, len(self.src_segments) - 1))
        self._refresh_table(new_idx if self.src_segments else None)

    def remove_empty(self):
        self._save_state()
        self._clear_scores()
        self._balance_lengths()
        kept = [
            (s, t, sp, tp)
            for s, t, sp, tp in zip(
                self.src_segments, self.tgt_segments, self.src_para_ids, self.tgt_para_ids
            )
            if s.strip() or t.strip()
        ]
        self.src_segments = [x[0] for x in kept]
        self.tgt_segments = [x[1] for x in kept]
        self.src_para_ids = [x[2] for x in kept]
        self.tgt_para_ids = [x[3] for x in kept]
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
            "creationtoolversion": "2.8",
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
