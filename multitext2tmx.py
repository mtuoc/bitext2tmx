import os
import sys

if getattr(sys, "frozen", False):
    os.environ["PYTORCH_JIT"] = "0"
    os.environ["TRANSFORMERS_NO_ADVISORY_WARNINGS"] = "1"
    os.environ["HF_HUB_DISABLE_SYMLINKS_WARNING"] = "1"
    os.environ["TOKENIZERS_PARALLELISM"] = "false"

    torch_lib = os.path.join(sys._MEIPASS, "torch", "lib")
    if os.path.isdir(torch_lib):
        os.environ["PATH"] = torch_lib + os.pathsep + os.environ.get("PATH", "")
        if hasattr(os, "add_dll_directory"):
            os.add_dll_directory(torch_lib)

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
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
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        base_path = sys._MEIPASS
    else:
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, filename)


def read_document(path):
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
    Exporta l'alineació multilingüe en dos nivells:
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


def build_aligned_paragraphs_multi(docs):
    """
    Reconstrueix els paràgrafs alineats per a N llengües a partir dels segments
    i els seus conjunts de para_id. Només talla el paràgraf quan TOTES les llengües
    amb IDs canvien de paràgraf. Els segments orfes (cel·la buida / set buit)
    dins d'un paràgraf queden absorbits al seu paràgraf.
    Retorna una llista de llistes: [[id, text_lang1, text_lang2, ...], ...]
    """
    if not docs:
        return []

    n_docs = len(docs)
    n_rows = max(len(d["segments"]) for d in docs)

    para_rows = []
    cur_parts = [[] for _ in range(n_docs)]
    cur_ids = [set() for _ in range(n_docs)]

    for i in range(n_rows):
        row_texts = [
            docs[c]["segments"][i].strip() if i < len(docs[c]["segments"]) else ""
            for c in range(n_docs)
        ]
        if not any(row_texts):
            continue

        row_ids = [
            set(docs[c]["para_ids"][i]) if i < len(docs[c]["para_ids"]) else set()
            for c in range(n_docs)
        ]

        has_current = any(bool(p) for p in cur_parts)
        if has_current:
            active_cols = [c for c in range(n_docs) if row_ids[c] and cur_ids[c]]
            if active_cols and all(cur_ids[c].isdisjoint(row_ids[c]) for c in active_cols):
                para_rows.append(
                    [len(para_rows) + 1] + [" ".join(cur_parts[c]).strip() for c in range(n_docs)]
                )
                cur_parts = [[] for _ in range(n_docs)]
                cur_ids = [set() for _ in range(n_docs)]

        for c in range(n_docs):
            if row_texts[c]:
                cur_parts[c].append(row_texts[c])
            cur_ids[c].update(row_ids[c])

    if any(bool(p) for p in cur_parts):
        para_rows.append(
            [len(para_rows) + 1] + [" ".join(cur_parts[c]).strip() for c in range(n_docs)]
        )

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


def compute_multi_metrics(cols_texts, pivot_idx, model, lang_detector, method, ft_path):
    """
    Calcula per a una taula multilingüe (llista de columnes de text):
      - det_langs[c][i]: llengua detectada de la columna c a la fila i
      - sims_vs_pivot[c][i]: similitud cosinus LaBSE de la columna c respecte al pivot (1.0 si c == pivot_idx i hi ha text)
    """
    n_cols = len(cols_texts)
    if n_cols == 0:
        return [], []
    n_rows = len(cols_texts[0])

    det_langs = [
        [
            lang_detector.detect(t, method=method, fasttext_model_path=ft_path, fallback="")
            if t.strip() else ""
            for t in col
        ]
        for col in cols_texts
    ]

    sims = [[""] * n_rows for _ in range(n_cols)]
    pivot_col = cols_texts[pivot_idx]

    # Codifica només les files on el pivot té text
    pivot_valid = [i for i in range(n_rows) if pivot_col[i].strip()]
    if not pivot_valid:
        return det_langs, sims

    emb_pivot = model.encode(
        [pivot_col[i].strip() for i in pivot_valid],
        normalize_embeddings=True,
        show_progress_bar=False,
    )
    pivot_pos_map = {row_i: pos for pos, row_i in enumerate(pivot_valid)}

    for i in pivot_valid:
        sims[pivot_idx][i] = 1.0

    for c in range(n_cols):
        if c == pivot_idx:
            continue
        col = cols_texts[c]
        valid_rows = [i for i in pivot_valid if col[i].strip()]
        if not valid_rows:
            continue
        emb_c = model.encode(
            [col[i].strip() for i in valid_rows],
            normalize_embeddings=True,
            show_progress_bar=False,
        )
        for pos, row_i in enumerate(valid_rows):
            p_pos = pivot_pos_map[row_i]
            sims[c][row_i] = round(float(emb_pivot[p_pos] @ emb_c[pos]), 4)

    return det_langs, sims


class SrxSegmenter:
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


# ---------------------------------------------------------------------------
# Motor d'alineació multilingüe (2 passades per parell + propagació global)
# ---------------------------------------------------------------------------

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


def align_pair_with_labse(src_list, tgt_list, src_pids_in, tgt_pids_in, model):
    import numpy as np

    src_data = [(s.strip(), set(p)) for s, p in zip(src_list, src_pids_in) if s.strip()]
    tgt_data = [(t.strip(), set(p)) for t, p in zip(tgt_list, tgt_pids_in) if t.strip()]

    src = [x[0] for x in src_data]
    sp_clean = [x[1] for x in src_data]
    tgt = [x[0] for x in tgt_data]
    tp_clean = [x[1] for x in tgt_data]

    n, m = len(src), len(tgt)
    if n == 0 or m == 0:
        return src, tgt, sp_clean, tp_clean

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
            aligned_spids.append(set(sp_clean[pi]))
            aligned_tpids.append(set(tp_clean[pj]))
        elif move == "2:1":
            aligned_src.append(f"{src[pi]} {src[pi+1]}")
            aligned_tgt.append(tgt[pj])
            aligned_spids.append(sp_clean[pi] | sp_clean[pi + 1])
            aligned_tpids.append(set(tp_clean[pj]))
        elif move == "1:2":
            aligned_src.append(src[pi])
            aligned_tgt.append(f"{tgt[pj]} {tgt[pj+1]}")
            aligned_spids.append(set(sp_clean[pi]))
            aligned_tpids.append(tp_clean[pj] | tp_clean[pj + 1])
        elif move == "1:0":
            aligned_src.append(src[pi])
            aligned_tgt.append("")
            aligned_spids.append(set(sp_clean[pi]))
            aligned_tpids.append(set())
        elif move == "0:1":
            aligned_src.append("")
            aligned_tgt.append(tgt[pj])
            aligned_spids.append(set())
            aligned_tpids.append(set(tp_clean[pj]))
        ci, cj = pi, pj

    aligned_src.reverse()
    aligned_tgt.reverse()
    aligned_spids.reverse()
    aligned_tpids.reverse()

    return _second_pass_merge_gaps(
        aligned_src, aligned_tgt, aligned_spids, aligned_tpids, model, max_merge=4, min_improvement=0.01
    )


def _sync_matrix_with_new_pivot(matrix_cols, matrix_pids, old_pivot, new_pivot, new_pivot_pids, new_lang_col, new_lang_pids):
    num_existing = len(matrix_cols)
    updated_cols = [[] for _ in range(num_existing)]
    updated_pids = [[] for _ in range(num_existing)]
    updated_new = []
    updated_new_pids = []

    old_idx = 0
    for np_text, np_pid, nl_text, nl_pid in zip(new_pivot, new_pivot_pids, new_lang_col, new_lang_pids):
        if not np_text.strip():
            for c in range(num_existing):
                updated_cols[c].append("")
                updated_pids[c].append(set())
            updated_new.append(nl_text)
            updated_new_pids.append(set(nl_pid))
            continue

        acc = ""
        consumed = 0
        while old_idx < len(old_pivot):
            piece = old_pivot[old_idx].strip()
            if not piece:
                for c in range(num_existing):
                    updated_cols[c].append(matrix_cols[c][old_idx])
                    updated_pids[c].append(set(matrix_pids[c][old_idx]))
                updated_new.append("")
                updated_new_pids.append(set())
                old_idx += 1
                continue

            acc = f"{acc} {piece}".strip() if acc else piece
            old_idx += 1
            consumed += 1
            if acc == np_text.strip() or len(acc) >= len(np_text.strip()):
                break

        start_i = old_idx - consumed
        for c in range(num_existing):
            merged_val = " ".join(
                matrix_cols[c][k].strip() for k in range(start_i, old_idx) if matrix_cols[c][k].strip()
            )
            merged_pid = set()
            for k in range(start_i, old_idx):
                merged_pid.update(matrix_pids[c][k])
            updated_cols[c].append(merged_val)
            updated_pids[c].append(merged_pid)

        updated_new.append(nl_text)
        updated_new_pids.append(set(nl_pid))

    while old_idx < len(old_pivot):
        for c in range(num_existing):
            updated_cols[c].append(matrix_cols[c][old_idx])
            updated_pids[c].append(set(matrix_pids[c][old_idx]))
        updated_new.append("")
        updated_new_pids.append(set())
        old_idx += 1

    updated_cols.append(updated_new)
    updated_pids.append(updated_new_pids)
    return updated_cols, updated_pids


def align_multiple_documents(docs, model, pivot_idx=0):
    if len(docs) < 2:
        return [list(d["segments"]) for d in docs], [[set(p) for p in d["para_ids"]] for d in docs]

    order = [pivot_idx] + [i for i in range(len(docs)) if i != pivot_idx]
    pivot_data = [
        (s.strip(), set(p))
        for s, p in zip(docs[pivot_idx]["segments"], docs[pivot_idx]["para_ids"])
        if s.strip()
    ]
    matrix_cols = [[x[0] for x in pivot_data]]
    matrix_pids = [[x[1] for x in pivot_data]]

    for doc_i in order[1:]:
        current_pivot = matrix_cols[0]
        current_pivot_pids = matrix_pids[0]
        tgt_data = [
            (s.strip(), set(p))
            for s, p in zip(docs[doc_i]["segments"], docs[doc_i]["para_ids"])
            if s.strip()
        ]
        target_segs = [x[0] for x in tgt_data]
        target_pids = [x[1] for x in tgt_data]

        aligned_p, aligned_t, aligned_ppids, aligned_tpids = align_pair_with_labse(
            current_pivot, target_segs, current_pivot_pids, target_pids, model
        )
        matrix_cols, matrix_pids = _sync_matrix_with_new_pivot(
            matrix_cols, matrix_pids, current_pivot, aligned_p, aligned_ppids, aligned_t, aligned_tpids
        )

    restored_cols = [None] * len(docs)
    restored_pids = [None] * len(docs)
    for pos, orig_idx in enumerate(order):
        restored_cols[orig_idx] = matrix_cols[pos]
        restored_pids[orig_idx] = matrix_pids[pos]

    if restored_cols:
        n_rows = max(len(col) for col in restored_cols)
        for col, pcol in zip(restored_cols, restored_pids):
            while len(col) < n_rows:
                col.append("")
                pcol.append(set())
        keep_indices = [
            i for i in range(n_rows)
            if any(col[i].strip() for col in restored_cols)
        ]
        restored_cols = [[col[i] for i in keep_indices] for col in restored_cols]
        restored_pids = [[pcol[i] for i in keep_indices] for pcol in restored_pids]

    return restored_cols, restored_pids


# ---------------------------------------------------------------------------
# Interfície Gràfica MultiText2TMX
# ---------------------------------------------------------------------------

class MultiText2TmxApp:
    def __init__(self, root):
        self.root = root
        self.root.title("MultiText2TMX (Python Edition)")
        self.root.geometry("1280x780")

        self.docs = []
        self.history = []
        self.labse_model = None
        self.lang_detector = LanguageDetector()

        # Dades de Rescore
        self.has_scores = False
        self.score_pivot_idx = None
        self.seg_det_langs = []  # [col_idx][row_idx]
        self.seg_sims = []       # [col_idx][row_idx]
        self.para_det_langs = [] # [col_idx][para_row_idx]
        self.para_sims = []      # [col_idx][para_row_idx]

        default_srx = get_resource_path("segment.srx")
        self.srx_path_var = tk.StringVar(value=default_srx)
        self.segmenter = SrxSegmenter(default_srx if os.path.isfile(default_srx) else None)

        self.lang_detect_method = tk.StringVar(value="langdetect")
        self.fasttext_model_path = tk.StringVar(value=get_resource_path("lid.176.bin"))
        self.srx_label = tk.StringVar(
            value=f"SRX: {os.path.basename(self.segmenter.srx_path)}" if self.segmenter.srx_path else "SRX: None (basic)"
        )
        self.left_choice = tk.StringVar(value="")
        self.right_choice = tk.StringVar(value="")
        self.pivot_choice = tk.StringVar(value="")
        self.status_var = tk.StringVar(value="Ready. Add two or more documents to start.")

        self._build_ui()

    def _build_ui(self):
        menubar = tk.Menu(self.root)
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="Add document(s)...", command=self.add_documents)
        file_menu.add_command(label="Open project (CSV/XLSX/ODS)...", command=self.import_spreadsheet)
        file_menu.add_command(label="Close / New project", command=self.close_project)
        file_menu.add_separator()
        file_menu.add_command(label="Save multilingual TMX...", command=self.save_tmx)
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
        # Panell superior: gestió de la llista de documents
        docs_frame = ttk.LabelFrame(parent, text="Loaded Documents (double-click to change language)", padding=6)
        docs_frame.pack(fill=tk.X, padx=6, pady=(6, 2))

        left_docs = ttk.Frame(docs_frame)
        left_docs.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.doc_listbox = tk.Listbox(left_docs, height=5, selectmode=tk.SINGLE)
        self.doc_listbox.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.doc_listbox.bind("<Double-Button-1>", lambda e: self.change_selected_doc_lang())
        sb_docs = ttk.Scrollbar(left_docs, orient=tk.VERTICAL, command=self.doc_listbox.yview)
        self.doc_listbox.configure(yscroll=sb_docs.set)
        sb_docs.pack(side=tk.RIGHT, fill=tk.Y)

        btns_docs = ttk.Frame(docs_frame, padding=(8, 0, 0, 0))
        btns_docs.pack(side=tk.RIGHT, fill=tk.Y)
        ttk.Button(btns_docs, text="Add document(s)...", command=self.add_documents).pack(fill=tk.X, pady=1)
        ttk.Button(btns_docs, text="Open CSV/XLSX/ODS", command=self.import_spreadsheet).pack(fill=tk.X, pady=1)
        ttk.Button(btns_docs, text="Change lang...", command=self.change_selected_doc_lang).pack(fill=tk.X, pady=1)
        ttk.Button(btns_docs, text="Remove selected", command=self.remove_selected_doc).pack(fill=tk.X, pady=1)
        ttk.Button(btns_docs, text="Close / New", command=self.close_project).pack(fill=tk.X, pady=1)

        btns_export = ttk.Frame(docs_frame, padding=(8, 0, 0, 0))
        btns_export.pack(side=tk.RIGHT, fill=tk.Y)
        ttk.Button(btns_export, text="Save TMX", command=self.save_tmx).pack(fill=tk.X, pady=1)
        ttk.Button(btns_export, text="Export CSV/XLSX/ODS", command=self.export_spreadsheet).pack(fill=tk.X, pady=1)

        # Barra de selecció de parella de vista + Pivot
        view_frame = ttk.Frame(parent, padding=(6, 4))
        view_frame.pack(fill=tk.X)

        ttk.Label(view_frame, text="Pivot (alignment anchor):").pack(side=tk.LEFT, padx=(0, 4))
        self.cb_pivot = ttk.Combobox(view_frame, textvariable=self.pivot_choice, state="readonly", width=22)
        self.cb_pivot.pack(side=tk.LEFT, padx=(0, 18))

        ttk.Label(view_frame, text="Left view:").pack(side=tk.LEFT, padx=(0, 4))
        self.cb_left = ttk.Combobox(view_frame, textvariable=self.left_choice, state="readonly", width=22)
        self.cb_left.pack(side=tk.LEFT, padx=(0, 12))
        self.cb_left.bind("<<ComboboxSelected>>", lambda e: self._refresh_table())

        ttk.Label(view_frame, text="Right view:").pack(side=tk.LEFT, padx=(0, 4))
        self.cb_right = ttk.Combobox(view_frame, textvariable=self.right_choice, state="readonly", width=22)
        self.cb_right.pack(side=tk.LEFT, padx=(0, 12))
        self.cb_right.bind("<<ComboboxSelected>>", lambda e: self._refresh_table())

        ttk.Label(view_frame, textvariable=self.srx_label, foreground="#555").pack(side=tk.RIGHT, padx=4)

        # Taula principal (vista de dos en dos + columnes de Rescore)
        table_frame = ttk.Frame(parent, padding=(6, 2, 6, 0))
        table_frame.pack(fill=tk.BOTH, expand=True)

        columns = ("id", "left", "right", "llang", "rlang", "sim")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", selectmode="browse")
        self.tree.heading("id", text="#")
        self.tree.heading("left", text="Left")
        self.tree.heading("right", text="Right")
        self.tree.heading("llang", text="LLang")
        self.tree.heading("rlang", text="RLang")
        self.tree.heading("sim", text="RSim")

        self.tree.column("id", width=45, minwidth=45, anchor=tk.CENTER, stretch=False)
        self.tree.column("left", width=490, minwidth=150, stretch=True)
        self.tree.column("right", width=490, minwidth=150, stretch=True)
        self.tree.column("llang", width=55, minwidth=50, anchor=tk.CENTER, stretch=False)
        self.tree.column("rlang", width=55, minwidth=50, anchor=tk.CENTER, stretch=False)
        self.tree.column("sim", width=70, minwidth=60, anchor=tk.CENTER, stretch=False)

        scrollbar = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<<TreeviewSelect>>", self.on_select)
        self.tree.bind("<Configure>", self._on_table_resize)

        # Panell d'edició
        edit_frame = ttk.Frame(parent, padding=6)
        edit_frame.pack(fill=tk.X)
        edit_frame.columnconfigure(0, minsize=45)
        edit_frame.columnconfigure(1, weight=1, uniform="editor_cols")
        edit_frame.columnconfigure(2, weight=1, uniform="editor_cols")
        edit_frame.columnconfigure(3, minsize=17)

        left_ed = ttk.Frame(edit_frame, padding=(0, 0, 3, 0))
        left_ed.grid(row=0, column=1, sticky="ew")
        ttk.Label(left_ed, text="Left Editor:").pack(anchor=tk.W)
        self.txt_left = tk.Text(left_ed, height=4, wrap=tk.WORD)
        self.txt_left.pack(fill=tk.X)
        bl = ttk.Frame(left_ed)
        bl.pack(fill=tk.X, pady=3)
        ttk.Button(bl, text="Join with next", command=lambda: self.join_next("left")).pack(side=tk.LEFT, padx=2)
        ttk.Button(bl, text="Split at cursor", command=lambda: self.split_at_cursor("left")).pack(side=tk.LEFT, padx=2)
        ttk.Button(bl, text="Insert blank", command=lambda: self.insert_blank("left")).pack(side=tk.LEFT, padx=2)
        ttk.Button(bl, text="Delete & shift up", command=lambda: self.delete_cell("left")).pack(side=tk.LEFT, padx=2)
        ttk.Button(bl, text="Apply text", command=lambda: self.apply_edit("left")).pack(side=tk.RIGHT, padx=2)

        right_ed = ttk.Frame(edit_frame, padding=(3, 0, 0, 0))
        right_ed.grid(row=0, column=2, sticky="ew")
        ttk.Label(right_ed, text="Right Editor:").pack(anchor=tk.W)
        self.txt_right = tk.Text(right_ed, height=4, wrap=tk.WORD)
        self.txt_right.pack(fill=tk.X)
        br = ttk.Frame(right_ed)
        br.pack(fill=tk.X, pady=3)
        ttk.Button(br, text="Join with next", command=lambda: self.join_next("right")).pack(side=tk.LEFT, padx=2)
        ttk.Button(br, text="Split at cursor", command=lambda: self.split_at_cursor("right")).pack(side=tk.LEFT, padx=2)
        ttk.Button(br, text="Insert blank", command=lambda: self.insert_blank("right")).pack(side=tk.LEFT, padx=2)
        ttk.Button(br, text="Delete & shift up", command=lambda: self.delete_cell("right")).pack(side=tk.LEFT, padx=2)
        ttk.Button(br, text="Apply text", command=lambda: self.apply_edit("right")).pack(side=tk.RIGHT, padx=2)

        # Barra global inferior
        ops_frame = ttk.Frame(parent, padding=(6, 2, 6, 6))
        ops_frame.pack(fill=tk.X)
        inner = ttk.Frame(ops_frame)
        inner.pack(anchor=tk.CENTER)
        ttk.Button(inner, text="Undo", command=self.undo).pack(side=tk.LEFT, padx=4)
        ttk.Button(inner, text="Delete row (all langs)", command=self.delete_row).pack(side=tk.LEFT, padx=4)
        ttk.Button(inner, text="Remove empty rows", command=self.remove_empty).pack(side=tk.LEFT, padx=4)
        self.btn_align = ttk.Button(inner, text="Auto-align ALL (LaBSE)", command=self.start_auto_align)
        self.btn_align.pack(side=tk.LEFT, padx=(14, 4))
        self.btn_rescore = ttk.Button(inner, text="Rescore", command=self.start_rescore)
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
            self.tree.column("left", width=half)
            self.tree.column("right", width=available - half)

    def _clear_scores(self):
        self.has_scores = False
        self.score_pivot_idx = None
        self.seg_det_langs = []
        self.seg_sims = []
        self.para_det_langs = []
        self.para_sims = []

    def _doc_label(self, idx):
        d = self.docs[idx]
        return f"[{idx+1}] {d['lang']} — {d['name']}"

    def _refresh_doc_controls(self):
        self.doc_listbox.delete(0, tk.END)
        labels = []
        for i, d in enumerate(self.docs):
            lbl = self._doc_label(i)
            labels.append(lbl)
            self.doc_listbox.insert(tk.END, f"{lbl}  ({len(d['segments'])} segs)")

        self.cb_pivot["values"] = labels
        self.cb_left["values"] = labels
        self.cb_right["values"] = labels

        if labels:
            if self.pivot_choice.get() not in labels:
                self.pivot_choice.set(labels[0])
            if self.left_choice.get() not in labels:
                self.left_choice.set(labels[0])
            if self.right_choice.get() not in labels:
                self.right_choice.set(labels[1] if len(labels) > 1 else labels[0])
        else:
            self.pivot_choice.set("")
            self.left_choice.set("")
            self.right_choice.set("")

    def _get_doc_idx_from_label(self, label):
        for i in range(len(self.docs)):
            if self._doc_label(i) == label:
                return i
        return None

    def _get_view_indices(self):
        li = self._get_doc_idx_from_label(self.left_choice.get())
        ri = self._get_doc_idx_from_label(self.right_choice.get())
        return li, ri

    def _save_state(self):
        self.history.append(copy.deepcopy(self.docs))
        if len(self.history) > 25:
            self.history.pop(0)

    def undo(self):
        if not self.history:
            return
        self.docs = self.history.pop()
        self._clear_scores()
        self._refresh_doc_controls()
        self._refresh_table()
        self.status_var.set("Last action undone.")

    def close_project(self):
        if self.docs:
            if not messagebox.askyesno(
                "Close / New project",
                "Are you sure you want to close the current project and clear all loaded documents?"
            ):
                return

        self.docs = []
        self.history = []
        self._clear_scores()
        self.txt_left.delete("1.0", tk.END)
        self.txt_right.delete("1.0", tk.END)
        self._refresh_doc_controls()
        self._refresh_table()
        self.status_var.set("Project closed. Ready to start a new one.")

    def _balance_all_lengths(self):
        if not self.docs:
            return
        for d in self.docs:
            while len(d["para_ids"]) < len(d["segments"]):
                d["para_ids"].append(set())

        max_len = max(len(d["segments"]) for d in self.docs)
        for d in self.docs:
            while len(d["segments"]) < max_len:
                d["segments"].append("")
                d["para_ids"].append(set())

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

    def add_documents(self):
        paths = filedialog.askopenfilenames(
            title="Select one or more documents to add",
            filetypes=[
                ("Supported files", "*.txt *.docx *.odt"),
                ("Text files", "*.txt"),
                ("Word documents", "*.docx"),
                ("OpenDocument text", "*.odt"),
                ("All files", "*.*"),
            ]
        )
        if not paths:
            return

        method = self.lang_detect_method.get()
        ft_path = self.fasttext_model_path.get().strip()

        self._save_state()
        for p in paths:
            try:
                text = read_document(p)
            except Exception as e:
                messagebox.showerror("Error opening file", f"Could not read {os.path.basename(p)}:\n{e}")
                continue
            try:
                lang = self.lang_detector.detect(
                    text, method=method, fasttext_model_path=ft_path, fallback="en"
                )
            except Exception as e:
                messagebox.showerror("Language detection error", str(e))
                return

            segs, pids = self.segmenter.segment_with_paragraphs(text, lang)
            self.docs.append({
                "name": os.path.basename(p),
                "lang": lang,
                "segments": segs,
                "para_ids": pids,
            })

        self._clear_scores()
        self._balance_all_lengths()
        self._refresh_doc_controls()
        self._refresh_table()
        self.status_var.set(
            f"Loaded {len(self.docs)} document(s) [detect: {method}]. Click 'Auto-align ALL (LaBSE)' to align."
        )

    def import_spreadsheet(self):
        in_path = filedialog.askopenfilename(
            title="Open multilingual alignment file (CSV, Excel, or Calc)",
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

        if not headers or not rows:
            messagebox.showwarning("Empty file", "The selected file contains no alignment rows.")
            return

        start_col = 1 if headers[0].strip() in ("#", "id", "ID", "num") else 0
        # Ignora columnes de rescore (lang_... / sim_...) si venen d'una exportació prèvia
        lang_cols = [
            c for c in range(start_col, len(headers))
            if not headers[c].strip().startswith(("lang_", "sim_"))
        ]
        if not lang_cols:
            messagebox.showwarning("Invalid format", "No language columns found in the selected file.")
            return

        new_docs = []
        for col_idx in lang_cols:
            raw_hdr = headers[col_idx].strip()
            m = re.match(r"^([^\s(]+)\s*\((.+)\)$", raw_hdr)
            if m:
                lang, name = m.group(1).strip(), m.group(2).strip()
            else:
                lang = raw_hdr or f"lang{col_idx}"
                name = os.path.basename(in_path)

            segs = [r[col_idx] if len(r) > col_idx else "" for r in rows]
            pids = [{i} if s.strip() else set() for i, s in enumerate(segs)]
            new_docs.append({
                "name": name,
                "lang": lang,
                "segments": segs,
                "para_ids": pids,
            })

        self._save_state()
        self.docs = new_docs
        self._clear_scores()
        self._balance_all_lengths()
        self._refresh_doc_controls()
        self._refresh_table()
        self.status_var.set(
            f"Opened {len(self.docs)} language column(s) and {len(rows)} rows from {os.path.basename(in_path)}."
        )

    def change_selected_doc_lang(self):
        sel = self.doc_listbox.curselection()
        if not sel:
            messagebox.showinfo("Select document", "Please select a document from the list first.")
            return
        idx = sel[0]
        doc = self.docs[idx]
        old_label = self._doc_label(idx)

        new_lang = simpledialog.askstring(
            "Change language",
            f"Language code for '{doc['name']}':",
            initialvalue=doc["lang"],
            parent=self.root,
        )
        if new_lang is None:
            return
        new_lang = new_lang.strip()
        if not new_lang or new_lang == doc["lang"]:
            return

        self._save_state()
        doc["lang"] = new_lang
        new_label = self._doc_label(idx)

        if self.pivot_choice.get() == old_label:
            self.pivot_choice.set(new_label)
        if self.left_choice.get() == old_label:
            self.left_choice.set(new_label)
        if self.right_choice.get() == old_label:
            self.right_choice.set(new_label)

        self._refresh_doc_controls()
        self.doc_listbox.selection_set(idx)
        self._refresh_table()
        self.status_var.set(f"Updated language for '{doc['name']}' to '{new_lang}'.")

    def remove_selected_doc(self):
        sel = self.doc_listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        self._save_state()
        del self.docs[idx]
        self._clear_scores()
        self._refresh_doc_controls()
        self._refresh_table()
        self.status_var.set(f"Removed document. {len(self.docs)} remaining.")

    def start_auto_align(self):
        if len(self.docs) < 2:
            messagebox.showwarning("Not enough documents", "Please add at least 2 documents to align.")
            return

        pivot_idx = self._get_doc_idx_from_label(self.pivot_choice.get())
        if pivot_idx is None:
            pivot_idx = 0

        self.btn_align.config(state=tk.DISABLED)
        self.btn_rescore.config(state=tk.DISABLED)
        self.status_var.set(
            f"Aligning {len(self.docs)} documents using pivot '{self.docs[pivot_idx]['lang']}' (LaBSE)..."
        )
        docs_copy = copy.deepcopy(self.docs)

        def worker():
            import traceback
            try:
                from sentence_transformers import SentenceTransformer
                if self.labse_model is None:
                    self.labse_model = SentenceTransformer("sentence-transformers/LaBSE")
                aligned_cols, aligned_pids = align_multiple_documents(
                    docs_copy, self.labse_model, pivot_idx=pivot_idx
                )
                self.root.after(0, lambda: self._on_align_done(aligned_cols, aligned_pids))
            except Exception:
                tb = traceback.format_exc()
                print(tb)
                self.root.after(0, lambda msg=tb: self._on_align_error(msg))

        threading.Thread(target=worker, daemon=True).start()

    def _on_align_done(self, aligned_cols, aligned_pids):
        self._save_state()
        for d, col, pcol in zip(self.docs, aligned_cols, aligned_pids):
            d["segments"] = col
            d["para_ids"] = pcol
        self._clear_scores()
        self._balance_all_lengths()
        self._refresh_doc_controls()
        self._refresh_table()
        self.btn_align.config(state=tk.NORMAL)
        self.btn_rescore.config(state=tk.NORMAL)
        rows = len(self.docs[0]["segments"]) if self.docs else 0
        self.status_var.set(f"Multi-alignment complete: {len(self.docs)} documents, {rows} synchronized rows.")

    def _on_align_error(self, msg):
        self.btn_align.config(state=tk.NORMAL)
        self.btn_rescore.config(state=tk.NORMAL)
        self.status_var.set("Auto-alignment failed.")
        messagebox.showerror("Auto-align Error", msg)

    def start_rescore(self):
        if len(self.docs) < 2:
            messagebox.showwarning("Not enough documents", "Please add at least 2 documents to rescore.")
            return

        pivot_idx = self._get_doc_idx_from_label(self.pivot_choice.get())
        if pivot_idx is None:
            pivot_idx = 0

        method = self.lang_detect_method.get()
        ft_path = self.fasttext_model_path.get().strip()

        self.btn_rescore.config(state=tk.DISABLED)
        self.btn_align.config(state=tk.DISABLED)
        self.status_var.set(
            f"Rescoring all segments and paragraphs vs pivot '{self.docs[pivot_idx]['lang']}' (lang: {method}, sim: LaBSE)..."
        )
        self._balance_all_lengths()
        docs_copy = copy.deepcopy(self.docs)

        def worker():
            import traceback
            try:
                from sentence_transformers import SentenceTransformer
                if self.labse_model is None:
                    self.labse_model = SentenceTransformer("sentence-transformers/LaBSE")

                # 1) Mètriques per segment
                seg_cols = [d["segments"] for d in docs_copy]
                seg_det_langs, seg_sims = compute_multi_metrics(
                    seg_cols, pivot_idx, self.labse_model, self.lang_detector, method, ft_path
                )

                # 2) Mètriques per paràgraf reconstruït
                para_rows = build_aligned_paragraphs_multi(docs_copy)
                para_cols = [[r[c + 1] for r in para_rows] for c in range(len(docs_copy))]
                para_det_langs, para_sims = compute_multi_metrics(
                    para_cols, pivot_idx, self.labse_model, self.lang_detector, method, ft_path
                )

                self.root.after(
                    0,
                    lambda: self._on_rescore_done(
                        pivot_idx, seg_det_langs, seg_sims, para_det_langs, para_sims
                    ),
                )
            except Exception:
                tb = traceback.format_exc()
                print(tb)
                self.root.after(0, lambda msg=tb: self._on_rescore_error(msg))

        threading.Thread(target=worker, daemon=True).start()

    def _on_rescore_done(self, pivot_idx, seg_det_langs, seg_sims, para_det_langs, para_sims):
        self.score_pivot_idx = pivot_idx
        self.seg_det_langs = seg_det_langs
        self.seg_sims = seg_sims
        self.para_det_langs = para_det_langs
        self.para_sims = para_sims
        self.has_scores = True
        self._refresh_table()
        self.btn_rescore.config(state=tk.NORMAL)
        self.btn_align.config(state=tk.NORMAL)
        n_segs = len(seg_sims[0]) if seg_sims else 0
        n_paras = len(para_sims[0]) if para_sims else 0
        self.status_var.set(
            f"Rescore complete vs pivot '{self.docs[pivot_idx]['lang']}': "
            f"{n_segs} segments and {n_paras} paragraphs scored."
        )

    def _on_rescore_error(self, msg):
        self.btn_rescore.config(state=tk.NORMAL)
        self.btn_align.config(state=tk.NORMAL)
        self.status_var.set("Rescore failed.")
        messagebox.showerror("Rescore Error", msg)

    def _refresh_table(self, select_idx=None):
        self.tree.delete(*self.tree.get_children())
        li, ri = self._get_view_indices()
        if li is None or ri is None:
            self.tree.heading("left", text="Left")
            self.tree.heading("right", text="Right")
            return

        self._balance_all_lengths()
        self.tree.heading("left", text=self._doc_label(li))
        self.tree.heading("right", text=self._doc_label(ri))

        left_segs = self.docs[li]["segments"]
        right_segs = self.docs[ri]["segments"]
        for i, (s, t) in enumerate(zip(left_segs, right_segs)):
            if self.has_scores and ri < len(self.seg_sims) and i < len(self.seg_sims[ri]):
                ll = self.seg_det_langs[li][i]
                rl = self.seg_det_langs[ri][i]
                sm_val = self.seg_sims[ri][i]
                sm = f"{sm_val:.4f}" if isinstance(sm_val, float) else sm_val
            else:
                ll, rl, sm = "", "", ""
            self.tree.insert("", tk.END, iid=str(i), values=(i + 1, s, t, ll, rl, sm))

        if select_idx is not None and 0 <= select_idx < len(left_segs):
            self.tree.selection_set(str(select_idx))
            self.tree.see(str(select_idx))
            self.on_select(None)

    def _get_selected_idx(self):
        sel = self.tree.selection()
        return int(sel[0]) if sel else None

    def _side_doc_idx(self, side):
        li, ri = self._get_view_indices()
        return li if side == "left" else ri

    def on_select(self, event):
        idx = self._get_selected_idx()
        li, ri = self._get_view_indices()
        if idx is None or li is None or ri is None:
            return
        self.txt_left.delete("1.0", tk.END)
        self.txt_left.insert("1.0", self.docs[li]["segments"][idx])
        self.txt_right.delete("1.0", tk.END)
        self.txt_right.insert("1.0", self.docs[ri]["segments"][idx])

    def apply_edit(self, side):
        idx = self._get_selected_idx()
        di = self._side_doc_idx(side)
        if idx is None or di is None:
            return
        self._save_state()
        self._clear_scores()
        widget = self.txt_left if side == "left" else self.txt_right
        self.docs[di]["segments"][idx] = widget.get("1.0", tk.END).strip()
        self._refresh_table(idx)

    def join_next(self, side):
        idx = self._get_selected_idx()
        di = self._side_doc_idx(side)
        if idx is None or di is None:
            return
        target = self.docs[di]["segments"]
        pids = self.docs[di]["para_ids"]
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
        di = self._side_doc_idx(side)
        if idx is None or di is None:
            return
        widget = self.txt_left if side == "left" else self.txt_right
        text_before = widget.get("1.0", tk.INSERT).strip()
        text_after = widget.get(tk.INSERT, tk.END).strip()
        if not text_after:
            return
        self._save_state()
        self._clear_scores()
        target = self.docs[di]["segments"]
        pids = self.docs[di]["para_ids"]
        target[idx] = text_before
        target.insert(idx + 1, text_after)
        pids.insert(idx + 1, set(pids[idx]))
        self._refresh_table(idx)

    def insert_blank(self, side):
        idx = self._get_selected_idx()
        di = self._side_doc_idx(side)
        if idx is None or di is None:
            return
        self._save_state()
        self._clear_scores()
        self.docs[di]["segments"].insert(idx, "")
        self.docs[di]["para_ids"].insert(idx, set())
        self._refresh_table(idx)

    def delete_cell(self, side):
        idx = self._get_selected_idx()
        di = self._side_doc_idx(side)
        if idx is None or di is None:
            return
        self._save_state()
        self._clear_scores()
        target = self.docs[di]["segments"]
        pids = self.docs[di]["para_ids"]
        del target[idx]
        del pids[idx]
        self._refresh_table(min(idx, max(0, len(target) - 1)))

    def delete_row(self):
        idx = self._get_selected_idx()
        if idx is None or not self.docs:
            return
        self._save_state()
        self._clear_scores()
        for d in self.docs:
            if idx < len(d["segments"]):
                del d["segments"][idx]
            if idx < len(d["para_ids"]):
                del d["para_ids"][idx]
        new_len = len(self.docs[0]["segments"]) if self.docs else 0
        self._refresh_table(min(idx, new_len - 1) if new_len > 0 else None)

    def remove_empty(self):
        if not self.docs:
            return
        self._save_state()
        self._clear_scores()
        self._balance_all_lengths()
        n_rows = len(self.docs[0]["segments"])
        keep = [i for i in range(n_rows) if any(d["segments"][i].strip() for d in self.docs)]
        for d in self.docs:
            d["segments"] = [d["segments"][i] for i in keep]
            d["para_ids"] = [d["para_ids"][i] for i in keep]
        self._refresh_table()

    def export_spreadsheet(self):
        """Exporta l'alineació multilingüe en dos nivells (segments i paràgrafs) a CSV, XLSX o ODS."""
        if not self.docs:
            messagebox.showwarning("No data", "There are no documents to export.")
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

        self._balance_all_lengths()
        base_headers = ["#"] + [f"{d['lang']} ({d['name']})" for d in self.docs]
        n_rows = len(self.docs[0]["segments"])
        para_rows = build_aligned_paragraphs_multi(self.docs)

        include_scores = (
            self.has_scores
            and len(self.seg_det_langs) == len(self.docs)
            and len(self.seg_sims) == len(self.docs)
            and (not self.seg_sims or len(self.seg_sims[0]) == n_rows)
        )

        if include_scores:
            piv_lang = self.docs[self.score_pivot_idx]["lang"] if self.score_pivot_idx is not None else "pivot"
            score_headers = []
            for d in self.docs:
                score_headers.append(f"lang_{d['lang']}")
            for c, d in enumerate(self.docs):
                if c != self.score_pivot_idx:
                    score_headers.append(f"sim_{d['lang']}_vs_{piv_lang}")
            headers = base_headers + score_headers

            seg_rows = []
            for i in range(n_rows):
                if not any(d["segments"][i].strip() for d in self.docs):
                    continue
                row = [i + 1] + [d["segments"][i] for d in self.docs]
                row.extend(self.seg_det_langs[c][i] for c in range(len(self.docs)))
                row.extend(
                    self.seg_sims[c][i]
                    for c in range(len(self.docs))
                    if c != self.score_pivot_idx
                )
                seg_rows.append(row)

            if self.para_det_langs and len(self.para_det_langs[0]) == len(para_rows):
                enriched_para_rows = []
                for pi, pr in enumerate(para_rows):
                    row = list(pr)
                    row.extend(self.para_det_langs[c][pi] for c in range(len(self.docs)))
                    row.extend(
                        self.para_sims[c][pi]
                        for c in range(len(self.docs))
                        if c != self.score_pivot_idx
                    )
                    enriched_para_rows.append(row)
                para_rows = enriched_para_rows
        else:
            headers = base_headers
            seg_rows = [
                [i + 1] + [d["segments"][i] for d in self.docs]
                for i in range(n_rows)
                if any(d["segments"][i].strip() for d in self.docs)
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

    def save_tmx(self):
        if not self.docs:
            messagebox.showwarning("No data", "There are no documents to save.")
            return
        out_path = filedialog.asksaveasfilename(
            title="Save multilingual TMX file",
            defaultextension=".tmx",
            filetypes=[("TMX files", "*.tmx"), ("All files", "*.*")]
        )
        if not out_path:
            return

        self._balance_all_lengths()
        pivot_idx = self._get_doc_idx_from_label(self.pivot_choice.get()) or 0

        tmx = ET.Element("tmx", version="1.4")
        ET.SubElement(tmx, "header", {
            "creationtool": "MultiText2TMX Python",
            "creationtoolversion": "1.3",
            "datatype": "PlainText",
            "segtype": "sentence",
            "adminlang": "en",
            "srclang": self.docs[pivot_idx]["lang"],
            "o-tmf": "unknown"
        })
        body = ET.SubElement(tmx, "body")

        n_rows = len(self.docs[0]["segments"])
        for i in range(n_rows):
            if not any(d["segments"][i].strip() for d in self.docs):
                continue
            tu = ET.SubElement(body, "tu")
            for d in self.docs:
                seg_text = d["segments"][i].strip()
                if seg_text:
                    tuv = ET.SubElement(tu, "tuv", {"xml:lang": d["lang"]})
                    ET.SubElement(tuv, "seg").text = seg_text

        raw_xml = ET.tostring(tmx, encoding="utf-8")
        pretty_xml = minidom.parseString(raw_xml).toprettyxml(indent="  ", encoding="utf-8")

        try:
            with open(out_path, "wb") as f:
                f.write(pretty_xml)
            messagebox.showinfo("Saved", f"Multilingual TMX saved to:\n{out_path}")
        except Exception as e:
            messagebox.showerror("Error saving file", f"Could not save TMX file:\n{e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = MultiText2TmxApp(root)
    root.mainloop()
