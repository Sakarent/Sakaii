#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
A lire - Éditeur de supports / lignes de tuyauterie  (v4 · interface PyQt6)
===========================================================================
Interface « plan de bureau d'études » : fond de plan quadrillé, cartouche, traits
cyan et cotes ambre. Thèmes BLUEPRINT (sombre) et PAPIER (clair).

Génère et modifie le fichier « A lire.txt » :
  1. On déclare les LIGNES de tuyauterie avec la DATE du calcul de flexibilité
     sur laquelle le calcul du support s'appuie (définie une seule fois ici).
  2. Pour chaque SUPPORT, on coche les lignes qui lui sont associées, avec
     la fonction (BV / GL / CB), le DN et un commentaire éventuel.
  3. Le nom du CALCULATEUR est repris dans l'entête pour la traçabilité.
  4. Import du fichier de la révision précédente (contre-vérification) avec suivi
     automatique des lignes / associations ajoutées, modifiées ou supprimées. Le .txt ne
     contient pas de colonnes STATUT / ANCIEN : les changements sont décrits dans la section
     « MODIFICATIONS PAR RAPPORT A LA REVISION PRECEDENTE » en tête du fichier.
  5. Chaque association d'un support porte un NUMÉRO D'ATTACHE (Attache 1, Attache 2…),
     unique par support : une même ligne peut donc être reprise plusieurs fois sur un
     support sans ambiguïté.
  6. Coordonnées (X, Y, Z) du centre de la tuyauterie pour chaque attache : elles ne sont
     PAS écrites dans le .txt mais dans un fichier Excel dédié,
     « <nom du txt>_coordonnees.xlsx » (colonnes SUPPORT | ATTACHE | X | Y | Z), créé à côté
     du .txt à chaque enregistrement et relu automatiquement à l'ouverture / à l'import.
     La ligne, la fonction et le DN ne sont écrits que dans le .txt (pas de répétition).

Installation :   pip install PyQt6 openpyxl
Lancement    :   python a_lire_qt.py [chemin_du_fichier.txt]
"""
import datetime
import math
import os
import random
import re
import sys
import tempfile
from collections import deque
from dataclasses import dataclass, field
from typing import List, Optional

try:
    from PyQt6.QtCore import QPointF, QRect, QRectF, QSize, Qt, QTimer, pyqtSignal
    from PyQt6.QtGui import (QColor, QFont, QFontDatabase, QKeySequence, QLinearGradient, QPainter,
                             QPainterPath, QPen, QPixmap, QPolygonF, QShortcut)
    from PyQt6.QtWidgets import (QAbstractItemView, QApplication, QButtonGroup, QCheckBox, QDialog,
                                 QFileDialog, QFrame, QHBoxLayout, QInputDialog, QLabel, QLineEdit,
                                 QListWidget, QListWidgetItem, QMainWindow, QMessageBox,
                                 QPlainTextEdit, QPushButton, QScrollArea, QStyle,
                                 QStyledItemDelegate, QTableWidget, QTableWidgetItem, QTabWidget,
                                 QVBoxLayout, QWidget)
except ImportError:  # pragma: no cover
    sys.exit("Le module « PyQt6 » est requis :  pip install PyQt6")

try:  # facultatif : sans openpyxl le .txt reste enregistrable, mais pas le fichier de coordonnées
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:  # pragma: no cover
    openpyxl = None

# ════════════════════════════════════════════════════════════════════════════
#  MODÈLE DE DONNÉES
# ════════════════════════════════════════════════════════════════════════════
FUNCS = ["BV", "GL", "CB"]

ST_NEW, ST_SAME, ST_MOD, ST_DEL = "Nouvelle", "Inchangée", "Modifiée", "Supprimée"
ST_ICON = {ST_NEW: "+ Nouvelle", ST_SAME: "Inchangée", ST_MOD: "~ Modifiée", ST_DEL: "− Supprimée"}

DEFAULT_FILENAME = "A lire.txt"
BAR = "=" * 78

XLSX_SUFFIX = "_coordonnees.xlsx"    # fichier Excel des coordonnées, à côté du .txt
XL_SHEET = "Coordonnées"
XL_HEADS = ["SUPPORT", "ATTACHE", "X", "Y", "Z"]


def today() -> str:
    return datetime.date.today().strftime("%d/%m/%Y")


def norm_date(txt: str) -> str:
    """Normalise une date saisie en JJ/MM/AAAA. Vide accepté. Lève ValueError sinon."""
    s = (txt or "").strip()
    if not s:
        return ""
    for f in ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d/%m/%y", "%d-%m-%y",
              "%d.%m.%y", "%Y-%m-%d", "%d%m%Y"):
        try:
            return datetime.datetime.strptime(s, f).strftime("%d/%m/%Y")
        except ValueError:
            continue
    raise ValueError(f"Date invalide : « {s} » (format attendu JJ/MM/AAAA)")


@dataclass(eq=False)
class Line:
    """Ligne de tuyauterie + date du calcul de flexibilité de référence."""
    name: str
    date: str = ""
    comment: str = ""
    status: str = ST_NEW
    orig: Optional[tuple] = None  # (nom, date) de la révision précédente

    def snap(self) -> tuple:
        return (self.name, self.date)

    def refresh(self):
        if self.orig is None:
            self.status = ST_NEW
        else:
            self.status = ST_SAME if self.snap() == self.orig else ST_MOD


@dataclass(eq=False)
class Link:
    """Association d'une ligne à un support (fonction, DN, commentaire)."""
    line: Line
    func: str = "BV"
    dn: str = ""
    comment: str = ""
    status: str = ST_NEW
    orig: Optional[tuple] = None  # (fonction, DN) de la révision précédente
    # coordonnées du centre de la tuyauterie : stockées dans l'Excel, jamais dans le .txt,
    # et sans effet sur le suivi des modifications (snap) du .txt
    x: str = ""
    y: str = ""
    z: str = ""
    n: int = 0  # numéro d'attache, unique par support (0 = pas encore attribué)

    def snap(self) -> tuple:
        return (self.func, self.dn)

    def has_coords(self) -> bool:
        return bool(self.x.strip() and self.y.strip() and self.z.strip())

    def eff(self) -> str:
        return ST_DEL if self.line.status == ST_DEL else self.status

    def refresh(self):
        if self.orig is None:
            self.status = ST_NEW
        else:
            self.status = ST_SAME if self.snap() == self.orig else ST_MOD

    def active(self) -> bool:
        return self.status != ST_DEL and self.line.status != ST_DEL


@dataclass(eq=False)
class Support:
    name: str
    note: str = ""
    is_new: bool = True
    links: List[Link] = field(default_factory=list)

    def link_for(self, line: Line) -> Optional[Link]:
        for k in self.links:
            if k.line is line:
                return k
        return None

    def links_for(self, line: Line) -> List[Link]:
        return [k for k in self.links if k.line is line]

    def n_active(self) -> int:
        return sum(1 for k in self.links if k.active())

    def next_n(self) -> int:
        """Prochain numéro d'attache libre (on ne réutilise pas les numéros : ils servent de clé Excel)."""
        return max((k.n for k in self.links), default=0) + 1

    def n_taken(self, n: int, exclude: Optional["Link"] = None) -> bool:
        return any(k.n == n and k is not exclude for k in self.links)


@dataclass(eq=False)
class Doc:
    envelope: str = ""
    calculator: str = ""
    revision: str = "A"
    date: str = field(default_factory=today)
    comment: str = ""
    lines: List[Line] = field(default_factory=list)
    supports: List[Support] = field(default_factory=list)
    baseline: set = field(default_factory=set)  # supports connus de la révision précédente

    def find_line(self, name: str) -> Optional[Line]:
        n = name.strip().lower()
        return next((l for l in self.lines if l.name.lower() == n), None)

    def removed_supports(self) -> List[str]:
        present = {s.name for s in self.supports}
        return sorted(self.baseline - present)

    def has_prev(self) -> bool:
        return bool(self.baseline) or any(l.orig is not None for l in self.lines)

    def line_counts(self):
        c = {ST_NEW: 0, ST_MOD: 0, ST_DEL: 0, ST_SAME: 0}
        for l in self.lines:
            c[l.status] += 1
        return c

    def link_counts(self):
        c = {ST_NEW: 0, ST_MOD: 0, ST_DEL: 0, ST_SAME: 0}
        for s in self.supports:
            for k in s.links:
                if k.line.status != ST_DEL:
                    c[k.status] += 1
        return c

    def supports_of(self, line: Line) -> List[str]:
        return [s.name for s in self.supports
                if any(k.line is line and k.status != ST_DEL for k in s.links)]


# ════════════════════════════════════════════════════════════════════════════
#  FICHIER EXCEL DES COORDONNÉES (centres de tuyauteries)
# ════════════════════════════════════════════════════════════════════════════
def coords_path(txt_path: str) -> str:
    """« dossier/A lire.txt »  ->  « dossier/A lire_coordonnees.xlsx »."""
    return os.path.splitext(txt_path)[0] + XLSX_SUFFIX


def _att_num(v) -> Optional[int]:
    """« Attache 3 », « 3 », 3 ou 3.0  ->  3 ; sinon None."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return int(v) if v > 0 else None
    m = re.search(r"\d+", str(v))
    return int(m.group()) if m and int(m.group()) > 0 else None


def _fix_attaches(sup: "Support"):
    """Garantit des numéros d'attache uniques et non nuls (anciens fichiers sans numéro, doublons)."""
    seen = set()
    for k in sup.links:
        if k.n > 0 and k.n not in seen:
            seen.add(k.n)
        else:
            k.n = 0
    for k in sup.links:
        if k.n == 0:
            k.n = max(seen, default=0) + 1
            seen.add(k.n)


def _to_cell(v: str):
    """Texte saisi -> nombre si possible (virgule décimale acceptée), sinon texte tel quel."""
    t = (v or "").strip()
    if not t:
        return None
    try:
        return float(t.replace("\u202f", "").replace("\xa0", "").replace(" ", "").replace(",", "."))
    except ValueError:
        return t


def _from_cell(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def write_coords_xlsx(doc: Doc, path: str) -> int:
    """Écrit, pour chaque attache active, SUPPORT | ATTACHE | X | Y | Z (la ligne, la fonction et le DN
    restent dans le .txt). Renvoie le nombre de lignes écrites."""
    if openpyxl is None:
        raise RuntimeError("Le module « openpyxl » est requis :  pip install openpyxl")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = XL_SHEET
    side = Side(style="thin", color="B0B7C3")
    border = Border(left=side, right=side, top=side, bottom=side)
    head_font = Font(name="Arial", bold=True)
    body_font = Font(name="Arial")

    for c, h in enumerate(XL_HEADS, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font, cell.border = head_font, border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    r = 1
    for s in doc.supports:
        for k in sorted((k for k in s.links if k.active()), key=lambda k: k.n):
            r += 1
            vals = [s.name, k.n, _to_cell(k.x), _to_cell(k.y), _to_cell(k.z)]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(row=r, column=c, value=v)
                cell.font, cell.border = body_font, border
                cell.alignment = Alignment(horizontal="left" if c == 1 else "center")
                if c == 2:
                    cell.number_format = '"Attache "0'  # valeur numérique, affichée « Attache 1 »
    for c, w in enumerate([26, 14, 16, 16, 16], 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(XL_HEADS))}{max(r, 2)}"
    wb.save(path)
    return r - 1


def load_coords_xlsx(doc: Doc, path: str) -> int:
    """Relit les X/Y/Z du fichier de coordonnées et les applique aux attaches du doc,
    rapprochées par (support, numéro d'attache). Renvoie le nombre d'attaches renseignées."""
    if openpyxl is None or not os.path.isfile(path):
        return 0
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[XL_SHEET] if XL_SHEET in wb.sheetnames else wb.active
    rows = ws.iter_rows(values_only=True)
    head = next(rows, None)
    if not head:
        wb.close()
        return 0
    idx = {str(h).strip().upper(): i for i, h in enumerate(head) if h is not None}
    if any(h not in idx for h in XL_HEADS):
        wb.close()
        raise ValueError("En-têtes attendus dans le fichier de coordonnées : " + ", ".join(XL_HEADS))
    table = {}
    for row in rows:
        g = lambda n: row[idx[n]] if idx[n] < len(row) else None
        sup, n = _from_cell(g("SUPPORT")), _att_num(g("ATTACHE"))
        if sup and n:
            table[(sup.lower(), n)] = (_from_cell(g("X")), _from_cell(g("Y")), _from_cell(g("Z")))
    wb.close()
    cnt = 0
    for s in doc.supports:
        for k in s.links:
            xyz = table.get((s.name.lower(), k.n))
            if xyz and any(xyz):
                k.x, k.y, k.z = xyz
                cnt += 1
    return cnt


# ════════════════════════════════════════════════════════════════════════════
#  LECTURE / ÉCRITURE DU .TXT
# ════════════════════════════════════════════════════════════════════════════
RE_OLD = re.compile(r"^(.*?)\s*\[(.*)\]$")


def _clean(t) -> str:
    return str(t).replace("|", "/").replace("│", "/").replace("\n", " ").strip()


def _grid(heads, rows, align=None) -> List[str]:
    """Tableau à bordures façon Excel, en ASCII pur (s'affiche partout)."""
    n = len(heads)
    align = align or ["l"] * n
    w = [max(len(heads[i]), *(len(r[i]) for r in rows)) + 2 for i in range(n)]

    def cell(t, i, a):
        return t.center(w[i]) if a == "c" else (" " + t).ljust(w[i])

    def hline(f="-"):
        return "+" + "+".join(f * x for x in w) + "+"

    out = [hline(),
           "|" + "|".join(cell(heads[i], i, "c") for i in range(n)) + "|",
           hline("=")]
    for r in rows:
        out.append("|" + "|".join(cell(r[i], i, align[i]) for i in range(n)) + "|")
        out.append(hline())
    return out


def _fd(t: tuple) -> str:
    return f"{t[0]} / {t[1] or 'DN ?'}"


def summary_lines(doc: Doc) -> List[str]:
    out = []
    l_out = []
    for l in doc.lines:
        if l.status == ST_NEW:
            l_out.append(f"    + Ajoutée   : {l.name} [{l.date or 'sans date'}]")
        elif l.status == ST_MOD and l.orig:
            l_out.append(f"    ~ Modifiée  : {l.orig[0]} [{l.orig[1] or 'sans date'}]  ->  "
                         f"{l.name} [{l.date or 'sans date'}]")
        elif l.status == ST_DEL:
            l_out.append(f"    - Supprimée : {l.name} [{l.date or 'sans date'}]")
    if l_out:
        out += ["  Lignes :"] + l_out
    s_out = []
    for s in doc.supports:
        rows = []
        for k in s.links:
            if k.line.status == ST_DEL:
                continue
            if k.status == ST_NEW:
                rows.append(f"      + Ligne associée  : Attache {k.n} - {k.line.name} ({_fd(k.snap())})")
            elif k.status == ST_MOD and k.orig:
                rows.append(f"      ~ Modifiée        : Attache {k.n} - {k.line.name} {_fd(k.orig)} -> {_fd(k.snap())}")
            elif k.status == ST_DEL:
                rows.append(f"      - Ligne dissociée : Attache {k.n} - {k.line.name} ({_fd(k.snap())})")
        if rows or s.is_new:
            s_out.append(f"    {s.name}" + ("  (nouveau support)" if s.is_new else ""))
            s_out += rows
    for r in doc.removed_supports():
        s_out.append(f"    - Support supprimé : {r}")
    if s_out:
        out += ["  Supports :"] + s_out
    return out


def render(doc: Doc) -> str:
    prev = doc.has_prev()
    out = [BAR, " A LIRE", BAR,
           f"Enveloppe   : {_clean(doc.envelope)}",
           f"Calculateur : {_clean(doc.calculator)}",
           f"Révision    : {_clean(doc.revision)}",
           f"Date        : {_clean(doc.date)}"]
    if doc.comment.strip():
        out.append(f"Commentaire : {_clean(doc.comment)}")
    if prev:
        summ = summary_lines(doc)
        if summ:
            out += ["", "--- MODIFICATIONS PAR RAPPORT A LA REVISION PRECEDENTE ---"] + summ
    out += ["", BAR, ""]

    out.append("LIGNES (date du calcul de flexibilité de référence)")
    live = [l for l in doc.lines if l.status != ST_DEL]  # les supprimées figurent dans la section MODIFICATIONS
    if not live:
        out.append("(aucune ligne)")
    else:
        rows = [[_clean(l.name), l.date or "-", _clean(l.comment)] for l in live]
        out += _grid(["LIGNE", "DATE FLEXIBILITE", "COMMENTAIRE"], rows, ["l", "c", "l"])
    out.append("")

    for s in doc.supports:
        out.append(f"SUPPORT : {_clean(s.name)}")
        if s.is_new and prev:
            out.append("Statut : Nouveau")
        if s.note.strip():
            out.append(f"Note : {_clean(s.note)}")
        live_links = sorted((k for k in s.links if k.active()), key=lambda k: k.n)
        if not live_links:
            out.append("(aucune ligne associée)")
        else:
            rows = [[f"Attache {k.n}", _clean(k.line.name), k.func, _clean(k.dn) or "-", _clean(k.comment)]
                    for k in live_links]
            out += _grid(["ATTACHE", "LIGNE", "FONCTION", "DN", "COMMENTAIRE"], rows,
                         ["c", "l", "c", "c", "l"])
        out.append("")
    removed = doc.removed_supports()
    if removed and prev:
        out.append("Supports supprimés : " + ", ".join(removed))
        out.append("")
    return "\n".join(out)


def read_text(path: str) -> str:
    for enc in ("utf-8-sig", "cp1252"):
        try:
            with open(path, "r", encoding=enc) as f:
                return f.read()
        except UnicodeDecodeError:
            continue
    raise ValueError("Encodage du fichier non reconnu")


def _status(cell: str) -> str:
    return cell if cell in ST_ICON else ST_NEW


def _has_real_status(cell: str) -> bool:
    return cell in ST_ICON


# colonnes des tableaux, lues via leur en-tête : le format actuel n'a ni STATUT ni ANCIEN, mais les
# anciens fichiers (avec ces colonnes, avec ou sans ATTACHE) restent lisibles et restaurent leur suivi.
DEFAULT_COLMAP = {"attache": 0, "ligne": 1, "fonction": 2, "dn": 3, "statut": 4, "ancien": 5,
                  "commentaire": 6}
DEFAULT_LCOLMAP = {"ligne": 0, "date flexibilite": 1, "statut": 2, "ancien": 3, "commentaire": 4}


def parse(text: str):
    """Renvoie (Doc, nb_lignes_illisibles)."""
    doc = Doc(date="")
    mode, cur, bad = "head", None, 0
    removed, by_name, saw_status = set(), {}, False
    colmap, lcolmap = dict(DEFAULT_COLMAP), dict(DEFAULT_LCOLMAP)
    for raw in text.splitlines():
        line = raw.rstrip().replace("│", "|")
        if not line.strip():
            continue
        st_ = line.strip()
        if len(st_) > 3 and st_[0] in "+┌├└╞" and set(st_) <= set("+-=┌┬┐├┼┤└┴┘╞╪╡─═"):
            continue  # bordures de la grille (ASCII ou ancien tracé de boîte)
        if line.lstrip().startswith("|"):  # ligne de grille : on retire les barres extérieures
            line = line.strip()[1:]
            if line.endswith("|"):
                line = line[:-1]
        low = line.lower()
        if low.startswith("supports supprim") and ":" in line:
            removed = {x.strip() for x in line.split(":", 1)[1].split(",") if x.strip()}
            continue
        if line.startswith("SUPPORT"):
            cur = Support(line.split(":", 1)[1].strip() if ":" in line else "", is_new=False)
            doc.supports.append(cur)
            mode = "support"
            colmap = dict(DEFAULT_COLMAP)
            continue
        if line.startswith("LIGNES"):
            mode = "lines"
            lcolmap = dict(DEFAULT_LCOLMAP)
            continue
        if "|" not in line:
            if ":" not in line:
                continue
            key, val = (x.strip() for x in line.split(":", 1))
            k = key.lower()
            if mode == "head" and line[0] not in " -":
                for pref, attr in (("enveloppe", "envelope"), ("calculateur", "calculator"),
                                   ("révision", "revision"), ("revision", "revision"),
                                   ("date", "date"), ("commentaire", "comment")):
                    if k.startswith(pref):
                        setattr(doc, attr, val)
                        break
            elif mode == "support" and cur is not None:
                if k == "note":
                    cur.note = val
                elif k == "statut" and val.lower().startswith("nouv"):
                    cur.is_new = True
            continue
        if set(line) <= set("-+| "):
            continue
        cells = [c.strip() for c in line.split("|")]
        cells += [""] * (8 - len(cells))
        if cells[0].upper() in ("LIGNE", "ATTACHE"):
            if mode == "support":
                colmap = {c.lower(): i for i, c in enumerate(cells) if c}
            elif mode == "lines":
                lcolmap = {c.lower(): i for i, c in enumerate(cells) if c}
            continue

        def col(n):
            i = (lcolmap if mode == "lines" else colmap).get(n)
            return cells[i] if i is not None and i < len(cells) else ""

        name = cells[0] if mode == "lines" else col("ligne")
        if not name:
            bad += 1
            continue

        saw_status = saw_status or _has_real_status(col("statut"))
        if mode == "lines":
            raw_d = col("date flexibilite")
            try:
                date = norm_date(raw_d) if raw_d != "-" else ""
            except ValueError:
                date, bad = "", bad + 1
            status = _status(col("statut"))
            m = RE_OLD.match(col("ancien"))
            l = Line(name, date, col("commentaire"), status)
            if status == ST_NEW:
                l.orig = None
            elif status == ST_MOD and m:
                try:
                    l.orig = (m.group(1), norm_date(m.group(2)))
                except ValueError:
                    l.orig = l.snap()
            else:
                l.orig = l.snap()
            doc.lines.append(l)
            by_name[name.lower()] = l
        elif mode == "support" and cur is not None:
            line_obj = by_name.get(name.lower())
            if line_obj is None:  # ligne absente du tableau LIGNES : on la crée
                d = ""
                raw_d = col("date flexibilite")  # ancien format uniquement
                if raw_d and raw_d != "-":
                    try:
                        d = norm_date(raw_d)
                    except ValueError:
                        d = ""
                line_obj = Line(name, d, "", ST_SAME)
                line_obj.orig = line_obj.snap()
                doc.lines.append(line_obj)
                by_name[name.lower()] = line_obj
            func = col("fonction").upper() if col("fonction").upper() in FUNCS else "BV"
            dn = col("dn")
            dn = "" if dn == "-" else dn
            status = _status(col("statut"))
            old_cell = col("ancien")
            m = RE_OLD.match(old_cell)
            if m:
                of = m.group(1).strip().upper()
                old = (of if of in FUNCS else func, m.group(2).strip())
            else:
                of = old_cell.upper()
                old = (of if of in FUNCS else func, dn)
            k = Link(line_obj, func, dn, col("commentaire"), status, n=_att_num(col("attache")) or 0)
            if status == ST_NEW:
                k.orig = None
            elif status == ST_MOD:
                k.orig = old
            else:
                k.orig = (func, dn)
            cur.links.append(k)
        else:
            bad += 1
    for sp in doc.supports:  # anciens fichiers sans « Attache » : numérotation automatique
        _fix_attaches(sp)
    if not saw_status:  # sans colonnes de statut : le suivi n'est pas restauré, tout est « nouveau »
        removed = set()
        for s in doc.supports:
            s.is_new = True
    doc.baseline = removed | {s.name for s in doc.supports if not s.is_new}
    return doc, bad


def next_revision(r: str) -> str:
    r = r.strip()
    if not r:
        return "A"
    if r.isdigit():
        return str(int(r) + 1)
    if len(r) == 1 and r.isalpha() and r.upper() != "Z":
        return chr(ord(r) + 1)
    return r + "+1"


def as_new_revision(prev: Doc) -> Doc:
    """Transforme le fichier précédent en point de départ d'une nouvelle révision."""
    new = Doc(envelope=prev.envelope, calculator=prev.calculator,
              revision=next_revision(prev.revision))
    mapping = {}
    for l in prev.lines:
        if l.status == ST_DEL:
            continue
        nl = Line(l.name, l.date, l.comment, ST_SAME)
        nl.orig = nl.snap()
        new.lines.append(nl)
        mapping[id(l)] = nl
    for s in prev.supports:
        ns = Support(s.name, s.note, is_new=False)
        for k in s.links:
            if k.status == ST_DEL or id(k.line) not in mapping:
                continue
            ns.links.append(Link(mapping[id(k.line)], k.func, k.dn, k.comment, ST_SAME,
                                 (k.func, k.dn), k.x, k.y, k.z, k.n))
        new.supports.append(ns)
    new.baseline = {s.name for s in new.supports}
    return new


# ════════════════════════════════════════════════════════════════════════════
#  INTERFACE PyQt6  —  thème « plan de bureau d'études »
# ════════════════════════════════════════════════════════════════════════════
PALETTES = {
    "blueprint": dict(
        bg="#071426", grid="#10294a", grid_major="#183c68", panel="#0c213a", panel_a="rgba(12,33,58,228)",
        panel2="#10304f", input="#08182d", hover="#123a62", line="#2b5d90", line_soft="#17395c",
        text="#e2efff", muted="#7ea2c8", accent="#38bdf8", accent_hi="#7dd3fc", accent_rgb="56,189,248",
        onaccent="#04121f", amber="#fbbf24", ok="#34d399", warn="#fbbf24", err="#f87171",
        sel="#14486f", alt="#0a1d34"),
    "papier": dict(
        bg="#f2eee2", grid="#e6e0cd", grid_major="#d3cbb2", panel="#fbfaf5", panel_a="rgba(251,250,245,236)",
        panel2="#ebe6d6", input="#ffffff", hover="#e3edf8", line="#8a97a6", line_soft="#d6d0bd",
        text="#14202c", muted="#5a6b7b", accent="#0b5cad", accent_hi="#1d78d3", accent_rgb="11,92,173",
        onaccent="#ffffff", amber="#b45309", ok="#15803d", warn="#b45309", err="#b91c1c",
        sel="#cfe2f7", alt="#f6f3ea"),
}
CUR = {"name": "blueprint", "ui": "Segoe UI", "mono": "Consolas"}
ROLE_N = Qt.ItemDataRole.UserRole + 1
ROLE_NEW = Qt.ItemDataRole.UserRole + 2


def P() -> dict:
    return PALETTES[CUR["name"]]


def pick_font(candidates, fallback):
    have = set(QFontDatabase.families())
    return next((c for c in candidates if c in have), fallback)


def make_tick(color: str) -> str:
    """Coche des cases (PNG généré à la volée, référencé par la feuille de style)."""
    d = os.path.join(tempfile.gettempdir(), "a_lire_qt")
    os.makedirs(d, exist_ok=True)
    pm = QPixmap(16, 16)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    pen = QPen(QColor(color), 2.2)
    pen.setCapStyle(Qt.PenCapStyle.RoundCap)
    pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
    p.setPen(pen)
    p.drawPolyline([QPointF(3.5, 8.5), QPointF(6.8, 11.8), QPointF(12.5, 4.8)])
    p.end()
    path = os.path.join(d, "tick_" + color.strip("#") + ".png")
    pm.save(path)
    return path.replace("\\", "/")


QSS = """
QWidget { color:@text@; font-family:"@ui@"; font-size:13px; }
QMainWindow, QDialog, QMessageBox, QInputDialog { background:@bg@; }
QLabel { background:transparent; }
QToolTip { background:@panel2@; color:@text@; border:1px solid @accent@; padding:4px 6px; }

QFrame#panel { background:@panel_a@; border:1px solid @line@; }
QFrame#card  { background:@panel2@; border:1px solid @line_soft@; }
QFrame#cartouche { background:@panel_a@; border:1px solid @line@; }
QFrame#cell { background:transparent; border:none; border-right:1px solid @line@; }
QFrame#cell[last="true"] { border-right:none; }
QFrame#cell QLineEdit { border:none; border-bottom:1px solid transparent; background:transparent;
                        padding:1px 0 3px 0; font-size:14px; font-weight:600; border-radius:0; }
QFrame#cell QLineEdit:focus { border-bottom:1px solid @accent@; background:transparent; }
QFrame#statusbar { background:@panel_a@; border:1px solid @line_soft@; }
QFrame#rule { background:@line@; border:none; max-height:1px; min-height:1px; }

QLabel#title { color:@text@; font-family:"@mono@"; font-size:26px; font-weight:800; }
QLabel#subtitle { color:@muted@; font-family:"@mono@"; font-size:10px; }
QLabel#cap { color:@muted@; font-family:"@mono@"; font-size:9px; font-weight:700; }
QLabel#sect { color:@amber@; font-family:"@mono@"; font-size:11px; font-weight:800; }
QLabel#sectr { color:@muted@; font-family:"@mono@"; font-size:10px; }
QLabel#h2 { color:@text@; font-family:"@mono@"; font-size:20px; font-weight:800; }
QLabel#colh { color:@amber@; font-family:"@mono@"; font-size:9px; font-weight:800; }
QLabel#mono { font-family:"@mono@"; }
QLabel#empty { color:@muted@; font-size:13px; }
QLabel#filebadge { font-family:"@mono@"; font-size:12px; font-weight:700; }

QLineEdit { background:@input@; border:1px solid @line@; border-radius:2px; padding:6px 9px;
            selection-background-color:@accent@; selection-color:@onaccent@; }
QLineEdit:focus { border:1px solid @accent@; }
QLineEdit:disabled { color:@muted@; background:transparent; border:1px solid @line_soft@; }
QLineEdit[mono="true"] { font-family:"@mono@"; }
QLineEdit[compact="true"] { padding:2px 6px; }

QPushButton { background:transparent; border:1px solid @line@; border-radius:2px; padding:7px 14px;
              color:@text@; font-weight:600; }
QPushButton:hover { border-color:@accent@; color:@accent@; background:@hover@; }
QPushButton:pressed { background:@sel@; }
QPushButton:disabled { color:@muted@; border-color:@line_soft@; }
QPushButton[kind="primary"] { background:@accent@; border-color:@accent@; color:@onaccent@; }
QPushButton[kind="primary"]:hover { background:@accent_hi@; border-color:@accent_hi@; color:@onaccent@; }
QPushButton[kind="ok"] { border-color:@ok@; color:@ok@; }
QPushButton[kind="ok"]:hover { background:@ok@; color:@onaccent@; border-color:@ok@; }
QPushButton[kind="danger"] { border-color:@err@; color:@err@; }
QPushButton[kind="danger"]:hover { background:@err@; color:@onaccent@; border-color:@err@; }
QPushButton[kind="amber"] { border-color:@amber@; color:@amber@; }
QPushButton[kind="amber"]:hover { background:@amber@; color:@onaccent@; border-color:@amber@; }
QPushButton[small="true"] { padding:5px 9px; font-size:12px; }
QPushButton[seg="true"] { background:@input@; color:@muted@; border:1px solid @line@; padding:0;
                          font-family:"@mono@"; font-size:12px; font-weight:700; }
QPushButton[seg="true"]:hover { color:@accent@; border-color:@accent@; background:@input@; }
QPushButton[seg="true"]:checked { background:@accent@; color:@onaccent@; border-color:@accent@; }
QPushButton[seg="true"]:disabled { background:transparent; color:@line@; border-color:@line_soft@; }
QPushButton[plus="true"] { padding:0; font-size:16px; font-weight:700; }

QCheckBox { spacing:9px; background:transparent; }
QCheckBox::indicator { width:16px; height:16px; border:1px solid @line@; background:@input@; border-radius:2px; }
QCheckBox::indicator:hover { border-color:@accent@; }
QCheckBox::indicator:checked { background:@accent@; border-color:@accent@; image:url("@tick@"); }

QFrame#row { background:transparent; border:none; border-bottom:1px solid @line_soft@;
             border-left:3px solid transparent; }
QFrame#row[on="true"] { background:rgba(@accent_rgb@,22); border-left:3px solid @accent@; }
QFrame#row:hover { background:rgba(@accent_rgb@,34); }
QFrame#rowhead { background:@panel2@; border:none; border-bottom:2px solid @line@; }

QTabWidget::pane { border:none; background:transparent; top:-1px; }
QTabBar { background:transparent; }
QTabBar::tab { background:transparent; color:@muted@; padding:10px 22px; border:none;
               border-bottom:2px solid @line_soft@; font-family:"@mono@"; font-weight:700; font-size:12px;
               margin-right:2px; }
QTabBar::tab:hover { color:@text@; }
QTabBar::tab:selected { color:@accent@; border-bottom:2px solid @amber@; background:rgba(@accent_rgb@,18); }

QTableWidget { background:@input@; alternate-background-color:@alt@; border:1px solid @line@;
               gridline-color:@line_soft@; selection-background-color:@sel@; selection-color:@text@;
               outline:none; }
QTableWidget::item { padding:4px 8px; border:none; }
QHeaderView { background:transparent; }
QHeaderView::section { background:@panel2@; color:@amber@; border:none; border-bottom:2px solid @line@;
                       border-right:1px solid @line_soft@; padding:8px 9px; font-family:"@mono@";
                       font-weight:800; font-size:10px; }
QTableCornerButton::section { background:@panel2@; border:none; }

QListWidget { background:transparent; border:1px solid @line_soft@; outline:none; }
QPlainTextEdit { background:@input@; border:1px solid @line@; font-family:"@mono@"; font-size:12px;
                 selection-background-color:@accent@; selection-color:@onaccent@; }

QScrollArea { background:transparent; border:none; }
QScrollArea > QWidget > QWidget { background:transparent; }
QScrollBar:vertical { background:transparent; width:11px; margin:0; }
QScrollBar::handle:vertical { background:@line@; min-height:30px; border-radius:2px; margin:2px; }
QScrollBar::handle:vertical:hover { background:@accent@; }
QScrollBar:horizontal { background:transparent; height:11px; margin:0; }
QScrollBar::handle:horizontal { background:@line@; min-width:30px; border-radius:2px; margin:2px; }
QScrollBar::handle:horizontal:hover { background:@accent@; }
QScrollBar::add-line, QScrollBar::sub-line { width:0; height:0; }
QScrollBar::add-page, QScrollBar::sub-page { background:transparent; }
"""


def build_qss() -> str:
    p = dict(P(), ui=CUR["ui"], mono=CUR["mono"], tick=make_tick(P()["onaccent"]))
    out = QSS
    for k, v in p.items():
        out = out.replace(f"@{k}@", v)
    return out


# ─────────────────────────────── widgets décoratifs ───────────────────────────────
class BlueprintBackground(QWidget):
    """Fond de plan : quadrillage fin + quadrillage principal + repères de coin."""

    def paintEvent(self, e):
        p, qp = P(), QPainter(self)
        w, h = self.width(), self.height()
        qp.fillRect(self.rect(), QColor(p["bg"]))
        qp.setPen(QPen(QColor(p["grid"]), 1))
        for x in range(0, w, 24):
            qp.drawLine(x, 0, x, h)
        for y in range(0, h, 24):
            qp.drawLine(0, y, w, y)
        qp.setPen(QPen(QColor(p["grid_major"]), 1))
        for x in range(0, w, 120):
            qp.drawLine(x, 0, x, h)
        for y in range(0, h, 120):
            qp.drawLine(0, y, w, y)
        qp.setPen(QPen(QColor(p["amber"]), 1.4))
        for cx, cy, sx, sy in ((6, 6, 1, 1), (w - 6, 6, -1, 1), (6, h - 6, 1, -1), (w - 6, h - 6, -1, -1)):
            qp.drawLine(cx, cy, cx + 14 * sx, cy)
            qp.drawLine(cx, cy, cx, cy + 14 * sy)


class Panel(QFrame):
    """Cadre de plan avec repères d'angle cyan."""

    def __init__(self, name="panel"):
        super().__init__()
        self.setObjectName(name)

    def paintEvent(self, e):
        super().paintEvent(e)
        qp = QPainter(self)
        qp.setPen(QPen(QColor(P()["accent"]), 2))
        w, h, L = self.width() - 1, self.height() - 1, 12
        for cx, cy, sx, sy in ((0, 0, 1, 1), (w, 0, -1, 1), (0, h, 1, -1), (w, h, -1, -1)):
            qp.drawLine(cx, cy, cx + L * sx, cy)
            qp.drawLine(cx, cy, cx, cy + L * sy)


class FlangeLogo(QWidget):
    """Bride vue de face : alésage, entraxe des boulons, axes en trait mixte."""

    def __init__(self, size=58):
        super().__init__()
        self.setFixedSize(size, size)

    def paintEvent(self, e):
        p, qp = P(), QPainter(self)
        qp.setRenderHint(QPainter.RenderHint.Antialiasing)
        c = QPointF(self.width() / 2, self.height() / 2)
        R = min(self.width(), self.height()) / 2 - 6
        qp.setPen(QPen(QColor(p["accent"]), 1.8))
        qp.drawEllipse(c, R, R)
        qp.drawEllipse(c, R * 0.36, R * 0.36)
        qp.setPen(QPen(QColor(p["accent"]), 1, Qt.PenStyle.DashLine))
        qp.drawEllipse(c, R * 0.74, R * 0.74)
        qp.setPen(QPen(QColor(p["accent"]), 1.4))
        for i in range(6):
            a = math.radians(60 * i + 30)
            qp.drawEllipse(QPointF(c.x() + R * 0.74 * math.cos(a), c.y() + R * 0.74 * math.sin(a)),
                           R * 0.1, R * 0.1)
        qp.setPen(QPen(QColor(p["amber"]), 1, Qt.PenStyle.DashDotLine))
        qp.drawLine(QPointF(2, c.y()), QPointF(self.width() - 2, c.y()))
        qp.drawLine(QPointF(c.x(), 2), QPointF(c.x(), self.height() - 2))


class SectionTitle(QWidget):
    """Titre de section + trait de cote qui court jusqu'au bord."""

    def __init__(self, text: str, right: str = ""):
        super().__init__()
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(10)
        t = QLabel("▌" + text)
        t.setObjectName("sect")
        f = t.font()
        f.setLetterSpacing(QFont.SpacingType.AbsoluteSpacing, 1.6)
        t.setFont(f)
        rule = QFrame()
        rule.setObjectName("rule")
        self.right = QLabel(right)
        self.right.setObjectName("sectr")
        lay.addWidget(t)
        lay.addWidget(rule, 1)
        lay.addWidget(self.right)


def caption(text: str) -> QLabel:
    l = QLabel(text)
    l.setObjectName("cap")
    f = l.font()
    f.setLetterSpacing(QFont.SpacingType.AbsoluteSpacing, 1.2)
    l.setFont(f)
    return l


def button(text, kind=None, slot=None, small=False, width=None) -> QPushButton:
    b = QPushButton(text)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    if kind:
        b.setProperty("kind", kind)
    if small:
        b.setProperty("small", True)
    if width:
        b.setFixedWidth(width)
    if slot:
        b.clicked.connect(lambda _=False: slot())
    return b


def entry(text="", ph="", width=None, mono=False, compact=False, center=False) -> QLineEdit:
    e = QLineEdit(text)
    e.setPlaceholderText(ph)
    e.setProperty("mono", mono)
    e.setProperty("compact", compact)
    if width:
        e.setFixedWidth(width)
    if center:
        e.setAlignment(Qt.AlignmentFlag.AlignCenter)
    return e


class FuncSwitch(QWidget):
    """Sélecteur segmenté BV | GL | CB."""
    changed = pyqtSignal(str)

    def __init__(self, value="BV"):
        super().__init__()
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(2)
        self.grp = QButtonGroup(self)
        self.grp.setExclusive(True)
        self.btns = {}
        for f in FUNCS:
            b = QPushButton(f)
            b.setProperty("seg", True)
            b.setCheckable(True)
            b.setFixedSize(38, 28)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, f=f: self.changed.emit(f))
            self.grp.addButton(b)
            self.btns[f] = b
            lay.addWidget(b)
        self.set_value(value)

    def set_value(self, v):
        if v in self.btns:
            self.btns[v].setChecked(True)

    def value(self) -> str:
        return next((f for f, b in self.btns.items() if b.isChecked()), FUNCS[0])


def repolish(w: QWidget):
    w.style().unpolish(w)
    w.style().polish(w)
    w.update()


class SupportDelegate(QStyledItemDelegate):
    """Ligne de la liste des supports : nom, pastille « + » (nouveau) et compteur d'attaches."""

    def sizeHint(self, option, index):
        return QSize(option.rect.width(), 40)

    def paint(self, painter, option, index):
        p = P()
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        r = option.rect
        sel = bool(option.state & QStyle.StateFlag.State_Selected)
        hov = bool(option.state & QStyle.StateFlag.State_MouseOver)
        if sel:
            painter.fillRect(r, QColor(p["sel"]))
            painter.fillRect(QRect(r.left(), r.top(), 3, r.height()), QColor(p["accent"]))
        elif hov:
            painter.fillRect(r, QColor(p["hover"]))
        painter.setPen(QPen(QColor(p["line_soft"]), 1))
        painter.drawLine(r.left(), r.bottom(), r.right(), r.bottom())
        n, new = index.data(ROLE_N), index.data(ROLE_NEW)
        f = QFont(CUR["mono"])
        f.setPixelSize(13)
        f.setBold(True)
        painter.setFont(f)
        painter.setPen(QColor(p["text"]))
        tr = QRect(r.left() + 14, r.top(), r.width() - 14 - 66 - (22 if new else 0), r.height())
        painter.drawText(tr, Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
                         painter.fontMetrics().elidedText(index.data(Qt.ItemDataRole.DisplayRole),
                                                          Qt.TextElideMode.ElideRight, tr.width()))
        pill = QRectF(r.right() - 52, r.center().y() - 11, 42, 22)
        painter.setPen(QPen(QColor(p["line"]), 1))
        painter.setBrush(QColor(p["input"]))
        painter.drawRoundedRect(pill, 2, 2)
        painter.setPen(QColor(p["amber"]))
        f.setPixelSize(12)
        painter.setFont(f)
        painter.drawText(pill, Qt.AlignmentFlag.AlignCenter, str(n if n is not None else 0))
        if new:
            painter.setPen(QColor(p["ok"]))
            painter.drawText(QRectF(r.right() - 76, r.top(), 20, r.height()), Qt.AlignmentFlag.AlignCenter, "+")
        painter.restore()


class LiveTrace(QWidget):
    """Traceur en direct façon « salle de marchés », piloté par un modèle mécanique :
    un système masse-ressort-amortisseur (la tuyauterie) frappé par des chocs aléatoires
    (coups de bélier) + une pulsation lente et une dérive. Clic : pause / reprise."""
    N = 300          # échantillons visibles
    FPS = 30

    def __init__(self):
        super().__init__()
        self.setFixedHeight(200)
        self.setMinimumWidth(220)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setToolTip("Clic : pause / reprise")
        self.t = 0.0
        self.frames = 0
        self.x = self.v = self.drift = 0.0
        self.w0 = 2 * math.pi * 0.9                  # pulsation propre
        self.zeta = 0.10                              # amortissement
        self.next_hit = 1.0
        self.flash = 0.0
        self.event_txt = ""
        self.data, self.ma, self.vol = deque(maxlen=self.N), deque(maxlen=self.N), deque(maxlen=self.N)
        self.lo, self.hi = 8.0, 16.0
        for _ in range(self.N + 40):
            self._advance()
        self.timer = QTimer(self)
        self.timer.setInterval(1000 // self.FPS)
        self.timer.timeout.connect(self._tick)
        self.running = True

    # ── simulation
    def _advance(self):
        dt = 1.0 / self.FPS
        self.t += dt
        self.frames += 1
        if self.t >= self.next_hit:                   # choc : vitesse brusquement imposée
            imp = random.choice((-1, 1)) * random.uniform(9, 24)
            self.v += imp
            self.next_hit = self.t + random.uniform(1.6, 4.2)
            self.flash = 1.0
            self.event_txt = f"CHOC {'+' if imp > 0 else '−'}{abs(imp):.0f}"
        for _ in range(3):                            # intégration semi-implicite (3 sous-pas)
            h = dt / 3
            self.v += (-self.w0 ** 2 * self.x - 2 * self.zeta * self.w0 * self.v) * h
            self.x += self.v * h
        self.drift += random.gauss(0, 0.012) - 0.01 * self.drift
        val = (12.0 + self.drift + 0.9 * math.sin(0.35 * self.t) + 0.3 * math.sin(1.9 * self.t)
               + random.gauss(0, 0.025) + 0.55 * self.x)
        self.data.append(val)
        last = list(self.data)[-20:]
        self.ma.append(sum(last) / len(last))
        self.vol.append(abs(self.v))
        lo, hi = min(self.data) - 0.5, max(self.data) + 0.5
        self.lo += (lo - self.lo) * 0.08
        self.hi += (hi - self.hi) * 0.08
        self.flash *= 0.93

    def _tick(self):
        self._advance()
        self.update()

    def showEvent(self, e):
        super().showEvent(e)
        if self.running:
            self.timer.start()

    def hideEvent(self, e):
        super().hideEvent(e)
        self.timer.stop()

    def mousePressEvent(self, e):
        self.running = not self.running
        self.timer.start() if self.running else self.timer.stop()
        self.update()

    # ── dessin
    @staticmethod
    def _gear(qp, cx, cy, r, ang, teeth, color):
        step, pts = 2 * math.pi / teeth, []
        for i in range(teeth):
            a = ang + i * step
            for da, rad in ((0, r * 0.76), (0.14, r), (0.36, r), (0.5, r * 0.76)):
                pts.append(QPointF(cx + rad * math.cos(a + da * step), cy + rad * math.sin(a + da * step)))
        qp.setPen(QPen(color, 1.2))
        qp.setBrush(Qt.BrushStyle.NoBrush)
        qp.drawPolygon(QPolygonF(pts))
        qp.drawEllipse(QPointF(cx, cy), r * 0.28, r * 0.28)

    def paintEvent(self, e):
        p, qp = P(), QPainter(self)
        qp.setRenderHint(QPainter.RenderHint.Antialiasing)
        W, H = self.width(), self.height()
        C = lambda k, a=255: (lambda c: (c.setAlpha(a), c)[1])(QColor(p[k]))
        mono = CUR["mono"]

        def font(px, bold=False):
            f = QFont(mono)
            f.setPixelSize(px)
            f.setBold(bold)
            return f
        qp.fillRect(self.rect(), C("input"))
        if self.flash > 0.02:
            qp.fillRect(self.rect(), C("accent", int(46 * self.flash)))
        qp.setPen(QPen(C("line"), 1))
        qp.drawRect(0, 0, W - 1, H - 1)

        # ── bandeau : engrenages + titre + REC
        ang = self.t * 1.3
        self._gear(qp, 17, 12, 9, ang, 10, C("amber"))
        self._gear(qp, 32, 8, 6, -ang * 10 / 7 + math.pi / 7, 7, C("accent"))
        qp.setFont(font(9, True))
        qp.setPen(C("amber"))
        qp.drawText(QPointF(48, 15), "TRACEUR  P-101  ·  PRESSION")
        blink = (self.t % 1.0) < 0.55 and self.running
        qp.setPen(C("err") if blink else C("muted"))
        qp.drawText(QRectF(0, 3, W - 8, 16), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter,
                    "● REC" if self.running else "❚❚ PAUSE")

        # ── cotation : valeur + variation
        vals = list(self.data)
        last, ref = vals[-1], vals[-60]
        pct = (last - ref) / ref * 100
        up = pct >= 0
        qp.setFont(font(22, True))
        qp.setPen(C("text"))
        qp.drawText(QPointF(10, 46), f"{last:5.2f}")
        qp.setFont(font(10))
        qp.setPen(C("muted"))
        qp.drawText(QPointF(86, 46), "bar")
        qp.setFont(font(11, True))
        qp.setPen(C("ok") if up else C("err"))
        qp.drawText(QRectF(0, 30, W - 10, 20), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter,
                    f"{'▲' if up else '▼'} {abs(pct):.2f} %")

        # ── zone de tracé
        axis_w = 44
        ch = QRectF(8, 58, W - 8 - axis_w, H - 58 - 28)
        span = max(self.hi - self.lo, 1.0)
        n = len(vals)
        X = lambda i: ch.left() + i / (n - 1) * ch.width()
        Y = lambda v: ch.bottom() - (v - self.lo) / span * ch.height()
        qp.setClipRect(ch)
        qp.setPen(QPen(C("line_soft"), 1))
        for i in range(1, 4):                                         # grille horizontale
            y = ch.bottom() - i / 4 * ch.height()
            qp.drawLine(QPointF(ch.left(), y), QPointF(ch.right(), y))
        gx = ch.width() * self.FPS / self.N                           # px/s : la grille défile avec la courbe
        off = (self.t * gx) % 40
        x = ch.right() - off
        while x > ch.left():
            qp.drawLine(QPointF(x, ch.top()), QPointF(x, ch.bottom()))
            x -= 40
        path = QPainterPath(QPointF(X(0), Y(vals[0])))
        for i in range(1, n):
            path.lineTo(X(i), Y(vals[i]))
        area = QPainterPath(path)
        area.lineTo(ch.right(), ch.bottom())
        area.lineTo(ch.left(), ch.bottom())
        area.closeSubpath()
        g = QLinearGradient(0, ch.top(), 0, ch.bottom())
        g.setColorAt(0, C("accent", 120))
        g.setColorAt(1, C("accent", 0))
        qp.fillPath(area, g)
        qp.setBrush(Qt.BrushStyle.NoBrush)
        mp = QPainterPath(QPointF(X(0), Y(self.ma[0])))                # moyenne mobile
        for i in range(1, n):
            mp.lineTo(X(i), Y(self.ma[i]))
        pen = QPen(C("amber", 210), 1.1, Qt.PenStyle.DashLine)
        qp.setPen(pen)
        qp.drawPath(mp)
        for w, a in ((8, 26), (4.5, 55)):                              # lueur
            pen = QPen(C("accent", a), w)
            pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
            pen.setCapStyle(Qt.PenCapStyle.RoundCap)
            qp.setPen(pen)
            qp.drawPath(path)
        pen = QPen(C("accent_hi"), 1.8)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        qp.setPen(pen)
        qp.drawPath(path)
        qp.setClipping(False)

        # ── barres d'énergie (vitesse de vibration) sous la courbe
        qp.setPen(Qt.PenStyle.NoPen)
        for i in range(0, n, 3):
            hbar = min(1.0, self.vol[i] / 22.0) * 18
            qp.fillRect(QRectF(X(i) - 1, H - 6 - hbar, 2, max(hbar, 1)), C("amber", 150))

        # ── échelle, réticule, étiquette de prix
        qp.setFont(font(9))
        qp.setPen(C("muted"))
        for i in range(0, 5):
            y = ch.bottom() - i / 4 * ch.height()
            qp.drawText(QPointF(ch.right() + 5, y + 3), f"{self.lo + i / 4 * span:.1f}")
        yl = Y(last)
        qp.setPen(QPen(C("muted", 110), 1, Qt.PenStyle.DotLine))
        qp.drawLine(QPointF(ch.left(), yl), QPointF(ch.right(), yl))
        tag = QRectF(ch.right() + 2, yl - 8, axis_w - 4, 16)
        qp.setPen(Qt.PenStyle.NoPen)
        qp.setBrush(C("ok") if up else C("err"))
        qp.drawRect(tag)
        qp.setFont(font(10, True))
        qp.setPen(C("onaccent"))
        qp.drawText(tag, Qt.AlignmentFlag.AlignCenter, f"{last:.2f}")
        ph = (self.t * 1.6) % 1.0                                      # onde qui pulse sur la dernière mesure
        qp.setBrush(Qt.BrushStyle.NoBrush)
        qp.setPen(QPen(C("accent_hi", int(190 * (1 - ph))), 1.4))
        qp.drawEllipse(QPointF(ch.right(), yl), 3 + 11 * ph, 3 + 11 * ph)
        qp.setPen(Qt.PenStyle.NoPen)
        qp.setBrush(C("text"))
        qp.drawEllipse(QPointF(ch.right(), yl), 3.2, 3.2)

        if self.flash > 0.15:                                          # alerte choc
            qp.setFont(font(10, True))
            qp.setPen(C("amber", int(255 * min(1.0, self.flash * 1.4))))
            qp.drawText(QPointF(ch.left() + 6, ch.top() + 13), "⚡ " + self.event_txt)

        # ── repères d'angle
        qp.setPen(QPen(C("accent"), 2))
        for cx, cy, sx, sy in ((0, 0, 1, 1), (W - 1, 0, -1, 1), (0, H - 1, 1, -1), (W - 1, H - 1, -1, -1)):
            qp.drawLine(cx, cy, cx + 9 * sx, cy)
            qp.drawLine(cx, cy, cx, cy + 9 * sy)


# ─────────────────────────────── ligne de l'onglet « Association » ───────────────────────────────
class AssocRow(QFrame):
    W_ATT, W_DN, W_FUNC, W_XYZ, W_COM, W_BADGE, W_PLUS = 60, 70, 120, 76, 150, 92, 32

    def __init__(self, win, line: Line, link: Optional[Link], first: bool):
        super().__init__()
        self.setObjectName("row")
        self.win, self.line, self.link = win, line, link
        checked = link is not None and link.status != ST_DEL
        lay = QHBoxLayout(self)
        lay.setContentsMargins(10, 5, 10, 5)
        lay.setSpacing(6)
        self.chk = QCheckBox(line.name if first else "     ↳  " + line.name)
        self.chk.setChecked(checked)
        self.chk.setCursor(Qt.CursorShape.PointingHandCursor)
        self.chk.setMinimumWidth(140)
        lay.addWidget(self.chk, 1)
        self.att = entry(str(link.n) if link and link.n else "", "N°", self.W_ATT, True, True, True)
        self.dn = entry(link.dn if link else "", "", self.W_DN, True, True, True)
        self.func = FuncSwitch(link.func if link else win.last_func)
        self.func.setFixedWidth(self.W_FUNC)
        self.xyz = [entry(v, a, self.W_XYZ, True, True, True)
                    for v, a in zip((link.x, link.y, link.z) if link else ("", "", ""), "XYZ")]
        self.com = entry(link.comment if link else "", "", self.W_COM, False, True)
        self.badge = QLabel("")
        self.badge.setFixedWidth(self.W_BADGE)
        self.badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.plus = QPushButton("+")
        self.plus.setProperty("plus", True)
        self.plus.setFixedSize(self.W_PLUS, 28)
        self.plus.setCursor(Qt.CursorShape.PointingHandCursor)
        self.plus.setToolTip("Reprendre cette ligne sur le support avec une nouvelle attache")
        for w in (self.att, self.dn, self.func, *self.xyz, self.com, self.badge, self.plus):
            lay.addWidget(w)
        self.chk.clicked.connect(lambda _=False: win.toggle_link(self))
        for e in (self.att, self.dn, *self.xyz, self.com):
            e.textEdited.connect(lambda _t, s=self: win.edit_link(s))
        self.att.editingFinished.connect(lambda: win.reset_att(self))
        self.func.changed.connect(lambda f: win.set_func(self, f))
        self.plus.clicked.connect(lambda _=False: win.add_assoc(self))
        self.sync()

    def sync(self):
        on = self.chk.isChecked()
        for w in (self.att, self.dn, self.func, *self.xyz, self.com):
            w.setEnabled(on)
        self.setProperty("on", on)
        repolish(self)

    def read(self):
        return (self.func.value(), self.dn.text().strip(), self.com.text().strip(),
                *(e.text().strip() for e in self.xyz))

    def paint_badge(self, has_prev: bool):
        k, p = self.link, P()
        txt, col = "", p["muted"]
        if k is not None and has_prev and k.status != ST_SAME:
            txt = {ST_NEW: "+ NOUVELLE", ST_MOD: "~ MODIFIÉE", ST_DEL: "− SUPPRIMÉE"}[k.status]
            col = {ST_NEW: p["ok"], ST_MOD: p["warn"], ST_DEL: p["err"]}[k.status]
        self.badge.setText(txt)
        self.badge.setStyleSheet(f"color:{col}; font-family:'{CUR['mono']}'; font-size:11px; font-weight:800;")


class AssocHeader(QFrame):
    def __init__(self):
        super().__init__()
        self.setObjectName("rowhead")
        lay = QHBoxLayout(self)
        lay.setContentsMargins(13, 7, 10, 7)
        lay.setSpacing(6)

        def col(text, w=None, align=Qt.AlignmentFlag.AlignCenter):
            l = QLabel(text)
            l.setObjectName("colh")
            l.setAlignment(align)
            if w:
                l.setFixedWidth(w)
            return l
        lay.addWidget(col("LIGNE DE TUYAUTERIE", None, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter), 1)
        for t, w in (("ATTACHE", AssocRow.W_ATT), ("DN", AssocRow.W_DN), ("FONCTION", AssocRow.W_FUNC)):
            lay.addWidget(col(t, w))
        for a in "XYZ":
            lay.addWidget(col(a + "  (EXCEL)", AssocRow.W_XYZ))
        lay.addWidget(col("COMMENTAIRE", AssocRow.W_COM))
        lay.addWidget(col("", AssocRow.W_BADGE))
        lay.addWidget(col("", AssocRow.W_PLUS))


# ─────────────────────────────── fenêtre principale ───────────────────────────────
class MainWindow(QMainWindow):
    def __init__(self, path: Optional[str] = None):
        super().__init__()
        self.setWindowTitle("A lire")
        self.resize(1560, 900)
        self.setMinimumSize(1440, 760)
        self.doc = Doc()
        self.path: Optional[str] = None
        self.dirty = False
        self.cur: Optional[int] = None
        self.rows: List[AssocRow] = []
        self.last_func = "BV"
        self._ready = False
        self._filter_timer = QTimer(self)
        self._filter_timer.setSingleShot(True)
        self._filter_timer.timeout.connect(lambda: self.refresh_assoc(keep=False))
        self._build()
        self.apply_theme("blueprint")
        self._load_header()
        self._ready = True
        self.refresh_all()
        self._update_title()
        for seq, fn in (("Ctrl+S", self.save), ("Ctrl+O", self.open_file), ("Ctrl+N", self.new_doc)):
            QShortcut(QKeySequence(seq), self, activated=fn)
        if path and os.path.isfile(path):
            self._open_path(path)

    # ───────────────────────────── construction ─────────────────────────────
    def _build(self):
        self.bg = BlueprintBackground()
        self.setCentralWidget(self.bg)
        root = QVBoxLayout(self.bg)
        root.setContentsMargins(22, 18, 22, 14)
        root.setSpacing(12)

        # ── bandeau : logo, titre, boutons
        top = QHBoxLayout()
        top.setSpacing(14)
        self.logo = FlangeLogo()
        top.addWidget(self.logo)
        tt = QVBoxLayout()
        tt.setSpacing(0)
        title = QLabel("A LIRE")
        title.setObjectName("title")
        f = title.font()
        f.setLetterSpacing(QFont.SpacingType.AbsoluteSpacing, 3)
        title.setFont(f)
        sub = QLabel("SUPPORTS  ·  LIGNES DE TUYAUTERIE  ·  CALCULS DE FLEXIBILITÉ")
        sub.setObjectName("subtitle")
        tt.addStretch(1)
        tt.addWidget(title)
        tt.addWidget(sub)
        tt.addStretch(1)
        top.addLayout(tt)
        top.addStretch(1)
        for text, kind, slot in (("NOUVEAU", None, self.new_doc), ("OUVRIR…", None, self.open_file),
                                 ("⟲  IMPORTER LE PRÉCÉDENT…", "amber", self.import_previous),
                                 ("APERÇU", None, self.preview), ("ENREGISTRER", "primary", self.save),
                                 ("ENREGISTRER SOUS…", None, self.save_as)):
            top.addWidget(button(text, kind, slot))
        self.theme_btn = button("THÈME : BLUEPRINT", None, self.toggle_theme, small=True)
        top.addWidget(self.theme_btn)
        root.addLayout(top)

        # ── cartouche (title block)
        cart = Panel("cartouche")
        cl = QHBoxLayout(cart)
        cl.setContentsMargins(0, 0, 0, 0)
        cl.setSpacing(0)
        self.env_e, self.calc_e = QLineEdit(), QLineEdit()
        self.rev_e, self.date_e, self.com_e = QLineEdit(), QLineEdit(), QLineEdit()
        self.file_lbl = QLabel("")
        self.file_lbl.setObjectName("filebadge")
        specs = ((" ENVELOPPE", self.env_e, 3, None), (" CALCULATEUR", self.calc_e, 2, None),
                 (" RÉVISION", self.rev_e, 0, 90), (" DATE DU DOCUMENT", self.date_e, 0, 150),
                 (" COMMENTAIRE GÉNÉRAL", self.com_e, 5, None), (" FICHIER", self.file_lbl, 0, 230))
        for i, (cap, w, stretch, fixed) in enumerate(specs):
            cell = QFrame()
            cell.setObjectName("cell")
            cell.setProperty("last", i == len(specs) - 1)
            v = QVBoxLayout(cell)
            v.setContentsMargins(14, 8, 14, 8)
            v.setSpacing(2)
            v.addWidget(caption(cap.strip()))
            v.addWidget(w)
            if fixed:
                cell.setFixedWidth(fixed)
            cl.addWidget(cell, stretch)
        for e in (self.env_e, self.calc_e, self.rev_e, self.date_e, self.com_e):
            e.textEdited.connect(lambda _t: self.mark_dirty())
        root.addWidget(cart)

        # ── corps
        body = QHBoxLayout()
        body.setSpacing(14)
        root.addLayout(body, 1)

        side = Panel()
        side.setFixedWidth(310)
        sl = QVBoxLayout(side)
        sl.setContentsMargins(16, 14, 16, 14)
        sl.setSpacing(10)
        self.sup_title = SectionTitle("SUPPORTS", "0")
        sl.addWidget(self.sup_title)
        add = QHBoxLayout()
        add.setSpacing(6)
        self.sup_e = entry("", "NOM DU SUPPORT…", mono=True)
        self.sup_e.returnPressed.connect(self.add_support)
        add.addWidget(self.sup_e, 1)
        pb = button("+", "primary", self.add_support)
        pb.setFixedSize(38, 34)
        pb.setProperty("plus", True)
        add.addWidget(pb)
        sl.addLayout(add)
        self.sup_list = QListWidget()
        self.sup_list.setItemDelegate(SupportDelegate(self.sup_list))
        self.sup_list.setMouseTracking(True)
        self.sup_list.currentRowChanged.connect(self.on_support_select)
        sl.addWidget(self.sup_list, 1)
        bl = QHBoxLayout()
        bl.setSpacing(6)
        bl.addWidget(button("RENOMMER", None, self.rename_support, small=True))
        bl.addWidget(button("DUPLIQUER", None, self.dup_support, small=True))
        bl.addWidget(button("SUPPR.", "danger", self.delete_support, small=True))
        sl.addLayout(bl)
        self.trace = LiveTrace()  # coin bas-gauche : traceur en direct
        sl.addWidget(self.trace)
        body.addWidget(side)

        main = Panel()
        ml = QVBoxLayout(main)
        ml.setContentsMargins(16, 10, 16, 14)
        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(True)
        self.tabs.tabBar().setDrawBase(False)
        self.tabs.addTab(self._lines_tab(), "01   LIGNES && FLEXIBILITÉ")
        self.tabs.addTab(self._assoc_tab(), "02   ASSOCIATION AU SUPPORT")
        self.tabs.currentChanged.connect(self.on_tab_change)
        ml.addWidget(self.tabs)
        body.addWidget(main, 1)

        # ── barre d'état
        sb = QFrame()
        sb.setObjectName("statusbar")
        sbl = QHBoxLayout(sb)
        sbl.setContentsMargins(14, 6, 14, 6)
        self.msg_lbl = QLabel("")
        self.msg_lbl.setObjectName("mono")
        self.stats_lbl = QLabel("")
        self.stats_lbl.setObjectName("mono")
        self.stats_lbl.setTextFormat(Qt.TextFormat.RichText)
        sbl.addWidget(self.msg_lbl, 1)
        sbl.addWidget(self.stats_lbl)
        root.addWidget(sb)

    def _lines_tab(self) -> QWidget:
        t = QWidget()
        v = QVBoxLayout(t)
        v.setContentsMargins(0, 14, 0, 0)
        v.setSpacing(12)
        v.addWidget(SectionTitle("LIGNES DE TUYAUTERIE & DATE DU CALCUL DE FLEXIBILITÉ"))
        self.tbl = QTableWidget(0, 5)
        self.tbl.setHorizontalHeaderLabels(["STATUT", "LIGNE", "DATE CALCUL FLEXIBILITÉ",
                                            "UTILISÉE PAR LES SUPPORTS", "COMMENTAIRE"])
        hh = self.tbl.horizontalHeader()
        hh.setStretchLastSection(True)
        hh.setHighlightSections(False)
        hh.setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        for i, w in enumerate((120, 250, 210, 280)):
            self.tbl.setColumnWidth(i, w)
        self.tbl.horizontalHeaderItem(2).setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        self.tbl.verticalHeader().setVisible(False)
        self.tbl.verticalHeader().setDefaultSectionSize(34)
        self.tbl.setShowGrid(False)
        self.tbl.setAlternatingRowColors(True)
        self.tbl.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.tbl.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.tbl.itemSelectionChanged.connect(self.on_line_select)
        sc = QShortcut(QKeySequence("Delete"), self.tbl, activated=self.delete_line)
        sc.setContext(Qt.ShortcutContext.WidgetShortcut)
        v.addWidget(self.tbl, 1)

        card = QFrame()
        card.setObjectName("card")
        g = QVBoxLayout(card)
        g.setContentsMargins(16, 12, 16, 14)
        g.setSpacing(10)
        fl = QHBoxLayout()
        fl.setSpacing(12)
        self.l_name = entry("", 'ex. 10"-ABC-001', mono=True)
        self.l_name.setFixedWidth(290)
        self.l_date = entry(today(), "JJ/MM/AAAA", 120, True)
        self.l_com = entry("", "")
        for cap, w in (("LIGNE", self.l_name),):
            c = QVBoxLayout()
            c.setSpacing(3)
            c.addWidget(caption(cap))
            c.addWidget(w)
            fl.addLayout(c)
        c = QVBoxLayout()
        c.setSpacing(3)
        c.addWidget(caption("DATE DU CALCUL DE FLEXIBILITÉ"))
        dr = QHBoxLayout()
        dr.setSpacing(6)
        dr.addWidget(self.l_date)
        dr.addWidget(button("AUJOURD'HUI", None, lambda: self.l_date.setText(today()), small=True))
        c.addLayout(dr)
        fl.addLayout(c)
        c = QVBoxLayout()
        c.setSpacing(3)
        c.addWidget(caption("COMMENTAIRE"))
        c.addWidget(self.l_com)
        fl.addLayout(c, 1)
        g.addLayout(fl)
        for e in (self.l_name, self.l_date):
            e.returnPressed.connect(self.add_line)
        bl = QHBoxLayout()
        bl.setSpacing(8)
        bl.addWidget(button("AJOUTER", "ok", self.add_line))
        bl.addWidget(button("METTRE À JOUR", "primary", self.update_line))
        bl.addWidget(button("SUPPRIMER", "danger", self.delete_line))
        bl.addWidget(button("RESTAURER", "amber", self.restore_line))
        bl.addStretch(1)
        bl.addWidget(button("AJOUT EN LOT…", None, self.batch_add))
        bl.addWidget(button("DATE SUR LA SÉLECTION…", None, self.set_date_selection))
        g.addLayout(bl)
        v.addWidget(card)
        return t

    def _assoc_tab(self) -> QWidget:
        t = QWidget()
        v = QVBoxLayout(t)
        v.setContentsMargins(0, 14, 0, 0)
        v.setSpacing(10)
        self.sup_name = QLabel("AUCUN SUPPORT SÉLECTIONNÉ")
        self.sup_name.setObjectName("h2")
        v.addWidget(self.sup_name)
        ctl = QHBoxLayout()
        ctl.setSpacing(10)
        self.note_e = entry("", "Note sur le support (facultatif)…")
        self.note_e.setFixedWidth(300)
        self.note_e.textEdited.connect(self.on_note_change)
        self.filter_e = entry("", "Filtrer les lignes…", mono=True)
        self.filter_e.setClearButtonEnabled(True)
        self.filter_e.textChanged.connect(lambda _t: self._filter_timer.start(200))
        self.only_chk = QCheckBox("Cochées seulement")
        self.only_chk.clicked.connect(lambda _=False: self.refresh_assoc(keep=False))
        ctl.addWidget(self.note_e)
        ctl.addWidget(self.filter_e, 1)
        ctl.addWidget(self.only_chk)
        ctl.addWidget(button("TOUT COCHER", None, lambda: self.set_visible(True), small=True))
        ctl.addWidget(button("TOUT DÉCOCHER", None, lambda: self.set_visible(False), small=True))
        v.addLayout(ctl)
        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        v.addWidget(self.scroll, 1)
        self.assoc_count = QLabel("")
        self.assoc_count.setObjectName("sectr")
        v.addWidget(self.assoc_count)
        return t

    # ───────────────────────────── thème / utilitaires ─────────────────────────────
    def apply_theme(self, name: str):
        CUR["name"] = name
        CUR["ui"] = pick_font(["Bahnschrift", "Segoe UI", "Inter", "Roboto", "DejaVu Sans"], "Sans Serif")
        CUR["mono"] = pick_font(["Cascadia Mono", "Consolas", "JetBrains Mono", "DejaVu Sans Mono",
                                 "Menlo", "Courier New"], "Monospace")
        QApplication.instance().setStyleSheet(build_qss())
        self.theme_btn.setText("THÈME : " + name.upper())
        self.bg.update()
        self.logo.update()
        if self._ready:
            self.msg(*getattr(self, "_last_msg", ("", "info")))
            self._update_title()
            self.refresh_all()

    def toggle_theme(self):
        self.apply_theme("papier" if CUR["name"] == "blueprint" else "blueprint")

    def msg(self, text: str, kind: str = "info"):
        p = P()
        col = {"info": p["muted"], "ok": p["ok"], "err": p["err"], "warn": p["warn"]}[kind]
        self._last_msg = (text, kind)
        self.msg_lbl.setText(text)
        self.msg_lbl.setStyleSheet(f"color:{col};")

    def mark_dirty(self):
        self.dirty = True
        self._update_title()

    def _update_title(self):
        name = os.path.basename(self.path) if self.path else "(non enregistré)"
        self.setWindowTitle(f"{'● ' if self.dirty else ''}A lire — {name}")
        col = P()["amber"] if self.dirty else P()["ok"]
        self.file_lbl.setText(f"{'● ' if self.dirty else ''}{name}")
        self.file_lbl.setStyleSheet(f"color:{col};")

    def sync_header(self):
        d = self.doc
        d.envelope, d.calculator = self.env_e.text().strip(), self.calc_e.text().strip()
        d.revision, d.date, d.comment = self.rev_e.text().strip(), self.date_e.text().strip(), self.com_e.text().strip()

    def _load_header(self):
        d = self.doc
        for e, val in ((self.env_e, d.envelope), (self.calc_e, d.calculator), (self.rev_e, d.revision),
                       (self.date_e, d.date), (self.com_e, d.comment)):
            e.setText(val)

    def cur_support(self) -> Optional[Support]:
        if self.cur is not None and 0 <= self.cur < len(self.doc.supports):
            return self.doc.supports[self.cur]
        return None

    def ask_yes_no(self, title: str, text: str) -> bool:
        m = QMessageBox(self)
        m.setWindowTitle(title)
        m.setText(text)
        m.setIcon(QMessageBox.Icon.Question)
        yes = m.addButton("Oui", QMessageBox.ButtonRole.YesRole)
        m.addButton("Non", QMessageBox.ButtonRole.NoRole)
        m.exec()
        return m.clickedButton() is yes

    def ask_text(self, title: str, label: str, text: str = "") -> Optional[str]:
        d = QInputDialog(self)
        d.setWindowTitle(title)
        d.setLabelText(label)
        d.setTextValue(text)
        d.setOkButtonText("Valider")
        d.setCancelButtonText("Annuler")
        d.setMinimumWidth(440)
        if d.exec() == QDialog.DialogCode.Accepted and d.textValue().strip():
            return d.textValue().strip()
        return None

    def confirm_discard(self) -> bool:
        return (not self.dirty) or self.ask_yes_no(
            "Modifications non enregistrées", "Des modifications n'ont pas été enregistrées.\nContinuer sans enregistrer ?")

    def disp(self, st: str) -> str:
        """Statut affiché : couleurs uniquement si une révision précédente existe."""
        return st if self.doc.has_prev() else ST_SAME

    def refresh_all(self):
        self.refresh_supports()
        self.refresh_lines()

    def on_tab_change(self, i: int):
        if not self._ready:
            return
        self.refresh_lines() if i == 0 else self.refresh_assoc(keep=False)

    # ───────────────────────────── supports ─────────────────────────────
    def refresh_supports(self, select: Optional[int] = None):
        self.sup_list.blockSignals(True)
        self.sup_list.clear()
        for s in self.doc.supports:
            it = QListWidgetItem(s.name)
            it.setData(ROLE_N, s.n_active())
            it.setData(ROLE_NEW, bool(self.doc.has_prev() and s.is_new))
            self.sup_list.addItem(it)
        if select is None:
            select = self.cur if self.cur is not None else 0
        if self.doc.supports:
            select = max(0, min(select, len(self.doc.supports) - 1))
            self.sup_list.setCurrentRow(select)
            self.cur = select
        else:
            self.cur = None
        self.sup_list.blockSignals(False)
        self.sup_title.right.setText(f"{len(self.doc.supports)}")
        self.load_support()

    def on_support_select(self, row: int):
        if row >= 0 and row != self.cur:
            self.cur = row
            self.load_support()

    def load_support(self):
        s = self.cur_support()
        self.note_e.setText(s.note if s else "")
        self.sup_name.setText(s.name.upper() if s else "AUCUN SUPPORT SÉLECTIONNÉ")
        self.refresh_assoc(keep=False)

    def on_note_change(self, text: str):
        s = self.cur_support()
        if s:
            s.note = text
            self.mark_dirty()

    def add_support(self):
        name = self.sup_e.text().strip()
        if not name:
            return self.msg("Saisis un nom de support.", "warn")
        if any(s.name.lower() == name.lower() for s in self.doc.supports):
            return self.msg(f"Le support « {name} » existe déjà.", "err")
        self.doc.supports.append(Support(name, is_new=name not in self.doc.baseline))
        self.sup_e.clear()
        self.mark_dirty()
        self.refresh_supports(len(self.doc.supports) - 1)
        self.tabs.setCurrentIndex(1)
        self.msg(f"Support « {name} » ajouté : coche ses lignes.", "ok")

    def rename_support(self):
        s = self.cur_support()
        if not s:
            return
        new = self.ask_text("Renommer", f"Nouveau nom pour « {s.name} » :", s.name)
        if not new:
            return
        if any(o is not s and o.name.lower() == new.lower() for o in self.doc.supports):
            return self.msg("Ce nom existe déjà.", "err")
        s.name = new
        s.is_new = new not in self.doc.baseline
        self.mark_dirty()
        self.refresh_supports()

    def dup_support(self):
        s = self.cur_support()
        if not s:
            return
        new = self.ask_text("Dupliquer", f"Nom du support dupliqué à partir de « {s.name} » :")
        if not new:
            return
        if any(o.name.lower() == new.lower() for o in self.doc.supports):
            return self.msg("Ce nom existe déjà.", "err")
        ns = Support(new, s.note, is_new=new not in self.doc.baseline,
                     links=[Link(k.line, k.func, k.dn, k.comment, ST_NEW, None, k.x, k.y, k.z, k.n)
                            for k in s.links if k.active()])
        self.doc.supports.append(ns)
        self.mark_dirty()
        self.refresh_supports(len(self.doc.supports) - 1)
        self.msg(f"Support « {new} » créé ({len(ns.links)} attache(s) copiée(s)).", "ok")

    def delete_support(self):
        s = self.cur_support()
        if not s or not self.ask_yes_no("Supprimer le support", f"Supprimer le support « {s.name} » ?"):
            return
        del self.doc.supports[self.cur]
        self.mark_dirty()
        self.refresh_supports(self.cur)
        self.msg(f"Support « {s.name} » supprimé.", "warn")

    # ───────────────────────────── onglet lignes ─────────────────────────────
    def selected_rows(self) -> List[int]:
        return sorted({i.row() for i in self.tbl.selectionModel().selectedRows()})

    def selected_lines(self) -> List[Line]:
        return [self.doc.lines[i] for i in self.selected_rows() if i < len(self.doc.lines)]

    def refresh_lines(self, select: Optional[List[int]] = None):
        before = select if select is not None else self.selected_rows()
        p, has_prev = P(), self.doc.has_prev()
        colors = {ST_NEW: p["ok"], ST_MOD: p["warn"], ST_DEL: p["err"], ST_SAME: p["text"]}
        self.tbl.blockSignals(True)
        self.tbl.setRowCount(len(self.doc.lines))
        for i, l in enumerate(self.doc.lines):
            d = self.disp(l.status)
            vals = (ST_ICON[d].upper() if has_prev and d != ST_SAME else "", l.name, l.date or "— ?",
                    ", ".join(self.doc.supports_of(l)), l.comment)
            for c, val in enumerate(vals):
                it = QTableWidgetItem(val)
                it.setForeground(QColor(colors[d] if c < 2 or d == ST_DEL else p["text"]))
                if c == 0:
                    f = QFont(CUR["mono"])
                    f.setBold(True)
                    f.setPixelSize(11)
                    it.setFont(f)
                elif c in (1, 2):
                    it.setFont(QFont(CUR["mono"]))
                if d == ST_DEL:
                    f = it.font()
                    f.setStrikeOut(True)
                    it.setFont(f)
                if c == 2:
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                    if not l.date:
                        it.setForeground(QColor(p["warn"]))
                self.tbl.setItem(i, c, it)
        self.tbl.clearSelection()
        for i in before:
            if 0 <= i < len(self.doc.lines):
                self.tbl.selectRow(i)
        self.tbl.blockSignals(False)
        if before and 0 <= before[-1] < len(self.doc.lines):
            self.tbl.scrollToItem(self.tbl.item(before[-1], 1))
        self.update_stats()

    def on_line_select(self):
        sel = self.selected_lines()
        if len(sel) == 1:
            l = sel[0]
            self.l_name.setText(l.name)
            self.l_date.setText(l.date)
            self.l_com.setText(l.comment)

    def read_line_form(self):
        name = self.l_name.text().strip()
        if not name:
            raise ValueError("Le nom de la ligne est vide.")
        return name, norm_date(self.l_date.text()), self.l_com.text().strip()

    def add_line(self):
        try:
            name, date, com = self.read_line_form()
        except ValueError as e:
            return self.msg(str(e), "err")
        if self.doc.find_line(name):
            return self.msg(f"La ligne « {name} » existe déjà.", "err")
        self.doc.lines.append(Line(name, date, com))
        self.mark_dirty()
        self.l_name.clear()
        self.l_com.clear()
        self.refresh_lines([len(self.doc.lines) - 1])
        self.l_name.setFocus()
        self.msg(f"Ligne « {name} » ajoutée" + ("" if date else " (sans date de flexibilité)") + ".", "ok")

    def update_line(self):
        sel = self.selected_lines()
        if len(sel) != 1:
            return self.msg("Sélectionne une seule ligne à modifier.", "warn")
        l = sel[0]
        try:
            name, date, com = self.read_line_form()
        except ValueError as e:
            return self.msg(str(e), "err")
        other = self.doc.find_line(name)
        if other and other is not l:
            return self.msg(f"La ligne « {name} » existe déjà.", "err")
        if l.status == ST_DEL:
            return self.msg("Cette ligne est supprimée : restaure-la d'abord.", "warn")
        l.name, l.date, l.comment = name, date, com
        l.refresh()
        self.mark_dirty()
        self.refresh_lines()
        self.msg(f"Ligne « {name} » mise à jour ({l.status.lower()}).", "ok")

    def delete_line(self):
        sel = self.selected_lines()
        if not sel:
            return self.msg("Sélectionne une ou plusieurs lignes à supprimer.", "warn")
        for l in sel:
            if l.orig is None:  # ajoutée dans cette révision : suppression réelle
                for s in self.doc.supports:
                    s.links = [k for k in s.links if k.line is not l]
                self.doc.lines.remove(l)
            else:
                l.status = ST_DEL
        self.mark_dirty()
        self.refresh_lines([])
        self.refresh_supports()
        self.msg(f"{len(sel)} ligne(s) supprimée(s).", "warn")

    def restore_line(self):
        n = 0
        for l in self.selected_lines():
            if l.status == ST_DEL:
                l.refresh()
                n += 1
        if n:
            self.mark_dirty()
            self.refresh_lines()
            self.msg(f"{n} ligne(s) restaurée(s).", "ok")

    def set_date_selection(self):
        sel = self.selected_lines()
        if not sel:
            return self.msg("Sélectionne d'abord des lignes (Ctrl/Maj + clic).", "warn")
        v = self.ask_text("Date du calcul de flexibilité",
                          f"Date à appliquer aux {len(sel)} ligne(s) sélectionnée(s) (JJ/MM/AAAA) :", today())
        if v is None:
            return
        try:
            d = norm_date(v)
        except ValueError as e:
            return self.msg(str(e), "err")
        for l in sel:
            if l.status != ST_DEL:
                l.date = d
                l.refresh()
        self.mark_dirty()
        self.refresh_lines()
        self.msg(f"Date {d} appliquée à {len(sel)} ligne(s).", "ok")

    def batch_add(self):
        dlg = QDialog(self)
        dlg.setWindowTitle("Ajout de lignes en lot")
        dlg.resize(560, 560)
        v = QVBoxLayout(dlg)
        v.setContentsMargins(18, 16, 18, 16)
        v.setSpacing(10)
        v.addWidget(SectionTitle("UNE LIGNE DE TUYAUTERIE PAR LIGNE"))
        box = QPlainTextEdit()
        box.setPlaceholderText('10"-ABC-001\n6"-XYZ-002\n…')
        v.addWidget(box, 1)
        fr = QHBoxLayout()
        fr.addWidget(caption("DATE DU CALCUL DE FLEXIBILITÉ"))
        dv = entry(self.l_date.text() or today(), "", 130, True)
        fr.addWidget(dv)
        fr.addStretch(1)
        fr.addWidget(button("ANNULER", None, dlg.reject))
        ok = button("AJOUTER", "primary")
        fr.addWidget(ok)
        v.addLayout(fr)

        def go():
            try:
                d = norm_date(dv.text())
            except ValueError as e:
                return self.msg(str(e), "err")
            added = skipped = 0
            for raw in box.toPlainText().splitlines():
                name = raw.strip()
                if not name:
                    continue
                if self.doc.find_line(name):
                    skipped += 1
                    continue
                self.doc.lines.append(Line(name, d))
                added += 1
            dlg.accept()
            if added:
                self.mark_dirty()
            self.refresh_lines([len(self.doc.lines) - 1 - i for i in range(added)])
            self.msg(f"{added} ligne(s) ajoutée(s)" + (f", {skipped} déjà existante(s) ignorée(s)." if skipped else "."), "ok")
        ok.clicked.connect(lambda _=False: go())
        dlg.exec()

    # ───────────────────────────── onglet association ─────────────────────────────
    def _empty(self, html: str) -> QLabel:
        l = QLabel(html)
        l.setObjectName("empty")
        l.setTextFormat(Qt.TextFormat.RichText)
        l.setAlignment(Qt.AlignmentFlag.AlignCenter)
        l.setMinimumHeight(240)
        return l

    def refresh_assoc(self, keep: bool = True):
        sb = self.scroll.verticalScrollBar().value() if keep else 0
        self.scroll.setUpdatesEnabled(False)
        cont = QWidget()
        v = QVBoxLayout(cont)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(0)
        self.rows = []
        s, p = self.cur_support(), P()
        icon = f"<div style='font-size:46px; color:{p['accent']};'>⌀</div>"
        if not s:
            v.addWidget(self._empty(icon + "<b>Aucun support</b><br>Crée ou sélectionne un support dans la colonne de gauche."))
        else:
            active = [l for l in self.doc.lines if l.status != ST_DEL]
            if not active:
                v.addWidget(self._empty(icon + "<b>Aucune ligne de tuyauterie</b><br>"
                                        "Ajoute-les d'abord dans l'onglet <i>01 · Lignes &amp; flexibilité</i>."))
            else:
                v.addWidget(AssocHeader())
                q, only = self.filter_e.text().strip().lower(), self.only_chk.isChecked()
                for l in active:
                    if q and q not in l.name.lower():
                        continue
                    for i, k in enumerate(s.links_for(l) or [None]):  # une ligne peut avoir plusieurs attaches
                        if only and not (k is not None and k.status != ST_DEL):
                            continue
                        row = AssocRow(self, l, k, first=(i == 0))
                        row.paint_badge(self.doc.has_prev())
                        self.rows.append(row)
                        v.addWidget(row)
        v.addStretch(1)
        self.scroll.setWidget(cont)
        self.scroll.setUpdatesEnabled(True)
        if sb:
            QTimer.singleShot(0, lambda: self.scroll.verticalScrollBar().setValue(sb))
        self.update_stats()

    def toggle_link(self, row: AssocRow):
        s = self.cur_support()
        if not s:
            return
        l, k = row.line, row.link
        func, dn, com, x, y, z = row.read()
        if row.chk.isChecked():
            if k is None:
                t = row.att.text().strip()  # numéro éventuellement saisi à l'avance, sinon le suivant libre
                n = int(t) if t.isdigit() and int(t) > 0 and not s.n_taken(int(t)) else s.next_n()
                k = Link(l, func, dn, com, ST_NEW, None, x, y, z, n)
                s.links.append(k)
                row.link = k
                row.att.setText(str(n))
            else:
                k.func, k.dn, k.comment, k.x, k.y, k.z = func, dn, com, x, y, z
                k.refresh()
        elif k is not None:
            if k.orig is None:
                s.links.remove(k)
                row.link = None
                row.att.setText("")
            else:
                k.status = ST_DEL
        row.sync()
        self.mark_dirty()
        row.paint_badge(self.doc.has_prev())
        self.update_stats()

    def add_assoc(self, row: AssocRow):
        """Reprend la MÊME ligne sur ce support avec une nouvelle attache."""
        s = self.cur_support()
        if not s:
            return
        l = row.line
        if not row.chk.isChecked():
            row.chk.setChecked(True)
            self.toggle_link(row)
        used = {k.func for k in s.links_for(l) if k.status != ST_DEL}
        func = next((f for f in FUNCS if f not in used), self.last_func)
        _f, dn, _c, x, y, z = row.read()  # même tuyauterie : mêmes coordonnées
        new = Link(l, func, dn, "", ST_NEW, None, x, y, z, s.next_n())
        last = max(i for i, k in enumerate(s.links) if k.line is l)
        s.links.insert(last + 1, new)
        self.mark_dirty()
        self.refresh_assoc()
        self.msg(f"Attache {new.n} créée pour « {l.name} » : choisis la fonction, le DN et les coordonnées.", "ok")

    def edit_link(self, row: AssocRow):
        k = row.link
        if k is None or k.status == ST_DEL:
            return
        _f, k.dn, k.comment, k.x, k.y, k.z = row.read()
        t, s = row.att.text().strip(), self.cur_support()
        if t and t != str(k.n):
            if t.isdigit() and int(t) > 0 and s is not None and not s.n_taken(int(t), k):
                k.n = int(t)
            else:
                self.msg("N° d'attache invalide ou déjà utilisé sur ce support (entier > 0, unique).", "warn")
        k.refresh()
        self.mark_dirty()
        row.paint_badge(self.doc.has_prev())
        self.update_stats()

    def reset_att(self, row: AssocRow):
        """À la sortie du champ N° : remet le numéro réellement retenu (si la saisie était refusée)."""
        if row.link is not None and row.att.text() != str(row.link.n):
            row.att.setText(str(row.link.n))

    def set_func(self, row: AssocRow, value: str):
        self.last_func = value
        k = row.link
        if k is not None and k.status != ST_DEL:
            k.func = value
            k.refresh()
            self.mark_dirty()
            row.paint_badge(self.doc.has_prev())
            self.update_stats()

    def set_visible(self, checked: bool):
        for row in list(self.rows):
            if row.chk.isChecked() != checked:
                row.chk.setChecked(checked)
                self.toggle_link(row)

    # ───────────────────────────── stats ─────────────────────────────
    def update_stats(self):
        d, p, s = self.doc, P(), self.cur_support()
        if s is not None and self.cur is not None and self.cur < self.sup_list.count():
            self.sup_list.item(self.cur).setData(ROLE_N, s.n_active())
            self.sup_list.viewport().update()
            n_dist = len({id(k.line) for k in s.links if k.active()})
            n_act = len([l for l in d.lines if l.status != ST_DEL])
            self.assoc_count.setText(f"{s.n_active()} ATTACHE(S)  ·  {n_dist} LIGNE(S) DISTINCTE(S)  ·  {n_act} LIGNE(S) DÉFINIE(S)")
        else:
            self.assoc_count.setText("")

        def chip(label, val, col=None):
            return (f"<span style='color:{p['muted']}'>{label}</span>&nbsp;"
                    f"<b style='color:{col or p['text']}'>{val}</b>")
        nl = len([l for l in d.lines if l.status != ST_DEL])
        na = sum(sp.n_active() for sp in d.supports)
        parts = [chip("SUPPORTS", len(d.supports)), chip("LIGNES", nl), chip("ATTACHES", na)]
        nodate = sum(1 for l in d.lines if l.status != ST_DEL and not l.date)
        nodn = sum(1 for sp in d.supports for k in sp.links if k.active() and not k.dn)
        nocoord = sum(1 for sp in d.supports for k in sp.links if k.active() and not k.has_coords())
        for n, txt in ((nodate, "sans date"), (nodn, "sans DN"), (nocoord, "sans X/Y/Z")):
            if n:
                parts.append(f"<b style='color:{p['warn']}'>⚠ {n} {txt}</b>")
        if d.has_prev():
            lc, kc = d.line_counts(), d.link_counts()
            parts.append(chip("LIGNES", f"<span style='color:{p['ok']}'>+{lc[ST_NEW]}</span> "
                                        f"<span style='color:{p['warn']}'>~{lc[ST_MOD]}</span> "
                                        f"<span style='color:{p['err']}'>−{lc[ST_DEL]}</span>"))
            parts.append(chip("ATTACHES", f"<span style='color:{p['ok']}'>+{kc[ST_NEW]}</span> "
                                          f"<span style='color:{p['warn']}'>~{kc[ST_MOD]}</span> "
                                          f"<span style='color:{p['err']}'>−{kc[ST_DEL]}</span>"))
            rem = d.removed_supports()
            if rem:
                parts.append(f"<b style='color:{p['err']}'>SUPPORTS SUPPRIMÉS : {', '.join(rem)}</b>")
        self.stats_lbl.setText("&nbsp;&nbsp;│&nbsp;&nbsp;".join(parts))

    # ───────────────────────────── fichiers ─────────────────────────────
    def _set_doc(self, doc: Doc, path: Optional[str], dirty: bool):
        self.doc, self.path = doc, path
        self.cur = 0 if doc.supports else None
        self._load_header()
        self.dirty = dirty
        self._update_title()
        self._ready = False
        self.tabs.setCurrentIndex(1 if doc.lines else 0)
        self._ready = True
        self.refresh_all()

    def new_doc(self):
        if self.confirm_discard():
            self._set_doc(Doc(), None, False)
            self.msg("Nouveau fichier.", "info")

    def _read_doc(self, path):
        try:
            doc, bad = parse(read_text(path))
        except Exception as e:
            QMessageBox.critical(self, "Lecture impossible", str(e))
            return None, 0
        if not doc.supports and not doc.lines:
            QMessageBox.warning(self, "Fichier vide", "Aucune ligne ni aucun support dans ce fichier.")
            return None, 0
        return doc, bad

    def open_file(self):
        if not self.confirm_discard():
            return
        path, _ = QFileDialog.getOpenFileName(self, "Ouvrir un fichier A lire", "",
                                              "Fichier texte (*.txt);;Tous les fichiers (*.*)")
        if path:
            self._open_path(path)

    def _open_path(self, path):
        doc, bad = self._read_doc(path)
        if doc is None:
            return
        n_xy, err = self._load_coords(doc, path)
        self._set_doc(doc, path, False)
        extra = f"  ({bad} ligne(s) illisible(s) ignorée(s))" if bad else ""
        extra += f"  ·  coordonnées relues : {n_xy} attache(s)" if n_xy else ""
        extra += f"  ·  {err}" if err else ""
        self.msg(f"Ouvert : {path}{extra}", "ok" if not (bad or err) else "warn")

    def import_previous(self):
        if not self.confirm_discard():
            return
        path, _ = QFileDialog.getOpenFileName(self, "Importer le fichier A lire de la révision précédente", "",
                                              "Fichier texte (*.txt);;Tous les fichiers (*.*)")
        if not path:
            return
        prev, bad = self._read_doc(path)
        if prev is None:
            return
        n_xy, err = self._load_coords(prev, path)  # les coordonnées suivent dans la nouvelle révision
        new = as_new_revision(prev)
        self._set_doc(new, None, True)
        extra = f"  ({bad} ligne(s) illisible(s) ignorée(s))" if bad else ""
        extra += f"  Coordonnées reprises : {n_xy} attache(s)." if n_xy else ""
        extra += f"  {err}" if err else ""
        self.msg(f"Révision précédente importée : {len(new.supports)} support(s), {len(new.lines)} ligne(s). "
                 f"Les changements sont suivis automatiquement.{extra}", "ok")

    def _load_coords(self, doc: Doc, txt_path: str):
        """Relit « <txt>_coordonnees.xlsx » s'il existe. Renvoie (nb_attaches, message_erreur)."""
        xl = coords_path(txt_path)
        if not os.path.isfile(xl):
            return 0, ""
        if openpyxl is None:
            return 0, "⚠ openpyxl absent : coordonnées non relues (pip install openpyxl)"
        try:
            return load_coords_xlsx(doc, xl), ""
        except Exception as e:
            return 0, f"⚠ coordonnées non relues ({os.path.basename(xl)}) : {e}"

    def save(self):
        self._write(self.path) if self.path else self.save_as()

    def save_as(self):
        start = self.path or DEFAULT_FILENAME
        path, _ = QFileDialog.getSaveFileName(self, "Enregistrer le fichier A lire", start, "Fichier texte (*.txt)")
        if path:
            self._write(path if path.lower().endswith(".txt") else path + ".txt")

    def _write(self, path):
        self.sync_header()
        try:
            with open(path, "w", encoding="utf-8", newline="\r\n") as f:
                f.write(render(self.doc))
        except OSError as e:
            return QMessageBox.critical(self, "Enregistrement impossible", str(e))
        self.path, self.dirty = path, False
        self._update_title()
        xl = coords_path(path)
        try:
            n = write_coords_xlsx(self.doc, xl)
        except Exception as e:  # ex. fichier Excel déjà ouvert : le .txt, lui, est bien enregistré
            return self.msg(f"Enregistré : {path}  —  ⚠ coordonnées NON enregistrées ({e})", "warn")
        self.msg(f"Enregistré : {path}  +  coordonnées ({n} ligne(s)) : {os.path.basename(xl)}", "ok")

    def preview(self):
        self.sync_header()
        dlg = QDialog(self)
        dlg.setWindowTitle("Aperçu du fichier A lire")
        dlg.resize(1040, 700)
        v = QVBoxLayout(dlg)
        v.setContentsMargins(18, 16, 18, 16)
        v.setSpacing(10)
        v.addWidget(SectionTitle("APERÇU DU FICHIER .TXT", "texte brut, sans mise en forme"))
        box = QPlainTextEdit(render(self.doc))
        box.setReadOnly(True)
        box.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
        v.addWidget(box, 1)
        row = QHBoxLayout()
        row.addStretch(1)
        row.addWidget(button("FERMER", "primary", dlg.accept))
        v.addLayout(row)
        dlg.exec()

    def closeEvent(self, e):
        e.accept() if self.confirm_discard() else e.ignore()


def main():
    app = QApplication(sys.argv)
    app.setApplicationName("A lire")
    app.setStyle("Fusion")
    win = MainWindow(sys.argv[1] if len(sys.argv) > 1 else None)
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
