"""
generate_pptx.py
Existenzgründungs-Präsentation Generator für Dr. Schauer Kanzlei
Ersetzt OLE-Objekte durch native Textboxen/Tabellen und wählt relevante Folien.
"""

import io
import copy
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from lxml import etree


# ─────────────────────────────────────────────────────────────
# Folienmapping: welche Folien (1-basiert) gehören zu welchem Vorhaben?
# ─────────────────────────────────────────────────────────────

SLIDES_ALWAYS = [1, 2, 3, 7, 8, 9, 25, 26, 27]  # immer drin

SLIDE_MAPPING = {
    "Praxisübernahme": {
        "data_slide": 4,
        "milestone_zahnarzt": 10,
        "milestone_human": 11,
        "extra": [15, 17, 20, 23],
    },
    "Praxisneugründung Einzelpraxis": {
        "data_slide": 5,
        "milestone_zahnarzt": 14,
        "milestone_human": 14,
        "extra": [16, 19, 20, 23],
    },
    "Praxisneugründung BAG": {
        "data_slide": 5,
        "milestone_zahnarzt": 14,
        "milestone_human": 14,
        "extra": [16, 19, 22, 24],
    },
    "Praxiseinstieg": {
        "data_slide": 6,
        "milestone_zahnarzt": 12,
        "milestone_human": 13,
        "extra": [15, 18, 21, 24],
    },
}


def get_slides_to_keep(vorhaben_typ, fachrichtung):
    """Gibt sortierte Liste der zu behaltenden Folien zurück (1-basiert)."""
    mapping = SLIDE_MAPPING.get(vorhaben_typ, SLIDE_MAPPING["Praxisübernahme"])
    is_zahnarzt = any(z in fachrichtung.lower() for z in ["zahn", "kieferorth"])

    milestone = mapping["milestone_zahnarzt"] if is_zahnarzt else mapping["milestone_human"]
    keep = set(SLIDES_ALWAYS + [mapping["data_slide"], milestone] + mapping["extra"])
    return sorted(keep)


# ─────────────────────────────────────────────────────────────
# Folie löschen (python-pptx hat dafür keine offizielle API)
# ─────────────────────────────────────────────────────────────

def delete_slide(prs, index):
    """Löscht Folie an 0-basiertem Index."""
    xml_slides = prs.slides._sldIdLst
    slide = prs.slides[index]

    # Finde rId über die rels-Liste
    rId = None
    for rel in prs.part.rels.values():
        if rel._target is slide.part:
            rId = rel.rId
            break

    if rId:
        prs.part.drop_rel(rId)

    elem_to_remove = xml_slides[index]
    xml_slides.remove(elem_to_remove)


# ─────────────────────────────────────────────────────────────
# OLE-Objekte entfernen
# ─────────────────────────────────────────────────────────────

def remove_ole_objects(slide):
    """Entfernt alle OLE-Objekte von einer Folie."""
    sp_tree = slide.shapes._spTree
    to_remove = [s._element for s in slide.shapes if s.shape_type == 10]
    for elem in to_remove:
        sp_tree.remove(elem)


# ─────────────────────────────────────────────────────────────
# Styling-Helfer
# ─────────────────────────────────────────────────────────────

DARK_GRAY = RGBColor(0x40, 0x40, 0x40)
MID_GRAY  = RGBColor(0x60, 0x60, 0x60)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
DARK_RED  = RGBColor(0x8B, 0x1A, 0x1A)


def _set_run_font(run, size_pt, bold=False, italic=False, color=None):
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = color


def _add_paragraph(tf, text, size_pt=10, bold=False, italic=False,
                   color=None, align=PP_ALIGN.LEFT, space_before=0):
    p = tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    run = p.add_run()
    run.text = text
    _set_run_font(run, size_pt, bold=bold, italic=italic, color=color or DARK_GRAY)
    return p


def _add_textbox(slide, left_in, top_in, width_in, height_in):
    from pptx.util import Inches
    txBox = slide.shapes.add_textbox(
        Inches(left_in), Inches(top_in),
        Inches(width_in), Inches(height_in)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    return txBox, tf


# ─────────────────────────────────────────────────────────────
# Folie 1: Deckblatt
# ─────────────────────────────────────────────────────────────

def fix_slide1(slide, data):
    """Ersetzt OLE auf Deckblatt durch Textboxen."""
    remove_ole_objects(slide)

    anrede_titel = data.get("anrede_titel", "")
    name         = data.get("name_vollstaendig", "")
    vorhaben     = data.get("vorhaben_typ", "")
    objekt       = data.get("name_abgeber") or data.get("name_praxis") or "Noch unbekannt"
    fachrichtung = data.get("fachrichtung", "")

    # Titelbereich: "Existenzgründung / Name"
    # OLE war: left=0.35", top=0.81", w=12.64", h=3.02"
    tb, tf = _add_textbox(slide, 0.35, 0.85, 12.64, 1.20)
    tf.auto_size = None

    # Leerzeile
    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    r0 = p0.add_run()
    r0.text = "Existenzgründung"
    _set_run_font(r0, 28, bold=False, color=DARK_GRAY)

    _add_paragraph(tf, f"{anrede_titel} {name}".strip(),
                   size_pt=36, bold=True, color=DARK_GRAY, align=PP_ALIGN.CENTER)

    # Info-Block: Vorhaben / Objekt / Fachrichtung
    tb2, tf2 = _add_textbox(slide, 3.0, 2.30, 7.5, 1.20)
    tf2.auto_size = None
    for label, value in [("Vorhaben", vorhaben),
                          ("Objekt", objekt),
                          ("Fachrichtung", fachrichtung)]:
        p = tf2.paragraphs[0] if label == "Vorhaben" else tf2.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        r_label = p.add_run()
        r_label.text = f"{label}  |  "
        _set_run_font(r_label, 14, bold=False, color=MID_GRAY)
        r_val = p.add_run()
        r_val.text = str(value)
        _set_run_font(r_val, 14, bold=False, color=DARK_GRAY)


# ─────────────────────────────────────────────────────────────
# Folie 2: Ansprache (Salutation)
# ─────────────────────────────────────────────────────────────

def fix_slide2(slide, data):
    """Ersetzt OLE mit der personalisierten Ansprache."""
    remove_ole_objects(slide)

    ansprache = data.get("ansprache", "Sehr geehrte Damen und Herren,")

    # OLE war: left=0.41", top=1.69", w=2.71", h=0.21"
    tb, tf = _add_textbox(slide, 0.41, 1.65, 6.0, 0.35)
    tf.word_wrap = False
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = ansprache
    _set_run_font(r, 11, bold=False, color=DARK_GRAY)


# ─────────────────────────────────────────────────────────────
# Folie 4/5/6: Datentabelle (Persönliche + Praxisdaten)
# ─────────────────────────────────────────────────────────────

def _build_data_rows(data, vorhaben_typ):
    """Gibt Tabellenzeilen zurück: (Label, Wert, is_section_header)."""
    rows = []
    rows.append(("Persönliche Daten Auftraggeber", "", True))
    rows.append(("", "", False))  # Leerzeile

    anrede = data.get("anrede_titel", "")
    name   = data.get("name_vollstaendig", "")
    rows.append(("Name", f"{anrede} {name}".strip(), False))

    strasse = data.get("strasse_hausnummer", "")
    plz     = data.get("plz", "")
    ort     = data.get("ort", "")
    rows.append(("Private Adresse", f"{strasse}, {plz} {ort}".strip(", "), False))
    rows.append(("Handynummer",      data.get("handynummer", "-"), False))
    rows.append(("Festnetznummer",   data.get("festnetznummer", "-"), False))
    rows.append(("E-Mail-Adresse",   data.get("email", "-"), False))
    rows.append(("Familienstand",    data.get("familienstand", "-"), False))
    rows.append(("", "", False))
    rows.append(("Daten zum Existenzgründungsvorhaben", "", True))
    rows.append(("", "", False))
    rows.append(("Vorhaben",         data.get("vorhaben_typ", "-"), False))

    if vorhaben_typ == "Praxisübernahme":
        rows.append(("Name Abgeber",       data.get("name_abgeber", "Noch unbekannt"), False))
        p_str = data.get("praxis_strasse", "") + ", " + data.get("praxis_plz", "") + " " + data.get("praxis_ort", "")
        rows.append(("Praxisadresse",      p_str.strip(", "), False))
        rows.append(("Fachrichtung",        data.get("fachrichtung", "-"), False))
        rows.append(("Übernahmezeitpunkt", data.get("uebernahme_zeitpunkt", "Noch unbekannt"), False))
        rows.append(("Kaufpreis",           data.get("kaufpreis", "Noch unbekannt"), False))
        rows.append(("Rechtsform",          data.get("rechtsform", "-"), False))
        rows.append(("Anzahl Zulassung/en", data.get("anzahl_zulassungen", "-"), False))
        rows.append(("Art der Zulassung/en",data.get("art_zulassungen", "-"), False))

    elif "Neugründung" in vorhaben_typ:
        rows.append(("Name Praxis",         data.get("name_praxis", "-"), False))
        p_str = data.get("praxis_strasse", "") + ", " + data.get("praxis_plz", "") + " " + data.get("praxis_ort", "")
        rows.append(("Praxisadresse",       p_str.strip(", "), False))
        rows.append(("Fachrichtung",         data.get("fachrichtung", "-"), False))
        rows.append(("Eröffnungszeitpunkt", data.get("eroeffnung_zeitpunkt", "Noch unbekannt"), False))
        rows.append(("Rechtsform",           data.get("rechtsform", "-"), False))
        rows.append(("Anzahl Zulassung/en",  data.get("anzahl_zulassungen", "-"), False))
        rows.append(("Art der Zulassung/en", data.get("art_zulassungen", "-"), False))

    else:  # Praxiseinstieg
        rows.append(("Name Praxis",                    data.get("name_praxis", "-"), False))
        p_str = data.get("praxis_strasse", "") + ", " + data.get("praxis_plz", "") + " " + data.get("praxis_ort", "")
        rows.append(("Praxisadresse",                  p_str.strip(", "), False))
        rows.append(("Fachrichtung",                   data.get("fachrichtung", "-"), False))
        rows.append(("Einstiegszeitpunkt",             data.get("einstieg_zeitpunkt", "Noch unbekannt"), False))
        rows.append(("Kaufpreis",                      data.get("kaufpreis", "Noch unbekannt"), False))
        rows.append(("Kaufgegenstand",                 data.get("kaufgegenstand", "-"), False))
        rows.append(("Rechtsform",                     data.get("rechtsform", "-"), False))
        rows.append(("Anzahl Zulassung/en",            data.get("anzahl_zulassungen", "-"), False))
        rows.append(("Art der Zulassung/en",           data.get("art_zulassungen", "-"), False))
        rows.append(("Beteiligungsverhältnisse",       data.get("beteiligungsverhaeltnis", "-"), False))
        rows.append(("Gewinnanteil nach Einstieg",     data.get("gewinnanteil", "-"), False))

    return rows


def fix_data_slide(slide, data, vorhaben_typ):
    """Ersetzt OLE-Tabelle auf Folie 4/5/6 durch native PPTX-Tabelle."""
    remove_ole_objects(slide)

    rows = _build_data_rows(data, vorhaben_typ)
    n_rows = len(rows)

    # Position wie OLE-Objekt
    left   = Inches(0.43)
    top    = Inches(1.85)
    width  = Inches(9.82)
    height = Inches(min(4.6, 0.22 * n_rows + 0.3))

    table_shape = slide.shapes.add_table(n_rows, 2, left, top, width, height)
    tbl = table_shape.table

    # Spaltenbreiten
    tbl.columns[0].width = Inches(3.2)
    tbl.columns[1].width = Inches(6.62)

    from pptx.util import Pt
    from pptx.dml.color import RGBColor

    HEADER_BG = RGBColor(0xF2, 0xF2, 0xF2)
    BORDER_COLOR = RGBColor(0xCC, 0xCC, 0xCC)

    for row_idx, (label, value, is_header) in enumerate(rows):
        cell_l = tbl.cell(row_idx, 0)
        cell_r = tbl.cell(row_idx, 1)

        if is_header:
            # Header-Zeile: Merge und fetten Text
            cell_l.merge(cell_r)
            cell_l.text = label
            para = cell_l.text_frame.paragraphs[0]
            para.alignment = PP_ALIGN.LEFT
            run = para.runs[0] if para.runs else para.add_run()
            run.text = label
            _set_run_font(run, 10, bold=True, color=DARK_GRAY)
            # Hintergrund
            fill = cell_l._tc.get_or_add_tcPr()
        else:
            # Label (links, kursiv)
            cell_l.text = label
            para_l = cell_l.text_frame.paragraphs[0]
            if para_l.runs:
                _set_run_font(para_l.runs[0], 9.5, italic=True, color=MID_GRAY)
            else:
                r = para_l.add_run()
                r.text = label
                _set_run_font(r, 9.5, italic=True, color=MID_GRAY)

            # Wert (rechts)
            cell_r.text = str(value)
            para_r = cell_r.text_frame.paragraphs[0]
            if para_r.runs:
                _set_run_font(para_r.runs[0], 9.5, color=DARK_GRAY)
            else:
                r = para_r.add_run()
                r.text = str(value)
                _set_run_font(r, 9.5, color=DARK_GRAY)

        # Zellhöhe
        for cell in [cell_l, cell_r]:
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()


# ─────────────────────────────────────────────────────────────
# Folie 15/16: Unterlagen – Mandantenname ersetzen
# ─────────────────────────────────────────────────────────────

def fix_unterlagen_slide(slide, data):
    """Ersetzt OLE (Unterlagenliste mit Mandantenname) durch Textbox."""
    remove_ole_objects(slide)

    anrede = data.get("anrede_titel", "")
    name   = data.get("name_vollstaendig", "")
    vollname = f"{anrede} {name}".strip()

    # OLE war: left≈0.44", top≈1.79-1.86", w≈5.67", h≈2.60-4.41"
    tb, tf = _add_textbox(slide, 0.44, 1.79, 5.67, 0.40)
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = f"Unterlagen {vollname}"
    _set_run_font(r, 11, bold=True, color=DARK_GRAY)


# ─────────────────────────────────────────────────────────────
# Hauptfunktion
# ─────────────────────────────────────────────────────────────

def generate_presentation(data: dict, template_path: str) -> bytes:
    """
    Liest Template-PPTX, personalisiert und gibt fertiges PPTX als Bytes zurück.

    data-Keys (Pflicht):
      vorhaben_typ        : "Praxisübernahme" | "Praxisneugründung Einzelpraxis"
                            | "Praxisneugründung BAG" | "Praxiseinstieg"
      ansprache           : z.B. "Sehr geehrte Frau Dr. Tinwald,"
      anrede_titel        : z.B. "Frau Dr."
      name_vollstaendig   : z.B. "Iris Tinwald"
      fachrichtung        : z.B. "Allgemeinmedizin"

    Optionale Keys je nach vorhaben_typ – siehe _build_data_rows().
    """
    prs = Presentation(template_path)
    vorhaben_typ = data.get("vorhaben_typ", "Praxisübernahme")
    fachrichtung = data.get("fachrichtung", "")

    # 1. Welche Folien behalten?
    slides_to_keep = get_slides_to_keep(vorhaben_typ, fachrichtung)

    # 2. Nicht relevante Folien löschen (rückwärts iterieren!)
    total = len(prs.slides)
    for i in range(total - 1, -1, -1):
        if (i + 1) not in slides_to_keep:
            delete_slide(prs, i)

    # 3. Variable Inhalte ersetzen – neue Folienindizes nach dem Löschen bestimmen
    # Mapping: original Foliennummer → neuer Index nach Löschen
    new_index = {}
    new_i = 0
    for orig in range(1, total + 1):
        if orig in slides_to_keep:
            new_index[orig] = new_i
            new_i += 1

    def get_slide(orig_num):
        return prs.slides[new_index[orig_num]]

    # Folie 1: Deckblatt
    fix_slide1(get_slide(1), data)

    # Folie 2: Ansprache
    fix_slide2(get_slide(2), data)

    # Folie 4/5/6: Datentabelle (je nach Vorhaben genau eine ist noch da)
    mapping = SLIDE_MAPPING.get(vorhaben_typ, SLIDE_MAPPING["Praxisübernahme"])
    data_orig = mapping["data_slide"]
    fix_data_slide(get_slide(data_orig), data, vorhaben_typ)

    # Folie 15 oder 16: Unterlagen
    unterlagen_slide = 15 if vorhaben_typ in ("Praxisübernahme", "Praxiseinstieg") else 16
    if unterlagen_slide in slides_to_keep:
        fix_unterlagen_slide(get_slide(unterlagen_slide), data)

    # 4. Speichern
    output = io.BytesIO()
    prs.save(output)
    return output.getvalue()
