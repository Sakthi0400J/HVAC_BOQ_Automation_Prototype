#!/usr/bin/env python3
"""
HVAC BOQ Generator - PROTOTYPE (single-purpose)
------------------------------------------------
Built for ONE input format only: a vector PDF duct-layout drawing that carries
a real text layer (diameters, flow rates, tag callouts, dimension strings) -
the same structure as AC_SPIRAL_DUCTS_GI_DUCT_ENQUIRY_LAYOUT.pdf.

This is intentionally NOT a general-purpose tool. It does not touch DWG, DXF,
raster-only PDFs, or OCR. If the text layer isn't there, this script will not
help you - point a scanned/raster drawing at a different pipeline.

WHAT IT DOES
1. Reads every text word on page 1 with its (x, y) position (pdfplumber).
2. Pairs duct-diameter callouts ("Ø300 SAD") with the flow value printed
   directly beneath them ("160 L/S") using nearest-neighbour matching.
3. Groups diffuser/grille schedule tags (SCD-n / Ø303 / flow / (k Nos.)).
4. Counts dampers (VCD), elbows (R), and FCU tags with their flow.
5. Picks up the two dimensioned lengths that actually appear on the sheet
   (550 mm connector, and 1900 mm risers, which appear rotated as "0091").
6. Writes an editable BOQ workbook (Qty x Rate = Amount formulas; you type
   the rates - none were supplied).

HONESTY NOTE ON LENGTH
Only two lengths are actually dimensioned in this drawing (550 mm and
1900 mm). Every other duct run has NO length written on the sheet - it's a
2D schematic, not a scaled/dimensioned layout, and the duct network itself
is a flattened raster image, so there is no vector geometry to measure from
either. Rather than invent numbers, undimensioned runs are quantified as a
"Nos of runs" count, with an editable placeholder length (orange italic)
that MUST be replaced with real site/CAD measurements before this is used
to procure material.

USAGE
    python hvac_boq_generator_prototype.py input.pdf output.xlsx
    python hvac_boq_generator_prototype.py input.pdf output.xlsx --assumed-length 3.0
"""

import argparse
import re
import sys
from collections import Counter, defaultdict

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment

# ----------------------------------------------------------------------
# 1. PDF TEXT EXTRACTION
# ----------------------------------------------------------------------

def extract_words(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        if len(pdf.pages) == 0:
            raise ValueError("PDF has no pages")
        page = pdf.pages[0]
        return page.extract_words(use_text_flow=False, keep_blank_chars=False)


def split_embedded_tokens(words):
    """pdfplumber sometimes glues adjacent labels into one word (e.g.
    'SADØ550' when two callouts sit edge-to-edge). Pull diameter and flow
    tokens out of the raw word text so nothing is silently dropped."""
    tokens = []
    for w in words:
        for m in re.finditer(r'Ø\d+', w['text']):
            tokens.append({'text': m.group(), 'x0': w['x0'], 'top': w['top']})
        if re.fullmatch(r'\d{2,4}', w['text']):
            tokens.append({'text': w['text'], 'x0': w['x0'], 'top': w['top'], 'is_number': True})
    return tokens


def nearest_below(anchor, candidates, x_tol=25, y_tol=20):
    cands = [c for c in candidates
             if abs(c['x0'] - anchor['x0']) < x_tol and 0 < (c['top'] - anchor['top']) < y_tol]
    if not cands:
        return None
    return min(cands, key=lambda c: c['top'] - anchor['top'])


# ----------------------------------------------------------------------
# 2. BUILD STRUCTURED BOQ DATA FROM THE DRAWING
# ----------------------------------------------------------------------

def build_boq_data(words):
    full_text = " ".join(w['text'] for w in words)
    tokens = split_embedded_tokens(words)

    number_tokens = [t for t in tokens if t.get('is_number')]
    dia_tokens = [t for t in tokens if re.fullmatch(r'Ø\d+', t['text']) and t['text'] != 'Ø303']

    # --- duct runs: diameter + flow, grouped ---
    duct_pairs = []
    for d in dia_tokens:
        f = nearest_below(d, number_tokens)
        duct_pairs.append((d['text'], f['text'] if f else None))

    duct_groups = defaultdict(lambda: {'count': 0, 'flows': set()})
    for dia, flow in duct_pairs:
        g = duct_groups[dia]
        g['count'] += 1
        if flow:
            g['flows'].add(flow)

    # --- dimensioned lengths actually printed on the sheet ---
    dim_550 = len(re.findall(r'\b550\b', full_text))          # connector duct to each FCU
    dim_1900 = len(re.findall(r'\b0091\b', full_text))        # rotated "1900" - riser height

    # --- diffuser / grille schedule tags: SCD-n / Ø303 / flow / (k Nos.) ---
    grille_schedule = []
    for m in re.finditer(r'\((\d+)\s*Nos\)', full_text):
        pass  # placeholder, real parse below using per-tag proximity

    # match each distinct SCD tag schedule block: nearest "(k Nos)." following
    # a "Ø303" occurrence, and the flow figure between them
    scd_tag_positions = [w for w in words if re.fullmatch(r'SCD-\d+', w['text'])]
    dia303_positions = [w for w in words if w['text'] == 'Ø303']
    nos_positions = []
    # "(k" and "Nos)." are usually split into two words: "(3" and "Nos)."
    for w in words:
        m = re.fullmatch(r'\((\d+)', w['text'])
        if m:
            nos_positions.append({'x0': w['x0'], 'top': w['top'], 'n': int(m.group(1))})

    seen_schedule_anchors = []
    for d303 in dia303_positions:
        # nearest SCD tag above/left (schedule label sits with its tag)
        tag_cands = [t for t in scd_tag_positions if abs(t['x0'] - d303['x0']) < 40 and abs(t['top'] - d303['top']) < 40]
        tag = min(tag_cands, key=lambda t: abs(t['top'] - d303['top'])) if tag_cands else None
        flow_cand = nearest_below(d303, [t for t in split_embedded_tokens(words) if t.get('is_number')], x_tol=30, y_tol=25)
        nos_cand = [n for n in nos_positions if abs(n['x0'] - d303['x0']) < 40 and 0 <= (n['top'] - d303['top']) < 40]
        nos = min(nos_cand, key=lambda n: n['top'] - d303['top'])['n'] if nos_cand else None
        key = (round(d303['x0']), round(d303['top']))
        if key in seen_schedule_anchors:
            continue
        seen_schedule_anchors.append(key)
        grille_schedule.append({
            'tag': tag['text'] if tag else '?',
            'neck': 'Ø303',
            'flow': flow_cand['text'] if flow_cand else None,
            'qty': nos,
        })

    # --- dampers, elbows, FCUs ---
    vcd_count = len(re.findall(r'\bVCD\b', full_text))
    elbow_count = len(re.findall(r'(?<![A-Za-z])R(?![A-Za-z])', full_text))

    fcu_schedule = []
    for m in re.finditer(r'(JAQ-FCU-\d+)', full_text):
        tag = m.group(1)
        tag_word = next((w for w in words if w['text'] == tag), None)
        flow = None
        if tag_word:
            f = nearest_below(tag_word, [t for t in split_embedded_tokens(words) if t.get('is_number')], x_tol=30, y_tol=20)
            flow = f['text'] if f else None
        if tag not in [f['tag'] for f in fcu_schedule]:
            fcu_schedule.append({'tag': tag, 'flow': flow})

    return {
        'duct_groups': dict(duct_groups),
        'dim_550_count': dim_550,
        'dim_1900_count': dim_1900,
        'grille_schedule': grille_schedule,
        'vcd_count': vcd_count,
        'elbow_count': elbow_count,
        'fcu_schedule': fcu_schedule,
    }


# ----------------------------------------------------------------------
# 3. WORKBOOK OUTPUT
# ----------------------------------------------------------------------

HEADER_FILL = PatternFill('solid', fgColor='1F4E5F')
SECTION_FILL = PatternFill('solid', fgColor='D9E6EC')
ASSUMED_FONT = Font(name='Calibri', italic=True, color='C55A11')
NORMAL_FONT = Font(name='Calibri')
BOLD_FONT = Font(name='Calibri', bold=True)
THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

COLS = ["SR", "Description", "Size", "Flow (L/s)", "Length (m)", "UOM", "Qty", "Rate", "Amount", "Remarks"]


def write_row(ws, r, values, assumed_cols=None, bold=False):
    assumed_cols = assumed_cols or set()
    for c, val in enumerate(values, start=1):
        cell = ws.cell(row=r, column=c, value=val)
        cell.border = BORDER
        cell.font = BOLD_FONT if bold else (ASSUMED_FONT if c in assumed_cols else NORMAL_FONT)
        if c in (4, 5, 7, 8, 9):
            cell.alignment = Alignment(horizontal='center')
    return r + 1


def section_header(ws, r, title):
    ws.cell(row=r, column=1, value=title).font = Font(bold=True, color='FFFFFF')
    for c in range(1, 11):
        ws.cell(row=r, column=c).fill = HEADER_FILL
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    return r + 1


def build_workbook(data, assumed_length_m):
    wb = Workbook()
    ws = wb.active
    ws.title = "BOQ"

    widths = [6, 34, 10, 11, 11, 8, 8, 10, 13, 24]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 1
    ws.merge_cells('A1:J1')
    ws['A1'] = "HVAC BILL OF QUANTITIES - AC Spiral Duct / GI Duct Layout (auto-extracted)"
    ws['A1'].font = Font(bold=True, size=14)
    ws['A1'].alignment = Alignment(horizontal='center')
    r = 3

    r = section_header(ws, r, "DUCTWORK - Spiral Air Duct (SAD)")
    r = write_row(ws, r, COLS, bold=True)
    sr = 1
    duct_order = sorted(data['duct_groups'].keys(), key=lambda d: int(re.sub(r'\D', '', d)))
    for dia in duct_order:
        g = data['duct_groups'][dia]
        flows = "/".join(sorted(g['flows'], key=lambda x: int(x))) if g['flows'] else "N/A"
        if dia == 'Ø550':
            # the only duct diameter with a real printed dimension (550 mm connector to each FCU)
            length = 0.55
            assumed = set()
            remark = "Length as dimensioned on drawing (550 mm)"
        else:
            length = assumed_length_m
            assumed = {5}
            remark = "Length NOT dimensioned on drawing - placeholder, verify on site/CAD"
        r = write_row(ws, r, [
            sr, f"Spiral Air Duct (SAD) incl. supports, sealant, flanges", dia, flows,
            length, "Nos", g['count'], None, f"=G{r}*H{r}", remark
        ], assumed_cols=assumed)
        sr += 1
    r += 1

    r = section_header(ws, r, "RISER / CONNECTOR DUCT (dimensioned on drawing)")
    r = write_row(ws, r, COLS, bold=True)
    sr = 1
    if data['dim_1900_count']:
        r = write_row(ws, r, [
            sr, "Vertical riser duct - branch to FCU connection", "As per run", "798",
            1.9, "Nos", data['dim_1900_count'], None, f"=G{r}*H{r}",
            "Length as dimensioned on drawing (1900 mm)"
        ])
        sr += 1
    r += 1

    r = section_header(ws, r, "AIR TERMINALS - Supply Grilles / Diffusers (SCD)")
    r = write_row(ws, r, COLS, bold=True)
    sr = 1
    for g in data['grille_schedule']:
        r = write_row(ws, r, [
            sr, f"Supply Air Grille/Diffuser, tag {g['tag']}", g['neck'], g['flow'] or 'N/A',
            "-", "Nos", g['qty'] if g['qty'] is not None else 1, None, f"=G{r}*H{r}", "Per schedule tag on drawing"
        ])
        sr += 1
    r += 1

    r = section_header(ws, r, "DAMPERS & FITTINGS")
    r = write_row(ws, r, COLS, bold=True)
    sr = 1
    if data['vcd_count']:
        r = write_row(ws, r, [
            sr, "Volume Control Damper (VCD)", "As per duct", "-", "-", "Nos",
            data['vcd_count'], None, f"=G{r}*H{r}", "Count of VCD tags on drawing"
        ])
        sr += 1
    if data['elbow_count']:
        r = write_row(ws, r, [
            sr, "Duct Elbow / Bend (90°)", "As per duct", "-", "-", "Nos",
            data['elbow_count'], None, f"=G{r}*H{r}", "Count of 'R' bend markers on drawing"
        ])
        sr += 1
    r += 1

    r = section_header(ws, r, "FAN COIL UNITS (FCU) - connection allowance")
    r = write_row(ws, r, COLS, bold=True)
    sr = 1
    for f in data['fcu_schedule']:
        r = write_row(ws, r, [
            sr, f"FCU duct connection/flexible collar, tag {f['tag']}", "-", f['flow'] or 'N/A',
            "-", "Nos", 1, None, f"=G{r}*H{r}", "FCU unit itself excluded - ductwork connection only"
        ])
        sr += 1
    r += 2

    ws.cell(row=r, column=1, value=(
        "Notes: (1) Rate column is blank - enter your own rates; Amount recalculates automatically. "
        "(2) Rows in orange italic use a placeholder length because no dimension exists on the drawing "
        f"for that run (currently {assumed_length_m} m/run) - replace with real measurements before "
        "using this for procurement. (3) Ø303 grille neck size is captured under the grille schedule, not "
        "as a separate duct run. (4) Generated from PDF text layer only - verify against the drawing."
    )).font = Font(italic=True, size=9, color='808080')
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    ws.row_dimensions[r].height = 45
    ws.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical='top')

    ws.freeze_panes = "A4"
    return wb


# ----------------------------------------------------------------------
# 4. MAIN
# ----------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="Prototype HVAC BOQ generator - single PDF layout only")
    ap.add_argument("pdf_path")
    ap.add_argument("output_xlsx")
    ap.add_argument("--assumed-length", type=float, default=3.0,
                     help="Placeholder length (m) for duct runs with no dimension on the drawing (default 3.0)")
    args = ap.parse_args()

    words = extract_words(args.pdf_path)
    if not words:
        print("No text layer found in this PDF - this prototype only handles vector/text PDFs, not scans.", file=sys.stderr)
        sys.exit(1)

    data = build_boq_data(words)
    wb = build_workbook(data, args.assumed_length)
    wb.save(args.output_xlsx)
    print(f"Done -> {args.output_xlsx}")


if __name__ == "__main__":
    main()
