#!/usr/bin/env python3
"""
ward_taf_fill.py — Ward TAF Fill Engine v1.0
Fills Master_TAF_v2_fixed.docx with candidate data by XML surgery.
Preserves ALL original styling: black headers, borders, fonts, logo, margins.
Never builds from scratch. Always fills the template.

Usage: python3 ward_taf_fill.py '<json_data>' output.docx
Or:    python3 ward_taf_fill.py data.json output.docx
"""

import sys, json, os, copy, zipfile, shutil
from lxml import etree

# ── Namespace ──────────────────────────────────────────────────────
W   = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
WNS = '{%s}' % W
XML = 'http://www.w3.org/XML/1998/namespace'

# ── Template spec (from master — do not change) ────────────────────
# Table 0: Candidate / Position — NO shading, plain borders
# Table 1: Talent Matches header = fill=000000, text=FFFFFF bold
#           Education/Nat/Location rows = no shading, label bold
# Table 2: Notes header = fill=000000, text=auto (appears black on black — keep as-is)
# Table 3: Salary — no shading, Current/Desired headers bold
# Body: NAME bold size 28, Summary size 22, Experience/Education size 22

RED = 'FF0000'
PH  = '[To be filled]'

# ── Helpers ────────────────────────────────────────────────────────
def get_text(el):
    return ''.join(t.text or '' for t in el.iter(f'{WNS}t'))

def set_cell(tc, text, color=None, bold=False, italic=False, size='22'):
    """Replace cell text content, preserve cell/paragraph formatting exactly."""
    paragraphs = tc.findall(f'{WNS}p')
    target = paragraphs[0] if paragraphs else etree.SubElement(tc, f'{WNS}p')
    # Remove existing runs only
    for r in target.findall(f'{WNS}r'):
        target.remove(r)
    # Add new run
    r_el = etree.SubElement(target, f'{WNS}r')
    rPr  = etree.SubElement(r_el, f'{WNS}rPr')
    fonts = etree.SubElement(rPr, f'{WNS}rFonts')
    fonts.set(f'{WNS}ascii', 'Calibri')
    fonts.set(f'{WNS}hAnsi', 'Calibri')
    fonts.set(f'{WNS}cs',    'Calibri')
    sz = etree.SubElement(rPr, f'{WNS}sz');   sz.set(f'{WNS}val', size)
    szc= etree.SubElement(rPr, f'{WNS}szCs'); szc.set(f'{WNS}val', size)
    if bold:   etree.SubElement(rPr, f'{WNS}b');   etree.SubElement(rPr, f'{WNS}bCs')
    if italic: etree.SubElement(rPr, f'{WNS}i');   etree.SubElement(rPr, f'{WNS}iCs')
    if color:
        c = etree.SubElement(rPr, f'{WNS}color'); c.set(f'{WNS}val', color)
    t_el = etree.SubElement(r_el, f'{WNS}t')
    t_el.text = text or ''
    if t_el.text and (t_el.text.startswith(' ') or t_el.text.endswith(' ')):
        t_el.set(f'{{{XML}}}space', 'preserve')

def v(val):
    """Return (text, is_placeholder)."""
    s = str(val).strip() if val else ''
    return (s, False) if s else (PH, True)

def make_body_para(text, bold=False, bullet=False, style='NoSpacing', align=None, underline=False, size='22'):
    """Create a body paragraph using the correct template styles."""
    p = etree.Element(f'{WNS}p')
    pPr = etree.SubElement(p, f'{WNS}pPr')
    # Apply paragraph style
    pStyle = etree.SubElement(pPr, f'{WNS}pStyle')
    pStyle.set(f'{WNS}val', style)
    if align:
        jc = etree.SubElement(pPr, f'{WNS}jc')
        jc.set(f'{WNS}val', align)
    # For bullets: use ListParagraph style with numbering
    if bullet:
        # Override style for bullets
        pStyle.set(f'{WNS}val', 'ListParagraph')
        numPr = etree.SubElement(pPr, f'{WNS}numPr')
        ilvl = etree.SubElement(numPr, f'{WNS}ilvl'); ilvl.set(f'{WNS}val', '0')
        numId = etree.SubElement(numPr, f'{WNS}numId'); numId.set(f'{WNS}val', '12')
        jc = pPr.find(f'{WNS}jc')
        if jc is None:
            jc = etree.SubElement(pPr, f'{WNS}jc')
        jc.set(f'{WNS}val', 'both')
    r = etree.SubElement(p, f'{WNS}r')
    rPr = etree.SubElement(r, f'{WNS}rPr')
    fonts = etree.SubElement(rPr, f'{WNS}rFonts')
    fonts.set(f'{WNS}ascii', 'Calibri')
    fonts.set(f'{WNS}hAnsi', 'Calibri')
    fonts.set(f'{WNS}cs',    'Calibri')
    sz = etree.SubElement(rPr, f'{WNS}sz');   sz.set(f'{WNS}val', size)
    szc= etree.SubElement(rPr, f'{WNS}szCs'); szc.set(f'{WNS}val', size)
    if bold:
        etree.SubElement(rPr, f'{WNS}b')
        etree.SubElement(rPr, f'{WNS}bCs')
    if underline:
        u = etree.SubElement(rPr, f'{WNS}u')
        u.set(f'{WNS}val', 'single')
    t = etree.SubElement(r, f'{WNS}t')
    t.text = text or ''
    if t.text and (t.text.startswith(' ') or t.text.endswith(' ')):
        t.set(f'{{{XML}}}space', 'preserve')
    return p

def find_body_idx(children, frag):
    for i, el in enumerate(children):
        if el.tag == f'{WNS}p' and frag.lower() in get_text(el).lower():
            return i
    return -1

# ── Main fill function ─────────────────────────────────────────────
def fill_taf(template_path, data, output_path):
    D = data
    shutil.copy2(template_path, output_path)

    with zipfile.ZipFile(output_path) as z:
        doc_xml = z.read('word/document.xml')

    tree = etree.fromstring(doc_xml)
    body = tree.find(f'{WNS}body')
    tables = body.findall(f'{WNS}tbl')

    # ── TABLE 0: Candidate / Position ─────────────────────────────
    # Spec: plain white rows, no shading, label bold, value normal, NO hyperlinks
    rows0 = tables[0].findall(f'{WNS}tr')
    # Candidate name — strip everything including any hyperlink elements, set plain text
    tc_name = rows0[0].findall(f'{WNS}tc')[1]
    name_para = tc_name.findall(f'{WNS}p')
    name_p = name_para[0] if name_para else etree.SubElement(tc_name, f'{WNS}p')
    # Remove ALL child elements except pPr (keep paragraph formatting)
    pPr = name_p.find(f'{WNS}pPr')
    name_p.clear()
    if pPr is not None:
        name_p.append(pPr)
    # Add clean plain text run
    r_el = etree.SubElement(name_p, f'{WNS}r')
    rPr_el = etree.SubElement(r_el, f'{WNS}rPr')
    fonts_el = etree.SubElement(rPr_el, f'{WNS}rFonts')
    fonts_el.set(f'{WNS}ascii','Calibri'); fonts_el.set(f'{WNS}hAnsi','Calibri')
    sz_el = etree.SubElement(rPr_el, f'{WNS}sz'); sz_el.set(f'{WNS}val','22')
    t_el = etree.SubElement(r_el, f'{WNS}t'); t_el.text = D.get('name','')

    # Position — red placeholder if missing
    pv, iph = v(D.get('position'))
    set_cell(rows0[1].findall(f'{WNS}tc')[1], pv, color=RED if iph else None, italic=iph)

    # ── TABLE 1: Talent Matches section ───────────────────────────
    # Row 0 = black header — ensure text is centred (fill=000000, text=FFFFFF bold, centre)
    rows1 = tables[1].findall(f'{WNS}tr')
    # Fix header alignment if needed
    header_tc1 = rows1[0].findall(f'{WNS}tc')[0]
    for hp in header_tc1.findall(f'{WNS}p'):
        hpPr = hp.find(f'{WNS}pPr')
        if hpPr is None:
            hpPr = etree.SubElement(hp, f'{WNS}pPr')
            hp.insert(0, hpPr)
        jc = hpPr.find(f'{WNS}jc')
        if jc is None:
            jc = etree.SubElement(hpPr, f'{WNS}jc')
        jc.set(f'{WNS}val', 'center')

    # Row 1: Talent Matches bullets — replace Xxx list items
    tc_tm = rows1[1].findall(f'{WNS}tc')[0]
    list_paras = [p for p in tc_tm.findall(f'{WNS}p') if p.find(f'.//{WNS}numPr') is not None]
    for p in list_paras:
        tc_tm.remove(p)
    tmpl_p = list_paras[0] if list_paras else None

    bullets = D.get('talent_matches', [])
    if not bullets:
        bullets = [PH]
    for bullet_text in bullets[:7]:
        if tmpl_p is not None:
            np = copy.deepcopy(tmpl_p)
            # Remove runs and spell check markers, keep pPr intact
            for child in list(np):
                ctag = child.tag.split('}')[1]
                if ctag in ('r', 'proofErr', 'bookmarkStart', 'bookmarkEnd'):
                    np.remove(child)
        else:
            np = etree.Element(f'{WNS}p')
            pPr_np = etree.SubElement(np, f'{WNS}pPr')
            pStyle_np = etree.SubElement(pPr_np, f'{WNS}pStyle')
            pStyle_np.set(f'{WNS}val', 'NoSpacing')
            numPr_np = etree.SubElement(pPr_np, f'{WNS}numPr')
            ilvl_np = etree.SubElement(numPr_np, f'{WNS}ilvl'); ilvl_np.set(f'{WNS}val', '0')
            numId_np = etree.SubElement(numPr_np, f'{WNS}numId'); numId_np.set(f'{WNS}val', '2')
        r_el = etree.SubElement(np, f'{WNS}r')
        rPr  = etree.SubElement(r_el, f'{WNS}rPr')
        fonts = etree.SubElement(rPr, f'{WNS}rFonts')
        fonts.set(f'{WNS}ascii','Calibri'); fonts.set(f'{WNS}hAnsi','Calibri'); fonts.set(f'{WNS}cs','Calibri')
        sz = etree.SubElement(rPr, f'{WNS}sz'); sz.set(f'{WNS}val','22')
        t_el = etree.SubElement(r_el, f'{WNS}t'); t_el.text = bullet_text
        tc_tm.append(np)

    # Row 2: Education — each degree on its own paragraph
    edu_entries = D.get('education', [])
    edu_tc = rows1[2].findall(f'{WNS}tc')[1]
    # Remove existing paragraph content runs
    edu_paras = edu_tc.findall(f'{WNS}p')
    target_edu_p = edu_paras[0] if edu_paras else etree.SubElement(edu_tc, f'{WNS}p')
    for r_el in target_edu_p.findall(f'{WNS}r'): target_edu_p.remove(r_el)
    
    if not edu_entries:
        # Placeholder
        r_el = etree.SubElement(target_edu_p, f'{WNS}r')
        rPr = etree.SubElement(r_el, f'{WNS}rPr')
        fonts = etree.SubElement(rPr, f'{WNS}rFonts'); fonts.set(f'{WNS}ascii','Calibri'); fonts.set(f'{WNS}hAnsi','Calibri')
        sz = etree.SubElement(rPr, f'{WNS}sz'); sz.set(f'{WNS}val','22')
        c = etree.SubElement(rPr, f'{WNS}color'); c.set(f'{WNS}val', RED)
        t_el = etree.SubElement(r_el, f'{WNS}t'); t_el.text = PH
    else:
        # First degree in existing paragraph
        def add_edu_run(para, text):
            r_el = etree.SubElement(para, f'{WNS}r')
            rPr = etree.SubElement(r_el, f'{WNS}rPr')
            fonts = etree.SubElement(rPr, f'{WNS}rFonts'); fonts.set(f'{WNS}ascii','Calibri'); fonts.set(f'{WNS}hAnsi','Calibri')
            sz = etree.SubElement(rPr, f'{WNS}sz'); sz.set(f'{WNS}val','22')
            t_el = etree.SubElement(r_el, f'{WNS}t'); t_el.text = text
        
        add_edu_run(target_edu_p, edu_entries[0].get('text',''))
        # Remove any extra existing paragraphs
        for extra_p in edu_paras[1:]: edu_tc.remove(extra_p)
        # Add subsequent degrees as new paragraphs
        for edu in edu_entries[1:]:
            new_p = etree.Element(f'{WNS}p')
            add_edu_run(new_p, edu.get('text',''))
            edu_tc.append(new_p)

    # Row 3: Nationality
    nv, iph = v(D.get('nationality'))
    set_cell(rows1[3].findall(f'{WNS}tc')[1], nv, color=RED if iph else None)

    # Row 4: Location
    lv, iph = v(D.get('location'))
    set_cell(rows1[4].findall(f'{WNS}tc')[1], lv, color=RED if iph else None)

    # ── TABLE 2: Notes / Motivations ──────────────────────────────
    # Structure: Row 0 = black header (DO NOT TOUCH)
    # Row 1 = Para 0: empty spacer, Para 1: "Motivations: (Areas...)" bold underline header (DO NOT TOUCH)
    #         Para 2-4: Xxx list items to replace, Para 5: empty spacer
    rows2 = tables[2].findall(f'{WNS}tr')
    tc_notes = rows2[1].findall(f'{WNS}tc')[0]

    # Separate: keep non-list paragraphs (spacer + motivations header), replace only list items
    all_paras = tc_notes.findall(f'{WNS}p')
    list_paras = [p for p in all_paras if p.find(f'.//{WNS}numPr') is not None]
    non_list_paras = [p for p in all_paras if p.find(f'.//{WNS}numPr') is None]

    # Remove only the list item paragraphs (Xxx placeholders)
    for lp in list_paras:
        tc_notes.remove(lp)

    ntmpl = list_paras[0] if list_paras else None

    # Build combined notes + motivations lines
    all_notes = []
    if D.get('consultant_notes'):
        all_notes += [l.strip() for l in D['consultant_notes'].split('\n') if l.strip()]
    if D.get('motivations'):
        all_notes += [l.strip() for l in D['motivations'].split('\n') if l.strip()]
    if not all_notes:
        all_notes = [PH]

    for note_line in all_notes[:10]:
        if ntmpl is not None:
            np = copy.deepcopy(ntmpl)
            for r_el in np.findall(f'{WNS}r'): np.remove(r_el)
        else:
            np = etree.Element(f'{WNS}p')
        r_el = etree.SubElement(np, f'{WNS}r')
        rPr  = etree.SubElement(r_el, f'{WNS}rPr')
        fonts = etree.SubElement(rPr, f'{WNS}rFonts')
        fonts.set(f'{WNS}ascii','Calibri'); fonts.set(f'{WNS}hAnsi','Calibri'); fonts.set(f'{WNS}cs','Calibri')
        sz = etree.SubElement(rPr, f'{WNS}sz'); sz.set(f'{WNS}val','22')
        is_ph = (note_line == PH)
        if is_ph:
            c = etree.SubElement(rPr, f'{WNS}color'); c.set(f'{WNS}val', RED)
        t_el = etree.SubElement(r_el, f'{WNS}t'); t_el.text = note_line
        tc_notes.append(np)

    # ── TABLE 3: Salary ───────────────────────────────────────────
    # Spec: Row 0 = header (Current/Previous | Desired, bold, no shading)
    # Row 1 = Basic Salary, Row 2 = Package/Benefits, Row 3 = Notice
    rows3 = tables[3].findall(f'{WNS}tr')

    sal_cells = rows3[1].findall(f'{WNS}tc')
    sv, iph = v(D.get('salary_current'))
    set_cell(sal_cells[1], sv, color=RED if iph else None)
    dv, iph = v(D.get('salary_desired'))
    set_cell(sal_cells[2], dv, color=RED if iph else None)

    pkg_cells = rows3[2].findall(f'{WNS}tc')
    pcv, iph = v(D.get('package_current'))
    set_cell(pkg_cells[1], pcv, color=RED if iph else None)
    pdv, iph = v(D.get('package_desired'))
    set_cell(pkg_cells[2], pdv, color=RED if iph else None)

    notice_cells = rows3[3].findall(f'{WNS}tc')
    nv, iph = v(D.get('notice'))
    set_cell(notice_cells[1], nv, color=RED if iph else None)

    # ── BODY: NAME, Summary, Experience, Education ────────────────
    children = list(body)

    # NAME — centred, bold, NoSpacing style (already centre in template)
    ni = find_body_idx(children, 'NAME')
    if ni >= 0:
        p = children[ni]
        pPr = p.find(f'{WNS}pPr')
        if pPr is None:
            pPr = etree.SubElement(p, f'{WNS}pPr')
            p.insert(0, pPr)
        # Ensure centre alignment
        jc = pPr.find(f'{WNS}jc')
        if jc is None: jc = etree.SubElement(pPr, f'{WNS}jc')
        jc.set(f'{WNS}val', 'center')
        for r in p.findall(f'{WNS}r'): p.remove(r)
        r_el = etree.SubElement(p, f'{WNS}r')
        rPr  = etree.SubElement(r_el, f'{WNS}rPr')
        fonts = etree.SubElement(rPr, f'{WNS}rFonts')
        fonts.set(f'{WNS}ascii','Calibri'); fonts.set(f'{WNS}hAnsi','Calibri')
        sz = etree.SubElement(rPr, f'{WNS}sz');   sz.set(f'{WNS}val','28')
        szc= etree.SubElement(rPr, f'{WNS}szCs'); szc.set(f'{WNS}val','28')
        etree.SubElement(rPr, f'{WNS}b')
        etree.SubElement(rPr, f'{WNS}bCs')
        t = etree.SubElement(r_el, f'{WNS}t'); t.text = D.get('name','')

    # SUMMARY — keep "Summary" heading label + fill paragraph after it
    si = find_body_idx(children, 'Summary')
    if si >= 0 and si+1 < len(children):
        p = children[si+1]
        if p.tag == f'{WNS}p':
            for r in p.findall(f'{WNS}r'): p.remove(r)
            r_el = etree.SubElement(p, f'{WNS}r')
            rPr  = etree.SubElement(r_el, f'{WNS}rPr')
            fonts = etree.SubElement(rPr, f'{WNS}rFonts')
            fonts.set(f'{WNS}ascii','Calibri'); fonts.set(f'{WNS}hAnsi','Calibri')
            sz = etree.SubElement(rPr, f'{WNS}sz'); sz.set(f'{WNS}val','22')
            t = etree.SubElement(r_el, f'{WNS}t'); t.text = D.get('summary','')

    # PROFESSIONAL EXPERIENCE — remove placeholder jobs, insert real ones
    pi = find_body_idx(children, 'Professional Experience')
    ei = find_body_idx(children, 'Education')

    if pi >= 0 and ei > pi:
        for el in children[pi+1:ei]: body.remove(el)
        children = list(body)
        pi = find_body_idx(children, 'Professional Experience')
        ins = pi + 1
        new_els = [etree.Element(f'{WNS}p')]  # spacer

        for job in D.get('experience', []):
            date_str = f"{job.get('date_start','')} \u2013 {job.get('date_end','')}".strip(' \u2013')
            company  = job.get('company','')
            title    = job.get('title','')
            bullets  = job.get('bullets', [])

            # Date + Company line — use p1 style (matches template)
            p_dc = etree.Element(f'{WNS}p')
            pPr_dc = etree.SubElement(p_dc, f'{WNS}pPr')
            pStyle_dc = etree.SubElement(pPr_dc, f'{WNS}pStyle')
            pStyle_dc.set(f'{WNS}val', 'p1')
            r1 = etree.SubElement(p_dc, f'{WNS}r')
            rPr1 = etree.SubElement(r1, f'{WNS}rPr')
            fonts1 = etree.SubElement(rPr1, f'{WNS}rFonts'); fonts1.set(f'{WNS}ascii','Calibri'); fonts1.set(f'{WNS}hAnsi','Calibri')
            sz1 = etree.SubElement(rPr1, f'{WNS}sz'); sz1.set(f'{WNS}val','22')
            etree.SubElement(rPr1, f'{WNS}b'); etree.SubElement(rPr1, f'{WNS}bCs')
            t1 = etree.SubElement(r1, f'{WNS}t')
            t1.text = date_str + '    ' + company
            t1.set(f'{{{XML}}}space', 'preserve')
            new_els.append(p_dc)

            # Title line — p1 style, bold
            if title:
                p_t = etree.Element(f'{WNS}p')
                pPr_t = etree.SubElement(p_t, f'{WNS}pPr')
                pStyle_t = etree.SubElement(pPr_t, f'{WNS}pStyle'); pStyle_t.set(f'{WNS}val', 'p1')
                r_t = etree.SubElement(p_t, f'{WNS}r')
                rPr_t = etree.SubElement(r_t, f'{WNS}rPr')
                fonts_t = etree.SubElement(rPr_t, f'{WNS}rFonts'); fonts_t.set(f'{WNS}ascii','Calibri'); fonts_t.set(f'{WNS}hAnsi','Calibri')
                sz_t = etree.SubElement(rPr_t, f'{WNS}sz'); sz_t.set(f'{WNS}val','22')
                etree.SubElement(rPr_t, f'{WNS}b'); etree.SubElement(rPr_t, f'{WNS}bCs')
                t_t = etree.SubElement(r_t, f'{WNS}t'); t_t.text = title
                new_els.append(p_t)

            # Spacer
            new_els.append(etree.Element(f'{WNS}p'))

            # Bullets — ListParagraph style with numId=12, justified
            if not bullets: bullets = ['Key responsibilities and achievements']
            for b_text in bullets:
                p_b = etree.Element(f'{WNS}p')
                pPr_b = etree.SubElement(p_b, f'{WNS}pPr')
                pStyle_b = etree.SubElement(pPr_b, f'{WNS}pStyle'); pStyle_b.set(f'{WNS}val', 'ListParagraph')
                numPr = etree.SubElement(pPr_b, f'{WNS}numPr')
                ilvl = etree.SubElement(numPr, f'{WNS}ilvl'); ilvl.set(f'{WNS}val','0')
                numId = etree.SubElement(numPr, f'{WNS}numId'); numId.set(f'{WNS}val','12')
                jc_b = etree.SubElement(pPr_b, f'{WNS}jc'); jc_b.set(f'{WNS}val','both')
                r_b = etree.SubElement(p_b, f'{WNS}r')
                rPr_b = etree.SubElement(r_b, f'{WNS}rPr')
                fonts_b = etree.SubElement(rPr_b, f'{WNS}rFonts'); fonts_b.set(f'{WNS}ascii','Calibri'); fonts_b.set(f'{WNS}hAnsi','Calibri')
                sz_b = etree.SubElement(rPr_b, f'{WNS}sz'); sz_b.set(f'{WNS}val','22')
                t_b = etree.SubElement(r_b, f'{WNS}t'); t_b.text = b_text
                new_els.append(p_b)

            # Spacer between jobs
            new_els.append(etree.Element(f'{WNS}p'))

        for i, el in enumerate(new_els):
            body.insert(ins + i, el)

    # EDUCATION — remove placeholder university lines, insert real ones
    children = list(body)
    ei = find_body_idx(children, 'Education')
    if ei >= 0:
        to_rem = []
        for el in children[ei+1:]:
            txt = get_text(el).strip()
            if el.tag == f'{WNS}p' and (
                'university' in txt.lower() or
                'degree' in txt.lower() or
                '\u2013' in txt or
                'year' in txt.lower() or
                not txt
            ):
                to_rem.append(el)
            else:
                break
        for el in to_rem: body.remove(el)
        children = list(body)
        ei = find_body_idx(children, 'Education')
        for i, edu in enumerate(D.get('education', [])):
            p_e = etree.Element(f'{WNS}p')
            pPr_e = etree.SubElement(p_e, f'{WNS}pPr')
            pStyle_e = etree.SubElement(pPr_e, f'{WNS}pStyle'); pStyle_e.set(f'{WNS}val','ListParagraph')
            numPr_e = etree.SubElement(pPr_e, f'{WNS}numPr')
            ilvl_e = etree.SubElement(numPr_e, f'{WNS}ilvl'); ilvl_e.set(f'{WNS}val','0')
            numId_e = etree.SubElement(numPr_e, f'{WNS}numId'); numId_e.set(f'{WNS}val','12')
            jc_e = etree.SubElement(pPr_e, f'{WNS}jc'); jc_e.set(f'{WNS}val','both')
            r_e = etree.SubElement(p_e, f'{WNS}r')
            rPr_e = etree.SubElement(r_e, f'{WNS}rPr')
            fonts_e = etree.SubElement(rPr_e, f'{WNS}rFonts'); fonts_e.set(f'{WNS}ascii','Calibri'); fonts_e.set(f'{WNS}hAnsi','Calibri')
            sz_e = etree.SubElement(rPr_e, f'{WNS}sz'); sz_e.set(f'{WNS}val','22')
            t_e = etree.SubElement(r_e, f'{WNS}t'); t_e.text = edu.get('text','')
            body.insert(ei + 1 + i, p_e)

    # ── Write back ────────────────────────────────────────────────
    new_xml = etree.tostring(tree, xml_declaration=True, encoding='UTF-8', standalone=True)
    tmp = output_path + '.tmp'
    with zipfile.ZipFile(output_path) as zin:
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == 'word/document.xml':
                    zout.writestr(item, new_xml)
                else:
                    zout.writestr(item, zin.read(item.filename))
    os.replace(tmp, output_path)
    return output_path


# ── CLI entry point ────────────────────────────────────────────────
if __name__ == '__main__':
    if len(sys.argv) < 3:
        print("Usage: python3 ward_taf_fill.py <data.json|json_string> <output.docx>")
        sys.exit(1)

    data_arg    = sys.argv[1]
    output_path = sys.argv[2]

    # Find template — look in same directory as script
    script_dir    = os.path.dirname(os.path.abspath(__file__))
    template_path = os.path.join(script_dir, 'Master_TAF_v2_fixed.docx')
    if not os.path.exists(template_path):
        # Fallback locations
        for p in ['/tmp/Master_TAF_v2_fixed.docx', 'Master_TAF_v2_fixed.docx']:
            if os.path.exists(p):
                template_path = p
                break

    if not os.path.exists(template_path):
        print(f"ERROR: Template not found. Looked for Master_TAF_v2_fixed.docx")
        sys.exit(1)

    # Parse data
    if os.path.exists(data_arg):
        with open(data_arg) as f:
            data = json.load(f)
    else:
        data = json.loads(data_arg)

    result = fill_taf(template_path, data, output_path)
    print(f"OK:{result}")
