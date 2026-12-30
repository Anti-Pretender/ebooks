import sys, os, re, json, zipfile, shutil, argparse, unicodedata, difflib, time
from copy import deepcopy
from lxml import etree
import pymupdf

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
XML = '{http://www.w3.org/XML/1998/namespace}'
WORD_RE = re.compile(r'[^\W_]+', re.UNICODE)

def norm_tok(s):
    return unicodedata.normalize('NFKC', s).lower()

def is_italic_font(font, flags):
    f = (font or '').lower()
    if flags & 2:
        return True
    return any(k in f for k in ['italic', 'oblique', '.i', '-it', 'ital', 'slanted'])

def map_italic_font(font):
    f = (font or '').lower().replace(' ', '')
    if 'symbol' in f:
        return None
    # serif families
    if 'times' in f or 'tinos' in f or 'nimbusrom' in f:
        return 'Times New Roman'
    if 'liberationserif' in f:
        return 'Liberation Serif'
    if 'minion' in f or 'stone' in f or f.startswith('cmmi') or 'cochin' in f or 'filosofia' in f:
        return 'Source Serif'
    if 'sabon' in f or 'janson' in f or 'garamond' in f:
        return 'EB Garamond'
    # sans families
    if any(k in f for k in ['helvetica', 'lucida', 'arial', 'tahoma', 'verdana', 'zurich', 'myriad', 'trebuchet', 'liberationsans', 'stone sans'.replace(' ','' )]):
        return 'Liberation Sans'
    if 'courier' in f:
        return 'Liberation Mono'
    return 'Source Serif'

def extract_pdf_tokens(pdf_path):
    doc = pymupdf.open(pdf_path)
    toks = []       # normalized token strings
    infos = []      # (italic_bool, mapped_font_or_None, raw_font)
    for page in doc:
        d = page.get_text('dict', sort=True)
        for b in d.get('blocks', []):
            if b.get('type') != 0:
                continue
            for line in b.get('lines', []):
                for span in line.get('spans', []):
                    txt = span.get('text') or ''
                    if not txt:
                        continue
                    it = is_italic_font(span.get('font'), span.get('flags', 0))
                    mf = map_italic_font(span.get('font')) if it else None
                    for m in WORD_RE.finditer(txt):
                        toks.append(norm_tok(m.group(0)))
                        infos.append((it, mf, span.get('font')))
    return toks, infos

def extract_docx_tokens(root):
    toks = []
    t_records = []  # (t_elem, token_index, start, end, norm)
    for t in root.iter(W + 't'):
        txt = t.text or ''
        for m in WORD_RE.finditer(txt):
            idx = len(toks)
            nt = norm_tok(m.group(0))
            toks.append(nt)
            t_records.append((t, idx, m.start(), m.end(), nt))
    return toks, t_records

def italic_elem(rPr):
    if rPr is None: return None
    els = rPr.findall(W + 'i')
    return els[0] if els else None

def is_on(el):
    if el is None: return False
    v = el.get(W + 'val')
    return v is None or str(v).lower() not in ('0', 'false', 'off')

def run_is_direct_italic(r):
    rPr = r.find(W + 'rPr')
    return is_on(italic_elem(rPr))

def set_rfonts(rPr, family):
    for old in rPr.findall(W + 'rFonts'):
        rPr.remove(old)
    rf = etree.Element(W + 'rFonts')
    rf.set(W + 'ascii', family); rf.set(W + 'hAnsi', family); rf.set(W + 'cs', family)
    # insert after rStyle
    idx = 0
    for i, ch in enumerate(list(rPr)):
        if ch.tag == W + 'rStyle': idx = i + 1
    rPr.insert(idx, rf)

def set_italic(rPr):
    for old in rPr.findall(W + 'i') + rPr.findall(W + 'iCs'):
        rPr.remove(old)
    # insert after b/bCs if present, else after rFonts/rStyle, else at start
    idx = 0
    tags = [ch.tag for ch in list(rPr)]
    for tag in [W+'rStyle', W+'rFonts', W+'b', W+'bCs']:
        if tag in tags: idx = max(idx, tags.index(tag) + 1)
    i = etree.Element(W + 'i'); ics = etree.Element(W + 'iCs')
    rPr.insert(idx, i); rPr.insert(idx + 1, ics)

def ensure_rpr(r):
    rPr = r.find(W + 'rPr')
    if rPr is None:
        rPr = etree.Element(W + 'rPr')
        r.insert(0, rPr)
    return rPr

def apply_to_docx(docx_path, pdf_path, out_path, dry=False, report_only=False):
    t0 = time.time()
    ptoks, pinfos = extract_pdf_tokens(pdf_path)
    with zipfile.ZipFile(docx_path) as zin:
        xml_bytes = zin.read('word/document.xml')
        root = etree.fromstring(xml_bytes)
    dtoks, trecs = extract_docx_tokens(root)
    sm = difflib.SequenceMatcher(None, ptoks, dtoks, autojunk=False)
    ops = sm.get_opcodes()
    # per docx token target: italic font family (if sourced from italic PDF) or None
    token_font = [None] * len(dtoks)
    token_ital = [False] * len(dtoks)
    matched = 0
    for tag, i1, i2, j1, j2 in ops:
        if tag == 'equal':
            for off in range(j2 - j1):
                ti = j1 + off; pi = i1 + off
                matched += 1
                it, mf, raw = pinfos[pi]
                if it:
                    token_ital[ti] = True
                    token_font[ti] = mf
    # map char-range targets per <w:t>
    by_t = {}
    for t, ti, s, e, nt in trecs:
        if token_ital[ti] and token_font[ti]:
            by_t.setdefault(id(t), (t, []))[1].append((s, e, token_font[ti]))
    changed_runs = 0; added_italic_chars = 0; skipped = 0; total_t = len(list(root.iter(W+'t')))
    # snapshot t elements to process
    t_elems = list(root.iter(W + 't'))
    for t in t_elems:
        rec = by_t.get(id(t))
        if not rec: continue
        r = t.getparent()
        if r is None or r.tag != W + 'r':
            skipped += 1; continue
        kids = [ch.tag for ch in list(r) if ch.tag != W + 'rPr']
        if kids != [W + 't']:
            skipped += 1; continue
        txt = t.text or ''
        if not txt: continue
        existing = run_is_direct_italic(r)
        rPr0 = r.find(W + 'rPr')
        cur_font = None
        if rPr0 is not None:
            rf = rPr0.find(W + 'rFonts')
            if rf is not None: cur_font = rf.get(W+'ascii') or rf.get(W+'hAnsi')
        # per-char target action: (is_italic, family or None)
        segs = []
        for pos, ch in enumerate(txt):
            fam = None
            for s, e, f in rec[1]:
                if s <= pos < e:
                    fam = f; break
            want_italic = existing or (fam is not None)
            if want_italic:
                if fam is None and existing: fam = cur_font
                action = (True, fam)
            else:
                action = (False, None)
            if segs and segs[-1][0] == action:
                segs[-1][1] += ch
            else:
                segs.append([action, ch])
        # whether any change
        if len(segs) == 1 and segs[0][0] == (existing, cur_font if existing else None):
            if existing:
                # still normalize italic font if mapped
                fam = next((f for s,e,f in rec[1] if f), None)
                if fam and fam != cur_font:
                    pass
                else:
                    continue
            else:
                continue
        if not dry:
            parent = r.getparent(); ridx = list(parent).index(r)
            new_runs = []
            for action, seg in segs:
                want_italic, fam = action
                clone = deepcopy(r)
                # replace its single t
                ct = clone.find(W + 't')
                ct.text = seg
                if seg[:1].isspace() or seg[-1:].isspace():
                    ct.set(XML + 'space', 'preserve')
                rPr = ensure_rpr(clone)
                if want_italic:
                    if not existing: set_italic(rPr)
                    if fam: set_rfonts(rPr, fam)
                new_runs.append(clone)
            parent.remove(r)
            for k, nr in enumerate(new_runs):
                parent.insert(ridx + k, nr)
        changed_runs += 1
        added_italic_chars += sum(len(s) for (a, s) in segs if a[0] and not existing)
    elapsed = time.time() - t0
    result = dict(ratio=sm.ratio(), ptoks=len(ptoks), dtoks=len(dtoks), matched=matched,
                  italic_tokens=sum(token_ital), changed_runs=changed_runs, added_italic_chars=added_italic_chars,
                  skipped_t=skipped, total_t=total_t, seconds=round(elapsed,1))
    if not dry and not report_only:
        xml_out = etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
        tmp = out_path + '.tmp'
        with zipfile.ZipFile(docx_path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == 'word/document.xml': data = xml_out
                zout.writestr(item, data)
        os.replace(tmp, out_path)
    return result

if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('docx'); ap.add_argument('pdf'); ap.add_argument('--out'); ap.add_argument('--dry', action='store_true')
    a = ap.parse_args()
    if not a.out: a.out = a.docx
    print(json.dumps(apply_to_docx(a.docx, a.pdf, a.out, dry=a.dry), ensure_ascii=False))