#!/usr/bin/env python3
"""Set every DOCX run to the closest bundled font of its source PDF.

The previous italic-only pass left body runs inheriting the Word theme
(minorHAnsi = Cambria).  docx-preview draws every span with that theme font,
so on phones the text fell back to the system sans-serif.  This pass assigns
an explicit bundled family to every run and aligns mixed-font books
(Sophie's World EN/ES) with the PDF page layout.
"""
import collections
import io
import json
import os
import re
import sys
import unicodedata
import zipfile

from lxml import etree
import pymupdf

try:
    from fontTools.ttLib import TTFont
except Exception:  # pragma: no cover
    TTFont = None

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# Font replacement plan.  Keys are DOCX basenames, values are either a fixed
# CSS family bundled in assets/ or ('mixed', primary_family).
FONTS = {
    'A Space Odyssey.docx': 'Liberation Sans',
    'Funny Story - Emily Henry.docx': 'Times New Roman',
    'slaughterhouse-five.docx': 'Times New Roman',
    'jack-kerouac-on-the-road.docx': 'Times New Roman',
    'Bambi A Life in the Woods (Felix Salten) (z-library.sk, 1lib.sk, z-lib.sk).docx': 'Liberation Serif',
    'The sorrows of young Werther (Goethe, Johann Wolfgang von, 1749-1832) (z-library.sk, 1lib.sk, z-lib.sk).docx': 'Times New Roman',
    'The Stranger.docx': 'Liberation Sans',
    'The Grapes of Wrath (John Steinbeck) (z-library.sk, 1lib.sk, z-lib.sk).docx': 'EB Garamond',
    'And Then There Were None - Agatha Christie.docx': 'Times New Roman',
    "Lady Chatterley's Lover - David Herbert Lawrence.docx": 'Times New Roman',
    'Jeannette_Walls_The_Glass_Castle.docx': 'Times New Roman',
    'sophies world full text.docx': ('mixed', 'Liberation Sans'),
    'The Hitchhikers Guide to the Galaxy (Douglas Adams) (z-library.sk, 1lib.sk, z-lib.sk).docx': 'Liberation Serif',
    'A Mathematicians Lament.docx': 'Times New Roman',
    'The Penguin History of the World (6th edition) (J. M. Roberts, Odd Arne Westad) (z-library.sk, 1lib.sk, z-lib.sk).docx': 'Charis SIL',
    'the-study-of-language-george-yule.docx': 'Source Serif',
    'Poor Economics (Abhijit V. Banerjee  Esther Duflo) (z-library.sk, 1lib.sk, z-lib.sk).docx': 'Liberation Serif',
    'nigel-warburton-a-little-history-of-philosophy-yale-university-press-2011.docx': 'Source Serif',
    'Philosophical Investigations (Wittgenstein, LudwigAnscombe etc.) (z-library.sk, 1lib.sk, z-lib.sk).docx': 'EB Garamond',
    'Word and Object (Willard Van Orman Quine) (z-library.sk, 1lib.sk, z-lib.sk).docx': 'Source Serif',
    'Tractatus Logico-Philosophicus.docx': 'Source Serif',
    'el_llano_en_llamas-juan_rulfo.docx': 'Liberation Sans',
    'One Hundred Years of Solitude - Gabriel Garcia Marquez.docx': 'Times New Roman',
    'Cien anos de soledad(v.3) - Gabriel Garcia Marquez (1).docx': 'Times New Roman',
    'Reina-Roja-Juan-GomezJurado.docx': 'Liberation Serif',
    'La casa en Mango Street _ the H - Sandra Cisneros.docx': 'Liberation Sans',
    'El Mundo de Sofía.docx': ('mixed', 'Liberation Sans'),
    'Las edades de Lulú.docx': 'Liberation Sans',
}


def norm_chars(s):
    s = unicodedata.normalize('NFKC', s).lower()
    return ''.join(ch for ch in s if ch.isalnum())


def pdf_family(font):
    f = re.sub(r'[^a-z0-9]', '', (font or '').lower())
    if not f:
        return None
    if 'liberationserif' in f:
        return 'Liberation Serif'
    if ('timesnewroman' in f or f.startswith('times') or 'nimbusrom' in f
            or f.startswith('cmr') or f.startswith('cmmi') or f.startswith('cmsy')
            or f.startswith('cmex') or f.startswith('msbm')):
        return 'Times New Roman'
    if ('arial' in f or 'helvetica' in f or 'tahoma' in f or 'verdana' in f
            or 'lucidasans' in f or 'segoeui' in f or 'zurich' in f):
        return 'Liberation Sans'
    if 'minion' in f or 'slimbach' in f or 'stone' in f:
        return 'Source Serif'
    if 'sabon' in f or 'janson' in f or 'garamond' in f:
        return 'EB Garamond'
    return None


def extract_pdf_pages(pdf_path, primary):
    doc = pymupdf.open(pdf_path)
    pages = []
    for page in doc:
        chars = []
        fams = []
        d = page.get_text('dict', sort=True)
        for block in d.get('blocks', []):
            if block.get('type') != 0:
                continue
            for line in block.get('lines', []):
                for span in line.get('spans', []):
                    txt = norm_chars(span.get('text') or '')
                    if not txt:
                        continue
                    fam = pdf_family(span.get('font')) or None
                    chars.append(txt)
                    fams.extend([fam] * len(txt))
        known = collections.Counter(f for f in fams if f)
        page_default = known.most_common(1)[0][0] if known else primary
        # fill unknown glyphs with the page default
        fams = [f or page_default for f in fams]
        pages.append((''.join(chars), fams, page_default))
    return pages


def set_rfonts_on_el(rPr, family):
    for old in rPr.findall(W + 'rFonts'):
        rPr.remove(old)
    rf = etree.Element(W + 'rFonts')
    for attr in ('ascii', 'hAnsi', 'cs'):
        rf.set(W + attr, family)
    idx = 0
    for i, ch in enumerate(list(rPr)):
        if ch.tag == W + 'rStyle':
            idx = i + 1
    rPr.insert(idx, rf)


def ensure_rpr(r):
    rPr = r.find(W + 'rPr')
    if rPr is None:
        rPr = etree.Element(W + 'rPr')
        r.insert(0, rPr)
    return rPr


def set_run_font(r, family):
    rPr = ensure_rpr(r)
    set_rfonts_on_el(rPr, family)


def set_all_runs(root, family):
    for r in root.iter(W + 'r'):
        set_run_font(r, family)


def update_styles(xml_bytes, family):
    root = etree.fromstring(xml_bytes)
    # every rFonts in styles.xml (docDefaults, Normal, headings, etc.)
    for rf in root.iter(W + 'rFonts'):
        for attr in list(rf.attrib):
            local = etree.QName(attr).localname
            if local.endswith('Theme') or local.lower().endswith('theme'):
                del rf.attrib[attr]
        for attr in ('ascii', 'hAnsi', 'cs'):
            rf.set(W + attr, family)
    # ensure docDefaults rPr has an rFonts
    rpr_def = root.find('.//' + W + 'docDefaults/' + W + 'rPrDefault/' + W + 'rPr')
    if rpr_def is not None and rpr_def.find(W + 'rFonts') is None:
        set_rfonts_on_el(rpr_def, family)
    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def update_theme(xml_bytes, family):
    root = etree.fromstring(xml_bytes)
    for tag in ('majorFont', 'minorFont'):
        for node in root.findall('.//' + A + tag):
            latin = node.find(A + 'latin')
            if latin is not None:
                latin.set('typeface', family)
    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def map_mixed_document(root, pages, primary):
    stats = collections.Counter()
    grouped = []
    cur = []
    for p in root.iter(W + 'p'):
        cur.append(p)
        if p.find('./' + W + 'pPr/' + W + 'sectPr') is not None:
            grouped.append(cur)
            cur = []
    if cur:
        grouped.append(cur)
    if len(grouped) != len(pages):
        raise RuntimeError('Section/page mismatch: %d vs %d' % (len(grouped), len(pages)))

    # Some rebuilt DOCX files have two extra front-matter sections, so map
    # each section to the PDF page whose text actually matches it.
    page_map = []
    for si, ps in enumerate(grouped):
        samples = []
        for p in ps:
            txt = ''.join(t.text or '' for t in p.iter(W + 't'))
            nc = norm_chars(txt)
            if len(nc) >= 18:
                samples.append(nc[:48])
                if len(samples) >= 3:
                    break
        best = None  # (score, distance, page)
        for off in range(-5, 3):
            pi = si + off
            if pi < 0 or pi >= len(pages):
                continue
            pn = pages[pi][0]
            score = sum(1 for s in samples if s in pn)
            cand = (score, -abs(off + 2), pi)
            if best is None or cand > best:
                best = cand
        if best and best[0] > 0:
            pi = best[2]
            stats['sec_page_shift_' + str(pi - si)] += 1
        else:
            pi = max(0, min(len(pages) - 1, si - 2))
        page_map.append(pi)

    for ps, pi in zip(grouped, page_map):
        page_norm, page_fams, page_default = pages[pi]
        for p in ps:
            txt = ''.join(t.text or '' for t in p.iter(W + 't'))
            nc = norm_chars(txt)
            fam = None
            pos = -1
            if nc and page_norm:
                for n in (60, 40, 24, 14):
                    if len(nc) >= n:
                        pos = page_norm.find(nc[:n])
                        if pos != -1:
                            break
                if pos == -1 and len(nc) < 24:
                    pos = page_norm.find(nc)
            if pos != -1:
                seg = page_fams[pos:pos + len(nc)]
                c = collections.Counter(seg)
                fam = c.most_common(1)[0][0] if c else page_default
                stats['matched'] += 1
            else:
                fam = page_default
                stats['fallback'] += 1
            for r in p.iter(W + 'r'):
                set_run_font(r, fam)
            stats['page_' + fam] += 1
    return stats, len(grouped)


def process_docx(path, pdf_path, config):
    with zipfile.ZipFile(path) as zin:
        items = zin.infolist()
        data = {i.filename: zin.read(i.filename) for i in items}

    primary = config[1] if isinstance(config, tuple) else config
    mixed = isinstance(config, tuple) and config[0] == 'mixed'

    doc = etree.fromstring(data['word/document.xml'])
    stats = {}
    if mixed:
        pages = extract_pdf_pages(pdf_path, primary)
        if len(pages) == 0:
            raise RuntimeError('PDF has no text: ' + pdf_path)
        stats, secs = map_mixed_document(doc, pages, primary)
        stats['pdf_pages'] = len(pages)
        stats['doc_sections'] = secs
        if secs != len(pages):
            # The mapping relies on one DOCX section per PDF page.
            raise RuntimeError('Section/page mismatch for %s: %d vs %d' % (os.path.basename(path), secs, len(pages)))
    else:
        set_all_runs(doc, primary)
    data['word/document.xml'] = etree.tostring(doc, encoding='UTF-8', xml_declaration=True, standalone=True)

    # headers, footers, notes: a single family is enough (body is handled above)
    for name in list(data):
        if re.match(r'word/(header\d*|footer\d*|footnotes|endnotes|comments)\.xml$', name):
            x = etree.fromstring(data[name])
            set_all_runs(x, primary)
            data[name] = etree.tostring(x, encoding='UTF-8', xml_declaration=True, standalone=True)

    if 'word/styles.xml' in data:
        data['word/styles.xml'] = update_styles(data['word/styles.xml'], primary)
    if 'word/theme/theme1.xml' in data:
        data['word/theme/theme1.xml'] = update_theme(data['word/theme/theme1.xml'], primary)

    tmp = path + '.fontfix.tmp'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in items:
            zout.writestr(item, data[item.filename])
    os.replace(tmp, path)
    return primary, stats


def add_charis_assets():
    """Extract Charis SIL from the Penguin EPUB and make WOFF2 WebFonts."""
    epub = os.path.join(ROOT, 'Non-fictions', 'The Penguin History of the World (6th edition) (J. M. Roberts, Odd Arne Westad) (z-library.sk, 1lib.sk, z-lib.sk).epub')
    if not os.path.exists(epub) or TTFont is None:
        return False
    targets = {
        'OPS/fonts/CharisSILR.ttf': 'charis-sil-regular.woff2',
        'OPS/fonts/CharisSILI.ttf': 'charis-sil-italic.woff2',
        'OPS/fonts/CharisSILB.ttf': 'charis-sil-bold.woff2',
        'OPS/fonts/CharisSILBI.ttf': 'charis-sil-bolditalic.woff2',
    }
    made = 0
    with zipfile.ZipFile(epub) as z:
        for src, dst in targets.items():
            if src not in z.namelist():
                continue
            font = TTFont(io.BytesIO(z.read(src)))
            font.flavor = 'woff2'
            out = os.path.join(ROOT, 'assets', dst)
            font.save(out)
            made += 1
    return made == 4


def patch_index_fonts():
    path = os.path.join(ROOT, 'index.html')
    html = open(path, encoding='utf-8').read()
    html = html.replace('font-display:swap', 'font-display:block')
    block = ("  @font-face{font-family:'Charis SIL';src:url('assets/charis-sil-regular.woff2') format('woff2');font-weight:400;font-style:normal;font-display:block}\n"
             "  @font-face{font-family:'Charis SIL';src:url('assets/charis-sil-bold.woff2') format('woff2');font-weight:700;font-style:normal;font-display:block}\n"
             "  @font-face{font-family:'Charis SIL';src:url('assets/charis-sil-italic.woff2') format('woff2');font-weight:400;font-style:italic;font-display:block}\n"
             "  @font-face{font-family:'Charis SIL';src:url('assets/charis-sil-bolditalic.woff2') format('woff2');font-weight:700;font-style:italic;font-display:block}\n")
    if "font-family:'Charis SIL'" not in html:
        anchor = "  @font-face{font-family:'Liberation Mono';src:url('assets/liberation-mono-bolditalic.woff2') format('woff2');font-weight:700;font-style:italic;font-display:block}\n"
        if anchor not in html:
            raise RuntimeError('Cannot find font-face anchor in index.html')
        html = html.replace(anchor, anchor + block, 1)
    open(path, 'w', encoding='utf-8').write(html)


def main():
    made = add_charis_assets()
    patch_index_fonts()
    print('charis_assets=', made)
    catalog = json.load(open(os.path.join(ROOT, 'catalog.json'), encoding='utf-8'))
    changed = 0
    for b in catalog:
        fmts = b.get('formats', [])
        docx = next((f['path'] for f in fmts if f['path'].lower().endswith('.docx')), None)
        if not docx:
            continue
        base = os.path.basename(docx)
        if 'Oblomov' in base:
            print('skip Oblomov custom font')
            continue
        pdf = next((f['path'] for f in fmts if f['path'].lower().endswith('.pdf')), None)
        cfg = FONTS.get(base)
        if cfg is None:
            raise RuntimeError('No font mapping for ' + base)
        if isinstance(cfg, tuple) and cfg[0] == 'mixed' and not pdf:
            raise RuntimeError('Mixed mapping needs PDF for ' + base)
        if not pdf and isinstance(cfg, tuple) and cfg[0] == 'mixed':
            continue
        primary, stats = process_docx(os.path.join(ROOT, docx), os.path.join(ROOT, pdf) if pdf else None, cfg)
        changed += 1
        print(os.path.relpath(docx, ROOT), '->', primary, stats)
    print('done, processed', changed, 'DOCX')


if __name__ == '__main__':
    main()
