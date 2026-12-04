#!/usr/bin/env python3
"""OCR clean-up for archaic English sitting next to Latin, per record.

usage: ocrfix.py records.xlsx [truth.json]
  records.xlsx: header row, then id | latin | english
  writes out/fixed.xlsx, out/fixed.json and out/report.html; Latin is never touched.

Idea: a spellchecker flags archaic words (hath, doth, saith). So the book is its
own dictionary: words seen 3+ times in the English column are trusted. A rare
token is corrected only toward a frequent word reachable by OCR-typical edits
(rn<->m, li<->h, c<->e, 1<->l, stray symbols, dropped letters, split/merged
words). Rare tokens that are real dictionary words (bad vs had) are never
auto-changed, only flagged for a human.
"""
import difflib, html, json, os, re, sys
from collections import Counter
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill

WEB2 = set(open('/usr/share/dict/words').read().lower().split())
PAIRS = [('rn', 'm'), ('cl', 'd'), ('li', 'h'), ('vv', 'w'), ('c', 'e'), ('i', 'l'), ('1', 'l'),
         ('n', 'u'), ('h', 'b'), ('0', 'o'), ('s', 'f'), ('t', 'l'), ('a', 'o'), ('ii', 'u')]
PAIRS += [(b, a) for a, b in PAIRS]
LET = 'abcdefghijklmnopqrstuvwxyz'
TRUST = 3  # fixed threshold; tune per book size


def subs(w):
    out = set()
    for a, b in PAIRS:
        i = w.find(a)
        while i != -1:
            out.add(w[:i] + b + w[i + len(a):])
            i = w.find(a, i + 1)
    return out | {w[:i] + w[i + 1:] for i in range(len(w))}


def edits1(w):
    return subs(w) | {w[:i] + c + w[i:] for i in range(len(w) + 1) for c in LET}


def best(lw, freq):
    e1 = edits1(lw)
    for d, pool in ((1, e1), (2, {c for e in e1 for c in subs(e)})):
        cands = {c: freq[c] for c in pool if freq[c] >= TRUST and c != lw}
        if cands:
            top = sorted(cands, key=cands.get, reverse=True)
            ambiguous = len(top) > 1 and cands[top[1]] * 10 >= cands[top[0]]
            return top[0], d, ambiguous
    return None, 0, False


def split_chunk(ch):
    return re.match(r"^([^A-Za-z0-9]*)(.*?)([^A-Za-z0-9]*)$", ch).groups()


def norm(core):
    return re.sub(r"[^a-z0-9'’-]", '', core.lower())


def recase(src, w):
    if len(src) > 1 and src.isupper():
        return w.upper()
    return w.capitalize() if src[:1].isupper() else w


def fix(text, freq):
    chunks, out, auto, review, i = text.split(), [], [], [], 0
    while i < len(chunks):
        pre, core, post = split_chunk(chunks[i])
        lw = norm(core)
        if not lw or lw.isdigit():
            out.append(chunks[i]); i += 1; continue
        new = None
        npre, ncore, npost = split_chunk(chunks[i + 1]) if i + 1 < len(chunks) else ('', '', '')
        nxt = norm(ncore)
        if nxt and not post and freq[lw + nxt] >= TRUST and (      # word split by OCR
                min(freq[lw], freq[nxt]) < TRUST or lw not in WEB2 or nxt not in WEB2):
            auto.append((f'{core} {ncore}', lw + nxt))
            out.append(pre + recase(core, lw + nxt) + npost); i += 2; continue
        if lw != core.lower() and freq[lw] >= TRUST:                 # stray symbol
            new = lw
        else:
            # OCR noise that repeats (tbe, tlie) can look frequent, so a frequent
            # token is still checked against a 10x more frequent neighbour.
            rare = freq[lw] < TRUST
            cand, d, ambiguous = best(lw, freq)
            need = TRUST if rare else 10 * freq[lw]
            parts = [(lw[:k], lw[k:]) for k in range(2, len(lw) - 1)
                     if min(freq[lw[:k]], freq[lw[k:]]) >= need] if lw not in WEB2 else []
            if parts:                                                # words merged by OCR
                new = ' '.join(max(parts, key=lambda p: freq[p[0]] * freq[p[1]]))
            elif cand and (rare or (d == 1 and freq[cand] >= 10 * freq[lw])):
                ok = lw not in WEB2 and not ambiguous and (
                    (d == 1 and freq[cand] >= 3 * max(freq[lw], 1)) or
                    (d == 2 and freq[lw] <= 1 and freq[cand] >= 20))
                if ok:
                    new = cand
                else:
                    review.append(f'{core}→{cand}?')
            elif rare and lw not in WEB2:
                review.append(f'{core}: unknown')
        if new and new != core.lower():
            auto.append((core, new))
            out.append(pre + recase(core, new) + post)
        else:
            out.append(chunks[i])
        i += 1
    return ' '.join(out), auto, review


def run(path):
    rows = list(load_workbook(path).active.iter_rows(min_row=2, values_only=True))
    rows = [(str(r[0]), r[1] or '', r[2] or '') for r in rows if r[0] is not None]
    freq = Counter(norm(split_chunk(c)[1]) for _, _, en in rows for c in en.split())
    res = []
    for rid, la, en in rows:
        fixed, auto, review = fix(en, freq)
        res.append({'id': rid, 'latin': la, 'english_ocr': en, 'english_fixed': fixed,
                    'auto': auto, 'review': review})
    return res


def save(res):
    os.makedirs('out', exist_ok=True)
    wb = Workbook(); ws = wb.active; ws.title = 'cleaned'
    ws.append(['ID', 'Latin (untouched)', 'English (OCR)', 'English (cleaned)', 'Auto changes', 'Needs review'])
    yellow = PatternFill('solid', fgColor='FFF2A8')
    for r in res:
        ws.append([r['id'], r['latin'], r['english_ocr'], r['english_fixed'],
                   '; '.join(f'{a}→{b}' for a, b in r['auto']), '; '.join(r['review'])])
        if r['review']:
            ws.cell(ws.max_row, 6).fill = yellow
    for col, w in zip('ABCDEF', (8, 40, 60, 60, 40, 40)):
        ws.column_dimensions[col].width = w
    wb.save('out/fixed.xlsx')
    json.dump(res, open('out/fixed.json', 'w'), ensure_ascii=False, indent=1)


def wer(ref, hyp):
    r, h = ref.lower().split(), hyp.lower().split()
    d = list(range(len(h) + 1))
    for i in range(1, len(r) + 1):
        prev, d[0] = d[0], i
        for j in range(1, len(h) + 1):
            prev, d[j] = d[j], min(d[j] + 1, d[j - 1] + 1, prev + (r[i - 1] != h[j - 1]))
    return d[len(h)], len(r)


def score(res, truth):
    strip = lambda s: re.sub(r'[^\w\s]', '', s)
    eb = ea = n = injected = good = bad = flagged = 0
    for r in res:
        t = truth[r['id']]
        e0, n0 = wer(strip(t['truth']), strip(r['english_ocr']))
        e1, _ = wer(strip(t['truth']), strip(r['english_fixed']))
        eb, ea, n = eb + e0, ea + e1, n + n0
        m = {k.lower(): v.lower() for k, v in t['map'].items()}
        injected += len(m)
        for old, new in r['auto']:
            good += m.get(old.lower()) == new.lower()
            bad += m.get(old.lower()) != new.lower()
        flagged += sum(any(f.lower().startswith(k) for f in r['review']) for k in m)
    print(f'words: {n}  injected OCR errors: {injected}')
    print(f'word error rate: {eb / n:.2%} -> {ea / n:.2%}')
    print(f'auto changes: {good + bad}  correct: {good}  wrong: {bad}')
    print(f'errors left but flagged for review: {flagged}')
    return {'words': n, 'injected': injected, 'before': eb / n, 'after': ea / n, 'correct': good}


def diff_html(a, b):
    a, b, out = a.split(), b.split(), []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if op == 'equal':
            out.append(html.escape(' '.join(a[i1:i2])))
            continue
        if i2 > i1:
            out.append(f'<del>{html.escape(" ".join(a[i1:i2]))}</del>')
        if j2 > j1:
            out.append(f'<ins>{html.escape(" ".join(b[j1:j2]))}</ins>')
    return ' '.join(out)


def query_html(f):
    if '→' in f:
        a, b = f.rstrip('?').split('→')
        return f'<i>{html.escape(a)}</i> or <i>{html.escape(b)}</i>?'
    return f'<i>{html.escape(f.split(":")[0])}</i>: not found elsewhere in the book'


def report(res, s=None):
    n_auto = sum(len(r['auto']) for r in res)
    n_rev = sum(len(r['review']) for r in res)
    n_chg = sum(bool(r['auto']) for r in res)
    n_rrow = sum(bool(r['review']) for r in res)
    if s:
        hero = (f"{s['before']:.1%}<span class=arrow>→</span><em>{s['after']:.1%}</em>",
                'word error rate in the English column, before and after')
        ledger = [(f"{s['words']:,}", 'words checked'), (f'{n_auto:,}', 'corrections made'),
                  (f"{s['correct']:,}", 'of them right'), (f'{n_rev:,}', 'queries left for a person')]
    else:
        hero = (f'<em>{n_auto:,}</em>', 'corrections made in the English column')
        ledger = [(f'{len(res):,}', 'records'), (f'{n_rev:,}', 'queries left for a person')]
    rows = []
    for r in res:
        cls = ' '.join(k for k, v in (('changed', r['auto']), ('review', r['review'])) if v)
        notes = ''.join(f'<p>{query_html(f)}</p>' for f in r['review'])
        rows.append(f"<article class='rec {cls}'><span class=no>{html.escape(r['id'])}</span>"
                    f"<p class=la lang=la>{html.escape(r['latin'])}</p>"
                    f"<p class=en>{diff_html(r['english_ocr'], r['english_fixed'])}</p>"
                    f"<aside>{'<b>Query</b>' + notes if notes else ''}</aside></article>")
    note = ('Test set: 500 generated records of archaic English with OCR errors injected, scored against the clean '
            'originals. Not a real book; results on a real scan will differ.'
            if s else 'Queries are left unchanged in the text until a person decides.')
    page = REPORT.format(
        hero=hero[0], hero_cap=hero[1],
        ledger=''.join(f'<div><dd>{a}</dd><dt>{b}</dt></div>' for a, b in ledger),
        n=len(res), n_chg=n_chg, n_rrow=n_rrow, rows='\n'.join(rows), note=note)
    open('out/report.html', 'w').write(page)


REPORT = '''<!doctype html><html lang=en data-theme=light><meta charset=utf-8>
<meta name=viewport content="width=device-width,initial-scale=1"><title>Collation Report</title>
<link rel=preconnect href=https://fonts.googleapis.com><link rel=preconnect href=https://fonts.gstatic.com crossorigin>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;1,400;1,500&display=swap" rel=stylesheet>
<style>
:root{{--paper:#f6f1e7;--ink:#211d17;--mute:#62594b;--rule:#d9cfbd;--rubric:#9b1c14;--strike:#8c8172}}
@media (prefers-color-scheme:dark){{:root:not([data-theme=light]){{--paper:#17140f;--ink:#ebe3d3;--mute:#a69c8b;--rule:#352e24;--rubric:#e2725f;--strike:#857a6a}}}}
:root[data-theme=dark]{{--paper:#17140f;--ink:#ebe3d3;--mute:#a69c8b;--rule:#352e24;--rubric:#e2725f;--strike:#857a6a}}
*{{box-sizing:border-box}}
body{{margin:0;background:var(--paper);color:var(--ink);font:400 18px/1.6 "EB Garamond",Garamond,Georgia,serif;
  font-variant-numeric:oldstyle-nums;-webkit-font-smoothing:antialiased}}
main{{max-width:1120px;margin:0 auto;padding:72px 16px 96px}}
.kicker{{font-variant:all-small-caps;letter-spacing:.14em;color:var(--rubric);margin:0 0 18px;font-size:17px}}
h1{{font-weight:400;font-size:clamp(40px,6vw,68px);line-height:1.02;letter-spacing:-.015em;margin:0;max-width:14ch}}
h1 em{{color:var(--rubric)}}
.lede{{max-width:60ch;color:var(--mute);margin:22px 0 0;font-size:19px}}
.hero{{margin:56px 0 0;padding:28px 0 0;border-top:2px solid var(--ink)}}
.big{{font-size:clamp(56px,10vw,120px);line-height:1;letter-spacing:-.03em;font-variant-numeric:lining-nums}}
.big em{{font-style:normal;color:var(--rubric)}}.arrow{{color:var(--mute);font-size:.5em;margin:0 .35em;vertical-align:.25em}}
.hero p{{margin:10px 0 0;color:var(--mute);font-style:italic}}
.ledger{{display:grid;grid-template-columns:repeat(4,1fr);margin:36px 0 0;border-top:1px solid var(--rule);border-bottom:1px solid var(--rule)}}
.ledger div{{padding:16px 20px}}.ledger div:first-child{{padding-left:0}}
.ledger div+div{{border-left:1px solid var(--rule)}}
.ledger dd{{margin:0;font-size:30px;line-height:1.1;font-variant-numeric:lining-nums}}.ledger dt{{color:var(--mute);font-size:16px}}
nav{{display:flex;flex-wrap:wrap;align-items:baseline;gap:4px 26px;margin:64px 0 8px}}
nav .lbl{{font-variant:all-small-caps;letter-spacing:.14em;color:var(--mute)}}
nav button{{font:inherit;background:none;border:0;padding:10px 0;color:var(--mute);cursor:pointer;
  border-bottom:2px solid transparent;transition:color .2s,border-color .2s}}
nav button:hover{{color:var(--ink)}}nav button.on{{color:var(--ink);border-bottom-color:var(--rubric)}}
nav button:focus-visible{{outline:2px solid var(--rubric);outline-offset:3px}}
nav .key{{margin-left:auto;color:var(--mute);font-size:16px}}
.rec{{display:grid;grid-template-columns:2.6rem minmax(0,1fr) minmax(0,2fr) 12rem;gap:0 28px;padding:20px 0;border-top:1px solid var(--rule)}}
.rec[hidden]{{display:none}}
.no{{color:var(--rubric);font-size:15px;padding-top:3px;text-align:right}}
.rec p{{margin:0}}.la{{font-style:italic;color:var(--mute)}}
del{{color:var(--strike);text-decoration:line-through;text-decoration-color:var(--rubric);text-decoration-thickness:1px}}
ins{{color:var(--rubric);text-decoration:underline dotted;text-underline-offset:4px;text-decoration-thickness:1px}}
aside{{font-size:16px;color:var(--mute);line-height:1.45}}
aside b{{display:block;font-weight:400;font-variant:all-small-caps;letter-spacing:.14em;color:var(--rubric)}}
aside p+p{{margin-top:4px}}aside:not(:empty){{border-left:1px solid var(--rubric);padding-left:12px}}
footer{{margin-top:40px;padding-top:16px;border-top:2px solid var(--ink);color:var(--mute);font-style:italic;font-size:16px;max-width:70ch}}
@media (max-width:860px){{.rec{{grid-template-columns:2rem minmax(0,1fr);gap:6px 14px}}.rec>:not(.no){{grid-column:2}}nav .key{{margin-left:0}}
  .ledger{{grid-template-columns:1fr 1fr}}.ledger div:nth-child(odd){{border-left:0;padding-left:0}}.ledger div:nth-child(n+3){{border-top:1px solid var(--rule)}}}}
</style>
<main>
<p class=kicker>Collation report · English column</p>
<h1>The scanned text, <em>corrected</em>.</h1>
<p class=lede>The book serves as its own dictionary. Words that recur across the records are trusted, so archaic forms such as <i>hath</i> and <i>saith</i> stand. A rare word is corrected only when it is one typical scanning slip from a word the book uses often. The Latin is never touched, and anything uncertain is queried, not changed.</p>
<section class=hero><div class=big>{hero}</div><p>{hero_cap}</p></section>
<dl class=ledger>{ledger}</dl>
<nav aria-label="Filter records"><span class=lbl>Show</span>
<button data-k=changed>Corrected ({n_chg})</button><button data-k=review>Queried ({n_rrow})</button><button data-k=all>All records ({n})</button>
<span class=key><del>as scanned</del> &nbsp;<ins>corrected</ins></span></nav>
<section>
{rows}
</section>
<footer>{note}</footer>
</main>
<script>
const bs=document.querySelectorAll('nav button'),rs=document.querySelectorAll('.rec');
bs.forEach(b=>b.onclick=()=>{{bs.forEach(x=>x.classList.toggle('on',x===b));rs.forEach(r=>r.hidden=b.dataset.k!=='all'&&!r.classList.contains(b.dataset.k))}});
bs[0].click();
</script>'''


def reason(old, new):
    if ' ' in old:
        return f'Word split by the scan: "{old}" joined to "{new}".'
    if ' ' in new:
        return f'Words run together by the scan: "{old}" split into "{new}".'
    if re.search(r"[^A-Za-z0-9'’-]", old):
        return f'Stray symbol removed: "{old}" to "{new}".'
    return f'Likely misread letters: "{old}" to "{new}". "{new}" is far more frequent in this book.'


def write_docx(res, path='out/review.docx', note=''):
    """Word file with real tracked changes (w:ins/w:del) and a comment per fix,
    so every change can be accepted or rejected in Word. Stdlib only."""
    import itertools, zipfile
    from datetime import datetime, timezone
    esc = lambda t: html.escape(t, quote=False)
    stamp = f'w:author="OCR clean-up" w:date="{datetime.now(timezone.utc):%Y-%m-%dT%H:%M:%SZ}"'
    ids, comments = itertools.count(), []

    def run_(t, props=''):
        rpr = f'<w:rPr>{props}</w:rPr>' if props else ''
        return f'<w:r>{rpr}<w:t xml:space="preserve">{esc(t)}</w:t></w:r>'

    def para(inner, spacing=120):
        return f'<w:p><w:pPr><w:spacing w:after="{spacing}"/></w:pPr>{inner}</w:p>'

    def commented(inner, text):
        c = next(ids); comments.append((c, text))
        return (f'<w:commentRangeStart w:id="{c}"/>{inner}<w:commentRangeEnd w:id="{c}"/>'
                f'<w:r><w:commentReference w:id="{c}"/></w:r>')

    def english(r):
        a, b, out = r['english_ocr'].split(), r['english_fixed'].split(), []
        queries = {re.split('→|:', f)[0]: f for f in r['review']}
        for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
            if op == 'equal':
                for tok in a[i1:i2]:
                    q = queries.pop(split_chunk(tok)[1], None)
                    out.append(commented(run_(tok), 'Query, left unchanged: ' + re.sub('<[^>]+>', '', query_html(q)))
                               + run_(' ') if q else run_(tok + ' '))
                continue
            old, new = ' '.join(a[i1:i2]), ' '.join(b[j1:j2])
            pair = next((p for p in r['auto'] if p[0] in old), None)
            x = (f'<w:del w:id="{next(ids)}" {stamp}><w:r><w:delText xml:space="preserve">{esc(old)}</w:delText></w:r></w:del>'
                 if old else '')
            x += f'<w:ins w:id="{next(ids)}" {stamp}>{run_(new)}</w:ins>' if new else ''
            out.append(commented(x, reason(*pair) if pair else f'Changed "{old}" to "{new}".') + run_(' '))
        return ''.join(out)

    body = [para(run_('Collation draft: English column', '<w:b/><w:sz w:val="36"/>'), 80),
            para(run_(note + ' Every fix is a tracked change with a comment giving the reason; '
                      'queries are comments only. Use Review > Accept / Reject.', '<w:i/><w:color w:val="62594B"/>'), 360)]
    for r in res:
        body += [para(run_(f'Record {r["id"]}', '<w:b/><w:color w:val="9B1C14"/><w:sz w:val="18"/>'), 0),
                 para(run_(r['latin'], '<w:i/><w:color w:val="62594B"/>'), 40),
                 para(english(r), 240)]
    W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    doc = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>'
           + ''.join(body) + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
           '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>')
    com = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments {W}>'
           + ''.join(f'<w:comment w:id="{c}" {stamp} w:initials="OCR"><w:p>{run_(t)}</w:p></w:comment>'
                     for c, t in comments) + '</w:comments>')
    styles = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr>'
              '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:cs="Georgia"/><w:sz w:val="23"/></w:rPr></w:rPrDefault>'
              '</w:docDefaults></w:styles>')
    rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    ct = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
    parts = {
        '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            f'<Override PartName="/word/document.xml" ContentType="{ct}.document.main+xml"/>'
            f'<Override PartName="/word/comments.xml" ContentType="{ct}.comments+xml"/>'
            f'<Override PartName="/word/styles.xml" ContentType="{ct}.styles+xml"/></Types>',
        '_rels/.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{rel}/officeDocument" Target="word/document.xml"/></Relationships>',
        'word/_rels/document.xml.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{rel}/comments" Target="comments.xml"/>'
            f'<Relationship Id="rId2" Type="{rel}/styles" Target="styles.xml"/></Relationships>',
        'word/document.xml': doc, 'word/comments.xml': com, 'word/styles.xml': styles}
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, xml in parts.items():
            z.writestr(name, xml)
    return len(comments)


if __name__ == '__main__':
    res = run(sys.argv[1])
    save(res)
    s = score(res, json.load(open(sys.argv[2]))) if len(sys.argv) > 2 else None
    if s:
        assert s['after'] < s['before'] / 2, 'cleaning should at least halve the word error rate'
    report(res, s)
    n = write_docx(res, note='Test set of generated records, not a real book.' if s else '')
    print(f'{len(res)} records -> out/fixed.xlsx, out/fixed.json, out/report.html, out/review.docx ({n} comments)')
