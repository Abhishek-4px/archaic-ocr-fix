#!/usr/bin/env python3
"""Synthetic test set: archaic English + Latin records,
with OCR-style noise injected and the truth kept for scoring.
Writes sample.xlsx and truth.json. Text is generated pastiche, not a real book."""
import json, random
from openpyxl import Workbook

random.seed(7)
S = ('the Lord|thy servant|the priest|the faithful soul|every man|the prophet|thine enemies|'
     'the Church|a righteous man|the people|the angel|our fathers|the holy martyrs|the sinner').split('|')
V = ('hath spoken unto|doth keep|shall behold|hath received|shall not forsake|doth praise|'
     'hath given thanks for|shall abide in|doth declare|hath sanctified|saith unto|knoweth').split('|')
O = ('the commandments|the holy sacrifice|the word of truth|his mercy|the gates of heaven|'
     'the sinful heart|all things|the house of prayer|the covenant|thy name|the bread of life').split('|')
T = ['', 'in the day of trial', 'for ever and ever', 'and thou shalt not be moved',
     'according to his promise', 'before the face of the congregation', 'with a pure heart']
RARE = ('tabernacle propitiation concupiscence sanctification ghostly contrition oblation sepulchre '
        'frankincense tribulation absolution lamentation consecrated hallowed supplication penance '
        'vigil chalice reliquary vestments benediction compline vespers matins anathema heresy '
        'catechumen schism pilgrimage almsgiving fasting reproach iniquity transgression wickedness '
        'thereunto wherefore heretofore peradventure lo behold verily whither thither hither '
        'brethren kinsman handmaid bondman sackcloth ashes firstfruits tithe altar censer myrrh '
        'unleavened shewbread ephod mitre crosier').split()
LATIN = ['Dominus vobiscum.', 'Et cum spiritu tuo.', 'Gloria Patri, et Filio, et Spiritui Sancto.',
         'Sicut erat in principio, et nunc, et semper.', 'Kyrie eleison.', 'Agnus Dei, qui tollis peccata mundi.',
         'Pater noster, qui es in caelis.', 'Ora pro nobis.', 'Deo gratias.', 'In nomine Patris.',
         'Sursum corda.', 'Requiem aeternam dona eis, Domine.']
NOISE = [('m', 'rn'), ('d', 'cl'), ('h', 'li'), ('w', 'vv'), ('e', 'c'), ('l', '1'), ('n', 'u'),
         ('h', 'b'), ('o', '0'), ('s', 'f'), ('t', 'l'), ('a', 'o')]


def sentence():
    s = f'{random.choice(S)} {random.choice(V)} {random.choice(O)} {random.choice(T)}'.strip()
    if random.random() < 0.35:
        s += f', and {random.choice(S)} {random.choice(V)} the {random.choice(RARE)}'
    return s[0].upper() + s[1:] + '.'


def corrupt(words):
    out, m, i = [], {}, 0
    while i < len(words):
        w = words[i]
        core = w.strip('.,')
        if len(core) < 3 or random.random() > 0.07:
            out.append(w); i += 1; continue
        op = random.choice(['sub', 'sub', 'sub', 'stray', 'drop', 'split', 'merge'])
        if op == 'merge' and i + 1 < len(words) and words[i + 1].isalpha() and w.isalpha():
            noisy, true = w + words[i + 1], f'{w} {words[i + 1]}'; i += 1
        elif op == 'split' and core.isalpha() and len(core) > 4:
            k = random.randint(2, len(core) - 2); noisy, true = f'{core[:k]} {core[k:]}', core
        elif op == 'stray':
            k = random.randint(1, len(core) - 1); noisy, true = core[:k] + random.choice('#*~^') + core[k:], core
        elif op == 'drop' and len(core) > 4:
            k = random.randint(1, len(core) - 2); noisy, true = core[:k] + core[k + 1:], core
        else:
            opts = [(a, b) for a, b in NOISE if a in core]
            if not opts:
                out.append(w); i += 1; continue
            a, b = random.choice(opts); k = core.index(a)
            noisy, true = core[:k] + b + core[k + 1:], core
        m[noisy] = true
        out.append(noisy + w[len(core):] if w.startswith(core) else noisy)
        i += 1
    return ' '.join(out), m


wb = Workbook(); ws = wb.active; ws.append(['id', 'latin', 'english'])
truth = {}
for n in range(1, 501):
    en = ' '.join(sentence() for _ in range(random.randint(1, 2)))
    noisy, m = corrupt(en.split())
    ws.append([n, random.choice(LATIN), noisy])
    truth[str(n)] = {'truth': en, 'map': m}
wb.save('sample.xlsx')
json.dump(truth, open('truth.json', 'w'), indent=1)
print('500 records -> sample.xlsx, truth.json;', sum(len(t['map']) for t in truth.values()), 'injected errors')
