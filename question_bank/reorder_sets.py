"""Reorder MATHS_n_NEW.docx questions easiest -> hardest (my difficulty judgement), renumber Qs and keys."""
import docx, re, copy, os, json
BASE = r"C:\Users\angel\Downloads\London Maths"
# difficulty tiers (1 easiest .. 8 hardest) per original question number; ties keep original order
D = {
 1: [7,6,4,6,6,3,5,4,4,5,3,2,6,8,1,5,7,3,1,1],
 2: [3,3,3,1,4,5,4,2,5,5,6,7,3,5,6,3,5,3,2,2],
 3: [3,4,2,3,4,6,1,3,4,5,4,7,6,3,2,3,6,3,5,2],
 4: [7,8,6,5,5,3,1,3,2,5,5,4,2,5,2,3,6,8,7,2],
 5: [4,4,5,5,8,4,4,4,5,6,7,1,4,2,6,5,3,6,2,6],
 6: [8,1,4,5,5,4,3,4,3,5,5,6,4,2,4,5,7,5,3,5],
 7: [6,6,5,5,6,6,5,6,5,4,1,1,4,7,3,4,3,3,2,2],
}
T = r"\{http://schemas.openxmlformats.org/wordprocessingml/2006/main\}t"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"
def renum(p, n):
    for t in p._p.iter(W):
        m = re.match(r"^(\s*Q)(\d+)(\..*)$", t.text or "", re.S)
        if m:
            t.text = f"{m.group(1)}{n}{m.group(3)}"; return
    raise SystemExit("no Q# found: " + p.text[:40])
def blank(p): return p.text.strip() == "" and "graphic" not in p._p.xml
def spans(P, lo, hi):
    starts = [i for i in range(lo, hi) if re.match(r"^Q\d+\.\s", P[i].text)]
    end = hi
    while end > starts[-1] + 1 and blank(P[end - 1]): end -= 1   # keep page-break / spacer tail in place
    return [(s, (starts[k + 1] if k + 1 < len(starts) else end)) for k, s in enumerate(starts)], end
for s, diff in D.items():
    d = docx.Document(f"{BASE}\MATHS_{s}_NEW.docx"); P = list(d.paragraphs)
    a = next(i for i, p in enumerate(P) if re.search(r"answers?\s+and\s+explanation", p.text, re.I) and len(p.text) < 60)
    qs, qend = spans(P, 0, a); ks, kend = spans(P, a + 1, len(P))
    assert len(qs) == len(ks) == 20 == len(diff)
    order = sorted(range(20), key=lambda i: (diff[i], i))
    for (spn, lo, end) in ((qs, qs[0][0], qend), (ks, ks[0][0], kend)):
        blocks = [[copy.deepcopy(P[i]._p) for i in range(*spn[o])] for o in order]
        anchor = P[end]._p if end < len(P) else None
        parent = P[lo]._p.getparent()
        for i in range(lo, end): parent.remove(P[i]._p)
        for b in blocks:
            for el in b:
                anchor.addprevious(el) if anchor is not None else parent.append(el)
    P2 = list(d.paragraphs)
    a2 = next(i for i, p in enumerate(P2) if re.search(r"answers?\s+and\s+explanation", p.text, re.I) and len(p.text) < 60)
    for part in (spans(P2, 0, a2)[0], spans(P2, a2 + 1, len(P2))[0]):
        for n, (st, _) in enumerate(part, 1): renum(P2[st], n)
    d.save(f"{BASE}\ordered\MATHS_{s}_NEW.docx")
    json.dump({n + 1: o + 1 for n, o in enumerate(order)}, open(f"{BASE}\ordered\_map{s}.json", "w"))
    print(s, "new->old:", [o + 1 for o in order])
