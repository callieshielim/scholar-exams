"""Build MATHS_<n>_NEW.docx for sets 2-7: swap too-easy questions for harder bank questions."""
import docx, re, json, sys
from picks import PICKS
from repl_text import R

BASE = r"C:\Users\angel\Documents\Exceptional Academics\London"
SRC = {2: r"SET 2\MATHS\MATHS_2.docx", 3: r"SET 3\MATHS\MATHS_3.docx", 4: r"SET 4\LC_Maths_Set_4.docx",
       5: r"SET 5\LC_Maths_Set_5.docx", 6: r"SET 6\MATHS\LC_Maths_Set_6.docx", 7: r"SET 7\MATHS\LC_Maths_Set_7.docx"}
OUT = r"C:\Users\angel\Downloads\MATHS_{}_NEW.docx"
bank = {x["id"]: x for x in json.load(open("question_bank.json", encoding="utf-8"))}
LS = "ABCDE"

def make(n, bid):
    stem, expl, ov = R[bid]
    opts, ans = ov if ov else ([bank[bid]["options"][l] for l in LS], bank[bid]["answer"])
    assert len(opts) == 5 and len(set(opts)) == 5 and ans in LS, bid
    q = f"Q{n}. {stem}\n" + "\n".join(f"{l}. {o}" for l, o in zip(LS, opts))
    k = f"Q{n}. {ans}. {opts[LS.index(ans)]}\n{expl}"
    return q, k, ans

def settext(p, t):
    for ch in list(p._p):
        if not ch.tag.endswith("}pPr"):
            p._p.remove(ch)
    if t:
        p.add_run(t)

expected = {}
for s, picks in PICKS.items():
    d = docx.Document(BASE + "\\" + SRC[s])
    P = list(d.paragraphs)
    a = next(i for i, p in enumerate(P) if re.search(r"answers?\s+and\s+explanation", p.text, re.I) and len(p.text) < 60)
    qstart = {int(m.group(1)): i for i, p in enumerate(P[:a]) if (m := re.match(r"^Q(\d+)\.\s", p.text))}
    kstart = {int(m.group(1)): i for i, p in enumerate(P[a:], a) if (m := re.match(r"^Q(\d+)\.\s", p.text))}
    assert sorted(qstart) == list(range(1, 21)) and sorted(kstart) == list(range(1, 21)), (s, sorted(qstart), sorted(kstart))
    to_remove = []
    for n, bid in picks.items():
        q, k, ans = make(n, bid)
        expected[(s, n)] = ans
        i = qstart[n]
        j = qstart[n + 1] if n < 20 else a
        # keep a trailing blank spacer only if it isn't part of the old question's content
        settext(P[i], q)
        to_remove += P[i + 1:j]
        settext(P[kstart[n]], k)
    for p in to_remove:
        p._p.getparent().remove(p._p)
    d.save(OUT.format(s))
    print("saved", OUT.format(s), len(picks), "replaced")
json.dump({f"{s}-{n}": a for (s, n), a in expected.items()}, open("_expected.json", "w"))
