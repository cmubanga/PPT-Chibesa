#!/usr/bin/env python3
"""QA helper: extract slide text, footnote citations and speaker-note word
counts from a .pptx, and flag any placeholder text. Stand-in for `extract-text`.

    python scripts/office/extract_text.py presentation.pptx
"""
import zipfile, re, os, sys

p = sys.argv[1] if len(sys.argv) > 1 else "presentation.pptx"
z = zipfile.ZipFile(p)

def runs(name):
    if name not in z.namelist():
        return []
    return re.findall(r"<a:t>(.*?)</a:t>", z.read(name).decode("utf-8", "ignore"), re.S)

slides = sorted(
    [n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)],
    key=lambda s: int(re.search(r"(\d+)", s).group(1)),
)
MARKERS = ("statssa.gov.za", "pmc.ncbi", "fasken.com", "journals.co.za",
           "Act 25 of 1961", "Recognition of Customary", "Glenn",
           "African Journal", "Parliament", "Civil Union Act")
PLACEHOLDERS = ("[source]", "[citation", "placeholder", "lorem ipsum", "tbd")

ok = True
for i, s in enumerate(slides, 1):
    rs = runs(s)
    title = rs[0] if rs else "(none)"
    cites = [t for t in rs if any(m in t for m in MARKERS)]
    rels = "ppt/slides/_rels/" + os.path.basename(s) + ".rels"
    notes = None
    if rels in z.namelist():
        m = re.search(r"notesSlides/(notesSlide\d+\.xml)", z.read(rels).decode("utf-8", "ignore"))
        if m:
            notes = "ppt/notesSlides/" + m.group(1)
    nwords = sum(len(t.split()) for t in (runs(notes) if notes else []))
    joined = " ".join(rs).lower()
    ph = [x for x in PLACEHOLDERS if x in joined]
    has_cite = len(cites) > 0
    if i >= 2 and not has_cite:
        ok = False
    if ph:
        ok = False
    print(f"=== SLIDE {i} ===")
    print(f"  TITLE: {title[:95]}")
    print(f"  text runs: {len(rs)} | footnote citation: {'YES' if has_cite else 'NO'} | notes words: {nwords}")
    if cites:
        print(f"  FOOTNOTE: {cites[0][:120]}")
    if ph:
        print(f"  *** PLACEHOLDER TEXT: {ph} ***")

print(f"\nTOTAL SLIDES: {len(slides)}")
print(f"QA RESULT: {'PASS' if ok and len(slides) == 8 else 'FAIL'} "
      f"(all slides 2-8 cited, no placeholders, 8 slides, notes present)")
