#!/usr/bin/env python3
"""Build the RL top-venue survey deck as a .pptx file.

Uses only the Python standard library (zipfile + hand-written Office Open XML),
so it runs without python-pptx or network access:

    python3 presentation/build_deck.py            # writes the default file
    python3 presentation/build_deck.py out.pptx   # custom output path

All slide content lives in the CONTENT section below; edit it there and
re-run the script to regenerate the deck.
"""

import re
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

# --------------------------------------------------------------------------
# Geometry / style constants
# --------------------------------------------------------------------------
EMU_PER_IN = 914400
SLIDE_W_IN, SLIDE_H_IN = 13.333, 7.5
SLIDE_W, SLIDE_H = 12192000, 6858000
FONT = "Arial"

NAVY = "1F3864"
INK = "222222"
GREY = "595959"
LIGHT = "F3F4F6"
RULE = "BFBFBF"
WHITE = "FFFFFF"

THEMES = {
    "A": {"name": "Scalable Deep RL", "color": "2E75B6", "tint": "E3EEF8"},
    "B": {"name": "Offline RL", "color": "C55A11", "tint": "FBE9DD"},
    "C": {"name": "Generative World Models", "color": "7030A0", "tint": "EFE5F6"},
    "D": {"name": "RL for Large Language Models", "color": "A50021", "tint": "F7E1E5"},
}

DECK_SHORT = "Recent RL at ICML · NeurIPS · ICLR — Literature Survey"


def emu(inches):
    return int(round(inches * EMU_PER_IN))


# --------------------------------------------------------------------------
# DrawingML helpers
# --------------------------------------------------------------------------
_BOLD_RE = re.compile(r"(\*\*.+?\*\*)")


def runs_xml(text, size, color, bold=False, italic=False):
    """Render text with **bold** markup into <a:r> runs."""
    out = []
    for chunk in _BOLD_RE.split(text):
        if not chunk:
            continue
        b = bold
        if chunk.startswith("**") and chunk.endswith("**"):
            chunk, b = chunk[2:-2], True
        out.append(
            '<a:r><a:rPr lang="en-US" sz="%d" b="%d" i="%d" dirty="0">'
            '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
            '<a:latin typeface="%s"/><a:cs typeface="%s"/></a:rPr>'
            "<a:t>%s</a:t></a:r>"
            % (int(size * 100), 1 if b else 0, 1 if italic else 0, color,
               FONT, FONT, escape(chunk))
        )
    return "".join(out)


def P(text, size=14, color=INK, bold=False, italic=False, bullet=None,
      level=0, align="l", before=0, after=0, line=None):
    """A paragraph spec (rendered later by para_xml)."""
    return dict(text=text, size=size, color=color, bold=bold, italic=italic,
                bullet=bullet, level=level, align=align, before=before,
                after=after, line=line)


def para_xml(p):
    attrs = ['algn="%s"' % p["align"]]
    kids = []
    if p["line"]:
        kids.append('<a:lnSpc><a:spcPct val="%d"/></a:lnSpc>' % int(p["line"] * 1000))
    kids.append('<a:spcBef><a:spcPts val="%d"/></a:spcBef>' % int(p["before"] * 100))
    kids.append('<a:spcAft><a:spcPts val="%d"/></a:spcAft>' % int(p["after"] * 100))
    if p["bullet"]:
        indent = 0.2 + 0.22 * p["level"]
        attrs.append('marL="%d" indent="%d"' % (emu(indent), -emu(0.2)))
        bcolor = p["bullet"] if re.fullmatch(r"[0-9A-F]{6}", str(p["bullet"])) else GREY
        char = "•" if p["level"] == 0 else "–"
        kids.append('<a:buClr><a:srgbClr val="%s"/></a:buClr>' % bcolor)
        kids.append('<a:buFont typeface="Arial"/><a:buChar char="%s"/>' % char)
    else:
        attrs.append('marL="0" indent="0"')
        kids.append("<a:buNone/>")
    end = ('<a:endParaRPr lang="en-US" sz="%d" dirty="0"/>' % int(p["size"] * 100))
    return "<a:p><a:pPr %s>%s</a:pPr>%s%s</a:p>" % (
        " ".join(attrs), "".join(kids),
        runs_xml(p["text"], p["size"], p["color"], p["bold"], p["italic"]), end)


class Slide:
    def __init__(self, bg=WHITE):
        self.bg = bg
        self.shapes = []
        self._id = 1

    def _next_id(self):
        self._id += 1
        return self._id

    def box(self, x, y, w, h, paras=None, fill=None, line=None, geom="rect",
            anchor="t", inset=(0.08, 0.05, 0.08, 0.05), radius=None,
            line_w=1.0):
        sid = self._next_id()
        if radius is not None and geom == "roundRect":
            geom_xml = ('<a:prstGeom prst="roundRect"><a:avLst>'
                        '<a:gd name="adj" fmla="val %d"/></a:avLst></a:prstGeom>'
                        % radius)
        else:
            geom_xml = '<a:prstGeom prst="%s"><a:avLst/></a:prstGeom>' % geom
        fill_xml = ('<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % fill
                    if fill else "<a:noFill/>")
        line_xml = ('<a:ln w="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>'
                    % (int(line_w * 12700), line) if line else "<a:ln><a:noFill/></a:ln>")
        paras = paras or [P("", size=10)]
        l, t, r, b = inset
        self.shapes.append(
            '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="Shape %d"/>'
            '<p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            "%s%s%s</p:spPr>"
            '<p:txBody><a:bodyPr wrap="square" lIns="%d" tIns="%d" rIns="%d" bIns="%d" '
            'anchor="%s" rtlCol="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>%s</p:txBody></p:sp>'
            % (sid, sid, emu(x), emu(y), emu(w), emu(h), geom_xml, fill_xml, line_xml,
               emu(l), emu(t), emu(r), emu(b), anchor,
               "".join(para_xml(p) for p in paras)))

    def rect(self, x, y, w, h, fill, geom="rect", radius=None):
        self.box(x, y, w, h, fill=fill, geom=geom, radius=radius, inset=(0, 0, 0, 0))

    def hline(self, x, y, w, color=RULE, weight=1.0):
        sid = self._next_id()
        self.shapes.append(
            '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="%d" name="Line %d"/><p:cNvCxnSpPr/><p:nvPr/>'
            '</p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="0"/></a:xfrm>'
            '<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="%d"><a:solidFill>'
            '<a:srgbClr val="%s"/></a:solidFill></a:ln></p:spPr></p:cxnSp>'
            % (sid, sid, emu(x), emu(y), emu(w), int(weight * 12700), color))

    def table(self, x, y, col_w, rows, row_h, header_fill=NAVY, size=11,
              header_size=11.5, fills=None):
        """rows[0] is the header. Each cell is a str (supports **bold**)."""
        sid = self._next_id()

        def border(tag, color="D0D0D0", w=0.75):
            return ('<a:%s w="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:%s>'
                    % (tag, int(w * 12700), color, tag))

        grid = "".join('<a:gridCol w="%d"/>' % emu(c) for c in col_w)
        trs = []
        for ri, row in enumerate(rows):
            h = row_h[0] if ri == 0 else row_h[1]
            tcs = []
            for ci, cell in enumerate(row):
                if ri == 0:
                    p = P(cell, size=header_size, color=WHITE, bold=True)
                    fill = header_fill
                else:
                    p = P(cell, size=size, color=INK)
                    fill = WHITE if ri % 2 else LIGHT
                    if fills and fills[ri - 1] and ci == 0:
                        fill = fills[ri - 1]
                        p = P(cell, size=size, color=WHITE, bold=True, align="ctr")
                tcs.append(
                    '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>%s</a:txBody>'
                    '<a:tcPr marL="%d" marR="%d" marT="%d" marB="%d" anchor="ctr">'
                    "%s%s%s%s<a:solidFill><a:srgbClr val=\"%s\"/></a:solidFill></a:tcPr></a:tc>"
                    % (para_xml(p), emu(0.06), emu(0.06), emu(0.025), emu(0.025),
                       border("lnL"), border("lnR"), border("lnT"), border("lnB"), fill))
            trs.append('<a:tr h="%d">%s</a:tr>' % (emu(h), "".join(tcs)))
        total_h = row_h[0] + row_h[1] * (len(rows) - 1)
        self.shapes.append(
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="%d" name="Table %d"/>'
            '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/>'
            '</p:nvGraphicFramePr><p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            '<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>%s</a:tblGrid>%s</a:tbl>'
            "</a:graphicData></a:graphic></p:graphicFrame>"
            % (sid, sid, emu(x), emu(y), emu(sum(col_w)), emu(total_h), grid, "".join(trs)))

    def xml(self):
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
            "<a:effectLst/></p:bgPr></p:bg><p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            "%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>"
            % (self.bg, "".join(self.shapes)))


# --------------------------------------------------------------------------
# Slide templates
# --------------------------------------------------------------------------
def add_footer(s, num, total, note=None, dark=False):
    color = "D9D9D9" if dark else GREY
    if not dark:
        s.hline(0.5, 7.02, 12.33, RULE, 0.75)
    s.box(0.5, 7.05, 8.5, 0.32, [P(DECK_SHORT, size=9, color=color)], inset=(0, 0.02, 0, 0))
    right = "%d / %d" % (num, total)
    if note:
        right = note + "     " + right
    s.box(8.0, 7.05, 4.83, 0.32, [P(right, size=9, color=color, align="r")],
          inset=(0, 0.02, 0, 0))


def header(s, title, kicker=None, kicker_color=NAVY):
    if kicker:
        s.box(0.5, 0.32, 12.3, 0.32, [P(kicker.upper(), size=11, color=kicker_color,
                                         bold=True)], inset=(0, 0, 0, 0))
    s.box(0.5, 0.6, 12.33, 0.75, [P(title, size=26, color=NAVY, bold=True)],
          inset=(0, 0, 0, 0), anchor="t")
    s.rect(0.5, 1.33, 1.2, 0.05, kicker_color)


def title_slide(c):
    s = Slide(bg=NAVY)
    s.rect(0, 0, 0.28, SLIDE_H_IN, "2E75B6")
    s.box(0.9, 1.35, 11.6, 0.45, [P(c["kicker"].upper(), size=14, color="9DC3E6",
                                    bold=True)], inset=(0, 0, 0, 0))
    s.box(0.9, 1.85, 11.6, 1.9, [P(c["title"], size=38, color=WHITE, bold=True,
                                   line=95)], inset=(0, 0, 0, 0))
    s.rect(0.9, 3.95, 1.6, 0.06, "9DC3E6")
    s.box(0.9, 4.2, 11.6, 0.9, [P(c["subtitle"], size=18, color="DDE6F2", line=110)],
          inset=(0, 0, 0, 0))
    s.box(0.9, 5.55, 11.6, 0.9, [P(l, size=14, color="BFCDE0") for l in c["meta"]],
          inset=(0, 0, 0, 0))
    return s


def bullets_slide(c, num, total):
    s = Slide()
    header(s, c["title"], c.get("kicker"))
    cols = c["columns"]
    n = len(cols)
    gap = 0.35
    width = (12.33 - gap * (n - 1)) / n
    for i, col in enumerate(cols):
        x = 0.5 + i * (width + gap)
        paras = []
        for heading, items in col:
            paras.append(P(heading, size=17, color=NAVY, bold=True,
                           before=0 if not paras else 12, after=3))
            for it in items:
                lvl = 1 if it.startswith("  ") else 0
                paras.append(P(it.strip(), size=c.get("size", 14), bullet=GREY,
                               level=lvl, after=c.get("after", 4)))
        fill = c.get("fills", [None] * n)[i]
        s.box(x, 1.65, width, 5.2, paras, fill=fill,
              inset=(0.18, 0.12, 0.18, 0.1) if fill else (0, 0, 0, 0))
    add_footer(s, num, total)
    return s


def agenda_slide(c, num, total):
    s = Slide()
    header(s, c["title"], c.get("kicker"))
    y = 1.7
    for i, (label, sub, color) in enumerate(c["items"]):
        s.box(0.5, y, 0.55, 0.55, [P(str(i + 1), size=16, color=WHITE, bold=True,
                                     align="ctr")], fill=color, geom="ellipse",
              anchor="ctr", inset=(0, 0, 0, 0))
        s.box(1.25, y - 0.02, 11.0, 0.62, [P(label, size=17, color=INK, bold=True),
                                           P(sub, size=12, color=GREY)],
              inset=(0, 0, 0, 0), anchor="ctr")
        y += 0.74
    add_footer(s, num, total)
    return s


def overview_slide(c, num, total):
    s = Slide()
    header(s, c["title"], c.get("kicker"))
    rows = [c["header"]] + [r[1:] for r in c["rows"]]
    fills = [THEMES[r[0]]["color"] for r in c["rows"]]
    s.table(0.5, 1.6, c["col_w"], rows, (0.4, 0.425), size=12, header_size=12.5,
            fills=fills)
    legend_x = 0.5
    for key, th in THEMES.items():
        s.rect(legend_x, 6.73, 0.18, 0.18, th["color"])
        s.box(legend_x + 0.24, 6.66, 3.0, 0.32, [P(th["name"], size=10, color=GREY)],
              inset=(0, 0.02, 0, 0), anchor="ctr")
        legend_x += 2.75
    add_footer(s, num, total)
    return s


def section_slide(c, num, total):
    th = THEMES[c["theme"]]
    s = Slide(bg=th["color"])
    s.box(0.9, 1.3, 11.5, 0.45, [P("THEME %s" % c["theme"], size=16, color=WHITE,
                                   bold=True)], inset=(0, 0, 0, 0))
    s.box(0.9, 1.8, 11.5, 1.0, [P(th["name"], size=40, color=WHITE, bold=True)],
          inset=(0, 0, 0, 0))
    s.rect(0.9, 2.95, 1.6, 0.06, WHITE)
    s.box(0.9, 3.2, 11.3, 1.3, [P(c["why"], size=18, color=WHITE, line=110)],
          inset=(0, 0, 0, 0))
    paras = [P("Papers in this section", size=13, color=WHITE, bold=True, after=4)]
    for t in c["papers"]:
        paras.append(P(t, size=14, color=WHITE, bullet=WHITE, after=3))
    s.box(0.9, 4.65, 11.3, 2.2, paras, inset=(0, 0, 0, 0))
    add_footer(s, num, total, dark=True)
    return s


def paper_slide(c, num, total):
    th = THEMES[c["theme"]]
    s = Slide()
    s.box(0.5, 0.3, 8.0, 0.3, [P("THEME %s · %s" % (c["theme"], th["name"].upper()),
                                 size=11, color=th["color"], bold=True)],
          inset=(0, 0, 0, 0))
    s.box(0.5, 0.58, 12.33, 0.8, [P(c["title"], size=c.get("title_size", 24),
                                    color=NAVY, bold=True, line=92)],
          inset=(0, 0, 0, 0), anchor="t")
    s.box(0.5, 1.42, 8.6, 0.42, [P(c["authors"], size=11.5, color=GREY, italic=True)],
          inset=(0, 0, 0, 0), anchor="ctr")
    s.box(9.3, 1.42, 3.53, 0.42, [P(c["venue"], size=12, color=WHITE, bold=True,
                                    align="ctr")],
          fill=th["color"], geom="roundRect", radius=30, anchor="ctr",
          inset=(0.05, 0, 0.05, 0))
    s.hline(0.5, 1.98, 12.33, RULE, 0.75)

    paras = []
    for heading, items in (("Problem", c["problem"]), ("Approach", c["approach"]),
                           ("Evidence", c["evidence"])):
        paras.append(P(heading, size=15.5, color=th["color"], bold=True,
                       before=0 if not paras else 9, after=2))
        for it in items:
            paras.append(P(it, size=14, bullet=th["color"], after=4))
    s.box(0.5, 2.1, 7.85, 4.85, paras, inset=(0, 0, 0, 0))

    contrib = [P("Key contributions", size=15.5, color=th["color"], bold=True, after=4)]
    for it in c["contribution"]:
        contrib.append(P(it, size=13.5, bullet=th["color"], after=5))
    s.box(8.6, 2.1, 4.23, 2.95, contrib, fill=th["tint"], geom="roundRect", radius=5,
          inset=(0.18, 0.14, 0.18, 0.1))

    crit = [P("Critical view", size=14, color=GREY, bold=True, after=3)]
    for it in c["critique"]:
        crit.append(P(it, size=12.5, color=INK, bullet=GREY, after=3))
    s.box(8.6, 5.17, 4.23, 1.78, crit, fill=LIGHT, geom="roundRect", radius=5,
          inset=(0.18, 0.1, 0.18, 0.08))
    add_footer(s, num, total, note=c["ref"])
    return s


def cards_slide(c, num, total):
    s = Slide()
    header(s, c["title"], c.get("kicker"))
    cards = c["cards"]
    per_row = c.get("per_row", 3)
    gap = 0.25
    w = (12.33 - gap * (per_row - 1)) / per_row
    rows = (len(cards) + per_row - 1) // per_row
    h = c.get("card_h", (5.2 - gap * (rows - 1)) / rows)
    for i, card in enumerate(cards):
        r, k = divmod(i, per_row)
        items_in_row = min(per_row, len(cards) - r * per_row)
        offset = (12.33 - (items_in_row * w + (items_in_row - 1) * gap)) / 2
        x = 0.5 + offset + k * (w + gap)
        y = 1.65 + r * (h + gap)
        color = card.get("color", NAVY)
        s.rect(x, y, w, 0.07, color)
        paras = [P(card["title"], size=c.get("title_size", 14.5), color=color,
                   bold=True, after=4)]
        for it in card["body"]:
            paras.append(P(it, size=c.get("size", 12), bullet=color, after=3))
        if card.get("foot"):
            paras.append(P(card["foot"], size=12, color=GREY, italic=True, before=4))
        s.box(x, y + 0.07, w, h - 0.07, paras, fill=LIGHT,
              inset=(0.16, 0.12, 0.16, 0.08))
    if c.get("note"):
        s.box(0.5, 6.6, 12.33, 0.4, [P(c["note"], size=12, color=GREY, italic=True)],
              inset=(0, 0, 0, 0), anchor="ctr")
    add_footer(s, num, total)
    return s


def references_slide(c, num, total):
    s = Slide()
    header(s, c["title"], c.get("kicker"))
    paras = []
    for i, ref in enumerate(c["refs"], start=c.get("start", 1)):
        paras.append(P("[%d] %s" % (i, ref), size=c.get("size", 10.5), color=INK, after=7))
    s.box(0.5, 1.6, 12.33, 5.35, paras, inset=(0, 0, 0, 0))
    add_footer(s, num, total)
    return s


BUILDERS = {
    "bullets": bullets_slide,
    "agenda": agenda_slide,
    "overview": overview_slide,
    "section": section_slide,
    "paper": paper_slide,
    "cards": cards_slide,
    "references": references_slide,
}

# --------------------------------------------------------------------------
# CONTENT
# --------------------------------------------------------------------------
A, B, C, D = (THEMES[k]["color"] for k in "ABCD")

PAPERS = [
    # ---------------- Theme A: scalable deep RL ----------------
    dict(
        theme="A", key="stopreg",
        title="Stop Regressing: Training Value Functions via Classification for Scalable Deep RL",
        short="Stop Regressing (HL-Gauss)",
        authors="J. Farebrother, J. Orbay, Q. Vuong, A. A. Taïga, Y. Chebotar, T. Xiao, A. Irpan, "
                "S. Levine, P. S. Castro, A. Faust, A. Kumar, R. Agarwal (Google DeepMind / Mila)",
        venue="ICML 2024 · PMLR 235",
        ref="arXiv:2403.03950",
        problem=[
            "Value functions are trained by **MSE regression** onto bootstrapped TD targets; "
            "unlike supervised learning, value-based RL has **scaled poorly** to large networks.",
        ],
        approach=[
            "Recast value prediction as **classification**: project each scalar target onto a "
            "categorical distribution over fixed bins and minimise **cross-entropy**.",
            "**HL-Gauss**: target histogram obtained by Gaussian smoothing of the scalar target; "
            "compared against Two-Hot and C51-style distributional targets.",
        ],
        evidence=[
            "Gains on single-task Atari, multi-task Atari with large ResNets, Q-Transformer robotic "
            "manipulation, chess without search, and a Transformer Wordle agent.",
            "HL-Gauss is the strongest categorical variant; ablations attribute part of the benefit "
            "to robustness against **noisy targets and non-stationarity**.",
        ],
        contribution=[
            "A **drop-in loss change** at negligible cost that makes value-based RL scale with model size.",
            "Re-interprets much of the success of distributional RL as an **optimisation / loss-function** effect.",
            "Bridges RL training practice with the cross-entropy recipe that made supervised scaling work.",
        ],
        critique=[
            "Needs a pre-specified value range and bin width (σ/bin ratio is a new hyper-parameter).",
            "Explanation is largely empirical; no formal account of why classification helps TD.",
        ],
        row=("ICML 2024", "Cross-entropy (HL-Gauss) value loss makes value-based RL scale"),
    ),
    dict(
        theme="A", key="simba",
        title="SimBa: Simplicity Bias for Scaling Up Parameters in Deep Reinforcement Learning",
        short="SimBa",
        authors="H. Lee, D. Hwang, D. Kim, H. Kim, J. J. Tai, K. Subramanian, P. R. Wurman, J. Choo, "
                "P. Stone, T. Seno (KAIST / Sony AI / UT Austin)",
        venue="ICLR 2025 · Spotlight",
        ref="arXiv:2410.09754",
        problem=[
            "Simply enlarging networks in deep RL often **hurts** sample efficiency (overfitting, "
            "instability), so most agents still use small MLPs.",
        ],
        approach=[
            "Architecture that injects a **simplicity bias**, borrowed from scaled vision/language models:",
            "(i) running-statistics **observation normalisation**; (ii) **residual feed-forward blocks** "
            "giving a linear path from input to output; (iii) **LayerNorm** to control feature magnitudes.",
        ],
        evidence=[
            "Scaling parameters with SimBa consistently improves sample efficiency for off-policy, "
            "on-policy and unsupervised RL algorithms.",
            "SAC + SimBa alone matches or surpasses state-of-the-art methods on **DMC, MyoSuite and "
            "HumanoidBench** with high computational efficiency.",
            "Width scaling beats depth scaling; scaling the **critic** matters more than the actor.",
        ],
        contribution=[
            "Identifies **architecture**, not a new algorithm, as the lever that unlocks parameter scaling.",
            "Uses measured simplicity bias as a diagnostic for when larger RL networks will help.",
            "A plug-in backbone adopted by later work (e.g. SimbaV2, hyperspherical normalisation).",
        ],
        critique=[
            "Evaluated mainly on proprioceptive continuous control; pixel-based settings less explored.",
            "Gains from depth were limited here — contrast with the 1000-layer result (next slides).",
        ],
        row=("ICLR 2025 (Spotlight)", "Normalisation + residual MLP backbone lets RL networks grow"),
    ),
    dict(
        theme="A", key="pqn",
        title="Simplifying Deep Temporal Difference Learning (PQN)",
        short="PQN",
        authors="M. Gallici, M. Fellows, B. Ellis, B. Pou, I. Masmitja, J. N. Foerster, M. Martin "
                "(UPC Barcelona / University of Oxford)",
        venue="ICLR 2025",
        ref="arXiv:2407.04811",
        problem=[
            "Off-policy deep TD (e.g. DQN) needs **replay buffers and target networks** for "
            "stability — memory-heavy, slow, and a poor fit for GPU-vectorised environments; "
            "PPO has become the default instead.",
        ],
        approach=[
            "Theoretical analysis of **LayerNorm / BatchNorm in TD learning** shows normalisation "
            "(with regularisation) can stabilise TD without a target network.",
            "**PQN (Parallelised Q-Network)**: return to Watkins-style online Q-learning, replace the "
            "replay buffer with many parallel environments, and use **λ-returns**.",
        ],
        evidence=[
            "Competitive with state-of-the-art methods in **significantly less wall-clock time**.",
            "Works across single-agent and multi-agent (VDN-style) benchmarks and is compatible with "
            "recurrent networks and pure-GPU training pipelines.",
        ],
        contribution=[
            "Re-establishes **off-policy Q-learning as a viable alternative to PPO** in the GPU era.",
            "Supplies a **theoretical rationale** for normalisation as a TD stabiliser, removing two "
            "classic 'tricks' of deep RL.",
            "Simple implementation with few hyper-parameters (open JAX code).",
        ],
        critique=[
            "Theory covers limiting/linearised regimes; guarantees for finite deep nets are partial.",
            "Benefit depends on cheap, vectorised simulators; less clear for slow or real-world data.",
        ],
        row=("ICLR 2025", "Normalised Q-learning without replay buffer or target network"),
    ),
    dict(
        theme="A", key="1000layer",
        title="1000 Layer Networks for Self-Supervised RL: Scaling Depth Can Enable New "
              "Goal-Reaching Capabilities",
        short="1000-Layer Networks for Self-Supervised RL",
        title_size=22,
        authors="K. Wang, I. Javali, M. Bortkiewicz, T. Trzciński, B. Eysenbach "
                "(Princeton University / Warsaw University of Technology)",
        venue="NeurIPS 2025 · Best Paper",
        ref="arXiv:2503.14858",
        problem=[
            "RL agents typically use networks of only **2–5 layers**; depth scaling, central to "
            "vision and language, has rarely paid off in RL.",
        ],
        approach=[
            "**Self-supervised, goal-conditioned contrastive RL (CRL)**: no rewards and no "
            "demonstrations — the agent explores and learns to reach commanded goals.",
            "Make very deep nets trainable with **residual connections, LayerNorm and Swish**; scale "
            "depth up to **1024 layers** on GPU-accelerated JAX environments.",
        ],
        evidence=[
            "**2× – 50×** improvement over shallow CRL on simulated locomotion and manipulation; "
            "outperforms other goal-conditioned baselines.",
            "Performance rises in jumps at critical depths, accompanied by **qualitatively new "
            "behaviours**; depth also lets the method benefit from larger batches.",
        ],
        contribution=[
            "First convincing evidence that **extreme depth scaling works in RL**.",
            "Suggests the **objective** matters: a classification-like contrastive loss scales where "
            "reward-driven TD regression has stalled (cf. Stop Regressing).",
            "Reframes self-supervised exploration as a path to scalable RL.",
        ],
        critique=[
            "Large compute per agent; results are in simulated goal-reaching tasks.",
            "Transfer to reward-driven, offline or real-robot settings remains to be shown.",
        ],
        row=("NeurIPS 2025 (Best Paper)", "Depth up to 1024 layers gives 2–50× gains in contrastive RL"),
    ),
    # ---------------- Theme B: offline RL ----------------
    dict(
        theme="B", key="bottleneck",
        title="Is Value Learning Really the Main Bottleneck in Offline RL?",
        short="Offline-RL Bottlenecks",
        authors="S. Park, K. Frans, S. Levine, A. Kumar (UC Berkeley / Carnegie Mellon University)",
        venue="NeurIPS 2024",
        ref="arXiv:2406.09329",
        problem=[
            "Offline RL research largely assumes that **value-function accuracy** is the limiting "
            "factor. Is it?",
        ],
        approach=[
            "Systematic empirical study decomposing offline RL into **(1) value learning, "
            "(2) policy extraction, (3) policy generalisation**.",
            "Data-scaling analysis: vary the amount of data for value vs. policy learning separately "
            "to see which component bounds performance.",
        ],
        evidence=[
            "The **policy-extraction** objective often matters more than the value objective: "
            "behaviour-constrained policy gradient (**DDPG+BC**) beats value-weighted BC (**AWR**), "
            "which fails to exploit the learned value function.",
            "A major remaining bottleneck is **policy generalisation to test-time states** outside "
            "the data support; test-time policy-improvement techniques help.",
        ],
        contribution=[
            "Re-diagnoses the bottleneck of offline RL: **policy learning, not value learning**.",
            "Gives an actionable recipe: diverse data for the value function + DDPG+BC-style "
            "extraction (+ test-time improvement).",
            "Shifts the research agenda toward policy extraction and generalisation.",
        ],
        critique=[
            "Purely empirical; conclusions tied to the benchmark suites studied.",
            "Does not explain theoretically why AWR under-uses the value function.",
        ],
        row=("NeurIPS 2024", "Policy extraction & generalisation, not value accuracy, limit offline RL"),
    ),
    dict(
        theme="B", key="fql",
        title="Flow Q-Learning",
        short="Flow Q-Learning (FQL)",
        authors="S. Park, Q. Li, S. Levine (UC Berkeley)",
        venue="ICML 2025 · PMLR 267",
        ref="arXiv:2502.02538",
        problem=[
            "Expressive **diffusion / flow policies** capture multimodal offline data, but optimising "
            "them with RL requires unstable **back-propagation through the iterative sampler** and "
            "slow multi-step inference.",
        ],
        approach=[
            "Train a **flow-matching behaviour-cloning policy** on the data.",
            "Separately train a **one-step policy** that maximises Q while being **distilled** "
            "toward the flow policy's actions — no recursive backprop, one-step action generation "
            "at test time.",
        ],
        evidence=[
            "State-of-the-art results on many challenging simulated robotic **navigation and "
            "manipulation** tasks (OGBench, D4RL), from state and pixel inputs.",
            "Also effective for offline-to-online fine-tuning.",
        ],
        contribution=[
            "A **simple and stable recipe** for using generative policies in value-based offline RL.",
            "Directly applies the previous paper's lesson (DDPG+BC-style extraction) to expressive "
            "policy classes.",
            "Rapidly adopted as a standard baseline in 2025–26 offline-RL work.",
        ],
        critique=[
            "Still behaviour-regularised; the regularisation weight needs per-task tuning.",
            "One-step distillation may lose some of the flow policy's expressivity.",
        ],
        row=("ICML 2025", "One-step policy distilled from a flow policy, trained to maximise Q"),
    ),
    dict(
        theme="B", key="horizon",
        title="Horizon Reduction Makes RL Scalable",
        short="Horizon Reduction (SHARSA)",
        authors="S. Park, K. Frans, D. Mann, B. Eysenbach, A. Kumar, S. Levine "
                "(UC Berkeley / Princeton / Carnegie Mellon University)",
        venue="NeurIPS 2025 · Spotlight",
        ref="arXiv:2506.04168",
        problem=[
            "Does offline RL **scale with data** the way supervised learning does? Tested with "
            "datasets of up to **1B transitions** (≈1000× typical sizes).",
        ],
        approach=[
            "Show that standard offline RL methods **saturate** far below optimal on complex, "
            "long-horizon tasks; hypothesise the **horizon** (bias accumulation in TD) is the cause.",
            "Study horizon-reduction techniques for the **value** (n-step returns) and the "
            "**policy** (hierarchical / sub-goal policies); propose **SHARSA**, a minimal method "
            "that reduces both.",
        ],
        evidence=[
            "Horizon reduction substantially improves scaling; SHARSA has the best asymptotic "
            "performance and scaling among the evaluated methods.",
            "Value-horizon reduction is key on humanoid-maze; policy-horizon reduction is key on "
            "tasks with long, complex action sequences (cube-octuple).",
        ],
        contribution=[
            "Evidence that **more data alone does not fix offline RL**; the horizon is a primary "
            "scaling bottleneck.",
            "Moves the scaling debate from model size to **temporal structure**.",
            "Provides large-scale datasets and a minimal, reproducible baseline.",
        ],
        critique=[
            "Even at 1B transitions no method solves every task — the problem is not closed.",
            "Results on simulated OGBench-style domains; real-world long-horizon data untested.",
        ],
        row=("NeurIPS 2025 (Spotlight)", "Long horizons, not data, limit offline-RL scaling; SHARSA"),
    ),
    # ---------------- Theme C: world models ----------------
    dict(
        theme="C", key="genie",
        title="Genie: Generative Interactive Environments",
        short="Genie",
        authors="J. Bruce, M. Dennis, A. Edwards, J. Parker-Holder, Y. Shi, E. Hughes, … , S. Singh, "
                "T. Rocktäschel (Google DeepMind / UCL)",
        venue="ICML 2024 · Best Paper",
        ref="arXiv:2402.15391",
        problem=[
            "Generally capable agents need vast, diverse training environments; hand-building them "
            "does not scale, and Internet videos are abundant but **lack action labels**.",
        ],
        approach=[
            "An **11B-parameter foundation world model** trained **without supervision** on "
            "unlabelled Internet videos of 2D platformer games.",
            "Three components: spatiotemporal **video tokenizer**, **latent action model** "
            "(infers a small discrete action set between frames), autoregressive **dynamics model**.",
        ],
        evidence=[
            "Generates **controllable, playable** environments from a single prompt image "
            "(synthetic images, sketches, photographs), controlled frame-by-frame via latent actions.",
            "Latent actions are consistent across environments and can be used to train agents to "
            "imitate behaviour from **unseen, action-free videos**; also shown on robotics video.",
        ],
        contribution=[
            "Introduces **generative interactive environments** as a new model class.",
            "Shows that action-conditioned world models can be **learned from action-free video** at scale.",
            "Opens a route to effectively unlimited training environments for open-ended RL.",
        ],
        critique=[
            "Low inference frame rate (~1 FPS) and limited long-horizon consistency.",
            "Agent-training benefit demonstrated only in limited settings so far.",
        ],
        row=("ICML 2024 (Best Paper)", "11B world model learns playable environments from action-free video"),
    ),
    dict(
        theme="C", key="diamond",
        title="Diffusion for World Modeling: Visual Details Matter in Atari (DIAMOND)",
        short="DIAMOND",
        authors="E. Alonso, A. Jelley, V. Micheli, A. Kanervisto, A. Storkey, T. Pearce, F. Fleuret "
                "(U. Geneva / U. Edinburgh / Microsoft Research)",
        venue="NeurIPS 2024 · Spotlight",
        ref="arXiv:2405.12399",
        problem=[
            "Most world models (e.g. Dreamer- and IRIS-style) model dynamics in **discrete latent "
            "spaces**; compression may discard **visual details** that matter for control.",
        ],
        approach=[
            "**DIAMOND** (DIffusion As a Model Of eNvironment Dreams): an RL agent trained "
            "**entirely inside a diffusion world model** that operates directly in pixel space.",
            "Careful design choices (EDM formulation) keep long autoregressive rollouts stable "
            "with few denoising steps.",
        ],
        evidence=[
            "Mean human-normalised score **1.46 on Atari 100k** — best reported for agents trained "
            "entirely within a world model at publication time.",
            "The same model runs as an **interactive neural game engine** for Counter-Strike: GO, "
            "trained on recorded gameplay.",
        ],
        contribution=[
            "Establishes **diffusion models as a viable world-model backbone** for RL.",
            "Evidence that **visual fidelity translates into agent performance**.",
            "Open code and models; a bridge between RL and generative video research.",
        ],
        critique=[
            "Higher compute per imagined step than latent-space world models.",
            "Atari 100k is a small, saturating benchmark; short context memory.",
        ],
        row=("NeurIPS 2024 (Spotlight)", "Pixel-space diffusion world model; 1.46 HNS on Atari 100k"),
    ),
    # ---------------- Theme D: RL for LLMs ----------------
    dict(
        theme="D", key="score",
        title="Training Language Models to Self-Correct via Reinforcement Learning (SCoRe)",
        short="SCoRe",
        authors="A. Kumar, V. Zhuang, R. Agarwal, Y. Su, J. D. Co-Reyes, A. Singh, K. Baumli, … , "
                "D. Precup, F. Behbahani, A. Faust (Google DeepMind)",
        venue="ICLR 2025 · Oral",
        ref="arXiv:2409.12917",
        problem=[
            "LLMs are poor at **intrinsic self-correction**. Supervised fine-tuning on offline "
            "correction traces fails: **distribution mismatch** and collapse into minimal, "
            "non-corrective edits.",
        ],
        approach=[
            "**Multi-turn online RL** on entirely **self-generated** data (no external teacher).",
            "Stage I learns an initialisation that improves the second attempt while keeping the "
            "first attempt close to the base model (avoids collapse); Stage II runs multi-turn RL "
            "with a **reward bonus for improving** between attempts.",
        ],
        evidence=[
            "On Gemini 1.0 Pro and 1.5 Flash, state-of-the-art self-correction: improves the base "
            "models' self-correction by **15.6% (MATH)** and **9.1% (HumanEval)**.",
            "Ablations show both stages and the shaping bonus are needed.",
        ],
        contribution=[
            "Shows **on-policy multi-turn RL, not SFT**, is required to learn a meta-behaviour such as self-correction.",
            "Identifies **behaviour collapse** as a failure mode and gives a principled remedy.",
            "Early, influential template for multi-turn RL post-training.",
        ],
        critique=[
            "Two-attempt setting only; longer correction chains untested.",
            "Built on proprietary models — independent reproduction is difficult.",
        ],
        row=("ICLR 2025 (Oral)", "Two-stage multi-turn RL teaches LLMs to self-correct"),
    ),
    dict(
        theme="D", key="limitrlvr",
        title="Does Reinforcement Learning Really Incentivize Reasoning Capacity in LLMs "
              "Beyond the Base Model?",
        short="Limits of RLVR",
        title_size=22,
        authors="Y. Yue, Z. Chen, R. Lu, A. Zhao, Z. Wang, Y. Yue, S. Song, G. Huang (Tsinghua University)",
        venue="NeurIPS 2025 · Best Paper Runner-up",
        ref="arXiv:2504.13837",
        problem=[
            "Does **RL with verifiable rewards (RLVR)** give LLMs genuinely new reasoning ability, or "
            "re-weight what the base model can already do?",
        ],
        approach=[
            "Measure the reasoning **capability boundary** with **pass@k at large k**, across model "
            "families, RL algorithms, and math, coding and visual-reasoning benchmarks.",
            "Coverage and perplexity analyses of whether RLVR solutions lie inside the base model's "
            "sampling distribution.",
        ],
        evidence=[
            "RLVR models win at small k (e.g. pass@1), but **base models overtake them at large k** "
            "(tens to hundreds of samples), consistently across families.",
            "RLVR reasoning paths are **already in the base distribution**; the boundary narrows "
            "with training. Six popular RLVR algorithms perform similarly and fall well short of the "
            "base-model upper bound; **distillation can expand** the boundary.",
        ],
        contribution=[
            "Reframes current RLVR as **improving sampling efficiency**, not capacity.",
            "Introduces a simple, reusable **measurement protocol** (large-k pass@k + coverage).",
            "Motivates research on **exploration** for LLM RL.",
        ],
        critique=[
            "Conclusions are tied to current RL scales and base models; follow-up work argues "
            "prolonged RL can expand the boundary — still debated.",
            "Large-k pass@k can reward lucky guesses on some tasks.",
        ],
        row=("NeurIPS 2025 (Best Paper Runner-up)", "RLVR sharpens sampling but does not widen the reasoning boundary"),
    ),
]

SECTIONS = {
    "A": dict(
        why="Deep RL long resisted the 'bigger model, better result' trend of vision and language. "
            "Four papers show that the right loss, normalisation and objective make RL networks "
            "scale — and can make algorithms simpler at the same time.",
    ),
    "B": dict(
        why="Learning from fixed datasets is essential where interaction is costly (robotics, "
            "healthcare). Recent work re-diagnoses why offline RL under-performs and how to make it "
            "scale with data.",
    ),
    "C": dict(
        why="Generative models are entering the RL loop as learned simulators: from playable "
            "environments learned from video to pixel-accurate diffusion world models used for "
            "agent training.",
    ),
    "D": dict(
        why="RL is now the engine of LLM post-training (reasoning, self-correction). The research "
            "questions are which behaviours RL can teach — and whether it creates new capabilities "
            "at all.",
    ),
}

REFERENCES = [
    "J. Farebrother et al. Stop Regressing: Training Value Functions via Classification for Scalable "
    "Deep RL. ICML 2024, PMLR 235:13049–13071. arXiv:2403.03950.",
    "H. Lee et al. SimBa: Simplicity Bias for Scaling Up Parameters in Deep Reinforcement Learning. "
    "ICLR 2025 (Spotlight). arXiv:2410.09754.",
    "M. Gallici, M. Fellows, B. Ellis, B. Pou, I. Masmitja, J. N. Foerster, M. Martin. Simplifying Deep "
    "Temporal Difference Learning. ICLR 2025. arXiv:2407.04811.",
    "K. Wang, I. Javali, M. Bortkiewicz, T. Trzciński, B. Eysenbach. 1000 Layer Networks for "
    "Self-Supervised RL: Scaling Depth Can Enable New Goal-Reaching Capabilities. NeurIPS 2025 "
    "(Best Paper). arXiv:2503.14858.",
    "S. Park, K. Frans, S. Levine, A. Kumar. Is Value Learning Really the Main Bottleneck in Offline RL? "
    "NeurIPS 2024. arXiv:2406.09329.",
    "S. Park, Q. Li, S. Levine. Flow Q-Learning. ICML 2025, PMLR 267:48104–48127. arXiv:2502.02538.",
    "S. Park, K. Frans, D. Mann, B. Eysenbach, A. Kumar, S. Levine. Horizon Reduction Makes RL Scalable. "
    "NeurIPS 2025 (Spotlight). arXiv:2506.04168.",
    "J. Bruce, M. Dennis, A. Edwards, J. Parker-Holder, et al. Genie: Generative Interactive "
    "Environments. ICML 2024 (Best Paper). arXiv:2402.15391.",
    "E. Alonso, A. Jelley, V. Micheli, A. Kanervisto, A. Storkey, T. Pearce, F. Fleuret. Diffusion for "
    "World Modeling: Visual Details Matter in Atari. NeurIPS 2024 (Spotlight). arXiv:2405.12399.",
    "A. Kumar, V. Zhuang, R. Agarwal, et al. Training Language Models to Self-Correct via Reinforcement "
    "Learning. ICLR 2025 (Oral). arXiv:2409.12917.",
    "Y. Yue, Z. Chen, R. Lu, A. Zhao, Z. Wang, Y. Yue, S. Song, G. Huang. Does Reinforcement Learning "
    "Really Incentivize Reasoning Capacity in LLMs Beyond the Base Model? NeurIPS 2025 (Best Paper "
    "Runner-up). arXiv:2504.13837.",
]

REFERENCES_2026 = [
    "M. Taufeeque, S. Heimersheim, A. Gleave, C. Cundy. The Obfuscation Atlas: Mapping Where Honesty "
    "Emerges in RLVR with Deception Probes. ICML 2026, Outstanding Paper Honorable Mention.",
    "V. Mnih, A. P. Badia, M. Mirza, A. Graves, T. Lillicrap, T. Harley, D. Silver, K. Kavukcuoglu. "
    "Asynchronous Methods for Deep Reinforcement Learning. ICML 2016 — ICML 2026 Test of Time Award.",
    "T. P. Lillicrap, J. J. Hunt, A. Pritzel, N. Heess, T. Erez, Y. Tassa, D. Silver, D. Wierstra. "
    "Continuous Control with Deep Reinforcement Learning. ICLR 2016 — ICLR 2026 Test of Time Award.",
    "Venue/award sources: proceedings.mlr.press (PMLR 235, 267); proceedings.neurips.cc (2024, 2025); "
    "openreview.net; icml.cc/virtual/2024/awards_detail; neurips.cc/virtual/2025/awards_detail; "
    "blog.icml.cc/2026/07/05/announcing-the-icml-2026-awards; "
    "blog.iclr.cc/2026/04/22/announcing-the-test-of-time-awards-from-iclr-2016.",
]


def build_content():
    slides = []
    slides.append(("title", dict(
        kicker="Literature survey · Reinforcement learning",
        title="Reinforcement Learning at the Frontier: Recent Papers from ICML, NeurIPS and ICLR",
        subtitle="Eleven papers (2024–2025 proceedings, plus 2026 award signals) on scaling, offline "
                 "RL, world models and RL for language models",
        meta=["Prepared for faculty discussion · December 2026",
              "[Presenter name] · [Lab / Department]"],
    )))
    slides.append(("agenda", dict(
        title="Outline",
        items=[
            ("Scope and selection method", "Which venues, years and criteria; what is deliberately left out", NAVY),
            ("Landscape at a glance", "Eleven papers, four themes, one table", NAVY),
            ("Theme A — Scalable deep RL", "Losses, architectures and simplified algorithms that let RL scale", A),
            ("Theme B — Offline RL", "Re-diagnosing the bottlenecks: policy extraction and horizon", B),
            ("Theme C — Generative world models", "Learned environments and diffusion world models", C),
            ("Theme D — RL for large language models", "Self-correction and the limits of RL with verifiable rewards", D),
            ("Synthesis and discussion", "Cross-cutting trends, 2026 signals, open problems, questions", NAVY),
        ],
    )))
    slides.append(("bullets", dict(
        title="Scope and selection method",
        kicker="Methodology",
        size=15.5,
        columns=[
            [("Inclusion criteria", [
                "Main-track papers at **ICML, NeurIPS or ICLR**, 2024–2025 proceedings — the most recent "
                "full cycle with mature uptake signals.",
                "RL is the **core methodological contribution**, not only an application domain.",
                "Recognised by the venue (best paper, oral, spotlight) and/or rapidly adopted as a baseline.",
                "Jointly cover **distinct research directions** rather than variants of one idea.",
            ]),
             ("Verification", [
                 "Venue and award status checked against PMLR / NeurIPS proceedings, OpenReview and "
                 "official award pages.",
                 "Quantitative claims are those reported by the authors; no re-implementation.",
             ])],
            [("Corpus", [
                "**11 papers**: ICML ×3, NeurIPS ×5, ICLR ×3 · 2024 ×4, 2025 ×7.",
                "Recognition: **2 Best Papers** (ICML'24, NeurIPS'25), 1 Best Paper runner-up "
                "(NeurIPS'25), 1 oral, 3 spotlights.",
            ]),
             ("Deliberately out of scope", [
                 "RL theory (regret / sample-complexity bounds), multi-agent and safe RL.",
                 "Robotics-specific venues (CoRL, RSS) and non-archival preprints.",
                 "2026 proceedings: covered only as award 'signals' (one slide), not in depth.",
             ]),
             ("Per-paper slide format", [
                 "Problem → Approach → Evidence, then key contributions and a critical view.",
             ])],
        ],
        fills=[None, LIGHT],
    )))
    slides.append(("overview", dict(
        title="Landscape at a glance",
        kicker="Overview",
        header=["#", "Paper", "Venue (recognition)", "Core contribution"],
        col_w=[0.45, 4.6, 2.75, 4.53],
        rows=[(p["theme"], str(i + 1), p["short"], p["row"][0], p["row"][1])
              for i, p in enumerate(PAPERS)],
    )))
    for theme in "ABCD":
        papers = [p for p in PAPERS if p["theme"] == theme]
        slides.append(("section", dict(
            theme=theme, why=SECTIONS[theme]["why"],
            papers=["%s — %s" % (p["short"], p["venue"]) for p in papers])))
        for p in papers:
            slides.append(("paper", p))
    slides.append(("cards", dict(
        title="Synthesis: five cross-cutting trends",
        kicker="Synthesis",
        per_row=3,
        size=13,
        title_size=15,
        card_h=2.35,
        cards=[
            dict(title="1 · Scaling is about optimisation", color=A, body=[
                "Cross-entropy value losses and **LayerNorm + residual** blocks recur in "
                "Stop Regressing, SimBa, PQN and the 1000-layer work.",
                "Normalisation is becoming deep RL's 'BatchNorm moment'.",
            ], foot="Papers 1–4"),
            dict(title="2 · Less machinery, more scale", color=A, body=[
                "PQN drops replay buffers and target nets; FQL drops back-prop through samplers; "
                "SHARSA is deliberately minimal.",
                "Simplicity pairs with GPU-parallel (JAX) simulation.",
            ], foot="Papers 3, 6, 7"),
            dict(title="3 · Bottlenecks were misdiagnosed", color=B, body=[
                "Offline RL is limited by **policy extraction / generalisation** and by **horizon**, "
                "not just value accuracy.",
                "LLM RLVR is limited by **base-model coverage**.",
            ], foot="Papers 5, 7, 11"),
            dict(title="4 · Generative models enter the RL loop", color=C, body=[
                "As **policies** (flow policies in FQL), as **world models** (DIAMOND) and as "
                "**environment generators** (Genie).",
            ], foot="Papers 6, 8, 9"),
            dict(title="5 · Classification-style objectives scale", color=D, body=[
                "Cross-entropy values and contrastive goal-reaching scale where TD regression stalled.",
                "Our interpretation — a hypothesis to test, not a stated result.",
            ], foot="Papers 1, 4"),
        ],
        note="Recurring methodological message: on-policy / self-generated data and simple, stable "
             "objectives outperform elaborate machinery (SCoRe, PQN, FQL, SHARSA).",
    )))
    slides.append(("cards", dict(
        title="2026 signals from the same venues",
        kicker="Recency check",
        per_row=3,
        size=14.5,
        title_size=16,
        card_h=4.6,
        cards=[
            dict(title="ICML 2026 · Outstanding Paper Honorable Mention", color=D, body=[
                "**The Obfuscation Atlas: Mapping Where Honesty Emerges in RLVR with Deception "
                "Probes** (Taufeeque, Heimersheim, Gleave, Cundy).",
                "Studies RL with verifiable rewards trained against white-box deception detectors.",
                "Signal: the **side-effects of RL post-training** (honesty, obfuscation) are now "
                "award-level research questions.",
            ]),
            dict(title="ICML 2026 · Test of Time Award", color=A, body=[
                "**Asynchronous Methods for Deep RL** (A3C; Mnih et al., ICML 2016).",
                "Parallel actor-learners shaped modern RL practice; the award announcement links "
                "this legacy to RL in today's LLM post-training.",
            ]),
            dict(title="ICLR 2026 · Test of Time Award", color=A, body=[
                "**Continuous Control with Deep RL** (DDPG; Lillicrap et al., ICLR 2016).",
                "Showed deep RL could handle continuous motor control — the lineage behind SAC, "
                "SimBa and today's robot-learning stacks.",
            ]),
        ],
        note="2026 papers are not surveyed in depth here; full ICLR 2026 / ICML 2026 / NeurIPS 2026 "
             "coverage is a natural follow-up to this survey.",
    )))
    slides.append(("cards", dict(
        title="Open problems and research opportunities",
        kicker="Outlook",
        per_row=3,
        size=15,
        title_size=16.5,
        cards=[
            dict(title="Exploration at scale", color=D, body=[
                "RLVR stays inside the base-model boundary; SHARSA still fails some tasks at 1B "
                "transitions. Exploration and long-horizon credit assignment remain binding.",
            ]),
            dict(title="Compute-optimal RL scaling laws", color=A, body=[
                "How to trade width vs. depth, data, update-to-data ratio and batch size? Current "
                "evidence is benchmark-specific.",
            ]),
            dict(title="Transfer of scaling results", color=A, body=[
                "Do depth/width gains in simulated proprioceptive or goal-reaching control carry to "
                "pixels, reward-driven tasks and real robots?",
            ]),
            dict(title="World-model fidelity and evaluation", color=C, body=[
                "Long-horizon consistency, real-time inference, and metrics of usefulness for agent "
                "training rather than visual quality.",
            ]),
            dict(title="Evaluation methodology", color=B, body=[
                "Robust aggregate metrics (IQM, bootstrap CIs), more seeds, large-k pass@k, and "
                "replacements for saturating benchmarks (Atari 100k, D4RL).",
            ]),
        ],
    )))
    slides.append(("bullets", dict(
        title="Questions for discussion",
        kicker="Discussion",
        size=20,
        after=16,
        columns=[[("", [
            "Is the recent 'scaling' of RL networks a genuine algorithmic advance, or a fix for "
            "optimisation pathologies of the TD objective? What experiment would separate the two?",
            "If RLVR mainly sharpens the base model's distribution, what would convincing evidence "
            "of RL-created **new** capabilities look like?",
            "Should offline-RL research shift from value estimation toward policy extraction, "
            "generalisation and horizon reduction?",
            "Are learned world models (Genie, DIAMOND) ready to replace hand-built simulators for "
            "agent training, and what protocol would demonstrate it?",
            "Which of these directions best matches our group's resources (compute, robots, LLM access)?",
        ])]],
    )))
    half = 6
    slides.append(("references", dict(title="References (1/2)", kicker="References",
                                      refs=REFERENCES[:half], size=14.5)))
    slides.append(("references", dict(title="References (2/2)", kicker="References",
                                      refs=REFERENCES[half:] + REFERENCES_2026,
                                      start=half + 1, size=12.5)))
    return slides


# --------------------------------------------------------------------------
# Package parts
# --------------------------------------------------------------------------
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
HDR = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def rels(items):
    body = "".join('<Relationship Id="%s" Type="%s/%s" Target="%s"/>' % (i, REL, t, tg)
                   for i, t, tg in items)
    return (HDR + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
            'relationships">%s</Relationships>' % body)


def content_types(n):
    o = [("/ppt/presentation.xml", "presentationml.presentation.main+xml"),
         ("/ppt/slideMasters/slideMaster1.xml", "presentationml.slideMaster+xml"),
         ("/ppt/slideLayouts/slideLayout1.xml", "presentationml.slideLayout+xml"),
         ("/ppt/theme/theme1.xml", "theme+xml"),
         ("/ppt/presProps.xml", "presentationml.presProps+xml"),
         ("/ppt/viewProps.xml", "presentationml.viewProps+xml"),
         ("/ppt/tableStyles.xml", "presentationml.tableStyles+xml")]
    o += [("/ppt/slides/slide%d.xml" % i, "presentationml.slide+xml") for i in range(1, n + 1)]
    ov = "".join('<Override PartName="%s" ContentType="application/vnd.openxmlformats-'
                 'officedocument.%s"/>' % (p, t) for p, t in o)
    ov += ('<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-'
           'package.core-properties+xml"/><Override PartName="/docProps/app.xml" '
           'ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>')
    return (HDR + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.'
            'relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
            "%s</Types>" % ov)


def presentation_xml(n):
    ids = "".join('<p:sldId id="%d" r:id="rId%d"/>' % (256 + i, 10 + i) for i in range(n))
    return (HDR + '<p:presentation xmlns:a="%s" xmlns:r="%s" xmlns:p="%s" saveSubsetFonts="1">'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            "<p:sldIdLst>%s</p:sldIdLst>"
            '<p:sldSz cx="%d" cy="%d"/><p:notesSz cx="6858000" cy="9144000"/>'
            "<p:defaultTextStyle><a:defPPr><a:defRPr lang=\"en-US\"/></a:defPPr></p:defaultTextStyle>"
            "</p:presentation>" % (NS_A, NS_R, NS_P, ids, SLIDE_W, SLIDE_H))


def presentation_rels(n):
    items = [("rId1", "slideMaster", "slideMasters/slideMaster1.xml"),
             ("rId2", "theme", "theme/theme1.xml"),
             ("rId3", "presProps", "presProps.xml"),
             ("rId4", "viewProps", "viewProps.xml"),
             ("rId5", "tableStyles", "tableStyles.xml")]
    items += [("rId%d" % (10 + i), "slide", "slides/slide%d.xml" % (i + 1)) for i in range(n)]
    return rels(items)


EMPTY_TREE = ('<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/>'
              '</p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
              '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree>')


def lvl_styles(size):
    return "".join('<a:lvl%dpPr><a:defRPr sz="%d"><a:solidFill><a:schemeClr val="tx1"/>'
                   '</a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl%dpPr>'
                   % (i, size, i) for i in range(1, 4))


MASTER = (HDR + '<p:sldMaster xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:cSld><p:bg><p:bgRef idx="1001">'
          '<a:schemeClr val="bg1"/></p:bgRef></p:bg>%s</p:cSld>'
          '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
          'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" '
          'folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/>'
          "</p:sldLayoutIdLst><p:txStyles><p:titleStyle>%s</p:titleStyle><p:bodyStyle>%s"
          "</p:bodyStyle><p:otherStyle>%s</p:otherStyle></p:txStyles></p:sldMaster>"
          % (NS_A, NS_R, NS_P, EMPTY_TREE, lvl_styles(4000), lvl_styles(1800), lvl_styles(1400)))

LAYOUT = (HDR + '<p:sldLayout xmlns:a="%s" xmlns:r="%s" xmlns:p="%s" type="blank" preserve="1">'
          '<p:cSld name="Blank">%s</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
          "</p:sldLayout>" % (NS_A, NS_R, NS_P, EMPTY_TREE))


def _fill(c):
    return '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % c


THEME = (HDR + '<a:theme xmlns:a="%s" name="Survey">'
         '<a:themeElements><a:clrScheme name="Survey">'
         '<a:dk1><a:srgbClr val="222222"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
         '<a:dk2><a:srgbClr val="1F3864"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>'
         '<a:accent1><a:srgbClr val="2E75B6"/></a:accent1><a:accent2><a:srgbClr val="C55A11"/></a:accent2>'
         '<a:accent3><a:srgbClr val="7030A0"/></a:accent3><a:accent4><a:srgbClr val="A50021"/></a:accent4>'
         '<a:accent5><a:srgbClr val="548235"/></a:accent5><a:accent6><a:srgbClr val="7F7F7F"/></a:accent6>'
         '<a:hlink><a:srgbClr val="2E75B6"/></a:hlink><a:folHlink><a:srgbClr val="7030A0"/></a:folHlink>'
         '</a:clrScheme><a:fontScheme name="Survey">'
         '<a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
         '<a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>'
         '</a:fontScheme><a:fmtScheme name="Survey"><a:fillStyleLst>'
         '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
         '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
         '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst>'
         '<a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
         '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
         '<a:ln w="28575"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
         '</a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>'
         '<a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle>'
         '</a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
         '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
         '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
         '</a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>'
         % NS_A)

PRES_PROPS = HDR + '<p:presentationPr xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"/>' % (NS_A, NS_R, NS_P)
VIEW_PROPS = (HDR + '<p:viewPr xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:gridSpacing cx="76200" '
              'cy="76200"/></p:viewPr>' % (NS_A, NS_R, NS_P))
TABLE_STYLES = (HDR + '<a:tblStyleLst xmlns:a="%s" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>'
                % NS_A)

CORE = (HDR + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/'
        'core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/'
        'dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/'
        'XMLSchema-instance"><dc:title>Reinforcement Learning at the Frontier: Recent Papers from ICML, '
        'NeurIPS and ICLR</dc:title><dc:subject>Literature survey of recent reinforcement learning '
        'papers</dc:subject><dc:creator>build_deck.py</dc:creator>'
        '<dcterms:created xsi:type="dcterms:W3CDTF">2026-12-30T00:00:00Z</dcterms:created>'
        '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-12-30T00:00:00Z</dcterms:modified>'
        "</cp:coreProperties>")


def app_xml(n):
    return (HDR + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/'
            'extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/'
            'docPropsVTypes"><Application>Microsoft Office PowerPoint</Application>'
            "<PresentationFormat>Widescreen</PresentationFormat><Slides>%d</Slides></Properties>" % n)


def build(out_path):
    content = build_content()
    total = len(content)
    slides = []
    for i, (kind, c) in enumerate(content, start=1):
        if kind == "title":
            slides.append(title_slide(c))
        else:
            slides.append(BUILDERS[kind](c, i, total))

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types(total))
        z.writestr("_rels/.rels", rels([
            ("rId1", "officeDocument", "ppt/presentation.xml"),
            ("rId2", "metadata/core-properties", "docProps/core.xml"),
            ("rId3", "extended-properties", "docProps/app.xml")]).replace(
            REL + "/metadata/core-properties",
            "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"))
        z.writestr("docProps/core.xml", CORE)
        z.writestr("docProps/app.xml", app_xml(total))
        z.writestr("ppt/presentation.xml", presentation_xml(total))
        z.writestr("ppt/_rels/presentation.xml.rels", presentation_rels(total))
        z.writestr("ppt/presProps.xml", PRES_PROPS)
        z.writestr("ppt/viewProps.xml", VIEW_PROPS)
        z.writestr("ppt/tableStyles.xml", TABLE_STYLES)
        z.writestr("ppt/theme/theme1.xml", THEME)
        z.writestr("ppt/slideMasters/slideMaster1.xml", MASTER)
        z.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", rels([
            ("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"),
            ("rId2", "theme", "../theme/theme1.xml")]))
        z.writestr("ppt/slideLayouts/slideLayout1.xml", LAYOUT)
        z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", rels([
            ("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")]))
        for i, s in enumerate(slides, start=1):
            z.writestr("ppt/slides/slide%d.xml" % i, s.xml())
            z.writestr("ppt/slides/_rels/slide%d.xml.rels" % i, rels([
                ("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml")]))
    return out_path, total


if __name__ == "__main__":
    default = Path(__file__).resolve().parent / "RL_TopVenue_Survey_2024-2026.pptx"
    path, n = build(sys.argv[1] if len(sys.argv) > 1 else default)
    print("wrote %s (%d slides)" % (path, n))
