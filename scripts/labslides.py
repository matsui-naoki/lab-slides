"""lab-slides: 材料研究の発表スライドを組む部品（python-pptx）。単位はすべてインチ、紙面は 13.333 x 7.5。

文字の略記（どの部品でも使える）
  _{6} 下付き   ^{-3} 上付き   **太字**   ~斜体~   [r:赤] [b:青] [g:緑] [k:灰]   改行は \\n
  記号そのものを書くときは \\~ \\* \\_ \\^ \\[ とする。
"""
import copy, re
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

W, H = 13.333, 7.5
LATIN, EA = "Arial", "Meiryo"
BLACK, WHITE, GRAY, LINE = "000000", "FFFFFF", "7F7F7F", "404040"
RED, BLUE, GREEN, ORANGE = "FF0000", "0033CC", "00863D", "C55A11"
SKY, PALE_BLUE, PALE_GREEN, PALE_YELLOW, PALE_ORANGE, PALE_GRAY = "CDEFFB", "DEEBF7", "E2F0D9", "FFF2CC", "FBE5D6", "EDEDED"
MARK = {"r": RED, "b": BLUE, "g": GREEN, "k": GRAY, "o": ORANGE}

# 配置の決まり。変えるときはここだけ変え、スライドごとには変えない
TITLE = dict(x=0.3, y=0.18, w=9.6, h=0.62, size=28)
BODY_TOP, BODY_BOTTOM = 1.05, 5.95
CONC = dict(x=0.6, y=6.0, w=12.1, h=0.92, size=24)
CITE = dict(x=1.2, y=7.0, w=10.75, h=0.34, size=14)

_TOK = re.compile(r"\\(.)|_\{([^}]*)\}|\^\{([^}]*)\}|(\*\*)|(~)|\[([rbgko]):|(\])|(\n)|([^\\_^*~\[\]\n]+|.)", re.S)


def _rgb(h):
    return RGBColor.from_string(h)


def parse(s):
    """略記 -> [(文字, 書式dict)]。"\\n" は段落の区切り。"""
    out, b, i, col = [], False, False, []
    for m in _TOK.finditer(s):
        esc, sub, sup, bold, ital, c, close, nl, txt = m.groups()
        if bold: b = not b; continue
        if ital: i = not i; continue
        if c: col.append(MARK[c]); continue
        if close and col: col.pop(); continue
        if nl: out.append(("\n", {})); continue
        t = next(v for v in (esc, sub, sup, close, txt) if v is not None)
        base = -25000 if sub is not None else 30000 if sup is not None else 0
        for k, part in enumerate(t.split("~") if base else [t]):  # 添字の中でも ~斜体~ を使える
            if part: out.append((part, dict(bold=b, italic=i ^ bool(k % 2), color=col[-1] if col else None, base=base)))
    return out


def plain(s):
    return "".join(t for t, _ in parse(s))


def _font(run, size, bold, italic, color, base=0):
    f = run.font
    f.size, f.bold, f.italic = Pt(size), bool(bold), bool(italic)
    f.color.rgb = _rgb(color)
    rp = run._r.get_or_add_rPr()
    rp.set("lang", "ja-JP"); rp.set("altLang", "en-US")
    if base: rp.set("baseline", str(base))
    for tag, face in (("a:latin", LATIN), ("a:ea", EA), ("a:cs", LATIN)):
        e = rp.find(qn(tag))
        if e is None: e = rp.makeelement(qn(tag), {}); rp.append(e)
        e.set("typeface", face)


def _put(tf, s, size, bold=False, color=BLACK, align="l", bullet=None, after=0, spacing=1.0):
    p, first = tf.paragraphs[0], True
    def setup(p):
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        p.space_after, p.space_before, p.line_spacing = Pt(after), Pt(0), spacing
        if bullet:
            pp = p._p.get_or_add_pPr(); ind = int(size * 12700 * 1.25)
            pp.set("marL", str(ind)); pp.set("indent", str(-ind))
            e = pp.makeelement(qn("a:buFont"), {"typeface": "Arial"}); pp.append(e)
            e = pp.makeelement(qn("a:buChar"), {"char": bullet}); pp.append(e)
    setup(p)
    for t, o in parse(s):
        if t == "\n": p = tf.add_paragraph(); setup(p); continue
        r = p.add_run(); r.text = t
        _font(r, size, bold or o["bold"], o["italic"], o["color"] or color, o["base"])


def _shadow(shape):
    sp = shape._element.spPr
    sp.append(parse_xml('<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:outerShdw blurRad="38100" dist="38100" dir="2700000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="35000"/></a:srgbClr></a:outerShdw></a:effectLst>'))


class Fig:
    """置いた画像。元画像のピクセル座標で文字・矢印・目隠しを重ねられる。"""
    def __init__(self, s, x, y, w, h, box):
        self.s, self.x, self.y, self.w, self.h, self.box, self.k = s, x, y, w, h, box, w / (box[2] - box[0])
    def X(self, px): return self.x + (px - self.box[0]) * self.k
    def Y(self, py): return self.y + (py - self.box[1]) * self.k
    def mask(self, x1, y1, x2, y2):
        self.s.box(self.X(x1), self.Y(y1), (x2 - x1) * self.k, (y2 - y1) * self.k, fill=WHITE, line=None, name="目隠し")
        return self
    def label(self, px, py, text, size=16, w=3.0, align="l", **o):
        """(px, py) に文字を置く。align が l なら左端、c なら中央、r なら右端を合わせる。縦は中央。"""
        h = size / 72 * 1.5; x = self.X(px) - {"l": 0, "c": w / 2, "r": w}[align]
        self.s.text(text, x, self.Y(py) - h / 2, w, h, size=size, align=align, valign="m", **o); return self
    def frame(self, x1, y1, x2, y2, color=RED):
        self.s.box(self.X(x1), self.Y(y1), (x2 - x1) * self.k, (y2 - y1) * self.k, fill=None, line=color, weight=2, round=0.12, name="注目枠"); return self


class Slide:
    def __init__(self, deck, sl):
        self.deck, self.sl, self.sh = deck, sl, sl.shapes

    # --- 文字 ---
    def text(self, s, x, y, w, h, size=20, bold=False, color=BLACK, align="l", valign="t", fill=None, rotate=0, after=0, spacing=1.0, bullet=None, name=None):
        t = self.sh.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf = t.text_frame
        tf.word_wrap = True; tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[valign]
        _put(tf, s, size, bold, color, align, bullet, after, spacing)
        if fill:
            t.fill.solid(); t.fill.fore_color.rgb = _rgb(fill)
            if fill != WHITE: _shadow(t); tf.margin_left = tf.margin_right = Inches(0.1)
        if rotate: t.rotation = rotate
        t.name = name or "文字: " + plain(s)[:18]
        return t
    def points(self, items, x, y, w, h, size=20, mark="➢", after=8, **o):
        """小見出しつきの短い箇条書き。3 つまで。"""
        return self.text("\n".join(items), x, y, w, h, size=size, bullet=mark, after=after, name="要点", **o)
    def head(self, s, x, y, w, size=20, fill=None, **o):
        """図の上に置く小見出し。図と中心をそろえる。"""
        return self.text(s, x, y, w, 0.42, size=size, bold=True, align="c", valign="m", fill=fill, **o)
    def conclusion(self, s):
        c = CONC; return self.text(s, c["x"], c["y"], c["w"], c["h"], size=c["size"], bold=True, align="c", valign="m", name="結論")
    def cite(self, s):
        c = CITE; return self.text(s, c["x"], c["y"], c["w"], c["h"], size=c["size"], align="r", valign="b", name="出典")
    def note(self, s):
        """見出しの右に置く測定場所や試料の条件。話で触れるものだけ。"""
        return self.text(s, 9.3, 0.24, 3.75, 0.5, size=16, align="r", valign="m", name="条件")
    def speak(self, s):
        self.sl.notes_slide.notes_text_frame.text = s; return self

    # --- 図形 ---
    def box(self, x, y, w, h, fill=None, line=LINE, weight=1.25, round=0, dash=False, shadow=None, text=None, size=18, bold=False, color=BLACK, align="c", valign="m", pad=0.12, name=None):
        """fill をつけると、角の立った四角・枠線なし・箱の右下に影になる。fill なしは枠だけの箱。"""
        if fill and fill != WHITE: line, round, shadow = None, 0, shadow is not False
        s = self.sh.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if round else MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        st = s._element.find(qn("p:style"))
        if st is not None: s._element.remove(st)
        if round: s.adjustments[0] = min(0.5, round / min(w, h))
        if fill: s.fill.solid(); s.fill.fore_color.rgb = _rgb(fill)
        else: s.fill.background()
        if line: s.line.color.rgb = _rgb(line); s.line.width = Pt(weight)
        else: s.line.fill.background()
        if dash: s.line.dash_style = 4
        if shadow: _shadow(s)
        if text is not None:
            tf = s.text_frame; tf.word_wrap = True
            tf.margin_left = tf.margin_right = Inches(pad); tf.margin_top = tf.margin_bottom = Inches(0.04)
            tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[valign]
            _put(tf, text, size, bold, color, align)
        s.name = name or ("枠: " + plain(text)[:18] if text else "枠")
        return s
    def arrow(self, x1, y1, x2, y2, color=BLACK, weight=2, both=False):
        c = self.sh.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        c.line.color.rgb = _rgb(color); c.line.width = Pt(weight); ln = c.line._get_or_add_ln()
        for tag in (["a:headEnd"] if both else []) + ["a:tailEnd"]:
            ln.append(ln.makeelement(qn(tag), {"type": "triangle", "w": "med", "len": "med"}))
        c.name = "矢印"; return c
    def flow(self, x, y, w=0.55, h=0.6, down=False, color="9DC3E6", text=None):
        """図と図をつなぐ太い矢印。"""
        s = self.sh.add_shape(MSO_SHAPE.DOWN_ARROW if down else MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
        st = s._element.find(qn("p:style")); s._element.remove(st)
        s.fill.solid(); s.fill.fore_color.rgb = _rgb(color); s.line.fill.background(); s.name = "流れの矢印"
        if text: self.text(text, x - 0.7, y - 0.62, w + 1.4, 0.6, size=16, bold=True, align="c", valign="b")
        return s
    def image(self, path, x, y, w=None, h=None, crop=None, alt=""):
        """crop=(左, 上, 右, 下) は元画像のピクセル。w か h の片方を決めれば縦横比は保たれる。"""
        iw, ih = Image.open(path).size; b = crop or (0, 0, iw, ih); r = (b[3] - b[1]) / (b[2] - b[0])
        if w is None: w = h / r
        h = w * r
        p = self.sh.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
        p.crop_left, p.crop_top, p.crop_right, p.crop_bottom = b[0] / iw, b[1] / ih, 1 - b[2] / iw, 1 - b[3] / ih
        p._element.nvPicPr.cNvPr.set("descr", alt); p.name = "図: " + (alt[:18] or "画像")
        return Fig(self, x, y, w, h, b)
    def purpose(self, items, y=4.55, h=1.95, title="本研究の目的"):
        """水色の目的の箱。1 回の発表で 1 か所だけ使う。"""
        body = "**" + title + "**\n" + "\n".join(f"  ({i}) {t}" for i, t in enumerate(items, 1))
        s = self.box(0.45, y, 12.43, h, fill=SKY, text=body, size=22, align="l", pad=0.25, name="目的"); return s
    def methods(self, steps, y=1.2, h=5.5, label_w=3.1, size=18):
        """実験条件。[(手法, 条件), ...] を上から順に並べ、間を下向きの矢印でつなぐ。3–5 段。条件は 1 段 2 行まで。"""
        gap = 0.3; rh = (h - gap * (len(steps) - 1)) / len(steps)
        for k, (head, body) in enumerate(steps):
            yy = y + k * (rh + gap)
            self.box(0.6, yy, label_w, rh, fill=PALE_BLUE, text="**" + head + "**", size=20, name="実験条件")
            self.text(body, 0.6 + label_w + 0.3, yy, 12.1 - label_w - 0.3, rh, size=size, valign="m", spacing=1.1, name="実験条件")
            if k < len(steps) - 1: self.flow(0.6 + label_w / 2 - 0.2, yy + rh + 0.05, 0.4, gap - 0.08, down=True)
    def sections(self, secs, x=0.9, y=1.15, w=11.6, h=5.6, size=22):
        """まとめ用。[(下線つき見出し, [行, ...]), ...]"""
        t = self.sh.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf = t.text_frame; tf.word_wrap = True; first = True
        for head, rows in secs:
            for k, row in enumerate(["**" + head + "**"] + rows):
                p = tf.paragraphs[0] if first else tf.add_paragraph(); p.space_before = Pt(0 if first or k else 14); p.space_after = Pt(3); first = False
                for c, o in parse(row):
                    r = p.add_run(); r.text = c; _font(r, size, o["bold"], o["italic"], o["color"] or BLACK, o["base"]); r.font.underline = k == 0 or None
        t.name = "まとめ"; return t

    # --- 表とグラフ ---
    def table(self, rows, x, y, widths, row_h=0.48, size=18, hot=None, align=None):
        """1 行目が見出し。hot は注目する行（1 始まり、見出しを除く）で、赤の太字になる。"""
        g = self.sh.add_table(len(rows), len(widths), Inches(x), Inches(y), Inches(sum(widths)), Inches(row_h * len(rows))); t = g.table; g.name = "表"
        tp = t._tbl.tblPr; tp.set("bandRow", "0"); tp.set("firstRow", "0")
        sid = tp.find(qn("a:tableStyleId")); sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
        for j, v in enumerate(widths): t.columns[j].width = Inches(v)
        hot = [hot] if isinstance(hot, int) else (hot or [])
        for i, row in enumerate(rows):
            t.rows[i].height = Inches(row_h)
            for j, v in enumerate(row):
                c = t.cell(i, j); c.margin_left = c.margin_right = Inches(0.08); c.margin_top = c.margin_bottom = Inches(0.02); c.vertical_anchor = MSO_ANCHOR.MIDDLE
                _put(c.text_frame, v, size, i == 0 or i in hot, RED if i in hot else BLACK, (align or ["l"] + ["c"] * 99)[j] if i else "c")
                if i == 0: c.fill.solid(); c.fill.fore_color.rgb = _rgb(PALE_BLUE)
                else: c.fill.background()
                pr = c._tc.get_or_add_tcPr()
                for tag, wt in (("a:lnT", 1.5 if i == 0 else 0.5), ("a:lnB", 1.5 if i in (0, len(rows) - 1) else 0.5)):
                    ln = parse_xml(f'<{tag} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="{int(wt*12700)}"><a:solidFill><a:srgbClr val="{LINE if wt > 1 else "BFBFBF"}"/></a:solidFill></{tag}>')
                    pr.insert(0 if tag == "a:lnT" else 1, ln)
        return g
    def bars(self, labels, values, x, y, w, h, colors=None, horizontal=False, size=16, lo=None, hi=None, unit=None, fmt="General", axis_title=None, gap=55):
        """PowerPoint で編集できる棒グラフ。labels は略記なしの文字列。値は棒の先に書く。"""
        cd = CategoryChartData(); cd.categories = labels; cd.add_series("値", values)
        gf = self.sh.add_chart(XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), cd); gf.name = "グラフ"; ch = gf.chart
        ch.has_legend = False; ch.has_title = False; ch.font.size = Pt(size); ch.font.name = LATIN; ch.font.color.rgb = _rgb(BLACK)
        tp = ch._chartSpace.find(qn("c:txPr"))
        dr = tp.find(".//" + qn("a:defRPr")); e = dr.makeelement(qn("a:ea"), {"typeface": EA}); dr.append(e)
        ca, va, pl = ch.category_axis, ch.value_axis, ch.plots[0]
        if horizontal: ca.reverse_order = True
        ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW; ca.major_tick_mark = XL_TICK_MARK.NONE; ca.has_major_gridlines = False
        ca.format.line.color.rgb = _rgb(BLACK); va.format.line.color.rgb = _rgb(BLACK); va.has_major_gridlines = False; va.major_tick_mark = XL_TICK_MARK.INSIDE
        if horizontal: va.tick_label_position = XL_TICK_LABEL_POSITION.HIGH
        if lo is not None: va.minimum_scale = lo
        if hi is not None: va.maximum_scale = hi
        if unit: va.major_unit = unit
        if axis_title:
            va.has_title = True; tf = va.axis_title.text_frame; _put(tf, axis_title, size)
        pl.gap_width = gap; pl.has_data_labels = True; dl = pl.data_labels; dl.number_format, dl.number_format_is_linked = fmt, False
        dl.position = XL_LABEL_POSITION.OUTSIDE_END; dl.font.size = Pt(size + 2); dl.font.bold = True
        ser = pl.series[0]; ser.invert_if_negative = False
        for k in range(len(values)):
            f = ser.points[k].format.fill; f.solid(); f.fore_color.rgb = _rgb((colors or [BLUE] * len(values))[k])
        return gf


class Deck:
    """style="plain" は白地に黒の見出しだけ（既定）。style="band" は見出しの後ろに水色の帯を敷く。"""
    def __init__(self, style="plain", title=""):
        self.style = style; P = self.P = Presentation(); P.slide_width, P.slide_height = Inches(W), Inches(H)
        P.core_properties.title = title; P.core_properties.author = ""
        self._base()
    def _base(self):
        P, m = self.P, self.P.slide_master
        keep = [l for l in m.slide_layouts if l.name in ("Title Only", "Blank")]
        for l in list(m.slide_layouts):
            if l not in keep: m.slide_layouts.remove(l)
        self.L = {l.name: l for l in keep}
        for part in m.part.rels.values():
            if part.reltype.endswith("/theme"):
                b = part.target_part; x = b.blob.decode("utf8")
                x = re.sub(r'(<a:(?:major|minor)Font>\s*<a:latin typeface=")[^"]*("[^>]*>\s*<a:ea typeface=")[^"]*"', rf'\g<1>{LATIN}\g<2>{EA}"', x)
                x = re.sub(r'(<a:font script="Jpan" typeface=")[^"]*"', rf'\g<1>{EA}"', x); b._blob = x.encode("utf8")
        for host in [m] + keep:
            for ph in list(host.placeholders):
                if ph.placeholder_format.type == 1 or "Title" in ph.name:
                    ph.left, ph.top, ph.width, ph.height = (Inches(TITLE[k]) for k in "xywh")
                elif host is not m: ph._element.getparent().remove(ph._element)
                else: ph.left, ph.top, ph.width, ph.height = Inches(0.6), Inches(1.1 if "Text" in ph.name else 7.0), Inches(12.1 if "Text" in ph.name else 3), Inches(5.8 if "Text" in ph.name else 0.35)
        if self.style == "band":
            lay = self.L["Title Only"]
            tmp = self.P.slides.add_slide(lay); b = Slide(self, tmp).box(0.2, 0.14, 12.93, 0.7, fill=SKY, name="見出しの帯")
            e = b._element; e.getparent().remove(e); lay.shapes._spTree.insert(2, e)
            ids = P.slides._sldIdLst; rid = ids[0].get(qn("r:id")); P.part.drop_rel(rid); ids.remove(ids[0])
    def _num(self, s):
        t = s.text("0", 12.15, 6.75, 0.95, 0.6, size=32, color=GRAY, align="r", valign="b", name="ページ番号"); p = t.text_frame.paragraphs[0]._p; r = p.find(qn("a:r"))
        f = parse_xml('<a:fld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"/>')
        f.append(copy.deepcopy(r.find(qn("a:rPr")))); tx = parse_xml('<a:t xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'); tx.text = str(len(self.P.slides)); f.append(tx); p.replace(r, f)
    def slide(self, title, conclusion=None, note=None, cite=None):
        sl = self.P.slides.add_slide(self.L["Title Only"]); s = Slide(self, sl); t = sl.shapes.title; tf = t.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0; tf.vertical_anchor = MSO_ANCHOR.MIDDLE; tf.word_wrap = True
        _put(tf, title, TITLE["size"], bold=True)
        if note: s.note(note)
        if conclusion: s.conclusion(conclusion)
        if cite: s.cite(cite)
        self._num(s); return s
    def cover(self, event, title, people, size=36):
        """表紙。左上に会議名と日付、中央に題目、下に氏名と所属。概念図は戻り値の s.image で足す。"""
        sl = self.P.slides.add_slide(self.L["Blank"]); s = Slide(self, sl)
        s.text(event, 0.45, 0.35, 12.4, 0.5, size=22, bold=True); s.text(title, 0.8, 1.55, 11.73, 1.5, size=size, bold=True, align="c", valign="m", name="題目")
        s.text(people, 0.8, 3.3, 11.73, 1.0, size=22, align="c"); return s
    def outline(self, items, active=None, title="アウトライン"):
        """目次。話の切れ目で同じものを出し、active 以外を灰色にする。"""
        s = self.slide(title); n = len(items); y = (H - n * 0.8) / 2
        for k, t in enumerate(items, 1):
            on = active in (None, k); s.text(f"{k}.  {t}", 1.6, y + (k - 1) * 0.8, 10.5, 0.6, size=26, bold=True, color=BLACK if on else "A6A6A6", valign="m")
        return s
    def save(self, path): self.P.save(path)
