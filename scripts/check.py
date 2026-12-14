"""python check.py deck.pptx : 出す前の機械チェック。見た目は必ず画像でも確かめる。"""
import re, sys
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE as T

def width(s): return sum(1.0 if ord(c) > 0x2E7F else 0.55 for c in s)

P = Presentation(sys.argv[1]); W, H = P.slide_width, P.slide_height; bad = 0
def say(i, m):
    global bad; bad += 1; print(f"{i:>3}: {m}")
for i, sl in enumerate(P.slides, 1):
    items = [s for s in sl.shapes if s.width]; texts = []
    title = sl.shapes.title.text_frame.text if sl.shapes.title else None
    if title and width(title) > 30: say(i, f"見出しが長い（全角 {width(title):.0f} 字）: {title}")
    if title and re.search(r"(である|です|ます|した|だった|できる|わかる|分かる)。?$", title): say(i, f"見出しが解釈の文になっている。やったことの名前にする: {title}")
    names = [s.name for s in items]
    if title and "結論" not in names and not {"まとめ", "目的", "実験条件"} & set(names) and "アウトライン" not in title: say(i, "図の下の解釈がない")
    pics = sum(s.shape_type in (T.PICTURE, T.CHART) for s in items)
    if pics > 4: say(i, f"図が {pics} 枚。4 枚までに減らす")
    for s in items:
        w, h = (s.height, s.width) if s.rotation % 180 == 90 else (s.width, s.height); cx, cy = s.left + s.width / 2, s.top + s.height / 2
        if cx - w / 2 < -9525 or cy - h / 2 < -9525 or cx + w / 2 > W + 9525 or cy + h / 2 > H + 9525: say(i, f"紙面からはみ出し: {s.name}")
        if not s.has_text_frame or not s.text_frame.text.strip(): continue
        tf = s.text_frame; sz = [r.font.size.pt for p in tf.paragraphs for r in p.runs if r.font.size and r.text.strip()]
        if not sz: continue
        if min(sz) < 16 and s.name != "出典": say(i, f"{min(sz):g} pt は小さい（出典以外は 16 pt 以上）: {tf.text[:30]}")
        if s.name == "出典" and not re.search(r"(19|20)\d\d|doi|in preparation|under review|投稿", tf.text, re.I): say(i, f"出典の欄に文献以外の文がある: {tf.text[:40]}")
        if s.top > H * .88 and s.left < W * .3 and s.name not in ("結論", "ページ番号", "出典"): say(i, f"左下に小さな注釈を置かない: {tf.text[:30]}")
        iw = (s.width - (tf.margin_left or 0) - (tf.margin_right or 0)) / 12700; need = wide = 0
        for p in tf.paragraphs:
            z = max([r.font.size.pt for r in p.runs if r.font.size] or [max(sz)]); n = width("".join(r.text for r in p.runs)) * z; wide = max(wide, n)
            need += max(1, -(-n // max(iw, 1))) * z * 1.2 + (p.space_after.pt if p.space_after else 0)
        rot = s.rotation % 180 == 90
        if not rot and need > s.height / 12700 + 6: say(i, f"文字が枠に入りきらない可能性: {tf.text[:30]}")
        if not rot:  # 枠ではなく、文字が実際に占める範囲を見積もる
            tw, th = min(wide, iw) * 12700, min(need * 12700, s.height); al = int(tf.paragraphs[0].alignment or 1); va = int(tf.vertical_anchor or 1)
            x = s.left + {1: 0, 2: (s.width - tw) / 2, 3: s.width - tw}.get(al, 0); y = s.top + {1: 0, 3: (s.height - th) / 2, 4: s.height - th}.get(va, 0)
            texts.append((x, y, x + tw, y + th, tf.text))
    for a in range(len(texts)):
        for b in texts[a + 1:]:
            A = texts[a]; ox = min(A[2], b[2]) - max(A[0], b[0]); oy = min(A[3], b[3]) - max(A[1], b[1])
            if ox > 60000 and oy > 60000: say(i, f"文字が重なる: 「{A[4][:14]}」と「{b[4][:14]}」")
print("問題なし" if not bad else f"{bad} 件。幅は見積もりなので、画像でも確かめる")
