"""WILLC PPTX skill helper for ウィルク株式会社.

Usage:
    from willc_pptx import Deck
    d = Deck()
    d.cover("タイトル", "サブタイトル")
    d.section("セクション区切り")
    d.bullets("見出し", ["項目1", "項目2"])
    d.twocol("見出し", ["左1","左2"], ["右1","右2"], left_head="左見出し", right_head="右見出し")
    d.save("out.pptx")

The deck is built on top of willc.pptx (WILLCブランドのテンプレ):
- グラデ枠なし（白背景のクリーンなレイアウト）
- 右上に WILLC シンボルロゴ（マスター継承）
- Cover には WILLC フルロゴ (W+WILLC) を下部中央に自動配置
- Cover / Section / Bullets / TwoCol の4レイアウト
- タイトル下線はアクセントイエロー #FFE100
- 黒の太字ブレット、本文はタイトル左端に揃う
- BudouXで日本語の自然な改行
- イントロスライドは無し（毎回ゼロから組み立て）
"""
import os
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt, Inches
from PIL import Image

import budoux

_PARSER = budoux.load_default_japanese_parser()
_TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "willc.pptx")
_LOGO_FULL = os.path.join(os.path.dirname(os.path.abspath(__file__)), "willc_logo_full.png")


def _char_width(c):
    """全角換算の文字幅。日本語フォントで全角表示される記号も1.0扱い。"""
    o = ord(c)
    if (0x3000 <= o <= 0x9FFF) or (0xFF00 <= o <= 0xFFEF):
        return 1.0
    if (0x2010 <= o <= 0x206F) or (0x2190 <= o <= 0x21FF) or (0x25A0 <= o <= 0x25FF) or (0x2600 <= o <= 0x27BF):
        return 1.0
    return 0.55


ORPHAN_MIN_W = 3.0


def jp_wrap(text: str, max_chars: int = 24, orphan_min_w: float = ORPHAN_MIN_W) -> str:
    """BudouXで分かち書きしたうえで、max_chars(全角換算)を超えそうなら折り返す。
    寡婦回避: 末尾行が orphan_min_w 以下なら直前行に吸収する。"""
    out_lines = []
    for raw_line in text.split("\n"):
        if not raw_line:
            out_lines.append("")
            continue
        phrases = _PARSER.parse(raw_line)
        cur, cur_w = "", 0.0
        line_buf = []
        for ph in phrases:
            ph_w = sum(_char_width(c) for c in ph)
            if cur and (cur_w + ph_w) > max_chars:
                line_buf.append(cur)
                cur, cur_w = ph, ph_w
            else:
                cur += ph
                cur_w += ph_w
        if cur:
            line_buf.append(cur)
        while len(line_buf) >= 2:
            last_w = sum(_char_width(c) for c in line_buf[-1])
            if last_w <= orphan_min_w:
                line_buf[-2] = line_buf[-2] + line_buf[-1]
                line_buf.pop()
            else:
                break
        out_lines.extend(line_buf)
    return "\n".join(out_lines)


WRAP = {
    "cover_title": 12,
    "cover_subtitle": 24,
    "section": 16,
    "bullets_title": 22,
    "bullets_body": 28,
    "twocol_title": 22,
    "twocol_head": 16,
    "twocol_body": 16,
}

TWOCOL_HEAD_PT = 28


from lxml import etree


def _strip_bullet(paragraph):
    """段落のpPrからブレットを除去し、ハンギングインデントもクリアする。"""
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("a:buChar", "a:buAutoNum", "a:buFont", "a:buClr", "a:buSzPct", "a:buNone"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    etree.SubElement(pPr, qn("a:buNone"))
    pPr.set("indent", "0")
    pPr.set("marL", "0")


class Deck:
    def __init__(self, template: str = None):
        """WILLCテンプレをロードしてデッキを作る。
        - template: 任意の .pptx をテンプレとして読み込み（全スライド削除）
        - イントロスライドは無し
        """
        path = template or _TEMPLATE
        self.prs = Presentation(path)
        self._layouts = {l.name: l for l in self.prs.slide_master.slide_layouts}
        assert {"Cover", "Section", "Bullets", "TwoCol"}.issubset(self._layouts), \
            f"Template missing layouts: {self._layouts.keys()}"
        self._clear(preserve=0)

    def _clear(self, preserve: int = 0):
        sldIdLst = self.prs.slides._sldIdLst
        slides = list(sldIdLst)
        for s in slides[preserve:]:
            rId = s.get(qn("r:id"))
            self.prs.part.drop_rel(rId)
            sldIdLst.remove(s)

    @staticmethod
    def _ph(slide, idx):
        for ph in slide.placeholders:
            if ph.placeholder_format.idx == idx:
                return ph
        return None

    @staticmethod
    def _set(ph, text):
        tf = ph.text_frame
        lines = text.split("\n")
        tf.text = lines[0]
        for line in lines[1:]:
            p = tf.add_paragraph()
            p.text = line

    def cover(self, title: str, subtitle: str = ""):
        """表紙スライドを追加。下部中央に WILLC フルロゴ自動配置。"""
        s = self.prs.slides.add_slide(self._layouts["Cover"])
        self._set(self._ph(s, 0), jp_wrap(title, WRAP["cover_title"]))
        if subtitle:
            self._set(self._ph(s, 1), jp_wrap(subtitle, WRAP["cover_subtitle"]))

        # フルロゴを下部中央に追加（シンボルロゴ高さ1.1"に対し、ワンサイズ小さく0.9"）
        if os.path.exists(_LOGO_FULL):
            with Image.open(_LOGO_FULL) as img:
                full_aspect = img.width / img.height
            FULL_H = 0.9
            full_h = Inches(FULL_H)
            full_w = Inches(FULL_H * full_aspect)
            slide_w = self.prs.slide_width
            full_left = (slide_w - full_w) // 2
            full_top = Inches(6.2)
            s.shapes.add_picture(_LOGO_FULL, full_left, full_top, full_w, full_h)
        return s

    def section(self, title: str):
        s = self.prs.slides.add_slide(self._layouts["Section"])
        self._set(self._ph(s, 0), jp_wrap(title, WRAP["section"]))
        return s

    def bullets(self, title: str, items: list):
        s = self.prs.slides.add_slide(self._layouts["Bullets"])
        self._set(self._ph(s, 0), jp_wrap(title, WRAP["bullets_title"]))
        body = "\n".join(jp_wrap(it, WRAP["bullets_body"]) for it in items)
        self._set(self._ph(s, 1), body)
        return s

    def twocol(self, title: str, left: list, right: list,
               left_head: str = None, right_head: str = None):
        s = self.prs.slides.add_slide(self._layouts["TwoCol"])
        self._set(self._ph(s, 0), jp_wrap(title, WRAP["twocol_title"]))

        left_sub = self._ph(s, 10)
        right_sub = self._ph(s, 11)
        has_sub_ph = left_sub is not None and right_sub is not None

        if has_sub_ph:
            if left_head:
                self._set(left_sub, jp_wrap(left_head, WRAP["twocol_head"]))
            if right_head:
                self._set(right_sub, jp_wrap(right_head, WRAP["twocol_head"]))
            self._fill_col_body(self._ph(s, 1), left)
            self._fill_col_body(self._ph(s, 2), right)
        else:
            self._fill_col(self._ph(s, 1), left_head, left)
            self._fill_col(self._ph(s, 2), right_head, right)
        return s

    @staticmethod
    def _fill_col_body(ph, items):
        tf = ph.text_frame
        body_lines = []
        for it in items:
            body_lines.extend(jp_wrap(it, WRAP["twocol_body"]).split("\n"))
        tf.text = body_lines[0] if body_lines else ""
        for line in body_lines[1:]:
            p = tf.add_paragraph()
            p.text = line

    @staticmethod
    def _fill_col(ph, head, items):
        tf = ph.text_frame
        body_lines = []
        for it in items:
            body_lines.extend(jp_wrap(it, WRAP["twocol_body"]).split("\n"))
        if head:
            head_lines = jp_wrap(head, WRAP["twocol_head"]).split("\n")
            tf.text = head_lines[0]
            _strip_bullet(tf.paragraphs[0])
            for r in tf.paragraphs[0].runs:
                r.font.size = Pt(TWOCOL_HEAD_PT)
            for line in head_lines[1:]:
                p = tf.add_paragraph()
                p.text = line
                _strip_bullet(p)
                for r in p.runs:
                    r.font.size = Pt(TWOCOL_HEAD_PT)
            for line in body_lines:
                p = tf.add_paragraph()
                p.text = line
        else:
            tf.text = body_lines[0] if body_lines else ""
            for line in body_lines[1:]:
                p = tf.add_paragraph()
                p.text = line

    def save(self, path: str):
        self.prs.save(path)
        print(f"Saved: {path} ({len(self.prs.slides)} slides)")
        return path
