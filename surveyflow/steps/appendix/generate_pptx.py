#!/usr/bin/env python3
"""Sinh slide PowerPoint (appendix) từ chart_data.json — theo cách clone template chart.

Thay vì dựng chart từ đầu (cách này không bao giờ khớp được style của template),
module này clone các chart-style template đã trích xuất sẵn và chỉ thay dữ liệu +
text mới vào. Mọi thuộc tính hiển thị — màu, font, value axis bị ẩn, gridlines,
gap width, legend, format data-label — đều được kế thừa nguyên văn từ template,
nên output trông giống hệt temp.pptx.

Có 2 format output (chọn qua ``style`` của generate() / ``--format`` của CLI, hoặc
field ``appendix_format`` của table trong chart_data.json):

- ``"default"`` (mặc định, style công ty): dựng trên slide layout "use_dz" của
  ``appendix_templates/default_template.pptx`` (title/footer/số trang là
  placeholder thật), chart template ở ``chart_templates_default/{bar,donut,stacked}.xml``,
  font Segoe UI, logo Q&Me (trái) + logo khách hàng (phải, mặc định Acecook).
- ``"general"`` (style thuần surveyflow, chỉ dùng khi chỉ định rõ): slide trắng,
  title/Q-label/số trang là textbox tự vẽ, chart template ở
  ``chart_templates/{bar,col,donut,stacked}.xml``, font Arial, không logo.

Các chart style nằm sẵn dạng XML trong thư mục ``chart_templates/`` cạnh module
này (trích xuất từ temp.pptx bằng extract_chart_templates.py), nên generator tự
chứa — KHÔNG cần temp.pptx lúc chạy. Muốn đổi style: sửa temp.pptx trong
PowerPoint rồi chạy lại extract_chart_templates.py.

Vai trò từng chart style:
    bar      bar_clustered, ngang        → chart "Total" bên trái (MA)
    col      col_clustered, dọc          → chart breakdown bên phải / Total dạng cột dọc
    donut    doughnut                    → chart "Total" bên trái (SA≤5)
    stacked  col_percentStacked          → chart breakdown gộp bên phải

API công khai: ``generate()`` (sinh file .pptx) và ``list_groups()`` (liệt kê mọi
table kèm cờ ``is_appendix``). Được gọi bởi pipeline (``run_pipeline.py --appendix``)
hoặc CLI ``surveyflow-pptx`` (hàm ``main()``).

Cách dùng (CLI sau khi pip install surveyflow):
    surveyflow-pptx <chart_data.json> <output.pptx> [options]

Options:
    --templates DIR    Thư mục chart template (mặc định: template bundled trong
                        package — chart_templates/ cho "general",
                        chart_templates_default/ cho "default")
    --list-groups      In JSON mọi table (table_index, sub_title, is_appendix)
                        rồi thoát, không sinh .pptx (khi đó bỏ qua <output.pptx>)
    --table N          CHỈ xuất đúng table_index này, không chia group (mặc định:
                        mọi table có "is_appendix": true, mỗi table là 1 group —
                        xem _select_tables). Không dùng chung với --tables
    --tables a,b       Chỉ xuất tập con các table_index (phải đã is_appendix: true),
                        vẫn chia group như thường. Không dùng chung với --table
    --start-page N     Số trang bắt đầu (mặc định: 1)
    --format F         "general" | "default" — ghi đè appendix_format cho lần chạy này
    --default-pptx P   Ghi đè file .pptx nền của format "default"
    --default-section-label T
                        Ghi đè ô tag góc trên-trái của format "default"
                        (mặc định "PHỤ LỤC"/"APPENDIX" theo field "lang")
    --logo L           "acecook" | "none" | đường dẫn ảnh logo — chỉ cho format "default"
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
import uuid
from pathlib import Path

try:
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
    from pptx.util import Emu, Pt
    from pptx.dml.color import RGBColor
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import qn
    from lxml import etree
except ImportError:
    sys.exit("Missing dependency: pip install python-pptx")


# ── Color palette (text only — chart colors come from the template) ───────────

C_NAVY   = RGBColor(0x1F, 0x4E, 0x79)  # title, section labels, Q-prefix   (#1F4E79)
C_ORANGE = RGBColor(0xED, 0x7D, 0x31)  # footer bar                        (#ED7D31)
C_QDESC  = RGBColor(0x40, 0x40, 0x40)  # Q-label description                (#404040)
C_QBASE  = RGBColor(0x7F, 0x7F, 0x7F)  # (N=XX) and page number            (#7F7F7F)


# ── Appendix format "theme" — general vs default (company-branded) ───────────
#
# Two output formats share every geometry/layout FUNCTION in this module
# (they're written generically in terms of an (l, t, w, h) box + fractions,
# never hardcoded pixel math) — only the per-format constants differ: which
# font renders text, which chart color palette is applied, and what color
# section labels / Mean-NPS text use. Bundling those into one `_Theme` object
# and threading it through as a single `theme=` kwarg (default GENERAL_THEME)
# means every existing call site in the "general" render path needed zero
# changes — only the new "default"-format call sites pass `theme=DEFAULT_THEME`
# explicitly.
#
# NOTE: this company-branded format was originally called "Dzung_team"; the
# user/API-facing name is now "default" (also the new default `style`, see
# generate()) and every internal identifier below (DEFAULT_*, _default_*,
# default_template.pptx, chart_templates_default/) was renamed to match —
# "general" is kept fully working but is no longer auto-selected.
class _Theme:
    """Bộ hằng số hiển thị theo từng format appendix ("general" hoặc "default").

    Hai format dùng chung mọi hàm geometry/layout trong module (viết tổng quát theo
    hộp (l, t, w, h) + tỷ lệ, không hardcode toạ độ) — chỉ khác các hằng số này:
    font chữ, bảng màu chart, màu chữ section label / Mean-NPS. Gom vào 1 object và
    truyền qua 1 kwarg ``theme=`` (mặc định GENERAL_THEME) nên các lời gọi cũ của
    format "general" không cần sửa; chỉ các lời gọi của format "default" truyền
    ``theme=DEFAULT_THEME``. Hai instance có sẵn: GENERAL_THEME, DEFAULT_THEME.

    Attributes
    ----------
    font_name : str hoặc None
        Font chữ; None nghĩa là các helper tự dùng mặc định "Arial".
    chart_palette : list of str
        Bảng màu hex cho chart nhiều series (bar/col breakdown).
    donut_palette : list of str
        Bảng màu hex cho từng slice donut và series của chart stacked đi kèm.
    text_color : pptx.dml.color.RGBColor
        Màu chữ Mean/NPS (giữa donut, trên cột stacked).
    caption_color : pptx.dml.color.RGBColor
        Màu chữ caption "Mean"/"NPS" bên trái hàng nhãn stacked.
    section_font_size : int hoặc float
        Cỡ chữ (pt) của section label ("Total", tên banner group).
    section_color : pptx.dml.color.RGBColor
        Màu chữ section label.
    """
    __slots__ = ("font_name", "chart_palette", "donut_palette", "text_color",
                 "caption_color", "section_font_size", "section_color")

    def __init__(self, *, font_name, chart_palette, donut_palette, text_color,
                 caption_color, section_font_size, section_color):
        """Khởi tạo theme; mọi tham số là keyword-only và bắt buộc.

        Parameters
        ----------
        font_name : str hoặc None
            Font chữ cho text tự vẽ; None → helper dùng "Arial".
        chart_palette : list of str
            Bảng màu hex (không có "#") cho chart nhiều series.
        donut_palette : list of str
            Bảng màu hex cho slice donut / series stacked.
        text_color : pptx.dml.color.RGBColor
            Màu chữ Mean/NPS.
        caption_color : pptx.dml.color.RGBColor
            Màu caption "Mean"/"NPS".
        section_font_size : int hoặc float
            Cỡ chữ (pt) section label.
        section_color : pptx.dml.color.RGBColor
            Màu chữ section label.

        Returns
        -------
        None
        """
        self.font_name = font_name
        self.chart_palette = chart_palette
        self.donut_palette = donut_palette
        self.text_color = text_color
        self.caption_color = caption_color
        self.section_font_size = section_font_size
        self.section_color = section_color


# ── Slide geometry — exact EMU values from temp.pptx ─────────────────────────
SW = Emu(12192000)   # 13.333"
SH = Emu(6858000)    # 7.500"

# Title
TITLE_L, TITLE_T = Emu(502920),  Emu(256032)
TITLE_W, TITLE_H = Emu(8686800), Emu(640080)

# Q-label (bottom)
Q_LABEL_L, Q_LABEL_T = Emu(502920),  Emu(5961888)
Q_LABEL_W, Q_LABEL_H = Emu(11521440), Emu(512064)

# Page number
PAGE_L, PAGE_T = Emu(11365992), Emu(6473952)
PAGE_W, PAGE_H = Emu(457200),   Emu(274320)

# Orange footer bar
FOOTER_L, FOOTER_T = Emu(0), Emu(6711696)
FOOTER_W, FOOTER_H = Emu(12188952), Emu(146304)

# Section label height ("Total", "By age")
SECTION_H = Emu(292608)         # 0.32"
SECTION_TO_CHART = Emu(228600)  # gap from section label top to chart top

# Donut ring (plot area) / legend split, as a fraction of the donut chart's
# own bounding box height — ring on top, legend in the remaining band below
# (legendPos="b" in the template). Explicit c:manualLayout, not left to
# PowerPoint's auto-layout: earlier iterations that pinned only PART of this
# (e.g. legend width but not height) each caused a different regression
# (ring inconsistent size, legend stuck top-left, legend overlapping the
# ring for many-choice questions) — but fixing BOTH the ring's and the
# legend's rectangles together, to a plain even split, avoids overlap by
# construction (they can never both claim the same space) and gives every
# question the same ring size regardless of choice/legend-item count.
# Fixing the legend's HEIGHT (rather than leaving it fully automatic) is
# also what makes PowerPoint spread entries across as many columns as fit
# that height, instead of growing a single tall column of rows.
DONUT_RING_FRAC = 0.70

# Width of the legend's manualLayout box, as a fraction of the donut chart's
# own bounding box width, centered horizontally (x = (1 - w) / 2). When this
# was 1.0 (full chart width), PowerPoint spread each row's entries out to
# fill that whole width, leaving very wide gaps between short entries (e.g.
# only 4-6 items across 45% of the slide). Narrowing the box pulls entries
# closer together; centered so the row still looks balanced under the ring.
DONUT_LEGEND_W_FRAC = 0.70

# Vertical center of the ring, as a fraction of the chart's bounding box
# height — used only to position the Mean/NPS overlay text in
# _add_donut_center_text. Derived directly from DONUT_RING_FRAC since the
# ring's plot-area rectangle now spans exactly [0, DONUT_RING_FRAC].
DONUT_CENTER_Y_FRAC = DONUT_RING_FRAC / 2

# Fraction of the stacked-chart's own allocated height reserved (at the top)
# for the 2-line ("7.2" / "-5.0") Mean/NPS label band above each column —
# the chart itself is shrunk by this much so the two never overlap (see
# _build_stacked).
STACK_MEAN_BAND_FRAC = 0.11

# ── Layout A: donut + 100%-stacked (slide2 in template) ──────────────────────
# Donut / breakdown split = 45% / 55% of the available content width.
DT_MARGIN_L = Emu(548640)
DT_GAP      = Emu(228600)
DT_CONTENT_W = int(SW) - 2 * int(DT_MARGIN_L)
_DT_AVAIL_W  = DT_CONTENT_W - int(DT_GAP)
DT_LEFT_W  = Emu(_DT_AVAIL_W * 45 // 100)
DT_RIGHT_W = Emu(_DT_AVAIL_W - int(DT_LEFT_W))
DT_RIGHT_L = Emu(int(DT_MARGIN_L) + int(DT_LEFT_W) + int(DT_GAP))

DT_TOTAL_L, DT_TOTAL_T = DT_MARGIN_L,  Emu(1143000)
DT_TOTAL_W              = DT_LEFT_W
DT_LEFT_L,  DT_LEFT_T   = DT_MARGIN_L,  Emu(1417320)
DT_LEFT_H               = Emu(4023360)
DT_RIGHT_LBL_L, DT_RIGHT_LBL_T = DT_RIGHT_L, Emu(1143000)
DT_RIGHT_LBL_W                  = DT_RIGHT_W
DT_RIGHT_T = Emu(1417320)
DT_RIGHT_H = Emu(4114800)

# ── Layout B: bar charts with N breakdown groups (slide1 in template) ─────────
# Total 40% / Sub-group 60% of content width
BR_TOTAL_L, BR_TOTAL_T = Emu(502920),  Emu(1097280)
BR_TOTAL_W              = Emu(4489704)
BR_LEFT_L,  BR_LEFT_T   = Emu(457200),  Emu(1371600)
BR_LEFT_W,  BR_LEFT_H   = Emu(4535424), Emu(4297680)
BR_RIGHT_LBL_L = Emu(5266944)   # x of right section labels
BR_RIGHT_LBL_W = Emu(6528816)   # width of right section labels
BR_RIGHT_L     = Emu(5221224)   # x of right charts
BR_RIGHT_W     = Emu(6574536)   # width of right charts
BR_RIGHT_FIRST_T = Emu(1097280)  # y of first right section label
BR_RIGHT_BOTTOM  = Emu(5715000)  # bottom of last right chart

# Max breakdown groups shown per slide (Layout B right side)
MAX_GROUPS_PER_SLIDE = 2

# Max stacked-chart breakdown COLUMNS shown per slide for donut_stacked
# (e.g. all banner groups combined can add up to 10+ columns — Area(4) +
# Gender(2) + Age(3) + HHI(4) = 13). Split across continuation slides,
# packing whole banner groups (never splitting one group's columns across
# two slides) — the Total donut is re-rendered identically on every
# continuation slide, only the stack's columns differ.
STACK_MAX_COLS_PER_SLIDE = 10

# ── Layout C: MA bar_horizontal — Total + up to 2 breakdowns, 3 equal columns ─
BH_GAP      = Emu(182880)   # gap between columns (0.2")
BH_MARGIN_L = Emu(457200)   # left margin (mirrors right margin)
BH_COL_W    = Emu((int(SW) - 2 * int(BH_MARGIN_L) - 2 * int(BH_GAP)) // 3)
BH_LBL_T    = Emu(1097280)
BH_CHART_T  = Emu(1371600)
BH_CHART_H  = Emu(4297680)

# Minimum Total-based percent for a choice to appear in an MA cross-tab chart —
# only applied when the question has at least MA_CROSSTAB_MIN_ITEMS choices;
# below that, cross-tab charts just hide 0% items like the Total chart does.
MA_CROSSTAB_MIN_PCT   = 0.10
MA_CROSSTAB_MIN_ITEMS = 6
MA_CROSSTAB_NOTE = (
    f"Note: cross-tab charts only show choices ≥{int(MA_CROSSTAB_MIN_PCT * 100)}% "
    f"of Total (applies to questions with {MA_CROSSTAB_MIN_ITEMS}+ choices)."
)


def _bh_col_l(i: int) -> Emu:
    """Toạ độ x mép trái của cột thứ i (đếm từ 0) trong Layout C (3 cột bằng nhau) của format "general".

    Parameters
    ----------
    i : int
        Chỉ số cột, 0 = cột Total, 1-2 = cột breakdown.

    Returns
    -------
    pptx.util.Emu
        BH_MARGIN_L + i * (BH_COL_W + BH_GAP).
    """
    return Emu(int(BH_MARGIN_L) + i * (int(BH_COL_W) + int(BH_GAP)))


# ── "default" format geometry — exact EMU values from appendix_templates/ ────
# default_template.pptx's 2 demo slides (a company-branded "use_dz" slide
# layout). Only 2 chart archetypes are demonstrated in that template —
# donut+stack (its slide 1) and a 3-equal-column horizontal-bar layout (its
# slide 2) — so the general format's THIRD archetype (bar_vertical / Layout B,
# used for large-choice SA-Nominal questions with no scale) collapses onto
# the same 3-column bar layout as MA's bar_horizontal below, rather than
# inventing an undemonstrated vertical-column style for "default". Title/
# footer/page-number are real placeholders inherited from the bundled
# template's slide layout (idx 13/11/10) — see _default_new_slide — not
# manually positioned textboxes like the general format.
DEFAULT_SW = Emu(9144000)   # 10.000"
DEFAULT_SH = Emu(5143500)   # 5.625"

DEFAULT_FONT = "Segoe UI"
DEFAULT_C_BLACK = RGBColor(0x00, 0x00, 0x00)
DEFAULT_C_GRAY  = RGBColor(0x75, 0x75, 0x75)  # footer text / Mean-NPS caption

# Section/chapter tag (top-left orange box, idx 12) — language-dependent,
# NOT derived from any survey data. Default per lang; override for either one
# via generate(..., default_section_label=...) / --default-section-label.
DEFAULT_SECTION_LABEL_VI = "PHỤ LỤC"
DEFAULT_SECTION_LABEL_EN = "APPENDIX"


def _default_section_label(lang: str) -> str:
    """Trả về text ô tag chương (góc trên-trái, placeholder idx 12) của format "default" theo ngôn ngữ.

    Được _generate_default gọi khi không có ``default_section_label`` ghi đè.

    Parameters
    ----------
    lang : str
        Ngôn ngữ của chart_data.json ("vi" hoặc "en"); None/rỗng coi như "vi".
        Không phân biệt hoa thường, bỏ khoảng trắng hai đầu.

    Returns
    -------
    str
        DEFAULT_SECTION_LABEL_EN ("APPENDIX") nếu lang == "en", ngược lại
        DEFAULT_SECTION_LABEL_VI ("PHỤ LỤC").
    """
    return DEFAULT_SECTION_LABEL_EN if (lang or "vi").strip().lower() == "en" else DEFAULT_SECTION_LABEL_VI

# Layout A: donut + 100%-stacked (slide 1 in default_template.pptx)
DEFAULT_DT_TOTAL_L, DEFAULT_DT_TOTAL_T = Emu(411480),  Emu(857250)
DEFAULT_DT_TOTAL_W                  = Emu(3667316)
DEFAULT_DT_LEFT_L,  DEFAULT_DT_LEFT_T   = Emu(411480),  Emu(1281135)
DEFAULT_DT_LEFT_W,  DEFAULT_DT_LEFT_H   = Emu(3667316), Emu(3017520)
DEFAULT_DT_RIGHT_LBL_L, DEFAULT_DT_RIGHT_LBL_T = Emu(4250245), Emu(857250)
DEFAULT_DT_RIGHT_LBL_W                      = Emu(4482275)
DEFAULT_DT_RIGHT_L = Emu(4250245)
DEFAULT_DT_RIGHT_T = Emu(1402461)
DEFAULT_DT_RIGHT_W = Emu(4482275)
DEFAULT_DT_RIGHT_H = Emu(3017520)

# Layout C: 3 equal-width bar_horizontal columns (slide 2 in default_template.pptx)
DEFAULT_BH_GAP      = Emu(137160)
DEFAULT_BH_MARGIN_L = Emu(342900)
DEFAULT_BH_COL_W    = Emu(2727960)
DEFAULT_BH_LBL_T    = Emu(822960)
DEFAULT_BH_CHART_T  = Emu(1028700)
DEFAULT_BH_CHART_H  = Emu(3403450)


def _default_bh_col_l(i: int) -> Emu:
    """Toạ độ x mép trái của cột thứ i (đếm từ 0) trong Layout C (3 cột bar ngang) của format "default".

    Parameters
    ----------
    i : int
        Chỉ số cột, 0 = cột Total, 1-2 = cột breakdown.

    Returns
    -------
    pptx.util.Emu
        DEFAULT_BH_MARGIN_L + i * (DEFAULT_BH_COL_W + DEFAULT_BH_GAP).
    """
    return Emu(int(DEFAULT_BH_MARGIN_L) + i * (int(DEFAULT_BH_COL_W) + int(DEFAULT_BH_GAP)))


# ── Namespaces ────────────────────────────────────────────────────────────────
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_RID  = f"{{{_R_NS}}}id"


# ── Chart color palettes (extracted from temp.pptx chart XMLs) ───────────────

# Multi-series palette (breakdown col, stacked) — series 1→6
CHART_PALETTE = [
    "4472C4",  # blue
    "C0504D",  # red
    "9BBB59",  # green
    "95B3D7",  # light blue
    "A6A6A6",  # gray
    "D99694",  # pink/salmon
]

# Donut per-slice palette (matches chart7 in temp.pptx)
# 12 distinct colors — avoids repeats for most SA questions (donut/stack now
# used for all SA regardless of choice count, so >5-choice questions are
# common, e.g. occupation, province, shopping-behavior typology).
DONUT_PALETTE = [
    "4472C4",  # blue
    "95B3D7",  # light blue
    "A6A6A6",  # gray
    "D99694",  # pink/salmon
    "C0504D",  # red
    "9BBB59",  # green
    "8064A2",  # purple
    "F79646",  # orange
    "4BACC6",  # teal
    "808000",  # olive
    "17375E",  # dark navy
    "938953",  # brown/tan
]

# "default"-format palette — the first 5 colors are the ones actually observed in
# the bundled default_template.pptx's own charts (donut dPt fills +
# breakdown-bar series fills); the other 15 are tints/shades of those same 5
# (same brand hues at different lightness — not independently sourced),
# added because a >5-choice donut (e.g. an 8-option MaxDiff-version
# question) was repeating colors once the palette wrapped via
# `palette[i % len(palette)]` (real bug — same slice color reused for a
# different, unrelated choice). Order keeps each tier's 5 brand-color-derived
# entries together and earlier tiers first, so any <=N-choice question's
# colors are byte-identical to before a given extension (only questions with
# MORE choices than the previous palette size are affected by each tier).
# Used for BOTH donut and multi-series roles, unlike the general format's
# separately-curated 12/6-color lists. Re-derive (or replace wholesale) with
# `tools/extract_chart_templates_default.py` against an updated template
# if real examples with more distinct brand colors become available.
DEFAULT_PALETTE = [
    "156082", "0F9ED5", "A6A6A6", "843C0C", "4EA72E",  # brand colors
    "7EA7BA", "7BC9E7", "CECECE", "BB9379", "9DCE8C",  # +45% white tints
    "0F4861", "0B769F", "7C7C7C", "632D09", "3A7D22",  # -25% black shades
    "B8CFD9", "B7E1F2", "E4E4E4", "DAC4B6", "C9E4C0",  # +70% white tints
]

GENERAL_THEME = _Theme(
    font_name=None,  # None → helpers keep their own "Arial" default
    chart_palette=CHART_PALETTE, donut_palette=DONUT_PALETTE,
    text_color=C_NAVY, caption_color=C_QBASE,
    section_font_size=13, section_color=C_NAVY,
)
DEFAULT_THEME = _Theme(
    font_name=DEFAULT_FONT,
    chart_palette=DEFAULT_PALETTE, donut_palette=DEFAULT_PALETTE,
    text_color=DEFAULT_C_BLACK, caption_color=DEFAULT_C_GRAY,
    section_font_size=9.75, section_color=DEFAULT_C_BLACK,
)


# ── Font / text helpers ───────────────────────────────────────────────────────

def _set_run_font(run, font_name: str = "Arial") -> None:
    """Đặt font (latin + ea + cs) cho 1 text run.

    Dùng "Arial" cho format "general", "Segoe UI" (DEFAULT_FONT) cho "default". Ngoài
    ``run.font.name`` (latin), hàm còn tạo/sửa thẻ ``<a:ea>`` và ``<a:cs>`` trong rPr
    để chữ Đông Á / complex-script cũng dùng cùng font.

    Parameters
    ----------
    run : pptx.text.text._Run
        Text run cần đặt font.
    font_name : str, mặc định "Arial"
        Tên font.

    Returns
    -------
    None
    """
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    for tag, pf, cs_val in [(qn("a:ea"), "34", "-122"), (qn("a:cs"), "34", "-120")]:
        el = rPr.find(tag)
        if el is None:
            el = etree.SubElement(rPr, tag)
        el.set("typeface", font_name)
        el.set("pitchFamily", pf)
        el.set("charset", cs_val)


def _set_txbody_margins(tf, anchor: str = "ctr") -> None:
    """Đưa lề text frame về 0, bật word wrap, tắt auto-size và đặt anchor dọc.

    Được mọi helper tạo textbox (_add_text, _add_q_label, _add_multiline_text) gọi.
    Tắt auto-size (MSO_AUTO_SIZE.NONE) vì mặc định add_textbox() co hộp theo text,
    làm các nhãn ngắn bị dồn lệch khỏi vị trí đã tính.

    Parameters
    ----------
    tf : pptx.text.text.TextFrame
        Text frame cần chỉnh.
    anchor : str, mặc định "ctr"
        Giá trị thuộc tính ``anchor`` của ``<a:bodyPr>``: "t" (trên), "ctr" (giữa), "b" (dưới).

    Returns
    -------
    None
    """
    tf.margin_left = 0
    tf.margin_top = 0
    tf.margin_right = 0
    tf.margin_bottom = 0
    tf.word_wrap = True
    # python-pptx's add_textbox() defaults to <a:spAutoFit/> (resize the
    # SHAPE to fit its text) — for short strings like "8.99"/"71.0" this
    # shrinks the box well below the width/position we explicitly computed,
    # which visually collapses a row of evenly-spread per-column labels
    # toward one edge instead of staying centered under their own column.
    # MSO_AUTO_SIZE.NONE (<a:noAutofit/>) keeps the exact box we asked for.
    tf.auto_size = MSO_AUTO_SIZE.NONE
    bodyPr = tf._txBody.find(qn("a:bodyPr"))
    if bodyPr is not None:
        bodyPr.set("anchor", anchor)


def _add_text(slide, left, top, width, height, text, *,
              font_size: int = 12, bold: bool = False,
              color: RGBColor | None = None,
              align=PP_ALIGN.LEFT, anchor: str = "ctr",
              font_name: str = "Arial") -> None:
    """Thêm 1 textbox 1 dòng (1 paragraph, 1 run) vào slide.

    Dùng cho title, số trang (format "general") và section label.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    left, top, width, height : pptx.util.Emu hoặc int
        Vị trí và kích thước textbox (EMU).
    text : str
        Nội dung.
    font_size : int, mặc định 12
        Cỡ chữ (pt).
    bold : bool, mặc định False
        In đậm.
    color : pptx.dml.color.RGBColor hoặc None, mặc định None
        Màu chữ; None = giữ màu mặc định.
    align : PP_ALIGN, mặc định PP_ALIGN.LEFT
        Căn ngang paragraph.
    anchor : str, mặc định "ctr"
        Căn dọc ("t"/"ctr"/"b"), xem _set_txbody_margins.
    font_name : str, mặc định "Arial"
        Tên font.

    Returns
    -------
    None
    """
    txb = slide.shapes.add_textbox(left, top, width, height)
    tf = txb.text_frame
    _set_txbody_margins(tf, anchor)
    para = tf.paragraphs[0]
    para.alignment = align
    run = para.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = color
    _set_run_font(run, font_name)


def _add_q_label(slide, left, top, width, height,
                 question: str, label: str, base) -> None:
    """Thêm Q-label cuối slide (format "general"): "Qxx." đậm màu navy + mô tả màu xám + "(N=xx)" đậm màu xám.

    Được _build_slide gọi; format "default" dùng _default_set_footer thay thế.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    left, top, width, height : pptx.util.Emu
        Vị trí và kích thước textbox (EMU).
    question : str
        Mã câu hỏi (VD "Q17_R1").
    label : str
        Nội dung câu hỏi (đã rút gọn).
    base : int hoặc str
        Base của cột Total, hiện trong "(N=...)".

    Returns
    -------
    None
    """
    txb = slide.shapes.add_textbox(left, top, width, height)
    tf = txb.text_frame
    _set_txbody_margins(tf, anchor="t")
    tf.word_wrap = True
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.LEFT

    def _run(text, bold=False, color=C_QDESC):
        """Thêm 1 run cỡ 10pt vào paragraph của Q-label với text, độ đậm và màu cho trước (mặc định màu C_QDESC).
        """
        r = para.add_run()
        r.text = text
        r.font.size = Pt(10)
        r.font.bold = bold
        r.font.color.rgb = color
        _set_run_font(r)

    _run(f"{question}.  ", bold=True, color=C_NAVY)
    _run(label)
    _run(f"  (N={base})", bold=True, color=C_QBASE)


def _set_slide_note(slide, text: str) -> None:
    """Ghi text vào khung speaker notes của slide ("Click to add notes").

    Không làm gì (thay vì raise) nếu notes slide không có body placeholder để ghi —
    đã gặp với template format "default" bundled: notesMaster của nó (kế thừa từ bản
    export Google Slides — xem tên shape kiểu "Google Shape;NNN;p4" ở chỗ khác trong
    template) không có placeholder "body" để add_notes_slide() clone, nên
    notes_text_frame là None. Speaker notes ở đây chỉ là thông tin chẩn đoán (loại câu
    hỏi / lưu ý cross-tab MA), không thuộc phần appendix hiển thị, nên bỏ qua im lặng
    là an toàn.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    text : str
        Nội dung notes; rỗng → không làm gì.

    Returns
    -------
    None
    """
    if not text:
        return
    tf = slide.notes_slide.notes_text_frame
    if tf is None:
        return
    tf.text = text


def _question_type_label(q: dict) -> str:
    """Trả về nhãn loại câu hỏi MA / SA-Ordinal / SA-Nominal để ghi vào speaker note.

    Dựa trực tiếp vào ``scale_class`` trong chart_data (Claude phân loại trong
    metadata.json, xem CLAUDE.md Step 3c) — câu SA có ``scale_class == "Ordinal"`` là
    SA-Ordinal, mọi câu còn lại (kể cả SA chưa phân loại) là SA-Nominal.

    Parameters
    ----------
    q : dict
        Entry câu hỏi trong chart_data.json (dùng ``answer_type``, ``scale_class``).

    Returns
    -------
    str
        "MA" nếu answer_type là "MA"/"Matrix_MA"; "SA-Ordinal" nếu scale_class là
        "Ordinal"; ngược lại "SA-Nominal".
    """
    answer_type = q.get("answer_type", "")
    if answer_type in ("MA", "Matrix_MA"):
        return "MA"
    if q.get("scale_class") == "Ordinal":
        return "SA-Ordinal"
    return "SA-Nominal"


def _add_rect(slide, left, top, width, height, fill: RGBColor) -> None:
    """Thêm 1 hình chữ nhật tô màu đặc, không viền (dùng cho thanh footer cam của format "general").

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    left, top, width, height : pptx.util.Emu
        Vị trí và kích thước (EMU).
    fill : pptx.dml.color.RGBColor
        Màu tô.

    Returns
    -------
    None
    """
    shape = slide.shapes.add_shape(1, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()


def _add_section_label(slide, left, top, width, text: str, *,
                       height=SECTION_H, theme: "_Theme" = GENERAL_THEME) -> None:
    """Thêm section label (VD "Total", "By age", tên banner group) căn giữa, in đậm, phía trên chart.

    Cỡ chữ, màu và font lấy từ ``theme``.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    left, top, width : pptx.util.Emu
        Vị trí và chiều rộng textbox.
    text : str
        Nội dung label.
    height : pptx.util.Emu, mặc định SECTION_H
        Chiều cao textbox (format "default" truyền Emu(219456)).
    theme : _Theme, mặc định GENERAL_THEME
        Theme của format đang render.

    Returns
    -------
    None
    """
    _add_text(slide, left, top, width, height, text,
              font_size=theme.section_font_size, bold=True,
              color=theme.section_color,
              align=PP_ALIGN.CENTER, anchor="ctr",
              font_name=theme.font_name or "Arial")


# ── Label shortening ──────────────────────────────────────────────────────────

def _shorten_label(text: str) -> str:
    """Bỏ phần giải thích trong ngoặc đơn và placeholder piping khỏi label.

    Ví dụ:
        'By using ATM card (Internet banking)' → 'By using ATM card'
        'SHOW ANSWER OF Q13A : {QQ13A/792203/Selected}' → 'SHOW ANSWER OF Q13A :'
    Ngoài ra gộp khoảng trắng thừa và bỏ các ký tự khoảng trắng/":"/"-" ở cuối chuỗi.

    Parameters
    ----------
    text : str
        Label gốc.

    Returns
    -------
    str
        Label đã rút gọn.
    """
    result = re.sub(r"\s*\([^)]*\)", "", text)
    result = re.sub(r"\{[^{}]*\}", "", result).strip()
    result = re.sub(r"\s{2,}", " ", result)
    return re.sub(r"[\s:\-]+$", "", result)


def _shorten_labels(items: list, label_key: str = "label") -> list:
    """Rút gọn danh sách label lựa chọn bằng _shorten_label, nhưng giữ nguyên bản gốc cho các mục bị trùng sau khi rút gọn.

    Nếu 2 mục cùng ra 1 chuỗi rút gọn — VD 2 biến thể theo tuổi "Married, with
    children (youngest under 12)" / "...(youngest 12 or older)" đều thành "Married,
    with children" khi bỏ phần ngoặc (vốn là phần duy nhất phân biệt) — thì chỉ các
    mục va chạm đó dùng lại text gốc chưa rút gọn, để các lựa chọn vẫn phân biệt được
    trên chart/legend.

    Parameters
    ----------
    items : list of dict
        Danh sách lựa chọn (mỗi phần tử có key chứa label).
    label_key : str, mặc định "label"
        Key chứa label trong mỗi dict.

    Returns
    -------
    list of str
        Label đã rút gọn, cùng thứ tự với ``items``.
    """
    originals = [item[label_key] for item in items]
    shortened = [_shorten_label(t) for t in originals]
    counts: dict = {}
    for s in shortened:
        counts[s] = counts.get(s, 0) + 1
    return [
        orig if counts[short] > 1 else short
        for orig, short in zip(originals, shortened)
    ]


# ── Chart-template cloning ────────────────────────────────────────────────────

def _style_cat_axis(chartspace, *, font_pt: int = 7) -> None:
    """Giảm cỡ chữ và bật word wrap cho nhãn category axis; không xoay chữ (xoá ``rot`` nếu có).

    Được _clone_chart gọi cho mọi chart; không làm gì với chart không có catAx (donut).

    Parameters
    ----------
    chartspace : lxml.etree._Element
        Phần tử ``<c:chartSpace>`` của chart.
    font_pt : int, mặc định 7
        Cỡ chữ (pt); ghi vào ``sz`` theo đơn vị 1/100 pt.

    Returns
    -------
    None
    """
    sz_val = str(font_pt * 100)  # DrawingML unit: 1/100 of a point

    for catAx in chartspace.iter(qn("c:catAx")):
        txPr = catAx.find(qn("c:txPr"))
        if txPr is None:
            txPr = etree.SubElement(catAx, qn("c:txPr"))

        bodyPr = txPr.find(qn("a:bodyPr"))
        if bodyPr is None:
            bodyPr = etree.SubElement(txPr, qn("a:bodyPr"))
        bodyPr.attrib.pop("rot", None)   # remove rotation if previously set
        bodyPr.set("wrap", "square")
        bodyPr.set("anchor", "ctr")

        if txPr.find(qn("a:lstStyle")) is None:
            etree.SubElement(txPr, qn("a:lstStyle"))

        p = txPr.find(qn("a:p"))
        if p is None:
            p = etree.SubElement(txPr, qn("a:p"))
        pPr = p.find(qn("a:pPr"))
        if pPr is None:
            pPr = etree.SubElement(p, qn("a:pPr"))
        defRPr = pPr.find(qn("a:defRPr"))
        if defRPr is None:
            defRPr = etree.SubElement(pPr, qn("a:defRPr"))
        defRPr.set("sz", sz_val)


def _style_legend(chartspace, *, font_pt: int = 7) -> None:
    """Ép chữ legend (tên item/lựa chọn) về cỡ cố định cho mọi loại chart, và bật word wrap.

    Word wrap giúp entry dài vẫn đọc được đầy đủ trong vùng legend cố định của
    PowerPoint thay vì bị cắt. Không làm gì nếu chart không có legend.

    Parameters
    ----------
    chartspace : lxml.etree._Element
        Phần tử ``<c:chartSpace>`` của chart.
    font_pt : int, mặc định 7
        Cỡ chữ (pt).

    Returns
    -------
    None
    """
    sz_val = str(font_pt * 100)

    chart_el = chartspace.find(qn("c:chart"))
    if chart_el is None:
        return
    legend = chart_el.find(qn("c:legend"))
    if legend is None:
        return

    txPr = legend.find(qn("c:txPr"))
    if txPr is None:
        txPr = etree.SubElement(legend, qn("c:txPr"))

    bodyPr = txPr.find(qn("a:bodyPr"))
    if bodyPr is None:
        bodyPr = etree.SubElement(txPr, qn("a:bodyPr"))
    bodyPr.set("wrap", "square")
    if txPr.find(qn("a:lstStyle")) is None:
        etree.SubElement(txPr, qn("a:lstStyle"))

    p = txPr.find(qn("a:p"))
    if p is None:
        p = etree.SubElement(txPr, qn("a:p"))
    pPr = p.find(qn("a:pPr"))
    if pPr is None:
        pPr = etree.SubElement(p, qn("a:pPr"))
    defRPr = pPr.find(qn("a:defRPr"))
    if defRPr is None:
        defRPr = etree.SubElement(pPr, qn("a:defRPr"))
    defRPr.set("sz", sz_val)


def _force_pct_labels(chartspace) -> None:
    """Ép number format của mọi data label (``<c:dLbls>``) về ``0"%"`` (giá trị được nạp ở thang 0-100).

    Parameters
    ----------
    chartspace : lxml.etree._Element
        Phần tử ``<c:chartSpace>`` của chart.

    Returns
    -------
    None
    """
    for dl in chartspace.iter(qn("c:dLbls")):
        nf = dl.find(qn("c:numFmt"))
        if nf is None:
            nf = etree.Element(qn("c:numFmt"))
            dl.insert(0, nf)
        nf.set("formatCode", '0"%"')
        nf.set("sourceLinked", "0")



# CT_DLbls / CT_DLbl: elements that must come AFTER c:txPr in document order —
# used to find the correct insertion point when txPr is missing (a plain
# append would violate the schema if any of these are already present).
_DLBL_AFTER_TXPR = (
    "c:dLblPos", "c:showLegendKey", "c:showVal", "c:showCatName",
    "c:showSerName", "c:showPercent", "c:showBubbleSize", "c:separator",
    "c:showLeaderLines", "c:leaderLines", "c:extLst",
)


def _insert_txpr(dl_container):
    """Tạo ``<c:txPr>`` trên 1 phần tử ``<c:dLbls>``/``<c:dLbl>`` đúng vị trí schema.

    Chèn trước dLblPos/showVal/... (xem _DLBL_AFTER_TXPR), sau idx/numFmt/spPr/các
    dLbl lồng, thay vì append mù quáng vào cuối (vi phạm schema nếu các phần tử kia đã
    có). Được _style_data_labels gọi khi chưa có txPr.

    Parameters
    ----------
    dl_container : lxml.etree._Element
        Phần tử ``<c:dLbls>`` hoặc ``<c:dLbl>``.

    Returns
    -------
    lxml.etree._Element
        ``<c:txPr>`` vừa tạo (đã có sẵn ``<a:bodyPr>`` và ``<a:lstStyle>``).
    """
    insert_at = len(dl_container)
    for i, child in enumerate(dl_container):
        if etree.QName(child).text in {qn(t) for t in _DLBL_AFTER_TXPR}:
            insert_at = i
            break
    txPr = etree.Element(qn("c:txPr"))
    etree.SubElement(txPr, qn("a:bodyPr"))
    etree.SubElement(txPr, qn("a:lstStyle"))
    dl_container.insert(insert_at, txPr)
    return txPr


def _style_data_labels(chartspace, *, font_pt: int = 6) -> None:
    """Ép cỡ chữ cố định cho giá trị % trên mọi data label, cho mọi loại chart.

    Áp dụng cho slice donut, đầu bar/cột, đoạn stacked — cả default cấp series lẫn mọi
    override ``<c:dLbl>`` theo từng point.

    Parameters
    ----------
    chartspace : lxml.etree._Element
        Phần tử ``<c:chartSpace>`` của chart.
    font_pt : int, mặc định 6
        Cỡ chữ (pt).

    Returns
    -------
    None
    """
    sz_val = str(font_pt * 100)
    for dl_container in list(chartspace.iter(qn("c:dLbls"))) + list(chartspace.iter(qn("c:dLbl"))):
        txPr = dl_container.find(qn("c:txPr"))
        if txPr is None:
            txPr = _insert_txpr(dl_container)
        p = txPr.find(qn("a:p"))
        if p is None:
            p = etree.SubElement(txPr, qn("a:p"))
        pPr = p.find(qn("a:pPr"))
        if pPr is None:
            pPr = etree.SubElement(p, qn("a:pPr"))
        defRPr = pPr.find(qn("a:defRPr"))
        if defRPr is None:
            defRPr = etree.SubElement(pPr, qn("a:defRPr"))
        defRPr.set("sz", sz_val)


def _hide_zero_value_labels(chartspace) -> None:
    """Xoá data label (text % trên chart) của mọi point có giá trị 0.

    Cache category/legend giữ nguyên — item vẫn hiện trong legend, chỉ không có slice/
    nhãn 0% hiển thị. Nếu template đã có override ``<c:dLbl>`` cho idx đó thì dùng lại
    (xoá con, thêm ``<c:delete val="1">``) thay vì thêm dLbl thứ hai trùng idx.

    Parameters
    ----------
    chartspace : lxml.etree._Element
        Phần tử ``<c:chartSpace>`` của chart (đã replace_data).

    Returns
    -------
    None
    """
    chart_el = chartspace.find(qn("c:chart"))
    if chart_el is None:
        return
    plot_area = chart_el.find(qn("c:plotArea"))
    if plot_area is None:
        return
    for ser in plot_area.iter(qn("c:ser")):
        val_el = ser.find(qn("c:val"))
        if val_el is None:
            continue
        numRef = val_el.find(qn("c:numRef"))
        if numRef is None:
            continue
        cache = numRef.find(qn("c:numCache"))
        if cache is None:
            continue
        zero_idxs = sorted(
            int(pt.get("idx")) for pt in cache.findall(qn("c:pt"))
            if float((pt.find(qn("c:v")).text or "0")) == 0
        )
        if not zero_idxs:
            continue
        dLbls = ser.find(qn("c:dLbls"))
        if dLbls is None:
            continue

        # A dLbl per idx must be unique (CT_DLbl: idx, then either <delete> or
        # layout/format children) — reuse the template's existing override for
        # that idx instead of appending a second, conflicting one.
        existing_by_idx = {}
        for dLbl in dLbls.findall(qn("c:dLbl")):
            idx_el = dLbl.find(qn("c:idx"))
            if idx_el is not None:
                existing_by_idx[int(idx_el.get("val"))] = dLbl

        insert_at = 0
        for idx in zero_idxs:
            dLbl = existing_by_idx.get(idx)
            if dLbl is not None:
                for child in list(dLbl):
                    if child.tag != qn("c:idx"):
                        dLbl.remove(child)
                etree.SubElement(dLbl, qn("c:delete")).set("val", "1")
            else:
                dLbl = etree.Element(qn("c:dLbl"))
                etree.SubElement(dLbl, qn("c:idx")).set("val", str(idx))
                etree.SubElement(dLbl, qn("c:delete")).set("val", "1")
                dLbls.insert(insert_at, dLbl)
                insert_at += 1


def _remove_legend(chartspace) -> None:
    """Xoá ``<c:legend>`` khỏi chart nếu có (dùng khi _clone_chart được gọi với drop_legend=True).

    Parameters
    ----------
    chartspace : lxml.etree._Element
        Phần tử ``<c:chartSpace>`` của chart.

    Returns
    -------
    None
    """
    chart_el = chartspace.find(qn("c:chart"))
    if chart_el is None:
        return
    legend = chart_el.find(qn("c:legend"))
    if legend is not None:
        chart_el.remove(legend)


def _ensure_legend(chartspace, *, pos: str = "b") -> None:
    """Thêm ``<c:legend>`` nếu template chưa có; không làm gì nếu đã có legend.

    Template "bar" không có legend (vì bình thường chỉ dùng 1 series cho chart Total),
    nhưng chart bar breakdown nhiều series cần legend để phân biệt series. Legend tạo
    mới có font Arial 9pt, chèn ngay sau ``<c:plotArea>`` theo thứ tự schema CT_Chart.
    Được _clone_chart gọi khi ``legend_n`` khác None.

    Parameters
    ----------
    chartspace : lxml.etree._Element
        Phần tử ``<c:chartSpace>`` của chart.
    pos : str, mặc định "b"
        Vị trí legend (``c:legendPos``): "b", "t", "l", "r", "tr".

    Returns
    -------
    None
    """
    chart_el = chartspace.find(qn("c:chart"))
    if chart_el is None:
        return
    if chart_el.find(qn("c:legend")) is not None:
        return
    legend = etree.Element(qn("c:legend"))
    etree.SubElement(legend, qn("c:legendPos")).set("val", pos)
    etree.SubElement(legend, qn("c:overlay")).set("val", "0")
    txPr = etree.SubElement(legend, qn("c:txPr"))
    etree.SubElement(txPr, qn("a:bodyPr"))
    etree.SubElement(txPr, qn("a:lstStyle"))
    p = etree.SubElement(txPr, qn("a:p"))
    pPr = etree.SubElement(p, qn("a:pPr"))
    defRPr = etree.SubElement(pPr, qn("a:defRPr"))
    defRPr.set("sz", "900")
    etree.SubElement(defRPr, qn("a:latin")).set("typeface", "Arial")
    etree.SubElement(defRPr, qn("a:cs")).set("typeface", "Arial")
    etree.SubElement(p, qn("a:endParaRPr")).set("lang", "en-US")

    # CT_Chart schema order: ... plotArea, legend?, plotVisOnly?, ...
    plot_area = chart_el.find(qn("c:plotArea"))
    insert_at = list(chart_el).index(plot_area) + 1 if plot_area is not None else len(chart_el)
    chart_el.insert(insert_at, legend)


def _match_series_count(chartspace, n: int) -> None:
    """Đưa plot của template về đúng n phần tử ``<c:ser>`` trước khi replace_data() chạy, bằng cách clone/cắt bớt series của chính template.

    Fix gốc cho 1 quirk của PowerPoint (đã xác nhận khi render bằng PowerPoint thật):
    khi replace_data() tự phải thêm/bớt series vì số series của data mới khác số mẫu
    cố định trong template, LEGEND có thể hiện sai thứ tự so với thứ tự thêm series —
    không nhất quán, tuỳ số lượng. Tự khớp số series trước nghĩa là replace_data() chỉ
    cập nhật nội dung series có sẵn (không bao giờ thêm/bớt), nên legend luôn đúng thứ
    tự thêm. Sau đó đánh lại ``c:idx``/``c:order`` = 0..n-1.

    Parameters
    ----------
    chartspace : lxml.etree._Element
        Bản copy ``<c:chartSpace>`` của template.
    n : int
        Số series mong muốn (= len(chart_data)); n <= 0 → không làm gì.

    Returns
    -------
    None
    """
    chart_el = chartspace.find(qn("c:chart"))
    if chart_el is None:
        return
    plot_area = chart_el.find(qn("c:plotArea"))
    if plot_area is None:
        return
    parent = next((child for child in plot_area
                    if child.find(qn("c:ser")) is not None), None)
    if parent is None:
        return
    sers = parent.findall(qn("c:ser"))
    if not sers or n <= 0:
        return
    if len(sers) < n:
        template_ser = sers[-1]
        while len(parent.findall(qn("c:ser"))) < n:
            parent.append(copy.deepcopy(template_ser))
    elif len(sers) > n:
        for extra in parent.findall(qn("c:ser"))[n:]:
            parent.remove(extra)
    for i, ser in enumerate(parent.findall(qn("c:ser"))):
        idx_el = ser.find(qn("c:idx"))
        order_el = ser.find(qn("c:order"))
        if idx_el is not None:
            idx_el.set("val", str(i))
        if order_el is not None:
            order_el.set("val", str(i))


def _match_point_dlbl_count(chartspace) -> None:
    """Kéo dài/cắt bớt các override ``<c:dLbl>`` theo từng point của chart 1 series (VD donut) cho khớp số point thật, clone định dạng của override cuối cho point dư.

    Fix gốc (đã xác nhận khi render bằng PowerPoint thật): template donut chỉ có
    override dLbl cho 5 slice mẫu ban đầu. Các point vượt quá (VD câu SA 7 lựa chọn,
    giờ mọi câu SA đều dùng layout donut) không có override và rơi về default cấp
    series — vốn render sai (hiện "0%" thay vì % thật) trong PowerPoint. Cho mỗi point
    1 override riêng, clone từ cùng style của template, sửa được cho mọi số point.
    Không làm gì nếu chart có khác 1 series hoặc không có dLbl override.

    Parameters
    ----------
    chartspace : lxml.etree._Element
        Phần tử ``<c:chartSpace>`` của chart (đã replace_data).

    Returns
    -------
    None
    """
    chart_el = chartspace.find(qn("c:chart"))
    if chart_el is None:
        return
    plot_area = chart_el.find(qn("c:plotArea"))
    if plot_area is None:
        return
    all_sers = [s for child in plot_area for s in child.findall(qn("c:ser"))]
    if len(all_sers) != 1:
        return
    ser = all_sers[0]

    val_el = ser.find(qn("c:val"))
    n = 0
    numRef = val_el.find(qn("c:numRef")) if val_el is not None else None
    if numRef is not None:
        cache = numRef.find(qn("c:numCache"))
        if cache is not None:
            n = len(cache.findall(qn("c:pt")))
    if n == 0:
        return

    dLbls = ser.find(qn("c:dLbls"))
    if dLbls is None:
        return
    dLbl_els = dLbls.findall(qn("c:dLbl"))
    if not dLbl_els:
        return

    if len(dLbl_els) < n:
        template_dLbl = dLbl_els[-1]
        insert_pos = list(dLbls).index(template_dLbl) + 1
        for i in range(len(dLbl_els), n):
            new_dLbl = copy.deepcopy(template_dLbl)
            new_dLbl.find(qn("c:idx")).set("val", str(i))
            dLbls.insert(insert_pos, new_dLbl)
            insert_pos += 1
    elif len(dLbl_els) > n:
        for extra in dLbl_els[n:]:
            dLbls.remove(extra)


def _spPr_solid(hex_color: str):
    """Tạo ``<c:spPr>`` tô màu đặc, không viền.

    Parameters
    ----------
    hex_color : str
        Mã màu hex 6 ký tự, không có "#" (VD "4472C4").

    Returns
    -------
    lxml.etree._Element
        Phần tử ``<c:spPr>`` mới.
    """
    spPr = etree.Element(qn("c:spPr"))
    solidFill = etree.SubElement(spPr, qn("a:solidFill"))
    etree.SubElement(solidFill, qn("a:srgbClr")).set("val", hex_color)
    etree.SubElement(etree.SubElement(spPr, qn("a:ln")), qn("a:noFill"))
    return spPr


def _set_ser_spPr(ser, hex_color: str) -> None:
    """Thay hoặc chèn ``<c:spPr>`` (màu tô đặc) trên 1 series; chèn ngay sau ``<c:order>`` nếu có, không thì append.

    Parameters
    ----------
    ser : lxml.etree._Element
        Phần tử ``<c:ser>``.
    hex_color : str
        Mã màu hex 6 ký tự, không có "#".

    Returns
    -------
    None
    """
    existing = ser.find(qn("c:spPr"))
    if existing is not None:
        ser.remove(existing)
    order_el = ser.find(qn("c:order"))
    if order_el is not None:
        ser.insert(list(ser).index(order_el) + 1, _spPr_solid(hex_color))
    else:
        ser.append(_spPr_solid(hex_color))


def _apply_palette(chartspace, palette: list, *, per_point: bool = False,
                   series_colors: list | None = None) -> None:
    """Áp màu từ palette vào các series của chart.

    - per_point=False (bar/col), 1 series → 1 màu cho cả series.
    - per_point=True (donut), 1 series → màu riêng từng slice qua ``<c:dPt>`` (xoá dPt
      cũ trước, màu ``palette[i % len(palette)]``).
    - nhiều series (mọi loại) → mỗi series 1 màu qua spPr — dùng ``series_colors[i]``
      nếu có (để caller giữ màu nhất quán với chart ghép cặp), ngược lại
      ``palette[i % len]``.

    Parameters
    ----------
    chartspace : lxml.etree._Element
        Phần tử ``<c:chartSpace>`` của chart.
    palette : list of str
        Danh sách màu hex.
    per_point : bool, mặc định False
        True để tô từng point (donut).
    series_colors : list of str hoặc None, mặc định None
        Màu chỉ định sẵn cho từng series (ưu tiên hơn palette).

    Returns
    -------
    None
    """
    chart_el = chartspace.find(qn("c:chart"))
    if chart_el is None:
        return
    plot_area = chart_el.find(qn("c:plotArea"))
    if plot_area is None:
        return

    all_sers = [s for child in plot_area for s in child.findall(qn("c:ser"))]
    if not all_sers:
        return

    if len(all_sers) > 1:
        for i, ser in enumerate(all_sers):
            color = series_colors[i] if series_colors else palette[i % len(palette)]
            _set_ser_spPr(ser, color)
        return

    ser = all_sers[0]
    if not per_point:
        # Bar/col single series: uniform color
        _set_ser_spPr(ser, series_colors[0] if series_colors else palette[0])
    else:
        # Donut: color each slice individually via dPt
        for dPt in ser.findall(qn("c:dPt")):
            ser.remove(dPt)
        val_el = ser.find(qn("c:val"))
        n = 0
        if val_el is not None:
            numRef = val_el.find(qn("c:numRef"))
            if numRef is not None:
                cache = numRef.find(qn("c:numCache"))
                if cache is not None:
                    n = len(cache.findall(qn("c:pt")))
        if n == 0:
            return
        children = list(ser)
        insert_pos = next(
            (i for i, c in enumerate(children)
             if c.tag in (qn("c:cat"), qn("c:val"))),
            len(children),
        )
        for i in range(n):
            dPt = etree.Element(qn("c:dPt"))
            etree.SubElement(dPt, qn("c:idx")).set("val", str(i))
            dPt.append(_spPr_solid(palette[i % len(palette)]))
            ser.insert(insert_pos + i, dPt)


def _set_donut_layout(chartspace, *, ring_frac: float) -> None:
    """Ép ``c:manualLayout`` tường minh để vòng donut (plot area) chiếm phần trên ``ring_frac`` của khung chart và legend chiếm dải dưới còn lại.

    Xem DONUT_RING_FRAC để biết lý do. Cả 2 hình chữ nhật luôn được đặt cùng lúc
    (không bao giờ chỉ 1), nên không thể chồng lên nhau. Legend rộng
    DONUT_LEGEND_W_FRAC, căn giữa ngang.

    Parameters
    ----------
    chartspace : lxml.etree._Element
        Phần tử ``<c:chartSpace>`` của chart donut.
    ring_frac : float
        Tỷ lệ chiều cao (0-1) dành cho vòng donut, keyword-only.

    Returns
    -------
    None
    """
    chart_el = chartspace.find(qn("c:chart"))
    if chart_el is None:
        return

    plot_area = chart_el.find(qn("c:plotArea"))
    if plot_area is not None:
        old_layout = plot_area.find(qn("c:layout"))
        if old_layout is not None:
            plot_area.remove(old_layout)
        layout = etree.Element(qn("c:layout"))
        manual = etree.SubElement(layout, qn("c:manualLayout"))
        etree.SubElement(manual, qn("c:layoutTarget")).set("val", "inner")
        etree.SubElement(manual, qn("c:xMode")).set("val", "edge")
        etree.SubElement(manual, qn("c:yMode")).set("val", "edge")
        etree.SubElement(manual, qn("c:x")).set("val", "0")
        etree.SubElement(manual, qn("c:y")).set("val", "0")
        etree.SubElement(manual, qn("c:w")).set("val", "1")
        etree.SubElement(manual, qn("c:h")).set("val", str(ring_frac))
        # CT_PlotArea: layout is always the first optional child.
        plot_area.insert(0, layout)

    legend = chart_el.find(qn("c:legend"))
    if legend is not None:
        old_layout = legend.find(qn("c:layout"))
        if old_layout is not None:
            legend.remove(old_layout)
        legend_x = round((1 - DONUT_LEGEND_W_FRAC) / 2, 4)
        layout = etree.Element(qn("c:layout"))
        manual = etree.SubElement(layout, qn("c:manualLayout"))
        etree.SubElement(manual, qn("c:xMode")).set("val", "edge")
        etree.SubElement(manual, qn("c:yMode")).set("val", "edge")
        etree.SubElement(manual, qn("c:x")).set("val", str(legend_x))
        etree.SubElement(manual, qn("c:y")).set("val", str(round(ring_frac, 4)))
        etree.SubElement(manual, qn("c:w")).set("val", str(DONUT_LEGEND_W_FRAC))
        etree.SubElement(manual, qn("c:h")).set("val", str(round(1 - ring_frac, 4)))
        # CT_Legend order: legendPos?, legendEntry*, layout?, overlay?, spPr?, txPr?
        entries = legend.findall(qn("c:legendEntry"))
        anchor = entries[-1] if entries else legend.find(qn("c:legendPos"))
        insert_at = list(legend).index(anchor) + 1 if anchor is not None else 0
        legend.insert(insert_at, layout)


def _clone_chart(slide, tmpl_chartspace, pptx_type, l, t, w, h, chart_data,
                 *, drop_legend: bool = False, per_point: bool = False,
                 palette: list | None = None,
                 cat_font_pt: int = 7, legend_n: int | None = None,
                 hide_zero_labels: bool = False, series_colors: list | None = None,
                 donut_ring_frac: float | None = None):
    """Thêm 1 chart vào slide, thay XML của nó bằng bản deep copy chartSpace của template, rồi nạp ``chart_data`` qua replace_data() để giữ style template.

    Là hàm lõi mà mọi hàm _build_* gọi. Sau khi nạp data, hàm luôn ép text item
    (category axis + legend) và text % của data label về cỡ cố định (7pt / 6pt) cho
    mọi loại chart — xem _style_cat_axis / _style_legend / _style_data_labels. Các hàm
    đó không làm gì khi chart không có category axis (donut) hoặc không có legend, nên
    gọi vô điều kiện là an toàn.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    tmpl_chartspace : lxml.etree._Element
        ``<c:chartSpace>`` template (từ _load_templates), được deep copy.
    pptx_type : XL_CHART_TYPE
        Loại chart python-pptx dùng để tạo chart part ban đầu.
    l, t, w, h : pptx.util.Emu hoặc int
        Vị trí và kích thước chart (EMU).
    chart_data : pptx.chart.data.CategoryChartData
        Dữ liệu chart (giá trị % thang 0-100).
    drop_legend : bool, mặc định False
        True → xoá legend của template.
    per_point : bool, mặc định False
        True → tô màu và dLbl theo từng point (donut).
    palette : list of str hoặc None, mặc định None
        Bảng màu; None → CHART_PALETTE.
    cat_font_pt : int, mặc định 7
        Cỡ chữ category axis.
    legend_n : int hoặc None, mặc định None
        Khác None → đảm bảo có legend (_ensure_legend); giá trị cụ thể không dùng.
    hide_zero_labels : bool, mặc định False
        True → ẩn data label của point = 0.
    series_colors : list of str hoặc None, mặc định None
        Màu chỉ định cho từng series (xem _apply_palette).
    donut_ring_frac : float hoặc None, mặc định None
        Khác None → áp _set_donut_layout với tỷ lệ này.

    Returns
    -------
    pptx.chart.chart.Chart
        Chart vừa tạo.
    """
    gf = slide.shapes.add_chart(pptx_type, l, t, w, h, chart_data)
    cp = gf.chart_part

    new_ext = cp._element.find(qn("c:externalData"))
    new_rid = new_ext.get(_RID) if new_ext is not None else None

    cs = copy.deepcopy(tmpl_chartspace)
    t_ext = cs.find(qn("c:externalData"))
    if t_ext is not None and new_rid is not None:
        t_ext.set(_RID, new_rid)

    if drop_legend:
        _remove_legend(cs)
    _match_series_count(cs, len(chart_data))

    cp._element = cs
    cp.__dict__.pop("chart", None)
    cp.__dict__.pop("chart_workbook", None)

    cp.chart.replace_data(chart_data)
    _force_pct_labels(cp._element)
    _style_cat_axis(cp._element, font_pt=cat_font_pt)
    if legend_n is not None:
        _ensure_legend(cp._element)
    _style_legend(cp._element)
    if per_point:
        _match_point_dlbl_count(cp._element)
    if hide_zero_labels:
        _hide_zero_value_labels(cp._element)
    _style_data_labels(cp._element)
    _apply_palette(cp._element, palette or CHART_PALETTE, per_point=per_point,
                   series_colors=series_colors)
    if donut_ring_frac is not None:
        _set_donut_layout(cp._element, ring_frac=donut_ring_frac)
    return cp.chart


def _v100(percents: dict, codes: list) -> list:
    """Đổi tỷ lệ (0-1) sang phần trăm (0-100, làm tròn 4 chữ số) cho các mã lựa chọn cho trước.

    Parameters
    ----------
    percents : dict
        Map mã lựa chọn → tỷ lệ 0-1; mã thiếu tính là 0.
    codes : list
        Danh sách mã lựa chọn, theo thứ tự đầu ra.

    Returns
    -------
    list of float
    """
    return [round(percents.get(c, 0.0) * 100.0, 4) for c in codes]


def _mean_nps_lines(data: dict) -> list[str]:
    """Trả về ['Mean: 7.2'] hoặc ['Mean: 7.2', 'NPS: -5.0'] để hiện giữa donut.

    Dùng cho dict total/cột breakdown có mang giá trị stat ``mean``/``nps`` của Step 3c.
    Mean và NPS luôn là 2 dòng riêng (không bao giờ nối trên 1 dòng), và trả về []
    khi câu hỏi không có ``mean`` (VD Nominal hoặc MA), nên luôn gọi vô điều kiện được.

    Parameters
    ----------
    data : dict
        Dict total hoặc cột breakdown trong chart_data.json (key ``mean``, ``nps``).

    Returns
    -------
    list of str
    """
    mean_v = data.get("mean")
    if mean_v is None:
        return []
    lines = [f"Mean: {mean_v:g}"]
    nps_v = data.get("nps")
    if nps_v is not None:
        lines.append(f"NPS: {nps_v:.1f}")
    return lines


def _mean_nps_compact(data: dict) -> list[str]:
    """Trả về ['9.24'] hoặc ['9.24', '82.8'] — chỉ số trần, mỗi số 1 dòng (Mean rồi NPS).

    Dùng cho nhãn trên đầu từng cột của chart stacked. Một caption "Mean"/"NPS" duy
    nhất bên trái gắn nhãn 2 hàng này 1 lần (xem _build_stacked), thay vì lặp tiền tố
    "Mean:"/"NPS:" trên mọi cột. Trả về [] nếu không có ``mean``.

    Parameters
    ----------
    data : dict
        Dict cột breakdown (key ``mean``, ``nps``).

    Returns
    -------
    list of str
    """
    mean_v = data.get("mean")
    if mean_v is None:
        return []
    lines = [f"{mean_v:g}"]
    nps_v = data.get("nps")
    if nps_v is not None:
        lines.append(f"{nps_v:.1f}")
    return lines


def _col_label_with_base(col: dict) -> str:
    """Nhãn cột breakdown kèm base riêng của cột, VD 'Male (N=120)'.

    Mean/NPS (câu Ordinal Step 3c) KHÔNG được nối vào đây — nó hiện dưới dạng nhãn
    nằm trên đầu cột stacked của cột đó (xem _add_stack_top_labels; docstring gốc ghi
    nhầm tên ``_set_stack_top_labels``), nên trục x chỉ là tên category thuần.

    Parameters
    ----------
    col : dict
        Cột breakdown (key ``label``, ``base``).

    Returns
    -------
    str
    """
    return f"{col.get('label', '')} (N={col.get('base', 0)})"


# Meta codes that are never part of an ordinal scale itself, even when they
# appear alongside one — per this project's own FT-coding convention (see
# CLAUDE.md Workflow C: 98 = "Others", 99 = "No answer"). Sorting these
# purely by numeric code value would put them at the very top of a 1-5
# scale (since 98/99 > 5), which is never the intended meaning.
_ORDINAL_META_CODES = {98, 99}


def _code_int(choice: dict) -> int | None:
    """Parse mã của 1 lựa chọn sang int, hoặc None nếu không phải số.

    Parameters
    ----------
    choice : dict
        Lựa chọn có key ``code``.

    Returns
    -------
    int hoặc None
    """
    try:
        return int(choice["code"])
    except (ValueError, TypeError):
        return None


def _sort_scale_desc(q: dict, choices: list) -> list:
    """Câu SA-Ordinal: sắp xếp lựa chọn từ điểm thang đo cao nhất đến thấp nhất; câu SA-Nominal trả về nguyên trạng.

    SA-Ordinal = ``scale_class == "Ordinal"`` (Claude phân loại trong metadata.json —
    xem CLAUDE.md Step 3c).

    Mã "cao nhất" không phải lúc nào cũng là mã lớn nhất — VD thang tần suất mã hoá
    1=Almost every day … 7=Less than once a month có mã 1 ở đầu cường độ cao.
    ``scale_high_code`` (cũng do Claude phân loại, xem CLAUDE.md Step 3c) chỉ rõ mã ở
    đầu cao; chiều sắp xếp suy ra từ việc mã đó là min hay max trong các mã thang đo
    thật (đã loại meta code bên dưới). Mặc định "mã lớn nhất = đầu cao" (giảm dần theo
    mã) khi không có ``scale_high_code``.

    Lựa chọn có mã không phải số, hoặc là meta code (_ORDINAL_META_CODES = 98/99), bị
    loại khỏi phép sắp xếp thang đo và luôn nối vào cuối (giữ thứ tự tương đối ban
    đầu) — nếu sắp chung với giá trị thang thật thì "Others"/"No answer" sẽ lên đầu chỉ
    vì 98/99 lớn hơn dải thang đo thật.

    Parameters
    ----------
    q : dict
        Entry câu hỏi (dùng ``scale_class``, ``scale_high_code``).
    choices : list of dict
        Danh sách lựa chọn cần sắp xếp.

    Returns
    -------
    list of dict
        Danh sách đã sắp xếp (hoặc ``choices`` nguyên trạng nếu không phải Ordinal
        hoặc không có mã thang đo nào).
    """
    if q.get("scale_class") != "Ordinal":
        return choices

    scale_choices, meta_choices = [], []
    for c in choices:
        code = _code_int(c)
        if code is None or code in _ORDINAL_META_CODES:
            meta_choices.append(c)
        else:
            scale_choices.append(c)
    if not scale_choices:
        return choices

    codes = [_code_int(c) for c in scale_choices]
    high_code = q.get("scale_high_code")
    reverse = True
    if high_code is not None:
        try:
            reverse = int(high_code) != min(codes)
        except (ValueError, TypeError):
            pass
    scale_choices.sort(key=_code_int, reverse=reverse)
    return scale_choices + meta_choices


def _order_sa_choices(q: dict, choices: list) -> list:
    """Sắp thứ tự lựa chọn SA (donut_stacked) dùng chung cho donut và chart stacked breakdown đi kèm, để 2 chart luôn khớp nhau.

    - Câu NPS (``is_nps``, xem CLAUDE.md Step 3c): không bao giờ sắp lại —
      chart_data_exporter đã xuất đúng 3 lựa chọn (Promoters, Passives, Detractors)
      theo thứ tự cố định, mã giả "0"/"1"/"2". Sắp theo giá trị thang đo ở đây là vô
      nghĩa (và sai hẳn) vì đó không phải mã thang đo thật.
    - Group range/bucket (``preserve_order`` — NUM ``num_quantile`` hoặc config
      "choices" toàn hidden, xem chart_data_exporter.py): cũng không sắp lại, cùng lý
      do như NPS — group đã ra theo thứ tự có ý nghĩa (VD dải tuổi tăng dần
      "20-28"/"29-34"/...) mà sắp theo % Total sẽ làm xáo trộn.
    - SA-Ordinal: sắp theo thang đo giảm dần (xem _sort_scale_desc).
    - SA-Nominal: sắp theo % Total giảm dần, hoà thì mã tăng dần (tie-break ổn định/
      xác định, thay vì âm thầm phụ thuộc thứ tự lựa chọn đến — điều này quan trọng
      thực tế với câu có nhiều lựa chọn 0%/bằng nhau).

    Parameters
    ----------
    q : dict
        Entry câu hỏi (dùng ``is_nps``, ``preserve_order``, ``scale_class``,
        ``total.percents``).
    choices : list of dict
        Danh sách lựa chọn.

    Returns
    -------
    list of dict
        Danh sách lựa chọn theo thứ tự hiển thị.
    """
    if q.get("is_nps") or q.get("preserve_order"):
        return choices
    if q.get("scale_class") == "Ordinal":
        return _sort_scale_desc(q, choices)
    total_pct = q.get("total", {}).get("percents", {})

    def _key(c):
        """Khoá sắp xếp cho SA-Nominal: (-% Total, mã dạng int; mã không phải số tính là 0).
        """
        code = _code_int(c)
        return (-total_pct.get(c["code"], 0), code if code is not None else 0)

    return sorted(choices, key=_key)


# ── Per-chart builders (each clones the matching template chart) ──────────────

def _build_total_bar(slide, q, tmpl, l, t, w, h, *,
                     theme: "_Theme" = GENERAL_THEME) -> None:
    """Vẽ chart Total dạng bar ngang, 1 series, sắp tăng dần (lớn nhất ở trên); ẩn các mục 0%.

    Dùng cho câu MA (bar_horizontal) ở cả 2 format, và cho bar_vertical ở format
    "default". Clone template ``tmpl["bar"]``. Không vẽ gì nếu mọi lựa chọn đều 0%.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    q : dict
        Entry câu hỏi (``choices``, ``total.percents``).
    tmpl : dict
        Map role → chartSpace template (từ _load_templates).
    l, t, w, h : pptx.util.Emu
        Vị trí và kích thước chart.
    theme : _Theme, mặc định GENERAL_THEME
        Theme (dùng ``chart_palette``).

    Returns
    -------
    None
    """
    choices = q["choices"]
    pcts = q.get("total", {}).get("percents", {})
    choices = [c for c in choices if pcts.get(c["code"], 0) > 0]
    if not choices:
        return
    codes = [c["code"] for c in choices]
    labels = _shorten_labels(choices)
    order = sorted(range(len(codes)), key=lambda i: pcts.get(codes[i], 0))
    labels = [labels[i] for i in order]
    codes  = [codes[i]  for i in order]
    cd = CategoryChartData()
    cd.categories = labels
    cd.add_series("%", _v100(pcts, codes))
    _clone_chart(slide, tmpl["bar"], XL_CHART_TYPE.BAR_CLUSTERED, l, t, w, h, cd,
                 palette=theme.chart_palette)


def _build_total_col(slide, q, tmpl, l, t, w, h) -> None:
    """Vẽ chart Total dạng cột dọc, 1 series (format "general", chart_type bar_vertical); ẩn các mục 0%.

    Câu SA-Likert (có thang đo) sắp giảm dần theo điểm thang (_sort_scale_desc); các
    câu khác giữ thứ tự tự nhiên. Clone template ``tmpl["col"]``, bỏ legend.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    q : dict
        Entry câu hỏi.
    tmpl : dict
        Map role → chartSpace template (phải có "col").
    l, t, w, h : pptx.util.Emu
        Vị trí và kích thước chart.

    Returns
    -------
    None
    """
    choices = q["choices"]
    pcts = q.get("total", {}).get("percents", {})
    choices = [c for c in choices if pcts.get(c["code"], 0) > 0]
    if not choices:
        return
    choices = _sort_scale_desc(q, choices)
    codes  = [c["code"] for c in choices]
    labels = _shorten_labels(choices)
    cd = CategoryChartData()
    cd.categories = labels
    cd.add_series("Total", _v100(pcts, codes))
    _clone_chart(slide, tmpl["col"], XL_CHART_TYPE.COLUMN_CLUSTERED, l, t, w, h, cd,
                 drop_legend=True)


def _build_breakdown_col(slide, q, group, tmpl, l, t, w, h) -> None:
    """Vẽ chart breakdown cột dọc clustered — mỗi cột breakdown là 1 series (format "general", bar_vertical).

    Ẩn mục 0% ở mọi cột. Câu SA-Likert (có thang đo) sắp giảm dần theo điểm thang, khớp
    với chart Total; các câu khác giữ thứ tự tự nhiên.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    q : dict
        Entry câu hỏi.
    group : dict
        1 banner group trong ``q["breakdowns"]`` (key ``columns``).
    tmpl : dict
        Map role → chartSpace template (phải có "col").
    l, t, w, h : pptx.util.Emu
        Vị trí và kích thước chart.

    Returns
    -------
    None
    """
    choices = q["choices"]
    cols = group["columns"]
    choices = [c for c in choices
               if any(col.get("percents", {}).get(c["code"], 0) > 0 for col in cols)]
    if not choices:
        return
    choices = _sort_scale_desc(q, choices)
    codes  = [c["code"] for c in choices]
    labels = _shorten_labels(choices)
    cd = CategoryChartData()
    cd.categories = labels
    for col in cols:
        cd.add_series(col["label"], _v100(col.get("percents", {}), codes))
    _clone_chart(slide, tmpl["col"], XL_CHART_TYPE.COLUMN_CLUSTERED, l, t, w, h, cd)


def _build_breakdown_bar(slide, q, group, tmpl, l, t, w, h, *,
                         theme: "_Theme" = GENERAL_THEME) -> None:
    """Vẽ chart breakdown bar ngang clustered — mỗi cột breakdown là 1 series, thứ tự giống chart Total (lớn nhất ở trên).

    Mọi chart bar MA đều ẩn mục 0%; với câu có >= MA_CROSSTAB_MIN_ITEMS lựa chọn, áp
    thêm ngưỡng MA_CROSSTAB_MIN_PCT (theo % Total). Có legend khi group có >1 cột.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    q : dict
        Entry câu hỏi.
    group : dict
        1 banner group (key ``columns``).
    tmpl : dict
        Map role → chartSpace template (dùng "bar").
    l, t, w, h : pptx.util.Emu
        Vị trí và kích thước chart.
    theme : _Theme, mặc định GENERAL_THEME
        Theme (dùng ``chart_palette``).

    Returns
    -------
    None
    """
    choices = q["choices"]
    cols = group["columns"]
    total_pct = q.get("total", {}).get("percents", {})
    if len(choices) >= MA_CROSSTAB_MIN_ITEMS:
        choices = [c for c in choices if total_pct.get(c["code"], 0) >= MA_CROSSTAB_MIN_PCT]
    else:
        choices = [c for c in choices if total_pct.get(c["code"], 0) > 0]
    if not choices:
        return
    codes  = [c["code"] for c in choices]
    labels = _shorten_labels(choices)
    order = sorted(range(len(codes)), key=lambda i: total_pct.get(codes[i], 0))
    codes  = [codes[i]  for i in order]
    labels = [labels[i] for i in order]
    cd = CategoryChartData()
    cd.categories = labels
    for col in cols:
        cd.add_series(col["label"], _v100(col.get("percents", {}), codes))
    _clone_chart(slide, tmpl["bar"], XL_CHART_TYPE.BAR_CLUSTERED, l, t, w, h, cd,
                 legend_n=len(cols) if len(cols) > 1 else None,
                 palette=theme.chart_palette)


def _build_breakdown_stacked(slide, q, group, tmpl, l, t, w, h, *,
                             horizontal: bool = False) -> None:
    """Vẽ chart breakdown 100%-stacked cho câu nhiều lựa chọn (> STACKED_THRESHOLD).

    Categories = các cột subgroup (VD Male / Female), kèm base.
    Series     = các lựa chọn (item), đã lọc 0%.
    Hiện không có lời gọi nào trong module này, và hằng STACKED_THRESHOLD không còn
    được định nghĩa.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    q : dict
        Entry câu hỏi.
    group : dict
        1 banner group (key ``columns``).
    tmpl : dict
        Map role → chartSpace template.
    l, t, w, h : pptx.util.Emu
        Vị trí và kích thước chart.
    horizontal : bool, mặc định False
        True → BAR_STACKED_100 (template "bar", cho câu MA bar_horizontal);
        False → COLUMN_STACKED_100 (template "stacked").

    Returns
    -------
    None
    """
    choices = q["choices"]
    cols = group["columns"]
    choices = [c for c in choices
               if any(col.get("percents", {}).get(c["code"], 0) > 0 for col in cols)]
    if not choices:
        return
    cd = CategoryChartData()
    cd.categories = [_col_label_with_base(col) for col in cols]
    choice_labels = _shorten_labels(choices)
    for choice, choice_label in zip(choices, choice_labels):
        cd.add_series(
            choice_label,
            [round(col.get("percents", {}).get(choice["code"], 0.0) * 100.0, 4)
             for col in cols],
        )
    if horizontal:
        _clone_chart(slide, tmpl["bar"], XL_CHART_TYPE.BAR_STACKED_100,
                     l, t, w, h, cd)
    else:
        _clone_chart(slide, tmpl["stacked"], XL_CHART_TYPE.COLUMN_STACKED_100,
                     l, t, w, h, cd)


def _add_multiline_text(slide, left, top, width, height, lines: list[str], *,
                        font_size: int = 9, bold: bool = True,
                        color: RGBColor | None = None,
                        font_name: str = "Arial") -> None:
    """Thêm textbox nhỏ căn giữa, mỗi chuỗi trong ``lines`` là 1 paragraph riêng (không nối bằng dấu phân cách trên 1 dòng).

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    left, top, width, height : pptx.util.Emu
        Vị trí và kích thước textbox.
    lines : list of str
        Các dòng text.
    font_size : int, mặc định 9
        Cỡ chữ (pt).
    bold : bool, mặc định True
        In đậm.
    color : pptx.dml.color.RGBColor hoặc None, mặc định None
        Màu chữ; None = giữ mặc định.
    font_name : str, mặc định "Arial"
        Tên font.

    Returns
    -------
    None
    """
    txb = slide.shapes.add_textbox(left, top, width, height)
    tf = txb.text_frame
    _set_txbody_margins(tf, anchor="ctr")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = line
        r.font.size = Pt(font_size)
        r.font.bold = bold
        if color:
            r.font.color.rgb = color
        _set_run_font(r, font_name)


def _add_donut_center_text(slide, l, t, w, h, lines: list[str], *,
                           theme: "_Theme" = GENERAL_THEME) -> None:
    """Thêm textbox Mean/NPS nhỏ nằm trong lỗ donut (holeSize=55% bán kính, xem donut.xml).

    Plot area của vòng donut được ghim thủ công vào phần trên DONUT_RING_FRAC của
    khung chart (xem _set_donut_layout), nên tâm dọc của nó đúng bằng
    DONUT_CENTER_Y_FRAC — không còn là heuristic render-rồi-kiểm-tra. Hộp rộng 2/5 và
    cao 1/6 khung chart, căn giữa ngang.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    l, t, w, h : pptx.util.Emu
        Khung của chart donut (không phải của textbox).
    lines : list of str
        Các dòng text (từ _mean_nps_lines).
    theme : _Theme, mặc định GENERAL_THEME
        Theme (dùng ``text_color``, ``font_name``).

    Returns
    -------
    None
    """
    box_w = Emu(int(w) * 2 // 5)
    box_h = Emu(int(h) // 6)
    box_l = Emu(int(l) + (int(w) - int(box_w)) // 2)
    box_t = Emu(int(t) + int(int(h) * DONUT_CENTER_Y_FRAC) - int(box_h) // 2)
    _add_multiline_text(slide, box_l, box_t, box_w, box_h, lines,
                        font_size=9, bold=True, color=theme.text_color,
                        font_name=theme.font_name or "Arial")


def _build_donut(slide, q, tmpl, l, t, w, h, *,
                 theme: "_Theme" = GENERAL_THEME) -> None:
    """Vẽ chart donut Total cho câu SA (chart_type donut_stacked).

    Mọi lựa chọn (kể cả 0%) đều nằm trong legend, nhưng slice/nhãn 0% bị ẩn trên chart.
    Thứ tự: câu có thang đo giảm dần theo điểm thang, câu không thang đo theo % Total
    giảm dần (xem _order_sa_choices). Nếu total có ``mean`` thì thêm Mean/NPS giữa lỗ
    donut (_add_donut_center_text).

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    q : dict
        Entry câu hỏi.
    tmpl : dict
        Map role → chartSpace template (dùng "donut").
    l, t, w, h : pptx.util.Emu
        Vị trí và kích thước chart.
    theme : _Theme, mặc định GENERAL_THEME
        Theme (dùng ``donut_palette``, màu/font chữ Mean).

    Returns
    -------
    None
    """
    choices = q["choices"]
    pcts = q.get("total", {}).get("percents", {})
    if not choices:
        return
    choices = _order_sa_choices(q, choices)
    codes  = [c["code"] for c in choices]
    labels = _shorten_labels(choices)
    cd = CategoryChartData()
    cd.categories = labels
    cd.add_series("Total", _v100(pcts, codes))
    _clone_chart(slide, tmpl["donut"], XL_CHART_TYPE.DOUGHNUT, l, t, w, h, cd,
                 per_point=True, palette=theme.donut_palette, legend_n=len(labels),
                 hide_zero_labels=True, donut_ring_frac=DONUT_RING_FRAC)
    center_lines = _mean_nps_lines(q.get("total", {}))
    if center_lines:
        _add_donut_center_text(slide, l, t, w, h, center_lines, theme=theme)


def _add_stack_top_labels(slide, l, t, w, band_h, lines_per_col: list[list[str]], *,
                          theme: "_Theme" = GENERAL_THEME) -> None:
    """Thêm 1 textbox Mean/NPS 2 dòng ("7.2" / "-5.0") nhỏ cho mỗi cột của chart stacked, nằm trong dải trên được dành riêng.

    Mỗi textbox căn giữa theo ô ngang riêng của cột đó (w / n, khớp cách PowerPoint
    căn bar của 1 category trong ô bằng nhau của nó — cùng giả định category axis dùng
    mặc định), bên trong dải (l, t, w, band_h). Caller đã thu nhỏ chart thật để bắt
    đầu bên dưới dải này, nên không phụ thuộc việc ước lượng plot area thật render ở
    đâu; 2 phần không thể chồng nhau.

    Một caption 2 dòng "Mean" / "NPS" duy nhất được thêm 1 lần, bên trái cột đầu tiên
    (trong khoảng trống trước mép trái chart), thẳng hàng với giá trị từng cột — thay vì
    lặp nhãn "Mean:"/"NPS:" trên mọi cột. Chỉ ghi "NPS" nếu ít nhất 1 cột có giá trị nps.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    l, t, w : pptx.util.Emu
        Vị trí trái, trên và chiều rộng dải (= chiều rộng chart).
    band_h : int
        Chiều cao dải nhãn (EMU).
    lines_per_col : list of list of str
        Mỗi phần tử là các dòng của 1 cột (từ _mean_nps_compact); [] = bỏ qua cột đó.
    theme : _Theme, mặc định GENERAL_THEME
        Theme (dùng ``text_color``, ``caption_color``, ``font_name``).

    Returns
    -------
    None
    """
    n = len(lines_per_col)
    if n == 0:
        return
    col_w = int(w) // n
    box_w = Emu(int(col_w * 0.92))
    box_h = Emu(int(band_h))

    # Only label "NPS" if at least one column actually has an nps value —
    # a Mean-only Ordinal question (no NPS stat) should show just "Mean".
    has_nps = any(len(lines) > 1 for lines in lines_per_col)
    caption = ["Mean", "NPS"] if has_nps else ["Mean"]
    caption_l = Emu(max(0, int(l) - int(box_w)))
    font_name = theme.font_name or "Arial"
    _add_multiline_text(slide, caption_l, Emu(int(t)), box_w, box_h,
                        caption, font_size=7, bold=True, color=theme.caption_color,
                        font_name=font_name)

    for i, lines in enumerate(lines_per_col):
        if not lines:
            continue
        col_l = int(l) + i * col_w
        box_l = Emu(col_l + (col_w - int(box_w)) // 2)
        _add_multiline_text(slide, box_l, Emu(int(t)), box_w, box_h, lines,
                            font_size=7, bold=True, color=theme.text_color,
                            font_name=font_name)


def _build_stacked(slide, q, breakdowns, tmpl, l, t, w, h, *,
                   theme: "_Theme" = GENERAL_THEME) -> None:
    """Vẽ chart 100%-stacked cột dọc gộp mọi banner group — mỗi lựa chọn là 1 series, dùng cùng màu ``donut_palette`` theo lựa chọn để 2 chart khớp nhau.

    Hiện mọi lựa chọn (kể cả lựa chọn 0% ở mọi cột) để legend luôn khớp danh sách đầy
    đủ của donut — thứ tự sau-sắp-xếp của donut (_order_sa_choices) là nguồn chuẩn cho
    cả thứ tự item trong cột lẫn thứ tự legend của stack.

    Series luôn được thêm theo đúng thứ tự lựa chọn đã sắp của donut (SA-Nominal /
    SA-Ordinal / Matrix-SA như nhau) — không đảo. Legend của chart NÀY trong PowerPoint
    có thể hiện ngược thứ tự thêm series khi label đủ dài để ép legend 1 cột (đã gặp ở
    câu label dài như S10/A5/B6) — chấp nhận là edge case đã biết thay vì bù trừ, vì 1
    quy tắc đảo theo độ dài label đã thử và bị loại: nó sửa được các ca label dài
    nhưng lại đảo sai thứ tự ở các câu Nominal (label ngắn hơn) vốn đã đúng khi không
    đảo.

    Nếu có cột mang ``mean``, phần trên STACK_MEAN_BAND_FRAC của khung được dành cho
    nhãn Mean/NPS (_add_stack_top_labels) và chart bị thu nhỏ/dời xuống tương ứng.
    Không vẽ gì nếu không có cột hoặc lựa chọn nào.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích.
    q : dict
        Entry câu hỏi.
    breakdowns : list of dict
        Các banner group (mỗi cái có ``columns``); mọi cột được gộp thành category.
    tmpl : dict
        Map role → chartSpace template (dùng "stacked").
    l, t, w, h : pptx.util.Emu
        Khung dành cho chart (kể cả dải nhãn Mean).
    theme : _Theme, mặc định GENERAL_THEME
        Theme (dùng ``donut_palette``).

    Returns
    -------
    None
    """
    choices = q["choices"]
    all_cols, xlabels = [], []
    for bd in breakdowns:
        for col in bd["columns"]:
            all_cols.append(col)
            xlabels.append(_col_label_with_base(col))
    if not all_cols or not choices:
        return
    choices = _order_sa_choices(q, choices)
    palette = theme.donut_palette
    color_map = {c["code"]: palette[i % len(palette)]
                 for i, c in enumerate(choices)}
    shortened = {c["code"]: lbl for c, lbl in zip(choices, _shorten_labels(choices))}
    cd = CategoryChartData()
    cd.categories = xlabels
    series_colors = []
    for choice in choices:
        cd.add_series(
            shortened[choice["code"]],
            [round(col.get("percents", {}).get(choice["code"], 0.0) * 100.0, 4)
             for col in all_cols],
        )
        series_colors.append(color_map[choice["code"]])

    # Mean/NPS (Step 3c Ordinal questions) sits above each column, in a
    # reserved band carved out of the TOP of this function's own (l, t, w, h)
    # allocation — the chart itself is shrunk/shifted down to make room, so
    # the label band and the chart body never overlap.
    mean_lines = [_mean_nps_compact(col) for col in all_cols]
    if any(mean_lines):
        chart_t = Emu(int(t) + int(int(h) * STACK_MEAN_BAND_FRAC))
        chart_h = Emu(int(h) - int(int(h) * STACK_MEAN_BAND_FRAC))
        _add_stack_top_labels(slide, l, t, w, int(int(h) * STACK_MEAN_BAND_FRAC), mean_lines,
                              theme=theme)
    else:
        chart_t, chart_h = t, h

    _clone_chart(slide, tmpl["stacked"], XL_CHART_TYPE.COLUMN_STACKED_100, l, chart_t, w, chart_h, cd,
                series_colors=series_colors,
                hide_zero_labels=True, legend_n=len(choices))


# ── Slide builder ─────────────────────────────────────────────────────────────

def _build_slide(prs, layout, q, page_num, tmpl, *, title_suffix: str = "") -> None:
    """Dựng 1 slide appendix format "general" cho 1 câu hỏi (slide trắng, mọi phần tử tự vẽ).

    Vẽ thanh footer cam, title (cỡ chữ 30/22/18 tuỳ độ dài), rồi chart theo
    ``chart_type``: "donut_stacked" (donut Total + stacked gộp breakdown — Layout A),
    "bar_horizontal" (MA: Total + tối đa MAX_GROUPS_PER_SLIDE breakdown, 3 cột bằng
    nhau — Layout C), còn lại/"bar_vertical" (cột dọc Total + mỗi group 1 chart cột
    bên phải — Layout B). Cuối cùng thêm Q-label, speaker note (loại câu hỏi + lưu ý
    cross-tab MA nếu có) và số trang. Được gọi qua closure ``add_slide`` trong
    _generate_general.

    Parameters
    ----------
    prs : pptx.presentation.Presentation
        Presentation đích.
    layout : pptx.slide.SlideLayout
        Layout trắng (slide_layouts[6]).
    q : dict
        Entry câu hỏi trong chart_data.json (breakdowns có thể đã bị chia chunk).
    page_num : int
        Số trang ghi ở góc dưới phải.
    tmpl : dict
        Map role → chartSpace template ("bar", "col", "donut", "stacked").
    title_suffix : str, mặc định ""
        Hậu tố nối vào title cho slide tiếp nối, VD "(1)", "(2)".

    Returns
    -------
    None
    """
    slide = prs.slides.add_slide(layout)
    chart_type = q.get("chart_type", "bar_vertical")
    breakdowns = q.get("breakdowns", [])
    n_groups   = len(breakdowns)
    note_lines = [f"Question type: {_question_type_label(q)}"]

    q_label    = _shorten_label(q.get("label", ""))
    slide_title = q.get("title") or q_label
    title_text = f"{slide_title} {title_suffix}".strip() if title_suffix else slide_title

    _add_rect(slide, FOOTER_L, FOOTER_T, FOOTER_W, FOOTER_H, C_ORANGE)
    title_font = 18 if len(title_text) > 120 else 22 if len(title_text) > 80 else 30
    _add_text(slide, TITLE_L, TITLE_T, TITLE_W, TITLE_H,
              title_text, font_size=title_font, bold=True, color=C_NAVY)

    if chart_type == "donut_stacked":
        _add_section_label(slide, DT_TOTAL_L, DT_TOTAL_T, DT_TOTAL_W, "Total")
        _build_donut(slide, q, tmpl, DT_LEFT_L, DT_LEFT_T, DT_LEFT_W, DT_LEFT_H)
        if breakdowns:
            combined = " / ".join(bd["group_label"] for bd in breakdowns)
            _add_section_label(slide, DT_RIGHT_LBL_L, DT_RIGHT_LBL_T,
                               DT_RIGHT_LBL_W, combined)
            _build_stacked(slide, q, breakdowns, tmpl,
                           DT_RIGHT_L, DT_RIGHT_T, DT_RIGHT_W, DT_RIGHT_H)
    elif chart_type == "bar_horizontal":
        # MA: Total + up to MAX_GROUPS_PER_SLIDE breakdowns, 3 equal-width columns.
        _add_section_label(slide, _bh_col_l(0), BH_LBL_T, BH_COL_W, "Total")
        _build_total_bar(slide, q, tmpl, _bh_col_l(0), BH_CHART_T, BH_COL_W, BH_CHART_H)
        for gi, bd in enumerate(breakdowns[:MAX_GROUPS_PER_SLIDE]):
            col_l = _bh_col_l(gi + 1)
            _add_section_label(slide, col_l, BH_LBL_T, BH_COL_W, bd["group_label"])
            _build_breakdown_bar(slide, q, bd, tmpl,
                                 col_l, BH_CHART_T, BH_COL_W, BH_CHART_H)
        if breakdowns and len(q.get("choices", [])) >= MA_CROSSTAB_MIN_ITEMS:
            note_lines.append(MA_CROSSTAB_NOTE)

    else:
        _add_section_label(slide, BR_TOTAL_L, BR_TOTAL_T, BR_TOTAL_W, "Total")
        _build_total_col(slide, q, tmpl, BR_LEFT_L, BR_LEFT_T, BR_LEFT_W, BR_LEFT_H)

        if breakdowns:
            total_span = int(BR_RIGHT_BOTTOM - BR_RIGHT_FIRST_T)
            per_group  = total_span // max(n_groups, 1)
            chart_h    = per_group - int(SECTION_TO_CHART)
            for gi, bd in enumerate(breakdowns):
                lbl_t   = int(BR_RIGHT_FIRST_T) + gi * per_group
                chart_t = lbl_t + int(SECTION_TO_CHART)
                _add_section_label(slide, BR_RIGHT_LBL_L, Emu(lbl_t),
                                   BR_RIGHT_LBL_W, bd["group_label"])
                _build_breakdown_col(slide, q, bd, tmpl,
                                         BR_RIGHT_L, Emu(chart_t),
                                         BR_RIGHT_W, Emu(chart_h))

    q_base = q.get("total", {}).get("base", "XX")
    _add_q_label(slide, Q_LABEL_L, Q_LABEL_T, Q_LABEL_W, Q_LABEL_H,
                 q.get("question", ""), q_label, q_base)
    _set_slide_note(slide, "\n".join(note_lines))
    _add_text(slide, PAGE_L, PAGE_T, PAGE_W, PAGE_H,
              str(page_num), font_size=8, color=C_QBASE,
              align=PP_ALIGN.RIGHT, anchor="ctr")


# ── "default"-format slide builder ────────────────────────────────────────────
#
# Unlike the general format (which builds every slide from scratch — a plain
# add_shape rectangle for the footer bar, manual textboxes for title/Q-label/
# page number — see _build_slide above), "default"-format slides are built on
# the bundled appendix_templates/default_template.pptx's own "use_dz" slide
# layout, so all of the company-branded background bars/colors come for free
# from that layout/master and never need to be redrawn in code. Only the
# TWO placeholders add_slide() does NOT auto-instantiate from a layout —
# sldNum (idx 10) and footer (idx 11), both literal <p:sp> shapes in the
# layout's own spTree rather than "special" auto-generated ones — need to be
# cloned in manually per slide; see _default_find_ph / _default_new_slide.

def _default_find_ph(layout_element, idx: int):
    """Tìm ``<p:sp>`` của placeholder ``idx`` trực tiếp trong spTree của slide layout (hoặc slide).

    Dùng cho sldNum/footer, vốn không được add_slide() của python-pptx tự copy từ
    layout (chỉ các ph không có thuộc tính ``type`` đặc biệt, VD các ph "body" idx
    12/13/14 của format này, mới được tự tạo).

    Parameters
    ----------
    layout_element : lxml.etree._Element
        Phần tử XML gốc của layout/slide (``layout._element``).
    idx : int
        Chỉ số placeholder (VD 10 = số trang, 11 = footer).

    Returns
    -------
    lxml.etree._Element hoặc None
        ``<p:sp>`` tìm được, hoặc None nếu không có.
    """
    spTree = layout_element.find(qn("p:cSld")).find(qn("p:spTree"))
    for sp in spTree.findall(qn("p:sp")):
        ph = sp.find(qn("p:nvSpPr") + "/" + qn("p:nvPr") + "/" + qn("p:ph"))
        if ph is not None and ph.get("idx") == str(idx):
            return sp
    return None


def _default_set_first_slide_num(prs, start_page: int) -> None:
    """Đặt số slide bắt đầu của presentation cho format "default" để tôn trọng ``--start-page``.

    Số trang của format này là field ``<a:fld type="slidenum">`` tự cập nhật thật (clone
    từ layout, xem _default_new_slide) chứ không phải textbox số trang thường như
    format "general" — nó luôn phản ánh vị trí thật của slide trong deck. Để áp dụng
    ``--start-page`` khác mặc định giống format "general", hàm đặt "first slide number"
    cấp presentation (PowerPoint: Design > Slide Size > Number slides from), làm mọi
    field tự động lệch cùng 1 khoảng. Không làm gì khi start_page == 1.

    Parameters
    ----------
    prs : pptx.presentation.Presentation
        Presentation đích.
    start_page : int
        Số trang của slide đầu tiên.

    Returns
    -------
    None
    """
    if start_page != 1:
        prs.part._element.set("firstSlideNum", str(start_page))


def _default_new_slide(prs, layout, sldnum_sp, ftr_sp):
    """Thêm slide mới từ layout "use_dz" của format "default".

    Placeholder idx 12/13/14 có sẵn nhờ add_slide(); idx 14 (placeholder nội dung lớn
    "Area for charting" không dùng — slide format "default" đặt chart thủ công giống
    format "general") bị xoá; idx 10 (số trang) và 11 (footer) được clone từ chính các
    ``<p:sp>`` template của layout (caller chụp 1 lần — xem _default_load_base /
    _generate_default).

    Shape id của các bản clone được gán lại giá trị chưa dùng trên slide này — các
    ``<p:sp>`` template của layout mang id cứng (VD sldNum id="3") trùng với id mà
    add_slide() tự gán cho idx 12/13/14 trên CHÍNH slide này (VD placeholder title cũng
    nhận id="3") — bug trùng id có thật, từng render thành textbox title bị chồng/nhân
    đôi trong PowerPoint (2 shape cùng id khiến hành vi render không xác định).

    Parameters
    ----------
    prs : pptx.presentation.Presentation
        Presentation đích.
    layout : pptx.slide.SlideLayout
        Layout "use_dz".
    sldnum_sp : lxml.etree._Element hoặc None
        ``<p:sp>`` template của placeholder số trang (idx 10); None → bỏ qua.
    ftr_sp : lxml.etree._Element hoặc None
        ``<p:sp>`` template của placeholder footer (idx 11); None → bỏ qua.

    Returns
    -------
    pptx.slide.Slide
        Slide vừa tạo.
    """
    slide = prs.slides.add_slide(layout)
    spTree = slide.shapes._spTree
    for shp in list(slide.shapes):
        if shp.is_placeholder and shp.placeholder_format.idx == 14:
            shp._element.getparent().remove(shp._element)
    next_id = max((shp.shape_id for shp in slide.shapes), default=1) + 1
    for sp in (sldnum_sp, ftr_sp):
        if sp is None:
            continue
        clone = copy.deepcopy(sp)
        clone.find(qn("p:nvSpPr")).find(qn("p:cNvPr")).set("id", str(next_id))
        next_id += 1
        spTree.append(clone)
    return slide


def _default_set_footer(slide, question: str, label: str, base) -> None:
    """Ghi footer (placeholder idx 11) của format "default": 1 run màu xám duy nhất — "Q17_R1.  {label}  (N=249)".

    Khác _add_q_label 3 màu của format "general", khớp style footer 1 run của chính
    template bundled. Font DEFAULT_FONT, màu DEFAULT_C_GRAY.

    Parameters
    ----------
    slide : pptx.slide.Slide
        Slide đích (phải có placeholder idx 11, xem _default_new_slide).
    question : str
        Mã câu hỏi.
    label : str
        Nội dung câu hỏi (đã rút gọn).
    base : int hoặc str
        Base Total.

    Returns
    -------
    None

    Raises
    ------
    KeyError
        Nếu slide không có placeholder idx 11.
    """
    ph = slide.placeholders[11]
    tf = ph.text_frame
    tf.text = f"{question}.  {label}  (N={base})"
    run = tf.paragraphs[0].runs[0]
    run.font.color.rgb = DEFAULT_C_GRAY
    _set_run_font(run, DEFAULT_FONT)


def _build_slide_default(prs, layout, q, page_num, tmpl, sldnum_sp, ftr_sp,
                         section_label: str, *, title_suffix: str = "") -> None:
    """Dựng 1 slide appendix format "default" (style công ty) cho 1 câu hỏi.

    Tạo slide bằng _default_new_slide, ghi ``section_label`` vào placeholder idx 12 và
    title vào idx 13. Chart: "donut_stacked" → donut Total + stacked gộp breakdown;
    mọi chart_type khác (bar_horizontal của MA VÀ fallback bar_vertical của câu
    SA-Nominal nhiều lựa chọn) → layout 3 cột bar ngang duy nhất của format này (template
    bundled chỉ minh hoạ style bar ngang 3 cột, không có style cột dọc). Cuối cùng ghi
    footer và speaker note. Số trang là field tự động nên ``page_num`` không được dùng
    để vẽ. Được gọi qua closure ``add_slide`` trong _generate_default.

    Parameters
    ----------
    prs : pptx.presentation.Presentation
        Presentation đích.
    layout : pptx.slide.SlideLayout
        Layout "use_dz".
    q : dict
        Entry câu hỏi trong chart_data.json.
    page_num : int
        Số trang (không dùng trực tiếp — xem _default_set_first_slide_num).
    tmpl : dict
        Map role → chartSpace template ("bar", "donut", "stacked").
    sldnum_sp : lxml.etree._Element hoặc None
        ``<p:sp>`` template số trang (idx 10).
    ftr_sp : lxml.etree._Element hoặc None
        ``<p:sp>`` template footer (idx 11).
    section_label : str
        Text ô tag chương ("PHỤ LỤC"/"APPENDIX" hoặc giá trị ghi đè).
    title_suffix : str, mặc định ""
        Hậu tố title cho slide tiếp nối, VD "(1)".

    Returns
    -------
    None
    """
    slide = _default_new_slide(prs, layout, sldnum_sp, ftr_sp)
    theme = DEFAULT_THEME
    chart_type = q.get("chart_type", "bar_vertical")
    breakdowns = q.get("breakdowns", [])
    note_lines = [f"Question type: {_question_type_label(q)}"]

    q_label    = _shorten_label(q.get("label", ""))
    slide_title = q.get("title") or q_label
    title_text = f"{slide_title} {title_suffix}".strip() if title_suffix else slide_title

    slide.placeholders[12].text_frame.text = section_label
    slide.placeholders[13].text_frame.text = title_text

    if chart_type == "donut_stacked":
        _add_section_label(slide, DEFAULT_DT_TOTAL_L, DEFAULT_DT_TOTAL_T, DEFAULT_DT_TOTAL_W,
                           "Total", height=Emu(219456), theme=theme)
        _build_donut(slide, q, tmpl, DEFAULT_DT_LEFT_L, DEFAULT_DT_LEFT_T,
                    DEFAULT_DT_LEFT_W, DEFAULT_DT_LEFT_H, theme=theme)
        if breakdowns:
            combined = " / ".join(bd["group_label"] for bd in breakdowns)
            _add_section_label(slide, DEFAULT_DT_RIGHT_LBL_L, DEFAULT_DT_RIGHT_LBL_T,
                               DEFAULT_DT_RIGHT_LBL_W, combined,
                               height=Emu(219456), theme=theme)
            _build_stacked(slide, q, breakdowns, tmpl,
                           DEFAULT_DT_RIGHT_L, DEFAULT_DT_RIGHT_T,
                           DEFAULT_DT_RIGHT_W, DEFAULT_DT_RIGHT_H, theme=theme)
    else:
        # bar_horizontal (MA) AND the general format's bar_vertical fallback
        # (large-choice SA-Nominal) both map to "default"-format's one
        # non-donut layout — the bundled template only demonstrates a
        # horizontal-bar 3-column style, not a vertical-column one (see the
        # module comment above _default_find_ph / the "'default' format
        # geometry" constants block).
        _add_section_label(slide, _default_bh_col_l(0), DEFAULT_BH_LBL_T, DEFAULT_BH_COL_W,
                           "Total", height=Emu(219456), theme=theme)
        _build_total_bar(slide, q, tmpl, _default_bh_col_l(0), DEFAULT_BH_CHART_T,
                         DEFAULT_BH_COL_W, DEFAULT_BH_CHART_H, theme=theme)
        for gi, bd in enumerate(breakdowns[:MAX_GROUPS_PER_SLIDE]):
            col_l = _default_bh_col_l(gi + 1)
            _add_section_label(slide, col_l, DEFAULT_BH_LBL_T, DEFAULT_BH_COL_W,
                               bd["group_label"], height=Emu(219456), theme=theme)
            _build_breakdown_bar(slide, q, bd, tmpl,
                                 col_l, DEFAULT_BH_CHART_T, DEFAULT_BH_COL_W, DEFAULT_BH_CHART_H,
                                 theme=theme)
        if breakdowns and len(q.get("choices", [])) >= MA_CROSSTAB_MIN_ITEMS:
            note_lines.append(MA_CROSSTAB_NOTE)

    q_base = q.get("total", {}).get("base", "XX")
    _default_set_footer(slide, q.get("question", ""), q_label, q_base)
    _set_slide_note(slide, "\n".join(note_lines))


# ── Template loading ──────────────────────────────────────────────────────────

def _load_templates(templates_dir: str, *,
                    roles: tuple[str, ...] = ("bar", "col", "donut", "stacked"),
                    extractor_hint: str = "extract_chart_templates.py"):
    """Nạp các phần tử chartSpace chart-style bundled từ file XML.

    4 role (bar/col/donut/stacked) cho format "general", 3 role (bar/donut/stacked,
    không có "col") cho "default" — xem ``roles``. Mỗi role đọc từ ``{role}.xml``.

    Parameters
    ----------
    templates_dir : str
        Thư mục chứa các file XML.
    roles : tuple of str, mặc định ("bar", "col", "donut", "stacked")
        Các role cần nạp.
    extractor_hint : str, mặc định "extract_chart_templates.py"
        Tên script trích xuất, ghi vào thông báo lỗi khi thiếu file.

    Returns
    -------
    dict
        Map role → phần tử ``<c:chartSpace>``.

    Raises
    ------
    RuntimeError
        Nếu thiếu file XML của 1 role.
    """
    base = Path(templates_dir)
    tmpl = {}
    for role in roles:
        path = base / f"{role}.xml"
        if not path.exists():
            raise RuntimeError(
                f"Chart template '{path}' missing. Run "
                f"{extractor_hint} to regenerate.")
        tmpl[role] = parse_xml(path.read_bytes())
    return tmpl


def _general_templates_dir() -> str:
    """Trả về đường dẫn thư mục chart_templates bundled (format "general") trong package đã cài.

    Returns
    -------
    str
    """
    return str(Path(__file__).parent / "chart_templates")


def _default_templates_dir() -> str:
    """Trả về đường dẫn thư mục chart_templates_default bundled (format "default").

    Returns
    -------
    str
    """
    return str(Path(__file__).parent / "chart_templates_default")


def _default_pptx_path() -> str:
    """Trả về đường dẫn file .pptx nền bundled (đã xoá hết slide) của format "default".

    Xem module docstring của tools/extract_chart_templates_default.py để biết vì sao
    file này không có slide nào.

    Returns
    -------
    str
        Đường dẫn tới appendix_templates/default_template.pptx.
    """
    return str(Path(__file__).parent / "appendix_templates" / "default_template.pptx")


def _default_load_base(pptx_path: str):
    """Mở file .pptx nền của format "default" và trả về (prs, use_dz_layout, sldnum_sp_template, ftr_sp_template).

    Hai phần tử cuối là các ``<p:sp>`` deep-copy được của placeholder sldNum/footer,
    chụp từ chính layout vì add_slide() không tự copy 2 loại ph này (xem
    _default_new_slide).

    Parameters
    ----------
    pptx_path : str
        Đường dẫn file .pptx nền (bundled hoặc ghi đè qua ``default_pptx``).

    Returns
    -------
    tuple
        (Presentation, SlideLayout "use_dz", ``<p:sp>`` idx 10 hoặc None,
        ``<p:sp>`` idx 11 hoặc None).

    Raises
    ------
    RuntimeError
        Nếu file không có slide layout tên "use_dz".
    """
    prs = Presentation(pptx_path)
    layout = next((l for l in prs.slide_layouts if l.name == "use_dz"), None)
    if layout is None:
        raise RuntimeError(
            f"Slide layout 'use_dz' not found in '{pptx_path}' — the bundled "
            "\"default\"-format template may be corrupted or was replaced incorrectly.")
    layout_el = layout._element
    sldnum_sp = _default_find_ph(layout_el, 10)
    ftr_sp    = _default_find_ph(layout_el, 11)
    return prs, layout, sldnum_sp, ftr_sp


# Default customer-logo choice — the bundled template already ships with the
# Acecook logo placed top-right of the Q&Me one (see _default_apply_customer_logo).
DEFAULT_LOGO = "acecook"


def _default_apply_customer_logo(prs, logo: str | None) -> None:
    """Thay hoặc xoá ảnh logo khách hàng nằm bên phải logo Q&Me trên mọi slide format "default".

    Cả 2 logo đều nằm sẵn trong slide master của template bundled, nên tự hiện trên mọi
    slide — xem tên shape "CustomerLogo"/"QMeLogo" đặt trong default_template.pptx.
    Logo Q&Me không bao giờ bị động tới. Không làm gì nếu master không có shape
    "CustomerLogo".

    Giá trị ``logo`` (không phân biệt hoa thường):
        "acecook" (mặc định) — không làm gì, giữ nguyên ảnh Acecook bundled.
        "none"              — xoá ảnh logo khách hàng VÀ đường kẻ dọc phân cách giữa
                               nó và logo Q&Me ("LogoDivider" — nếu không sẽ còn trơ 1
                               dấu "|" không có gì phía sau), chỉ còn logo Q&Me.
        giá trị khác        — coi là đường dẫn tới ảnh logo thay thế; ảnh Acecook bị
                               xoá và ảnh mới được chèn vào đúng ô đó, scale (giữ tỷ lệ
                               riêng của ảnh) để vừa trong khung của ảnh gốc và căn
                               giữa trong khung. Đường kẻ phân cách được giữ — vẫn còn
                               2 logo cần ngăn cách.

    Parameters
    ----------
    prs : pptx.presentation.Presentation
        Presentation format "default" (đã nạp từ _default_load_base).
    logo : str hoặc None
        "acecook" | "none" | đường dẫn ảnh; None/rỗng coi như DEFAULT_LOGO.

    Returns
    -------
    None

    Raises
    ------
    FileNotFoundError
        Nếu ``logo`` là đường dẫn ảnh không tồn tại.
    """
    logo = (logo or DEFAULT_LOGO).strip()
    if logo.lower() == DEFAULT_LOGO:
        return

    master = prs.slide_masters[0]
    pic_shape = next((s for s in master.shapes if s.name == "CustomerLogo"), None)
    if pic_shape is None:
        return  # template has no customer-logo slot to touch

    box_l, box_t = pic_shape.left, pic_shape.top
    box_w, box_h = pic_shape.width, pic_shape.height
    pic_shape._element.getparent().remove(pic_shape._element)

    if logo.lower() == "none":
        divider = next((s for s in master.shapes if s.name == "LogoDivider"), None)
        if divider is not None:
            divider._element.getparent().remove(divider._element)
        return

    logo_path = Path(logo)
    if not logo_path.exists():
        raise FileNotFoundError(f"Customer logo image not found: {logo_path}")

    image_part, rId = master.part.get_or_add_image_part(str(logo_path))
    native_w, native_h = image_part.scale(None, None)
    fit = min(int(box_w) / int(native_w), int(box_h) / int(native_h))
    final_w = int(native_w * fit)
    final_h = int(native_h * fit)
    final_x = int(box_l) + (int(box_w) - final_w) // 2
    final_y = int(box_t) + (int(box_h) - final_h) // 2
    master.shapes._spTree.add_pic(
        master.shapes._next_shape_id, "CustomerLogo", logo_path.name,
        rId, final_x, final_y, final_w, final_h,
    )


# ── Public API ────────────────────────────────────────────────────────────────

def _safe_print(msg: str) -> None:
    """In thông báo ra console; nếu console không mã hoá được (UnicodeEncodeError, VD Windows cp1252) thì in bản ASCII thay ký tự lỗi bằng "?".

    Parameters
    ----------
    msg : str
        Nội dung cần in.

    Returns
    -------
    None
    """
    try:
        print(msg)
    except UnicodeEncodeError:
        print(msg.encode("ascii", errors="replace").decode("ascii"))


def _group_name(tbl: dict) -> str:
    """Tên hiển thị/Section của 1 table appendix — chính ``sub_title`` của nó, nguyên văn.

    Không còn cắt tiền tố "Appendix - ": table nào được render giờ chỉ do field
    ``is_appendix`` tường minh quyết định, nên sub_title là text tự do không gắn quy
    ước đặt tên nào. Fallback "Table {table_index}" nếu sub_title rỗng, để group không
    bao giờ thiếu tên.

    Parameters
    ----------
    tbl : dict
        1 table trong ``chart_data["tables"]``.

    Returns
    -------
    str
    """
    st = str(tbl.get("sub_title") or "").strip()
    return st or f"Table {tbl.get('table_index', '')}"


def _auto_match_groups(tables: list[dict]) -> list[tuple[dict, str]]:
    """Lấy mọi table có field ``is_appendix`` là true, dạng ``[(table, group_name), ...]`` theo thứ tự trong chart_data.json.

    Xem ``_group_name``. Không raise; caller tự quyết định kết quả rỗng nghĩa là gì.

    Parameters
    ----------
    tables : list of dict
        ``chart_data["tables"]``.

    Returns
    -------
    list of tuple(dict, str)
    """
    return [(tbl, _group_name(tbl)) for tbl in tables if tbl.get("is_appendix")]


def list_groups(chart_data_path: str) -> list[dict]:
    """Liệt kê MỌI table trong chart_data.json — table_index, sub_title và cờ ``is_appendix`` hiện tại — bất kể đã được đánh dấu hay chưa.

    Dùng theo 2 cách (xem CLAUDE.md Workflow D):
      1. Tìm ứng viên — trước khi có gì được đánh dấu, caller (Claude skill) liệt kê
         mọi table ở đây để hỏi user table nào nên thành appendix, rồi set
         ``"is_appendix": true`` cho table được chọn trực tiếp trong datatable.json
         (lưu lại — không cần hỏi lại ở các lần chạy sau, cùng pattern với
         appendix_format/appendix_logo).
      2. Xem trước — ở các lần chạy sau, giá trị ``is_appendix`` đã phản ánh những gì
         1 lời gọi ``generate()`` thường (không override ``table_idx``/
         ``table_indices``) sẽ render, mà không cần thật sự sinh .pptx.

    Được CLI gọi khi có ``--list-groups``.

    Parameters
    ----------
    chart_data_path : str
        Đường dẫn chart_data.json.

    Returns
    -------
    list of dict
        ``[{"table_index", "sub_title", "is_appendix"}, ...]`` theo thứ tự trong
        chart_data.json (list rỗng chỉ khi chart_data.json không có table nào).
    """
    data = json.loads(Path(chart_data_path).read_text(encoding="utf-8"))
    return [
        {
            "table_index": tbl.get("table_index"),
            "sub_title":   tbl.get("sub_title", ""),
            "is_appendix": bool(tbl.get("is_appendix")),
        }
        for tbl in data.get("tables", [])
    ]


def _select_tables(tables: list[dict], table_idx: int | None,
                   table_indices: list[int] | None = None) -> list[tuple[dict, str]]:
    """Chọn table nào trong chart_data.json sẽ render vào appendix, dạng ``[(table, group_name), ...]`` theo thứ tự chart_data.json.

    ``table_idx`` tường minh luôn thắng (override CLI ``--table N``) và bỏ qua hoàn toàn
    việc chia group — trả về đúng 1 table đó với group name rỗng (không có PowerPoint
    Section).

    Nếu không, khi có ``table_indices`` (CLI ``--tables 1,3``), chỉ render các
    ``table_index`` đó — nhưng CHỈ trong số các table đã ``"is_appendix": true`` (xem
    ``list_groups``); đây là cách caller render 1 TẬP CON group do user chọn sau khi hỏi
    "bảng nào?" (CLAUDE.md Workflow D), thay vì đúng-1 (``table_idx``) hoặc tất cả. Raise
    ValueError nếu có index nào chưa được đánh dấu. Vẫn chia PowerPoint Section giống
    trường hợp "tất cả" khi chọn nhiều hơn 1. Giữ thứ tự chart_data.json (không theo
    thứ tự yêu cầu), bỏ trùng.

    Nếu không, tự chọn MỌI table có ``"is_appendix": true`` — xem
    ``_auto_match_groups``. Table nào render được quyết định HOÀN TOÀN bởi field tường
    minh này, không bao giờ theo cách đặt ``sub_title`` (không còn quy ước tiền tố
    "Appendix -"/"General"). Mỗi table khớp là 1 group riêng (1 table = 1 group;
    datatable.json đã có sẵn 1 config table đầy đủ cho mỗi brand/segment, xem CLAUDE.md
    Workflow D). Raise ValueError nếu không có gì khớp — tạo appendix không bao giờ âm
    thầm render mọi table trong file, chỉ những table đã opt-in.

    Parameters
    ----------
    tables : list of dict
        ``chart_data["tables"]``.
    table_idx : int hoặc None
        table_index cần render riêng lẻ, không group; None = không override.
    table_indices : list of int hoặc None, mặc định None
        Tập con table_index (phải đã is_appendix) cần render; None = tất cả đã đánh dấu.

    Returns
    -------
    list of tuple(dict, str)

    Raises
    ------
    ValueError
        Không tìm thấy ``table_idx``; có index trong ``table_indices`` chưa
        ``is_appendix``; hoặc không có table nào ``is_appendix: true``.
    """
    if table_idx is not None:
        for tbl in tables:
            if tbl.get("table_index") == table_idx:
                return [(tbl, "")]
        raise ValueError(f"No table with table_index={table_idx} in chart_data.json")

    matched = _auto_match_groups(tables)

    if table_indices is not None:
        wanted = list(dict.fromkeys(table_indices))  # de-dupe, preserve request order
        by_idx = {tbl.get("table_index"): (tbl, group) for tbl, group in matched}
        missing = [i for i in wanted if i not in by_idx]
        if missing:
            available = sorted(by_idx)
            raise ValueError(
                f"table_indices {missing} not marked \"is_appendix\": true "
                f"(available table_index values: {available}). Use "
                "list_groups() / --list-groups to see every table's current "
                "is_appendix state."
            )
        # Keep chart_data.json order among the requested subset, not request order.
        wanted_set = set(wanted)
        return [(tbl, group) for tbl, group in matched if tbl.get("table_index") in wanted_set]

    if not matched:
        available = ", ".join(repr(t.get("sub_title", "")) for t in tables) or "(none)"
        raise ValueError(
            "No table marked \"is_appendix\": true found in chart_data.json "
            f"(available sub_title values: {available}). Add "
            "\"is_appendix\": true to a table item in datatable.json (see "
            "CLAUDE.md Workflow D)."
        )
    return matched


# PowerPoint's native "Sections" feature (Slide Sorter / Outline view) is
# stored as an undocumented-by-python-pptx but standard OOXML extension:
# <p:presentation>/<p:extLst>/<p:ext uri="{521415D9-...}">/<p14:sectionLst>.
# Unknown extensions are spec-required to be ignored gracefully by any
# reader, so even if some PowerPoint build doesn't render sections from
# this, the deck still opens and reads fine — the slides themselves are
# unaffected either way.
_P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
_SECTION_EXT_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"


def _add_pptx_sections(prs, sections: list[tuple[str, int, int]]) -> None:
    """Gom slide vào các PowerPoint Section gốc, để deck appendix nhiều group có thể nhảy giữa các group trong Slide Sorter/Outline.

    Đây là dấu hiệu chia group DUY NHẤT trong deck. Bản trước còn chèn 1 slide divider
    chỉ có title trước mỗi group, nhưng như vậy mỗi group tốn thêm 1 trang và đã bị bỏ
    theo yêu cầu — label của Section đã mang tên group mà không tốn slide nào. Ghi vào
    extension ``<p:extLst>/<p:ext uri=_SECTION_EXT_URI>/<p14:sectionLst>`` của
    presentation.

    Parameters
    ----------
    prs : pptx.presentation.Presentation
        Presentation đã thêm đủ slide.
    sections : list of tuple(str, int, int)
        ``[(name, first_slide_idx, last_slide_idx), ...]`` — 0-based, bao gồm 2 đầu,
        theo thứ tự thêm slide. Slide chỉ được append (không bao giờ sắp lại), nên thứ
        tự index luôn khớp thứ tự ``<p:sldId>`` trong presentation — thứ mà việc gán
        slide vào section dựa vào.

    Returns
    -------
    None
    """
    sld_ids = [sld_id.get("id") for sld_id in prs._element.sldIdLst]

    ext_lst = prs._element.find(qn("p:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(prs._element, qn("p:extLst"))
    ext = etree.SubElement(ext_lst, qn("p:ext"))
    ext.set("uri", _SECTION_EXT_URI)
    section_lst = etree.SubElement(ext, f"{{{_P14_NS}}}sectionLst")

    for name, first_idx, last_idx in sections:
        section = etree.SubElement(section_lst, f"{{{_P14_NS}}}section")
        section.set("name", name)
        section.set("id", "{%s}" % str(uuid.uuid4()).upper())
        sld_id_lst14 = etree.SubElement(section, f"{{{_P14_NS}}}sldIdLst")
        for idx in range(first_idx, last_idx + 1):
            etree.SubElement(sld_id_lst14, f"{{{_P14_NS}}}sldId").set("id", sld_ids[idx])


def _chunk_breakdowns_by_col_count(breakdowns: list, max_cols: int) -> list[list]:
    """Chia danh sách banner group ra ít slide nhất có thể (không bao giờ tách cột của 1 group sang 2 slide), với tổng số cột mỗi slide ĐỀU nhất có thể.

    Thay vì lấp đầy tham lam từng slide rồi mới sang slide tiếp (có thể ra chia lệch
    kiểu 9 và 4), hàm tính số slide tối thiểu (``ceil(total / max_cols)``) rồi phân bổ
    nguyên group vào số slide đó bằng cân bằng bin LPT (longest-processing-time-first):
    group lớn nhất đặt trước, mỗi group vào slide đang ít cột nhất — VD
    Area(4)/Gender(2)/Age(3)/HHI(4) = 13 cột → 2 slide cân bằng thành 7/6 thay vì 9/4
    của cách tham lam. Trong mỗi chunk, group giữ thứ tự gốc; các chunk sắp theo vị trí
    group đầu tiên. Được _emit_slides gọi cho câu donut_stacked có quá nhiều cột.

    Parameters
    ----------
    breakdowns : list of dict
        Các banner group (mỗi cái có ``columns``).
    max_cols : int
        Số cột tối đa mỗi slide (STACK_MAX_COLS_PER_SLIDE).

    Returns
    -------
    list of list of dict
        Mỗi phần tử là danh sách group của 1 slide; ``[breakdowns]`` nếu tổng cột
        <= max_cols.
    """
    total = sum(len(bd.get("columns", [])) for bd in breakdowns)
    if total <= max_cols:
        return [breakdowns]

    n_slides = -(-total // max_cols)  # ceil(total / max_cols)
    order = sorted(range(len(breakdowns)),
                    key=lambda i: -len(breakdowns[i].get("columns", [])))
    bucket_idxs: list[list[int]] = [[] for _ in range(n_slides)]
    bucket_totals = [0] * n_slides
    for i in order:
        j = min(range(n_slides), key=lambda k: bucket_totals[k])
        bucket_idxs[j].append(i)
        bucket_totals[j] += len(breakdowns[i].get("columns", []))

    chunks = [
        [breakdowns[i] for i in sorted(idxs)]
        for idxs in bucket_idxs if idxs
    ]
    chunks.sort(key=lambda chunk: breakdowns.index(chunk[0]))
    return chunks


def generate(chart_data_path: str, output_path: str, *,
             templates_dir: str | None = None, table_idx: int | None = None,
             table_indices: list[int] | None = None,
             start_page: int = 1, style: str | None = None,
             default_pptx: str | None = None,
             default_section_label: str | None = None,
             logo: str | None = None) -> None:
    """Sinh file PowerPoint appendix từ chart_data.json.

    Render MỌI table có ``"is_appendix": true`` thành group riêng — xem
    ``_select_tables`` cho quy tắc chọn/chia group — gộp trong 1 deck duy nhất. Khi có
    hơn 1 table khớp, các group được nối thành PowerPoint Section gốc (xem/điều hướng
    được trong Slide Sorter và Outline view; xem ``_add_pptx_sections``) — không chèn
    slide divider nào, chỉ có slide câu hỏi của chính group đó. 1 table khớp duy nhất
    (trường hợp thường gặp) render y như cũ — không có section. ``table_idx`` ghi đè
    toàn bộ cơ chế này và render đúng 1 table, không group.

    Format áp dụng cho CẢ deck; nếu group khác (không phải group đầu) khai
    ``appendix_format`` khác thì in cảnh báo "[warn]" và bỏ qua. Được pipeline
    (``--appendix``) và CLI ``surveyflow-pptx`` (main) gọi.

    Parameters
    ----------
    chart_data_path : str
        Đường dẫn chart_data.json do pipeline sinh ra.
    output_path : str
        Nơi ghi file .pptx.
    templates_dir : str hoặc None, mặc định None
        Ghi đè thư mục XML chart template (mặc định: bundled — chart_templates/ cho
        "general", chart_templates_default/ cho "default").
    table_idx : int hoặc None, mặc định None
        Nếu set, CHỈ xuất table index này (0-based), không group, thay vì tự chọn/
        chia group theo ``is_appendix``. Ưu tiên hơn ``table_indices``.
    table_indices : list of int hoặc None, mặc định None
        Nếu set, chỉ render các ``table_index`` này — mỗi cái vẫn là 1 group riêng (1
        PowerPoint Section khi nhiều hơn 1) — thay vì mọi table ``"is_appendix": true``.
        Mọi giá trị phải đã được đánh dấu (xem ``list_groups``); đây là cách caller
        render 1 TẬP CON group do user chọn sau khi hỏi "bảng nào?" (CLAUDE.md Workflow
        D) thay vì đúng-1 hoặc tất cả.
    start_page : int, mặc định 1
        Số trang bắt đầu hiện trên slide, liên tục qua mọi group.
    style : str hoặc None, mặc định None
        "default" (style công ty, mặc định) hoặc "general" (style thuần surveyflow,
        giữ lại như override opt-in — không bao giờ tự chọn). Áp dụng cho CẢ deck (1
        file .pptx không thể trộn style) — nếu không truyền, fallback sang field
        ``appendix_format`` của table được chọn ĐẦU TIÊN trong chart_data.json (xem
        CLAUDE.md Workflow D), rồi "default". Giá trị cũ "dzung_team" được chấp nhận
        như alias của "default" (file chart_data.json/datatable.json cũ). Không phân
        biệt hoa thường.
    default_pptx : str hoặc None, mặc định None
        Ghi đè file .pptx nền của format "default" (mặc định: bundled).
    default_section_label : str hoặc None, mặc định None
        Ghi đè ô tag chương phụ thuộc ngôn ngữ của format "default" (mặc định:
        "PHỤ LỤC"/"APPENDIX" theo field "lang" của chính chart_data.json — xem
        _default_section_label).
    logo : str hoặc None, mặc định None
        Logo khách hàng, chỉ cho format "default" — xem
        _default_apply_customer_logo. Nếu không truyền, fallback sang field
        ``appendix_logo`` của table được chọn ĐẦU TIÊN trong chart_data.json, rồi
        "acecook". Bị bỏ qua khi style == "general" (layout đó không có logo).

    Returns
    -------
    None

    Raises
    ------
    ValueError
        Style không hợp lệ (khác "general"/"default"/"dzung_team"), hoặc lỗi chọn
        table từ _select_tables.
    RuntimeError
        Thiếu file chart template hoặc file .pptx nền không có layout "use_dz".
    FileNotFoundError
        ``logo`` là đường dẫn ảnh không tồn tại.
    """
    data = json.loads(Path(chart_data_path).read_text(encoding="utf-8"))
    selected = _select_tables(data.get("tables", []), table_idx, table_indices)
    first_tbl = selected[0][0]

    style = (style or first_tbl.get("appendix_format") or "default").strip().lower()
    if style == "dzung_team":
        style = "default"
    if style not in ("general", "default"):
        raise ValueError(f"Unknown appendix style '{style}' — expected 'general' or 'default'.")

    # A single deck can only use one visual style — the first selected
    # table's (or the CLI/API override's) style governs every group. Flag any
    # other group that explicitly asked for a different one so a mismatch
    # isn't silently swallowed.
    for tbl, group_name in selected[1:]:
        other = str(tbl.get("appendix_format") or "").strip().lower()
        other = "default" if other == "dzung_team" else other
        if other and other != style:
            _safe_print(
                f"  [warn] group '{group_name}' requests appendix_format="
                f"{other!r} but the deck-wide style is {style!r} (from the "
                "first selected table, or --format) — ignoring."
            )

    if style == "default":
        logo = logo or first_tbl.get("appendix_logo") or DEFAULT_LOGO
        _generate_default(selected, output_path, templates_dir=templates_dir,
                          start_page=start_page, default_pptx=default_pptx,
                          section_label=default_section_label,
                          lang=data.get("lang", "vi"),
                          logo=logo)
    else:
        _generate_general(selected, output_path, templates_dir=templates_dir,
                          start_page=start_page)


def _generate_general(selected: list[tuple[dict, str]], output_path: str, *,
                      templates_dir: str | None, start_page: int) -> None:
    """Sinh và lưu deck appendix theo format "general" (slide trắng 13.333" x 7.5").

    Nạp 4 chart template, tạo Presentation trống, render từng group qua _emit_slides +
    _build_slide; khi có >1 group thì in tiêu đề group và thêm PowerPoint Section. Gọi
    từ generate().

    Parameters
    ----------
    selected : list of tuple(dict, str)
        Các (table, group_name) từ _select_tables.
    output_path : str
        Nơi ghi file .pptx.
    templates_dir : str hoặc None
        Thư mục chart template; None → _general_templates_dir().
    start_page : int
        Số trang bắt đầu.

    Returns
    -------
    None

    Raises
    ------
    RuntimeError
        Thiếu file chart template.
    """
    tmpl = _load_templates(templates_dir or _general_templates_dir())

    prs = Presentation()
    prs.slide_width  = SW
    prs.slide_height = SH
    blank_layout = prs.slide_layouts[6]

    def add_slide(q, page, *, title_suffix=""):
        """Closure truyền cho _emit_slides: dựng 1 slide "general" cho câu ``q`` ở trang ``page`` (kèm ``title_suffix`` nếu là slide tiếp nối).
        """
        _build_slide(prs, blank_layout, q, page, tmpl, title_suffix=title_suffix)

    multi = len(selected) > 1
    page = start_page
    sections: list[tuple[str, int, int]] = []
    for tbl, group_name in selected:
        if multi:
            _safe_print(f"\n=== Group: {group_name} ===")
        start_idx = len(prs.slides)
        page = _emit_slides(tbl, add_slide, page)
        if multi:
            sections.append((group_name, start_idx, len(prs.slides) - 1))

    if multi:
        _add_pptx_sections(prs, sections)

    prs.save(output_path)
    suffix = f", {len(selected)} groups" if multi else ""
    _safe_print(f"\nSaved -> {output_path}  ({page - start_page} slides{suffix})")


def _generate_default(selected: list[tuple[dict, str]], output_path: str, *,
                      templates_dir: str | None, start_page: int,
                      default_pptx: str | None,
                      section_label: str | None, lang: str = "vi",
                      logo: str | None = None) -> None:
    """Sinh và lưu deck appendix theo format "default" (style công ty, dựng trên default_template.pptx).

    Nạp 3 chart template (bar/donut/stacked), mở file .pptx nền, đặt số slide bắt đầu,
    áp logo khách hàng, xác định section label, rồi render từng group qua _emit_slides
    + _build_slide_default; khi có >1 group thì thêm PowerPoint Section. Gọi từ
    generate().

    Parameters
    ----------
    selected : list of tuple(dict, str)
        Các (table, group_name) từ _select_tables.
    output_path : str
        Nơi ghi file .pptx.
    templates_dir : str hoặc None
        Thư mục chart template; None → _default_templates_dir().
    start_page : int
        Số trang bắt đầu (qua firstSlideNum).
    default_pptx : str hoặc None
        File .pptx nền; None → _default_pptx_path().
    section_label : str hoặc None
        Text ô tag chương; None → _default_section_label(lang).
    lang : str, mặc định "vi"
        Ngôn ngữ ("vi"/"en") để chọn section label mặc định.
    logo : str hoặc None, mặc định None
        Logo khách hàng (xem _default_apply_customer_logo).

    Returns
    -------
    None

    Raises
    ------
    RuntimeError
        Thiếu file chart template hoặc không có layout "use_dz".
    FileNotFoundError
        ``logo`` là đường dẫn ảnh không tồn tại.
    """
    tmpl = _load_templates(templates_dir or _default_templates_dir(),
                           roles=("bar", "donut", "stacked"),
                           extractor_hint="tools/extract_chart_templates_default.py")
    prs, layout, sldnum_sp, ftr_sp = _default_load_base(default_pptx or _default_pptx_path())
    _default_set_first_slide_num(prs, start_page)
    _default_apply_customer_logo(prs, logo)
    label = section_label or _default_section_label(lang)

    def add_slide(q, page, *, title_suffix=""):
        """Closure truyền cho _emit_slides: dựng 1 slide "default" cho câu ``q`` ở trang ``page`` (kèm ``title_suffix`` nếu là slide tiếp nối).
        """
        _build_slide_default(prs, layout, q, page, tmpl, sldnum_sp, ftr_sp,
                             label, title_suffix=title_suffix)

    multi = len(selected) > 1
    page = start_page
    sections: list[tuple[str, int, int]] = []
    for tbl, group_name in selected:
        if multi:
            _safe_print(f"\n=== Group: {group_name} ===")
        start_idx = len(prs.slides)
        page = _emit_slides(tbl, add_slide, page)
        if multi:
            sections.append((group_name, start_idx, len(prs.slides) - 1))

    if multi:
        _add_pptx_sections(prs, sections)

    prs.save(output_path)
    suffix = f", {len(selected)} groups" if multi else ""
    _safe_print(f"\nSaved -> {output_path}  ({page - start_page} slides{suffix})")


def _emit_slides(tbl: dict, add_slide, start_page: int) -> int:
    """Vòng lặp dispatch dùng chung câu hỏi → slide (kèm quy tắc chia chunk) cho cả 2 format.

    Quy tắc chia chunk cho donut_stacked nhiều cột / layout bar nhiều group giống hệt
    nhau ở 2 format, vì chỉ phần mà 1 lời gọi ``add_slide(q, page, title_suffix=...)``
    thật sự vẽ là khác nhau (xem _generate_general / _generate_default). Cụ thể:
    - bỏ qua câu có base Total = 0;
    - donut_stacked: tổng cột <= STACK_MAX_COLS_PER_SLIDE → 1 slide, ngược lại chia
      bằng _chunk_breakdowns_by_col_count (donut Total vẽ lại trên mỗi slide tiếp nối);
    - loại khác: <= MAX_GROUPS_PER_SLIDE group → 1 slide, ngược lại chia mỗi slide tối
      đa MAX_GROUPS_PER_SLIDE group.
    Slide tiếp nối có title_suffix "(1)", "(2)", ... In 1 dòng log cho mỗi câu.

    Parameters
    ----------
    tbl : dict
        1 table trong chart_data.json (key ``questions``).
    add_slide : callable
        Hàm ``add_slide(q, page, *, title_suffix="")`` vẽ 1 slide.
    start_page : int
        Số trang của slide đầu tiên của table này.

    Returns
    -------
    int
        Số trang chưa dùng tiếp theo.
    """
    page = start_page
    for q in tbl.get("questions", []):
        if q.get("total", {}).get("base", 0) == 0:
            continue
        _safe_print(f"  slide {page:>3}: {q.get('question', ''):<12}  {q.get('title') or q.get('label', '')}")
        chart_type = q.get("chart_type", "bar_vertical")
        breakdowns = q.get("breakdowns", [])

        if chart_type == "donut_stacked":
            total_cols = sum(len(bd.get("columns", [])) for bd in breakdowns)
            if total_cols <= STACK_MAX_COLS_PER_SLIDE:
                add_slide(q, page)
                page += 1
            else:
                # Split the stack's columns across continuation slides
                # (whole banner groups per slide, see
                # _chunk_breakdowns_by_col_count) — the Total donut is
                # re-rendered identically on every one of them.
                chunks = _chunk_breakdowns_by_col_count(breakdowns, STACK_MAX_COLS_PER_SLIDE)
                for ci, chunk in enumerate(chunks):
                    q_slide = {**q, "breakdowns": chunk}
                    add_slide(q_slide, page, title_suffix=f"({ci + 1})")
                    page += 1
        elif len(breakdowns) <= MAX_GROUPS_PER_SLIDE:
            add_slide(q, page)
            page += 1
        else:
            # Split into continuation slides, max MAX_GROUPS_PER_SLIDE groups each
            chunks = [breakdowns[i:i + MAX_GROUPS_PER_SLIDE]
                      for i in range(0, len(breakdowns), MAX_GROUPS_PER_SLIDE)]
            for ci, chunk in enumerate(chunks):
                q_slide = {**q, "breakdowns": chunk}
                add_slide(q_slide, page, title_suffix=f"({ci + 1})")
                page += 1
    return page


# ── CLI entry point ───────────────────────────────────────────────────────────

def main(argv=None) -> None:
    """Entry point CLI ``surveyflow-pptx``: parse tham số rồi gọi list_groups() hoặc generate().

    Xem module docstring cho danh sách option. Với ``--list-groups`` in JSON rồi thoát;
    ngược lại bắt buộc có ``output`` và không được dùng chung ``--table`` với
    ``--tables`` (argparse báo lỗi và thoát với SystemExit).

    Parameters
    ----------
    argv : list of str hoặc None, mặc định None
        Danh sách tham số dòng lệnh; None → dùng sys.argv[1:].

    Returns
    -------
    None

    Raises
    ------
    SystemExit
        Khi argparse báo lỗi tham số (thiếu output, --table và --tables cùng lúc...).
    """
    ap = argparse.ArgumentParser(
        description="Generate editable PowerPoint slides from chart_data.json",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    ap.add_argument("chart_data", help="Path to chart_data.json")
    ap.add_argument("output", nargs="?", default=None,
                    help="Output .pptx path (omit with --list-groups)")
    ap.add_argument("--templates", default=None,
                    help="Chart-template dir (default: bundled package templates)")
    ap.add_argument("--list-groups", action="store_true", dest="list_groups",
                    help="Print every table in chart_data.json as JSON — "
                         "table_index, sub_title, and its current "
                         "is_appendix flag — and exit without generating a "
                         ".pptx. Use this to ask the user which table(s) "
                         "should be marked \"is_appendix\": true (CLAUDE.md "
                         "Workflow D), or to preview what a plain run would "
                         "render, or to pass table_index values to --tables.")
    ap.add_argument("--table", type=int, default=None,
                    help="Export ONLY this table index, ungrouped (default: "
                         "every table marked \"is_appendix\": true, each "
                         "rendered as its own group). Mutually exclusive "
                         "with --tables.")
    ap.add_argument("--tables", default=None,
                    help="Comma-separated table_index values to render as a "
                         "SUBSET of the tables marked \"is_appendix\": true "
                         "(each still its own group — a PowerPoint Section "
                         "when more than one), e.g. '1,3'. See "
                         "--list-groups. Mutually exclusive with --table.")
    ap.add_argument("--start-page", type=int, default=1, dest="start_page",
                    help="Starting page number (default: 1)")
    ap.add_argument("--format", choices=("general", "default"), default=None,
                    help="Appendix visual style (default: the selected table's "
                         "own \"appendix_format\" field in chart_data.json, "
                         "else 'default')")
    ap.add_argument("--default-pptx", default=None, dest="default_pptx",
                    help="Override the bundled base .pptx for the 'default' format "
                         "(--format default only)")
    ap.add_argument("--default-section-label", default=None, dest="default_section_label",
                    help="Override the 'default' format's header tag, default "
                         f"{DEFAULT_SECTION_LABEL_VI!r}/{DEFAULT_SECTION_LABEL_EN!r} "
                         "per chart_data.json's \"lang\" field (--format default only)")
    ap.add_argument("--logo", default=None,
                    help="Customer logo for the 'default' format: 'acecook' "
                         "(bundled, default), 'none' (Q&Me logo only), or a path "
                         "to a replacement logo image. Falls back to the table's "
                         "own \"appendix_logo\" field in chart_data.json, then "
                         "'acecook'. Ignored for --format general.")
    args = ap.parse_args(argv)

    if args.list_groups:
        print(json.dumps(list_groups(args.chart_data), ensure_ascii=False, indent=2))
        return

    if args.output is None:
        ap.error("the following arguments are required: output")
    if args.table is not None and args.tables:
        ap.error("--table and --tables are mutually exclusive")

    table_indices = [int(x) for x in args.tables.split(",") if x.strip()] if args.tables else None
    generate(args.chart_data, args.output,
             templates_dir=args.templates,
             table_idx=args.table, table_indices=table_indices,
             start_page=args.start_page,
             style=args.format, default_pptx=args.default_pptx,
             default_section_label=args.default_section_label,
             logo=args.logo)


if __name__ == "__main__":
    main()
