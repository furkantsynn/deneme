# -*- coding: utf-8 -*-
import math
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.chart.data import CategoryChartData
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn


BANK_COLORS = {
    "AKBANK": "C44125",
    "GARANTI": "36843A",
    "IS BANKASI": "24659D",
    "YAPI KREDI": "392766",
    "DENIZBANK": "183B56",
    "QNB": "8B497A",
}


def bank_color(name):
    key = str(name).strip().upper().replace("İ", "I").replace("Ş", "S")
    return BANK_COLORS.get(key, "666666")


def prepare_data(df, bank_col):
    if bank_col not in df.columns:
        raise ValueError(f"{bank_col} kolonu bulunamadı.")
    if df.empty or not df.columns.is_unique:
        raise ValueError("DataFrame boş veya kolon isimleri tekrarlı.")
    if df[bank_col].isna().any():
        raise ValueError("Banka isimleri boş olamaz.")

    df = df.copy()
    df[bank_col] = df[bank_col].astype(str).str.strip()
    if df[bank_col].eq("").any() or df[bank_col].duplicated().any():
        raise ValueError("Banka isimleri boş veya tekrarlı.")

    periods = [c for c in df.columns if c != bank_col]
    if not periods:
        raise ValueError("Çeyrek kolonları bulunamadı.")

    for period in periods:
        df[period] = pd.to_numeric(df[period], errors="raise")
        if df[period].isin([float("inf"), -float("inf")]).any():
            raise ValueError(f"{period} kolonunda sonsuz değer var.")

    return df.set_index(bank_col), periods


def set_label_background(labels, color):
    # python-pptx genel API'sinde etiket arka planı bulunmadığından XML kullanılır.
    element = labels._element
    old = element.find(qn("c:spPr"))
    if old is not None:
        element.remove(old)

    sppr = OxmlElement("c:spPr")
    solid_fill = OxmlElement("a:solidFill")
    rgb = OxmlElement("a:srgbClr")
    rgb.set("val", color)
    solid_fill.append(rgb)
    sppr.append(solid_fill)

    element.insert_element_before(
        sppr, "c:txPr", "c:dLblPos", "c:showLegendKey", "c:showVal",
        "c:showCatName", "c:showSerName", "c:showPercent",
        "c:showBubbleSize", "c:separator", "c:extLst"
    )


def add_line_chart(slide, df, title, x, y, width, height,
                   percentage=False, bank_col="BANKA", percent_as_ratio=False):
    df, periods = prepare_data(df, bank_col)
    chart_data = CategoryChartData()
    chart_data.categories = [str(p) for p in periods]
    number_format = "0.0%" if percentage else "#,##0.0"

    for bank, row in df.iterrows():
        values = [None if pd.isna(v) else float(v) for v in row[periods]]
        if percentage and not percent_as_ratio:
            values = [v / 100 if v is not None else None for v in values]
        chart_data.add_series(bank, values, number_format=number_format)

    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.LINE, Inches(x), Inches(y),
        Inches(width), Inches(height), chart_data
    ).chart

    chart.has_title = True
    chart.chart_title.text_frame.text = title
    font = chart.chart_title.text_frame.paragraphs[0].font
    font.name, font.size, font.bold = "Calibri", Pt(15), True

    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = True
    chart.legend.font.size = Pt(10)

    chart.value_axis.visible = False
    chart.value_axis.has_major_gridlines = False
    chart.category_axis.tick_labels.font.size = Pt(10)
    chart.plots[0].has_data_labels = True

    for series in chart.series:
        color = bank_color(series.name)
        series.format.line.color.rgb = RGBColor.from_string(color)
        series.format.line.width = Pt(1.5)
        series.smooth = False

        labels = series.data_labels
        labels.show_value = True
        labels.show_series_name = False
        labels.show_category_name = False
        labels.number_format = number_format
        labels.position = XL_LABEL_POSITION.ABOVE
        labels.font.name = "Calibri"
        labels.font.size = Pt(10)
        labels.font.color.rgb = RGBColor(255, 255, 255)
        set_label_background(labels, color)

    return chart


def _spread_centers(targets, lower, upper, gap):
    """Sıralı hedefleri, minimum boşluğu koruyarak en az yer değiştirecek şekilde yay."""
    n = len(targets)
    if not n:
        return []
    if upper - lower + 1e-9 < (n - 1) * gap:
        raise ValueError("Etiketler grafiğe sığmıyor; grafik yüksekliğini artırın.")

    # Pool-adjacent-violators: y_i - i*gap monoton artmalı.
    blocks = []
    for i, target in enumerate(targets):
        blocks.append([target - i * gap, 1])
        while len(blocks) >= 2 and blocks[-2][0] > blocks[-1][0]:
            right = blocks.pop()
            left = blocks.pop()
            count = left[1] + right[1]
            mean = (left[0] * left[1] + right[0] * right[1]) / count
            blocks.append([mean, count])

    bound = upper - (n - 1) * gap
    centers = []
    for mean, count in blocks:
        mean = min(bound, max(lower, mean))
        centers.extend([mean] * count)
    return [center + i * gap for i, center in enumerate(centers)]


def _fit_font(strings, width, target, min_size=6.5):
    """İnç cinsinden genişliğe göre temkinli, yarım punto hassasiyetli font seçimi."""
    chars = max((len(str(s)) for s in strings), default=1)
    estimate = width * 72 / max(1, chars * 0.60)
    size = min(target, math.floor(estimate * 2) / 2)
    if size < min_size:
        raise ValueError(
            "Metinler okunabilir biçimde sığmıyor. Grafik genişliğini artırın "
            "veya gösterilen çeyrek/banka sayısını azaltın."
        )
    return size


def _chart_text(slide, text, x, y, width, height, size, color="222222",
                background=None, bold=False, align=PP_ALIGN.CENTER, name=None):
    box = slide.shapes.add_textbox(
        Inches(x), Inches(y), Inches(width), Inches(height)
    )
    if name:
        box.name = name
    if background:
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor.from_string(background)
    else:
        box.fill.background()
    box.line.fill.background()

    tf = box.text_frame
    tf.margin_left = tf.margin_right = Inches(0.015)
    tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = str(text)
    p.alignment = align
    p.space_before = p.space_after = Pt(0)
    p.font.name = "Calibri"
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = RGBColor.from_string(color)
    return box


def _chart_line(slide, x1, y1, x2, y2, color, weight=1.5):
    if abs(x1 - x2) < 1e-8 and abs(y1 - y2) < 1e-8:
        return
    line = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(x1), Inches(y1), Inches(x2), Inches(y2)
    )
    line.line.color.rgb = RGBColor.from_string(color)
    line.line.width = Pt(weight)
    line.shadow.inherit = False
    return line


def _chart_label(value, percentage):
    # Türkçe sayı biçimi: 1.394,7 ve 27,3%
    return f"{value:,.1f}".translate(str.maketrans(",.", ".,")) + (
        "%" if percentage else ""
    )


def add_line_chart_fixed(slide, df, title, x, y, width, height,
                         percentage=False, bank_col="BANKA",
                         percent_as_ratio=False):
    """Çizgileri, tarihleri, legend ve etiketleri ayrı düzenlenebilir PPT şekilleriyle çiz."""
    first_shape = len(slide.shapes)
    df, periods = prepare_data(df, bank_col)
    banks = list(df.index)
    periods = list(periods)
    n = len(periods)
    m = len(banks)

    # Tüm tarihleri koru ve her birine sabit yatay alan ayır.
    cell_width = (width - 0.16) / n
    xs = [x + 0.08 + (i + 0.5) * cell_width for i in range(n)]
    label_width = min(0.80, cell_width - 0.035)
    if label_width <= 0:
        raise ValueError("Grafik için çeyrek sayısı fazla.")

    values = {}
    texts = {}
    for bank in banks:
        for i, period in enumerate(periods):
            v = df.loc[bank, period]
            if pd.isna(v):
                continue
            v = float(v)
            if percentage and percent_as_ratio:
                v *= 100
            values[bank, i] = v
            texts[bank, i] = _chart_label(v, percentage)

    # Eksen, legend ve veri etiketleri birbirinden ayrılmış alanlardadır.
    legend_cols = 3 if m >= 5 or m == 3 else min(2, m)
    legend_rows = math.ceil(m / legend_cols)
    legend_row_h = 0.22
    legend_h = legend_rows * legend_row_h
    plot_top = y + 0.47
    axis_y = y + height - legend_h - 0.32
    plot_bottom = axis_y - 0.045
    plot_h = plot_bottom - plot_top
    if plot_h <= 0:
        raise ValueError("Grafik yüksekliği legend ve tarihleri yerleştirmeye yetmiyor.")

    label_size = _fit_font(texts.values(), label_width - 0.04, 10)
    label_h = max(0.17, (label_size + 3.5) / 72)
    gap = label_h + 0.025

    # Bütün gerçek değerler ortak doğrusal ölçeğe yerleştirilir.
    # Etiketlerin kayması sadece kutuları etkiler, çizgilerin değerleri değişmez.
    actual = list(values.values())
    low, high = (min(actual), max(actual)) if actual else (0.0, 1.0)
    if high == low:
        pad = max(abs(high) * 0.05, 1.0)
        low, high = low - pad, high + pad
    point_top = plot_top + label_h * 1.15
    point_bottom = plot_bottom - label_h * 0.60

    def y_at(value):
        return point_bottom - (value - low) / (high - low) * (point_bottom - point_top)

    _chart_text(
        slide, title, x + 0.05, y + 0.025, width - 0.10, 0.34,
        _fit_font([title], width - 0.10, 14, 9),
        bold=True, name="Panel heading"
    )

    # Çizgiler: eksik değerlerde çizgiyi kes.
    for bank in banks:
        color = bank_color(bank)
        for i in range(1, n):
            if (bank, i - 1) in values and (bank, i) in values:
                _chart_line(
                    slide, xs[i - 1], y_at(values[bank, i - 1]),
                    xs[i], y_at(values[bank, i]), color
                )

    # Her çeyrekte label'lar değer sırası bozulmadan minimum aralıkla dağıtılır.
    positioned = []
    for i, px in enumerate(xs):
        active = [bank for bank in banks if (bank, i) in values]
        active.sort(key=lambda bank: y_at(values[bank, i]))
        targets = [y_at(values[bank, i]) - label_h * 0.65 for bank in active]
        centers = _spread_centers(
            targets,
            plot_top + label_h / 2,
            plot_bottom - label_h / 2,
            gap
        )
        for bank, center in zip(active, centers):
            py = y_at(values[bank, i])
            color = bank_color(bank)
            # Yer değişikliği belirgin olan etiket için ince bağlantı çizgisi.
            if abs(py - center) > label_h * 0.80:
                edge = center + (label_h / 2 if py > center else -label_h / 2)
                _chart_line(slide, px, py, px, edge, color, weight=0.55)
            positioned.append((bank, i, px, center, color))

    for bank, i, px, center, color in positioned:
        # Her kutu kendi metni kadar geniş; komşu çeyreğe taşmaz.
        text = texts[bank, i]
        actual_width = min(
            label_width, max(0.28, len(text) * label_size * 0.60 / 72 + 0.07)
        )
        _chart_text(
            slide, text,
            px - actual_width / 2, center - label_h / 2,
            actual_width, label_h, label_size,
            color="FFFFFF", background=color,
            name=f"Value label | {bank} | {periods[i]}"
        )

    # Eksen çizgisi ile tarih satırı.
    _chart_line(slide, x + 0.08, axis_y, x + width - 0.08, axis_y, "A0A0A0", 0.55)
    date_font = _fit_font(periods, cell_width - 0.025, 9.5)
    for i, period in enumerate(periods):
        _chart_text(
            slide, str(period), xs[i] - cell_width / 2,
            axis_y + 0.035, cell_width, 0.20, date_font,
            color="333333", name=f"Date label | {period}"
        )

    # Legend, tarih satırının altında: sabit hücrelere bölünür.
    legend_y = axis_y + 0.27
    legend_cell = (width - 0.12) / legend_cols
    legend_font = _fit_font(banks, legend_cell - 0.32, 9.5)
    for i, bank in enumerate(banks):
        r, c = divmod(i, legend_cols)
        lx = x + 0.06 + c * legend_cell
        ly = legend_y + r * legend_row_h
        _chart_line(slide, lx + 0.04, ly + 0.10, lx + 0.27, ly + 0.10, bank_color(bank))
        _chart_text(
            slide, bank, lx + 0.30, ly,
            legend_cell - 0.31, 0.20, legend_font,
            align=PP_ALIGN.LEFT, name=f"Legend label | {bank}"
        )

    # PowerPoint'te tüm grafik bir arada taşınabilsin; içeriği yine düzenlenebilir.
    group = slide.shapes.add_group_shape(list(slide.shapes)[first_shape:])
    group.name = title
    return group


def get_qoq_values(df, bank_col="BANKA", qoq_as_ratio=False):
    # QoQ hazır hesaplanmış veriden alınır; yeniden hesaplanmaz.
    df, columns = prepare_data(df, bank_col)

    # BANKA + QOQ veya BANKA + sıralı çeyrek kolonlarını destekler.
    qoq_columns = [c for c in columns if str(c).strip().upper() == "QOQ"]
    if len(qoq_columns) > 1:
        raise ValueError("Birden fazla QOQ kolonu var.")
    value_column = qoq_columns[0] if qoq_columns else columns[-1]

    values = df[value_column]
    if qoq_as_ratio:
        values = values * 100

    return values.sort_values(ascending=False, na_position="last")


def add_qoq_box(slide, df, x, y, bank_col="BANKA", qoq_as_ratio=False):
    qoq = get_qoq_values(df, bank_col, qoq_as_ratio)

    # Metinleri önce hazırla; kutu boyutu içeriğe göre hesaplanır.
    lines = []
    for bank, value in qoq.items():
        formatted = (f"{value:+.1f}%".replace(".", ",")
                     if pd.notna(value) and math.isfinite(value) else "N/A")
        lines.append(f"{bank}: {formatted}")

    title_font = 14
    body_font = 12
    title_line_pt = 17
    body_line_pt = 15
    margin_x = 0.09
    margin_y = 0.07

    # Metin genişliği yaklaşık olarak Calibri fontuna göre hesaplanır.
    def estimated_width(text, font_size):
        return len(text) * font_size * 0.51 / 72

    content_width = max(
        [estimated_width("QoQ", title_font)]
        + [estimated_width(line, body_font) for line in lines]
    )
    width = content_width + 2 * margin_x
    height = (title_line_pt + len(lines) * body_line_pt) / 72 + 2 * margin_y + 0.03

    box = slide.shapes.add_textbox(
        Inches(x), Inches(y), Inches(width), Inches(height)
    )
    box.name = "QoQ bilgi kutusu"

    # Açık gri arka plan ve gri çerçeve.
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor.from_string("E6E6E6")
    box.line.color.rgb = RGBColor.from_string("AAAAAA")
    box.line.width = Pt(0.8)

    tf = box.text_frame
    tf.margin_left = tf.margin_right = Inches(margin_x)
    tf.margin_top = tf.margin_bottom = Inches(margin_y)
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.TOP

    p = tf.paragraphs[0]
    p.text = "QoQ"
    p.font.name, p.font.size, p.font.bold = "Calibri", Pt(title_font), True
    p.space_before = p.space_after = Pt(0)
    p.line_spacing = Pt(title_line_pt)

    for line in lines:
        p = tf.add_paragraph()
        p.text = line
        p.font.name, p.font.size = "Calibri", Pt(body_font)
        p.space_before = p.space_after = Pt(0)
        p.line_spacing = Pt(body_line_pt)

    return box


def generate_powerpoint(df_plasman, df_plasman_ytd, df_takip_bakiye,
                        df_takip_ytd, df_takip_orani,
                        df_plasman_qoq, df_takip_qoq,
                        output_path="finansal_rapor.pptx",
                        bank_col="BANKA", percent_as_ratio=False,
                        qoq_as_ratio=None, chart_mode="fixed",
                        footer_text=None, prs=None,
                        slide_title="Perakende Krediler Plasman ve Takip Oranı Gelişimi",
                        chart_border=True):
    """Plasman ve takip slaytını oluşturur veya mevcut sunuma ekler.

    output_path=None ise dosya kaydetmeden prs nesnesini döndürür.
    """
    if qoq_as_ratio is None:
        qoq_as_ratio = percent_as_ratio
    if prs is None:
        prs = Presentation()
    _check_presentation(prs)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title(slide, slide_title)

    configs = [
        (df_plasman, "Plasman", 0.3, 0.8, 5.0, 3.5, False),
        (df_plasman_ytd, "Plasman Büyüme Oranı (YtD)", 5.5, 0.8, 5.0, 3.5, True),
        (df_takip_bakiye, "Takip Bakiyesi", 0.3, 4.6, 5.0, 3.5, False),
        (df_takip_ytd, "Takip Bakiyesi Büyüme Oranı (YtD)", 5.5, 4.6, 5.0, 3.5, True),
        (df_takip_orani, "Takip Oranı", 10.7, 2.9, 5.0, 3.5, True),
    ]
    for df, title, x, y, width, height, percentage in configs:
        _add_chart(
            slide, df, title, x, y, width, height, percentage,
            bank_col, percent_as_ratio, chart_mode, chart_border
        )

    add_qoq_box(slide, _normalize_bank_names(df_plasman_qoq, bank_col),
                10.8, 1.1, bank_col, qoq_as_ratio)
    lower_qoq = add_qoq_box(
        slide, _normalize_bank_names(df_takip_qoq, bank_col),
        10.8, 6.8, bank_col, qoq_as_ratio
    )
    # Alt bilgi kutusunun dipnotla çakışmasını önle.
    bottom_limit = Inches(8.25 if footer_text else 8.85)
    if lower_qoq.top + lower_qoq.height > bottom_limit:
        lower_qoq.top = max(Inches(6.5), bottom_limit - lower_qoq.height)
    _add_footer(slide, footer_text)

    if output_path is not None:
        output = Path(output_path).expanduser()
        output.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(output))
        return str(output)
    return prs


# ===== Ortak slayt yardımcıları ve yeni slayt şablonları =====

def _check_presentation(prs):
    """Mevcut slaytları değiştirmeden 16:9 boyutunu kontrol et."""
    if len(prs.slides) == 0:
        prs.slide_width = Inches(16)
        prs.slide_height = Inches(9)
    elif (
        prs.slide_width != Inches(16)
        or prs.slide_height != Inches(9)
    ):
        raise ValueError(
            "Bu şablon 16 x 9 inç için tasarlanmıştır. "
            "Mevcut sunumun boyutları farklı."
        )


def _add_title(slide, title_text):
    box = slide.shapes.add_textbox(
        Inches(0.3), Inches(0.3), Inches(15.4), Inches(0.55)
    )
    box.name = "Title"
    p = box.text_frame.paragraphs[0]
    p.text = title_text
    p.font.name = "Calibri"
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = RGBColor.from_string("B52B25")
    return box


def _add_footer(slide, footer_text):
    if not footer_text:
        return

    footer = slide.shapes.add_textbox(
        Inches(0.3), Inches(8.35), Inches(15.4), Inches(0.60)
    )
    footer.name = "Dipnot"
    tf = footer.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0

    for i, line in enumerate(footer_text.splitlines()):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.font.name = "Calibri"
        p.font.size = Pt(9)
        p.font.italic = True
        p.font.color.rgb = RGBColor.from_string("333333")
        p.space_before = p.space_after = Pt(0)
        p.line_spacing = Pt(10.5)


def _normalize_bank_names(df, bank_col):
    """Kısa banka adlarını mevcut renk sözlüğüyle uyumlu hale getir."""
    aliases = {
        "YKB": "Yapı Kredi",
        "ISB": "İş Bankası",
        "GARANTI BBVA": "Garanti",
    }
    df = df.copy()
    if bank_col in df.columns:
        def normalize(value):
            if not isinstance(value, str):
                return value
            key = value.strip().upper().replace("İ", "I").replace("Ş", "S")
            return aliases.get(key, value)
        df[bank_col] = df[bank_col].map(normalize)
    return df


def _ensure_frame(slide, chart_result, x, y, width, height):
    """
    Eski grafik yardımcısında çerçeve yoksa ekle.
    Kullanıcının eklediği aynı çerçeveyi ikinci kez oluşturma.
    """
    expected = tuple(Inches(v) for v in (x, y, width, height))

    # fixed modu, grafik elemanlarının bulunduğu GroupShape döndürür.
    shapes = chart_result.shapes if hasattr(chart_result, "shapes") else slide.shapes

    for shape in shapes:
        if (
            shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
            and shape.auto_shape_type == MSO_SHAPE.RECTANGLE
            and all(abs(a - b) < Inches(0.01) for a, b in zip(
                (shape.left, shape.top, shape.width, shape.height), expected
            ))
        ):
            return

    border = shapes.add_shape(MSO_SHAPE.RECTANGLE, *expected)
    border.name = "Grafik çerçevesi"
    border.fill.background()
    border.line.color.rgb = RGBColor.from_string("AAAAAA")
    border.line.width = Pt(0.5)
    border.shadow.inherit = False


def _add_chart(
    slide, df, title, x, y, width, height, percentage,
    bank_col, percent_as_ratio, chart_mode, chart_border
):
    chart_builders = {
        "fixed": add_line_chart_fixed,
        "native": add_line_chart,
    }
    if chart_mode not in chart_builders:
        raise ValueError("chart_mode 'fixed' veya 'native' olmalı.")

    df = _normalize_bank_names(df, bank_col)

    chart = chart_builders[chart_mode](
        slide, df, title, x, y, width, height,
        percentage=percentage,
        bank_col=bank_col,
        percent_as_ratio=percent_as_ratio,
    )
    if chart_border:
        _ensure_frame(slide, chart, x, y, width, height)
    return chart


def add_yapilandirma_slide(
    prs,
    df_yapilandirma_tutari,
    df_yapilandirma_qoq,
    product_name="Kredi Kartları",
    footer_text=None,
    bank_col="BANKA",
    percent_as_ratio=False,
    qoq_as_ratio=None,
    chart_mode="fixed",
    chart_border=True,
    slide_title=None,
):
    """Bir slayta yapılandırma tutarı ve QoQ büyüme grafiklerini ekle."""
    _check_presentation(prs)
    if qoq_as_ratio is None:
        qoq_as_ratio = percent_as_ratio

    slide = prs.slides.add_slide(prs.slide_layouts[6])

    _add_title(
        slide, slide_title or f"{product_name} Yapılandırma Tutarı ve Büyüme Oranı"
    )

    # İki grafik yan yana; her ikisi için eşit genişlik ve yükseklik.
    configs = [
        (df_yapilandirma_tutari, "Yapılandırma Tutarı",
         0.3, 1.35, 7.55, 6.35, False, False),
        (df_yapilandirma_qoq, "Yapılandırma Büyüme (QoQ)",
         8.15, 1.35, 7.55, 6.35, True, qoq_as_ratio),
    ]

    for df, title, x, y, w, h, percentage, as_ratio in configs:
        _add_chart(
            slide, df, title, x, y, w, h, percentage,
            bank_col, as_ratio, chart_mode, chart_border
        )

    _add_footer(slide, footer_text)
    return slide


def add_yakin_izleme_slide(
    prs,
    df_yakin_izleme_orani,
    df_yapilandirma_orani,
    df_stage2_yapilandirma_payi,
    product_name="Kredi Kartları",
    footer_text=None,
    bank_col="BANKA",
    percent_as_ratio=False,
    chart_mode="fixed",
    chart_border=True,
    slide_title=None,
):
    """Bir slayta yakın izleme, yapılandırma ve Stage 2 payı grafiklerini ekle."""
    _check_presentation(prs)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    _add_title(
        slide, slide_title or f"{product_name} Yakın İzleme ve Yapılandırma"
    )

    # Sol tarafta iki grafik, sağ tarafta ortalanmış Stage 2 grafiği.
    configs = [
        (df_yakin_izleme_orani, "Yakın İzleme %",
         0.3, 0.95, 7.55, 3.45),
        (df_yapilandirma_orani, "Yapılandırma %",
         0.3, 4.65, 7.55, 3.45),
        (df_stage2_yapilandirma_payi, "Stage 2 Yapılandırma Payı",
         8.15, 2.35, 7.55, 4.35),
    ]

    for df, title, x, y, w, h in configs:
        _add_chart(
            slide, df, title, x, y, w, h, True,
            bank_col, percent_as_ratio, chart_mode, chart_border
        )

    _add_footer(slide, footer_text)
    return slide


def add_additional_slides(
    prs,
    df_yapilandirma_tutari,
    df_yapilandirma_qoq,
    df_yakin_izleme_orani,
    df_yapilandirma_orani,
    df_stage2_yapilandirma_payi,
    product_name="Kredi Kartları",
    footer_text=None,
    footer_yapilandirma=None,
    footer_yakin_izleme=None,
    bank_col="BANKA",
    percent_as_ratio=False,
    qoq_as_ratio=None,
    chart_mode="fixed",
    chart_border=True,
):
    """
    Bir ürün için iki sayfayı aynı prs nesnesine sırayla ekler.

    DataFrame'ler:
      1. Yapılandırma Tutarı
      2. Yapılandırma Büyüme Oranı (QoQ), tüm çeyrekler
      3. Yakın İzleme Oranı
      4. Yapılandırma Oranı
      5. Stage 2 Yapılandırma Payı

    percent_as_ratio=False: 27.3 değerini %27,3 olarak göster.
    percent_as_ratio=True : 0.273 değerini %27,3 olarak göster.
    QoQ farklı biçimdeyse qoq_as_ratio ayrı ayarlanabilir.

    Bu fonksiyon dosya kaydetmez; mevcut prs nesnesini döndürür.
    """
    add_yapilandirma_slide(
        prs=prs,
        df_yapilandirma_tutari=df_yapilandirma_tutari,
        df_yapilandirma_qoq=df_yapilandirma_qoq,
        product_name=product_name,
        footer_text=footer_text if footer_yapilandirma is None else footer_yapilandirma,
        bank_col=bank_col,
        percent_as_ratio=percent_as_ratio,
        qoq_as_ratio=qoq_as_ratio,
        chart_mode=chart_mode,
        chart_border=chart_border,
    )

    add_yakin_izleme_slide(
        prs=prs,
        df_yakin_izleme_orani=df_yakin_izleme_orani,
        df_yapilandirma_orani=df_yapilandirma_orani,
        df_stage2_yapilandirma_payi=df_stage2_yapilandirma_payi,
        product_name=product_name,
        footer_text=footer_text if footer_yakin_izleme is None else footer_yakin_izleme,
        bank_col=bank_col,
        percent_as_ratio=percent_as_ratio,
        chart_mode=chart_mode,
        chart_border=chart_border,
    )

    return prs
