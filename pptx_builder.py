"""
pptx_builder.py
Constrói dois arquivos .pptx a partir dos dicionários gerados por data_processing.process():
  - build_main_pptx(metrics)  -> BytesIO  (apresentação executiva, sem Hitech/Não Faturado/Plano de Ação)
  - build_errors_pptx(issues, metrics) -> BytesIO  (relatório de inconsistências a corrigir)
"""
from io import BytesIO

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE

# ---------------------------------------------------------------- paleta
NAVY = RGBColor(0x1E, 0x27, 0x61)
ICE = RGBColor(0xCA, 0xDC, 0xFC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
AMBER = RGBColor(0xE8, 0xA3, 0x3D)
SLATE = RGBColor(0x5B, 0x6B, 0x8C)
DARKTEXT = RGBColor(0x1E, 0x27, 0x61)
MUTED = RGBColor(0x6E, 0x7A, 0x99)
RED = RGBColor(0xC0, 0x39, 0x2B)
JURIDICO = RGBColor(0x6B, 0x21, 0x5B)
JURIDICO_PALE = RGBColor(0xF1, 0xE6, 0xEF)
PALE = RGBColor(0xF5, 0xF7, 0xFC)
PALEBORDER = RGBColor(0xDC, 0xE1, 0xEE)
DARKROW = RGBColor(0x1A, 0x24, 0x56)
CIRCLE_DK = RGBColor(0x26, 0x38, 0x76)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)


# ---------------------------------------------------------------- helpers
def _new_pres():
    pres = Presentation()
    pres.slide_width = SLIDE_W
    pres.slide_height = SLIDE_H
    return pres


def _blank_slide(pres, dark=False):
    layout = pres.slide_layouts[6]  # blank
    slide = pres.slides.add_slide(layout)
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = NAVY if dark else WHITE
    return slide


def _textbox(slide, x, y, w, h, text, size=12, color=DARKTEXT, bold=False,
             italic=False, align=PP_ALIGN.LEFT, font="Calibri", anchor=None,
             spacing=None, line_spacing=None):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    if anchor is not None:
        tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    if line_spacing:
        p.line_spacing = line_spacing
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = font
    run.font.color.rgb = color
    if spacing:
        # letter spacing via XML (python-pptx has no direct API)
        rPr = run._r.get_or_add_rPr()
        rPr.set("spc", str(int(spacing * 100)))
    return box


def _rect(slide, x, y, w, h, color, line_color=None, line_w=0.75, radius=False):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    if line_color is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line_color
        shp.line.width = Pt(line_w)
    shp.shadow.inherit = False
    if radius:
        try:
            shp.adjustments[0] = 0.06
        except Exception:
            pass
    return shp


def _line(slide, x, y, w, color=PALEBORDER, weight=1):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Pt(weight))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def _ellipse(slide, x, y, w, h, color):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def _header(slide, title, subtitle=None):
    _textbox(slide, 0.7, 0.42, 11.9, 0.6, title, size=26, bold=True, color=DARKTEXT, font="Cambria")
    if subtitle:
        _textbox(slide, 0.7, 0.98, 11.9, 0.45, subtitle, size=12.5, color=MUTED)


def _fmt_money(v):
    return f"R$ {v:,.2f}".replace(",", "§").replace(".", ",").replace("§", ".")


def _fmt_int(v):
    return f"{int(v):,}".replace(",", ".")


def _fmt_pct(v, casas=1):
    return f"{v:.{casas}f}".replace(".", ",") + "%"


# ================================================================
# APRESENTAÇÃO PRINCIPAL
# ================================================================
def build_main_pptx(metrics: dict) -> BytesIO:
    pres = _new_pres()

    # ---------- SLIDE 1: CAPA ----------
    s = _blank_slide(pres, dark=True)
    _ellipse(s, 10.6, -1.8, 5.5, 5.5, CIRCLE_DK)
    _ellipse(s, -2.2, 4.8, 4.5, 4.5, RGBColor(0x18, 0x21, 0x54))
    _textbox(s, 0.9, 2.45, 10, 0.5, "CONTAS A RECEBER", size=16, color=ICE, bold=True, spacing=3)
    _textbox(s, 0.85, 2.85, 10.5, 1.1, "Rennova Tech", size=44, bold=True, color=WHITE, font="Cambria")
    _textbox(s, 0.9, 3.85, 10, 0.6, "Visão Geral da Carteira", size=22, color=ICE)
    _textbox(
        s, 0.9, 6.5, 11, 0.4,
        f"{_fmt_int(metrics['total_ar_contratos'])} contratos analisados  •  "
        f"{_fmt_int(metrics['status_parcela'][0]['parcelas'] + metrics['status_parcela'][1]['parcelas'] + metrics['parcelas_pagas'])} parcelas  •  "
        f"Data-base: {metrics['data_base']}",
        size=13, color=MUTED,
    )

    # ---------- SLIDE 2: PANORAMA FINANCEIRO ----------
    s = _blank_slide(pres, dark=False)
    nomes_status_ar = " / ".join(d["nome"] for d in metrics["status_contrato"])
    _header(s, "Panorama Financeiro", f"Contas a Receber — contratos {nomes_status_ar}")

    card_y, card_h, card_w, gap = 1.6, 1.85, 3.75, 0.32
    start_x = (13.333 - (card_w * 3 + gap * 2)) / 2
    row1 = [
        ("VALOR TOTAL FATURADO", metrics["valor_faturado"], "", PALE, DARKTEXT, MUTED),
        ("VALOR PAGO", metrics["valor_pago"], f"{_fmt_pct(metrics['valor_pago']/metrics['valor_faturado']*100)} do faturado", NAVY, WHITE, ICE),
        ("SALDO EM ABERTO", metrics["saldo_aberto"], "a vencer + vencido + jurídico" if metrics.get("saldo_juridico") else "a vencer + vencido", PALE, DARKTEXT, MUTED),
    ]
    for i, (label, value, sub, bg, txt_color, sub_color) in enumerate(row1):
        x = start_x + i * (card_w + gap)
        _rect(s, x, card_y, card_w, card_h, bg, line_color=(PALEBORDER if bg == PALE else None), radius=True)
        _textbox(s, x + 0.28, card_y + 0.2, card_w - 0.56, 0.5, label, size=10.5, bold=True, color=sub_color, spacing=0.5)
        _textbox(s, x + 0.25, card_y + 0.78, card_w - 0.5, 0.62, _fmt_money(value), size=22, bold=True, color=txt_color, font="Cambria")
        if sub:
            _textbox(s, x + 0.28, card_y + 1.45, card_w - 0.56, 0.35, sub, size=10.5, color=sub_color)

    card_y2 = card_y + card_h + 0.3
    row2 = [
        ("SALDO A VENCER", metrics["saldo_a_vencer"], f"{_fmt_int(metrics['contratos_a_vencer'])} contratos", NAVY, WHITE, ICE),
        ("SALDO VENCIDO (INADIMPLÊNCIA)", metrics["saldo_vencido"], f"{_fmt_int(metrics['contratos_vencido'])} contratos", RED, WHITE, RGBColor(0xF5, 0xC6, 0xC0)),
        ("% DE INADIMPLÊNCIA", None, "saldo vencido ÷ (a vencer + vencido)", AMBER, NAVY, RGBColor(0x6B, 0x4E, 0x12)),
    ]
    for i, (label, value, sub, bg, txt_color, sub_color) in enumerate(row2):
        x = start_x + i * (card_w + gap)
        _rect(s, x, card_y2, card_w, card_h, bg, radius=True)
        _textbox(s, x + 0.28, card_y2 + 0.2, card_w - 0.56, 0.5, label, size=10.5, bold=True, color=sub_color, spacing=0.5)
        val_text = _fmt_pct(metrics['pct_inadimplencia'], 2) if value is None else _fmt_money(value)
        _textbox(s, x + 0.25, card_y2 + 0.78, card_w - 0.5, 0.62, val_text, size=26 if value is None else 22, bold=True, color=txt_color, font="Cambria")
        _textbox(s, x + 0.28, card_y2 + 1.45, card_w - 0.56, 0.35, sub, size=10.5, color=sub_color)

    _textbox(
        s, start_x, card_y2 + card_h + 0.16, card_w * 3 + gap * 2, 0.4,
        f"Data-base do cálculo de dias de atraso e % de inadimplência: {metrics['data_base']}. Projeto Hitech e "
        f"Equipamento Não Faturado não fazem parte desta apresentação (controle operacional à parte).",
        size=10, italic=True, color=MUTED,
    )

    if metrics.get("saldo_juridico"):
        jbox_y = card_y2 + card_h + 0.58
        _rect(s, start_x, jbox_y, card_w * 3 + gap * 2, 0.95, JURIDICO_PALE, radius=True)
        _rect(s, start_x, jbox_y, 0.1, 0.95, JURIDICO)
        _textbox(s, start_x + 0.3, jbox_y + 0.13, 3.5, 0.3, "JURÍDICO — COBRANÇA PARALISADA", size=10.5, bold=True, color=JURIDICO, spacing=0.5)
        _textbox(
            s, start_x + 0.3, jbox_y + 0.45, card_w * 3 + gap * 2 - 0.6, 0.42,
            f"{_fmt_money(metrics['saldo_juridico'])}  •  {_fmt_int(metrics['contratos_juridico'])} contrato(s)  —  "
            f"não entra no cálculo de inadimplência; cobrança administrativa paralisada, em acompanhamento via processo judicial.",
            size=11, bold=True, color=JURIDICO,
        )

    # ---------- SLIDE 3: SALDO EM ABERTO POR STATUS ----------
    s = _blank_slide(pres, dark=False)
    tem_juridico = any(d["nome"] == "Jurídico" for d in metrics["status_parcela"])
    subtitulo_s3 = (
        "Parcelas a vencer, vencidas e em fase jurídica compõem o saldo em aberto do Contas a Receber"
        if tem_juridico else
        "Apenas parcelas a vencer e vencidas compõem o saldo em aberto do Contas a Receber"
    )
    _header(s, "Saldo em Aberto por Status", subtitulo_s3)

    tx, tw = 0.7, 11.9
    col_status, col_parc, col_contr, col_saldo = tx, tx + 4.6, tx + 6.9, tx + 9.0
    hy = 1.6
    for label, cx, cw, al in [
        ("STATUS", col_status, 3.8, PP_ALIGN.LEFT), ("PARCELAS", col_parc, 2.0, PP_ALIGN.RIGHT),
        ("CONTRATOS", col_contr, 1.9, PP_ALIGN.RIGHT), ("SALDO (R$)", col_saldo, 2.9, PP_ALIGN.RIGHT),
    ]:
        _textbox(s, cx, hy, cw, 0.3, label, size=11, bold=True, color=MUTED, align=al, spacing=1)
    _line(s, tx, hy + 0.36, tw)

    STATUS_BG = {"Vencido": RGBColor(0xFB, 0xEF, 0xE3), "Jurídico": JURIDICO_PALE}
    ry, row_h = hy + 0.5, 0.92
    max_saldo = max(d["saldo"] for d in metrics["status_parcela"]) or 1
    for d in metrics["status_parcela"]:
        bar_w = max((d["saldo"] / max_saldo) * 3.9, 0.03)
        bar_color = STATUS_BG.get(d["nome"], RGBColor(0xEE, 0xF1, 0xFA))
        _rect(s, col_status, ry + 0.02, bar_w, 0.38, bar_color)
        _textbox(s, col_status + 0.15, ry, 3.6, 0.42, d["nome"], size=15, bold=True, color=DARKTEXT, anchor=MSO_ANCHOR.MIDDLE)
        _textbox(s, col_parc, ry, 2.0, 0.42, _fmt_int(d["parcelas"]), size=18, bold=True, color=NAVY, align=PP_ALIGN.RIGHT, font="Cambria", anchor=MSO_ANCHOR.MIDDLE)
        _textbox(s, col_contr, ry, 1.9, 0.42, _fmt_int(d["contratos"]), size=18, bold=True, color=SLATE, align=PP_ALIGN.RIGHT, font="Cambria", anchor=MSO_ANCHOR.MIDDLE)
        _textbox(s, col_saldo, ry, 2.9, 0.42, _fmt_money(d["saldo"]), size=14, color=DARKTEXT, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        ry += row_h
        _line(s, tx, ry - 0.16, tw, color=RGBColor(0xF0, 0xF2, 0xF8))

    box_y = ry + 0.2
    box_h = 1.3 if tem_juridico else 1.4
    _rect(s, tx, box_y, 11.9, box_h, PALE, line_color=PALEBORDER, radius=True)
    _textbox(s, tx + 0.3, box_y + 0.15, 11.3, 0.3, "VISÃO HISTÓRICA (fora do saldo em aberto)", size=10.5, bold=True, color=MUTED)
    _textbox(
        s, tx + 0.3, box_y + 0.48, 11.3, 0.4,
        f"{_fmt_int(metrics['parcelas_pagas'])} parcelas PAGAS  •  {_fmt_int(metrics['contratos_pagas'])} contratos",
        size=16, bold=True, color=DARKTEXT, font="Cambria",
    )
    _textbox(s, tx + 0.3, box_y + 0.9, 11.3, 0.35, "Já quitadas — mantidas apenas como referência de histórico de pagamento, sem impacto no saldo em aberto.", size=10, color=MUTED)
    if tem_juridico:
        _textbox(s, tx + 0.3, box_y + box_h + 0.1, 11.3, 0.3, "Jurídico: contratos com cobrança administrativa paralisada, em fase de cobrança judicial — valor ainda devido, tratado fora do fluxo normal.", size=9.5, italic=True, color=MUTED)

    # ---------- SLIDE 4: STATUS DOS CONTRATOS ----------
    s = _blank_slide(pres, dark=False)
    nomes_status = " / ".join(d["nome"] for d in metrics["status_contrato"])
    _header(s, "Status do Contrato — Definição e Tratamento Financeiro", f"{_fmt_int(metrics['total_ar_contratos'])} contratos {nomes_status}")

    n = len(metrics["status_contrato"])
    col_w, col_y, col_h = 11.9 / max(n, 1), 1.9, 4.3
    STATUS_COLORS = {"Ativo": NAVY, "Bloqueado": AMBER, "Distrato": RED, "Jurídico": JURIDICO}
    for i, d in enumerate(metrics["status_contrato"]):
        x = 0.7 + i * col_w
        color = STATUS_COLORS.get(d["nome"], SLATE)
        _rect(s, x + 0.12, col_y, col_w - 0.24, col_h, PALE, radius=True)
        _rect(s, x + 0.12, col_y, col_w - 0.24, 0.08, color)
        _textbox(s, x + 0.35, col_y + 0.28, col_w - 0.7, 0.5, d["nome"].upper(), size=14, bold=True, color=DARKTEXT)
        _textbox(s, x + 0.35, col_y + 0.85, col_w - 0.7, 0.6, _fmt_int(d["qtd"]), size=28, bold=True, color=color, font="Cambria")
        _textbox(s, x + 0.35, col_y + 1.45, col_w - 0.7, 0.3, "contratos", size=10, color=MUTED)
        _textbox(s, x + 0.35, col_y + 1.9, col_w - 0.7, 0.25, "DEFINIÇÃO", size=9, bold=True, color=MUTED, spacing=0.5)
        _textbox(s, x + 0.35, col_y + 2.15, col_w - 0.7, 1.0, d["definicao"], size=10.5, color=DARKTEXT)
        _textbox(s, x + 0.35, col_y + 3.15, col_w - 0.7, 0.25, "TRATAMENTO FINANCEIRO", size=9, bold=True, color=MUTED, spacing=0.5)
        _textbox(s, x + 0.35, col_y + 3.4, col_w - 0.7, 0.85, d["tratamento"], size=10.5, bold=True, color=color)

    # ---------- SLIDE 5: AGING DA INADIMPLÊNCIA (com cobertura de cobrança) ----------
    s = _blank_slide(pres, dark=False)
    _header(s, "Aging da Inadimplência", f"Saldo vencido e cobertura de cobrança por faixa de atraso  •  Data-base: {metrics['data_base']}")

    chart_data = CategoryChartData()
    chart_data.categories = [d["nome"] for d in metrics["aging"]]
    chart_data.add_series("Saldo vencido (R$)", [round(d["saldo"], 2) for d in metrics["aging"]])
    gx, gy, gw, gh = Inches(0.7), Inches(1.45), Inches(11.9), Inches(2.55)
    gframe = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, gx, gy, gw, gh, chart_data)
    chart = gframe.chart
    chart.has_legend = False
    chart.has_title = False
    plot = chart.plots[0]
    plot.has_data_labels = True
    dls = plot.data_labels
    dls.number_format = '#,##0'
    dls.number_format_is_linked = False
    dls.font.size = Pt(9.5)
    dls.font.color.rgb = DARKTEXT
    series = plot.series[0]
    bar_colors = [NAVY, NAVY, SLATE, SLATE, AMBER, AMBER, RED]
    for i, pt in enumerate(series.points):
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = bar_colors[i % len(bar_colors)]
    chart.category_axis.tick_labels.font.size = Pt(10.5)
    chart.category_axis.tick_labels.font.color.rgb = DARKTEXT
    chart.category_axis.format.line.color.rgb = PALEBORDER
    chart.value_axis.visible = False
    chart.value_axis.has_major_gridlines = False

    row_y = 4.15
    col_w2 = 11.9 / 7
    _line(s, 0.7, row_y - 0.08, 11.9)
    for i, d in enumerate(metrics["aging"]):
        cx = 0.7 + i * col_w2
        _textbox(s, cx, row_y, col_w2, 0.28, f"{_fmt_int(d['contratos'])} contr.", size=11, bold=True, color=DARKTEXT, align=PP_ALIGN.CENTER)
        _textbox(s, cx, row_y + 0.26, col_w2, 0.26, f"{_fmt_int(d['parcelas'])} parc.", size=10, color=MUTED, align=PP_ALIGN.CENTER)

    # cobertura de cobrança por faixa (mini barra de progresso + %)
    cov_y = row_y + 0.62
    _textbox(s, 0.7, cov_y, 3, 0.26, "COBERTURA DE COBRANÇA", size=9.5, bold=True, color=MUTED, spacing=0.5)
    bar_y = cov_y + 0.28
    for i, d in enumerate(metrics["aging"]):
        cx = 0.7 + i * col_w2
        pct = d["pct_cobertura"]
        bar_color = RED if pct == 0 else (AMBER if pct < 50 else NAVY)
        bar_w_max = col_w2 - 0.5
        _rect(s, cx + 0.25, bar_y, bar_w_max, 0.14, RGBColor(0xEE, 0xF1, 0xFA))
        bar_w = max((pct / 100) * bar_w_max, 0.02) if pct > 0 else 0
        if bar_w > 0:
            _rect(s, cx + 0.25, bar_y, bar_w, 0.14, bar_color)
        _textbox(s, cx, bar_y + 0.2, col_w2, 0.26, _fmt_pct(pct, 0), size=10.5, bold=True, color=bar_color, align=PP_ALIGN.CENTER)

    total_aging = sum(d["saldo"] for d in metrics["aging"])
    total_parc = sum(d["parcelas"] for d in metrics["aging"])
    total_saldo_sem_cob = sum(d["saldo_sem_cobranca"] for d in metrics["aging"])
    linha_y = bar_y + 0.55
    _textbox(
        s, 0.7, linha_y, 11.9, 0.35,
        f"Total vencido: {_fmt_money(total_aging)}  •  {_fmt_int(total_parc)} parcelas  •  {_fmt_int(metrics['contratos_vencido'])} contratos únicos  •  "
        f"{_fmt_money(total_saldo_sem_cob)} vencidos sem cobrança registrada",
        size=12, bold=True, color=DARKTEXT,
    )
    _textbox(s, 0.7, linha_y + 0.38, 11.9, 0.3, "Cobertura = % das parcelas vencidas da faixa com atividade de cobrança registrada. Um contrato pode aparecer em mais de uma faixa de atraso.", size=9.5, italic=True, color=MUTED)

    # ---------- SLIDE 6: COBERTURA DE COBRANÇA ----------
    s = _blank_slide(pres, dark=False)
    cob = metrics["cobertura"]
    total_vencido_contratos = metrics["contratos_vencido"]
    _header(s, "Cobertura de Cobrança", f"Trabalho da equipe sobre os {_fmt_int(total_vencido_contratos)} contratos vencidos — visão reconciliada")

    card_y, card_h, card_w, gap = 1.6, 1.9, 3.75, 0.32
    start_x = (13.333 - (card_w * 3 + gap * 2)) / 2
    niveis = [
        ("COBERTURA TOTAL", "todas as parcelas vencidas do contrato têm cobrança", cob["nivel_contrato"]["total"], NAVY, WHITE, ICE),
        ("COBERTURA PARCIAL", "algumas parcelas cobertas, outras não", cob["nivel_contrato"]["parcial"], AMBER, NAVY, RGBColor(0x6B, 0x4E, 0x12)),
        ("SEM COBERTURA", "nenhuma parcela vencida foi trabalhada", cob["nivel_contrato"]["nenhuma"], RED, WHITE, RGBColor(0xF5, 0xC6, 0xC0)),
    ]
    for i, (label, sub, data, bg, txt_color, sub_color) in enumerate(niveis):
        x = start_x + i * (card_w + gap)
        _rect(s, x, card_y, card_w, card_h, bg, radius=True)
        _textbox(s, x + 0.28, card_y + 0.2, card_w - 0.56, 0.3, label, size=12, bold=True, color=sub_color, spacing=0.5)
        _textbox(s, x + 0.28, card_y + 0.52, card_w - 0.56, 0.55, sub, size=9.5, color=sub_color)
        _textbox(s, x + 0.28, card_y + 1.05, card_w - 0.56, 0.45, f"{_fmt_int(data['contratos'])} contratos", size=21, bold=True, color=txt_color, font="Cambria")
        _textbox(s, x + 0.28, card_y + 1.5, card_w - 0.56, 0.35, _fmt_money(data["saldo"]), size=13, bold=True, color=txt_color)

    total_check = cob["nivel_contrato"]["total"]["contratos"] + cob["nivel_contrato"]["parcial"]["contratos"] + cob["nivel_contrato"]["nenhuma"]["contratos"]
    _textbox(s, start_x, card_y + card_h + 0.1, card_w * 3 + gap * 2, 0.3,
             f"Nível contrato ({cob['nivel_contrato']['total']['contratos']} + {cob['nivel_contrato']['parcial']['contratos']} + {cob['nivel_contrato']['nenhuma']['contratos']} = {total_check} — mutuamente exclusivo)",
             size=10.5, italic=True, color=MUTED)

    ty2 = card_y + card_h + 0.55
    _line(s, 0.7, ty2, 11.9)
    dims = [
        (f"NÍVEL PARCELA ({_fmt_int(cob['nivel_parcela']['com']['parcelas'] + cob['nivel_parcela']['sem']['parcelas'])} total)",
         f"{_fmt_int(cob['nivel_parcela']['com']['parcelas'])} com cobrança", _fmt_money(cob['nivel_parcela']['com']['saldo']),
         f"{_fmt_int(cob['nivel_parcela']['sem']['parcelas'])} sem cobrança", _fmt_money(cob['nivel_parcela']['sem']['saldo'])),
        (f"NÍVEL CLIENTE ÚNICO ({_fmt_int(cob['nivel_cliente']['total_clientes'])} total)",
         f"{cob['nivel_cliente']['total']} total + {cob['nivel_cliente']['parcial']} parcial",
         f"{cob['nivel_cliente']['total'] + cob['nivel_cliente']['parcial']} clientes já trabalhados",
         f"{cob['nivel_cliente']['nenhuma']} sem nenhuma ação",
         f"{cob['nivel_cliente']['nenhuma'] / max(cob['nivel_cliente']['total_clientes'],1) * 100:.1f}% dos clientes inadimplentes"),
    ]
    dy = ty2 + 0.25
    for label, a, asub, b, bsub in dims:
        _textbox(s, 0.7, dy, 4.0, 0.9, label, size=11.5, bold=True, color=MUTED, anchor=MSO_ANCHOR.MIDDLE)
        _textbox(s, 4.9, dy, 3.3, 0.45, a, size=14, bold=True, color=NAVY)
        _textbox(s, 4.9, dy + 0.42, 3.3, 0.35, asub, size=10, color=MUTED)
        _textbox(s, 8.4, dy, 3.3, 0.45, b, size=14, bold=True, color=RED)
        _textbox(s, 8.4, dy + 0.42, 3.3, 0.35, bsub, size=10, color=MUTED)
        dy += 0.95
        _line(s, 0.7, dy - 0.08, 11.9, color=RGBColor(0xF0, 0xF2, 0xF8))

    # ---------- SLIDE 7: VISÃO GERENCIAL ----------
    s = _blank_slide(pres, dark=False)
    _header(s, "Visão Gerencial — Maiores Clientes Inadimplentes", f"Top {min(8, len(metrics['top_clientes']))} por saldo vencido, de {_fmt_int(cob['nivel_cliente']['total_clientes'])} clientes com parcelas em atraso")

    cols = [
        ("CLIENTE", 0.7, 3.5), ("SALDO VENCIDO (R$)", 4.25, 1.35), ("CONTR.", 5.65, 0.85),
        ("ATRASO MÁX.", 6.55, 0.95), ("COBRANÇA", 7.55, 1.05), ("ÚLTIMA AÇÃO", 8.65, 3.95),
    ]
    hy = 1.65
    for label, cx, cw in cols:
        _textbox(s, cx, hy, cw, 0.3, label, size=9.5, bold=True, color=MUTED, spacing=0.3)
    _line(s, 0.7, hy + 0.32, 11.9)

    ry, row_h = hy + 0.45, 0.56
    for i, c in enumerate(metrics["top_clientes"][:8]):
        if i % 2 == 1:
            _rect(s, 0.7, ry - 0.04, 11.9, row_h, PALE)
        _textbox(s, cols[0][1] + 0.1, ry, cols[0][2] - 0.15, row_h - 0.05, c["nome"], size=10, bold=True, color=DARKTEXT, anchor=MSO_ANCHOR.MIDDLE)
        _textbox(s, cols[1][1], ry, cols[1][2], row_h - 0.05, f"{c['saldo']:,.2f}".replace(",", "§").replace(".", ",").replace("§", "."), size=11, bold=True, color=DARKTEXT, font="Cambria", anchor=MSO_ANCHOR.MIDDLE)
        _textbox(s, cols[2][1], ry, cols[2][2], row_h - 0.05, str(c["contratos"]), size=10.5, color=DARKTEXT, anchor=MSO_ANCHOR.MIDDLE)
        _textbox(s, cols[3][1], ry, cols[3][2], row_h - 0.05, f"{c['atraso_max']}d", size=10.5, bold=True, color=RED, anchor=MSO_ANCHOR.MIDDLE)
        cov_color = NAVY if c["cobertura"] == "Total" else (AMBER if c["cobertura"] == "Parcial" else RED)
        _textbox(s, cols[4][1], ry, cols[4][2], row_h - 0.05, c["cobertura"], size=10, bold=True, color=cov_color, anchor=MSO_ANCHOR.MIDDLE)
        _textbox(s, cols[5][1], ry, cols[5][2] - 0.1, row_h - 0.05, c["ultima_acao"], size=9.5, color=MUTED, anchor=MSO_ANCHOR.MIDDLE)
        ry += row_h

    _line(s, 0.7, ry + 0.05, 11.9)
    _textbox(
        s, 0.7, ry + 0.2, 11.9, 0.5,
        "Promessa de pagamento, situação do equipamento e status jurídico: campos não estruturados na base atual "
        "— recomenda-se registrá-los no controle diário de cobrança.",
        size=11, italic=True, color=MUTED,
    )

    buf = BytesIO()
    pres.save(buf)
    buf.seek(0)
    return buf


# ================================================================
# RELATÓRIO DE ERROS / INCONSISTÊNCIAS
# ================================================================
def build_errors_pptx(issues: dict, metrics: dict) -> BytesIO:
    pres = _new_pres()

    def _issue_slide(title, subtitle, severity_label, severity_color):
        s = _blank_slide(pres, dark=False)
        _header(s, title, subtitle)
        _rect(s, 10.6, 0.5, 2.0, 0.42, severity_color, radius=True)
        _textbox(s, 10.6, 0.5, 2.0, 0.42, severity_label, size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        return s

    HIGH = ("ALTA PRIORIDADE", RED)
    MED = ("MÉDIA PRIORIDADE", AMBER)
    LOW = ("BAIXA PRIORIDADE", SLATE)
    GREEN = RGBColor(0x2E, 0x7D, 0x46)
    OK = ("SEM OCORRÊNCIAS", GREEN)

    def _sev(base, qtd):
        """Rebaixa a severidade para 'sem ocorrências' quando a contagem é zero."""
        return OK if qtd == 0 else base

    def _list_pages(title, subtitle, severity, resumo_text, lines, footer, rows_per_page=16, font_size=10.5):
        """Cria quantos slides forem necessários para listar TODOS os itens de `lines`
        (sem truncar), com paginação indicada no subtítulo quando houver mais de 1 página."""
        total_pages = max(1, -(-len(lines) // rows_per_page))  # ceil
        for page in range(total_pages):
            page_subtitle = subtitle + (f"  •  Página {page + 1} de {total_pages}" if total_pages > 1 else "")
            s = _issue_slide(title, page_subtitle, *severity)
            _textbox(s, 0.7, 1.7, 11.9, 0.4, resumo_text, size=13.5, bold=True, color=DARKTEXT)
            chunk = lines[page * rows_per_page:(page + 1) * rows_per_page]
            ry = 2.25
            row_h = 4.15 / max(rows_per_page, 1)
            for line in (chunk if chunk else ["Nenhum item identificado nesta base."]):
                _textbox(s, 0.7, ry, 11.9, row_h, line, size=font_size, color=DARKTEXT)
                ry += row_h
            if footer and page == total_pages - 1:
                _textbox(s, 0.7, 6.6, 11.9, 0.6, footer, size=11.5, italic=True, color=MUTED)
        return total_pages

    # ---------- CAPA ----------
    s = _blank_slide(pres, dark=True)
    _ellipse(s, 10.6, -1.8, 5.5, 5.5, CIRCLE_DK)
    _textbox(s, 0.9, 2.6, 10, 0.5, "QUALIDADE DE DADOS", size=16, color=ICE, bold=True, spacing=3)
    _textbox(s, 0.85, 3.0, 10.5, 1.1, "Relatório de Inconsistências", size=40, bold=True, color=WHITE, font="Cambria")
    _textbox(s, 0.9, 4.0, 10, 0.6, "Contas a Receber — Rennova Tech", size=20, color=ICE)
    _textbox(s, 0.9, 6.6, 11, 0.4, f"Base analisada: {_fmt_int(metrics['total_contratos'])} contratos  •  Data-base: {metrics['data_base']}", size=13, color=MUTED)

    # ---------- RESUMO EXECUTIVO ----------
    s = _blank_slide(pres, dark=False)
    _header(s, "Resumo dos Pontos Identificados", "Itens que recomendamos corrigir na base de origem antes da próxima extração")

    n_dup = len(issues["duplicados"]["contratos"])
    n_gap = len(issues["buracos_parcela"]["contratos"])
    n_baixa = issues["pago_sem_baixa"]["linhas"]
    n_cob = len(issues["cobranca_incompleta"]["contratos"])
    n_multi = len(set(issues["contrato_multi_cliente"]["por_nome"] + issues["contrato_multi_cliente"]["por_codigo"]))
    n_texto = len(issues["valor_texto"]["linhas"])
    n_venc = issues["vencimento_nao_mensal"]["total_contratos"]
    n_venc_real = issues["vencimento_real_nao_mensal"]["total_contratos"]
    n_malformado = len(issues["contrato_malformado"]["valores"])
    n_datacob_texto = len(issues["data_cobranca_texto"]["linhas"])
    resumo = [
        ("Registros duplicados", n_dup, "contratos", _sev(HIGH, n_dup)),
        ("Buraco na sequência de parcelas", n_gap, "contratos", _sev(MED, n_gap)),
        ("PAGO sem data de baixa", n_baixa, "parcelas", _sev(MED, n_baixa)),
        ("Cobrança incompleta no contrato", n_cob, "contratos", _sev(MED, n_cob)),
        ("Contrato com código/cliente divergente", n_multi, "contratos", _sev(LOW, n_multi)),
        ("Valor de NF gravado como texto", n_texto, "linhas", _sev(HIGH, n_texto)),
        (f"{issues['vencimento_nao_mensal']['coluna_usada'].title()} fora do padrão mensal", n_venc, "contratos", _sev(HIGH, n_venc)),
        (f"{issues['vencimento_real_nao_mensal']['coluna_usada'].title()} fora do padrão mensal", n_venc_real, "contratos", _sev(HIGH, n_venc_real)),
        ("Número de contrato malformado", n_malformado, "valores", _sev(MED, n_malformado)),
        ("Data de cobrança em formato inconsistente", n_datacob_texto, "linhas", _sev(LOW, n_datacob_texto)),
    ]
    ry = 1.65
    row_h = 0.46
    row_spacing = 0.57
    for nome, qtd, unidade, (sev_label, sev_color) in resumo:
        _rect(s, 0.7, ry, 11.9, row_h, PALE, radius=True)
        _rect(s, 0.7, ry, 0.12, row_h, sev_color)
        _textbox(s, 1.05, ry + 0.03, 7.5, row_h - 0.06, nome, size=11, bold=True, color=DARKTEXT, anchor=MSO_ANCHOR.MIDDLE)
        _textbox(s, 8.6, ry + 0.03, 1.8, row_h - 0.06, f"{_fmt_int(qtd)} {unidade}", size=11, bold=True, color=sev_color, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        _textbox(s, 10.5, ry + 0.03, 1.9, row_h - 0.06, sev_label, size=8, bold=True, color=sev_color, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        ry += row_spacing

    # ---------- 1. DUPLICADOS ----------
    d = issues["duplicados"]
    dup_lines = [f"Contrato {det['contrato']} — parcela {det['parcela']} ({det['ocorrencias']}x na base)" for det in d["detalhes"]]
    _list_pages(
        "Registros Duplicados",
        "Mesma combinação contrato + parcela aparece mais de uma vez na base",
        _sev(HIGH, len(d["contratos"])),
        f"{d['linhas_extras']} linha(s) duplicada(s)  •  Saldo potencialmente duplicado: {_fmt_money(d['saldo_duplicado'])}",
        dup_lines,
        "Ação recomendada: manter apenas o registro correto (maior data/valor mais recente) e remover a duplicata antes do fechamento contábil.",
    )

    # ---------- 2. BURACOS NA SEQUÊNCIA DE PARCELAS ----------
    b = issues["buracos_parcela"]
    itens = list(b["contratos"].items())
    gap_lines = [f"Contrato {c} — falta parcela(s) {vs}" for c, vs in itens]
    _list_pages(
        "Buracos na Sequência de Parcelas",
        "Contratos onde falta um ou mais números de parcela no meio da sequência",
        _sev(MED, len(itens)),
        f"{len(itens)} contrato(s) com parcela(s) faltante(s)",
        gap_lines,
        "Ação recomendada: confirmar no sistema de origem se a parcela existe/foi quitada por outro meio; caso positivo, deve constar na planilha com seu status real.",
    )

    # ---------- 3. PAGO SEM DATA DE BAIXA ----------
    p = issues["pago_sem_baixa"]
    s = _issue_slide("Parcelas Pagas Sem Data de Baixa", "Campo DATA DA BAIXA vazio em parcelas já marcadas como PAGO", *_sev(MED, p["linhas"]))
    _textbox(s, 0.7, 1.9, 11.9, 0.8, f"{_fmt_int(p['linhas'])} de {_fmt_int(p['total_pago'])} parcelas pagas ({_fmt_pct(p['pct'])})", size=28, bold=True, color=(AMBER if p["linhas"] else GREEN), font="Cambria")
    _textbox(s, 0.7, 2.9, 11.9, 0.8, "sem data de baixa preenchida", size=15, color=DARKTEXT)
    _textbox(s, 0.7, 4.0, 11.9, 1.0, "Sem essa data não é possível calcular o prazo médio de recebimento (DSO) nem confirmar quando o pagamento ocorreu de fato. Por afetar quase todas as parcelas pagas (não um subconjunto de contratos específicos), a lista individual de linhas não é exibida aqui — a correção deve ser feita via processo, não linha a linha.", size=12, color=DARKTEXT)
    _textbox(s, 0.7, 6.6, 11.9, 0.6, "Ação recomendada: tornar a DATA DA BAIXA obrigatória no sistema de origem sempre que o status mudar para PAGO.", size=11.5, italic=True, color=MUTED)

    # ---------- 4. COBRANÇA INCOMPLETA ----------
    c = issues["cobranca_incompleta"]
    cob_lines = [f"Contrato {x}" for x in c["contratos"]]
    _list_pages(
        "Cobrança Incompleta Dentro do Contrato",
        "Contrato com algumas parcelas vencidas comentadas e outras sem nenhum registro de cobrança",
        _sev(MED, len(c["contratos"])),
        f"{len(c['contratos'])} contrato(s) com cobertura de cobrança parcial",
        cob_lines,
        "Ação recomendada: replicar o comentário/data de cobrança mais recente para todas as parcelas em aberto do mesmo contrato.",
    )

    # ---------- 5. CONTRATO COM CLIENTE/CÓDIGO DIVERGENTE ----------
    m = issues["contrato_multi_cliente"]
    n_m = len(set(m["por_nome"] + m["por_codigo"]))
    multi_lines = [f"Contrato {x} — mais de um NOME de cliente associado" for x in m["por_nome"]]
    multi_lines += [f"Contrato {x} — mais de um CÓDIGO de cliente associado" for x in m["por_codigo"]]
    _list_pages(
        "Contrato com Cliente ou Código Divergente",
        "Mesmo número de contrato associado a mais de um nome ou código de cliente",
        _sev(LOW, n_m),
        f"{n_m} contrato(s) com divergência de cadastro",
        multi_lines,
        "Ação recomendada: confirmar cadastro correto do cliente e padronizar o código em todas as parcelas do contrato.",
    )

    # ---------- 6. VALOR / TIPOS DE DADO ----------
    v = issues["valor_texto"]
    da = issues["dias_atraso_texto"]
    pc = issues["parcela_texto"]
    itens_tipo = [
        ("VALOR NF gravado como texto", len(v["linhas"])),
        ("DIAS DE ATRASO com texto solto", da["total_linhas"]),
        ("PARCELA com valor não numérico", len(pc["linhas"])),
    ]
    total_tipo = sum(q for _, q in itens_tipo)
    tipo_lines = [f"Contrato {r['contrato']} — parcela {r['parcela']} — VALOR NF = \"{r['valor_nf']}\"" for r in v["linhas"]]
    tipo_lines += [f"Contrato {r['contrato']} — parcela {r['parcela']} — PARCELA = \"{r['parcela']}\"" for r in pc["linhas"]]
    s = _issue_slide("Inconsistências de Tipo de Dado", "Texto em colunas que deveriam ser 100% numéricas", *_sev(HIGH, total_tipo))
    ry = 1.75
    for nome, qtd in itens_tipo:
        cor = RED if qtd > 0 else GREEN
        _textbox(s, 0.7, ry, 8, 0.4, nome, size=13, color=DARKTEXT)
        _textbox(s, 9.5, ry, 3.1, 0.4, f"{_fmt_int(qtd)} linha(s)", size=13, bold=True, color=cor, align=PP_ALIGN.RIGHT)
        ry += 0.55
    _textbox(s, 0.7, 6.6, 11.9, 0.6, "Ação recomendada: converter as colunas para número puro (padrão ponto decimal) e validar com fórmula antes de publicar a planilha.", size=11.5, italic=True, color=MUTED)
    if tipo_lines:
        _list_pages(
            "Inconsistências de Tipo de Dado — Linhas Afetadas",
            "Lista completa das linhas com texto em colunas numéricas",
            _sev(HIGH, total_tipo),
            f"{len(tipo_lines)} linha(s) identificada(s)",
            tipo_lines,
            "Ação recomendada: converter as colunas para número puro (padrão ponto decimal) e validar com fórmula antes de publicar a planilha.",
        )

    # ---------- 7. VENCIMENTO FORA DO PADRÃO MENSAL (colunas VENCIMENTO e VENCIMENTO REAL) ----------
    def _slide_vencimento_nao_mensal(vn: dict):
        venc_titulo = f"{vn['coluna_usada'].title()} das Parcelas Fora do Padrão Mensal"
        venc_subtitulo = f"Coluna {vn['coluna_usada']} — a partir da parcela {vn['parcela_minima_analisada']}, exclui parcelas já pagas, fora de 30±15 dias entre vencimentos"
        venc_resumo = (
            f"{_fmt_int(vn['total_contratos'])} contrato(s)  •  {_fmt_int(vn['total_saltos'])} intervalo(s) irregular(es)  •  "
            f"{_fmt_int(len(vn['contratos_datas_identicas']))} contrato(s) com datas repetidas entre parcelas"
        )
        venc_lines = []
        for c, saltos in vn["contratos"].items():
            s0 = saltos[0]
            linha = (
                f"Contrato {c}: parcela {s0['de_parcela']}→{s0['para_parcela']} — {s0['data_anterior']} para "
                f"{s0['data_atual']} (intervalo real {s0['dias_intervalo_real']}d, "
                f"{'+' if s0['diferenca_do_esperado_dias'] >= 0 else ''}{s0['diferenca_do_esperado_dias']}d do esperado)"
            )
            if len(saltos) > 1:
                linha += f"  [+{len(saltos) - 1} outro(s) salto(s) no mesmo contrato]"
            venc_lines.append(linha)
        venc_footer = (
            f"Ação recomendada: corrigir a régua de geração da coluna {vn['coluna_usada']} a partir da parcela {vn['parcela_minima_analisada']} "
            "(intervalo esperado de 30 dias entre vencimentos, com tolerância de ±15 dias) — isso distorce diretamente o aging e o cálculo de inadimplência."
        )
        _list_pages(venc_titulo, venc_subtitulo, _sev(HIGH, vn["total_contratos"]), venc_resumo, venc_lines, venc_footer, rows_per_page=15, font_size=10)

    _slide_vencimento_nao_mensal(issues["vencimento_nao_mensal"])
    _slide_vencimento_nao_mensal(issues["vencimento_real_nao_mensal"])

    # ---------- 8. NÚMERO DE CONTRATO MALFORMADO ----------
    cm = issues["contrato_malformado"]
    s = _issue_slide("Número de Contrato Malformado", "Valor na coluna Nº CONTRATO que não é um número inteiro válido", *_sev(MED, len(cm["valores"])))
    _textbox(s, 0.7, 1.75, 11.9, 0.5, f"{_fmt_int(len(cm['valores']))} valor(es) malformado(s)", size=15, bold=True, color=DARKTEXT)
    _textbox(
        s, 0.7, 2.4, 11.9, 2.0,
        "Valores encontrados: " + ", ".join(cm["valores"]) if cm["valores"] else "Nenhum valor malformado identificado nesta base.",
        size=12, color=DARKTEXT,
    )
    _textbox(s, 0.7, 6.6, 11.9, 0.6, "Ação recomendada: corrigir o número do contrato na origem (provável erro de digitação ou concatenação de dois contratos) e reprocessar a base.", size=11.5, italic=True, color=MUTED)

    # ---------- 9. DATA DA COBRANÇA EM FORMATO INCONSISTENTE ----------
    dc = issues["data_cobranca_texto"]
    dc_lines = [f"Contrato {r['contrato']} — parcela {r['parcela']} — DATA DA COBRANÇA = \"{r['data_cobranca']}\"" for r in dc["linhas"]]
    _list_pages(
        "Data da Cobrança em Formato Inconsistente",
        "Célula gravada como texto em vez de data (ex.: uso de ponto em vez de barra) — impede ordenar/filtrar corretamente",
        _sev(LOW, len(dc["linhas"])),
        f"{_fmt_int(len(dc['linhas']))} linha(s) identificada(s)",
        dc_lines,
        "Ação recomendada: padronizar o formato de data (dd/mm/aaaa) em toda a coluna DATA DA COBRANÇA na planilha de origem.",
    )

    buf = BytesIO()
    pres.save(buf)
    buf.seek(0)
    return buf
