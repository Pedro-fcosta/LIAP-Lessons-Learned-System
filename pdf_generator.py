import os
from xml.sax.saxutils import escape

from PIL import Image as PILImage
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    Image,
    KeepTogether,
    PageBreak,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)
from reportlab.platypus.tableofcontents import TableOfContents


AZUL = colors.HexColor("#1F4E79")
AZUL_CLARO = colors.HexColor("#D9EAF7")
CINZA = colors.HexColor("#666666")


class LicoesDocTemplate(BaseDocTemplate):
    def __init__(self, filename, numero, revisao_texto, draft=False, **kwargs):
        super().__init__(filename, pagesize=A4, **kwargs)
        self.numero = numero
        self.revisao_texto = revisao_texto
        self.draft = draft
        frame = Frame(2.0 * cm, 1.8 * cm, A4[0] - 4.0 * cm, A4[1] - 3.6 * cm, id="normal")
        self.addPageTemplates(PageTemplate(id="all", frames=[frame], onPage=self._on_page))

    def _on_page(self, canvas, doc):
        canvas.saveState()
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.HexColor("#777777"))
        esquerda = "Sistema de Lições Aprendidas"
        direita = f"{self.numero} | REV {self.revisao_texto} | Página {doc.page}"
        canvas.drawString(2.0 * cm, 1.0 * cm, esquerda)
        canvas.drawRightString(A4[0] - 2.0 * cm, 1.0 * cm, direita)
        if self.draft:
            canvas.setFillColor(colors.HexColor("#D0D0D0"))
            canvas.setFont("Helvetica-Bold", 34)
            try:
                canvas.setFillAlpha(0.22)
            except Exception:
                pass
            canvas.translate(A4[0] / 2, A4[1] / 2)
            canvas.rotate(35)
            canvas.drawCentredString(0, 0, "PRÉVIA - NÃO EMITIDO")
        canvas.restoreState()

    def afterFlowable(self, flowable):
        if not isinstance(flowable, Paragraph):
            return
        style_name = flowable.style.name
        if style_name == "SectionHeading":
            text = flowable.getPlainText()
            key = getattr(flowable, "_bookmark_name", f"sec_{self.seq.nextf('section')}")
            self.canv.bookmarkPage(key)
            self.canv.addOutlineEntry(text, key, level=0, closed=False)
            self.notify("TOCEntry", (0, text, self.page, key))
        elif style_name == "FigureCaption":
            text = flowable.getPlainText()
            key = getattr(flowable, "_bookmark_name", f"fig_{self.seq.nextf('figure')}")
            self.canv.bookmarkPage(key)
            self.notify("FIGEntry", (0, text, self.page, key))


def _styles():
    base = getSampleStyleSheet()
    return {
        "title": ParagraphStyle("MainTitle", parent=base["Title"], fontName="Helvetica-Bold", fontSize=18, leading=22, textColor=AZUL, alignment=TA_CENTER, spaceAfter=14),
        "subtitle": ParagraphStyle("ReportTitle", parent=base["Title"], fontName="Helvetica-Bold", fontSize=14, leading=18, textColor=colors.black, alignment=TA_CENTER, spaceAfter=16),
        "section": ParagraphStyle("SectionHeading", parent=base["Heading1"], fontName="Helvetica-Bold", fontSize=13, leading=16, textColor=AZUL, spaceBefore=9, spaceAfter=5),
        "body": ParagraphStyle("Body", parent=base["BodyText"], fontName="Helvetica", fontSize=10.5, leading=15, alignment=TA_JUSTIFY, spaceAfter=7),
        "caption": ParagraphStyle("FigureCaption", parent=base["BodyText"], fontName="Helvetica-Oblique", fontSize=9, leading=11, alignment=TA_CENTER, textColor=CINZA, spaceBefore=4, spaceAfter=8),
        "toc_title": ParagraphStyle("TOCTitle", parent=base["Heading1"], fontName="Helvetica-Bold", fontSize=15, textColor=AZUL, spaceAfter=12),
        "draft": ParagraphStyle("DraftLabel", parent=base["BodyText"], fontName="Helvetica-Bold", fontSize=10, textColor=colors.HexColor("#A23B3B"), alignment=TA_CENTER, spaceAfter=8),
        "small": ParagraphStyle("Small", parent=base["BodyText"], fontName="Helvetica", fontSize=8.5, leading=11, alignment=TA_LEFT),
    }


def _rl_image(path, max_w, max_h):
    with PILImage.open(path) as im:
        w, h = im.size
    scale = min(max_w / w, max_h / h)
    return Image(path, width=w * scale, height=h * scale)


def _logos_table(assets_dir):
    specs = [
        ("logo_nuclep.png", 5.2 * cm, 1.8 * cm),
        ("logo_governo.png", 5.0 * cm, 1.6 * cm),
        ("logo_mme.png", 4.2 * cm, 1.5 * cm),
    ]
    cells = []
    for nome, mw, mh in specs:
        path = os.path.join(assets_dir, nome)
        if os.path.exists(path):
            cells.append(_rl_image(path, mw, mh))
        else:
            cells.append(Paragraph("[Logo não encontrada]", ParagraphStyle("missing", fontSize=8, textColor=CINZA, alignment=TA_CENTER)))
    t = Table([cells], colWidths=[5.2 * cm, 5.2 * cm, 5.2 * cm])
    t.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("BOTTOMPADDING", (0, 0), (-1, -1), 8)]))
    return t


def _ident_table(data, numero, revisao_texto):
    rows = [
        ["Campo", "Informação"],
        ["Nº do relatório", numero],
        ["Revisão", revisao_texto],
        ["Título", data.get("titulo", "") or "Não informado."],
        ["Setor", data.get("setor", "") or "Não informado."],
        ["Frente/Área", data.get("frente_area", "") or "Não informado."],
        ["Elaborado por", data.get("responsavel", "") or "Não informado."],
        ["Período", data.get("periodo", "") or "Não informado."],
        ["Data", data.get("data", "") or "Não informado."],
    ]
    t = Table(rows, colWidths=[4.4 * cm, 11.2 * cm], repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), AZUL),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 1), (0, -1), AZUL_CLARO),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTNAME", (0, 1), (0, -1), "Helvetica-Bold"),
        ("FONTNAME", (1, 1), (1, -1), "Helvetica"),
        ("FONTSIZE", (0, 0), (-1, -1), 9.2),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#555555")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    return t


def build_pdf(output_path: str, data: dict, assets_dir: str, numero: str, revisao, draft: bool = False):
    """Gera PDF final ou prévia. Prévia usa REV 00 e marca d'água; final usa revisão numérica."""
    styles = _styles()
    if draft and (not numero or numero == "PRÉVIA"):
        revisao_texto = "00"
        numero_texto = "PRÉVIA"
    else:
        revisao_texto = str(revisao)
        numero_texto = numero

    doc = LicoesDocTemplate(
        output_path,
        numero=numero_texto,
        revisao_texto=revisao_texto,
        draft=draft,
        rightMargin=2 * cm,
        leftMargin=2 * cm,
        topMargin=1.8 * cm,
        bottomMargin=1.8 * cm,
        title=data.get("titulo", "Lições Aprendidas"),
        author=data.get("responsavel", ""),
    )

    toc = TableOfContents()
    toc.levelStyles = [ParagraphStyle("TOCLevel1", fontName="Helvetica", fontSize=10, leading=14, leftIndent=0, firstLineIndent=0, textColor=colors.black)]
    lof = TableOfContents()
    lof._notifyKind = "FIGEntry"
    lof.levelStyles = [ParagraphStyle("LOFLevel1", fontName="Helvetica", fontSize=9.5, leading=13, leftIndent=0, firstLineIndent=0, textColor=colors.black)]

    story = [_logos_table(assets_dir), Spacer(1, 0.35 * cm)]
    story.append(Paragraph("RELATÓRIO DE LIÇÕES APRENDIDAS", styles["title"]))
    if draft:
        story.append(Paragraph("PRÉVIA - REV 00 - NÃO EMITIDO", styles["draft"]))
    else:
        story.append(Paragraph(f"Nº {escape(numero)} | REV {revisao_texto}", styles["draft"]))
    story.append(Paragraph(escape(data.get("titulo", "") or "Sem título"), styles["subtitle"]))
    story.append(_ident_table(data, numero_texto, revisao_texto))
    story.append(PageBreak())

    story.append(Paragraph("SUMÁRIO", styles["toc_title"]))
    story.append(toc)
    story.append(Spacer(1, 0.8 * cm))
    story.append(Paragraph("LISTA DE FIGURAS", styles["toc_title"]))
    if sum(len(v) for v in data.get("figuras", {}).values()) == 0:
        story.append(Paragraph("Nenhuma figura anexada.", styles["small"]))
    else:
        story.append(lof)
    story.append(PageBreak())

    sections = [
        (1, "Contexto", data.get("contexto", "")),
        (2, "Situação observada", data.get("situacao", "")),
        (3, "Impacto no processo", data.get("impacto", "")),
        (4, "Lição aprendida", data.get("aprendizado", "")),
        (5, "Ação recomendada", data.get("acao", "")),
        (6, "Responsável pela ação", data.get("responsavel_acao", "")),
        (7, "Observações gerais", data.get("observacoes", "")),
    ]

    fig_num = 1
    for num, nome, texto in sections:
        h = Paragraph(f"{num}. {escape(nome)}", styles["section"])
        h._bookmark_name = f"sec_{num}"
        story.append(h)
        corpo = escape(texto or "Não informado.").replace("\n", "<br/>")
        story.append(Paragraph(corpo, styles["body"]))

        if num <= 5:
            for fig in data.get("figuras", {}).get(str(num), []):
                path = fig.get("path", "")
                if not path or not os.path.exists(path):
                    continue
                try:
                    img = _rl_image(path, 9.0 * cm, 7.5 * cm)
                    titulo = fig.get("titulo", "") or "Sem título"
                    caption = Paragraph(f"Figura {fig_num} - {escape(titulo)}", styles["caption"])
                    caption._bookmark_name = f"fig_{fig_num}"
                    story.append(KeepTogether([Spacer(1, 0.15 * cm), img, caption]))
                    fig_num += 1
                except Exception:
                    continue

    story.append(Spacer(1, 0.4 * cm))
    story.append(Paragraph("Documento gerado automaticamente pelo Sistema de Lições Aprendidas.", styles["small"]))

    doc.multiBuild(story)
    return output_path
