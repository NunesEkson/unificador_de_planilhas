from reportlab.lib import colors
from reportlab.lib.pagesizes import letter, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle


def gerar_pdf(df, caminho_pdf):
    """ Aqui vai receber o Pandas e Gerar o PDF"""
    dados_pdf = [df.columns.tolist()] + df.fillna("").astype(str).values.tolist()

    pdf = SimpleDocTemplate(caminho_pdf, pagesize=landscape(letter))
    tabela_pdf = Table(dados_pdf, repeatRows=1)

    estilo = TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4F81BD")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 7),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F2F2")]),
    ])
    tabela_pdf.setStyle(estilo)
    pdf.build([tabela_pdf])