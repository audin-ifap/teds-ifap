"""Gera, a partir de ted-ifap-planos.json (feito por atualizar_ted_ifap.py),
os arquivos para publicar no portal do IFAP:

    ted-ifap-AAAA-MM-DD.pdf   relatório para leitura
    ted-ifap-AAAA-MM-DD.xlsx  planilha com os dados abertos

Uso:
    python gerar_publicacao.py --data 2026-10-30

Requer: pip install reportlab openpyxl
"""
import argparse
import json
import re
from collections import defaultdict
from xml.sax.saxutils import escape
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.graphics.charts.barcharts import HorizontalBarChart, VerticalBarChart
from reportlab.graphics.shapes import Drawing
from reportlab.lib import colors
from reportlab.lib.enums import TA_JUSTIFY
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

VERDE = colors.HexColor("#1B6B45")
CINZA = colors.HexColor("#5F6B66")
LINHA = colors.HexColor("#D5DDD8")

SITUACAO = {
    "EM_EXECUCAO": "Em execução",
    "CUMPRIMENTO_OBJETO_INICIADO": "Cumprimento do objeto",
    "SEM_TERMO": "Sem termo assinado",
}
OUTRAS_SIGLAS = [
    ("IFAP", "Instituto Federal de Educação, Ciência e Tecnologia do Amapá"),
    ("TED", "Termo de Execução Descentralizada"),
    ("UG", "Unidade Gestora"),
    ("NC", "Nota de Crédito"),
    ("SEI", "Sistema Eletrônico de Informações"),
    ("FUNCERN", "Fundação de Apoio à Educação e ao Desenvolvimento Tecnológico do Rio Grande do Norte"),
    ("SETEC", "Secretaria de Educação Profissional e Tecnológica"),
    ("EPTNM", "Educação Profissional Técnica de Nível Médio"),
]
# Nomes por extenso das fundações de apoio conhecidas (a API traz o nome em maiúsculas e sem acentos).
NOMES_FUNDACOES = {
    "FAEPI": "Fundação de Apoio ao Ensino, Pesquisa, Extensão e Interiorização do IFAM",
}
SIGLAS_FUNDACOES_EXTRAS = {
    "FAEPI": [("IFAM", "Instituto Federal de Educação, Ciência e Tecnologia do Amazonas")],
}
FONTE_OUTRAS = ("Fonte: API do Contratos.gov.br (contratos.comprasnet.gov.br/api), contratos da UG 158150 com fundações "
                "de apoio contratadas para gerenciamento de recursos de projetos, identificadas automaticamente, e "
                "respectivos empenhos. Fundações contratadas para outros serviços, como concursos públicos, não entram.")
FONTE_FUNCERN = ("Fonte: API do Contratos.gov.br (contratos.comprasnet.gov.br/api), contratos da UG 158150 "
                 "com a FUNCERN (CNPJ 02.852.277/0001-78) e respectivos empenhos.")
NOTA_FUNCERN = ("Contratos firmados por dispensa de licitação para gerenciamento de recursos e execução de projetos "
                "(Lei nº 8.958/1994). A coluna \"Plano TED\" indica o plano de ação de mesmo valor e objeto semelhante, "
                "identificado automaticamente; deve ser confirmada no processo. O valor \"Pago (aprox.)\" soma os "
                "pagamentos do exercício e de restos a pagar registrados nos empenhos vinculados ao contrato e deve "
                "ser conferido no Portal da Transparência.")
NOTA_AUDIN = ("Sobre estes dados: este relatório foi organizado pela Auditoria Interna (AUDIN) do IFAP como instrumento "
              "de transparência e de apoio ao controle social. As informações são extraídas automaticamente das APIs de "
              "dados abertos do Transferegov e do Contratos.gov.br, sem conferência manual, e podem conter erros, omissões "
              "ou defasagens das bases de origem. Qualquer inconsistência deve ser verificada caso a caso nos sistemas "
              "oficiais e nos respectivos processos administrativos.")
FONTE = ("Fonte: API de dados abertos do módulo TED do Transferegov "
         "(api-publica.transferegov.gestao.gov.br/ted), carga de {data}.")
RESSALVA = ("Planos de ação em que o IFAP (UG 158150) é a unidade descentralizada. "
            "A coluna \"Notas de crédito\" soma apenas as notas registradas no módulo TED; "
            "repasses registrados fora do módulo não aparecem.")


def brl(v):
    return "R$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def pct(v):
    return f"{v * 100:.1f}%".replace(".", ",")


def br_data(s):
    return "/".join(reversed(s[:10].split("-"))) if s else ""


def trechos(texto, limite=900):
    """Divide um texto longo em trechos de até `limite` caracteres, cortando entre frases."""
    t = " ".join((texto or "").split())
    if len(t) <= limite:
        return [t]
    frases = re.split(r"(?<=[.;])\s*(?=[A-ZÁÉÍÓÚÂÊÔÃÕÇ])", t)
    saida, atual = [], ""
    for f in frases:
        if atual and len(atual) + len(f) + 1 > limite:
            saida.append(atual)
            atual = f
        else:
            atual = f"{atual} {f}".strip()
    saida.append(atual)
    return saida


def fundacoes(outras):
    """Agrupa os contratos de outras fundações por CNPJ, mantendo a ordem: [(sigla, nome, cnpj, contratos)]."""
    grupos = {}
    for c in outras:
        grupos.setdefault(c["fundacao_cnpj"], []).append(c)
    saida = []
    for cnpj, lista in grupos.items():
        sigla = lista[0].get("fundacao_sigla") or ""
        saida.append((sigla, NOMES_FUNDACOES.get(sigla) or lista[0]["fundacao_nome"], cnpj, lista))
    return saida


def agrupar(linhas, chave):
    soma = defaultdict(float)
    for l in linhas:
        soma[str(l[chave])] += l["valor_total"]
    return soma


def grafico(dados, horizontal, largura, altura):
    d = Drawing(largura, altura)
    ch = HorizontalBarChart() if horizontal else VerticalBarChart()
    ch.x, ch.y = (60, 15) if horizontal else (45, 30)
    ch.width, ch.height = largura - ch.x - 20, altura - ch.y - 15
    ch.data = [[v / 1e6 for v in dados.values()]]
    ch.categoryAxis.categoryNames = list(dados.keys())
    ch.categoryAxis.labels.fontSize = 8
    ch.valueAxis.valueMin = 0
    ch.valueAxis.labels.fontSize = 7
    ch.valueAxis.labelTextFormat = "%.0f mi"
    ch.bars[0].fillColor = VERDE
    ch.bars[0].strokeColor = None
    ch.barLabelFormat = lambda v: f"{v:.1f}".replace(".", ",")
    ch.barLabels.fontSize = 7
    ch.barLabels.nudge = 8
    d.add(ch)
    return d


def gerar_pdf(linhas, data, saida, funcern=(), outras=()):
    est = getSampleStyleSheet()
    titulo = ParagraphStyle("t", parent=est["Title"], alignment=0, fontSize=18, textColor=VERDE, spaceAfter=4)
    sub = ParagraphStyle("s", parent=est["Normal"], fontSize=9, textColor=CINZA, leading=12, alignment=TA_JUSTIFY)
    h2 = ParagraphStyle("h", parent=est["Heading3"], fontSize=11, spaceBefore=8, spaceAfter=4)
    cel = ParagraphStyle("c", parent=est["Normal"], fontSize=7, leading=9)
    cel_j = ParagraphStyle("cj", parent=cel, alignment=TA_JUSTIFY)
    txt = lambda s: escape(" ".join((s or "").split()))

    total = sum(l["valor_total"] for l in linhas)
    nc = sum(l["valor_repassado_nc"] for l in linhas)
    exec_ = sum(1 for l in linhas if l["situacao_termo"] == "EM_EXECUCAO")

    doc = SimpleDocTemplate(str(saida), pagesize=landscape(A4), leftMargin=1.5 * cm, rightMargin=1.5 * cm,
                            topMargin=1.3 * cm, bottomMargin=1.3 * cm,
                            title="Termos de Execução Descentralizada do IFAP", author="IFAP")
    larg = doc.width
    corpo = [
        Paragraph("Termos de Execução Descentralizada (TED) do IFAP", titulo),
        Paragraph(f"Posição em {br_data(data)}. " + FONTE.format(data=br_data(data)), sub),
        Spacer(1, 6),
    ]
    nota = ParagraphStyle("n", parent=sub, textColor=colors.black, fontSize=8.5, leading=11)
    caixa = Table([[Paragraph(NOTA_AUDIN.replace("Sobre estes dados:", "<b>Sobre estes dados:</b>", 1), nota)]], colWidths=[larg])
    caixa.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.5, LINHA), ("LINEBEFORE", (0, 0), (0, -1), 3, VERDE),
        ("LEFTPADDING", (0, 0), (-1, -1), 10), ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]))
    corpo += [caixa, Spacer(1, 8)]

    resumo = [["Planos de ação", "Valor total pactuado", "Termos em execução", "Notas de crédito registradas"],
              [str(len(linhas)), brl(total), str(exec_), f"{brl(nc)} ({pct(nc / total)})" if total else brl(nc)]]
    t = Table(resumo, colWidths=[larg / 4] * 4)
    t.setStyle(TableStyle([
        ("FONTSIZE", (0, 0), (-1, 0), 8), ("TEXTCOLOR", (0, 0), (-1, 0), CINZA),
        ("FONTSIZE", (0, 1), (-1, 1), 14), ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
        ("BOX", (0, 0), (-1, -1), 0.5, LINHA), ("LINEAFTER", (0, 0), (-2, -1), 0.5, LINHA),
        ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 1), (-1, 1), 8), ("LEFTPADDING", (0, 0), (-1, -1), 8),
    ]))
    corpo += [t, Spacer(1, 6)]

    conc = dict(sorted(agrupar(linhas, "concedente").items(), key=lambda kv: kv[1]))
    anos = dict(sorted(agrupar(linhas, "ano").items()))
    meia = larg / 2 - 6
    g = Table([[Paragraph("Valor pactuado por concedente (R$ milhões)", h2), Paragraph("Valor pactuado por ano do plano (R$ milhões)", h2)],
               [grafico(conc, True, meia, 140), grafico(anos, False, meia, 140)]], colWidths=[meia + 6, meia + 6])
    g.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0)]))
    corpo += [g, Paragraph(RESSALVA, sub)]

    corpo.append(Paragraph("Planos de ação", h2))
    cab = ["Código", "Concedente", "Objeto", "Valor pactuado", "Notas de crédito", "Situação", "Vigência", "Processo SEI"]
    dados, fim_registro = [cab], []
    for l in sorted(linhas, key=lambda l: l["inicio_vigencia"] or ""):
        # objetos longos viram vários trechos, um por linha da tabela, para a quebra de página cair entre eles
        for i, trecho in enumerate(trechos(l["objeto"])):
            outros = [
                Paragraph(l["codigo"], cel), l["concedente"], None,
                brl(l["valor_total"]), brl(l["valor_repassado_nc"]), Paragraph(SITUACAO.get(l["situacao_termo"], l["situacao_termo"]), cel),
                Paragraph(f"{br_data(l['inicio_vigencia'])} a {br_data(l['fim_vigencia'])}", cel), Paragraph(l["processo_sei"] or "", cel),
            ] if i == 0 else [""] * 8
            outros[2] = Paragraph(txt(trecho), cel_j)
            dados.append(outros)
        fim_registro.append(len(dados) - 1)
    w = [3.6, 1.6, 10.2, 2.5, 2.5, 2.5, 2.3, 3.8]
    w = [x * larg / sum(w) for x in w]
    tab = Table(dados, colWidths=w, repeatRows=1)
    tab.setStyle(TableStyle([
        ("FONTSIZE", (0, 0), (-1, -1), 7), ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("BACKGROUND", (0, 0), (-1, 0), VERDE),
        ("VALIGN", (0, 0), (-1, -1), "TOP"), ("ALIGN", (3, 1), (4, -1), "RIGHT"),
        ("TOPPADDING", (0, 1), (-1, -1), 1), ("BOTTOMPADDING", (0, 1), (-1, -1), 1),
    ] + [("LINEBELOW", (0, r), (-1, r), 0.4, LINHA) for r in fim_registro]
      + [("BOTTOMPADDING", (0, r), (-1, r), 5) for r in fim_registro]
      + [("TOPPADDING", (0, r + 1), (-1, r + 1), 5) for r in [0] + fim_registro[:-1]]))
    corpo.append(tab)

    def tabela_contratos(contratos):
        cab = ["Contrato", "Projeto", "Plano TED", "Valor global", "Pago (aprox.)", "Vigência", "Processo"]
        dados = [cab] + [[
            f["numero"], Paragraph(txt(f["projeto"]), cel_j),
            Paragraph(f["plano_ted"].replace(" / ", "<br/>") or "—", cel), brl(f["valor_global"]), brl(f["pago_aprox"]),
            Paragraph(f"{br_data(f['vigencia_inicio'])} a {br_data(f['vigencia_fim'])}", cel), Paragraph(f["processo"] or "", cel),
        ] for f in contratos]
        w = [2.0, 9.3, 3.9, 2.6, 2.6, 2.4, 3.5]
        w = [x * larg / sum(w) for x in w]
        tf = Table(dados, colWidths=w, repeatRows=1)
        tf.setStyle(TableStyle([
            ("FONTSIZE", (0, 0), (-1, -1), 7), ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("BACKGROUND", (0, 0), (-1, 0), VERDE),
            ("VALIGN", (0, 0), (-1, -1), "TOP"), ("ALIGN", (3, 1), (4, -1), "RIGHT"),
            ("LINEBELOW", (0, 1), (-1, -1), 0.4, LINHA),
        ]))
        return tf

    if funcern:
        vg = sum(f["valor_global"] for f in funcern)
        pg = sum(f["pago_aprox"] for f in funcern)
        corpo.append(Paragraph("Contratos com a fundação de apoio (FUNCERN)", h2))
        corpo.append(Paragraph(
            f"O IFAP mantém {len(funcern)} contratos com a FUNCERN, no valor global de {brl(vg)}, com pagamentos "
            f"registrados de aproximadamente {brl(pg)}. "
            f"{sum(1 for f in funcern if f['plano_ted'])} deles correspondem a planos de ação TED listados acima. "
            + NOTA_FUNCERN, sub))
        corpo.append(Spacer(1, 4))
        corpo += [tabela_contratos(funcern), Spacer(1, 3), Paragraph(FONTE_FUNCERN, sub)]

    if outras:
        titulo_outras = Paragraph("Contratos com outras fundações de apoio", h2)
        for i, (sigla, nome, cnpj, lista) in enumerate(fundacoes(outras)):
            vg = sum(f["valor_global"] for f in lista)
            pg = sum(f["pago_aprox"] for f in lista)
            rotulo = f"{sigla} ({nome})" if sigla else nome
            n = len(lista)
            resumo_f = Paragraph(
                f"<b>{escape(rotulo)}</b>, CNPJ {cnpj}: {n} {'contrato' if n == 1 else 'contratos'}, no valor global de "
                f"{brl(vg)}, com pagamentos registrados de aproximadamente {brl(pg)}. "
                f"{sum(1 for f in lista if f['plano_ted'])} com plano de ação TED correspondente.", sub)
            bloco = ([titulo_outras] if i == 0 else []) + [resumo_f, Spacer(1, 3), tabela_contratos(lista)]
            # mantém título, resumo e tabela na mesma página quando a tabela é curta
            corpo += ([KeepTogether(bloco)] if n <= 15 else bloco) + [Spacer(1, 6)]
        corpo.append(Paragraph(FONTE_OUTRAS, sub))

    corpo.append(Paragraph("Siglas utilizadas", h2))
    orgaos = {}
    for l in linhas:
        o = orgaos.setdefault(l["concedente"], {"nome": l.get("concedente_nome") or "", "sup": l.get("orgao_superior"),
                                                "sup_nome": l.get("orgao_superior_nome") or "", "n": 0, "valor": 0.0})
        o["n"] += 1
        o["valor"] += l["valor_total"]
    sig = [["Sigla", "Nome", "Vinculação", "Planos", "Valor pactuado"]]
    for s, o in sorted(orgaos.items(), key=lambda kv: -kv[1]["valor"]):
        vinc = "" if o["sup"] == s else f"{o['sup_nome']} ({o['sup']})"
        sig.append([s, Paragraph(o["nome"], cel), Paragraph(vinc, cel), str(o["n"]), brl(o["valor"])])
    extras = []
    for sigla, nome, _, _ in fundacoes(outras):
        if sigla:
            extras += [(sigla, nome)] + SIGLAS_FUNDACOES_EXTRAS.get(sigla, [])
    for s, nome in OUTRAS_SIGLAS + extras:
        sig.append([s, Paragraph(nome, cel), "", "", ""])
    ws_ = [2.2, 9, 8, 1.8, 3.2]
    ts = Table(sig, colWidths=[x * cm for x in ws_], hAlign="LEFT")
    n_org = len(orgaos)
    ts.setStyle(TableStyle([
        ("FONTSIZE", (0, 0), (-1, -1), 7), ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("BACKGROUND", (0, 0), (-1, 0), VERDE),
        ("FONTNAME", (0, 1), (0, -1), "Helvetica-Bold"), ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ALIGN", (3, 1), (4, -1), "RIGHT"), ("LINEBELOW", (0, 1), (-1, -1), 0.4, LINHA),
        ("LINEABOVE", (0, n_org + 1), (-1, n_org + 1), 0.8, CINZA),
    ]))
    corpo.append(ts)

    def rodape(c, d):
        c.saveState()
        c.setFont("Helvetica", 7)
        c.setFillColor(CINZA)
        c.drawString(doc.leftMargin, 0.7 * cm, FONTE.format(data=br_data(data)))
        c.drawRightString(doc.leftMargin + doc.width, 0.7 * cm, f"Página {d.page}")
        c.restoreState()

    doc.build(corpo, onFirstPage=rodape, onLaterPages=rodape)


def gerar_xlsx(linhas, data, saida, funcern=(), outras=()):
    wb = Workbook()
    ws = wb.active
    ws.title = "Planos de ação"
    colunas = [
        ("codigo", "Código do plano de ação", 24), ("ano", "Ano", 7), ("situacao_plano", "Situação do plano", 14),
        ("situacao_termo", "Situação do termo", 22), ("concedente", "Concedente", 12), ("concedente_nome", "Nome do concedente", 36),
        ("orgao_superior", "Órgão superior", 12), ("orgao_superior_nome", "Nome do órgão superior", 36),
        ("programa", "Programa", 40), ("objeto", "Objeto", 70), ("valor_total", "Valor pactuado (R$)", 16),
        ("valor_repassado_nc", "Notas de crédito no módulo TED (R$)", 18), ("inicio_vigencia", "Início da vigência", 12),
        ("fim_vigencia", "Fim da vigência", 12), ("assinatura_termo", "Assinatura do termo", 12),
        ("processo_sei", "Processo SEI", 22), ("metas", "Nº de metas", 9),
    ]
    ws.append([c[1] for c in colunas])
    for l in linhas:
        linha = []
        for chave, _, _ in colunas:
            v = l[chave]
            if chave == "situacao_termo":
                v = SITUACAO.get(v, v)
            elif chave in ("inicio_vigencia", "fim_vigencia", "assinatura_termo") and v:
                v = date.fromisoformat(v[:10])
            elif chave == "ano":
                v = int(v)
            linha.append(v)
        ws.append(linha)
    for i, (chave, _, larg) in enumerate(colunas, 1):
        letra = get_column_letter(i)
        ws.column_dimensions[letra].width = larg
        for cel in ws[letra][1:]:
            if chave in ("valor_total", "valor_repassado_nc"):
                cel.number_format = '#,##0.00'
            elif chave in ("inicio_vigencia", "fim_vigencia", "assinatura_termo"):
                cel.number_format = "DD/MM/YYYY"
            elif chave in ("objeto", "programa"):
                cel.alignment = Alignment(wrap_text=True, vertical="top")
    for cel in ws[1]:
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor="1B6B45")
        cel.alignment = Alignment(wrap_text=True, vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    if funcern:
        wf = wb.create_sheet("Contratos FUNCERN")
        cols = [("numero", "Contrato", 11), ("processo", "Processo", 22), ("projeto", "Projeto", 60), ("plano_ted", "Plano TED relacionado", 26),
                ("valor_global", "Valor global (R$)", 16), ("pago_aprox", "Pago, aprox. (R$)", 16), ("vigencia_inicio", "Início da vigência", 12),
                ("vigencia_fim", "Fim da vigência", 12), ("modalidade", "Modalidade", 11), ("situacao", "Situação", 9), ("objeto", "Objeto completo", 80)]
        wf.append([c[1] for c in cols])
        for f in funcern:
            wf.append([date.fromisoformat(f[k]) if k.startswith("vigencia") and f[k] else f[k] for k, _, _ in cols])
        for i, (k, _, lg) in enumerate(cols, 1):
            letra = get_column_letter(i)
            wf.column_dimensions[letra].width = lg
            for c in wf[letra][1:]:
                if k in ("valor_global", "pago_aprox"):
                    c.number_format = '#,##0.00'
                elif k.startswith("vigencia"):
                    c.number_format = "DD/MM/YYYY"
                elif k in ("projeto", "objeto"):
                    c.alignment = Alignment(wrap_text=True, vertical="top")
        for c in wf[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1B6B45")
            c.alignment = Alignment(wrap_text=True, vertical="center")
        wf.freeze_panes = "A2"
        wf.auto_filter.ref = wf.dimensions

    if outras:
        wo = wb.create_sheet("Outras fundações")
        cols = [("fundacao_sigla", "Sigla", 10), ("fundacao_nome", "Fundação", 40), ("fundacao_cnpj", "CNPJ", 20),
                ("numero", "Contrato", 11), ("processo", "Processo", 22), ("projeto", "Projeto", 60),
                ("plano_ted", "Plano TED relacionado", 26), ("valor_global", "Valor global (R$)", 16),
                ("pago_aprox", "Pago, aprox. (R$)", 16), ("vigencia_inicio", "Início da vigência", 12),
                ("vigencia_fim", "Fim da vigência", 12), ("modalidade", "Modalidade", 11), ("situacao", "Situação", 9),
                ("objeto", "Objeto completo", 80)]
        wo.append([c[1] for c in cols])
        for f in outras:
            wo.append([date.fromisoformat(f[k]) if k.startswith("vigencia") and f[k] else f[k] for k, _, _ in cols])
        for i, (k, _, lg) in enumerate(cols, 1):
            letra = get_column_letter(i)
            wo.column_dimensions[letra].width = lg
            for c in wo[letra][1:]:
                if k in ("valor_global", "pago_aprox"):
                    c.number_format = '#,##0.00'
                elif k.startswith("vigencia"):
                    c.number_format = "DD/MM/YYYY"
                elif k in ("projeto", "objeto", "fundacao_nome"):
                    c.alignment = Alignment(wrap_text=True, vertical="top")
        for c in wo[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1B6B45")
            c.alignment = Alignment(wrap_text=True, vertical="center")
        wo.freeze_panes = "A2"
        wo.auto_filter.ref = wo.dimensions

    info = wb.create_sheet("Fonte e notas")
    textos = (["Termos de Execução Descentralizada (TED) do IFAP", f"Posição em {br_data(data)}", NOTA_AUDIN,
               FONTE.format(data=br_data(data)), RESSALVA]
              + ([FONTE_FUNCERN, NOTA_FUNCERN] if funcern else [])
              + ([FONTE_OUTRAS] if outras else []))
    for texto in textos:
        info.append([texto])
    info["A1"].font = Font(bold=True, size=13)
    info["A3"].font = Font(bold=True)
    info.column_dimensions["A"].width = 130
    for linha in info.iter_rows(min_row=3):
        linha[0].alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(saida)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--entrada", default="ted-ifap-planos.json")
    ap.add_argument("--funcern", default="ted-ifap-funcern.json", help="contratos com a FUNCERN (opcional)")
    ap.add_argument("--outras", default="ted-ifap-outras-fundacoes.json",
                    help="contratos com outras fundações de apoio (opcional)")
    ap.add_argument("--data", default=date.today().isoformat(), help="data da carga da API (AAAA-MM-DD)")
    args = ap.parse_args()

    linhas = json.loads(Path(args.entrada).read_text(encoding="utf-8"))
    funcern = json.loads(Path(args.funcern).read_text(encoding="utf-8")) if Path(args.funcern).exists() else []
    outras = json.loads(Path(args.outras).read_text(encoding="utf-8")) if Path(args.outras).exists() else []
    base = f"ted-ifap-{args.data}"
    gerar_pdf(linhas, args.data, f"{base}.pdf", funcern, outras)
    gerar_xlsx(linhas, args.data, f"{base}.xlsx", funcern, outras)
    print(f"Gerados {base}.pdf e {base}.xlsx")


if __name__ == "__main__":
    main()
