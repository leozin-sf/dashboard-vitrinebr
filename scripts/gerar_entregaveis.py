"""Gera os entregáveis da Atividade 03 a partir dos dados e do print do dashboard:

  * entregaveis/Atividade03_Blueprint_VitrineBR.docx  (modelo da professora preenchido)
  * entregaveis/Apresentacao_VitrineBR.pptx            (roteiro de 6 slides)

Pré-requisitos: dados processados (src/preparar_dados.py) e o print
entregaveis/dashboard_print.png (tirado do app Streamlit).

Uso:  python scripts/gerar_entregaveis.py
"""
from copy import deepcopy
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor as PRGB
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt as PPt

RAIZ = Path(__file__).resolve().parents[1]
PROC = RAIZ / "data" / "processed"
ENT = RAIZ / "entregaveis"
MODELO = RAIZ.parent / "Atividade Final  - Blueprint do Dashboard.docx"
PRINT = ENT / "dashboard_print.png"

# Preencha aqui os nomes da equipe (aparecem no .docx e no slide 1)
INTEGRANTES = [
    ("Leonardo Silva Ferreira", "2319973"),
    ("André Lima Vieira", "2214650"),
    ("Luiz Henrique Ribeiro Alexandre Braga", "2520528"),
    ("João Italo Cardoso Lima", "2315709"),
]
NOME_EQUIPE = ""  # opcional: nome da equipe para o slide 1


# --------------------------------------------------------------------------- #
# Números reais calculados da base (para não haver valor "chutado" no texto)
# --------------------------------------------------------------------------- #
def br(v, casas=1):
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def calcular():
    p = pd.read_parquet(PROC / "pedidos.parquet")
    sd = pd.read_parquet(PROC / "service_desk.parquet")
    e = p[p["entregue"]]
    uf = e.groupby("uf_cliente").agg(atraso=("atrasado", "mean"), n=("pedido_id", "count"),
                                     fat=("faturamento", "sum"), nota=("nota", "mean"))
    uf15 = uf[(uf["atraso"] > 0.15) & (uf["n"] >= 30)].sort_values("atraso", ascending=False)
    reg = e.groupby("regiao")["atrasado"].mean()
    sat = e.groupby("atrasado").agg(nota=("nota", "mean"), neg=("avaliacao_negativa", "mean"))
    post = e.groupby("postagem_atrasada")["atrasado"].mean()
    mes = e.groupby("mes")["no_prazo"].mean()
    cat = (e.groupby("categoria").agg(atraso=("atrasado", "mean"), n=("pedido_id", "count"))
           .query("n >= 300").sort_values("atraso", ascending=False))
    return {
        "pedidos": len(p), "fat": p["faturamento"].sum(), "no_prazo": e["no_prazo"].mean(),
        "nota": p["nota"].mean(),
        "fat_atraso": e.loc[e["atrasado"] == True, "faturamento"].sum(),  # noqa: E712
        "uf15": uf15, "ne": reg["Nordeste"], "se": reg["Sudeste"],
        "nota_ok": sat.loc[False, "nota"], "nota_atr": sat.loc[True, "nota"],
        "neg_ok": sat.loc[False, "neg"], "neg_atr": sat.loc[True, "neg"],
        "post_ok": post.loc[False], "post_atr": post.loc[True],
        "pct_post_atr": p["postagem_atrasada"].mean(),
        "h_aprov": e["horas_aprovacao"].mean(), "d_post": e["dias_postagem"].mean(),
        "d_transp": e["dias_transporte"].mean(),
        "nov17": mes[pd.Timestamp("2017-11-01")], "fev18": mes[pd.Timestamp("2018-02-01")],
        "mar18": mes[pd.Timestamp("2018-03-01")],
        "meses_abaixo": int((mes < 0.95).sum()), "n_meses": len(mes),
        "top_cat": cat.index[0], "top_cat_atr": cat["atraso"].iloc[0],
        "sd_meses_fora": int((sd["disponibilidade"] < 0.995).sum()),
    }


# --------------------------------------------------------------------------- #
# Recortes do print para os slides
# --------------------------------------------------------------------------- #
def recortar_print():
    img = Image.open(PRINT)
    w, h = img.size
    s = w / 1391  # print salvo em escala 1,5x; referência visual de 1391 px de largura
    corte_base = min(h, int(1665 * s))
    img.crop((0, 0, w, corte_base)).save(ENT / "dashboard_print_completo.png")
    img.crop((0, 0, w, int(632 * s))).save(ENT / "print_camadas_1_2.png")
    img.crop((int(320 * s), int(640 * s), w, corte_base)).save(ENT / "print_camadas_2_3.png")


# --------------------------------------------------------------------------- #
# DOCX — preenche o modelo da professora
# --------------------------------------------------------------------------- #
AZUL_DOC = RGBColor(0x0E, 0x3D, 0x7E)


def trocar_powerbi(doc):
    """O dashboard foi feito em Python (autorizado pela professora)."""
    trocas = [("DO POWER BI", "EM PYTHON"), ("NO POWER BI", "EM PYTHON"),
              ("POWER BI", "PYTHON"), ("Power BI + Slides", "Python + Slides"),
              ("(Power BI)", "(Python · Streamlit + Plotly)"), ("no Power BI", "em Python"),
              ("Power BI", "Python")]

    def trocar(par):
        for r in par.runs:
            for a, b in trocas:
                if a in r.text:
                    r.text = r.text.replace(a, b)
    for par in doc.paragraphs:
        trocar(par)
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for par in c.paragraphs:
                    trocar(par)


def escrever(par, texto, negrito=False, cor=None, tam=None):
    r = par.add_run(texto)
    r.bold = negrito
    if cor:
        r.font.color.rgb = cor
    if tam:
        r.font.size = Pt(tam)
    return r


def substituir_sublinhado(par, novo, cor=AZUL_DOC):
    """Troca o run de '_____' pelo texto da equipe (mantém o restante)."""
    import re
    primeiro = True
    for r in par.runs:
        if not re.search(r"_{5,}", r.text):
            continue
        if set(r.text.strip()) == {"_"}:  # run só de sublinhado
            if primeiro:
                r.text = novo
                r.font.color.rgb = cor
                primeiro = False
            else:
                r.text = ""
        else:  # rótulo + sublinhado no mesmo run ("Sua Pergunta 01: ____")
            rotulo = re.sub(r"_{5,}\s*", "", r.text)
            r.text = rotulo
            if primeiro:
                novo_run = deepcopy(r._r)
                r._r.addnext(novo_run)
                from docx.text.run import Run
                nr = Run(novo_run, par)
                nr.text = novo
                nr.font.color.rgb = cor
                primeiro = False


def celula_texto(cel, texto, negrito=False, tam=9.5):
    par = cel.paragraphs[0]
    for r in par.runs:
        r.text = ""
    escrever(par, texto, negrito=negrito, tam=tam)


def gerar_docx(k):
    doc = Document(MODELO)
    trocar_powerbi(doc)
    T = doc.tables

    # ---- 1. Identificação --------------------------------------------------
    t = T[1]
    substituir_sublinhado(t.cell(0, 1).paragraphs[0], "VitrineBR (empresa fictícia)")
    p = t.cell(1, 1).paragraphs[0]
    for r in p.runs:
        r.text = ""
    linhas = [f"{i}. {nome} — Matrícula {mat}" for i, (nome, mat) in enumerate(INTEGRANTES, 1)]
    escrever(p, "\n".join(linhas), cor=AZUL_DOC)
    substituir_sublinhado(t.cell(2, 1).paragraphs[0],
                          "Varejo e e-commerce — marketplace que conecta pequenos lojistas "
                          "a clientes de todo o Brasil (Lojista → VitrineBR → Cliente)")
    p = t.cell(3, 1).paragraphs[0]
    p.runs[0].text = p.runs[0].text.replace("[ ] Kaggle", "[X] Kaggle")
    substituir_sublinhado(t.cell(4, 1).paragraphs[0],
                          "Brazilian E-Commerce Public Dataset by Olist — ~100 mil pedidos "
                          "reais (2016–2018); recorte analisado: jan/2017 a ago/2018 "
                          f"({br(k['pedidos'], 0)} pedidos)")
    p = t.cell(5, 1).paragraphs[0]
    for r in p.runs:
        r.text = ""
    escrever(p, "CEO e Diretoria Executiva; Diretoria de Operações (Logística e SAC) — "
                "cliente do SLA; Diretoria Comercial (Relacionamento com Lojistas); "
                "Diretoria de Tecnologia (Sistemas, Dados e BI).", cor=AZUL_DOC)

    # ---- 2.1 Problema --------------------------------------------------------
    p = T[3].cell(0, 0).paragraphs[0]
    substituir_sublinhado(
        p,
        "No processo AS-IS da VitrineBR (do pedido à entrega), o pagamento é conferido "
        "manualmente, o lojista é avisado por e-mail e faz a etiqueta à mão, e a "
        "transportadora entrega sem rastreio integrado. Sem notícias, o cliente liga para "
        "o SAC, que procura o pedido numa planilha (retrabalho). A diretoria recebe "
        "reclamações de atraso e notas baixas, mas não tem visibilidade sobre QUAIS estados, "
        "categorias, meses e ETAPAS do processo concentram os estouros do prazo prometido. "
        f"Na base, {br((1 - k['no_prazo']) * 100)}% dos pedidos entregues chegaram depois da "
        f"data prometida (meta: ≤ 5%), somando R$ {br(k['fat_atraso'] / 1e6, 2)} mi em "
        f"pedidos atrasados, e a nota média cai de {br(k['nota_ok'], 2)} para "
        f"{br(k['nota_atr'], 2)} quando há atraso — o que ameaça a prioridade competitiva "
        "nº 1 (Confiabilidade) e o objetivo de negócio da Atividade 02 (entregar no prazo "
        "com nota média ≥ 4/5).")

    # ---- 2.2 Perguntas --------------------------------------------------------
    perguntas = [
        "Entre jan/2017 e ago/2018, quais estados (UF) e categorias de produtos da VitrineBR "
        "apresentaram taxa de estouro do prazo de entrega prometido superior a 15%, e qual foi "
        "o faturamento envolvido nesses pedidos atrasados e o impacto na nota média dos "
        "clientes, para priorizar onde agir primeiro?",
        "No mesmo período, quanto a nota média e o percentual de avaliações negativas "
        "(notas 1 e 2 — proxy de reclamação) pioram quando o pedido é entregue com atraso, "
        "por estado, e quanto do faturamento (R$) está exposto a clientes insatisfeitos e "
        "com risco de não recompra?",
        "Qual é a tendência mensal (jan/2017 a ago/2018) do % de entregas no prazo e da "
        "disponibilidade da plataforma frente às metas (≥ 95% e SLA ≥ 99,5%), em quais meses "
        "— como Black Friday e início de 2018 — as metas foram estouradas, e quais frentes "
        "exigem automação TO-BE ou renegociação de contrato com transportadoras?",
        "Em qual etapa do processo AS-IS (aprovação do pagamento, postagem pelo lojista ou "
        "transporte) o pedido fica mais tempo parado, e quanto a postagem fora do prazo pelo "
        "lojista aumenta a taxa de atraso ao cliente, justificando o investimento no Portal "
        "do Lojista com etiqueta automática e no rastreio via API?",
    ]
    for i, texto in enumerate(perguntas):
        p = T[4 + i].cell(0, 0).paragraphs[0]
        substituir_sublinhado(p, texto)

    # ---- 3. Matriz de KPIs ------------------------------------------------------
    kpis = [
        ("Faturamento (GMV) e Receita em pedidos atrasados (R$)",
         "Cartão de KPI (topo)",
         "Valor único e absoluto que a Alta Gestão precisa ler em 1 segundo; o cartão "
         "mostra o número grande + contexto (ticket médio / % do faturamento atrasado), sem "
         "eixo que distraia. Responde ao impacto financeiro das Perguntas 01 e 02."),
        ("% de entregas no prazo (SLA de entrega) — meta ≥ 95%",
         "Cartão com status + Gráfico de linhas mensal com linha de meta",
         "O cartão traz o valor e o semáforo (ícone + texto, não só cor). A linha é o visual "
         "correto para tendência no tempo; a linha tracejada de meta e os pontos vermelhos "
         "destacam os meses fora do SLA (Black Friday nov/17 e fev–mar/18). Pergunta 03."),
        ("Taxa de atraso por estado (UF) e por categoria",
         "Barras horizontais ordenadas (ranking) com destaque > 15%",
         "Comparar muitas categorias nominais exige barras horizontais: rótulos legíveis e "
         "ordenação do pior para o melhor. Só os estados acima do limite de 15% ficam em "
         "vermelho (destaque seletivo); os demais em cinza. Pergunta 01."),
        ("Nota média do cliente (meta ≥ 4,0) e % de avaliações negativas (1–2)",
         "Cartão + Colunas comparativas (no prazo × atrasado)",
         "Duas colunas lado a lado com rótulo de valor evidenciam a queda da satisfação "
         f"({br(k['nota_ok'], 2)} → {br(k['nota_atr'], 2)}) com uma linha de meta 4,0. "
         "Comparação simples entre 2 grupos = colunas, sem pizza. Pergunta 02."),
        ("Tempo médio por etapa do processo (aprovação, postagem, transporte) e "
         "% de postagens fora do prazo pelo lojista",
         "Barras horizontais por etapa + Colunas (postagem no prazo × atrasada)",
         "As barras seguem a ordem do BPMN AS-IS e mostram onde o pedido 'para'; as colunas "
         "comparam a taxa de atraso quando o lojista posta no prazo ou não, mostrando a "
         "relação causa → efeito que justifica o Portal do Lojista (TO-BE). Pergunta 04."),
        ("Disponibilidade da plataforma (I01, SLA ≥ 99,5%) e MTTR P1 (I02, ≤ 2 h)",
         "Cartão (topo) + Linha mensal com faixa de SLA; filtros e tabela detalhada na base",
         "Liga o painel à governança da Atividade 02 (COBIT DSS02 / ITIL). A linha mostra "
         "os meses que estouraram o SLA. Dados simulados: a base Olist não possui logs de TI. "
         "Na base do painel, segmentadores (data, região, UF, categoria) e tabela exportável."),
    ]
    t = T[8]
    for i, linha in enumerate(kpis):
        for j, txt in enumerate(linha):
            celula_texto(t.cell(i + 1, j), txt, negrito=(j == 0), tam=9)

    # ---- 4. Print ------------------------------------------------------------
    cel = T[10].cell(0, 0)
    p = cel.paragraphs[0]
    for r in p.runs[1:]:
        r.text = ""
    p.runs[0].text = "📷 PRINT DO DASHBOARD EM PYTHON (STREAMLIT + PLOTLY) — AS 3 CAMADAS"
    pi = cel.add_paragraph()
    pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pi.add_run().add_picture(str(ENT / "dashboard_print_completo.png"), width=Cm(16.5))
    leg = cel.add_paragraph()
    escrever(leg, "Topo: cartões executivos (faturamento, % no prazo, nota, receita em atraso, "
                  "disponibilidade). Centro: tendências e comparativos dos gargalos do BPMN. "
                  "Lateral/base: filtros (período, região, UF, categoria) e tabela detalhada "
                  "dos pedidos atrasados com exportação CSV.", tam=8.5)

    # Leitura dos resultados (DIKW) logo após o print
    ancora = T[10]._tbl
    blocos = [
        ("Leitura do painel — da Informação à Sabedoria (DIKW)", True),
        (f"P01 · {', '.join(k['uf15'].index)} passam de 15% de atraso "
         f"({', '.join(br(v * 100) + '%' for v in k['uf15']['atraso'])}); o Nordeste atrasa "
         f"{br(k['ne'] * 100)}% contra {br(k['se'] * 100)}% do Sudeste. Pedidos atrasados "
         f"somam R$ {br(k['fat_atraso'] / 1e6, 2)} mi. Categoria com maior atraso: "
         f"{k['top_cat']} ({br(k['top_cat_atr'] * 100)}%).", False),
        (f"P02 · Com atraso, a nota média cai de {br(k['nota_ok'], 2)} para "
         f"{br(k['nota_atr'], 2)} e as avaliações negativas sobem de "
         f"{br(k['neg_ok'] * 100)}% para {br(k['neg_atr'] * 100)}%.", False),
        (f"P03 · {k['meses_abaixo']} de {k['n_meses']} meses ficaram abaixo da meta de 95%; "
         f"piores: nov/17 ({br(k['nov17'] * 100)}%, Black Friday), fev/18 "
         f"({br(k['fev18'] * 100)}%) e mar/18 ({br(k['mar18'] * 100)}%).", False),
        (f"P04 · A maior etapa é o transporte ({br(k['d_transp'])} dias), seguido da postagem "
         f"pelo lojista ({br(k['d_post'])} dias). Quando o lojista posta fora do prazo "
         f"({br(k['pct_post_atr'] * 100)}% dos pedidos), o atraso ao cliente sobe de "
         f"{br(k['post_ok'] * 100)}% para {br(k['post_atr'] * 100)}% "
         f"({br(k['post_atr'] / k['post_ok'])}× mais).", False),
    ]
    novos = []
    for txt, neg in blocos:
        par = doc.add_paragraph()
        escrever(par, txt, negrito=neg, tam=10 if not neg else 11,
                 cor=AZUL_DOC if neg else None)
        par.paragraph_format.space_after = Pt(3)
        novos.append(par._p)
    for el in reversed(novos):
        ancora.addnext(el)

    saida = ENT / "Atividade03_Blueprint_VitrineBR.docx"
    doc.save(saida)
    return saida


# --------------------------------------------------------------------------- #
# PPTX — roteiro de 6 slides
# --------------------------------------------------------------------------- #
NAVY = PRGB(0x0E, 0x3D, 0x7E)
AZUL = PRGB(0x25, 0x7D, 0xE0)
LARANJA = PRGB(0xF4, 0x72, 0x30)
VERMELHO = PRGB(0xDC, 0x3C, 0x3D)
TXT = PRGB(0x19, 0x19, 0x19)
TXT2 = PRGB(0x5F, 0x63, 0x68)
FUNDO = PRGB(0xF6, 0xF7, 0xF9)
BRANCO = PRGB(0xFF, 0xFF, 0xFF)


def caixa(slide, x, y, w, h, texto="", tam=14, cor=TXT, negrito=False, alin=PP_ALIGN.LEFT,
          fonte="Segoe UI"):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.05)
    linhas = texto if isinstance(texto, list) else [texto]
    for i, ln in enumerate(linhas):
        par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        par.alignment = alin
        if isinstance(ln, tuple):
            ln, kw = ln
        else:
            kw = {}
        r = par.add_run()
        r.text = ln
        r.font.size = PPt(kw.get("tam", tam))
        r.font.bold = kw.get("negrito", negrito)
        r.font.color.rgb = kw.get("cor", cor)
        r.font.name = fonte
        par.space_after = PPt(kw.get("esp", 6))
    return tb


def retangulo(slide, x, y, w, h, cor, borda=None):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y),
                               Inches(w), Inches(h))
    s.adjustments[0] = 0.06
    s.fill.solid()
    s.fill.fore_color.rgb = cor
    if borda:
        s.line.color.rgb = borda
        s.line.width = PPt(0.75)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    return s


def cabecalho(slide, n, titulo, kicker):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = FUNDO
    barra = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.12), Inches(7.5))
    barra.fill.solid()
    barra.fill.fore_color.rgb = AZUL
    barra.line.fill.background()
    caixa(slide, 0.55, 0.35, 10, 0.35, kicker.upper(), tam=11, cor=AZUL, negrito=True)
    caixa(slide, 0.55, 0.65, 12.2, 0.8, titulo, tam=28, cor=NAVY, negrito=True)
    caixa(slide, 11.3, 7.0, 1.8, 0.3, f"VitrineBR · {n}/6", tam=10, cor=TXT2,
          alin=PP_ALIGN.RIGHT)


def cartao_kpi(slide, x, y, w, valor, rotulo, cor_valor=NAVY):
    retangulo(slide, x, y, w, 1.25, BRANCO, borda=PRGB(0xE3, 0xE5, 0xE8))
    caixa(slide, x + 0.15, y + 0.12, w - 0.3, 0.6, valor, tam=26, cor=cor_valor, negrito=True)
    caixa(slide, x + 0.15, y + 0.72, w - 0.3, 0.5, rotulo, tam=11, cor=TXT2)


def gerar_pptx(k):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    vazio = prs.slide_layouts[6]

    # ---- Slide 1 · Empresa e equipe ----------------------------------------
    s = prs.slides.add_slide(vazio)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = NAVY
    caixa(s, 0.8, 0.6, 11, 0.4, "GERÊNCIA DE IMPLANTAÇÃO DE SISTEMAS · ATIVIDADE 03 · TCD",
          tam=12, cor=PRGB(0x9D, 0xC8, 0xF7), negrito=True)
    caixa(s, 0.8, 1.6, 11, 1.2, "VitrineBR", tam=60, cor=BRANCO, negrito=True)
    caixa(s, 0.8, 2.75, 11, 0.8, "Dashboard Organizacional de Entregas, Satisfação e SLA",
          tam=24, cor=BRANCO)
    caixa(s, 0.8, 3.5, 11.5, 0.9,
          "Marketplace que conecta pequenos lojistas a clientes de todo o Brasil · "
          "Varejo e e-commerce · Lojista → VitrineBR → Cliente",
          tam=15, cor=PRGB(0xCC, 0xE3, 0xFD))
    caixa(s, 0.8, 4.55, 6, 0.35, f"EQUIPE · {NOME_EQUIPE}" if NOME_EQUIPE else "EQUIPE", tam=12,
          cor=PRGB(0x9D, 0xC8, 0xF7), negrito=True)
    caixa(s, 0.8, 4.95, 6.6, 1.8,
          [(f"{nome}  ·  {mat}", {"esp": 3}) for nome, mat in INTEGRANTES], tam=14, cor=BRANCO)
    caixa(s, 7.6, 4.55, 5, 0.35, "BASE DE DADOS", tam=12, cor=PRGB(0x9D, 0xC8, 0xF7),
          negrito=True)
    caixa(s, 7.6, 4.95, 5.2, 1.8,
          [f"Kaggle · Brazilian E-Commerce Public Dataset by Olist",
           f"{br(k['pedidos'], 0)} pedidos reais · jan/2017 a ago/2018",
           "Dashboard em Python (Streamlit + Plotly)"], tam=14, cor=BRANCO)
    caixa(s, 0.8, 6.85, 12, 0.4, "UNIFOR · CCT · Profª. Me. Odecília Barreira", tam=11,
          cor=PRGB(0x9D, 0xC8, 0xF7))

    # ---- Slide 2 · Problema + Pergunta central -------------------------------
    s = prs.slides.add_slide(vazio)
    cabecalho(s, 2, "O pedido atrasa — e a diretoria não sabe onde", "Problema do negócio · BPMN AS-IS")
    etapas = [("Pagamento", "conferido à mão"), ("Aviso ao lojista", "por e-mail"),
              ("Etiqueta", "feita à mão"), ("Entrega", "sem rastreio"),
              ("Cliente", "liga para o SAC")]
    for i, (a, b) in enumerate(etapas):
        x = 0.55 + i * 2.5
        retangulo(s, x, 1.65, 2.25, 1.0, BRANCO, borda=PRGB(0xE3, 0xE5, 0xE8))
        caixa(s, x + 0.1, 1.72, 2.05, 0.4, a, tam=14, cor=NAVY, negrito=True, alin=PP_ALIGN.CENTER)
        caixa(s, x + 0.1, 2.12, 2.05, 0.4, b, tam=12, cor=VERMELHO, alin=PP_ALIGN.CENTER)
        if i < 4:
            caixa(s, x + 2.2, 1.9, 0.35, 0.4, "›", tam=24, cor=TXT2, alin=PP_ALIGN.CENTER)
    cartao_kpi(s, 0.55, 3.0, 3.0, f"{br((1 - k['no_prazo']) * 100)}%",
               "dos pedidos entregues após a data prometida (meta ≤ 5%)", VERMELHO)
    cartao_kpi(s, 3.75, 3.0, 3.0, f"R$ {br(k['fat_atraso'] / 1e6, 2)} mi",
               "em pedidos entregues com atraso", VERMELHO)
    cartao_kpi(s, 6.95, 3.0, 3.0, f"{br(k['nota_ok'], 2)} → {br(k['nota_atr'], 2)}",
               "nota média: no prazo → com atraso", LARANJA)
    cartao_kpi(s, 10.15, 3.0, 2.65, "Sem painel", "hoje ninguém acompanha os atrasos em tempo real",
               NAVY)
    retangulo(s, 0.55, 4.6, 12.25, 2.15, NAVY)
    caixa(s, 0.8, 4.72, 11.8, 0.4, "PERGUNTA ANALÍTICA CENTRAL", tam=12,
          cor=PRGB(0x9D, 0xC8, 0xF7), negrito=True)
    caixa(s, 0.8, 5.1, 11.8, 1.6,
          "Entre jan/2017 e ago/2018, quais estados e categorias da VitrineBR tiveram taxa de "
          "estouro do prazo de entrega acima de 15%, e qual foi o faturamento envolvido e o "
          "impacto na nota média dos clientes, para priorizar onde agir primeiro?",
          tam=19, cor=BRANCO)

    # ---- Slide 3 · Prints (3 camadas) ------------------------------------------
    s = prs.slides.add_slide(vazio)
    cabecalho(s, 3, "Painel interativo em 3 camadas", "Dashboard em Python · Streamlit + Plotly")
    im1 = Image.open(ENT / "print_camadas_1_2.png")
    im2 = Image.open(ENT / "print_camadas_2_3.png")
    h2 = 5.3
    w2 = h2 * im2.width / im2.height
    w1 = 12.25 - w2 - 0.25          # sem sobreposição entre os dois prints
    h1 = w1 * im1.height / im1.width
    s.shapes.add_picture(str(ENT / "print_camadas_1_2.png"), Inches(0.55), Inches(1.55),
                         width=Inches(w1))
    s.shapes.add_picture(str(ENT / "print_camadas_2_3.png"), Inches(12.8 - w2), Inches(1.55),
                         height=Inches(h2))
    leg = [("① Executivo (topo)", {"negrito": True, "cor": NAVY, "tam": 13, "esp": 1}),
           ("Cartões: faturamento, % no prazo, nota, receita em atraso, disponibilidade",
            {"tam": 11, "cor": TXT2}),
           ("② Tático (centro)", {"negrito": True, "cor": NAVY, "tam": 13, "esp": 1}),
           ("Linhas de tendência e barras dos gargalos do BPMN", {"tam": 11, "cor": TXT2}),
           ("③ Operacional (lateral e base)", {"negrito": True, "cor": NAVY, "tam": 13, "esp": 1}),
           ("Filtros de período, região, UF e categoria + tabela de pedidos atrasados "
            "exportável", {"tam": 11, "cor": TXT2})]
    caixa(s, 0.55, 1.75 + h1, w1, 5.6 - h1, leg)

    # ---- Slide 4 · Justificativa dos gráficos -----------------------------------
    s = prs.slides.add_slide(vazio)
    cabecalho(s, 4, "Cada pergunta, o visual certo", "Justificativa dos gráficos e KPIs")
    linhas = [
        ("Cartões de KPI", "Faturamento, % no prazo, nota, disponibilidade",
         "Número único lido em 1 s; meta e semáforo com ícone + texto (não só cor)."),
        ("Linha + meta", "% de entregas no prazo por mês (P03)",
         "Tendência no tempo; linha de 95% e pontos vermelhos marcam os meses fora do SLA."),
        ("Barras horizontais", "Atraso por UF e por categoria (P01)",
         "Ranking legível de muitas categorias; só quem passa de 15% fica em vermelho."),
        ("Colunas comparativas", "Nota no prazo × atrasado (P02)",
         "Dois grupos lado a lado com rótulo de valor e linha de meta 4,0."),
        ("Barras por etapa", "Tempo em aprovação, postagem e transporte (P04)",
         "Segue a ordem do BPMN AS-IS e mostra onde o pedido para."),
        ("Filtros + tabela", "Camada operacional",
         "SAC e Logística filtram e exportam os pedidos atrasados para agir."),
    ]
    y = 1.6
    for vis, kpi, porque in linhas:
        retangulo(s, 0.55, y, 12.25, 0.82, BRANCO, borda=PRGB(0xE3, 0xE5, 0xE8))
        caixa(s, 0.75, y + 0.2, 2.6, 0.45, vis, tam=15, cor=AZUL, negrito=True)
        caixa(s, 3.4, y + 0.2, 3.9, 0.45, kpi, tam=13, cor=NAVY, negrito=True)
        caixa(s, 7.3, y + 0.12, 5.4, 0.65, porque, tam=12, cor=TXT2)
        y += 0.9
    caixa(s, 0.55, 7.0, 10.5, 0.3, "Sem pizza, sem eixo duplo, cores de alerta reservadas "
          "para o que está fora da meta.", tam=10, cor=TXT2)

    # ---- Slide 5 · Decisões estratégicas -----------------------------------------
    s = prs.slides.add_slide(vazio)
    cabecalho(s, 5, "Do dado à decisão", "Decisões estratégicas habilitadas")
    ufs = ", ".join(k["uf15"].index)
    decisoes = [
        (f"{ufs} acima de 15% de atraso",
         f"Nordeste atrasa {br(k['ne'] * 100)}% vs {br(k['se'] * 100)}% no Sudeste",
         "Renegociar contrato e SLA com transportadoras do Nordeste; avaliar centro de "
         "distribuição regional."),
        (f"Postagem atrasada → {br(k['post_atr'] / k['post_ok'])}× mais atraso",
         f"{br(k['post_atr'] * 100)}% de atraso vs {br(k['post_ok'] * 100)}% quando o lojista "
         "posta no prazo",
         "Priorizar o Portal do Lojista com etiqueta automática; ranking e advertência a "
         "lojistas reincidentes."),
        ("Picos derrubam o SLA",
         f"nov/17: {br(k['nov17'] * 100)}% · mar/18: {br(k['mar18'] * 100)}% no prazo",
         "Plano de capacidade para Black Friday, Natal e Dia das Mães (teste de carga 3×, "
         "Atividade 02); prazo prometido dinâmico."),
        ("Atraso derruba a nota",
         f"{br(k['nota_ok'], 2)} → {br(k['nota_atr'], 2)} · {br(k['neg_atr'] * 100)}% de "
         "notas 1–2",
         "Rastreio via API com alerta proativo ao cliente antes do atraso e cupom de "
         "recuperação."),
    ]
    for i, (achado, dado, decisao) in enumerate(decisoes):
        x = 0.55 + (i % 2) * 6.2
        yy = 1.6 + (i // 2) * 2.7
        retangulo(s, x, yy, 6.0, 2.5, BRANCO, borda=PRGB(0xE3, 0xE5, 0xE8))
        caixa(s, x + 0.25, yy + 0.18, 5.5, 0.5, achado, tam=17, cor=NAVY, negrito=True)
        caixa(s, x + 0.25, yy + 0.7, 5.5, 0.5, dado, tam=12, cor=VERMELHO)
        caixa(s, x + 0.25, yy + 1.2, 5.5, 1.2, [("DECISÃO", {"tam": 10, "negrito": True,
                                                            "cor": AZUL, "esp": 2}),
                                                (decisao, {"tam": 13, "cor": TXT})])

    # ---- Slide 6 · Conclusão ------------------------------------------------------
    s = prs.slides.add_slide(vazio)
    cabecalho(s, 6, "De Eficaz para Estratégico: decidir com dados",
              "Conclusão · Cultura digital e TO-BE")
    colunas = [
        ("Cultura digital", ["Fim das decisões no 'achismo': todos olham o mesmo número",
                             "Reunião diária Logística × SAC guiada pelo painel",
                             "Metas visíveis: 95% no prazo, nota ≥ 4, SLA 99,5%"]),
        ("Automação TO-BE", ["Aprovação automática do pagamento",
                             "Portal do Lojista com etiqueta gerada pelo sistema",
                             "Rastreio via API e alerta de atraso no app"]),
        ("Maturidade de TI", ["Hoje: Eficaz (entrega, mas não mede)",
                              "Com o painel: Efetivo (resultado medido)",
                              "Meta em 3 anos: Estratégico (parceira do negócio)"]),
    ]
    for i, (tit, itens) in enumerate(colunas):
        x = 0.55 + i * 4.15
        retangulo(s, x, 1.6, 3.95, 3.6, BRANCO, borda=PRGB(0xE3, 0xE5, 0xE8))
        caixa(s, x + 0.25, 1.78, 3.5, 0.5, tit, tam=19, cor=AZUL, negrito=True)
        caixa(s, x + 0.25, 2.4, 3.5, 2.8, [("• " + t, {"tam": 14, "esp": 10}) for t in itens])
    retangulo(s, 0.55, 5.45, 12.25, 1.35, NAVY)
    caixa(s, 0.85, 5.62, 11.7, 1.1,
          "Medir é o primeiro passo para automatizar: o painel mostra onde está o atraso, "
          "a automação TO-BE remove a causa e a VitrineBR caminha para a visão 2030: ser "
          "referência em entrega no prazo e satisfação do cliente.",
          tam=17, cor=BRANCO)

    saida = ENT / "Apresentacao_VitrineBR.pptx"
    prs.save(saida)
    return saida


def main():
    k = calcular()
    recortar_print()
    print("DOCX:", gerar_docx(k))
    print("PPTX:", gerar_pptx(k))


if __name__ == "__main__":
    main()
