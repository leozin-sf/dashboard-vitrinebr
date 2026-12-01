"""Dashboard Organizacional da VitrineBR — Atividade 03 (GIS / UNIFOR).

Arquitetura visual em 3 camadas:
  * Topo   (Executivo)   -> cartões de KPI macro com meta e status
  * Centro (Tático)      -> tendências (linhas) e comparativos (barras) dos gargalos do BPMN
  * Base / lateral (Operacional) -> filtros (data, região, UF, categoria) + tabela detalhada

Executar:  streamlit run app.py
"""
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

RAIZ = Path(__file__).resolve().parent
PROC = RAIZ / "data" / "processed"

# --------------------------------------------------------------------------- #
# Metas (Atividades 01 e 02)
# --------------------------------------------------------------------------- #
META_NO_PRAZO = 0.95      # visão 2030: referência em entrega no prazo
META_NOTA = 4.0           # padronização das saídas: nota média >= 4
META_DISP = 0.995         # SLA ITIL: disponibilidade mensal >= 99,5%
META_MTTR = 2.0           # SLA ITIL: MTTR P1 <= 2 h
LIMITE_ATRASO_UF = 0.15   # Pergunta 01: estados com atraso > 15%

# --------------------------------------------------------------------------- #
# Paleta (validada: categórica + status reservado)
# --------------------------------------------------------------------------- #
AZUL, AZUL_ESCURO = "#257de0", "#0e3d7e"
LARANJA = "#f47230"
CINZA_BARRA = "#c9ced6"
TXT, TXT2, GRADE = "#191919", "#666666", "#e7e7e7"
STATUS = {"ok": ("#0aac23", "✔", "Dentro da meta"),
          "alerta": ("#fbb315", "▲", "Atenção"),
          "critico": ("#dc3c3d", "✖", "Fora da meta")}

st.set_page_config(page_title="VitrineBR · Dashboard de Entregas e SLA",
                   page_icon="📦", layout="wide")

st.markdown(f"""
<style>
  .block-container {{padding-top: 1.4rem; padding-bottom: 1rem; max-width: 1500px;}}
  .camada {{font-size: .78rem; letter-spacing: .08em; text-transform: uppercase;
            color: {TXT2}; font-weight: 600; margin: .6rem 0 .3rem;
            border-bottom: 1px solid {GRADE}; padding-bottom: .25rem;}}
  .kpi {{background: #fff; border: 1px solid {GRADE}; border-radius: 10px;
         padding: .8rem 1rem .7rem; height: 100%;}}
  .kpi .rot {{font-size: .82rem; color: {TXT2}; margin-bottom: .15rem;}}
  .kpi .val {{font-size: 1.85rem; font-weight: 700; color: {TXT};
              font-variant-numeric: tabular-nums; line-height: 1.15;}}
  .kpi .meta {{font-size: .78rem; color: {TXT2}; margin-top: .25rem;}}
  .kpi .st {{font-size: .78rem; font-weight: 600; margin-top: .2rem; color: {TXT};}}
  .kpi .dot {{display:inline-block; width:.6rem; height:.6rem; border-radius:50%;
              margin-right:.35rem; vertical-align: middle;}}
  .sim {{font-size: .68rem; background:#f1f1f1; color:{TXT2}; border-radius:4px;
         padding: 0 .3rem; margin-left:.3rem;}}
  h1 {{font-size: 1.6rem !important;}}
</style>
""", unsafe_allow_html=True)


# --------------------------------------------------------------------------- #
# Dados
# --------------------------------------------------------------------------- #
@st.cache_data
def carregar():
    pedidos = pd.read_parquet(PROC / "pedidos.parquet")
    sd = pd.read_parquet(PROC / "service_desk.parquet")
    return pedidos, sd


if not (PROC / "pedidos.parquet").exists():
    st.error("Dados não encontrados. Rode antes: `python scripts/baixar_dados.py` "
             "e `python src/preparar_dados.py`.")
    st.stop()

pedidos, sd = carregar()

# --------------------------------------------------------------------------- #
# CAMADA OPERACIONAL (lateral) — segmentadores de dados
# --------------------------------------------------------------------------- #
with st.sidebar:
    st.markdown("### 🎛️ Filtros")
    st.caption("Camada operacional · segmentadores de dados")
    dmin, dmax = pedidos["data_compra"].min().date(), pedidos["data_compra"].max().date()
    periodo = st.date_input("Período da compra", value=(dmin, dmax),
                            min_value=dmin, max_value=dmax, format="DD/MM/YYYY")
    regioes = st.multiselect("Região", sorted(pedidos["regiao"].dropna().unique()), placeholder="Todas")
    ufs_disp = sorted(pedidos.loc[pedidos["regiao"].isin(regioes) if regioes else
                                  pedidos.index, "uf_cliente"].dropna().unique())
    ufs = st.multiselect("Estado (UF) do cliente", ufs_disp, placeholder="Todos")
    cats = st.multiselect("Categoria do produto", sorted(pedidos["categoria"].unique()),
                          placeholder="Todas")
    st.divider()
    st.caption("Fonte: Brazilian E-Commerce Public Dataset by Olist (Kaggle), "
               "2017-01 a 2018-08. Indicadores de disponibilidade/MTTR são "
               "**simulados** (a base não traz dados de TI).")

if isinstance(periodo, tuple) and len(periodo) == 2:
    ini, fim = pd.Timestamp(periodo[0]), pd.Timestamp(periodo[1]) + pd.Timedelta(days=1)
else:
    ini, fim = pd.Timestamp(dmin), pd.Timestamp(dmax) + pd.Timedelta(days=1)

f = pedidos[(pedidos["data_compra"] >= ini) & (pedidos["data_compra"] < fim)]
if regioes:
    f = f[f["regiao"].isin(regioes)]
if ufs:
    f = f[f["uf_cliente"].isin(ufs)]
if cats:
    f = f[f["categoria"].isin(cats)]
ent = f[f["entregue"]]
sd_f = sd[(sd["mes"] >= ini.to_period("M").to_timestamp()) & (sd["mes"] < fim)]

if ent.empty:
    st.warning("Nenhum pedido entregue para os filtros selecionados.")
    st.stop()


# --------------------------------------------------------------------------- #
# Helpers de formatação
# --------------------------------------------------------------------------- #
def brl(v: float) -> str:
    if v >= 1e6:
        return f"R$ {v / 1e6:,.2f} mi".replace(",", "X").replace(".", ",").replace("X", ".")
    if v >= 1e3:
        return f"R$ {v / 1e3:,.1f} mil".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def pct(v: float, casas: int = 1) -> str:
    return f"{v * 100:.{casas}f}%".replace(".", ",")


def num(v: float, casas: int = 0) -> str:
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def cartao(rotulo, valor, meta_txt, status=None, simulado=False):
    st_html = ""
    if status:
        cor, icone, txt = STATUS[status]
        st_html = (f'<div class="st"><span class="dot" style="background:{cor}"></span>'
                   f'{icone} {txt}</div>')
    sim = '<span class="sim">simulado</span>' if simulado else ""
    st.markdown(f'<div class="kpi"><div class="rot">{rotulo}{sim}</div>'
                f'<div class="val">{valor}</div><div class="meta">{meta_txt}</div>'
                f'{st_html}</div>', unsafe_allow_html=True)


MESES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]


def eixo_meses(fig, meses, max_rotulos=10):
    meses = pd.Series(sorted(pd.to_datetime(meses).unique()))
    passo = max(1, -(-len(meses) // max_rotulos))
    vals = list(meses[::passo])
    fig.update_xaxes(tickvals=vals, ticktext=[f"{MESES[m.month - 1]}/{m:%y}" for m in vals])


def layout(fig, altura=330, **kw):
    fig.update_layout(
        height=altura, margin=dict(l=10, r=20, t=10, b=10),
        paper_bgcolor="#ffffff", plot_bgcolor="#ffffff",
        font=dict(family="Inter, Segoe UI, sans-serif", size=12, color=TXT2),
        hoverlabel=dict(bgcolor="#ffffff", font_color=TXT, bordercolor=GRADE),
        showlegend=False, **kw)
    fig.update_xaxes(showgrid=False, linecolor=GRADE, ticks="")
    fig.update_yaxes(gridcolor=GRADE, zeroline=False, linecolor=GRADE)
    return fig


# --------------------------------------------------------------------------- #
# Cabeçalho
# --------------------------------------------------------------------------- #
st.title("📦 VitrineBR · Painel de Entregas, Satisfação e SLA")
st.caption(f"Alta Gestão · {len(f):,} pedidos de {ini:%d/%m/%Y} a "
           f"{(fim - pd.Timedelta(days=1)):%d/%m/%Y}".replace(",", "."))

# --------------------------------------------------------------------------- #
# CAMADA 1 — TOPO (Executivo): KPIs macro
# --------------------------------------------------------------------------- #
st.markdown('<div class="camada">Camada 1 · Executivo — indicadores macro</div>',
            unsafe_allow_html=True)

faturamento = f["faturamento"].sum()
no_prazo = ent["no_prazo"].mean()
nota = f["nota"].mean()
fat_atraso = ent.loc[ent["atrasado"] == True, "faturamento"].sum()  # noqa: E712
disp = (1 - sd_f["horas_parada"].sum() / (sd_f["mes"].dt.days_in_month.sum() * 24)
        if not sd_f.empty else float("nan"))
mttr_vals = sd_f.loc[sd_f["incidentes_p1"] > 0]
mttr = ((mttr_vals["mttr_p1_h"] * mttr_vals["incidentes_p1"]).sum()
        / mttr_vals["incidentes_p1"].sum()) if not mttr_vals.empty else 0.0

c1, c2, c3, c4, c5 = st.columns(5)
with c1:
    cartao("Faturamento (GMV)", brl(faturamento),
           f"Ticket médio {brl(faturamento / max(len(f), 1))}")
with c2:
    cartao("Entregas no prazo (% SLA)", pct(no_prazo), f"Meta ≥ {pct(META_NO_PRAZO, 0)}",
           "ok" if no_prazo >= META_NO_PRAZO else
           "alerta" if no_prazo >= META_NO_PRAZO - 0.03 else "critico")
with c3:
    cartao("Nota média do cliente", num(nota, 2).replace(".", ","),
           f"Meta ≥ {num(META_NOTA, 1)} · {pct(f['avaliacao_negativa'].mean())} notas 1–2",
           "ok" if nota >= META_NOTA else "critico")
with c4:
    cartao("Receita em pedidos atrasados", brl(fat_atraso),
           f"{pct(fat_atraso / faturamento if faturamento else 0)} do faturamento",
           "ok" if (ent["atrasado"] == True).mean() <= 1 - META_NO_PRAZO else "alerta")  # noqa: E712
with c5:
    cartao("Disponibilidade", f"{pct(disp, 2)}",
           f"Meta ≥ 99,5% · MTTR {num(mttr, 1)} h",
           "ok" if disp >= META_DISP and mttr <= META_MTTR else
           "alerta" if disp >= 0.98 else "critico", simulado=True)

# --------------------------------------------------------------------------- #
# CAMADA 2 — CENTRO (Tático): tendências e comparativos dos gargalos
# --------------------------------------------------------------------------- #
st.markdown('<div class="camada">Camada 2 · Tático — tendências e gargalos do processo '
            '(BPMN AS-IS)</div>', unsafe_allow_html=True)

col_a, col_b = st.columns([1.25, 1])

# (a) Tendência mensal do % de entregas no prazo vs meta — Pergunta 03
with col_a:
    st.markdown("**Entregas no prazo por mês** · linha de meta 95%")
    m = (ent.groupby("mes").agg(no_prazo=("no_prazo", "mean"), n=("pedido_id", "count"))
         .reset_index())
    fig = go.Figure()
    fig.add_hline(y=META_NO_PRAZO, line=dict(color=TXT2, width=1, dash="dot"),
                  annotation_text="Meta 95%", annotation_position="top left",
                  annotation_font_color=TXT2)
    fig.add_scatter(x=m["mes"], y=m["no_prazo"], mode="lines+markers",
                    line=dict(color=AZUL, width=2.5),
                    marker=dict(size=8, color=AZUL, line=dict(color="#fff", width=2)),
                    customdata=m["n"],
                    hovertemplate="%{x|%m/%Y}<br>No prazo: %{y:.1%}"
                                  "<br>Pedidos entregues: %{customdata:,}<extra></extra>")
    abaixo = m[m["no_prazo"] < 0.90]
    fig.add_scatter(x=abaixo["mes"], y=abaixo["no_prazo"], mode="markers+text",
                    marker=dict(size=11, color=STATUS["critico"][0],
                                line=dict(color="#fff", width=2)),
                    text=[f"{v:.0%}" for v in abaixo["no_prazo"]], textposition="bottom center",
                    textfont=dict(color=TXT, size=11), hoverinfo="skip")
    layout(fig, hovermode="x unified")
    fig.update_yaxes(tickformat=".0%", range=[min(0.75, m["no_prazo"].min() - 0.03), 1.0])
    eixo_meses(fig, m["mes"])
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

# (b) Taxa de atraso por UF — Pergunta 01
with col_b:
    st.markdown("**Taxa de atraso por estado do cliente** · destaque > 15%")
    uf = (ent.groupby("uf_cliente").agg(atraso=("atrasado", "mean"), n=("pedido_id", "count"),
                                        fat=("faturamento", "sum"), nota=("nota", "mean"))
          .query("n >= 30").sort_values("atraso", ascending=False).head(15)
          .sort_values("atraso"))
    cores = [STATUS["critico"][0] if v > LIMITE_ATRASO_UF else CINZA_BARRA for v in uf["atraso"]]
    fig = go.Figure(go.Bar(
        x=uf["atraso"], y=uf.index, orientation="h", marker=dict(color=cores),
        text=[f"{v:.1%}".replace(".", ",") for v in uf["atraso"]], textposition="outside",
        textfont=dict(color=TXT, size=11),
        customdata=uf[["n", "fat", "nota"]],
        hovertemplate="<b>%{y}</b><br>Atraso: %{x:.1%}<br>Pedidos: %{customdata[0]:,}"
                      "<br>Faturamento: R$ %{customdata[1]:,.0f}"
                      "<br>Nota média: %{customdata[2]:.2f}<extra></extra>"))
    fig.add_vline(x=LIMITE_ATRASO_UF, line=dict(color=TXT2, width=1, dash="dot"))
    layout(fig, bargap=0.25)
    fig.update_xaxes(tickformat=".0%", range=[0, max(0.25, uf["atraso"].max() * 1.2)],
                     showgrid=True, gridcolor=GRADE)
    fig.update_yaxes(showgrid=False)
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

col_c, col_d, col_e = st.columns(3)

# (c) Nota média: pedido no prazo vs atrasado — Pergunta 02
with col_c:
    st.markdown("**Impacto do atraso na satisfação** · nota média (1–5)")
    sat = (ent.dropna(subset=["atrasado"])
           .assign(sit=lambda d: d["atrasado"].map({True: "Entregue com atraso",
                                                    False: "Entregue no prazo"}))
           .groupby("sit").agg(nota=("nota", "mean"), neg=("avaliacao_negativa", "mean"),
                               n=("pedido_id", "count"))
           .reindex(["Entregue no prazo", "Entregue com atraso"]))
    fig = go.Figure(go.Bar(
        x=sat.index, y=sat["nota"], marker=dict(color=[AZUL, LARANJA]), width=0.5,
        text=[f"{v:.2f}".replace(".", ",") for v in sat["nota"]], textposition="outside",
        textfont=dict(color=TXT, size=13),
        customdata=sat[["neg", "n"]],
        hovertemplate="<b>%{x}</b><br>Nota média: %{y:.2f}<br>Notas 1–2: %{customdata[0]:.1%}"
                      "<br>Pedidos: %{customdata[1]:,}<extra></extra>"))
    fig.add_hline(y=META_NOTA, line=dict(color=TXT2, width=1, dash="dot"),
                  annotation_text="Meta 4,0", annotation_position="top right",
                  annotation_font_color=TXT2)
    layout(fig, altura=300)
    fig.update_yaxes(range=[0, 5.3])
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

# (d) Tempo médio por etapa do processo — Pergunta 04
with col_d:
    st.markdown("**Onde o pedido para?** · tempo médio por etapa (dias)")
    etapas = pd.DataFrame({
        "etapa": ["1. Aprovação do pagamento", "2. Postagem pelo lojista",
                  "3. Transporte até o cliente"],
        "dias": [ent["horas_aprovacao"].mean() / 24, ent["dias_postagem"].mean(),
                 ent["dias_transporte"].mean()],
    }).iloc[::-1]
    fig = go.Figure(go.Bar(
        x=etapas["dias"], y=etapas["etapa"], orientation="h",
        marker=dict(color=[AZUL_ESCURO, AZUL, "#84b9f3"][::-1]),
        text=[f"{v:.1f} d".replace(".", ",") for v in etapas["dias"]], textposition="outside",
        textfont=dict(color=TXT, size=12),
        hovertemplate="<b>%{y}</b><br>%{x:.2f} dias em média<extra></extra>"))
    layout(fig, altura=300, bargap=0.35)
    fig.update_xaxes(range=[0, etapas["dias"].max() * 1.25], showgrid=True, gridcolor=GRADE)
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

# (e) Postagem fora do prazo pelo lojista -> atraso ao cliente — Pergunta 04
with col_e:
    st.markdown("**Lojista postou fora do prazo?** · % de entregas atrasadas")
    post = (ent.dropna(subset=["postagem_atrasada"])
            .assign(p=lambda d: d["postagem_atrasada"].map({True: "Postagem atrasada",
                                                             False: "Postagem no prazo"}))
            .groupby("p").agg(atraso=("atrasado", "mean"), n=("pedido_id", "count"))
            .reindex(["Postagem no prazo", "Postagem atrasada"]))
    fig = go.Figure(go.Bar(
        x=post.index, y=post["atraso"], marker=dict(color=[AZUL, LARANJA]), width=0.5,
        text=[f"{v:.1%}".replace(".", ",") for v in post["atraso"]], textposition="outside",
        textfont=dict(color=TXT, size=13), customdata=post["n"],
        hovertemplate="<b>%{x}</b><br>Entregas atrasadas: %{y:.1%}"
                      "<br>Pedidos: %{customdata:,}<extra></extra>"))
    layout(fig, altura=300)
    fig.update_yaxes(tickformat=".0%", range=[0, post["atraso"].max() * 1.25])
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

col_f, col_g = st.columns([1.25, 1])

# (f) Categorias: faturamento x atraso — Pergunta 01
with col_f:
    st.markdown("**Categorias com mais atraso** · top 10 (mín. 300 pedidos)")
    cat = (ent.groupby("categoria").agg(atraso=("atrasado", "mean"), n=("pedido_id", "count"),
                                        fat=("faturamento", "sum"), nota=("nota", "mean"))
           .query("n >= 300").sort_values("atraso", ascending=False).head(10)
           .sort_values("atraso"))
    fig = go.Figure(go.Bar(
        x=cat["atraso"], y=cat.index, orientation="h", marker=dict(color=AZUL),
        text=[f"{a:.1%} · {brl(v)}".replace(".", ",", 1) for a, v in zip(cat["atraso"], cat["fat"])],
        textposition="outside", textfont=dict(color=TXT, size=11),
        customdata=cat[["n", "fat", "nota"]],
        hovertemplate="<b>%{y}</b><br>Atraso: %{x:.1%}<br>Pedidos: %{customdata[0]:,}"
                      "<br>Faturamento: R$ %{customdata[1]:,.0f}"
                      "<br>Nota média: %{customdata[2]:.2f}<extra></extra>"))
    layout(fig, bargap=0.3)
    fig.update_xaxes(tickformat=".0%", range=[0, cat["atraso"].max() * 1.45] if len(cat) else None,
                     showgrid=True, gridcolor=GRADE)
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

# (g) Disponibilidade mensal da plataforma vs SLA (simulado) — Pergunta 03
with col_g:
    st.markdown("**Disponibilidade mensal da plataforma** · SLA ≥ 99,5% "
                '<span class="sim">simulado</span>', unsafe_allow_html=True)
    fig = go.Figure()
    fig.add_hline(y=META_DISP, line=dict(color=TXT2, width=1, dash="dot"),
                  annotation_text="SLA 99,5%", annotation_position="bottom left",
                  annotation_font_color=TXT2)
    fig.add_scatter(x=sd_f["mes"], y=sd_f["disponibilidade"], mode="lines+markers",
                    line=dict(color=AZUL, width=2.5),
                    marker=dict(size=8, color=[STATUS["critico"][0] if v < META_DISP else AZUL
                                               for v in sd_f["disponibilidade"]],
                                line=dict(color="#fff", width=2)),
                    customdata=sd_f[["incidentes_p1", "mttr_p1_h"]],
                    hovertemplate="%{x|%m/%Y}<br>Disponibilidade: %{y:.2%}"
                                  "<br>Incidentes P1: %{customdata[0]}"
                                  "<br>MTTR P1: %{customdata[1]:.1f} h<extra></extra>")
    layout(fig, hovermode="x unified")
    fig.update_yaxes(tickformat=".1%")
    eixo_meses(fig, sd_f["mes"], max_rotulos=7)
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

# --------------------------------------------------------------------------- #
# CAMADA 3 — BASE (Operacional): tabela detalhada
# --------------------------------------------------------------------------- #
st.markdown('<div class="camada">Camada 3 · Operacional — pedidos entregues com atraso '
            '(detalhe para ação do SAC e da Logística)</div>', unsafe_allow_html=True)

det = (ent[ent["atrasado"] == True]  # noqa: E712
       .sort_values("dias_atraso", ascending=False)
       [["pedido_id", "data_compra", "data_prevista", "data_entrega", "dias_atraso",
         "uf_cliente", "cidade_cliente", "uf_lojista", "categoria", "faturamento",
         "postagem_atrasada", "nota"]]
       .rename(columns={"pedido_id": "Pedido", "data_compra": "Compra",
                        "data_prevista": "Prevista", "data_entrega": "Entregue",
                        "dias_atraso": "Dias de atraso", "uf_cliente": "UF cliente",
                        "cidade_cliente": "Cidade", "uf_lojista": "UF lojista",
                        "categoria": "Categoria", "faturamento": "Valor (R$)",
                        "postagem_atrasada": "Lojista postou atrasado", "nota": "Nota"}))
total_atrasados = len(det)


def intervalo_datas(rotulo, serie, chave):
    """Seletor de intervalo de datas; devolve (início, fim exclusivo) ou None."""
    s = serie.dropna()
    if s.empty:
        return None
    lo, hi = s.min().date(), s.max().date()
    v = st.date_input(rotulo, value=(lo, hi), min_value=lo, max_value=hi,
                      format="DD/MM/YYYY", key=chave)
    if isinstance(v, tuple) and len(v) == 2:
        return pd.Timestamp(v[0]), pd.Timestamp(v[1]) + pd.Timedelta(days=1)
    return None


if not det.empty:
    with st.expander("🔎 Filtrar a tabela", expanded=False):
        a1, a2, a3 = st.columns(3)
        with a1:
            r_prev = intervalo_datas("Data prevista", det["Prevista"], "f_prev")
        with a2:
            r_ent = intervalo_datas("Data de entrega", det["Entregue"], "f_ent")
        with a3:
            cidades = st.multiselect("Cidade", sorted(det["Cidade"].dropna().unique()),
                                     placeholder="Todas", key="f_cid")

        b1, b2, b3, b4 = st.columns([1.2, 1.2, 1, 1.1])
        with b1:
            amin, amax = int(det["Dias de atraso"].min()), int(det["Dias de atraso"].max())
            r_atraso = (st.slider("Dias de atraso", amin, amax, (amin, amax), key="f_atr")
                        if amax > amin else (amin, amax))
        with b2:
            vmin = float(det["Valor (R$)"].min() // 1)
            vmax = float(-(-det["Valor (R$)"].max() // 1))
            r_valor = (st.slider("Valor (R$)", vmin, vmax, (vmin, vmax), step=1.0,
                                 format="R$ %.0f", key="f_val")
                       if vmax > vmin else (vmin, vmax))
        with b3:
            postou = st.radio("Lojista postou atrasado?", ["Todos", "Sim", "Não"],
                              horizontal=True, key="f_post")
        with b4:
            r_nota = st.slider("Nota", 1.0, 5.0, (1.0, 5.0), step=0.5, key="f_nota")
            sem_nota = st.checkbox("Incluir pedidos sem nota", value=True, key="f_semnota")

    if r_prev:
        det = det[(det["Prevista"] >= r_prev[0]) & (det["Prevista"] < r_prev[1])]
    if r_ent:
        det = det[(det["Entregue"] >= r_ent[0]) & (det["Entregue"] < r_ent[1])]
    if cidades:
        det = det[det["Cidade"].isin(cidades)]
    det = det[det["Dias de atraso"].between(*r_atraso)]
    det = det[det["Valor (R$)"].between(*r_valor)]
    if postou != "Todos":
        det = det[det["Lojista postou atrasado"] == (postou == "Sim")]
    det = det[det["Nota"].between(*r_nota) | (sem_nota & det["Nota"].isna())]

t1, t2 = st.columns([4, 1])
with t1:
    filtro_tab = ("" if len(det) == total_atrasados
                  else f" · {len(det):,} após filtros da tabela".replace(",", "."))
    st.caption(f"{total_atrasados:,} pedidos atrasados no filtro atual".replace(",", ".")
               + filtro_tab + " · ordenados pelo maior atraso")
with t2:
    st.download_button("⬇️ Exportar CSV", det.to_csv(index=False, sep=";", decimal=",")
                       .encode("utf-8-sig"), "pedidos_atrasados.csv", "text/csv",
                       use_container_width=True)

st.dataframe(
    det, use_container_width=True, hide_index=True, height=320,
    column_config={
        "Compra": st.column_config.DateColumn(format="DD/MM/YYYY"),
        "Prevista": st.column_config.DateColumn(format="DD/MM/YYYY"),
        "Entregue": st.column_config.DateColumn(format="DD/MM/YYYY"),
        "Dias de atraso": st.column_config.NumberColumn(format="%d"),
        "Valor (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
        "Nota": st.column_config.NumberColumn(format="%.1f ⭐"),
        "Lojista postou atrasado": st.column_config.CheckboxColumn(),
    })
