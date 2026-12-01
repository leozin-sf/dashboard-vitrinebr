"""ETL da VitrineBR (Pirâmide DIKW: Dados -> Informação).

Lê os CSVs brutos da Olist (data/raw), junta as tabelas e gera:
  * data/processed/pedidos.parquet   -> 1 linha por pedido (fato principal)
  * data/processed/service_desk.parquet -> indicadores mensais de TI (SIMULADOS)

Uso:  python src/preparar_dados.py
"""
from pathlib import Path

import numpy as np
import pandas as pd

RAIZ = Path(__file__).resolve().parents[1]
RAW = RAIZ / "data" / "raw"
PROC = RAIZ / "data" / "processed"

# Recorte de período com volume consistente na base Olist
INICIO, FIM = "2017-01-01", "2018-08-31"

REGIOES = {
    "Norte": ["AC", "AP", "AM", "PA", "RO", "RR", "TO"],
    "Nordeste": ["AL", "BA", "CE", "MA", "PB", "PE", "PI", "RN", "SE"],
    "Centro-Oeste": ["DF", "GO", "MT", "MS"],
    "Sudeste": ["ES", "MG", "RJ", "SP"],
    "Sul": ["PR", "RS", "SC"],
}
UF_REGIAO = {uf: reg for reg, ufs in REGIOES.items() for uf in ufs}


def _categoria_pt(nome: str) -> str:
    if pd.isna(nome):
        return "Sem categoria"
    return nome.replace("_", " ").strip().capitalize()


def montar_pedidos() -> pd.DataFrame:
    datas = [
        "order_purchase_timestamp",
        "order_approved_at",
        "order_delivered_carrier_date",
        "order_delivered_customer_date",
        "order_estimated_delivery_date",
    ]
    orders = pd.read_csv(RAW / "olist_orders_dataset.csv", parse_dates=datas)
    items = pd.read_csv(RAW / "olist_order_items_dataset.csv",
                        parse_dates=["shipping_limit_date"])
    customers = pd.read_csv(RAW / "olist_customers_dataset.csv")
    sellers = pd.read_csv(RAW / "olist_sellers_dataset.csv")
    products = pd.read_csv(RAW / "olist_products_dataset.csv")
    reviews = pd.read_csv(RAW / "olist_order_reviews_dataset.csv")
    payments = pd.read_csv(RAW / "olist_order_payments_dataset.csv")

    # --- Itens: receita e frete por pedido + item principal (maior preço) ---
    items = items.merge(products[["product_id", "product_category_name"]],
                        on="product_id", how="left")
    receita = items.groupby("order_id").agg(
        valor_produtos=("price", "sum"),
        valor_frete=("freight_value", "sum"),
        qtd_itens=("order_item_id", "count"),
        prazo_postagem=("shipping_limit_date", "max"),
    )
    principal = (items.sort_values("price", ascending=False)
                 .drop_duplicates("order_id")
                 .set_index("order_id")[["seller_id", "product_category_name"]])
    principal = principal.join(sellers.set_index("seller_id")[["seller_state", "seller_city"]],
                               on="seller_id")

    # --- Avaliação média por pedido ---
    nota = reviews.groupby("order_id")["review_score"].mean().rename("nota")

    # --- Forma de pagamento principal ---
    pag = (payments.sort_values("payment_value", ascending=False)
           .drop_duplicates("order_id").set_index("order_id")["payment_type"]
           .rename("forma_pagamento"))

    df = (orders
          .merge(customers[["customer_id", "customer_state", "customer_city"]],
                 on="customer_id", how="left")
          .join(receita, on="order_id")
          .join(principal, on="order_id")
          .join(nota, on="order_id")
          .join(pag, on="order_id"))

    df = df[(df["order_purchase_timestamp"] >= INICIO)
            & (df["order_purchase_timestamp"] <= FIM + " 23:59:59")]
    df = df[df["valor_produtos"].notna()]  # pedidos sem itens não geram receita

    out = pd.DataFrame({
        "pedido_id": df["order_id"],
        "status": df["order_status"],
        "data_compra": df["order_purchase_timestamp"],
        "data_aprovacao": df["order_approved_at"],
        "data_postagem": df["order_delivered_carrier_date"],
        "data_entrega": df["order_delivered_customer_date"],
        "data_prevista": df["order_estimated_delivery_date"],
        "prazo_postagem": df["prazo_postagem"],
        "uf_cliente": df["customer_state"],
        "cidade_cliente": df["customer_city"].str.title(),
        "uf_lojista": df["seller_state"],
        "lojista_id": df["seller_id"],
        "categoria": df["product_category_name"].map(_categoria_pt),
        "forma_pagamento": df["forma_pagamento"],
        "qtd_itens": df["qtd_itens"],
        "valor_produtos": df["valor_produtos"],
        "valor_frete": df["valor_frete"],
        "nota": df["nota"],
    })
    out["regiao"] = out["uf_cliente"].map(UF_REGIAO)
    out["faturamento"] = out["valor_produtos"] + out["valor_frete"]
    out["mes"] = out["data_compra"].dt.to_period("M").dt.to_timestamp()

    # --- Métricas do processo (etapas do BPMN AS-IS) ---
    h = np.timedelta64(1, "h")
    d = np.timedelta64(1, "D")
    out["horas_aprovacao"] = (out["data_aprovacao"] - out["data_compra"]) / h
    out["dias_postagem"] = (out["data_postagem"] - out["data_aprovacao"]) / d
    out["dias_transporte"] = (out["data_entrega"] - out["data_postagem"]) / d
    out["dias_entrega_total"] = (out["data_entrega"] - out["data_compra"]) / d

    entregue = out["status"].eq("delivered") & out["data_entrega"].notna()
    out["entregue"] = entregue
    # Atraso = entregue depois do dia prometido ao cliente
    atraso_dias = (out["data_entrega"].dt.normalize() - out["data_prevista"].dt.normalize()) / d
    out["dias_atraso"] = atraso_dias.where(entregue).clip(lower=0)
    out["atrasado"] = (atraso_dias > 0).where(entregue)
    out["no_prazo"] = (atraso_dias <= 0).where(entregue)
    # Lojista postou depois do limite de postagem combinado
    out["postagem_atrasada"] = (out["data_postagem"] > out["prazo_postagem"]).where(
        out["data_postagem"].notna())
    # Avaliação negativa (nota 1 ou 2) = proxy de reclamação do cliente
    out["avaliacao_negativa"] = (out["nota"] <= 2).where(out["nota"].notna())

    # Remove registros com datas inconsistentes (ex.: postagem antes da aprovação)
    for col in ["horas_aprovacao", "dias_postagem", "dias_transporte"]:
        out.loc[out[col] < 0, col] = np.nan

    return out.reset_index(drop=True)


def montar_service_desk(meses: pd.Series) -> pd.DataFrame:
    """Indicadores de serviço de TI por mês (I01, I02, I04 da Atividade 02).

    ATENÇÃO: a base Olist não traz dados de infraestrutura/chamados. Estes
    valores são SIMULADOS (semente fixa) apenas para demonstrar o painel de
    SLA; na implantação real viriam do monitoramento e do Service Desk.
    Picos de varejo (Black Friday/Natal/Dia das Mães) recebem mais incidentes.
    """
    rng = np.random.default_rng(42)
    linhas = []
    for mes in sorted(meses.unique()):
        mes = pd.Timestamp(mes)
        pico = mes.month in (5, 11, 12)
        n_p1 = rng.poisson(2.2 if pico else 0.9)
        mttr = float(np.round(rng.gamma(4, 0.6) + (0.8 if pico else 0), 1)) if n_p1 else 0.0
        horas_mes = mes.days_in_month * 24
        parada_h = n_p1 * mttr + rng.uniform(0, 1.2)
        chamados = int(rng.normal(420 if pico else 300, 25))
        no_prazo = rng.uniform(0.80, 0.88) if pico else rng.uniform(0.86, 0.95)
        linhas.append({
            "mes": mes,
            "incidentes_p1": n_p1,
            "mttr_p1_h": mttr,
            "horas_parada": round(parada_h, 2),
            "disponibilidade": 1 - parada_h / horas_mes,
            "chamados": chamados,
            "chamados_no_prazo": no_prazo,
        })
    return pd.DataFrame(linhas)


def main() -> None:
    PROC.mkdir(parents=True, exist_ok=True)
    pedidos = montar_pedidos()
    pedidos.to_parquet(PROC / "pedidos.parquet", index=False)
    sd = montar_service_desk(pedidos["mes"])
    sd.to_parquet(PROC / "service_desk.parquet", index=False)

    ent = pedidos[pedidos["entregue"]]
    print(f"Pedidos no período ........ {len(pedidos):,}")
    print(f"Pedidos entregues ......... {len(ent):,}")
    print(f"Faturamento (R$) .......... {pedidos['faturamento'].sum():,.2f}")
    print(f"% entregas no prazo ....... {ent['no_prazo'].mean():.1%}")
    print(f"Nota média ................ {pedidos['nota'].mean():.2f}")
    print(f"Arquivos em: {PROC}")


if __name__ == "__main__":
    main()
