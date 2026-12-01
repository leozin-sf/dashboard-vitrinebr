"""Baixa a base pública da Olist (a mesma do Kaggle "Brazilian E-Commerce Public
Dataset by Olist") a partir do repositório oficial da Olist no GitHub.

Uso:  python scripts/baixar_dados.py
"""
from pathlib import Path
from urllib.request import urlretrieve

BASE_URL = "https://raw.githubusercontent.com/olist/work-at-olist-data/master/datasets/"
ARQUIVOS = [
    "olist_orders_dataset.csv",
    "olist_order_items_dataset.csv",
    "olist_order_payments_dataset.csv",
    "olist_order_reviews_dataset.csv",
    "olist_customers_dataset.csv",
    "olist_sellers_dataset.csv",
    "olist_products_dataset.csv",
    "product_category_name_translation.csv",
]

DESTINO = Path(__file__).resolve().parents[1] / "data" / "raw"


def main() -> None:
    DESTINO.mkdir(parents=True, exist_ok=True)
    for nome in ARQUIVOS:
        alvo = DESTINO / nome
        if alvo.exists():
            print(f"[ok]     {nome} (já existe)")
            continue
        print(f"[baixar] {nome} ...")
        urlretrieve(BASE_URL + nome, alvo)
    print(f"\nArquivos em: {DESTINO}")


if __name__ == "__main__":
    main()
