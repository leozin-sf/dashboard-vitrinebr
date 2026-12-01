# VitrineBR · Atividade 03 — Blueprint e Dashboard Organizacional (Python)

**Disciplina:** Gerência de Implantação de Sistemas — UNIFOR / CCT · Profª. Me. Odecília Barreira
**Empresa fictícia:** VitrineBR, um marketplace que conecta pequenos lojistas a clientes de todo o Brasil (a mesma das Atividades 01 e 02)
**Base pública:** Kaggle, *Brazilian E-Commerce Public Dataset by Olist*, recorte de jan/2017 a ago/2018 (98.353 pedidos)
**Ferramenta do dashboard:** Python (Streamlit + Plotly), no lugar do Power BI, com autorização da professora

## Entregáveis (`entregaveis/`)

| Arquivo | O que é |
|---|---|
| `Atividade03_Blueprint_VitrineBR.docx` | Modelo da professora preenchido: identificação, problema AS-IS, 4 perguntas analíticas, matriz de KPIs, print das 3 camadas e leitura DIKW |
| `Apresentacao_VitrineBR.pptx` | Os 6 slides do roteiro (empresa, problema, prints, justificativa, decisões e conclusão) |
| `dashboard_print_completo.png` | Print do painel com as 3 camadas |
| `print_camadas_1_2.png`, `print_camadas_2_3.png` | Recortes do print usados no slide 3 |

## Como rodar

```bash
pip install -r requirements.txt
python scripts/baixar_dados.py        # baixa os CSVs da Olist (repositório oficial da Olist no GitHub)
python src/preparar_dados.py          # ETL: gera data/processed/*.parquet
streamlit run app.py                  # abre o dashboard em http://localhost:8501
python scripts/gerar_entregaveis.py   # (re)gera o .docx e o .pptx
```

No Windows, também dá para dar dois cliques em `executar_dashboard.bat`.

> Para colocar os nomes da equipe, edite `INTEGRANTES` e `NOME_EQUIPE` no início de
> `scripts/gerar_entregaveis.py` e rode o script de novo. Se quiser um print novo, tire
> uma captura do navegador e salve como `entregaveis/dashboard_print.png` antes de gerar.

## Arquitetura visual em 3 camadas

- **Topo (Executivo):** cartões de faturamento, % de entregas no prazo (meta de 95%), nota média (meta de 4,0), receita em pedidos atrasados e disponibilidade (SLA de 99,5%). Cada cartão tem semáforo com ícone e texto.
- **Centro (Tático):** % no prazo por mês com linha de meta; ranking de atraso por UF com destaque acima de 15%; nota dos pedidos no prazo contra os atrasados; tempo por etapa do BPMN; efeito da postagem atrasada pelo lojista; categorias com mais atraso; disponibilidade mensal.
- **Base/Lateral (Operacional):** filtros de período, região, UF e categoria, mais uma tabela dos pedidos atrasados com exportação em CSV.

## Perguntas analíticas e respostas encontradas

| # | Pergunta (resumo) | Resposta da base |
|---|---|---|
| 01 | Quais UFs e categorias passam de 15% de atraso, e qual o impacto? | AL (21,5%), MA (17,5%) e SE (15,4%). O Nordeste atrasa 12,8%, contra 6,1% do Sudeste. São R$ 1,15 mi em pedidos atrasados |
| 02 | Quanto o atraso afeta a satisfação? | A nota cai de 4,29 para 2,27. As notas 1–2 sobem de 9,2% para 62,4% |
| 03 | Qual a tendência mensal frente às metas? | 8 de 20 meses ficaram abaixo de 95%. Os piores foram nov/17 (87,6%), fev/18 (85,9%) e mar/18 (81,0%) |
| 04 | Em qual etapa o pedido para? | No transporte (9,3 dias) e na postagem (2,8 dias). Quando o lojista posta fora do prazo, o atraso sobe de 5,4% para 21,1% (3,9 vezes mais) |

## Definições

- **Entrega atrasada:** data de entrega ao cliente posterior à data prevista prometida (`order_estimated_delivery_date`).
- **Postagem atrasada:** o lojista entregou à transportadora depois do `shipping_limit_date`.
- **Avaliação negativa:** nota 1 ou 2, usada como indicador aproximado de reclamação.
- **Disponibilidade e MTTR P1 são SIMULADOS** (`src/preparar_dados.py`, semente fixa). A base Olist não tem dados de infraestrutura e chamados. Eles servem para mostrar o acompanhamento do SLA da Atividade 02 (I01/I02); numa implantação real, viriam do monitoramento e do Service Desk.

## Estrutura

```
atividade03_vitrinebr/
├── app.py                      # dashboard Streamlit (3 camadas)
├── src/preparar_dados.py       # ETL (DIKW: dados → informação)
├── scripts/baixar_dados.py     # download da base Olist
├── scripts/gerar_entregaveis.py# gera .docx e .pptx com os números reais
├── data/raw/                   # CSVs originais
├── data/processed/             # parquet tratado
├── entregaveis/                # docx, pptx e prints
└── .streamlit/config.toml      # tema claro
```
