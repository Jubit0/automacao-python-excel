# Juntar planilha de vendas na mão nunca mais

Quem já trabalhou com operação conhece a cena: chega o fechamento do mês, cada arquivo vem de um sistema, um com preço `24,90`, outro com `24.90`, nome do produto em CAIXA ALTA num, com espaço sobrando no outro, linha duplicada no meio e uma quantidade faltando bem na linha que ninguém viu.

Eu já fiz esse tipo de consolidação na mão e já errei nela. Este script é a versão que eu queria ter tido: ele lê os CSVs mensais, limpa a sujeira conhecida, monta o relatório em Excel e — a parte que eu considero mais importante — **registra tudo que descartou e por quê**. Automação que some com linha sem explicar é só um erro mais rápido.

## Como ele trata cada sujeira

| Problema | Tratamento |
|---|---|
| `"  MOUSE SEM FIO "` | normaliza espaços e caixa, preservando siglas (USB, A4) |
| `24,90` e `1.234,56` | `parse_preco` aceita vírgula, ponto e separador de milhar |
| linha duplicada exata | descarta e registra na aba Descartadas |
| quantidade vazia | descarta e registra — não inventa número |

Nos dados de exemplo (loja fictícia, jan–mar/2026): **180 vendas consolidadas, 6 linhas descartadas com motivo, receita de R$ 409.353,10**.

## O relatório

`saida/relatorio_vendas.xlsx` com três abas: vendas consolidadas (com filtro e cabeçalho fixo), resumo por mês × categoria com total geral, e a aba de descartadas para auditoria.

## Rodando

```bash
pip install -r requirements.txt
python consolidar_vendas.py
python teste_consolidar.py   # 7 verificações das partes que mais quebram
```

Para usar com dados de verdade, é só trocar os arquivos de `dados_entrada/` mantendo as colunas `data;produto;categoria;quantidade;preco_unitario`.

## Limitações honestas

- Duplicidade é detectada pela linha inteira igual; se o mesmo lançamento vier com preço digitado diferente, ele passa
- Produto com nome realmente diferente entre sistemas ("Mouse s/ fio" × "Mouse sem fio") não é unificado — isso pediria uma tabela de equivalência, que é o próximo passo natural
- Não valida se a data existe (31/02 passaria); nos arquivos que eu recebia, data vinha do sistema e era confiável

---

João Victor Rolim Fernandes · Juazeiro do Norte/CE · [LinkedIn](https://www.linkedin.com/in/jo%C3%A3o-victor-devfrontend/)
