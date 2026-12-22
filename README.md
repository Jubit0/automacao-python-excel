# Automação em Python — consolidação de vendas para Excel

Projeto de portfólio que automatiza uma rotina clássica de operações/administrativo: todo mês chegam arquivos de vendas exportados de sistemas diferentes e alguém precisa juntar tudo, limpar e montar o relatório. Na mão, isso consome tempo e gera erro; aqui, um script faz em segundos — e registra o que descartou.

> Dados 100% sintéticos (loja fictícia de papelaria/informática/móveis, jan–mar/2026).

## A sujeira que o script trata

Os CSVs de exemplo em [`dados_entrada/`](dados_entrada) vêm com os problemas típicos de exportação real:

- nomes com **espaços sobrando** e em **CAIXA ALTA** (`"  MOUSE SEM FIO "`)
- preço com **vírgula decimal** (`24,90`) misturado com ponto (`24.90`)
- **linhas duplicadas** exatas
- linha com **quantidade faltando**

## O que ele gera

`saida/relatorio_vendas.xlsx` (gerado ao rodar o script), com três abas:

1. **Vendas consolidadas** — 180 vendas limpas e padronizadas, com filtro, cabeçalho fixo e valores em R$
2. **Resumo mensal** — itens e receita por mês × categoria, com total geral (R$ 409.353,10 no exemplo)
3. **Descartadas** — auditoria: arquivo, linha e motivo de cada uma das 6 linhas descartadas, para nada sumir sem explicação

## Como rodar

```bash
pip install -r requirements.txt
python consolidar_vendas.py
```

Saída no terminal:

```
180 vendas consolidadas | 6 linhas descartadas | receita total R$ 409,353.10
```

Para usar com dados reais, basta trocar os CSVs de `dados_entrada/` mantendo as colunas `data;produto;categoria;quantidade;preco_unitario`.

## Estrutura

```
consolidar_vendas.py   -- leitura, limpeza, deduplicação e geração do relatório
dados_entrada/         -- CSVs mensais de exemplo (com sujeira proposital)
saida/                 -- relatório Excel gerado
requirements.txt       -- openpyxl
```

## Tecnologias

Python 3, openpyxl, CSV.

## Autor

João Victor Rolim Fernandes — Dev e Analista de Processos e Dados, ADS em curso (UNIFAP), Juazeiro do Norte/CE.
[LinkedIn](https://www.linkedin.com/in/jo%C3%A3o-victor-devfrontend/) · [GitHub](https://github.com/Jubit0)
