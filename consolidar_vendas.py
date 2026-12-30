#!/usr/bin/env python3
"""
Consolida planilhas mensais de vendas (CSV) em um relatório Excel formatado.

Problema real que isto resolve: todo mês chegam arquivos exportados de
sistemas diferentes, com sujeira típica — espaços sobrando, nomes em caixa
alta, preço com vírgula decimal, linhas duplicadas e quantidade faltando.
Fazer isso na mão no Excel leva tempo e erra; o script faz em segundos e
registra o que foi descartado, para nada sumir sem explicação.

Uso:
    python consolidar_vendas.py
    (lê dados_entrada/*.csv e gera saida/relatorio_vendas.xlsx)
"""

import csv
import glob
import os
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ENTRADA = os.path.join(os.path.dirname(__file__), "dados_entrada")
SAIDA = os.path.join(os.path.dirname(__file__), "saida", "relatorio_vendas.xlsx")
EQUIVALENCIAS = os.path.join(os.path.dirname(__file__), "equivalencias.csv")

AZUL = "1F3864"
CINZA = "D9E2F3"


def parse_preco(texto):
    """Aceita '24.90', '24,90' e '1.234,56'."""
    texto = texto.strip().replace("R$", "").strip()
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    return float(texto)


def normalizar_nome(texto):
    """'  MOUSE SEM FIO ' e 'Mouse sem fio' viram a mesma coisa."""
    nome = " ".join(texto.strip().split())
    nome = nome[0].upper() + nome[1:].lower()
    return nome.replace("usb", "USB").replace("a4", "A4")


def carregar_equivalencias(caminho=EQUIVALENCIAS):
    """Lê a tabela de equivalência de nomes de produto.

    Quem decide que "Mouse s/ fio" é o mesmo produto que "Mouse sem fio"
    é uma pessoa, escrevendo a linha em equivalencias.csv. O script não
    adivinha por semelhança: "Mouse com fio" é parecido com "Mouse sem
    fio" e é outro produto. Sem o arquivo, nenhuma equivalência é
    aplicada e o resto funciona igual.
    """
    tabela = {}
    if not os.path.exists(caminho):
        return tabela
    with open(caminho, newline="", encoding="utf-8") as f:
        for linha in csv.DictReader(f, delimiter=";"):
            variante = (linha.get("nome_no_arquivo") or "").strip()
            padrao = (linha.get("nome_padrao") or "").strip()
            if variante and padrao:
                tabela[normalizar_nome(variante)] = normalizar_nome(padrao)
    return tabela


def aplicar_equivalencia(nome, tabela):
    """Troca o nome já normalizado pelo padrão da tabela, se houver."""
    return tabela.get(nome, nome)


def carregar():
    equivalencias = carregar_equivalencias()
    vendas, descartadas, vistos = [], [], set()
    unificadas = 0
    for caminho in sorted(glob.glob(os.path.join(ENTRADA, "*.csv"))):
        arquivo = os.path.basename(caminho)
        with open(caminho, newline="", encoding="utf-8") as f:
            for numero, linha in enumerate(csv.DictReader(f, delimiter=";"), start=2):
                chave = tuple((linha[c] or "").strip() for c in linha)
                if chave in vistos:
                    descartadas.append((arquivo, numero, "linha duplicada"))
                    continue
                vistos.add(chave)
                try:
                    quantidade = int(linha["quantidade"])
                    preco = parse_preco(linha["preco_unitario"])
                except (TypeError, ValueError):
                    descartadas.append((arquivo, numero, "quantidade ou preço inválido"))
                    continue
                nome_normalizado = normalizar_nome(linha["produto"])
                produto = aplicar_equivalencia(nome_normalizado, equivalencias)
                if produto != nome_normalizado:
                    unificadas += 1
                vendas.append({
                    "data": linha["data"].strip(),
                    "mes": linha["data"].strip()[:7],
                    "produto": produto,
                    "categoria": normalizar_nome(linha["categoria"]),
                    "quantidade": quantidade,
                    "preco": preco,
                    "total": round(quantidade * preco, 2),
                })
    return vendas, descartadas, unificadas


def cabecalho(ws, colunas):
    for col, titulo in enumerate(colunas, start=1):
        celula = ws.cell(row=1, column=col, value=titulo)
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", fgColor=AZUL)
        celula.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(colunas))}1"


def ajustar_larguras(ws, larguras):
    for col, largura in enumerate(larguras, start=1):
        ws.column_dimensions[get_column_letter(col)].width = largura


def gerar_relatorio(vendas, descartadas):
    wb = Workbook()

    # --- Aba 1: vendas consolidadas e limpas ---
    ws = wb.active
    ws.title = "Vendas consolidadas"
    cabecalho(ws, ["Data", "Produto", "Categoria", "Quantidade", "Preço unitário", "Total"])
    for v in sorted(vendas, key=lambda x: (x["data"], x["produto"])):
        ws.append([v["data"], v["produto"], v["categoria"], v["quantidade"], v["preco"], v["total"]])
    for linha in ws.iter_rows(min_row=2, min_col=5, max_col=6):
        for celula in linha:
            celula.number_format = 'R$ #,##0.00'
    ajustar_larguras(ws, [12, 34, 16, 12, 15, 14])

    # --- Aba 2: resumo por mês e categoria ---
    resumo = defaultdict(lambda: [0, 0.0])
    for v in vendas:
        chave = (v["mes"], v["categoria"])
        resumo[chave][0] += v["quantidade"]
        resumo[chave][1] += v["total"]
    ws2 = wb.create_sheet("Resumo mensal")
    cabecalho(ws2, ["Mês", "Categoria", "Itens vendidos", "Receita"])
    for (mes, categoria), (itens, receita) in sorted(resumo.items()):
        ws2.append([mes, categoria, itens, round(receita, 2)])
    total_geral = round(sum(v["total"] for v in vendas), 2)
    ws2.append(["TOTAL", "", sum(v["quantidade"] for v in vendas), total_geral])
    for celula in ws2[ws2.max_row]:
        celula.font = Font(bold=True)
        celula.fill = PatternFill("solid", fgColor=CINZA)
    for linha in ws2.iter_rows(min_row=2, min_col=4, max_col=4):
        linha[0].number_format = 'R$ #,##0.00'
    ajustar_larguras(ws2, [12, 18, 16, 16])

    # --- Aba 3: o que foi descartado e por quê (auditoria) ---
    ws3 = wb.create_sheet("Descartadas")
    cabecalho(ws3, ["Arquivo", "Linha", "Motivo"])
    for arquivo, numero, motivo in descartadas:
        ws3.append([arquivo, numero, motivo])
    ajustar_larguras(ws3, [26, 10, 36])

    os.makedirs(os.path.dirname(SAIDA), exist_ok=True)
    wb.save(SAIDA)
    return total_geral


if __name__ == "__main__":
    vendas, descartadas, unificadas = carregar()
    total = gerar_relatorio(vendas, descartadas)
    print(f"{len(vendas)} vendas consolidadas | {len(descartadas)} linhas descartadas "
          f"| {unificadas} nomes unificados pela tabela de equivalência "
          f"| receita total R$ {total:,.2f}")
    print(f"Relatório gerado em {SAIDA}")
