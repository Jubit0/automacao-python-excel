"""Testes rápidos das partes que mais quebram: preço, nome e equivalência."""
from consolidar_vendas import (
    aplicar_equivalencia,
    carregar_equivalencias,
    normalizar_nome,
    parse_preco,
)

assert parse_preco("24,90") == 24.90
assert parse_preco("24.90") == 24.90
assert parse_preco("1.234,56") == 1234.56
assert parse_preco("R$ 89,90") == 89.90
assert normalizar_nome("  MOUSE SEM FIO ") == "Mouse sem fio"
assert normalizar_nome("Teclado USB") == "Teclado USB"
assert normalizar_nome("Papel A4 (resma)") == "Papel A4 (resma)"

tabela = carregar_equivalencias()
assert aplicar_equivalencia(normalizar_nome("Mouse s/ fio"), tabela) == "Mouse sem fio"
assert aplicar_equivalencia(normalizar_nome("Monitor 24 pol"), tabela) == 'Monitor 24"'
# Parecido não é igual: sem linha na tabela, o nome fica como está.
assert aplicar_equivalencia(normalizar_nome("Mouse com fio"), tabela) == "Mouse com fio"
# Sem arquivo de equivalências, nada é unificado (e nada quebra).
assert carregar_equivalencias("equivalencias-que-nao-existe.csv") == {}
print("ok - 11 verificações")
