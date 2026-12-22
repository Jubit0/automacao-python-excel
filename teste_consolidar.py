"""Testes rápidos das partes que mais quebram: preço e nome."""
from consolidar_vendas import normalizar_nome, parse_preco

assert parse_preco("24,90") == 24.90
assert parse_preco("24.90") == 24.90
assert parse_preco("1.234,56") == 1234.56
assert parse_preco("R$ 89,90") == 89.90
assert normalizar_nome("  MOUSE SEM FIO ") == "Mouse sem fio"
assert normalizar_nome("Teclado USB") == "Teclado USB"
assert normalizar_nome("Papel A4 (resma)") == "Papel A4 (resma)"
print("ok - 7 verificações")
