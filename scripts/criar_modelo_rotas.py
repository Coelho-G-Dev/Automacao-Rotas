"""Gera Modelo_Rotas.xlsx a partir de um arquivo diário real do operador.

Uso: py scripts/criar_modelo_rotas.py "Rotas/Rotas dia 19-11  .xlsx" Modelo_Rotas.xlsx
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from roteirizacao.exportar import criar_modelo  # noqa: E402


def main(argv: list[str]) -> int:
    if len(argv) != 3:
        print(__doc__)
        return 2
    criar_modelo(argv[1], argv[2])
    print(f"Modelo gerado em {argv[2]}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
