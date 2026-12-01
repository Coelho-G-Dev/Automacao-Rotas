"""Benchmark leave-one-out: para cada um dos N dias mais recentes do histórico, treina com
os demais, monta as rotas e compara com o que o operador fez. Somente leitura."""
import argparse
import os
import re
import sys
import warnings

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, RAIZ)

warnings.filterwarnings("ignore", message=".*Unknown extension.*")

import pandas as pd  # noqa: E402

from roteirizacao import config  # noqa: E402
from roteirizacao.benchmark import assinatura_dia, comparar, demanda_do_dia, dias_de_treino  # noqa: E402
from roteirizacao.combinacoes import Regras, carregar_bloqueios  # noqa: E402
from roteirizacao.historico import Historico, calcular_faixas, carregar_historico, normalizar_loja  # noqa: E402
from roteirizacao.montagem import montar_dia  # noqa: E402

_RE_DATA = re.compile(r"(\d{1,2})[-_ ]+(\d{1,2})")


def data_do_arquivo(nome: str):
    """(mês, dia) extraído do nome 'Rotas dia DD-MM ...', ou None."""
    m = _RE_DATA.search(nome)
    if not m:
        return None
    dia, mes = int(m.group(1)), int(m.group(2))
    return (mes, dia) if 1 <= mes <= 12 and 1 <= dia <= 31 else None


def ler_cadastro(caminho: str) -> dict:
    """Cadastro em modo somente leitura (nunca grava)."""
    if not os.path.exists(caminho):
        return {}
    df = pd.read_excel(caminho)
    df.columns = df.columns.astype(str).str.strip()
    base = {}
    for _, r in df.iterrows():
        loja = normalizar_loja(r.get("Filial", ""))
        if loja:
            base[loja] = {c: ("" if pd.isna(v) else str(v).strip()) for c, v in r.items()}
            base[loja]["Filial"] = loja
    return base


def bloqueios_somente_leitura(caminho: str) -> set:
    if os.path.exists(caminho):
        return carregar_bloqueios(caminho)
    return {frozenset((a, b)) for a, b, *_ in config.BLOQUEIOS_INICIAIS}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--ultimos", type=int, default=20, help="quantidade de dias mais recentes (padrão 20)")
    ap.add_argument("--pasta", default="Rotas", help="pasta do histórico (padrão Rotas)")
    args = ap.parse_args(argv)

    pasta = args.pasta if os.path.isabs(args.pasta) else os.path.join(RAIZ, args.pasta)
    todos = carregar_historico(pasta, os.path.join(RAIZ, "historico_cache.json")).dias
    # Ordena por (mês, dia): não distingue anos, então uma virada de ano ordenaria janeiro antes de dezembro.
    datados = sorted((d for d in todos if data_do_arquivo(d.arquivo)), key=lambda d: data_do_arquivo(d.arquivo))
    unicos: dict = {}
    for d in datados:  # em ordem cronológica: o mais recente com a mesma assinatura vence
        sig = assinatura_dia(d)
        if sig in unicos:
            print(f"[AVISO] Dias com conteúdo idêntico: {unicos[sig].arquivo.strip()} = {d.arquivo.strip()}")
            del unicos[sig]
        unicos[sig] = d
    datados = sorted(unicos.values(), key=lambda d: data_do_arquivo(d.arquivo))
    alvos = datados[-args.ultimos:] if args.ultimos > 0 else []
    if not alvos:
        print("Nenhum dia com data reconhecível no histórico.")
        return 1

    base = ler_cadastro(os.path.join(RAIZ, "Cadastro_Lojas_Enderecos.xlsx"))
    bloqueios = bloqueios_somente_leitura(os.path.join(RAIZ, "Bloqueios_Combinacao.xlsx"))

    print(f"{'arquivo':<28}{'%hoje':>7}{'real':>6}{'auto':>6}{'%iguais':>9}{'%<=1dif':>9}{'proib':>6}")
    linhas = []
    for dia in alvos:
        treino = Historico(dias_de_treino(todos, dia))
        regras = Regras(treino, bloqueios, base, calcular_faixas(treino))
        res = montar_dia(demanda_do_dia(dia, base), regras)
        r = comparar(dia, res, treino, bloqueios, base_enderecos=base)
        linhas.append(r)
        print(f"{dia.arquivo.strip():<28}{r['pct_peso_hoje']:>7.1f}{r['carros_real']:>6}{r['carros_auto']:>6}"
              f"{r['pct_carros_iguais']:>9.1f}{r['pct_ate_1_diferenca']:>9.1f}{r['pares_proibidos']:>6}")

    n = len(linhas)
    def media(k): return sum(l[k] for l in linhas) / n
    print(f"{'MEDIA':<28}{media('pct_peso_hoje'):>7.1f}{media('carros_real'):>6.1f}{media('carros_auto'):>6.1f}"
          f"{media('pct_carros_iguais'):>9.1f}{media('pct_ate_1_diferenca'):>9.1f}"
          f"{sum(l['pares_proibidos'] for l in linhas):>6}")
    return 1 if any(l["pares_proibidos"] > 0 for l in linhas) else 0


if __name__ == "__main__":
    sys.exit(main())
