from collections import Counter

from roteirizacao.combinacoes import Regras
from roteirizacao.demanda import _corredor
from roteirizacao.historico import REGIOES
from roteirizacao.modelos import DiaHistorico, ItemCarga, ResultadoDia


def _e_hoje(dia: DiaHistorico, regiao: str, loja: str) -> bool:
    return str(dia.geracao.get(regiao, {}).get(loja, "")).upper().startswith("HOJE")


def demanda_do_dia(dia: DiaHistorico, base_enderecos: dict) -> list[ItemCarga]:
    """Reconstrói a demanda do dia a partir da aba PESO: um item por (região, loja).
    GERACAO que começa com HOJE vira peso_hoje; qualquer outra vira SOBRA (peso_hoje 0).
    O histórico não traz a quebra de aéreo/urgente/encarte, então esses campos ficam em 0."""
    itens = []
    for regiao in REGIOES:
        for loja, peso in dia.pesos.get(regiao, {}).items():
            itens.append(ItemCarga(
                filial=loja, nome=f"{loja}", regiao=regiao,
                corredor=_corredor(base_enderecos, loja),
                peso=float(peso), peso_hoje=float(peso) if _e_hoje(dia, regiao, loja) else 0.0,
                peso_urgente=0.0, peso_aereo=0.0, peso_encarte=0.0, qtd_itens=0, quantidade=0.0))
    return itens


def comparar(real: DiaHistorico, auto: ResultadoDia, hist_treino, bloqueios,
             base_enderecos: dict | None = None) -> dict:
    """Compara os carros automáticos com os reais do dia. Identidade do carro = conjunto de
    filiais (partes da mesma loja contam como a loja). `base_enderecos` (opcional) alimenta a
    regra de loja nova do Interior, para o teste de pares usar exatamente a regra de produção.
    Lojas de carros reais sem peso na aba PESO não podem ser roteirizadas: são descartadas dos
    carros reais e contadas em `lojas_sem_peso`."""
    regras = Regras(hist_treino, bloqueios, base_enderecos or {}, {})
    sem_peso = 0
    reais: dict[str, list[frozenset]] = {r: [] for r in REGIOES}
    por_tipo_real: Counter = Counter()
    for carro in real.carros:
        pesos = real.pesos.get(carro.regiao, {})
        lojas = {l for l in carro.lojas if l in pesos}
        sem_peso += len(set(carro.lojas)) - len(lojas)
        if lojas:
            reais.setdefault(carro.regiao, []).append(frozenset(lojas))
            por_tipo_real[carro.veiculo] += 1

    iguais = ate1 = proibidos = 0
    for carro in auto.carros:
        conj = frozenset(i.filial for i in carro.itens)
        cand = reais.get(carro.regiao, [])
        iguais += conj in cand
        ate1 += any(len(conj ^ r) <= 1 for r in cand)
        proibidos += not regras.grupo_permitido(carro.regiao, carro.itens)

    total_hoje = sum(p for r in REGIOES for l, p in real.pesos.get(r, {}).items() if _e_hoje(real, r, l))
    roteirado = sum(i.peso_hoje for c in auto.carros for i in c.itens)
    n = len(auto.carros)
    return {
        "pct_peso_hoje": roteirado / total_hoje * 100 if total_hoje > 0 else 0.0,
        "carros_real": sum(len(v) for v in reais.values()),
        "carros_auto": n,
        "por_tipo_real": dict(por_tipo_real),
        "por_tipo_auto": dict(Counter(c.veiculo for c in auto.carros)),
        "pct_carros_iguais": iguais / n * 100 if n else 0.0,
        "pct_ate_1_diferenca": ate1 / n * 100 if n else 0.0,
        "pares_proibidos": proibidos,
        "lojas_sem_peso": sem_peso,
    }


def assinatura_dia(dia: DiaHistorico) -> tuple:
    """Assinatura do conteúdo do dia (carros e pesos), independente do nome do arquivo."""
    carros = tuple(sorted((c.regiao, tuple(c.lojas), c.veiculo or "") for c in dia.carros))
    pesos = tuple(sorted((r, l, round(float(p), 6)) for r, d in dia.pesos.items() for l, p in d.items()))
    return carros, pesos


def dias_de_treino(todos: list[DiaHistorico], alvo: DiaHistorico) -> list[DiaHistorico]:
    """Dias de treino: tudo menos o alvo e qualquer dia de conteúdo idêntico ao dele."""
    sig = assinatura_dia(alvo)
    return [d for d in todos if d.arquivo != alvo.arquivo and assinatura_dia(d) != sig]
