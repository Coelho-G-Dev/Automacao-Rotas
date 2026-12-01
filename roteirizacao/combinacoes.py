import os
from itertools import combinations

import openpyxl

from roteirizacao import config
from roteirizacao.config import MAX_PARADAS, MIN_FREQ_PAR, VEICULOS
from roteirizacao.historico import normalizar_loja
from roteirizacao.modelos import Faixa, ItemCarga
from roteirizacao.restricoes import obter_restricoes_loja

_CABECALHO = ("Loja A", "Loja B", "Motivo")


def carregar_bloqueios(caminho: str) -> set[frozenset[str]]:
    """Lê os pares bloqueados de `caminho` (colunas Loja A, Loja B, Motivo). Se o arquivo não
    existir, cria-o com BLOQUEIOS_INICIAIS e devolve esses pares. Linhas com código inválido
    são ignoradas."""
    if not os.path.exists(caminho):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Bloqueios"
        ws.append(list(_CABECALHO))
        for linha in config.BLOQUEIOS_INICIAIS:
            ws.append(list(linha))
        wb.save(caminho)
        return {frozenset((a, b)) for a, b, *_ in config.BLOQUEIOS_INICIAIS}

    wb = openpyxl.load_workbook(caminho, data_only=True, read_only=True)
    try:
        linhas = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
    finally:
        wb.close()
    cab = [str(c).strip().upper() if c is not None else "" for c in linhas[0]] if linhas else []
    if "LOJA A" not in cab or "LOJA B" not in cab:
        print(f"[AVISO] {os.path.basename(caminho)} sem as colunas Loja A / Loja B / Motivo na 1ª linha"
              " — nenhum bloqueio aplicado")
        return set()
    ia, ib = cab.index("LOJA A"), cab.index("LOJA B")
    bloqueios = set()
    for linha in linhas[1:]:
        a = normalizar_loja(linha[ia]) if ia < len(linha) else None
        b = normalizar_loja(linha[ib]) if ib < len(linha) else None
        if a and b and a != b:
            bloqueios.add(frozenset((a, b)))
    return bloqueios


class Regras:
    """Quais lojas podem viajar juntas e em quais veículos."""

    def __init__(self, hist, bloqueios: set[frozenset[str]], base_enderecos: dict,
                 faixas: dict[str, list[Faixa]]):
        self.hist = hist
        self.bloqueios = bloqueios
        self.base_enderecos = base_enderecos
        self.faixas = faixas

    def par_permitido(self, regiao: str, a: ItemCarga, b: ItemCarga) -> bool:
        if a.filial == b.filial:
            return False
        if frozenset((a.filial, b.filial)) in self.bloqueios:
            return False
        if self.hist.freq(regiao, a.filial, b.filial) >= MIN_FREQ_PAR:
            return True
        if regiao != "INTERIOR":
            return False
        nova = not self.hist.tem_historico(regiao, a.filial) or not self.hist.tem_historico(regiao, b.filial)
        return nova and a.corredor == b.corredor != ""

    def grupo_permitido(self, regiao: str, itens: list[ItemCarga]) -> bool:
        if len(itens) > MAX_PARADAS or len({i.filial for i in itens}) != len(itens):
            return False
        return all(self.par_permitido(regiao, a, b) for a, b in combinations(itens, 2))

    def veiculos_permitidos(self, regiao: str, itens: list[ItemCarga]) -> list[str]:
        filiais = sorted({i.filial for i in itens})
        permitidos = set(VEICULOS)
        for f in filiais:
            restr = obter_restricoes_loja(f, self.base_enderecos)
            permitidos &= {v.upper() for v in restr["veiculos_permitidos"]}
        if len(filiais) > MAX_PARADAS:
            permitidos.discard("CARRETA")
        elif regiao == "CAPITAL" and len(filiais) > 1:
            if not all(self.hist.freq_carreta(regiao, a, b) >= 1 for a, b in combinations(filiais, 2)):
                permitidos.discard("CARRETA")
        return [v for v in VEICULOS if v in permitidos]

    def veiculos_que_fecham(self, regiao: str, itens: list[ItemCarga]) -> list[str]:
        peso = sum(i.peso for i in itens)
        faixas = {f.veiculo: f for f in self.faixas.get(regiao, [])}
        return [v for v in self.veiculos_permitidos(regiao, itens)
                if v in faixas and faixas[v].minimo <= peso <= faixas[v].maximo]

    def freq_grupo(self, regiao: str, itens: list[ItemCarga]) -> int:
        return sum(self.hist.freq(regiao, a.filial, b.filial) for a, b in combinations(itens, 2))
