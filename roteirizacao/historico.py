import os
import re

import openpyxl

from roteirizacao.config import CODIGO_VEICULO, VEICULOS
from roteirizacao.modelos import CarroHistorico, DiaHistorico

_RE_LOJA = re.compile(r"^\s*(\d+)")
_VEICULO_POR_CODIGO = {str(c): v for v, c in CODIGO_VEICULO.items()}


def normalizar_loja(valor) -> str | None:
    """Código da loja como texto de dígitos, ou None se o valor não for uma loja."""
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        return str(int(valor)) if valor >= 0 and valor == int(valor) else None
    m = _RE_LOJA.match(str(valor))
    return str(int(m.group(1))) if m else None


def normalizar_veiculo(valor) -> str | None:
    """Nome do veículo (um de VEICULOS) a partir de nome ou código, ou None."""
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        return _VEICULO_POR_CODIGO.get(str(int(valor)))
    texto = str(valor).strip().upper().rstrip(".").strip()
    if texto in VEICULOS:
        return texto
    return _VEICULO_POR_CODIGO.get(texto)


def _texto(celula) -> str:
    return celula.upper() if isinstance(celula, str) else ""


def _colunas_entrega(linha) -> tuple[int, int] | None:
    """(primeira, última) coluna da primeira sequência contínua de ENTREGA, se houver
    uma coluna VEIC depois dela; senão None (a linha não é cabeçalho de carros)."""
    cols = [j for j, c in enumerate(linha) if "ENTREGA" in _texto(c)]
    if not cols:
        return None
    fim = cols[0]
    for j in cols[1:]:
        if j != fim + 1:
            break
        fim = j
    if not any("VEIC" in _texto(c) for c in linha[fim + 1:]):
        return None
    return cols[0], fim


def _ler_carros(linhas: list, regiao: str) -> list[CarroHistorico]:
    """Lê os carros de todos os blocos de cabeçalho da área esquerda da aba; as tabelas
    à direita (primeira ENTREGA em coluna mais à direita) são ignoradas."""
    cabecalhos = {i: r for i, l in enumerate(linhas) if (r := _colunas_entrega(l))}
    if not cabecalhos:
        return []
    esquerda = min(ini for ini, _ in cabecalhos.values())
    carros = []
    for i, (ini, fim) in cabecalhos.items():
        if ini != esquerda:
            continue
        col_veic = next(j for j in range(fim + 1, len(linhas[i])) if "VEIC" in _texto(linhas[i][j]))
        for linha in linhas[i + 1:]:
            outro = _colunas_entrega(linha)
            if outro and outro[0] == esquerda:
                break
            lojas = tuple(l for l in (normalizar_loja(c) for c in linha[ini:fim + 1]) if l)
            if lojas:
                veiculo = normalizar_veiculo(linha[col_veic]) if col_veic < len(linha) else None
                carros.append(CarroHistorico(regiao, lojas, veiculo))
    return carros


def _ler_pesos(linhas: list) -> tuple[dict[str, float], dict[str, str]]:
    pesos: dict[str, float] = {}
    geracao: dict[str, str] = {}
    cab = next((i for i, l in enumerate(linhas)
                if any(_texto(c).strip() == "LOJA" for c in l) and any("PESO" in _texto(c) for c in l)), None)
    if cab is None:
        return pesos, geracao
    head = linhas[cab]
    c_loja = next(j for j, c in enumerate(head) if _texto(c).strip() == "LOJA")
    c_peso = next(j for j, c in enumerate(head) if "PESO" in _texto(c))
    c_ger = next((j for j, c in enumerate(head) if "GERA" in _texto(c)), None)
    for linha in linhas[cab + 1:]:
        loja = normalizar_loja(linha[c_loja]) if c_loja < len(linha) else None
        if loja is None:
            continue
        peso = linha[c_peso] if c_peso < len(linha) else None
        if isinstance(peso, (int, float)) and not isinstance(peso, bool):
            pesos[loja] = pesos.get(loja, 0.0) + float(peso)
        ger = linha[c_ger] if c_ger is not None and c_ger < len(linha) else None
        if ger and loja not in geracao:
            geracao[loja] = str(ger).strip()
    return pesos, geracao


def ler_arquivo_historico(caminho: str) -> DiaHistorico:
    """Lê um arquivo diário de rotas (abas ROTA* e PESO*). Levanta ValueError sem aba ROTA."""
    wb = openpyxl.load_workbook(caminho, data_only=True, read_only=True)
    try:
        abas_rota: dict[str, list[str]] = {"CAPITAL": [], "INTERIOR": []}
        abas_peso: dict[str, list[str]] = {"CAPITAL": [], "INTERIOR": []}
        for nome in wb.sheetnames:
            nome_up = nome.upper()
            if nome_up.startswith("ROTA"):
                abas_rota["INTERIOR" if "INT" in nome_up else "CAPITAL"].append(nome)
            elif nome_up.startswith("PESO_CAP"):
                abas_peso["CAPITAL"].append(nome)
            elif nome_up.startswith("PESO") and "INT" in nome_up:
                abas_peso["INTERIOR"].append(nome)
        if not (abas_rota["CAPITAL"] or abas_rota["INTERIOR"]):
            raise ValueError(f"nenhuma aba ROTA reconhecida em {os.path.basename(caminho)}")

        def linhas_de(nome):
            return [list(r) for r in wb[nome].iter_rows(values_only=True)]

        carros: list[CarroHistorico] = []
        pesos: dict[str, dict[str, float]] = {}
        geracao: dict[str, dict[str, str]] = {}
        for regiao in ("CAPITAL", "INTERIOR"):
            for nome in abas_rota[regiao]:
                carros += _ler_carros(linhas_de(nome), regiao)
            pesos[regiao], geracao[regiao] = {}, {}
            for nome in abas_peso[regiao]:
                p, g = _ler_pesos(linhas_de(nome))
                for loja, peso in p.items():
                    pesos[regiao][loja] = pesos[regiao].get(loja, 0.0) + peso
                for loja, ger in g.items():
                    geracao[regiao].setdefault(loja, ger)
        return DiaHistorico(os.path.basename(caminho), carros, pesos, geracao)
    finally:
        wb.close()
