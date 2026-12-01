import openpyxl
import pytest

CABECALHO_ROTA = ["1ª ENTREGA ", "2ª ENTREGA ", "3ª ENTREGA", "4ª ENTREGA",
                  "SEPARAÇÃO", "DATA", "VEICULO "]
CABECALHO_PESO = ["LOJA", " QTDITENS", "QUANTIDADE", " PESOBRUTO", "ROTA", "CATEGORIA", "GERACAO"]
LINHA_CABECALHO_ROTA = 8
COLUNA_TABELA_DIREITA = 14   # N: a tabela vazia à direita começa aqui


def _aba_rota(wb, nome, carros):
    ws = wb.create_sheet(nome)
    for j, t in enumerate(CABECALHO_ROTA, start=2):
        ws.cell(row=LINHA_CABECALHO_ROTA, column=j, value=t)
    for j, t in enumerate(CABECALHO_ROTA[:4] + ["VEICULO "], start=COLUNA_TABELA_DIREITA):
        ws.cell(row=3, column=j, value=t)
    for j, t in enumerate(CABECALHO_ROTA[:4] + ["VEICULO "], start=COLUNA_TABELA_DIREITA):
        ws.cell(row=LINHA_CABECALHO_ROTA, column=j, value=t)
    for i, (lojas, veiculo) in enumerate(carros, start=LINHA_CABECALHO_ROTA + 1):
        for j, loja in enumerate(lojas, start=2):
            ws.cell(row=i, column=j, value=loja)
        ws.cell(row=i, column=8, value=veiculo)


def _aba_peso(wb, nome, linhas):
    ws = wb.create_sheet(nome)
    for j, t in enumerate(CABECALHO_PESO, start=2):
        ws.cell(row=5, column=j, value=t)
    for i, (loja, peso, geracao) in enumerate(linhas, start=6):
        ws.cell(row=i, column=2, value=loja)
        ws.cell(row=i, column=5, value=peso)
        ws.cell(row=i, column=8, value=geracao)


@pytest.fixture
def fabrica_dia(tmp_path):
    def criar(nome, cap, peso_cap, int_=None, peso_int=None, nome_aba_cap="ROTAS_CAP"):
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        _aba_peso(wb, "PESO_CAP", peso_cap)
        _aba_rota(wb, nome_aba_cap, cap)
        if int_ is not None or peso_int is not None:
            _aba_peso(wb, "PESO__INT", peso_int or [])
            _aba_rota(wb, "ROTA_INT", int_ or [])
        caminho = tmp_path / nome
        wb.save(caminho)
        return str(caminho)
    return criar


class HistFalso:
    """Historico falso: frequência de pares, pares em Carreta e lojas com histórico."""

    def __init__(self, freq=None, carreta=None, com_historico=()):
        self._freq = {frozenset(k): v for k, v in (freq or {}).items()}
        self._carreta = {frozenset(k): v for k, v in (carreta or {}).items()}
        self._com = set(com_historico)

    def freq(self, regiao, a, b):
        return self._freq.get(frozenset((a, b)), 0)

    def freq_carreta(self, regiao, a, b):
        return self._carreta.get(frozenset((a, b)), 0)

    def tem_historico(self, regiao, loja):
        return loja in self._com
