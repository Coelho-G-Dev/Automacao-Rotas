import automacao
from roteirizacao.restricoes import obter_restricoes_loja


def _desc(filial, base=None):
    return obter_restricoes_loja(filial, base)["descricao"]


def test_restricoes_por_loja():
    assert obter_restricoes_loja("411")["veiculos_permitidos"] == ["3/4"]
    assert _desc("411") == "Somente 3/4"
    assert _desc("560") == "Somente Toco"
    assert _desc("451") == "De Toco para cima"
    assert _desc("27") == "Não entra Bitruck"
    assert _desc("7") == "Sem restrição"


def test_restricao_ceara_pela_base():
    base = {"506": {"UF": "CE"}}
    assert obter_restricoes_loja("506", base)["veiculos_permitidos"] == ["Carreta"]
    assert _desc("506", base) == "Somente Carreta"


def test_automacao_reexporta_restricoes():
    assert automacao.obter_restricoes_loja is obter_restricoes_loja
    assert automacao.CAPACIDADE_CARRETA == 28000
    assert "451" in automacao.LOJAS_TOCO_CIMA
