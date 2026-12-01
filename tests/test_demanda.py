import numpy as np
import pandas as pd

from roteirizacao.demanda import construir_itens

H, P, U = "01-DE HOJE", "02-NO PRAZO", "03-URGENTE"


def _df(linhas):
    base = {"FILIAL_PADRAO": "7", "CLIENTE_PADRAO": "7 - LOJA", "REGIAO_PADRAO": "CAPITAL",
            "ROTA_PADRAO": "x", "PESOBRUTO": 0.0, "DIAS_CARREGAMENTO": H}
    return pd.DataFrame([{**base, **l} for l in linhas])


def test_hoje_e_urgente_somam_no_peso_hoje():
    df = _df([{"PESOBRUTO": 1000, "DIAS_CARREGAMENTO": H},
              {"PESOBRUTO": 300, "DIAS_CARREGAMENTO": U},
              {"PESOBRUTO": 200, "DIAS_CARREGAMENTO": P}])
    it = construir_itens(df, {})[0]
    assert (it.peso, it.peso_hoje, it.peso_urgente) == (1500, 1300, 300)
    assert it.tem_hoje


def test_sem_hoje_peso_hoje_zero():
    df = _df([{"PESOBRUTO": 300, "DIAS_CARREGAMENTO": U}])
    it = construir_itens(df, {})[0]
    assert it.peso_hoje == 0 and not it.tem_hoje and it.peso_urgente == 300


def test_aereo_nulo_conta_como_pick():
    df = _df([{"PESOBRUTO": 500, "PESO_AEREO": np.nan}, {"PESOBRUTO": 600, "PESO_AEREO": 400}])
    assert construir_itens(df, {})[0].peso_aereo == 400


def test_aereo_limitado_ao_peso():
    df = _df([{"PESOBRUTO": 100, "PESO_AEREO": 400}])
    assert construir_itens(df, {})[0].peso_aereo == 100


def test_encarte_soma_linhas_com_encarte():
    df = _df([{"PESOBRUTO": 250, "Aniversario.ENCARTE": "QUINTO"},
              {"PESOBRUTO": 100, "Aniversario.ENCARTE": np.nan}])
    assert construir_itens(df, {})[0].peso_encarte == 250


def test_regiao_normalizada():
    df = pd.concat([_df([{"FILIAL_PADRAO": "1", "REGIAO_PADRAO": "CAPITAL", "PESOBRUTO": 30}]),
                    _df([{"FILIAL_PADRAO": "2", "REGIAO_PADRAO": "INTERIOR", "PESOBRUTO": 20}]),
                    _df([{"FILIAL_PADRAO": "3", "REGIAO_PADRAO": "CE", "PESOBRUTO": 10}])])
    assert {i.filial: i.regiao for i in construir_itens(df, {})} == {
        "1": "CAPITAL", "2": "INTERIOR", "3": "INTERIOR"}


def test_loja_fora_do_cadastro():
    df = _df([{"FILIAL_PADRAO": "999", "PESOBRUTO": 50}])
    it = construir_itens(df, {"1": {}})[0]
    assert it.corredor == "" and it.regiao == "CAPITAL" and it.filial == "999"
    assert it.qtd_itens == 0 and it.quantidade == 0


def test_corredor_vem_do_cadastro():
    df = _df([{"FILIAL_PADRAO": "39", "PESOBRUTO": 50}])
    base = {"39": {"Rota Padrão": "Rota 3 - BR-222"}}
    assert construir_itens(df, base)[0].corredor == "Rota 3 - BR-222"
    assert construir_itens(df, {"39": {"Rota Padrão": float("nan")}})[0].corredor == ""


def test_qtd_e_ordenacao():
    df = pd.concat([_df([{"FILIAL_PADRAO": "1", "REGIAO_PADRAO": "INTERIOR", "PESOBRUTO": 90, "QTDITENS": 3, "QUANTIDADE": 2.5}]),
                    _df([{"FILIAL_PADRAO": "2", "PESOBRUTO": 10, "QTDITENS": np.nan}]),
                    _df([{"FILIAL_PADRAO": "3", "PESOBRUTO": 20}])])
    itens = construir_itens(df, {})
    assert [i.filial for i in itens] == ["3", "2", "1"]
    assert itens[2].qtd_itens == 3 and itens[2].quantidade == 2.5 and itens[1].qtd_itens == 0


def test_pesquisa_retirada_e_aereo_reposicao_e_pick():
    df = _df([{"PESOBRUTO": 700, "PESQUISA": "RETIRADA", "PESO_AEREO": 100},
              {"PESOBRUTO": 300, "PESQUISA": "REPOSICAO", "PESO_AEREO": 0},
              {"PESOBRUTO": 50, "PESQUISA": " retirada "}])
    it = construir_itens(df, {})[0]
    assert (it.peso, it.peso_aereo) == (1050, 750)
