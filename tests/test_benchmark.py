from conftest import HistFalso
from roteirizacao.benchmark import comparar, demanda_do_dia
from roteirizacao.modelos import Carro, CarroHistorico, DiaHistorico, ItemCarga, ResultadoDia


def _dia(carros, pesos, geracao=None):
    return DiaHistorico("x.xlsx", carros, pesos, geracao or {"CAPITAL": {}, "INTERIOR": {}})


def _item(filial, peso=1000.0, hoje=True, regiao="CAPITAL"):
    return ItemCarga(filial, filial, regiao, "", peso, peso if hoje else 0.0, 0.0, 0.0, 0.0, 0, 0.0)


def _auto(*grupos, regiao="CAPITAL"):
    return ResultadoDia([Carro(regiao, "TOCO", [_item(f) for f in g]) for g in grupos], [], [])


def test_demanda_do_dia_hoje_e_sobra():
    dia = _dia([], {"CAPITAL": {"11": 5000.0, "16": 3000.0}, "INTERIOR": {"7": 2000.0}},
               {"CAPITAL": {"11": "HOJE", "16": "SOBRA"}, "INTERIOR": {"7": "HOJE"}})
    base = {"11": {"Rota Padrão": "A"}, "7": {"Rota Padrão": "nan"}}
    itens = {i.filial: i for i in demanda_do_dia(dia, base)}
    assert itens["11"].tem_hoje and itens["11"].peso_hoje == 5000.0 and itens["11"].corredor == "A"
    assert itens["16"].peso_hoje == 0 and not itens["16"].tem_hoje and itens["16"].corredor == ""
    assert itens["7"].regiao == "INTERIOR" and itens["7"].corredor == ""
    assert all(i.peso_aereo == 0 for i in itens.values())


def test_comparar_carros_iguais_e_diferenca():
    real = _dia([CarroHistorico("CAPITAL", ("11", "502"), "TOCO"), CarroHistorico("CAPITAL", ("16", "19"), "TRUCK")],
                {"CAPITAL": {"11": 1, "502": 1, "16": 1, "19": 1}})
    auto = _auto(["11", "502"], ["16", "19", "485"])
    hist = HistFalso({("11", "502"): 5, ("16", "19"): 5, ("16", "485"): 5, ("19", "485"): 5})
    r = comparar(real, auto, hist, set())
    assert r["pct_carros_iguais"] == 50 and r["pct_ate_1_diferenca"] == 100
    assert r["carros_real"] == 2 and r["carros_auto"] == 2
    assert r["por_tipo_real"] == {"TOCO": 1, "TRUCK": 1} and r["por_tipo_auto"] == {"TOCO": 2}
    assert r["pares_proibidos"] == 0 and r["lojas_sem_peso"] == 0


def test_pares_proibidos_conta_par_fora_do_treino():
    real = _dia([CarroHistorico("CAPITAL", ("11",), "TOCO")], {"CAPITAL": {"11": 1}})
    auto = _auto(["11", "502"], ["16", "19"], ["30", "34"])
    hist = HistFalso({("11", "502"): 1, ("16", "19"): 3, ("30", "34"): 9})
    r = comparar(real, auto, hist, {frozenset(("30", "34"))})
    assert r["pares_proibidos"] == 2


def test_pct_peso_hoje_e_lojas_sem_peso():
    real = _dia([CarroHistorico("CAPITAL", ("11", "99"), "TOCO")], {"CAPITAL": {"11": 1000.0, "16": 1000.0}},
                {"CAPITAL": {"11": "HOJE", "16": "HOJE"}})
    auto = _auto(["11"])
    r = comparar(real, auto, HistFalso(), set())
    assert r["pct_peso_hoje"] == 50.0 and r["lojas_sem_peso"] == 1


def test_assinatura_dia_ignora_nome_do_arquivo():
    from roteirizacao.benchmark import assinatura_dia
    a = DiaHistorico("a.xlsx", [CarroHistorico("CAPITAL", ("11", "502"), "TOCO")], {"CAPITAL": {"11": 1.0}}, {})
    b = DiaHistorico("b.xlsx", [CarroHistorico("CAPITAL", ("11", "502"), "TOCO")], {"CAPITAL": {"11": 1.0}}, {})
    c = DiaHistorico("c.xlsx", [CarroHistorico("CAPITAL", ("11", "16"), "TOCO")], {"CAPITAL": {"11": 1.0}}, {})
    assert assinatura_dia(a) == assinatura_dia(b) != assinatura_dia(c)


def test_dias_de_treino_remove_alvo_e_gemeo():
    from roteirizacao.benchmark import dias_de_treino
    def d(nome, lojas):
        return DiaHistorico(nome, [CarroHistorico("CAPITAL", lojas, "TOCO")], {"CAPITAL": {"11": 1.0}}, {})
    alvo, gemeo, outro = d("a.xlsx", ("11", "502")), d("b.xlsx", ("11", "502")), d("c.xlsx", ("16", "19"))
    assert dias_de_treino([alvo, gemeo, outro], alvo) == [outro]
