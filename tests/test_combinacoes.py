from roteirizacao.combinacoes import Regras, carregar_bloqueios
from roteirizacao.modelos import Faixa, ItemCarga


class HistFalso:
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


def item(filial, peso, regiao="CAPITAL", corredor="", parte="AMBOS"):
    return ItemCarga(filial=filial, nome=f"{filial} - LOJA", regiao=regiao, corredor=corredor, peso=peso,
                     peso_hoje=peso, peso_urgente=0, peso_aereo=0, peso_encarte=0, qtd_itens=1,
                     quantidade=1, parte=parte)


FAIXAS = {"CAPITAL": [Faixa("TOCO", 8000, 9100), Faixa("TRUCK", 10000, 14300)],
          "INTERIOR": [Faixa("TOCO", 8000, 9100)]}


def regras(hist, bloqueios=frozenset(), base=None, faixas=FAIXAS):
    return Regras(hist, set(bloqueios), base or {}, faixas)


def test_bloqueio_vence_historico():
    h = HistFalso({("34", "30"): 5}, com_historico={"34", "30"})
    r = regras(h, {frozenset({"34", "30"})})
    assert not r.par_permitido("CAPITAL", item("34", 1), item("30", 1))
    assert regras(h).par_permitido("CAPITAL", item("34", 1), item("30", 1))


def test_par_visto_uma_vez_nao_permitido():
    a, b = item("11", 1), item("12", 1)
    assert not regras(HistFalso({("11", "12"): 1})).par_permitido("CAPITAL", a, b)
    assert regras(HistFalso({("11", "12"): 2})).par_permitido("CAPITAL", a, b)


def test_grupo_exige_todos_os_pares():
    h = HistFalso({("A", "B"): 3, ("B", "C"): 3})
    r = regras(h)
    assert not r.grupo_permitido("CAPITAL", [item("A", 1), item("B", 1), item("C", 1)])
    assert r.grupo_permitido("CAPITAL", [item("A", 1), item("B", 1)])


def test_mesma_filial_nao_combina_consigo():
    r = regras(HistFalso({("11", "11"): 9}))
    assert not r.par_permitido("CAPITAL", item("11", 1, parte="PICK"), item("11", 1, parte="AEREO"))
    assert not r.grupo_permitido("CAPITAL", [item("11", 1, parte="PICK"), item("11", 1, parte="AEREO")])


def test_maximo_quatro_paradas():
    lojas = ["1", "2", "3", "4", "5"]
    freq = {(a, b): 5 for i, a in enumerate(lojas) for b in lojas[i + 1:]}
    r = regras(HistFalso(freq))
    assert r.grupo_permitido("CAPITAL", [item(l, 1) for l in lojas[:4]])
    assert not r.grupo_permitido("CAPITAL", [item(l, 1) for l in lojas])


def test_interior_loja_nova_mesmo_corredor():
    h = HistFalso(com_historico={"39"})
    r = regras(h)
    nova = item("999", 1, "INTERIOR", "Rota 3")
    assert r.par_permitido("INTERIOR", nova, item("39", 1, "INTERIOR", "Rota 3"))
    assert not r.par_permitido("INTERIOR", nova, item("39", 1, "INTERIOR", "Rota 4"))
    assert not r.par_permitido("INTERIOR", item("999", 1, "INTERIOR"), item("39", 1, "INTERIOR"))


def test_interior_duas_lojas_com_historico_sem_par_nao_combina():
    r = regras(HistFalso(com_historico={"39", "40"}))
    assert not r.par_permitido("INTERIOR", item("39", 1, "INTERIOR", "Rota 3"),
                               item("40", 1, "INTERIOR", "Rota 3"))


def test_capital_loja_nova_nao_combina():
    r = regras(HistFalso(com_historico={"11"}))
    assert not r.par_permitido("CAPITAL", item("999", 1, corredor="Rota 3"), item("11", 1, corredor="Rota 3"))


def test_carreta_capital_uma_loja():
    a, b = item("11", 1), item("502", 1)
    sem = regras(HistFalso({("11", "502"): 5}, {("11", "502"): 0}))
    com = regras(HistFalso({("11", "502"): 5}, {("11", "502"): 2}))
    assert "CARRETA" not in sem.veiculos_permitidos("CAPITAL", [a, b])
    assert "CARRETA" in com.veiculos_permitidos("CAPITAL", [a, b])
    assert "CARRETA" in sem.veiculos_permitidos("CAPITAL", [a])
    assert "CARRETA" in sem.veiculos_permitidos("INTERIOR", [item("11", 1, "INTERIOR"), item("502", 1, "INTERIOR")])


def test_carreta_capital_exige_todos_os_pares_em_carreta():
    h = HistFalso(carreta={("A", "B"): 1, ("B", "C"): 1})
    r = regras(h)
    assert "CARRETA" not in r.veiculos_permitidos("CAPITAL", [item("A", 1), item("B", 1), item("C", 1)])


def test_restricao_somente_3_4():
    assert regras(HistFalso()).veiculos_permitidos("CAPITAL", [item("411", 1)]) == ["3/4"]


def test_somente_carreta_ce():
    r = regras(HistFalso(), base={"506": {"UF": "CE"}})
    assert r.veiculos_permitidos("CAPITAL", [item("506", 1)]) == ["CARRETA"]


def test_veiculos_permitidos_interseccao_em_ordem():
    r = regras(HistFalso({("411", "7"): 3}))
    assert r.veiculos_permitidos("CAPITAL", [item("411", 1), item("7", 1)]) == ["3/4"]
    assert r.veiculos_permitidos("CAPITAL", [item("560", 1)]) == ["3/4", "TOCO"]


def test_veiculos_que_fecham_usa_faixas():
    r = regras(HistFalso())
    assert r.veiculos_que_fecham("CAPITAL", [item("7", 12_500)]) == ["TRUCK"]
    assert r.veiculos_que_fecham("CAPITAL", [item("7", 9_000), item("8", 1_500)]) == ["TRUCK"]
    assert r.veiculos_que_fecham("CAPITAL", [item("7", 500)]) == []


def test_veiculos_que_fecham_respeita_restricao_e_regiao():
    r = regras(HistFalso())
    assert r.veiculos_que_fecham("CAPITAL", [item("411", 8_500)]) == []
    assert r.veiculos_que_fecham("INTERIOR", [item("7", 12_500, "INTERIOR")]) == []


def test_freq_grupo():
    h = HistFalso({("A", "B"): 3, ("B", "C"): 2, ("A", "C"): 1})
    r = regras(h)
    assert r.freq_grupo("CAPITAL", [item("A", 1), item("B", 1), item("C", 1)]) == 6
    assert r.freq_grupo("CAPITAL", [item("A", 1)]) == 0


def test_cria_arquivo_bloqueios_com_34_30(tmp_path):
    caminho = tmp_path / "Bloqueios_Combinacao.xlsx"
    s = carregar_bloqueios(str(caminho))
    assert frozenset({"34", "30"}) in s and caminho.exists()
    assert carregar_bloqueios(str(caminho)) == s


def test_le_bloqueios_normaliza_e_pula_invalidos(tmp_path):
    import openpyxl
    caminho = tmp_path / "b.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Loja A", "Loja B", "Motivo"])
    ws.append([11.0, " 457", "x"])
    ws.append(["abc", 5, "ruim"])
    ws.append([None, 5, "vazio"])
    wb.save(caminho)
    assert carregar_bloqueios(str(caminho)) == {frozenset({"11", "457"})}
