from conftest import HistFalso
from roteirizacao.combinacoes import Regras
from roteirizacao.modelos import Faixa, ItemCarga
from roteirizacao.montagem import dividir_pick_aereo, montar_dia

FAIXAS_CAP = [Faixa("3/4", 4300, 6400), Faixa("TOCO", 7100, 9500), Faixa("TRUCK", 10000, 14300),
              Faixa("BITRUCK", 14600, 17300), Faixa("CARRETA", 22500, 27600)]
FAIXAS = {"CAPITAL": FAIXAS_CAP, "INTERIOR": FAIXAS_CAP}


def it(filial, peso, hoje=True, aereo=0.0, encarte=0.0, urgente=0.0, regiao="CAPITAL", corredor=""):
    return ItemCarga(filial=filial, nome=f"{filial} - LOJA", regiao=regiao, corredor=corredor, peso=peso,
                     peso_hoje=peso if hoje else 0.0, peso_urgente=urgente, peso_aereo=aereo,
                     peso_encarte=encarte, qtd_itens=10, quantidade=100.0)


def regras(freq=None, bloqueios=(), base=None, carreta=None):
    return Regras(HistFalso(freq, carreta), {frozenset(b) for b in bloqueios}, base or {}, FAIXAS)


def resumo(res):
    return [(c.veiculo, [i.filial for i in c.itens]) for c in res.carros]


def test_ancora_completa_com_parceira_historica():
    res = montar_dia([it("11", 8000), it("502", 3000)], regras({("11", "502"): 49}))
    assert resumo(res) == [("TRUCK", ["11", "502"])]
    assert res.pendencias == [] and res.nao_alocados == []


def test_prefere_parceira_mais_frequente():
    r = regras({("30", "408"): 42, ("30", "23"): 2})
    res = montar_dia([it("30", 7000), it("408", 2500), it("23", 2500)], r)
    assert resumo(res)[0] == ("TOCO", ["30", "408"])
    assert all("23" not in f for _, f in resumo(res))


def test_nunca_junta_34_e_30():
    r = regras({("34", "30"): 5}, bloqueios=[("34", "30")])
    res = montar_dia([it("34", 8000), it("30", 3000)], r)
    for carro in res.carros:
        assert not {"34", "30"} <= {i.filial for i in carro.itens}
    for p in res.pendencias:
        assert not {"34", "30"} <= {i.filial for i in p.itens}


def test_divide_aereo_quando_loja_nao_cabe_inteira():
    res = montar_dia([it("255", 30000, aereo=13200)], regras())
    por_veiculo = {c.veiculo: c for c in res.carros}
    assert set(por_veiculo) == {"TRUCK", "BITRUCK"}
    truck, bitruck = por_veiculo["TRUCK"], por_veiculo["BITRUCK"]
    assert [(i.filial, i.parte) for i in truck.itens] == [("255", "AEREO")]
    assert truck.peso == 13200 and truck.separacao == "RETIRADA"
    assert [(i.filial, i.parte) for i in bitruck.itens] == [("255", "PICK")]
    assert bitruck.peso == 16800 and bitruck.separacao == "SEPARAÇÃO"
    assert "AEREO DA 255" in truck.observacao and "PICK DA 255" in bitruck.observacao
    assert res.pendencias == [] and res.nao_alocados == []


def test_loja_no_buraco_tenta_parceira_antes_de_dividir():
    # 19000 cai entre BITRUCK (17300) e CARRETA (22500): com a parceira fecha CARRETA, sem dividir
    r = regras({("60", "61"): 5}, carreta={("60", "61"): 1})
    res = montar_dia([it("60", 19000, aereo=11000), it("61", 4000)], r)
    assert resumo(res) == [("CARRETA", ["60", "61"])]
    assert all(i.parte == "AMBOS" for i in res.carros[0].itens)
    assert res.pendencias == [] and res.nao_alocados == []


def test_loja_no_buraco_sem_parceira_divide_na_segunda_chance():
    res = montar_dia([it("60", 19000, aereo=11000)], regras())
    por_veiculo = {c.veiculo: c for c in res.carros}
    assert set(por_veiculo) == {"TRUCK", "TOCO"}
    assert [(i.parte, i.peso) for i in por_veiculo["TRUCK"].itens] == [("AEREO", 11000)]
    assert [(i.parte, i.peso) for i in por_veiculo["TOCO"].itens] == [("PICK", 8000)]
    assert res.pendencias == [] and res.nao_alocados == []


def test_aereo_sai_em_carro_proprio():
    # O AÉREO não pode virar âncora com parceiras nem ser absorvido por outra âncora.
    res = montar_dia([it("255", 30000, aereo=13200), it("11", 3000)], regras({("255", "11"): 5}))
    aereos = [c for c in res.carros if any(i.parte == "AEREO" for i in c.itens)]
    assert len(aereos) == 1
    assert aereos[0].veiculo == "TRUCK" and aereos[0].separacao == "RETIRADA"
    assert [(i.filial, i.parte) for i in aereos[0].itens] == [("255", "AEREO")]
    assert ("BITRUCK", ["255"]) in resumo(res)                # PICK 16800 sozinho
    assert [[i.filial for i in p.itens] for p in res.pendencias] == [["11"]]


def test_segunda_chance_pick_vira_ancora():
    # 60 (19000) cai no buraco; com a 70 (2000) dá 21000, que também não fecha -> divide.
    # O AÉREO 11000 sai sozinho (TRUCK) e o PICK 8000 é âncora: com a 70 fecha TRUCK (10000).
    r = regras({("70", "60"): 3})
    res = montar_dia([it("60", 19000, aereo=11000), it("70", 2000)], r)
    assert ("TRUCK", ["60"]) in resumo(res)                   # AÉREO 11000
    pick = next(c for c in res.carros if c.itens[0].parte == "PICK")
    assert [i.filial for i in pick.itens] == ["60", "70"] and pick.veiculo == "TRUCK"
    assert res.pendencias == []


def test_pendencia_vira_carro_quando_grupo_fecha():
    # 100 (3000) só fecha com 300 (SOBRA 1500), que é a 9ª parceira por frequência na rodada de
    # âncoras. Depois que 201..208 saem em outros carros, a 300 entra no top 8 e o carro fecha.
    cs = [f"20{k}" for k in range(1, 9)]
    ss = ["501", "502", "503"]
    freq = {("100", c): 10 for c in cs}
    freq.update({(a, b): 10 for k, a in enumerate(cs) for b in cs[k + 1:]})
    freq.update({(c, s): 20 for c in cs for s in ss})
    freq[("100", "300")] = 2
    itens = [it("100", 3000), it("300", 1500, hoje=False)] + [it(c, 100) for c in cs] + \
            [it(s, 4100, hoje=False) for s in ss]
    res = montar_dia(itens, regras(freq))
    assert ("3/4", ["100", "300"]) in resumo(res)
    assert res.pendencias == [] and res.nao_alocados == []


def test_nao_divide_se_aereo_nao_fecha_carro():
    res = montar_dia([it("7", 40000, aereo=1000)], regras())
    assert res.carros == []
    assert len(res.pendencias) == 1
    p = res.pendencias[0]
    assert "Excede" in p.motivo
    assert p.motivo == "Excede o teto do CARRETA em 12400 kg - dividir manualmente"
    assert [i.parte for i in p.itens] == ["AMBOS"]


def test_nao_divide_loja_que_fecha_inteira():
    res = montar_dia([it("11", 12000, aereo=6000)], regras())
    assert resumo(res) == [("TRUCK", ["11"])]
    assert res.carros[0].separacao == "AMBOS" and res.carros[0].itens[0].parte == "AMBOS"


def test_pendencia_com_toneladas_faltando():
    # O brief usa 439 + 457, mas a 457 é "De Toco para cima" (restricoes.LOJAS_TOCO_CIMA) e não
    # pode ir em 3/4. A 458 tem os mesmos pesos e a mesma regra da 439 ("Não entra Bitruck").
    res = montar_dia([it("439", 1342), it("458", 242)], regras({("439", "458"): 3}))
    assert res.carros == []
    assert len(res.pendencias) == 1
    p = res.pendencias[0]
    assert sorted(i.filial for i in p.itens) == ["439", "458"]
    assert p.veiculo_alvo == "3/4"
    assert p.faltam_kg == 4300 - 1584
    assert p.motivo == "Precisamos de 2.7 tons para bater peso de 3/4"


def test_pendencia_respeita_restricao_da_loja():
    # 457 é "De Toco para cima": o alvo do grupo 439 + 457 é TOCO, não 3/4.
    res = montar_dia([it("439", 1342), it("457", 242)], regras({("439", "457"): 3}))
    p = res.pendencias[0]
    assert p.veiculo_alvo == "TOCO"
    assert p.faltam_kg == 7100 - 1584
    assert p.motivo == "Precisamos de 5.5 tons para bater peso de TOCO"


def test_sobra_complementa_ancora():
    res = montar_dia([it("16", 3400), it("19", 1800, hoje=False)], regras({("16", "19"): 4}))
    assert resumo(res) == [("3/4", ["16", "19"])]
    assert res.nao_alocados == []


def test_carro_so_de_sobra_exige_12t():
    res = montar_dia([it("93", 5000, hoje=False), it("17", 3000, hoje=False)], regras({("93", "17"): 6}))
    assert res.carros == [] and res.pendencias == []
    assert [i.filial for i in res.nao_alocados] == ["93", "17"]

    res = montar_dia([it("255", 13000, hoje=False)], regras())
    assert resumo(res) == [("TRUCK", ["255"])]


def test_urgente_sem_hoje_nao_vira_pendencia():
    res = montar_dia([it("20", 3000, hoje=False, urgente=3000)], regras())
    assert res.carros == [] and res.pendencias == []
    assert [i.filial for i in res.nao_alocados] == ["20"]


def test_historico_vazio():
    res = montar_dia([it("1", 12000), it("2", 3000), it("3", 2000)], regras())
    assert resumo(res) == [("TRUCK", ["1"])]
    assert [[i.filial for i in p.itens] for p in res.pendencias] == [["2"], ["3"]]
    p2 = res.pendencias[0]
    assert p2.veiculo_alvo == "3/4" and p2.faltam_kg == 1300
    assert p2.motivo == "Precisamos de 1.3 tons para bater peso de 3/4 (loja sem histórico de combinação)"


def test_maximo_quatro_entregas_e_restricoes():
    lojas = ["411", "1", "2", "3", "4", "5"]
    freq = {(a, b): 5 for k, a in enumerate(lojas) for b in lojas[k + 1:]}
    itens = [it(l, 2000) for l in lojas]
    res = montar_dia(itens, regras(freq))
    assert res.carros
    assert all(len(c.itens) <= 4 for c in res.carros)
    for c in res.carros:
        if "411" in {i.filial for i in c.itens}:
            assert c.veiculo == "3/4"
            assert "Loja 411: Somente 3/4" in c.observacao
    usados = [i.filial for c in res.carros for i in c.itens] + \
             [i.filial for p in res.pendencias for i in p.itens] + [i.filial for i in res.nao_alocados]
    assert sorted(usados) == sorted(lojas)


def test_loja_somente_3_4_fecha_3_4():
    res = montar_dia([it("411", 3000), it("1", 2000)], regras({("411", "1"): 5}))
    assert resumo(res) == [("3/4", ["411", "1"])]
    assert res.carros[0].observacao == "Loja 411: Somente 3/4"


def test_observacao_encarte_e_partes():
    res = montar_dia([it("255", 30000, aereo=13200, encarte=1000)], regras())
    truck = next(c for c in res.carros if c.veiculo == "TRUCK")
    assert truck.observacao == "AEREO DA 255 | Encarte: 440 kg"


def test_dividir_pick_aereo_proporcional():
    base = ItemCarga(filial="29", nome="29 - LOJA", regiao="CAPITAL", corredor="R1", peso=20000,
                     peso_hoje=20000, peso_urgente=4000, peso_aereo=5000, peso_encarte=2000,
                     qtd_itens=40, quantidade=1000.0)
    aereo, pick = dividir_pick_aereo(base)
    assert (aereo.parte, pick.parte) == ("AEREO", "PICK")
    assert (aereo.peso, pick.peso) == (5000, 15000)
    assert (aereo.peso_hoje, pick.peso_hoje) == (5000, 15000)
    assert (aereo.qtd_itens, pick.qtd_itens) == (10, 30)
    assert (aereo.quantidade, pick.quantidade) == (250.0, 750.0)
    assert (aereo.peso_encarte, pick.peso_encarte) == (500, 1500)
    assert (aereo.peso_aereo, pick.peso_aereo) == (5000, 0)
    assert aereo.filial == pick.filial == "29" and base.parte == "AMBOS"


def test_regioes_capital_antes_do_interior():
    itens = [it("39", 12000, regiao="INTERIOR"), it("11", 12000)]
    res = montar_dia(itens, regras())
    assert [(c.regiao, c.itens[0].filial) for c in res.carros] == [("CAPITAL", "11"), ("INTERIOR", "39")]


def test_resultado_deterministico():
    lojas = ["1", "2", "3", "4", "5", "6", "7"]
    freq = {(a, b): (k + j) % 4 + 1 for k, a in enumerate(lojas) for j, b in enumerate(lojas) if j > k}
    pesos = [5200, 4100, 3300, 3300, 2600, 1800, 900]
    itens = [it(l, p) for l, p in zip(lojas, pesos)]
    a = montar_dia(list(itens), regras(freq))
    b = montar_dia(list(reversed(itens)), regras(freq))
    assert resumo(a) == resumo(b)
    assert [[i.filial for i in p.itens] for p in a.pendencias] == \
           [[i.filial for i in p.itens] for p in b.pendencias]


def test_complemento_urgente_preferido_sobre_no_prazo():
    # 12 (NO PRAZO) e 13 (URGENTE) fecham o TRUCK com a 11 e têm a mesma frequência;
    # sem o desempate por URGENTE, a assinatura escolheria a 12.
    prazo = it("12", 3000, hoje=False)
    urgente = it("13", 3000, hoje=False, urgente=3000)
    res = montar_dia([it("11", 8000), prazo, urgente], regras({("11", "12"): 5, ("11", "13"): 5}))
    assert resumo(res)[0] == ("TRUCK", ["11", "13"])
    assert [i.filial for i in res.nao_alocados] == ["12"]
