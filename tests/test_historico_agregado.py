import numpy as np
import pytest

from roteirizacao import config, historico
from roteirizacao.config import FAIXAS_PADRAO
from roteirizacao.historico import calcular_faixas, carregar_historico
from roteirizacao.modelos import Faixa


def _dias_truck(fabrica_dia, pesos, codigo="3.", prefixo="T"):
    for i, peso in enumerate(pesos):
        fabrica_dia(f"Rotas dia {prefixo}{i:02d}.xlsx", cap=[([1], codigo)], peso_cap=[(1, peso, "HOJE")])


def test_conta_pares_por_regiao(fabrica_dia, tmp_path):
    for i in range(2):   # conteúdos diferentes: dias idênticos contariam uma vez só
        fabrica_dia(f"Rotas dia 0{i+1}-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[(11, 100 + i, "HOJE")])
    h = carregar_historico(str(tmp_path), None)
    assert h.freq("CAPITAL", "502", "11") == 2 and h.freq("INTERIOR", "11", "502") == 0
    assert h.tem_historico("CAPITAL", "11") and not h.tem_historico("CAPITAL", "99")


def test_ignora_copia_teste_e_temporario(fabrica_dia, tmp_path):
    for n in ["Rotas dia 03-10   - Copia.xlsx", "Rotas_Teste -30_04.xlsx", "~$Rotas.xlsx"]:
        fabrica_dia(n, cap=[([1, 2], "3.")], peso_cap=[])
    assert carregar_historico(str(tmp_path), None).freq("CAPITAL", "1", "2") == 0


def test_pasta_inexistente_ou_vazia(tmp_path):
    assert carregar_historico(str(tmp_path / "nao_existe"), None).dias == []
    assert carregar_historico(str(tmp_path), None).dias == []


def test_nao_recursivo(fabrica_dia, tmp_path):
    fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    sub = tmp_path / "sub"
    sub.mkdir()
    (sub / "Rotas dia 02-11.xlsx").write_bytes(b"x")
    assert len(carregar_historico(str(tmp_path), None).dias) == 1


def test_arquivo_corrompido_e_pulado(fabrica_dia, tmp_path, capsys):
    fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    (tmp_path / "Rotas dia 02-11.xlsx").write_bytes(b"nao e xlsx")
    h = carregar_historico(str(tmp_path), None)
    assert len(h.dias) == 1 and "[AVISO] Histórico ignorado: Rotas dia 02-11.xlsx" in capsys.readouterr().out


def test_arquivo_sem_carros_e_pulado(fabrica_dia, tmp_path, capsys):
    fabrica_dia("Rotas dia 01-11.xlsx", cap=[], peso_cap=[])
    h = carregar_historico(str(tmp_path), None)
    assert h.dias == [] and "nenhum carro reconhecido" in capsys.readouterr().out


def test_freq_carreta_so_conta_carro_carreta(fabrica_dia, tmp_path):
    fabrica_dia("Rotas dia 01-11.xlsx", cap=[([1, 2], "5."), ([3, 4], "3.")], peso_cap=[])
    h = carregar_historico(str(tmp_path), None)
    assert h.freq_carreta("CAPITAL", "2", "1") == 1 and h.freq_carreta("CAPITAL", "3", "4") == 0
    assert h.freq("CAPITAL", "3", "4") == 1


def test_cache_nao_rele_arquivo_inalterado(fabrica_dia, tmp_path, monkeypatch):
    fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[(11, 100, "HOJE")])
    cache = tmp_path / "cache" / "h.json"
    cache.parent.mkdir()
    carregar_historico(str(tmp_path), str(cache))

    def falha(_):
        raise AssertionError("releu arquivo")
    monkeypatch.setattr(historico, "ler_arquivo_historico", falha)
    h = carregar_historico(str(tmp_path), str(cache))
    assert h.freq("CAPITAL", "11", "502") == 1 and h.dias[0].pesos["CAPITAL"]["11"] == 100


def test_cache_rele_arquivo_modificado(fabrica_dia, tmp_path):
    cache = tmp_path / "h.json"
    fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    carregar_historico(str(tmp_path), str(cache))
    fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3."), ([7, 8], "3.")], peso_cap=[])
    h = carregar_historico(str(tmp_path), str(cache))
    assert h.freq("CAPITAL", "7", "8") == 1


def test_cache_descarta_arquivo_removido(fabrica_dia, tmp_path):
    import json
    cache = tmp_path / "h.json"
    arq = fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    carregar_historico(str(tmp_path), str(cache))
    import os
    os.remove(arq)
    assert carregar_historico(str(tmp_path), str(cache)).dias == []
    assert json.loads(cache.read_text(encoding="utf-8")) == {"versao": historico.VERSAO_CACHE, "arquivos": {}}


def test_cache_corrompido_e_reconstruido(fabrica_dia, tmp_path):
    cache = tmp_path / "h.json"
    fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    cache.write_text("{lixo", encoding="utf-8")
    assert carregar_historico(str(tmp_path), str(cache)).freq("CAPITAL", "11", "502") == 1


def test_excluir_deixa_dia_fora(fabrica_dia, tmp_path):
    for i in (1, 2):
        fabrica_dia(f"Rotas dia 0{i}-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    h = carregar_historico(str(tmp_path), None, excluir=frozenset({"Rotas dia 02-11.xlsx"}))
    assert h.freq("CAPITAL", "11", "502") == 1 and len(h.dias) == 1


def test_faixas_p5_p95_e_bitruck_no_maximo(fabrica_dia, tmp_path):
    pesos_truck = [10_000 + 250 * i for i in range(20)]
    pesos_bi = [14_000 + 300 * i for i in range(12)][:7] + [17_300]
    _dias_truck(fabrica_dia, pesos_truck, "3.", "T")
    _dias_truck(fabrica_dia, pesos_bi, "4.", "B")
    h = carregar_historico(str(tmp_path), None)
    f = {x.veiculo: x for x in calcular_faixas(h)["CAPITAL"]}
    assert f["TRUCK"].minimo == pytest.approx(np.percentile(pesos_truck, 5))
    assert f["TRUCK"].maximo == pytest.approx(np.percentile(pesos_truck, 95))
    assert f["BITRUCK"].minimo == pytest.approx(np.percentile(pesos_bi, 5))
    assert f["BITRUCK"].maximo == 17_300


def test_carros_com_loja_dividida_nao_entram_na_faixa(fabrica_dia, tmp_path):
    for i in range(10):
        fabrica_dia(f"Rotas dia {i:02d}.xlsx", cap=[([1], "3."), ([1], "3.")], peso_cap=[(1, 12_000, "HOJE")])
    h = carregar_historico(str(tmp_path), None)
    assert h.pesos_carros("CAPITAL", "TRUCK") == []


def test_carro_com_loja_sem_peso_nao_entra(fabrica_dia, tmp_path):
    fabrica_dia("Rotas dia 01.xlsx", cap=[([1, 2], "3.")], peso_cap=[(1, 5000, "HOJE")])
    assert carregar_historico(str(tmp_path), None).pesos_carros("CAPITAL", "TRUCK") == []


def test_faixas_manuais_sobrepoem(monkeypatch, fabrica_dia, tmp_path):
    monkeypatch.setattr(config, "FAIXAS_MANUAIS", {("CAPITAL", "3/4"): (5000, 6100)})
    _dias_truck(fabrica_dia, [1000 + 10 * i for i in range(10)], "1.")
    f = {x.veiculo: x for x in calcular_faixas(carregar_historico(str(tmp_path), None))["CAPITAL"]}
    assert f["3/4"] == Faixa("3/4", 5000, 6100)


def test_veiculo_com_menos_de_8_carros_usa_padrao(fabrica_dia, tmp_path):
    _dias_truck(fabrica_dia, [1000 + 10 * i for i in range(7)], "2.")
    res = calcular_faixas(carregar_historico(str(tmp_path), None))
    assert [f.veiculo for f in res["INTERIOR"]] == ["3/4", "TOCO", "TRUCK", "BITRUCK", "CARRETA"]
    assert {f.veiculo: (f.minimo, f.maximo) for f in res["CAPITAL"]} == FAIXAS_PADRAO


def test_cache_grava_versao(fabrica_dia, tmp_path):
    import json
    cache = tmp_path / "h.json"
    fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    carregar_historico(str(tmp_path), str(cache))
    dados = json.loads(cache.read_text(encoding="utf-8"))
    assert dados["versao"] == historico.VERSAO_CACHE and "Rotas dia 01-11.xlsx" in dados["arquivos"]


def test_cache_sem_versao_e_reconstruido(fabrica_dia, tmp_path):
    import json
    import os
    cache = tmp_path / "h.json"
    arq = fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    st = os.stat(arq)
    falso = {"arquivo": "Rotas dia 01-11.xlsx", "carros": [{"regiao": "CAPITAL", "lojas": ["7", "8"], "veiculo": None}],
             "pesos": {}, "geracao": {}}
    cache.write_text(json.dumps({"Rotas dia 01-11.xlsx": {"mtime": st.st_mtime, "size": st.st_size, "dia": falso}}),
                     encoding="utf-8")
    h = carregar_historico(str(tmp_path), str(cache))
    assert h.freq("CAPITAL", "11", "502") == 1 and h.freq("CAPITAL", "7", "8") == 0


def test_cache_de_outra_versao_e_reconstruido(fabrica_dia, tmp_path):
    import json
    import os
    cache = tmp_path / "h.json"
    arq = fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    st = os.stat(arq)
    falso = {"arquivo": "Rotas dia 01-11.xlsx", "carros": [{"regiao": "CAPITAL", "lojas": ["7", "8"], "veiculo": None}],
             "pesos": {}, "geracao": {}}
    cache.write_text(json.dumps({"versao": 1, "arquivos": {
        "Rotas dia 01-11.xlsx": {"mtime": st.st_mtime, "size": st.st_size, "dia": falso}}}), encoding="utf-8")
    h = carregar_historico(str(tmp_path), str(cache))
    assert h.freq("CAPITAL", "11", "502") == 1 and h.freq("CAPITAL", "7", "8") == 0


def test_cache_com_entrada_invalida_nao_quebra(fabrica_dia, tmp_path):
    import json
    cache = tmp_path / "h.json"
    fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    cache.write_text(json.dumps({"versao": historico.VERSAO_CACHE, "arquivos": {"Rotas dia 01-11.xlsx": "x"}}),
                     encoding="utf-8")
    assert carregar_historico(str(tmp_path), str(cache)).freq("CAPITAL", "11", "502") == 1


def test_cache_sem_permissao_de_escrita_avisa_e_segue(fabrica_dia, tmp_path, capsys):
    fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    cache = tmp_path / "cache_e_pasta"
    cache.mkdir()                                   # abrir uma pasta para escrita falha com OSError
    h = carregar_historico(str(tmp_path), str(cache))
    assert h.freq("CAPITAL", "11", "502") == 1
    assert "[AVISO] Não foi possível gravar o cache" in capsys.readouterr().out


def test_dias_de_conteudo_identico_contam_uma_vez(fabrica_dia, tmp_path, capsys):
    for n in ("01-11", "02-11"):
        fabrica_dia(f"Rotas dia {n}.xlsx", cap=[([11, 502], "3.")], peso_cap=[(11, 100, "HOJE")])
    fabrica_dia("Rotas dia 03-11.xlsx", cap=[([11, 502], "3."), ([7, 8], "3.")], peso_cap=[])
    h = carregar_historico(str(tmp_path), None)
    assert h.freq("CAPITAL", "11", "502") == 2
    assert sorted(d.arquivo for d in h.dias) == ["Rotas dia 02-11.xlsx", "Rotas dia 03-11.xlsx"]
    assert "[AVISO] Dias com conteúdo idêntico: Rotas dia 01-11.xlsx = Rotas dia 02-11.xlsx" in capsys.readouterr().out


def test_ignorar_data_deixa_fora_o_arquivo_do_dia(fabrica_dia, tmp_path):
    import datetime
    fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    fabrica_dia("Rotas dia 02-11 .xlsx", cap=[([11, 502], "3."), ([7, 8], "3.")], peso_cap=[])
    h = carregar_historico(str(tmp_path), None, ignorar_data=datetime.date(2026, 11, 2))
    assert [d.arquivo for d in h.dias] == ["Rotas dia 01-11.xlsx"] and h.freq("CAPITAL", "7", "8") == 0


def test_ignorar_data_vale_antes_da_deduplicacao(fabrica_dia, tmp_path, capsys):
    import datetime
    for n in ("01-11", "02-11"):
        fabrica_dia(f"Rotas dia {n}.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    h = carregar_historico(str(tmp_path), None, ignorar_data=datetime.date(2026, 11, 2))
    assert [d.arquivo for d in h.dias] == ["Rotas dia 01-11.xlsx"]
    assert "idêntico" not in capsys.readouterr().out


@pytest.mark.parametrize("nome,esperado", [
    ("Rotas dia 19-11  .xlsx", (2026, 11, 19)), ("Rotas_ 02-06.xlsx", (2026, 6, 2)),
    ("Rotas dia 01-12.xlsx", (2026, 12, 1)), ("Rotas dia 31-12.xlsx", (2026, 12, 31)), ("Rotas dia 15-01.xlsx", (2026, 1, 15)),
    ("Rotas dia 31-02.xlsx", None), ("sem data.xlsx", None)])
def test_data_do_arquivo_infere_o_ano(nome, esperado):
    import datetime
    data = historico.data_do_arquivo(nome, hoje=datetime.date(2026, 12, 1))
    assert (data and (data.year, data.month, data.day)) == esperado


def test_data_do_arquivo_mes_futuro_e_do_ano_anterior():
    import datetime
    assert historico.data_do_arquivo("Rotas dia 05-12.xlsx", hoje=datetime.date(2027, 1, 3)) == datetime.date(2026, 12, 5)
    assert historico.data_do_arquivo("Rotas dia 02-01.xlsx", hoje=datetime.date(2027, 1, 3)) == datetime.date(2027, 1, 2)
