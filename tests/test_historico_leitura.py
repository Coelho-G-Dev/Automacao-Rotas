import os

import openpyxl
import pytest

from conftest import COLUNA_TABELA_DIREITA, LINHA_CABECALHO_ROTA
from roteirizacao.historico import (ler_arquivo_historico, normalizar_loja,
                                    normalizar_veiculo)
from roteirizacao.modelos import CarroHistorico

REAL_19_11 = os.path.join("Rotas", "Rotas dia 19-11  .xlsx")


@pytest.mark.parametrize("bruto,esperado", [
    (11.0, "11"), (" 457", "457"), ("34(Crossdock", "34"),
    ("1413 - MAIS FRALDAS LTDA", "1413"), ("PICK", None), (None, None)])
def test_normalizar_loja(bruto, esperado):
    assert normalizar_loja(bruto) == esperado


@pytest.mark.parametrize("bruto,esperado", [
    ("3.", "TRUCK"), (3, "TRUCK"), ("3/4.", "3/4"), (1, "3/4"), ("BITRUCK", "BITRUCK"),
    ("TRUCK", "TRUCK"), ("CARRETA", "CARRETA"), (None, None), ("x", None)])
def test_normalizar_veiculo(bruto, esperado):
    assert normalizar_veiculo(bruto) == esperado


def test_le_carros_e_pesos_capital(fabrica_dia):
    arq = fabrica_dia("Rotas dia 01-11.xlsx",
        cap=[([11], "3."), ([16, 19, 485], "1.")],
        peso_cap=[("11 - LOJA", 11784.0, "HOJE"), ("16 - X", 3416.8, "HOJE"),
                  ("19 - Y", 1771.8, "HOJE"), ("485 - Z", 887.7, "SOBRA")])
    dia = ler_arquivo_historico(arq)
    assert dia.arquivo == "Rotas dia 01-11.xlsx"
    assert [(c.regiao, c.lojas, c.veiculo) for c in dia.carros] == [
        ("CAPITAL", ("11",), "TRUCK"), ("CAPITAL", ("16", "19", "485"), "3/4")]
    assert dia.pesos["CAPITAL"]["11"] == pytest.approx(11784.0)
    assert dia.geracao["CAPITAL"]["485"] == "SOBRA"


def test_soma_pesos_da_mesma_loja(fabrica_dia):
    arq = fabrica_dia("d.xlsx", cap=[], peso_cap=[("11 - A", 100.0, "HOJE"), ("11 - A", 50.0, "HOJE")])
    assert ler_arquivo_historico(arq).pesos["CAPITAL"]["11"] == pytest.approx(150.0)


def test_aceita_aba_rota_cap_e_veiculo_por_nome(fabrica_dia):   # layout de junho
    arq = fabrica_dia("Rotas_ 02-06.xlsx", cap=[([408, 30, 200], "TOCO")], peso_cap=[], nome_aba_cap="ROTA_CAP")
    assert ler_arquivo_historico(arq).carros[0].veiculo == "TOCO"


def test_ignora_tabela_da_direita(fabrica_dia):
    arq = fabrica_dia("d.xlsx", cap=[([11], "3.")], peso_cap=[])
    wb = openpyxl.load_workbook(arq)
    ws = wb["ROTAS_CAP"]
    ws.cell(row=LINHA_CABECALHO_ROTA + 1, column=COLUNA_TABELA_DIREITA, value=999)
    ws.cell(row=LINHA_CABECALHO_ROTA + 1, column=COLUNA_TABELA_DIREITA + 4, value="3.")
    wb.save(arq)
    dia = ler_arquivo_historico(arq)
    assert [c.lojas for c in dia.carros] == [("11",)]


def test_interior(fabrica_dia):
    arq = fabrica_dia("d.xlsx", cap=[], peso_cap=[], int_=[([39, 251], 5)], peso_int=[("39 - CHAP", 20000.0, "HOJE")])
    dia = ler_arquivo_historico(arq)
    assert dia.carros == [CarroHistorico("INTERIOR", ("39", "251"), "CARRETA")]
    assert dia.pesos["INTERIOR"]["39"] == pytest.approx(20000.0)


def test_sem_aba_rota_levanta_value_error(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.title = "OUTRA"
    caminho = tmp_path / "x.xlsx"
    wb.save(caminho)
    with pytest.raises(ValueError):
        ler_arquivo_historico(str(caminho))


@pytest.mark.skipif(not os.path.exists(REAL_19_11), reason="arquivo real ausente")
def test_arquivo_real_19_11():
    dia = ler_arquivo_historico(REAL_19_11)
    cap = [c for c in dia.carros if c.regiao == "CAPITAL"]
    assert cap[0].lojas == ("11",) and cap[0].veiculo == "TRUCK"
    assert cap[1].lojas == ("16", "19", "485") and cap[1].veiculo == "3/4"
    assert dia.pesos["CAPITAL"]["11"] == pytest.approx(11784.066, rel=1e-3)
    assert ("INTERIOR", ("39", "434", "447"), "TRUCK") in [
        (c.regiao, c.lojas, c.veiculo) for c in dia.carros]


def _escrever_linha(ws, linha, coluna, valores):
    for j, v in enumerate(valores, start=coluna):
        ws.cell(row=linha, column=j, value=v)


def test_varios_blocos_de_cabecalho_a_esquerda(fabrica_dia):
    arq = fabrica_dia("d.xlsx", cap=[([11], "3."), ([16, 19], "1.")], peso_cap=[])
    wb = openpyxl.load_workbook(arq)
    ws = wb["ROTAS_CAP"]
    cab = ["1ª ENTREGA ", "2ª ENTREGA ", "3ª ENTREGA", "4ª ENTREGA"]
    # tabela da direita com cabeçalho em linha mais baixa: não pode encerrar o bloco da esquerda
    _escrever_linha(ws, LINHA_CABECALHO_ROTA + 3, COLUNA_TABELA_DIREITA, cab + ["VEICULO "])
    _escrever_linha(ws, LINHA_CABECALHO_ROTA + 3, 2, [])
    _escrever_linha(ws, LINHA_CABECALHO_ROTA + 4, 2, [20, 21])
    ws.cell(row=LINHA_CABECALHO_ROTA + 4, column=8, value="2.")
    # segundo bloco à esquerda, com cabeçalho próprio
    _escrever_linha(ws, LINHA_CABECALHO_ROTA + 6, 2, cab + ["SEPARAÇÃO", "DATA", "VEICULO "])
    _escrever_linha(ws, LINHA_CABECALHO_ROTA + 7, 2, [439, 457])
    ws.cell(row=LINHA_CABECALHO_ROTA + 7, column=8, value="TOCO")
    wb.save(arq)
    carros = ler_arquivo_historico(arq).carros
    assert [(c.lojas, c.veiculo) for c in carros] == [
        (("11",), "TRUCK"), (("16", "19"), "3/4"), (("20", "21"), "TOCO"), (("439", "457"), "TOCO")]


def test_duas_abas_rota_e_peso_na_mesma_regiao(fabrica_dia):
    arq = fabrica_dia("d.xlsx", cap=[([11], "3.")], peso_cap=[("11 - A", 100.0, "HOJE")])
    wb = openpyxl.load_workbook(arq)
    outra = wb.copy_worksheet(wb["ROTAS_CAP"])
    outra.title = "ROTAS_CAP2"
    outra.cell(row=LINHA_CABECALHO_ROTA + 1, column=2, value=16)
    outro_peso = wb.copy_worksheet(wb["PESO_CAP"])
    outro_peso.title = "PESO_CAP2"
    wb.save(arq)
    dia = ler_arquivo_historico(arq)
    assert [c.lojas for c in dia.carros] == [("11",), ("16",)]
    assert dia.pesos["CAPITAL"]["11"] == pytest.approx(200.0)
