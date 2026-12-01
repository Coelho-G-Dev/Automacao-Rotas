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


def test_bloco_inferior_de_pendencia_do_operador_nao_vira_carro(fabrica_dia):
    arq = fabrica_dia("d.xlsx", cap=[], peso_cap=[], int_=[([39, 251], 5)], peso_int=[])
    wb = openpyxl.load_workbook(arq)
    ws = wb["ROTA_INT"]
    cab = ["1ª ENTREGA ", "2ª ENTREGA ", "3ª ENTREGA", "4ª ENTREGA", "SEPARAÇÃO", "DATA", "VEICULO "]
    _escrever_linha(ws, LINHA_CABECALHO_ROTA + 4, 2, cab)
    _escrever_linha(ws, LINHA_CABECALHO_ROTA + 5, 2, [503, 514, 518, 520, None, "Precisa gerar mais 6 tons", "CARRETA"])
    _escrever_linha(ws, LINHA_CABECALHO_ROTA + 6, 2, [439, 457, None, None, None, "falta peso", "TOCO"])
    wb.save(arq)
    carros = ler_arquivo_historico(arq).carros
    assert [c.lojas for c in carros] == [("39", "251")]


def test_bloco_pendencias_exportado_nao_vira_carro(tmp_path):
    import datetime
    from roteirizacao.exportar import exportar_dia
    from roteirizacao.modelos import Carro, ItemCarga, Pendencia, ResultadoDia

    def item(filial, peso, regiao="CAPITAL"):
        return ItemCarga(filial=filial, nome=f"{filial} - LOJA", regiao=regiao, corredor="", peso=peso,
                         peso_hoje=peso, peso_urgente=0.0, peso_aereo=0.0, peso_encarte=0.0,
                         qtd_itens=1, quantidade=1.0)

    modelo = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Modelo_Rotas.xlsx")
    i11, i16, i19, i41 = item("11", 12000), item("16", 3000), item("19", 2500), item("41", 25000, "INTERIOR")
    p484, p503 = item("484", 2057), item("503", 9400, "INTERIOR")
    resultado = ResultadoDia(
        [Carro("CAPITAL", "TRUCK", [i11]), Carro("CAPITAL", "3/4", [i16, i19]),
         Carro("INTERIOR", "CARRETA", [i41])],
        [Pendencia("CAPITAL", [p484], "3/4", 2243.0, "Precisamos de 2.2 tons para bater peso de 3/4"),
         Pendencia("INTERIOR", [p503], "BITRUCK", 5200.0, "Precisamos de 5.2 tons para bater peso de BITRUCK")],
        [])
    saida = str(tmp_path / "Rotas dia 01-12 (automatico).xlsx")
    exportar_dia(resultado, [i11, i16, i19, i41, p484, p503], modelo, saida, datetime.date(2026, 12, 1))
    dia = ler_arquivo_historico(saida)
    assert sorted((c.regiao, c.lojas, c.veiculo) for c in dia.carros) == [
        ("CAPITAL", ("11",), "TRUCK"), ("CAPITAL", ("16", "19"), "3/4"), ("INTERIOR", ("41",), "CARRETA")]


def test_loja_com_nota_pendencia_de_ontem_continua_carro(fabrica_dia):
    # Junho/2026: "18- Pendencia de ontem" na 1ª entrega é a loja 18, não o título do bloco.
    arq = fabrica_dia("d.xlsx", cap=[([259], "TRUCK"), (["18- Pendencia de ontem ", 259], "TRUCK"),
                                     (["96- Pendencia de ontem "], "TOCO")], peso_cap=[])
    assert [c.lojas for c in ler_arquivo_historico(arq).carros] == [("259",), ("18", "259"), ("96",)]


def test_linha_necessidade_de_tons_nao_vira_carro(fabrica_dia):
    arq = fabrica_dia("d.xlsx", cap=[], peso_cap=[], int_=[([39, 251], 5)], peso_int=[])
    wb = openpyxl.load_workbook(arq)
    ws = wb["ROTA_INT"]
    _escrever_linha(ws, LINHA_CABECALHO_ROTA + 3, 2, [503, 514, 520, 518, None, "Necessidade de 20 Tons "])
    wb.save(arq)
    assert [c.lojas for c in ler_arquivo_historico(arq).carros] == [("39", "251")]


@pytest.mark.parametrize("antiga,nova", [(410, "487"), ("412", "482"), (408.0, "484"), (" 409", "486")])
def test_loja_renumerada_vira_numero_novo(antiga, nova):
    assert normalizar_loja(antiga) == nova
