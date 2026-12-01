import datetime
import os
import warnings

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableStyleInfo

from roteirizacao.exportar import criar_modelo, exportar_dia, verificar_tabelas
from roteirizacao.modelos import Carro, ItemCarga, Pendencia, ResultadoDia

DATA = datetime.date(2026, 11, 30)
CAB_PESO = ["LOJA", " QTDITENS", "QUANTIDADE", " PESOBRUTO", "ROTA", "CATEGORIA", "GERACAO"]
CAB_ROTA = ["1ª ENTREGA ", "2ª ENTREGA ", "3ª ENTREGA", "4ª ENTREGA", "SEPARAÇÃO", "DATA", "VEICULO "]
CAB_INT = ["1ª ENTREGA ", "2ª ENTREGA ", "3ª ENTREGA", "4ª ENTREGA", "SEPARAÇÃO", "OBSERVAÇÃO",
           "VEICULO ", "DATA", "ORDEM"]


def _tabela(ws, nome, ref, cabecalho, linha, coluna=2):
    for j, t in enumerate(cabecalho, start=coluna):
        ws.cell(row=linha, column=j, value=t)
    tb = Table(displayName=nome, ref=ref)
    tb.autoFilter = AutoFilter(ref=ref)
    tb._initialise_columns()
    for col, t in zip(tb.tableColumns, cabecalho):
        col.name = t
    tb.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tb)


def _contadores(ws, nome_tabela_rota):
    for j, v in enumerate(["3/4.", "TOCO", "TRUCK", "BITRUCK", "CARRETA"], start=2):
        ws.cell(row=1, column=j, value=v)
        ws.cell(row=2, column=j,
                value=f"=COUNTIF({nome_tabela_rota}[[VEICULO ]],{ws.cell(row=1, column=j).coordinate})")


@pytest.fixture
def origem(tmp_path):
    wb = Workbook()
    wb.remove(wb.active)
    pc = wb.create_sheet("PESO_CAP")
    pc["E3"] = "=SUBTOTAL(9,Tabela4[[ PESOBRUTO]])"
    _tabela(pc, "Tabela4", "B5:H9", CAB_PESO, 5)
    for i in range(6, 10):
        pc.cell(row=i, column=2, value=f"LOJA {i}")
        pc.cell(row=i, column=5, value=100.0)
    rc = wb.create_sheet("ROTAS_CAP")
    _contadores(rc, "Tabela214")
    rc["D5"] = "=PESO_CAP!E3"
    rc["E5"] = 999
    rc["F5"] = "=E5-D5"
    _tabela(rc, "Tabela214", "B8:H12", CAB_ROTA, 8)
    for i in range(9, 13):
        rc.cell(row=i, column=2, value=500 + i)
        rc.cell(row=i, column=8, value="3.")
    pi = wb.create_sheet("PESO__INT")
    pi["E3"] = "=SUBTOTAL(9,Tabela3[[ PESOBRUTO]])"
    _tabela(pi, "Tabela3", "B5:H8", CAB_PESO[:5] + ["STATUS", "GERACAO"], 5)
    for i in range(6, 9):
        pi.cell(row=i, column=2, value=f"LOJA {i}")
    pi["L25"] = "HOJE"
    pi["M25"] = 1
    _tabela(pi, "Tabela12", "L24:M25", ["CATEGORIA", "NUM_REF"], 24, coluna=12)
    ri = wb.create_sheet("ROTA_INT")
    _contadores(ri, "Tabela2")
    ri["D5"] = "=PESO__INT!E3"
    ri["E5"] = 111
    _tabela(ri, "Tabela2", "B7:J10", CAB_INT, 7)
    for i in range(8, 11):
        ri.cell(row=i, column=2, value=300 + i)
        ri.cell(row=i, column=8, value=3)
    for j, t in enumerate(CAB_INT[:4], start=2):      # bloco "pendente" em células soltas
        ri.cell(row=20, column=j, value=t)
    ri["B21"], ri["C21"], ri["G21"], ri["H21"] = 439, 457, "Precisamos de 6 Tons", "TOCO"
    for j, t in enumerate(CAB_INT[:4], start=18):     # tabela solta à direita
        ri.cell(row=7, column=j, value=t)
    ri["R8"] = 77
    cs = wb.create_sheet("CROSSDOCK")
    cs["B2"] = "x"
    caminho = tmp_path / "origem.xlsx"
    wb.save(caminho)
    return str(caminho)


@pytest.fixture
def modelo(origem, tmp_path):
    destino = str(tmp_path / "Modelo.xlsx")
    criar_modelo(origem, destino)
    return destino


def item(filial, peso, regiao="CAPITAL", hoje=True, parte="AMBOS", nome=None):
    return ItemCarga(filial=filial, nome=nome or f"{filial} - LOJA {filial}", regiao=regiao, corredor="",
                     peso=peso, peso_hoje=peso if hoje else 0.0, peso_urgente=0.0, peso_aereo=0.0,
                     peso_encarte=0.0, qtd_itens=10, quantidade=20.0, parte=parte)


def cenario():
    i11, i16, i19, i485 = item("11", 9000), item("16", 3416.8), item("19", 900), item("485", 700)
    i99 = item("99", 400, hoje=False)
    i41 = item("41", 12000, regiao="INTERIOR")
    carros = [Carro("CAPITAL", "TRUCK", [i11]), Carro("CAPITAL", "3/4", [i16, i19, i485]),
              Carro("INTERIOR", "CARRETA", [i41])]
    return ResultadoDia(carros, [], [i99]), [i11, i16, i19, i485, i99, i41]


def _abrir(caminho):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return load_workbook(caminho)


def test_modelo_remove_crossdock_e_limpa_dados(modelo):
    wb = _abrir(modelo)
    assert "CROSSDOCK" not in wb.sheetnames
    rc = wb["ROTAS_CAP"]
    assert rc.tables["Tabela214"].ref == "B8:I9"
    assert rc["I8"].value == "OBSERVAÇÃO"
    assert [rc.cell(row=9, column=j).value for j in range(2, 10)] == [None] * 8
    assert [rc.cell(row=r, column=2).value for r in range(10, 14)] == [None] * 4
    assert wb["PESO_CAP"].tables["Tabela4"].ref == "B5:H6"
    assert wb["PESO_CAP"]["B6"].value is None and wb["PESO_CAP"]["B9"].value is None
    ri = wb["ROTA_INT"]
    assert ri.tables["Tabela2"].ref == "B7:J8"
    assert ri["B21"].value is None and ri["B20"].value is None and ri["R8"].value is None
    assert ri["R7"].value is not None                                    # cabeçalho solto fica
    assert wb["PESO__INT"].tables["Tabela12"].ref == "L24:M25"           # tabela de apoio intacta
    assert wb["PESO__INT"]["L25"].value == "HOJE"
    assert rc["B2"].value.startswith("=COUNTIF") and rc["D5"].value == "=PESO_CAP!E3"
    assert verificar_tabelas(wb) == []


def test_exporta_abas_e_formulas_preservadas(modelo, tmp_path):
    resultado, itens = cenario()
    saida = str(tmp_path / "saida.xlsx")
    exportar_dia(resultado, itens, modelo, saida, DATA)
    wb = load_workbook(saida)
    assert wb.sheetnames == ["PESO_CAP", "ROTAS_CAP", "PESO__INT", "ROTA_INT"]
    assert wb["ROTAS_CAP"]["D5"].value == "=PESO_CAP!E3"
    assert wb["PESO_CAP"]["E3"].value == "=SUBTOTAL(9,Tabela4[[ PESOBRUTO]])"
    assert verificar_tabelas(wb) == []


def test_rotas_cap_linhas_e_nome_do_veiculo(modelo, tmp_path):
    resultado, itens = cenario()
    saida = str(tmp_path / "saida.xlsx")
    exportar_dia(resultado, itens, modelo, saida, DATA)
    ws = load_workbook(saida)["ROTAS_CAP"]
    assert ws["B9"].value == 11 and ws["H9"].value == "TRUCK" and ws["G9"].value == "30/11"
    assert ws["F9"].value == "AMBOS"
    assert [ws.cell(row=10, column=j).value for j in (2, 3, 4)] == [16, 19, 485]
    assert ws["H10"].value == "3/4."
    assert ws["E10"].value is None
    assert ws.tables["Tabela214"].ref == "B8:I10"
    assert ws.tables["Tabela214"].autoFilter.ref == "B8:I10"


def test_rota_int_codigo_inteiro_nome_do_veiculo_e_ordem(modelo, tmp_path):
    resultado, itens = cenario()
    saida = str(tmp_path / "saida.xlsx")
    exportar_dia(resultado, itens, modelo, saida, DATA)
    ws = load_workbook(saida)["ROTA_INT"]
    assert ws["B8"].value == 41 and ws["H8"].value == "CARRETA" and ws["J8"].value == 1
    assert ws["I8"].value == "30/11"
    assert ws.tables["Tabela2"].ref == "B7:J8"


def test_peso_cap_rota_e_geracao(modelo, tmp_path):
    resultado, itens = cenario()
    saida = str(tmp_path / "saida.xlsx")
    exportar_dia(resultado, itens, modelo, saida, DATA)
    wb = load_workbook(saida)
    ws = wb["PESO_CAP"]
    linhas = {ws.cell(row=r, column=2).value: r for r in range(6, 12)}
    r16 = linhas["16 - LOJA 16"]
    assert ws.cell(row=r16, column=3).value == 10 and ws.cell(row=r16, column=4).value == 20.0
    assert ws.cell(row=r16, column=5).value == 3416.8
    assert ws.cell(row=r16, column=6).value == 2
    assert ws.cell(row=r16, column=7).value == "AMBOS"
    assert ws.cell(row=r16, column=8).value == "HOJE"
    r99 = linhas["99 - LOJA 99"]
    assert ws.cell(row=r99, column=6).value is None
    assert ws.cell(row=r99, column=8).value == "SOBRA"
    assert r99 == 10                                   # não alocados por último
    assert ws.tables["Tabela4"].ref == "B5:H10"
    assert wb["PESO__INT"].tables["Tabela3"].ref == "B5:H6"


def test_loja_dividida_gera_duas_linhas_no_peso(modelo, tmp_path):
    aereo = item("255", 8000, parte="AEREO", nome="255 - LOJA 255")
    pick = item("255", 5000, parte="PICK", nome="255 - LOJA 255")
    outro = item("7", 6000)
    resultado = ResultadoDia([Carro("CAPITAL", "TOCO", [aereo]), Carro("CAPITAL", "TOCO", [pick, outro])], [], [])
    saida = str(tmp_path / "saida.xlsx")
    exportar_dia(resultado, [aereo, pick, outro], modelo, saida, DATA)
    ws = load_workbook(saida)["PESO_CAP"]
    linhas = [(ws.cell(row=r, column=2).value, ws.cell(row=r, column=6).value, ws.cell(row=r, column=7).value)
              for r in range(6, 9)]
    assert linhas == [("255 - LOJA 255", 1, "AEREO"), ("255 - LOJA 255", 2, "PICK"), ("7 - LOJA 7", 2, "AMBOS")]


def test_separacao_e_observacao(modelo, tmp_path):
    aereo = item("255", 8000, parte="AEREO")
    resultado = ResultadoDia([Carro("CAPITAL", "TOCO", [aereo], "AEREO DA 255")], [], [])
    saida = str(tmp_path / "saida.xlsx")
    exportar_dia(resultado, [aereo], modelo, saida, DATA)
    wb = load_workbook(saida)
    assert wb["ROTAS_CAP"]["F9"].value == "RETIRADA"
    assert "AEREO DA 255" in wb["ROTAS_CAP"]["I9"].value
    outro = item("41", 12000, regiao="INTERIOR")
    res2 = ResultadoDia([Carro("INTERIOR", "TRUCK", [outro], "Validar Peso")], [], [])
    exportar_dia(res2, [outro], modelo, saida, DATA)
    assert load_workbook(saida)["ROTA_INT"]["G8"].value == "Validar Peso"


def test_pendencias_abaixo_da_tabela(modelo, tmp_path):
    resultado, itens = cenario()
    p1, p2 = item("439", 2000), item("457", 1000)
    texto = "Precisamos de 2.7 tons para bater peso de 3/4"
    resultado.pendencias.append(Pendencia("CAPITAL", [p1, p2], "3/4", 2700.0, texto))
    pint = item("30", 800, regiao="INTERIOR")
    resultado.pendencias.append(Pendencia("INTERIOR", [pint], None, 5000.0, "sem veículo"))
    saida = str(tmp_path / "saida.xlsx")
    exportar_dia(resultado, itens + [p1, p2, pint], modelo, saida, DATA)
    wb = load_workbook(saida)
    ws = wb["ROTAS_CAP"]
    fim = 10                                           # Tabela214 == B8:I10
    assert ws.cell(row=fim + 2, column=2).value == "PENDÊNCIAS (FALTA PESO)"
    assert [ws.cell(row=fim + 3, column=j).value for j in (2, 3)] == [439, 457]
    assert ws.cell(row=fim + 3, column=8).value == "3/4."
    assert ws.cell(row=fim + 3, column=9).value == texto
    wi = wb["ROTA_INT"]
    assert wi.cell(row=8 + 2, column=2).value == "PENDÊNCIAS (FALTA PESO)"
    assert wi.cell(row=8 + 3, column=2).value == 30
    assert wi.cell(row=8 + 3, column=8).value is None
    assert wi.cell(row=8 + 3, column=7).value == "sem veículo"
    pc = wb["PESO_CAP"]                                # pendência entra no PESO sem número de rota
    nomes = {pc.cell(row=r, column=2).value: pc.cell(row=r, column=6).value for r in range(6, 14)}
    assert nomes["439 - LOJA 439"] is None
    assert verificar_tabelas(wb) == []


def test_ton_totais_recebe_peso_total_da_regiao(modelo, tmp_path):
    resultado, itens = cenario()
    saida = str(tmp_path / "saida.xlsx")
    exportar_dia(resultado, itens, modelo, saida, DATA)
    wb = load_workbook(saida)
    assert wb["ROTAS_CAP"]["E5"].value == pytest.approx(9000 + 3416.8 + 900 + 700 + 400)
    assert wb["ROTA_INT"]["E5"].value == pytest.approx(12000)
    assert wb["ROTAS_CAP"]["F5"].value == "=E5-D5"


def test_dia_vazio_deixa_uma_linha_em_branco(modelo, tmp_path):
    saida = str(tmp_path / "saida.xlsx")
    exportar_dia(ResultadoDia([], [], []), [], modelo, saida, DATA)
    wb = load_workbook(saida)
    assert wb["ROTAS_CAP"].tables["Tabela214"].ref == "B8:I9"
    assert wb["PESO_CAP"].tables["Tabela4"].ref == "B5:H6"
    assert verificar_tabelas(wb) == []


def _contar_como_countif(ws, tabela):
    """O que COUNTIF(tabela[VEICULO], cabeçalho) contaria para cada cabeçalho B1..F1."""
    from openpyxl.utils.cell import range_boundaries
    c1, l1, c2, l2 = range_boundaries(ws.tables[tabela].ref)
    col = next(c for c in range(c1, c2 + 1) if "VEIC" in str(ws.cell(row=l1, column=c).value).upper())
    valores = [ws.cell(row=r, column=col).value for r in range(l1 + 1, l2 + 1)]
    return {ws.cell(row=1, column=j).value: valores.count(ws.cell(row=1, column=j).value) for j in range(2, 7)}


def test_veiculo_bate_com_os_contadores_do_modelo(modelo, tmp_path):
    resultado, itens = cenario()
    resultado.carros.append(Carro("CAPITAL", "TRUCK", [item("5", 12000)]))
    resultado.carros.append(Carro("INTERIOR", "TOCO", [item("42", 8000, regiao="INTERIOR")]))
    saida = str(tmp_path / "saida.xlsx")
    exportar_dia(resultado, itens, modelo, saida, DATA)
    wb = load_workbook(saida)
    assert _contar_como_countif(wb["ROTAS_CAP"], "Tabela214") == {
        "3/4.": 1, "TOCO": 0, "TRUCK": 2, "BITRUCK": 0, "CARRETA": 0}
    assert _contar_como_countif(wb["ROTA_INT"], "Tabela2") == {
        "3/4.": 0, "TOCO": 1, "TRUCK": 0, "BITRUCK": 0, "CARRETA": 1}


def test_nome_do_veiculo_vem_do_cabecalho_do_modelo(modelo, tmp_path):
    wb = _abrir(modelo)
    wb["ROTAS_CAP"]["B1"] = "3/4 X"
    wb["ROTA_INT"]["F1"] = "CARRETA LS"
    wb.save(modelo)
    resultado, itens = cenario()
    saida = str(tmp_path / "saida.xlsx")
    exportar_dia(resultado, itens, modelo, saida, DATA)
    wb = load_workbook(saida)
    assert wb["ROTAS_CAP"]["H10"].value == "3/4 X" and wb["ROTAS_CAP"]["H9"].value == "TRUCK"
    assert wb["ROTA_INT"]["H8"].value == "CARRETA LS"


MODELO_REAL = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Modelo_Rotas.xlsx")


@pytest.mark.skipif(not os.path.exists(MODELO_REAL), reason="modelo real ausente")
def test_modelo_real_contadores_contam_os_carros(tmp_path):
    resultado, itens = cenario()
    resultado.pendencias.append(Pendencia("CAPITAL", [item("484", 2000)], "3/4", 2300.0, "Precisamos de 2.3 tons"))
    saida = str(tmp_path / "saida.xlsx")
    exportar_dia(resultado, itens, MODELO_REAL, saida, DATA)
    wb = load_workbook(saida)
    assert _contar_como_countif(wb["ROTAS_CAP"], "Tabela214") == {
        "3/4.": 1, "TOCO": 0, "TRUCK": 1, "BITRUCK": 0, "CARRETA": 0}
    assert _contar_como_countif(wb["ROTA_INT"], "Tabela2")["CARRETA"] == 1
