import os
import shutil
from datetime import date

import openpyxl
import pandas as pd
import pytest

import automacao

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = date(2026, 12, 1)


@pytest.fixture
def ambiente(tmp_path, fabrica_dia):
    """ERP sintético (11 e 502 viajam juntas no histórico; a 7 não tem histórico), cadastro,
    pasta de histórico e modelo, tudo em tmp_path."""
    colunas = ["Address.SECTORES", "CIclo.ROTAS", "CIclo.REGIONAL", "PESOBRUTO", "FILIAIS", "CLIENTE",
               "Dias Carregamento", "PESO_AEREO", "QTDITENS", "QUANTIDADE"]
    linhas = [
        ["CONGELADOS", "1", "CAPITAL", 8000.0, 11, "11 - LOJA ONZE", "01-DE HOJE", 0, 100, 400],
        ["CONGELADOS", "1", "CAPITAL", 1000.0, 502, "502 - LOJA 502", "01-DE HOJE", 0, 30, 90],
        ["RESFRIADOS", "2", "CAPITAL", 3000.0, 7, "7 - LOJA SETE", "01-DE HOJE", 0, 30, 90],
    ]
    erp = tmp_path / "erp.xlsx"
    pd.DataFrame(linhas, columns=colunas).to_excel(erp, index=False)

    cad = tmp_path / "cadastro.xlsx"
    pd.DataFrame({
        "Filial": [11, 502, 7], "Nome Loja": ["ONZE", "502", "SETE"], "Região": ["CAPITAL"] * 3,
        "Rota Padrão": ["Rota 1", "Rota 1", "Rota 2"], "Restrição Veículo": ["Sem restrição"] * 3,
    }).to_excel(cad, index=False)

    pasta = tmp_path / "Rotas"
    pasta.mkdir()
    for k, n in enumerate(("01-11", "02-11")):     # conteúdos diferentes (dias idênticos contam 1 vez)
        fabrica_dia(f"Rotas dia {n}.xlsx", cap=[([11, 502], "2.")],
                    peso_cap=[("11 - X", 8000.0 + k, "HOJE"), ("502 - Y", 1000.0, "HOJE")])
        shutil.move(tmp_path / f"Rotas dia {n}.xlsx", pasta / f"Rotas dia {n}.xlsx")

    modelo = tmp_path / "Modelo_Rotas.xlsx"
    shutil.copy(os.path.join(RAIZ, "Modelo_Rotas.xlsx"), modelo)
    return dict(
        caminho_entrada=str(erp), pasta_saida=str(tmp_path), caminho_enderecos=str(cad),
        pasta_rotas=str(pasta), caminho_modelo=str(modelo),
        caminho_bloqueios=str(tmp_path / "Bloqueios_Combinacao.xlsx"), data=DATA,
        caminho_cache=str(tmp_path / "cache.json"))


def test_ponta_a_ponta(tmp_path, ambiente):
    ok = automacao.executar_roteirizacao(**ambiente)
    assert ok and (tmp_path / "Rotas dia 01-12 (automatico).xlsx").exists()
    assert not any("automatico" in n for n in os.listdir(ambiente["pasta_rotas"]))
    assert os.path.exists(ambiente["caminho_bloqueios"])
    ws = openpyxl.load_workbook(tmp_path / "Rotas dia 01-12 (automatico).xlsx")["ROTAS_CAP"]
    entregas = [[c for c in linha[1:5] if c is not None] for linha in ws.iter_rows(min_row=9, values_only=True)]
    assert [11, 502] in entregas


def test_excel_aberto_retorna_false_com_mensagem(monkeypatch, capsys, ambiente):
    def falha(*args, **kwargs):
        raise PermissionError("[Errno 13] Permission denied")
    monkeypatch.setattr(automacao, "exportar_dia", falha)
    assert automacao.executar_roteirizacao(**ambiente) is False
    saida = capsys.readouterr().out
    assert "ARQUIVO EM USO" in saida and "Modelo_Rotas.xlsx" in saida
    assert "Bloqueios_Combinacao.xlsx" in saida and "Traceback" not in saida


def test_resumo_no_console(capsys, ambiente):
    assert automacao.executar_roteirizacao(**ambiente) is True
    saida = capsys.readouterr().out
    assert "Veículos por tipo" in saida and "Peso pendente" in saida
    assert "Precisamos de" in saida


def test_modelo_ausente_retorna_false(capsys, ambiente):
    ambiente["caminho_modelo"] = ambiente["caminho_modelo"] + ".inexistente"
    assert automacao.executar_roteirizacao(**ambiente) is False
    saida = capsys.readouterr().out
    assert "Modelo_Rotas.xlsx" in saida and "Traceback" not in saida


def test_historico_ignora_arquivo_do_dia_da_execucao(monkeypatch, ambiente):
    chamadas = []
    original = automacao.carregar_historico

    def espia(*args, **kwargs):
        chamadas.append(kwargs)
        return original(*args, **kwargs)
    monkeypatch.setattr(automacao, "carregar_historico", espia)
    assert automacao.executar_roteirizacao(**ambiente) is True
    assert chamadas and chamadas[0].get("ignorar_data") == DATA


def test_nao_sobrescreve_saida_existente(tmp_path, capsys, ambiente):
    existente = tmp_path / "Rotas dia 01-12 (automatico).xlsx"
    existente.write_bytes(b"revisado pelo operador")
    assert automacao.executar_roteirizacao(**ambiente) is True
    assert existente.read_bytes() == b"revisado pelo operador"
    segunda = tmp_path / "Rotas dia 01-12 (automatico 2).xlsx"
    assert segunda.exists() and str(segunda) in capsys.readouterr().out
    assert automacao.executar_roteirizacao(**ambiente) is True
    assert (tmp_path / "Rotas dia 01-12 (automatico 3).xlsx").exists()
    assert existente.read_bytes() == b"revisado pelo operador"
