"""Preenche o modelo `.xlsx` (copiado de um arquivo diário real do operador) com o resultado do dia."""
import datetime
import warnings
from copy import copy

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries
from openpyxl.worksheet.table import TableColumn

from roteirizacao.config import MAX_PARADAS, VEICULOS
from roteirizacao.modelos import ItemCarga, ResultadoDia

TITULO_PENDENCIAS = "PENDÊNCIAS (FALTA PESO)"
NOME_OBSERVACAO = "OBSERVAÇÃO"

# Por região: abas, tabelas e colunas (1 = A) do layout do operador.
REGIOES = {
    "CAPITAL": dict(
        aba_peso="PESO_CAP", tab_peso="Tabela4", aba_rota="ROTAS_CAP", tab_rota="Tabela214",
        col_sep=6, col_data=7, col_veic=8, col_obs=9, col_ordem=None,
    ),
    "INTERIOR": dict(
        aba_peso="PESO__INT", tab_peso="Tabela3", aba_rota="ROTA_INT", tab_rota="Tabela2",
        col_sep=6, col_data=9, col_veic=8, col_obs=7, col_ordem=10,
    ),
}
COL_PRIMEIRA_ENTREGA = 2
# Cabeçalhos dos contadores de veículos (B1:F1 das abas de rota), na ordem de VEICULOS. O
# COUNTIF do modelo conta o texto exato, então a coluna VEICULO recebe esse mesmo texto.
LINHA_CONTADORES, COL_CONTADORES = 1, 2
NOMES_VEICULO_PADRAO = ("3/4.", "TOCO", "TRUCK", "BITRUCK", "CARRETA")
COL_PESO_INICIAL = 2
LINHA_TON_TOTAIS = 5
COL_TON_TOTAIS = 5
# Colunas soltas à direita da tabela de rotas do INTERIOR (cabeçalho na linha da tabela; dados abaixo).
COLUNAS_SOLTAS_INTERIOR = (18, 25)


def _abrir(caminho: str):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")      # extensões (validação/format. condicional) podem ser descartadas
        return load_workbook(caminho)


def _limites(tabela):
    c1, l1, c2, l2 = range_boundaries(tabela.ref)
    return c1, l1, c2, l2


def _definir_ref(tabela, c1, l1, c2, l2):
    ref = f"{get_column_letter(c1)}{l1}:{get_column_letter(c2)}{l2}"
    tabela.ref = ref
    if tabela.autoFilter is not None:
        tabela.autoFilter.ref = ref


def _limpar(ws, c1, c2, l1, l2):
    for r in range(l1, l2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(row=r, column=c).value = None


def _copiar_estilo(ws, origem, destino, c1, c2):
    for c in range(c1, c2 + 1):
        a, b = ws.cell(row=origem, column=c), ws.cell(row=destino, column=c)
        if a.has_style:
            b._style = copy(a._style)


def _acrescentar_observacao(ws, tabela):
    """Acrescenta a coluna OBSERVAÇÃO à direita da tabela, preservando estilos."""
    c1, l1, c2, l2 = _limites(tabela)
    nova = c2 + 1
    for r in range(l1, l2 + 1):
        ws.cell(row=r, column=nova)._style = copy(ws.cell(row=r, column=c2)._style)
    ws.cell(row=l1, column=nova).value = NOME_OBSERVACAO
    letra, letra_nova = get_column_letter(c2), get_column_letter(nova)
    if letra in ws.column_dimensions:
        ws.column_dimensions[letra_nova].width = max(ws.column_dimensions[letra].width or 0, 40)
    else:
        ws.column_dimensions[letra_nova].width = 40
    novo_id = max((c.id for c in tabela.tableColumns), default=0) + 1
    tabela.tableColumns.append(TableColumn(id=novo_id, name=NOME_OBSERVACAO))
    _definir_ref(tabela, c1, l1, nova, l2)


def _encolher_tabela(ws, tabela, n_dados=1):
    """Deixa a tabela com cabeçalho + n_dados linhas (valores vazios)."""
    c1, l1, c2, l2 = _limites(tabela)
    _limpar(ws, c1, c2, l1 + 1, max(l2, ws.max_row))
    _definir_ref(tabela, c1, l1, c2, l1 + max(1, n_dados))


def criar_modelo(origem: str, destino: str) -> None:
    """Gera o modelo vazio a partir de um arquivo diário real."""
    wb = _abrir(origem)
    if "CROSSDOCK" in wb.sheetnames:
        del wb["CROSSDOCK"]
    for nome in [n for n in wb.defined_names if n.startswith("Segmenta")]:
        del wb.defined_names[nome]           # segmentações de dados não sobrevivem ao openpyxl
    for cfg in REGIOES.values():
        ws_peso, ws_rota = wb[cfg["aba_peso"]], wb[cfg["aba_rota"]]
        _encolher_tabela(ws_peso, ws_peso.tables[cfg["tab_peso"]])
        tab = ws_rota.tables[cfg["tab_rota"]]
        c1, l1, c2, l2 = _limites(tab)
        # células soltas abaixo da tabela (bloco de pendências) e à direita (tabela solta)
        _limpar(ws_rota, c1, c2 + 1, l2 + 1, max(ws_rota.max_row, l2 + 1))
        if cfg["aba_rota"] == "ROTA_INT":
            _limpar(ws_rota, COLUNAS_SOLTAS_INTERIOR[0], COLUNAS_SOLTAS_INTERIOR[1], l1 + 1, ws_rota.max_row)
        _encolher_tabela(ws_rota, tab)
        if cfg["aba_rota"] == "ROTAS_CAP":
            _acrescentar_observacao(ws_rota, tab)
    wb.active = 0
    wb.save(destino)


def _codigo(filial: str):
    return int(filial) if str(filial).isdigit() else filial


def _nomes_veiculo(ws) -> dict[str, str]:
    """Veículo -> texto do cabeçalho do contador correspondente (B1..F1) no modelo; célula vazia
    usa o nome padrão."""
    nomes = {}
    for k, veiculo in enumerate(VEICULOS):
        valor = ws.cell(row=LINHA_CONTADORES, column=COL_CONTADORES + k).value
        nomes[veiculo] = valor if isinstance(valor, str) and valor.strip() else NOMES_VEICULO_PADRAO[k]
    return nomes


def _escrever_linhas(ws, tabela, linhas):
    """Escreve `linhas` (listas a partir da 1ª coluna da tabela) e redimensiona a tabela."""
    c1, l1, c2, l2 = _limites(tabela)
    _limpar(ws, c1, c2, l1 + 1, max(l2, ws.max_row))
    for k, valores in enumerate(linhas):
        r = l1 + 1 + k
        if r > l1 + 1:
            _copiar_estilo(ws, l1 + 1, r, c1, c2)
        for j, v in enumerate(valores):
            ws.cell(row=r, column=c1 + j).value = v
    _definir_ref(tabela, c1, l1, c2, l1 + max(1, len(linhas)))
    return l1 + max(1, len(linhas))


def _linhas_peso(carros, pendencias, nao_alocados, largura):
    ordenados = []
    for numero, carro in enumerate(carros, start=1):
        ordenados += [(it, numero) for it in carro.itens]
    for p in pendencias:
        ordenados += [(it, None) for it in p.itens]
    ordenados += [(it, None) for it in sorted(nao_alocados, key=lambda i: (-i.peso, i.filial))]
    linhas = []
    for it, numero in ordenados:
        linha = [it.nome or f"{it.filial}", it.qtd_itens, it.quantidade, it.peso, numero, it.parte,
                 "HOJE" if it.tem_hoje else "SOBRA"]
        linhas.append(linha[:largura])
    return linhas


def _escrever_pendencias(ws, cfg, fim_tabela, pendencias, nomes_veiculo):
    if not pendencias:
        return
    r = fim_tabela + 2
    ws.cell(row=r, column=COL_PRIMEIRA_ENTREGA).value = TITULO_PENDENCIAS
    for p in pendencias:
        r += 1
        for j, it in enumerate(p.itens[:MAX_PARADAS]):
            ws.cell(row=r, column=COL_PRIMEIRA_ENTREGA + j).value = _codigo(it.filial)
        ws.cell(row=r, column=cfg["col_veic"]).value = nomes_veiculo.get(p.veiculo_alvo)
        ws.cell(row=r, column=cfg["col_obs"]).value = p.motivo


def exportar_dia(resultado: ResultadoDia, itens: list[ItemCarga], caminho_modelo: str,
                 caminho_saida: str, data: datetime.date) -> None:
    wb = _abrir(caminho_modelo)
    data_txt = data.strftime("%d/%m")
    for regiao, cfg in REGIOES.items():
        carros = [c for c in resultado.carros if c.regiao == regiao]
        pendencias = [p for p in resultado.pendencias if p.regiao == regiao]
        nao_alocados = [i for i in resultado.nao_alocados if i.regiao == regiao]
        ws_rota, ws_peso = wb[cfg["aba_rota"]], wb[cfg["aba_peso"]]

        nomes_veiculo = _nomes_veiculo(ws_rota)
        tab_rota = ws_rota.tables[cfg["tab_rota"]]
        c1, _, c2, _ = _limites(tab_rota)
        largura = c2 - c1 + 1
        linhas = []
        for numero, carro in enumerate(carros, start=1):
            linha = [None] * largura
            for j, it in enumerate(carro.itens[:MAX_PARADAS]):
                linha[j] = _codigo(it.filial)
            linha[cfg["col_sep"] - c1] = carro.separacao
            linha[cfg["col_data"] - c1] = data_txt
            linha[cfg["col_veic"] - c1] = nomes_veiculo[carro.veiculo]
            linha[cfg["col_obs"] - c1] = carro.observacao or None
            if cfg["col_ordem"]:
                linha[cfg["col_ordem"] - c1] = numero
            linhas.append(linha)
        fim = _escrever_linhas(ws_rota, tab_rota, linhas)
        _escrever_pendencias(ws_rota, cfg, fim, pendencias, nomes_veiculo)

        tab_peso = ws_peso.tables[cfg["tab_peso"]]
        pc1, _, pc2, _ = _limites(tab_peso)
        _escrever_linhas(ws_peso, tab_peso, _linhas_peso(carros, pendencias, nao_alocados, pc2 - pc1 + 1))

        ws_rota.cell(row=LINHA_TON_TOTAIS, column=COL_TON_TOTAIS).value = sum(
            i.peso for i in itens if i.regiao == regiao)
    wb.save(caminho_saida)


def verificar_tabelas(wb) -> list[str]:
    """Confere o que o Excel exige das tabelas; devolve a lista de problemas (vazia = ok)."""
    problemas = []
    for ws in wb.worksheets:
        caixas = []
        for nome in ws.tables:
            t = ws.tables[nome]
            c1, l1, c2, l2 = range_boundaries(t.ref)
            where = f"{ws.title}/{nome}"
            cabecalho = [ws.cell(row=l1, column=c).value for c in range(c1, c2 + 1)]
            nomes = [c.name for c in t.tableColumns]
            if len(nomes) != c2 - c1 + 1:
                problemas.append(f"{where}: {len(nomes)} colunas na tabela, {c2 - c1 + 1} no ref")
            if cabecalho != nomes:
                problemas.append(f"{where}: cabeçalho {cabecalho} != colunas {nomes}")
            ids = [c.id for c in t.tableColumns]
            if len(set(ids)) != len(ids):
                problemas.append(f"{where}: ids de coluna repetidos {ids}")
            if len(set(nomes)) != len(nomes):
                problemas.append(f"{where}: nomes de coluna repetidos")
            if t.autoFilter is not None and t.autoFilter.ref != t.ref:
                problemas.append(f"{where}: autoFilter {t.autoFilter.ref} != ref {t.ref}")
            for outro, (d1, m1, d2, m2) in caixas:
                if not (c2 < d1 or d2 < c1 or l2 < m1 or m2 < l1):
                    problemas.append(f"{where} sobrepõe {outro}")
            caixas.append((nome, (c1, l1, c2, l2)))
    return problemas
