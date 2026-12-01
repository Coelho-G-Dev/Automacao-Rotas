import datetime
import json
import os
import re
from collections import Counter
from itertools import combinations

import numpy as np
import openpyxl

from roteirizacao import config
from roteirizacao.config import CODIGO_VEICULO, VEICULOS
from roteirizacao.modelos import CarroHistorico, DiaHistorico, Faixa

REGIOES = ("CAPITAL", "INTERIOR")

_RE_LOJA = re.compile(r"^\s*(\d+)")
_VEICULO_POR_CODIGO = {str(c): v for v, c in CODIGO_VEICULO.items()}


def normalizar_loja(valor) -> str | None:
    """Código da loja como texto de dígitos, ou None se o valor não for uma loja."""
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        loja = str(int(valor)) if valor >= 0 and valor == int(valor) else None
    else:
        m = _RE_LOJA.match(str(valor))
        loja = str(int(m.group(1))) if m else None
    return config.LOJAS_RENUMERADAS.get(loja, loja)


def normalizar_veiculo(valor) -> str | None:
    """Nome do veículo (um de VEICULOS) a partir de nome ou código, ou None."""
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        return _VEICULO_POR_CODIGO.get(str(int(valor)))
    texto = str(valor).strip().upper().rstrip(".").strip()
    if texto in VEICULOS:
        return texto
    return _VEICULO_POR_CODIGO.get(texto)


def _texto(celula) -> str:
    return celula.upper() if isinstance(celula, str) else ""


def _colunas_entrega(linha) -> tuple[int, int] | None:
    """(primeira, última) coluna da primeira sequência contínua de ENTREGA, se houver
    uma coluna VEIC depois dela; senão None (a linha não é cabeçalho de carros)."""
    cols = [j for j, c in enumerate(linha) if "ENTREGA" in _texto(c)]
    if not cols:
        return None
    fim = cols[0]
    for j in cols[1:]:
        if j != fim + 1:
            break
        fim = j
    if not any("VEIC" in _texto(c) for c in linha[fim + 1:]):
        return None
    return cols[0], fim


_MARCAS_TITULO_PENDENCIA = ("PENDÊNCIA", "PENDENCIA")
_MARCAS_LINHA_PENDENCIA = ("PRECIS", "FALTA", "GERAR MAIS", "NECESSIDADE")


def _e_linha_pendencia(linha) -> bool:
    """Linha de grupo que não embarcou ("Precisa gerar mais 6 tons", "Precisamos de ...",
    "falta peso", "Necessidade de 20 Tons")."""
    return any(m in _texto(c) for c in linha for m in _MARCAS_LINHA_PENDENCIA)


def _e_titulo_pendencias(celula) -> bool:
    """Título do bloco de pendências ("PENDÊNCIAS (FALTA PESO)"); uma loja anotada como
    "18- Pendencia de ontem" é a loja 18, não título."""
    return normalizar_loja(celula) is None and any(m in _texto(celula) for m in _MARCAS_TITULO_PENDENCIA)


def _ler_carros(linhas: list, regiao: str) -> list[CarroHistorico]:
    """Lê os carros de todos os blocos de cabeçalho da área esquerda da aba; as tabelas
    à direita (primeira ENTREGA em coluna mais à direita) são ignoradas. Um bloco termina no
    título de pendências (texto com PENDÊNCIA na 1ª coluna de entrega que não é código de loja,
    como o exportador grava) e linhas com texto de pendência (PRECIS / FALTA / GERAR MAIS /
    NECESSIDADE) são puladas: são grupos que
    não embarcaram e não podem ensinar pares nem faixas de peso."""
    cabecalhos = {i: r for i, l in enumerate(linhas) if (r := _colunas_entrega(l))}
    if not cabecalhos:
        return []
    esquerda = min(ini for ini, _ in cabecalhos.values())
    carros = []
    for i, (ini, fim) in cabecalhos.items():
        if ini != esquerda:
            continue
        col_veic = next(j for j in range(fim + 1, len(linhas[i])) if "VEIC" in _texto(linhas[i][j]))
        for linha in linhas[i + 1:]:
            outro = _colunas_entrega(linha)
            if outro and outro[0] == esquerda:
                break
            if ini < len(linha) and _e_titulo_pendencias(linha[ini]):
                break
            if _e_linha_pendencia(linha):
                continue
            lojas = tuple(l for l in (normalizar_loja(c) for c in linha[ini:fim + 1]) if l)
            if lojas:
                veiculo = normalizar_veiculo(linha[col_veic]) if col_veic < len(linha) else None
                carros.append(CarroHistorico(regiao, lojas, veiculo))
    return carros


def _ler_pesos(linhas: list) -> tuple[dict[str, float], dict[str, str]]:
    pesos: dict[str, float] = {}
    geracao: dict[str, str] = {}
    cab = next((i for i, l in enumerate(linhas)
                if any(_texto(c).strip() == "LOJA" for c in l) and any("PESO" in _texto(c) for c in l)), None)
    if cab is None:
        return pesos, geracao
    head = linhas[cab]
    c_loja = next(j for j, c in enumerate(head) if _texto(c).strip() == "LOJA")
    c_peso = next(j for j, c in enumerate(head) if "PESO" in _texto(c))
    c_ger = next((j for j, c in enumerate(head) if "GERA" in _texto(c)), None)
    for linha in linhas[cab + 1:]:
        loja = normalizar_loja(linha[c_loja]) if c_loja < len(linha) else None
        if loja is None:
            continue
        peso = linha[c_peso] if c_peso < len(linha) else None
        if isinstance(peso, (int, float)) and not isinstance(peso, bool):
            pesos[loja] = pesos.get(loja, 0.0) + float(peso)
        ger = linha[c_ger] if c_ger is not None and c_ger < len(linha) else None
        if ger and loja not in geracao:
            geracao[loja] = str(ger).strip()
    return pesos, geracao


def ler_arquivo_historico(caminho: str) -> DiaHistorico:
    """Lê um arquivo diário de rotas (abas ROTA* e PESO*). Levanta ValueError sem aba ROTA."""
    wb = openpyxl.load_workbook(caminho, data_only=True, read_only=True)
    try:
        abas_rota: dict[str, list[str]] = {"CAPITAL": [], "INTERIOR": []}
        abas_peso: dict[str, list[str]] = {"CAPITAL": [], "INTERIOR": []}
        for nome in wb.sheetnames:
            nome_up = nome.upper()
            if nome_up.startswith("ROTA"):
                abas_rota["INTERIOR" if "INT" in nome_up else "CAPITAL"].append(nome)
            elif nome_up.startswith("PESO_CAP"):
                abas_peso["CAPITAL"].append(nome)
            elif nome_up.startswith("PESO") and "INT" in nome_up:
                abas_peso["INTERIOR"].append(nome)
        if not (abas_rota["CAPITAL"] or abas_rota["INTERIOR"]):
            raise ValueError(f"nenhuma aba ROTA reconhecida em {os.path.basename(caminho)}")

        def linhas_de(nome):
            return [list(r) for r in wb[nome].iter_rows(values_only=True)]

        carros: list[CarroHistorico] = []
        pesos: dict[str, dict[str, float]] = {}
        geracao: dict[str, dict[str, str]] = {}
        for regiao in ("CAPITAL", "INTERIOR"):
            for nome in abas_rota[regiao]:
                carros += _ler_carros(linhas_de(nome), regiao)
            pesos[regiao], geracao[regiao] = {}, {}
            for nome in abas_peso[regiao]:
                p, g = _ler_pesos(linhas_de(nome))
                for loja, peso in p.items():
                    pesos[regiao][loja] = pesos[regiao].get(loja, 0.0) + peso
                for loja, ger in g.items():
                    geracao[regiao].setdefault(loja, ger)
        return DiaHistorico(os.path.basename(caminho), carros, pesos, geracao)
    finally:
        wb.close()


class Historico:
    """Agregado de vários dias: frequência de pares, lojas com histórico e pesos de carros."""

    def __init__(self, dias: list[DiaHistorico]):
        self.dias = dias
        self._freq: Counter = Counter()
        self._freq_carreta: Counter = Counter()
        self._com_historico: set[tuple[str, str]] = set()
        self._pesos: dict[tuple[str, str], list[float]] = {}
        for dia in dias:
            for regiao in REGIOES:
                self._agregar_regiao(dia, regiao)

    def _agregar_regiao(self, dia: DiaHistorico, regiao: str) -> None:
        carros = [c for c in dia.carros if c.regiao == regiao]
        uso = Counter(loja for c in carros for loja in set(c.lojas))
        pesos_dia = dia.pesos.get(regiao, {})
        for carro in carros:
            lojas = sorted(set(carro.lojas))
            for a, b in combinations(lojas, 2):
                self._freq[(regiao, a, b)] += 1
                if carro.veiculo == "CARRETA":
                    self._freq_carreta[(regiao, a, b)] += 1
            if len(lojas) > 1:
                self._com_historico.update((regiao, loja) for loja in lojas)
            if carro.veiculo and all(l in pesos_dia and uso[l] == 1 for l in lojas):
                self._pesos.setdefault((regiao, carro.veiculo), []).append(sum(pesos_dia[l] for l in lojas))

    def freq(self, regiao: str, a: str, b: str) -> int:
        return self._freq[(regiao, *sorted((a, b)))]

    def freq_carreta(self, regiao: str, a: str, b: str) -> int:
        return self._freq_carreta[(regiao, *sorted((a, b)))]

    def tem_historico(self, regiao: str, loja: str) -> bool:
        return (regiao, loja) in self._com_historico

    def pesos_carros(self, regiao: str, veiculo: str) -> list[float]:
        return list(self._pesos.get((regiao, veiculo), []))


_RE_DATA_ARQUIVO = re.compile(r"(\d{1,2})[-_ ]+(\d{1,2})")


def data_do_arquivo(nome: str, hoje: datetime.date | None = None) -> datetime.date | None:
    """Data do nome 'Rotas dia DD-MM ...', ou None. O ano não está no nome: meses maiores que
    o mês de `hoje` são do ano anterior (em janeiro, '15-12' é de dezembro passado)."""
    m = _RE_DATA_ARQUIVO.search(nome)
    if not m:
        return None
    hoje = hoje or datetime.date.today()
    dia, mes = int(m.group(1)), int(m.group(2))
    ano = hoje.year - 1 if mes > hoje.month else hoje.year
    try:
        return datetime.date(ano, mes, dia)
    except ValueError:
        return None


def assinatura_dia(dia: DiaHistorico) -> tuple:
    """Assinatura do conteúdo do dia (carros e pesos), independente do nome do arquivo."""
    carros = tuple(sorted((c.regiao, tuple(c.lojas), c.veiculo or "") for c in dia.carros))
    pesos = tuple(sorted((r, l, round(float(p), 6)) for r, d in dia.pesos.items() for l, p in d.items()))
    return carros, pesos


def _sem_gemeos(dias: list[DiaHistorico]) -> list[DiaHistorico]:
    """Um dia por conteúdo: o operador copia o arquivo de ontem antes de editar, e a cópia não
    pode contar o mesmo carro duas vezes. Fica o arquivo de data mais recente no nome."""
    hoje = datetime.date.today()
    ordem = sorted(dias, key=lambda d: (data_do_arquivo(d.arquivo, hoje) or datetime.date.min, d.arquivo))
    unicos: dict[tuple, DiaHistorico] = {}
    for d in ordem:
        sig = assinatura_dia(d)
        if sig in unicos:
            print(f"[AVISO] Dias com conteúdo idêntico: {unicos[sig].arquivo.strip()} = {d.arquivo.strip()}")
        unicos[sig] = d
    manter = {id(d) for d in unicos.values()}
    return [d for d in dias if id(d) in manter]


def _arquivo_ignorado(nome: str) -> bool:
    baixo = nome.lower()
    return nome.startswith("~$") or "copia" in baixo or "cópia" in baixo or "teste" in baixo


VERSAO_CACHE = 4      # mude ao alterar a leitura dos arquivos: força reler tudo


def _ler_cache(caminho: str | None) -> dict:
    """Entradas por arquivo do cache; versão ausente/diferente ou arquivo ilegível = cache vazio."""
    if not caminho or not os.path.exists(caminho):
        return {}
    try:
        with open(caminho, encoding="utf-8") as f:
            dados = json.load(f)
    except (OSError, ValueError):
        return {}
    if not isinstance(dados, dict) or dados.get("versao") != VERSAO_CACHE:
        return {}
    arquivos = dados.get("arquivos")
    return arquivos if isinstance(arquivos, dict) else {}


def _gravar_cache(caminho: str, arquivos: dict) -> None:
    try:
        with open(caminho, "w", encoding="utf-8") as f:
            json.dump({"versao": VERSAO_CACHE, "arquivos": arquivos}, f, ensure_ascii=False)
    except OSError as erro:
        print(f"[AVISO] Não foi possível gravar o cache do histórico em '{caminho}' ({erro}); seguindo sem ele.")


def _dia_de_json(d: dict) -> DiaHistorico:
    carros = [CarroHistorico(c["regiao"], tuple(c["lojas"]), c["veiculo"]) for c in d["carros"]]
    return DiaHistorico(d["arquivo"], carros, d["pesos"], d["geracao"])


def _dia_para_json(dia: DiaHistorico) -> dict:
    return {
        "arquivo": dia.arquivo,
        "carros": [{"regiao": c.regiao, "lojas": list(c.lojas), "veiculo": c.veiculo} for c in dia.carros],
        "pesos": dia.pesos,
        "geracao": dia.geracao,
    }


def _ler_dia(caminho: str) -> DiaHistorico:
    dia = ler_arquivo_historico(caminho)
    if not dia.carros:
        raise ValueError("nenhum carro reconhecido")
    return dia


def carregar_historico(pasta: str, caminho_cache: str | None, excluir: frozenset[str] = frozenset(),
                       ignorar_data: datetime.date | None = None) -> Historico:
    """Agrega os arquivos `pasta/*.xlsx` (sem recursão). O cache JSON evita reler arquivos
    cujo mtime e tamanho não mudaram. `excluir` recebe basenames a deixar de fora;
    `ignorar_data` deixa fora os arquivos cujo dia-mês no nome é essa data (o arquivo do
    próprio dia costuma ser uma cópia de ontem ainda em edição). Dias de conteúdo idêntico
    contam uma vez só (fica o de data mais recente)."""
    def fora(nome: str) -> bool:
        if nome in excluir:
            return True
        if ignorar_data is None:
            return False
        d = data_do_arquivo(nome, ignorar_data)
        return d is not None and (d.day, d.month) == (ignorar_data.day, ignorar_data.month)

    antigo = _ler_cache(caminho_cache)
    novo: dict[str, dict] = {}
    dias: list[DiaHistorico] = []
    nomes = sorted(os.listdir(pasta)) if os.path.isdir(pasta) else []
    for nome in nomes:
        caminho = os.path.join(pasta, nome)
        if not nome.lower().endswith(".xlsx") or _arquivo_ignorado(nome) or not os.path.isfile(caminho):
            continue
        stat = os.stat(caminho)
        entrada = antigo.get(nome)
        if isinstance(entrada, dict) and entrada.get("mtime") == stat.st_mtime and entrada.get("size") == stat.st_size:
            try:
                dia = _dia_de_json(entrada["dia"])
            except (KeyError, TypeError):
                entrada = None
        else:
            entrada = None
        if entrada is None:
            if fora(nome):
                continue
            try:
                dia = _ler_dia(caminho)
            except Exception as erro:
                print(f"[AVISO] Histórico ignorado: {nome} ({erro})")
                continue
            entrada = {"mtime": stat.st_mtime, "size": stat.st_size, "dia": _dia_para_json(dia)}
        novo[nome] = entrada
        if not fora(nome):
            dias.append(dia)
    if caminho_cache and novo != antigo:
        _gravar_cache(caminho_cache, novo)
    return Historico(_sem_gemeos(dias))


def calcular_faixas(hist: Historico) -> dict[str, list[Faixa]]:
    """Faixa de peso por (região, veículo): p5 a p95 dos carros históricos (BITRUCK: teto no
    máximo). Poucos carros usam FAIXAS_PADRAO; FAIXAS_MANUAIS vence tudo."""
    resultado: dict[str, list[Faixa]] = {}
    for regiao in REGIOES:
        faixas = []
        for veiculo in VEICULOS:
            if (regiao, veiculo) in config.FAIXAS_MANUAIS:
                minimo, maximo = config.FAIXAS_MANUAIS[(regiao, veiculo)]
            else:
                pesos = hist.pesos_carros(regiao, veiculo)
                if len(pesos) < config.MIN_CARROS_FAIXA:
                    minimo, maximo = config.FAIXAS_PADRAO[veiculo]
                else:
                    minimo = float(np.percentile(pesos, config.PERCENTIL_MIN))
                    maximo = float(max(pesos)) if veiculo == "BITRUCK" else float(np.percentile(pesos, config.PERCENTIL_MAX))
            faixas.append(Faixa(veiculo, minimo, maximo))
        resultado[regiao] = faixas
    return resultado
