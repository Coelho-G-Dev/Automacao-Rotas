"""Montagem dos carros do dia: âncora de HOJE completada por parceiras históricas até o peso
fechar a faixa de um veículo permitido (spec 6.3–6.4)."""
from dataclasses import replace
from itertools import combinations

from roteirizacao import config
from roteirizacao.combinacoes import Regras
from roteirizacao.config import VEICULOS
from roteirizacao.modelos import Carro, Faixa, ItemCarga, Pendencia, ResultadoDia
from roteirizacao.restricoes import obter_restricoes_loja

ORDEM_REGIOES = ("CAPITAL", "INTERIOR")
MAX_CANDIDATOS = 8
SEM_RESTRICAO = "Sem restrição"
SUFIXO_SEM_HISTORICO = " (loja sem histórico de combinação)"


def dividir_pick_aereo(item: ItemCarga) -> tuple[ItemCarga, ItemCarga]:
    """Separa a loja em (AÉREO, PICK). O AÉREO fica com peso=peso_aereo e o PICK com o resto;
    peso_hoje, peso_urgente, peso_encarte, qtd_itens e quantidade seguem a proporção do peso."""
    def parte_aereo(valor: float) -> float:
        return valor * item.peso_aereo / item.peso if item.peso else 0.0

    qtd_aereo = round(parte_aereo(item.qtd_itens))
    aereo = replace(item, parte="AEREO", peso=item.peso_aereo, peso_aereo=item.peso_aereo,
                    peso_hoje=parte_aereo(item.peso_hoje), peso_urgente=parte_aereo(item.peso_urgente),
                    peso_encarte=parte_aereo(item.peso_encarte), qtd_itens=qtd_aereo,
                    quantidade=parte_aereo(item.quantidade))
    pick = replace(item, parte="PICK", peso=item.peso - aereo.peso, peso_aereo=0.0,
                   peso_hoje=item.peso_hoje - aereo.peso_hoje,
                   peso_urgente=item.peso_urgente - aereo.peso_urgente,
                   peso_encarte=item.peso_encarte - aereo.peso_encarte,
                   qtd_itens=item.qtd_itens - qtd_aereo, quantidade=item.quantidade - aereo.quantidade)
    return aereo, pick


def _ordem_ancora(i: ItemCarga):
    return (-i.peso_hoje, i.filial, i.parte)


def _assinatura(grupo: list[ItemCarga]) -> tuple:
    return tuple(sorted((i.filial, i.parte) for i in grupo))


class _MontagemRegiao:
    def __init__(self, regiao: str, itens: list[ItemCarga], regras: Regras):
        self.regiao = regiao
        self.regras = regras
        self.originais = list(itens)
        self.livres = list(itens)
        self.faixas = {f.veiculo: f for f in regras.faixas.get(regiao, [])}
        self.carros: list[Carro] = []
        self.pendencias: list[Pendencia] = []

    # ---- utilidades -------------------------------------------------------------------------
    def _livre(self, item: ItemCarga) -> bool:
        return any(x is item for x in self.livres)

    def _consumir(self, grupo: list[ItemCarga]) -> None:
        ids = {id(i) for i in grupo}
        self.livres = [x for x in self.livres if id(x) not in ids]

    def _faixas_permitidas(self, grupo: list[ItemCarga]) -> list[Faixa]:
        return [self.faixas[v] for v in self.regras.veiculos_permitidos(self.regiao, grupo) if v in self.faixas]

    def _fecham(self, grupo: list[ItemCarga]) -> list[str]:
        return self.regras.veiculos_que_fecham(self.regiao, grupo)

    def _candidatos(self, ancora: ItemCarga, pool: list[ItemCarga]) -> list[ItemCarga]:
        cands = [c for c in pool if c is not ancora and c.parte != "AEREO"
                 and self.regras.par_permitido(self.regiao, ancora, c)]
        cands.sort(key=lambda c: (-self.regras.freq_grupo(self.regiao, [ancora, c]), -c.peso, c.filial, c.parte))
        return cands[:MAX_CANDIDATOS]

    def _grupos(self, ancora: ItemCarga, cands: list[ItemCarga]):
        for k in range(min(3, len(cands)) + 1):
            for sub in combinations(cands, k):
                grupo = [ancora, *sub]
                if self.regras.grupo_permitido(self.regiao, grupo):
                    yield grupo

    # ---- carros -----------------------------------------------------------------------------
    def _melhor_fechado(self, ancora, peso_chave, piso: float = 0.0):
        melhor = None
        for grupo in self._grupos(ancora, self._candidatos(ancora, self.livres)):
            fecham = self._fecham(grupo)
            if not fecham or sum(i.peso for i in grupo) < piso:
                continue
            # desempate após o peso-chave: URGENTE preferido sobre NO PRAZO/SOBRA (spec 6.4.1)
            chave = (-sum(peso_chave(i) for i in grupo), -sum(i.peso_urgente for i in grupo),
                     -self.regras.freq_grupo(self.regiao, grupo),
                     VEICULOS.index(fecham[0]), len(grupo), _assinatura(grupo))
            if melhor is None or chave < melhor[0]:
                melhor = (chave, grupo, fecham[0])
        return None if melhor is None else (melhor[1], melhor[2])

    def _observacao(self, itens: list[ItemCarga]) -> str:
        partes = [f"{i.parte} DA {i.filial}" for i in itens if i.parte in ("AEREO", "PICK")]
        encarte = sum(i.peso_encarte for i in itens)
        if encarte > 0:
            partes.append(f"Encarte: {encarte:.0f} kg")
        for filial in dict.fromkeys(i.filial for i in itens):
            descricao = obter_restricoes_loja(filial, self.regras.base_enderecos)["descricao"]
            if descricao != SEM_RESTRICAO:
                partes.append(f"Loja {filial}: {descricao}")
        return " | ".join(partes)

    def _criar_carro(self, grupo: list[ItemCarga], veiculo: str) -> None:
        self._consumir(grupo)
        self.carros.append(Carro(self.regiao, veiculo, list(grupo), self._observacao(grupo)))

    def _rodada_ancoras(self) -> list[ItemCarga]:
        """Monta um carro para cada âncora de HOJE livre; devolve as que não fecharam."""
        sem_carro = []
        for ancora in sorted((i for i in self.livres if i.tem_hoje), key=_ordem_ancora):
            if not self._livre(ancora):
                continue
            achado = self._melhor_fechado(ancora, lambda i: i.peso_hoje)
            if achado:
                self._criar_carro(*achado)
            else:
                sem_carro.append(ancora)
        return sem_carro

    # ---- divisão PICK / AÉREO -----------------------------------------------------------------
    def _dividir_se_aereo_fecha(self, item: ItemCarga) -> ItemCarga | None:
        """Se o AÉREO fecha sozinho um veículo, ele sai já em carro próprio (RETIRADA, menor
        veículo que fecha) e o PICK toma o lugar da loja entre os livres. Devolve o PICK."""
        if item.parte != "AMBOS" or item.peso_aereo <= 0 or item.peso_aereo >= item.peso:
            return None
        aereo, pick = dividir_pick_aereo(item)
        fecham = self._fecham([aereo])
        if not fecham:
            return None
        pos = next(k for k, x in enumerate(self.livres) if x is item)
        self.livres[pos] = pick
        self.carros.append(Carro(self.regiao, fecham[0], [aereo], self._observacao([aereo])))
        return pick

    def _segunda_chance(self, sem_carro: list[ItemCarga]) -> None:
        """Âncora sem carro cujo AÉREO fecha sozinho: divide e monta só o PICK como âncora."""
        for ancora in sem_carro:
            if not self._livre(ancora):
                continue
            pick = self._dividir_se_aereo_fecha(ancora)
            if pick is not None:
                achado = self._melhor_fechado(pick, lambda i: i.peso_hoje)
                if achado:
                    self._criar_carro(*achado)

    def _pendencia_excede(self, item: ItemCarga, faixas: list[Faixa]) -> None:
        maior = faixas[-1]
        self._consumir([item])
        self.pendencias.append(Pendencia(
            self.regiao, [item], maior.veiculo, 0.0,
            f"Excede o teto do {maior.veiculo} em {item.peso - maior.maximo:.0f} kg - dividir manualmente"))

    def _divisao_obrigatoria(self) -> None:
        """Loja de HOJE acima do teto do maior veículo permitido: divide se o AÉREO fecha sozinho;
        senão vira pendência para dividir à mão. Loja num buraco entre faixas não entra aqui:
        primeiro tenta parceiras, e só depois a segunda chance divide (spec 6.3)."""
        for item in sorted((i for i in self.livres if i.tem_hoje), key=_ordem_ancora):
            faixas = self._faixas_permitidas([item])
            if not faixas or item.peso <= faixas[-1].maximo:
                continue
            if self._dividir_se_aereo_fecha(item) is None:
                self._pendencia_excede(item, faixas)

    # ---- pendências ---------------------------------------------------------------------------
    def _sem_parceiro(self, ancora: ItemCarga) -> bool:
        return not any(self.regras.par_permitido(self.regiao, ancora, o) for o in self.originais if o is not ancora)

    def _pendencias(self) -> None:
        """Para cada âncora de HOJE ainda livre, com os mesmos candidatos da rodada de âncoras
        (os livres mudaram, então primeiro tenta de novo fechar um carro); se não fechar, o grupo
        só de HOJE mais pesado abaixo do teto vira pendência."""
        for ancora in sorted((i for i in self.livres if i.tem_hoje), key=_ordem_ancora):
            if not self._livre(ancora):
                continue
            achado = self._melhor_fechado(ancora, lambda i: i.peso_hoje)
            if achado:
                self._criar_carro(*achado)
                continue
            cands = [c for c in self._candidatos(ancora, self.livres) if c.tem_hoje]
            melhor = None
            for grupo in self._grupos(ancora, cands):
                faixas = self._faixas_permitidas(grupo)
                peso = sum(i.peso for i in grupo)
                if not faixas or peso > faixas[-1].maximo:
                    continue
                chave = (-peso, -self.regras.freq_grupo(self.regiao, grupo), len(grupo), _assinatura(grupo))
                if melhor is None or chave < melhor[0]:
                    melhor = (chave, grupo, faixas, peso)
            if melhor is None:
                faixas = self._faixas_permitidas([ancora])
                if faixas:
                    self._pendencia_excede(ancora, faixas)
                else:
                    self._consumir([ancora])
                    self.pendencias.append(Pendencia(self.regiao, [ancora], None, 0.0,
                                                     "Nenhum veículo permitido para a loja tem faixa de peso"))
                continue
            _, grupo, faixas, peso = melhor
            # Sempre existe: o grupo não fecha (é um dos que _melhor_fechado acabou de testar) e
            # peso <= teto do maior; se todo mínimo fosse <= peso, a faixa do maior conteria o peso.
            alvo = next(f for f in faixas if f.minimo > peso)
            faltam = alvo.minimo - peso
            motivo = f"Precisamos de {faltam / 1000:.1f} tons para bater peso de {alvo.veiculo}"
            if self.regiao == "CAPITAL" and self._sem_parceiro(ancora):
                motivo += SUFIXO_SEM_HISTORICO
            self._consumir(grupo)
            self.pendencias.append(Pendencia(self.regiao, list(grupo), alvo.veiculo, faltam, motivo))

    # ---- só SOBRA -----------------------------------------------------------------------------
    def _carros_so_sobra(self) -> None:
        for ancora in sorted(self.livres, key=lambda i: (-i.peso, i.filial, i.parte)):
            if not self._livre(ancora):
                continue
            achado = self._melhor_fechado(ancora, lambda i: i.peso, piso=config.PISO_SO_SOBRA)
            if achado:
                self._criar_carro(*achado)

    def montar(self) -> None:
        self._divisao_obrigatoria()                                   # 1) divisão obrigatória
        sem_carro = self._rodada_ancoras()                            #    âncoras de HOJE
        self._segunda_chance(sem_carro)                               # 2) segunda chance
        self._pendencias()                                            # 3) pendências
        self._carros_so_sobra()                                       # 4) carros só de SOBRA


def montar_dia(itens: list[ItemCarga], regras: Regras) -> ResultadoDia:
    """Monta os carros de cada região (Capital, depois Interior). O que é de HOJE e não fecha
    vira pendência; complementos (SOBRA, só URGENTE/PRAZO) que não embarcam vão para nao_alocados."""
    regioes = list(ORDEM_REGIOES) + sorted({i.regiao for i in itens} - set(ORDEM_REGIOES))
    carros, pendencias, nao_alocados = [], [], []
    for regiao in regioes:
        da_regiao = sorted((i for i in itens if i.regiao == regiao), key=lambda i: (i.filial, i.parte))
        if not da_regiao:
            continue
        m = _MontagemRegiao(regiao, da_regiao, regras)
        m.montar()
        carros += m.carros
        pendencias += m.pendencias
        nao_alocados += m.livres
    nao_alocados.sort(key=lambda i: (-i.peso, i.filial, i.parte))
    return ResultadoDia(carros, pendencias, nao_alocados)
