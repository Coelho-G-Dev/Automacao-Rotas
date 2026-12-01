from dataclasses import dataclass


@dataclass(frozen=True)
class Faixa:
    veiculo: str
    minimo: float
    maximo: float


@dataclass
class CarroHistorico:
    regiao: str                 # "CAPITAL" | "INTERIOR"
    lojas: tuple[str, ...]      # códigos normalizados, na ordem de entrega
    veiculo: str | None         # um de VEICULOS ou None


@dataclass
class DiaHistorico:
    arquivo: str                               # basename
    carros: list[CarroHistorico]
    pesos: dict[str, dict[str, float]]         # regiao -> loja -> peso total na aba PESO
    geracao: dict[str, dict[str, str]]         # regiao -> loja -> "HOJE" | "SOBRA" | outro texto


@dataclass
class ItemCarga:
    filial: str
    nome: str                   # "11 - MATEUS SUPERMERCADOS ..." (texto do ERP)
    regiao: str                 # "CAPITAL" | "INTERIOR"
    corredor: str               # Rota Padrão do cadastro ("" se não houver)
    peso: float
    peso_hoje: float            # HOJE + URGENTE quando a loja tem HOJE; 0 se não tem HOJE
    peso_urgente: float
    peso_aereo: float
    peso_encarte: float
    qtd_itens: int
    quantidade: float
    parte: str = "AMBOS"        # "AMBOS" | "PICK" | "AEREO"

    @property
    def tem_hoje(self) -> bool:
        return self.peso_hoje > 0


@dataclass
class Carro:
    regiao: str
    veiculo: str
    itens: list[ItemCarga]
    observacao: str = ""

    @property
    def peso(self) -> float:
        return sum(i.peso for i in self.itens)

    @property
    def separacao(self) -> str:
        partes = [i.parte for i in self.itens]
        if partes and all(p == "AEREO" for p in partes):
            return "RETIRADA"
        if "PICK" in partes and "AMBOS" not in partes:
            return "SEPARAÇÃO"
        return "AMBOS"


@dataclass
class Pendencia:
    regiao: str
    itens: list[ItemCarga]
    veiculo_alvo: str | None
    faltam_kg: float
    motivo: str


@dataclass
class ResultadoDia:
    carros: list[Carro]
    pendencias: list[Pendencia]
    nao_alocados: list[ItemCarga]     # SOBRA/complementos que não embarcaram
