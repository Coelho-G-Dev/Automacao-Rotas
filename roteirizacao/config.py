VEICULOS = ("3/4", "TOCO", "TRUCK", "BITRUCK", "CARRETA")
CODIGO_VEICULO = {"3/4": 1, "TOCO": 2, "TRUCK": 3, "BITRUCK": 4, "CARRETA": 5}

MAX_PARADAS = 4
MIN_FREQ_PAR = 2
PISO_SO_SOBRA = 12000

PERCENTIL_MIN = 5
PERCENTIL_MAX = 95

BLOQUEIOS_INICIAIS = [("34", "30", "Renascença x Bacanga - rota irreal")]

FAIXAS_MANUAIS: dict = {}

MIN_CARROS_FAIXA = 8
FAIXAS_PADRAO = {
    "3/4": (5000, 6100),
    "TOCO": (8000, 9100),
    "TRUCK": (12000, 14100),
    "BITRUCK": (15500, 16100),
    "CARRETA": (24000, 28100),
}


# Lojas que mudaram de número: número antigo -> número novo. O histórico e o relatório
# do ERP passam a usar o número novo, para as combinações antigas continuarem valendo.
# A 418 está em mudança: acrescente "418": "<novo>" quando o número sair.
LOJAS_RENUMERADAS = {"410": "487", "412": "482", "408": "484", "409": "486"}
