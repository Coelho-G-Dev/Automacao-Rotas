CAPACIDADE_CARRETA = 28000

LOJAS_TOCO_CIMA = {"451", "454", "457", "459", "435", "434", "461"}


def obter_restricoes_loja(filial_cod, base_enderecos: dict = None) -> dict:
    f_str = str(filial_cod).strip()
    if " " in f_str:
        f_str = f_str.split()[0]
        
    try:
        f_int = int(float(f_str))
    except (ValueError, TypeError):
        f_int = None
        
    restr_cad = None
    uf_cad = ""
    nome_cad = ""
    rota_cad = ""
    if base_enderecos and f_str in base_enderecos:
        info = base_enderecos[f_str]
        restr_cad = info.get("Restrição Veículo")
        uf_cad = str(info.get("UF", "")).strip().upper()
        nome_cad = str(info.get("Nome Loja", "")).strip().upper()
        rota_cad = str(info.get("Rota Padrão", "")).strip().upper()

    eh_ceara = (
        uf_cad == "CE"
        or "TRANSFERÊNCIA" in rota_cad or "TRANSFERENCIA" in rota_cad or "CEARÁ" in rota_cad or "CEARA" in rota_cad
        or (restr_cad and "SOMENTE CARRETA" in restr_cad.upper())
        or any(k in nome_cad for k in [" - CE", "-CE", " (CE)", " / CE", "/CE", " CE ", "CEARÁ", "CEARA"])
        or nome_cad.endswith(" CE")
        or (restr_cad and "CE" in restr_cad.upper())
    )
    if eh_ceara:
        return {
            "veiculos_permitidos": ["Carreta"],
            "veiculos_proibidos": ["3/4", "Toco", "Truck", "Bitruck"],
            "capacidade_maxima": CAPACIDADE_CARRETA,
            "descricao": "Somente Carreta"
        }

    if f_int in (411, 418) or (restr_cad and "SOMENTE 3/4" in restr_cad.upper()):
        return {
            "veiculos_permitidos": ["3/4"],
            "veiculos_proibidos": ["Toco", "Truck", "Bitruck", "Carreta"],
            "capacidade_maxima": 6000,
            "descricao": "Somente 3/4"
        }

    if f_int == 560 or (restr_cad and "SOMENTE TOCO" in restr_cad.upper()):
        return {
            "veiculos_permitidos": ["3/4", "Toco"],
            "veiculos_proibidos": ["Truck", "Bitruck", "Carreta"],
            "capacidade_maxima": 10500,
            "descricao": "Somente Toco"
        }

    if f_str in LOJAS_TOCO_CIMA or (f_int is not None and f_int in {451, 454, 457, 459, 435, 434, 461}) or (restr_cad and "TOCO PARA CIMA" in restr_cad.upper()):
        return {
            "veiculos_permitidos": ["Toco", "Truck", "Bitruck", "Carreta"],
            "veiculos_proibidos": ["3/4"],
            "capacidade_maxima": CAPACIDADE_CARRETA,
            "descricao": "De Toco para cima"
        }

    if (f_int is not None and ((400 <= f_int < 500) or f_int in (27, 415))) or (restr_cad and "NÃO ENTRA BITRUCK" in restr_cad.upper().replace("NAO", "NÃO")):
        return {
            "veiculos_permitidos": ["3/4", "Toco", "Truck", "Carreta"],
            "veiculos_proibidos": ["Bitruck"],
            "capacidade_maxima": CAPACIDADE_CARRETA,
            "descricao": "Não entra Bitruck"
        }

    return {
        "veiculos_permitidos": ["3/4", "Toco", "Truck", "Bitruck", "Carreta"],
        "veiculos_proibidos": [],
        "capacidade_maxima": CAPACIDADE_CARRETA,
        "descricao": "Sem restrição"
    }
