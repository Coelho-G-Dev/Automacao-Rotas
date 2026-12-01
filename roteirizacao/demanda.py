import pandas as pd

from roteirizacao.modelos import ItemCarga


def _soma(grp: pd.DataFrame, col: str) -> float:
    if col not in grp.columns:
        return 0.0
    return float(pd.to_numeric(grp[col], errors="coerce").fillna(0).sum())


def _corredor(base_enderecos: dict, filial: str) -> str:
    info = (base_enderecos or {}).get(filial) or {}
    valor = str(info.get("Rota Padrão", "")).strip()
    return "" if valor in ("", "nan", "None") else valor


def _peso_aereo(grp: pd.DataFrame, peso_linha: pd.Series, peso: float) -> float:
    """PESQUISA = RETIRADA entra na regra do AÉREO; REPOSICAO (e o resto) na regra do PICK.
    Sem a coluna PESQUISA, usa PESO_AEREO."""
    if "PESQUISA" in grp.columns:
        retirada = grp["PESQUISA"].astype(str).str.strip().str.upper().str.startswith("RETIRADA")
        return float(peso_linha[retirada].sum())
    return min(_soma(grp, "PESO_AEREO"), peso)


def construir_itens(df_frios: pd.DataFrame, base_enderecos: dict) -> list[ItemCarga]:
    """Converte o ERP em um ItemCarga por filial."""
    itens: list[ItemCarga] = []
    if df_frios is None or df_frios.empty:
        return itens
    for filial, grp in df_frios.groupby(df_frios["FILIAL_PADRAO"].astype(str), sort=False):
        peso_linha = pd.to_numeric(grp["PESOBRUTO"], errors="coerce").fillna(0)
        dias = grp["DIAS_CARREGAMENTO"].astype(str)
        p_hoje = float(peso_linha[dias.str.contains("01-DE HOJE|HOJE", case=False, na=False)].sum())
        p_urg = float(peso_linha[dias.str.contains("03-URGENTE|URGENTE", case=False, na=False)].sum())
        peso = float(peso_linha.sum())

        peso_aereo = _peso_aereo(grp, peso_linha, peso)
        if "Aniversario.ENCARTE" in grp.columns:
            enc = grp["Aniversario.ENCARTE"].notna() & (grp["Aniversario.ENCARTE"].astype(str).str.strip() != "")
            peso_encarte = float(peso_linha[enc].sum())
        else:
            peso_encarte = 0.0

        regiao_erp = str(grp["REGIAO_PADRAO"].iloc[0]).upper()
        itens.append(ItemCarga(
            filial=filial,
            nome=str(grp["CLIENTE_PADRAO"].iloc[0]),
            regiao="CAPITAL" if "CAPITAL" in regiao_erp else "INTERIOR",
            corredor=_corredor(base_enderecos, filial),
            peso=peso,
            peso_hoje=(p_hoje + p_urg) if p_hoje > 0 else 0.0,
            peso_urgente=p_urg,
            peso_aereo=peso_aereo,
            peso_encarte=peso_encarte,
            qtd_itens=int(_soma(grp, "QTDITENS")),
            quantidade=_soma(grp, "QUANTIDADE"),
        ))
    itens.sort(key=lambda i: (i.regiao, -i.peso, i.filial))
    return itens
