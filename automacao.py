import os
import sys
import warnings
import zipfile
from collections import Counter
from datetime import date

import pandas as pd
import openpyxl

if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
if sys.stderr and hasattr(sys.stderr, "reconfigure"):
    try:
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
warnings.filterwarnings("ignore", message="Unknown extension", category=UserWarning)

DIRETORIO_BASE = os.path.dirname(os.path.abspath(__file__))
ARQUIVO_ENTRADA_PADRAO = os.path.join(DIRETORIO_BASE, "Acomp_EvoluSep.xlsx")
ARQUIVO_ENDERECOS_PADRAO = os.path.join(DIRETORIO_BASE, "Cadastro_Lojas_Enderecos.xlsx")
PASTA_ROTAS_PADRAO = os.path.join(DIRETORIO_BASE, "Rotas")
ARQUIVO_MODELO_PADRAO = os.path.join(DIRETORIO_BASE, "Modelo_Rotas.xlsx")
ARQUIVO_BLOQUEIOS_PADRAO = os.path.join(DIRETORIO_BASE, "Bloqueios_Combinacao.xlsx")
ARQUIVO_CACHE_PADRAO = os.path.join(DIRETORIO_BASE, "historico_cache.json")

IGNORAR_LOJAS_4_DIGITOS = True

from roteirizacao.restricoes import obter_restricoes_loja, CAPACIDADE_CARRETA, LOJAS_TOCO_CIMA
from roteirizacao.historico import carregar_historico, calcular_faixas
from roteirizacao.combinacoes import carregar_bloqueios, Regras
from roteirizacao.demanda import construir_itens
from roteirizacao.config import LOJAS_RENUMERADAS
from roteirizacao.montagem import montar_dia
from roteirizacao.exportar import exportar_dia

SETORES_ALVO = ["CONGELADOS", "RESFRIADOS"]
ROTAS_INVALIDAS = {"", "NAN", "NONE", "NULL", "NAO CONFIGURADO", "NÃO CONFIGURADO", "SEM ROTA"}

def formatar_codigo_filial(val) -> str:
    if pd.isna(val):
        return ""
    try:
        f = float(val)
        if f.is_integer():
            codigo = str(int(f))
            return LOJAS_RENUMERADAS.get(codigo, codigo)
        return str(f)
    except (ValueError, TypeError):
        return str(val).strip()

def normalizar_nome_rota(rota_raw) -> str:
    if pd.isna(rota_raw):
        return ""
    
    rota_str = str(rota_raw).strip()
    
    if "ROTA" in rota_str.upper() and "/" in rota_str:
        parte_rota = rota_str.split("/")[0].strip()
        return normalizar_nome_rota(parte_rota)
        
    if rota_str.upper() == "ALL" or "ROTA ALL" in rota_str.upper():
        return "Rota All"
        
    try:
        f = float(rota_raw)
        if f.is_integer():
            rota_raw = int(f)
    except (ValueError, TypeError):
        pass
        
    rota_str = str(rota_raw).strip()
    if not rota_str.lower().startswith("rota"):
        return f"Rota {rota_str}"
    return rota_str


def encontrar_coluna(colunas, prioridades):
    colunas_lista = [str(c).strip() for c in colunas]
    colunas_upper = {c.upper(): c for c in colunas_lista}
    
    for termo in prioridades:
        t_upper = termo.upper()
        if t_upper in colunas_upper:
            return colunas_upper[t_upper]
            
    for termo in prioridades:
        t_upper = termo.upper()
        for col_upper, col_orig in colunas_upper.items():
            if col_upper.endswith(f".{t_upper}") or col_upper == t_upper:
                return col_orig

    for termo in prioridades:
        t_upper = termo.upper()
        for col_upper, col_orig in colunas_upper.items():
            if t_upper in col_upper:
                return col_orig
                
    return None

def inferir_dados_localizacao(cliente_str: str, regiao: str):
    c = str(cliente_str).upper()
    cidade = "São Luís" if regiao == "CAPITAL" else "Interior"
    uf = "MA"
    bairro = ""
    
    if any(k in c for k in [
        "MARACANAU", "HENRIQUE JORGE", "MARANGUAPE", "CANINDE", "ARACATI", 
        "ZE WALTER", "CAUCAIA", "MESSEJANA", "TIANGUA", "SOBRAL", "ITAPIPOCA", 
        "CRATEUS", "QUIXERAMOBIM", "JUAZEIRO", "RUSSAS", "FORTALEZA",
        " - CE", "-CE", " (CE)", " / CE", "/CE", " CE ", "CEARÁ", "CEARA"
    ]) or c.endswith(" CE"):
        uf = "CE"
        if "MARACANAU" in c: cidade = "Maracanaú"; bairro = "Centro"
        elif "HENRIQUE JORGE" in c: cidade = "Fortaleza"; bairro = "Henrique Jorge"
        elif "MARANGUAPE" in c: cidade = "Maranguape"; bairro = "Centro"
        elif "CANINDE" in c: cidade = "Canindé"; bairro = "Centro"
        elif "ARACATI" in c: cidade = "Aracati"; bairro = "Centro"
        elif "ZE WALTER" in c: cidade = "Fortaleza"; bairro = "Prefeito José Walter"
        elif "CAUCAIA" in c: cidade = "Caucaia"; bairro = "Centro"
        elif "MESSEJANA" in c: cidade = "Fortaleza"; bairro = "Messejana"
        elif "TIANGUA" in c: cidade = "Tianguá"; bairro = "Centro"
        elif "SOBRAL" in c: cidade = "Sobral"; bairro = "Centro"
        elif "ITAPIPOCA" in c: cidade = "Itapipoca"; bairro = "Centro"
        elif "CRATEUS" in c: cidade = "Crateús"; bairro = "Centro"
        elif "QUIXERAMOBIM" in c: cidade = "Quixeramobim"; bairro = "Centro"
        elif "JUAZEIRO" in c: cidade = "Juazeiro do Norte"; bairro = "Centro"
        elif "RUSSAS" in c: cidade = "Russas"; bairro = "Centro"
        elif "FORTALEZA" in c: cidade = "Fortaleza"; bairro = "Centro"
        else: cidade = "Fortaleza"; bairro = "Centro"
    elif any(k in c for k in ["PIRIPIRI", "TERESINA", "TIMON"]):
        if "PIRIPIRI" in c: cidade = "Piripiri"; uf = "PI"; bairro = "Centro"
        elif "TERESINA" in c: cidade = "Teresina"; uf = "PI"; bairro = "Uruguai / Novafapi"
        elif "TIMON" in c: cidade = "Timon"; uf = "MA"; bairro = "Alvorada"
    else:

        if "CHAPADINHA" in c: cidade = "Chapadinha"; bairro = "Centro"
        elif "PINHEIRO" in c: cidade = "Pinheiro"; bairro = "Centro"
        elif "CODO" in c: cidade = "Codó"; bairro = "Centro"
        elif "SAO MATEUS" in c: cidade = "São Mateus do Maranhão"; bairro = "Centro"
        elif "ROSARIO" in c: cidade = "Rosário"; bairro = "Centro"
        elif "CAXIAS" in c: cidade = "Caxias"; bairro = "Centro"
        elif "ARARI" in c: cidade = "Arari"; bairro = "Centro"
        elif "VIANA" in c: cidade = "Viana"; bairro = "Centro"
        elif "BARREIRINHAS" in c: cidade = "Barreirinhas"; bairro = "Centro"
        elif "TUTOIA" in c: cidade = "Tutóia"; bairro = "Centro"
        elif "SAO BENTO" in c: cidade = "São Bento"; bairro = "Centro"
        elif "CURURUPU" in c: cidade = "Cururupu"; bairro = "Centro"
        elif "CASA DO ARROZ" in c: cidade = "Santa Luzia"; bairro = "Centro"

        elif "COHAB" in c and "IV" not in c: bairro = "Cohab Anil"
        elif "COHAMA" in c: bairro = "Cohama"
        elif "TURU-SM08" in c or "TURU" in c: bairro = "Turu"
        elif "RIO ANIL" in c: bairro = "Vila Palmeira / Rio Anil"
        elif "CALHAU" in c: bairro = "Calhau"
        elif "TIRIRICAL" in c: bairro = "Tirirical"
        elif "COHATRAC IV" in c: bairro = "Cohatrac IV"
        elif "COHATRAC" in c: bairro = "Cohatrac"
        elif "CAJAZEIRAS" in c: bairro = "Cajazeiras"
        elif "JD" in c: bairro = "Jardim Eldorado"
        elif "BACANGA" in c: bairro = "Bacanga"
        elif "ANJO DA GUARDA" in c: bairro = "Anjo da Guarda"
        elif "RENASCENCA" in c: bairro = "Renascença"
        elif "FABRICA DE PAES" in c: bairro = "Tirirical"
        elif "PANIFICACAO" in c: bairro = "Tirirical"
        elif "MAIOBAO UBATUBA" in c: cidade = "Paço do Lumiar"; bairro = "Maiobão / Ubatuba"
        elif "MAIOBAO" in c: cidade = "Paço do Lumiar"; bairro = "Maiobão"
        elif "MAIOBA" in c: cidade = "Paço do Lumiar"; bairro = "Estrada da Maioba"
        elif "JOAO PAULO" in c: bairro = "João Paulo"
        elif "SAO RAIMUNDO" in c: bairro = "São Raimundo"
        elif "SAO LUIS SHOPPING" in c: bairro = "Jaracaty"
        elif "GENERAL ARTHUR CARVALHO" in c: bairro = "Turu"
        elif "ARACAGY" in c: cidade = "São José de Ribamar"; bairro = "Araçagy"
        elif "FORQUILHA" in c: bairro = "Forquilhas"
        elif "DARK STORE" in c: bairro = "Tirirical"
        elif "SAO CRISTOVAO" in c: bairro = "São Cristóvão"
        elif "DIVINEIA" in c: bairro = "Divinéia"
        elif "PARQUE ATHENAS" in c: bairro = "Parque Athenas"
        elif "SANTA CLARA" in c: bairro = "Santa Clara"
        
    return bairro, cidade, uf

def obter_base_enderecos(df_frios: pd.DataFrame, caminho_enderecos: str) -> dict:
    cadastro_existente = {}
    
    if os.path.exists(caminho_enderecos):
        try:
            print(f"[INFO] Carregando base cadastral de endereços: '{os.path.basename(caminho_enderecos)}'...")
            df_cad = pd.read_excel(caminho_enderecos)
            df_cad.columns = df_cad.columns.astype(str).str.strip()
            
            for _, r in df_cad.iterrows():
                f_cod = formatar_codigo_filial(r.get("Filial", ""))
                if f_cod:
                    cadastro_existente[f_cod] = {
                        "Filial": f_cod,
                        "Nome Loja": str(r.get("Nome Loja", "")).strip(),
                        "Região": str(r.get("Região", "")).strip(),
                        "Rota Padrão": str(r.get("Rota Padrão", "")).strip(),
                        "Dias Geração": str(r.get("Dias Geração", "")).strip(),
                        "Restrição Veículo": str(r.get("Restrição Veículo", "Sem restrição")).strip(),
                        "Bairro": str(r.get("Bairro", "")).strip(),
                        "Cidade": str(r.get("Cidade", "")).strip(),
                        "UF": str(r.get("UF", "")).strip(),
                        "Endereço / Referência": str(r.get("Endereço / Referência", "")).strip(),
                        "Latitude": r.get("Latitude", ""),
                        "Longitude": r.get("Longitude", ""),
                        "Observação": str(r.get("Observação", "")).strip()
                    }
        except Exception as e:
            print(f"[AVISO] Falha ao ler base de endereços existente ({e}). Criando nova base...")

    novas_lojas = False
    lojas_operacao = df_frios[["FILIAL_PADRAO", "CLIENTE_PADRAO", "REGIAO_PADRAO", "ROTA_PADRAO"]].drop_duplicates()
    
    for _, r in lojas_operacao.iterrows():
        f_cod = r["FILIAL_PADRAO"]
        if not f_cod:
            continue
        if f_cod not in cadastro_existente:
            novas_lojas = True
            c_nome = r["CLIENTE_PADRAO"]
            regiao = r["REGIAO_PADRAO"]
            bairro, cidade, uf = inferir_dados_localizacao(c_nome, regiao)
            nome_curto = c_nome.split(" - ", 1)[-1] if " - " in c_nome else c_nome
            restr_dict = obter_restricoes_loja(f_cod)
            
            cadastro_existente[f_cod] = {
                "Filial": f_cod,
                "Nome Loja": nome_curto,
                "Região": regiao,
                "Rota Padrão": r["ROTA_PADRAO"],
                "Dias Geração": "Não Informado",
                "Restrição Veículo": restr_dict["descricao"],
                "Bairro": bairro,
                "Cidade": cidade,
                "UF": uf,
                "Endereço / Referência": f"{bairro}, {cidade} - {uf}" if bairro else f"{cidade} - {uf}",
                "Latitude": "",
                "Longitude": "",
                "Observação": f"[{restr_dict['descricao']}] Cadastrado automaticamente" if restr_dict["descricao"] != "Sem restrição" else "Cadastrado automaticamente pelo sistema"
            }

    if novas_lojas or not os.path.exists(caminho_enderecos):
        try:
            df_salvar = pd.DataFrame(list(cadastro_existente.values()))
            cols = ["Filial", "Nome Loja", "Região", "Rota Padrão", "Dias Geração", "Restrição Veículo", "Bairro", "Cidade", "UF", "Endereço / Referência", "Latitude", "Longitude", "Observação"]
            cols_finais = [c for c in cols if c in df_salvar.columns]
            df_salvar = df_salvar[cols_finais]
            df_salvar.to_excel(caminho_enderecos, index=False)
            print(f"[OK] Base de endereços salva/atualizada: '{caminho_enderecos}' ({len(df_salvar)} lojas)")
        except Exception as e:
            print(f"[AVISO] Não foi possível atualizar '{caminho_enderecos}' ({e}). Usando dados em memória.")

    return cadastro_existente

def localizar_aba_e_cabecalho(caminho_arquivo: str):
    print(f"[INFO] Inspecionando estrutura das abas em: '{os.path.basename(caminho_arquivo)}'...")
    wb = openpyxl.load_workbook(caminho_arquivo, read_only=True, data_only=True)
    candidatos = []
    
    palavras_setor = ["SECTORES", "SETORES", "SETOR"]
    palavras_rota = ["ROTAS", "ROTA"]
    palavras_peso = ["PESOBRUTO", "PESO BRUTO", "PESO"]
    palavras_regiao = ["REGIONAL", "REGIAO", "REGIÃO"]
    palavras_filial = ["FILIAIS", "FILIAL", "LOJAS", "LOJA"]

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row_idx, row in enumerate(ws.iter_rows(max_row=30, values_only=True)):
            linha_texto = " ".join([str(cell).upper().strip() for cell in row if cell is not None])
            
            tem_setor = any(p in linha_texto for p in palavras_setor)
            tem_rota = any(p in linha_texto for p in palavras_rota)
            tem_peso = any(p in linha_texto for p in palavras_peso)
            tem_regiao = any(p in linha_texto for p in palavras_regiao)
            tem_filial = any(p in linha_texto for p in palavras_filial)
            
            pontuacao = sum([tem_setor, tem_rota, tem_peso, tem_regiao, tem_filial])
            if pontuacao >= 4:
                max_rows = ws.max_row or 0
                candidatos.append({
                    "aba": sheet_name,
                    "linha_cabecalho": row_idx,
                    "max_linhas": max_rows,
                    "pontuacao": pontuacao
                })
                break
                
    wb.close()
    
    if not candidatos:
        raise ValueError(
            "Nenhuma aba com as colunas estruturantes (SECTORES, ROTAS, PESOBRUTO, REGIONAL, FILIAIS) foi encontrada."
        )
        
    candidatos.sort(key=lambda c: (c["pontuacao"], c["max_linhas"]), reverse=True)
    melhor_opcao = candidatos[0]
    
    print(f"[OK] Base de dados identificada: Aba '{melhor_opcao['aba']}' ({melhor_opcao['max_linhas']:,} linhas)")
    return melhor_opcao["aba"], melhor_opcao["linha_cabecalho"]

def carregar_dados_frios(caminho_arquivo: str, nome_aba: str, linha_cabecalho: int) -> pd.DataFrame:
    print("[INFO] Carregando dados da aba selecionada...")
    df = pd.read_excel(caminho_arquivo, sheet_name=nome_aba, header=linha_cabecalho)
    df.columns = df.columns.astype(str).str.strip()
    
    col_setor = encontrar_coluna(df.columns, ["Address.SECTORES", "SECTORES", "Address.SETORES", "SETORES", "SETOR"])
    col_rota = encontrar_coluna(df.columns, ["CIclo.ROTAS", "Ciclo.ROTAS", "ROTAS", "CIclo.ROTA", "ROTA"])
    col_regiao = encontrar_coluna(df.columns, ["CIclo.REGIONAL", "Ciclo.REGIONAL", "REGIONAL", "REGIAO", "REGIÃO"])
    col_peso = encontrar_coluna(df.columns, ["PESOBRUTO", "PESO BRUTO", "PESO"])
    col_filial = encontrar_coluna(df.columns, ["FILIAIS", "FILIAL", "LOJAS", "LOJA"])
    col_cliente = encontrar_coluna(df.columns, ["CLIENTE", "CLIENTE2", "NOME", "NOME LOJA"])
    
    colunas_obrigatorias = [col_setor, col_rota, col_regiao, col_peso, col_filial]
    if any(c is None for c in colunas_obrigatorias):
        raise KeyError("Colunas obrigatórias não identificadas na planilha.")
        
    setores_limpos = df[col_setor].astype(str).str.strip().str.upper()
    df_frios = df[setores_limpos.isin([s.upper() for s in SETORES_ALVO])].copy()
    
    if df_frios.empty:
        raise ValueError("Nenhum registro encontrado para os setores CONGELADOS e RESFRIADOS.")
        
    rotas_limpas = df_frios[col_rota].astype(str).str.strip().str.upper()
    mask_rota_valida = (
        df_frios[col_rota].notna() &
        (~rotas_limpas.isin(ROTAS_INVALIDAS)) &
        (rotas_limpas != "")
    )
    df_frios = df_frios[mask_rota_valida].copy()

    df_frios[col_peso] = pd.to_numeric(df_frios[col_peso], errors="coerce").fillna(0)
    df_frios["FILIAL_PADRAO"] = df_frios[col_filial].apply(formatar_codigo_filial)
    df_frios["ROTA_PADRAO"] = df_frios[col_rota].apply(normalizar_nome_rota)
    df_frios["REGIAO_PADRAO"] = df_frios[col_regiao].astype(str).str.strip().str.upper()
    df_frios["CLIENTE_PADRAO"] = df_frios[col_cliente].astype(str).str.strip() if col_cliente else df_frios["FILIAL_PADRAO"]

    col_dias = encontrar_coluna(df.columns, ["Dias Carregamento", "DIAS CARREGAMENTO", "Dias Pedidos", "CARREGAMENTO"])
    if col_dias:
        df_frios["DIAS_CARREGAMENTO"] = df.loc[df_frios.index, col_dias].astype(str).str.strip()
    else:
        df_frios["DIAS_CARREGAMENTO"] = "01-DE HOJE"

    col_ciclo = encontrar_coluna(df.columns, ["CIclo.DIAS_GERAÇÃO", "CIclo.DIAS_GERACAO", "DIAS_GERAÇÃO", "DIAS_GERACAO", "Dias Geração", "CICLO"])
    if col_ciclo:
        df_frios["DIAS_GERACAO"] = df.loc[df_frios.index, col_ciclo].astype(str).str.strip()
    else:
        df_frios["DIAS_GERACAO"] = ""

    if IGNORAR_LOJAS_4_DIGITOS:
        print("[INFO] Aplicando filtro para ignorar lojas de condomínio de 4 dígitos (preservando Mais Fraldas 14xx e Loja 2061)...")
        mask_4_digitos = df_frios["FILIAL_PADRAO"].apply(
            lambda x: len(x) == 4 and x.isdigit() and not x.startswith("14") and x != "2061"
        )
        total_4_digitos = mask_4_digitos.sum()
        lojas_4_dig_unicas = df_frios.loc[mask_4_digitos, "FILIAL_PADRAO"].nunique()
        df_frios = df_frios[~mask_4_digitos].copy()
        print(f"       {total_4_digitos:,} linhas removidas ({lojas_4_dig_unicas} lojas de condomínio excluídas - 2061 e Mais Fraldas preservadas).")

    print(f"[OK] Registros de Frios elegíveis: {len(df_frios):,}")
    print(f"[OK] Peso bruto total: {df_frios[col_peso].sum():,.2f} kg ({df_frios['FILIAL_PADRAO'].nunique()} lojas)")
    return df_frios

def _imprimir_resumo(resultado, itens, caminho_saida):
    peso_total = sum(i.peso for i in itens)
    peso_carros = sum(c.peso for c in resultado.carros)
    peso_pend = sum(i.peso for p in resultado.pendencias for i in p.itens)
    peso_nao = sum(i.peso for i in resultado.nao_alocados)

    print("\n" + "=" * 80)
    print("RESUMO DA ROTEIRIZAÇÃO CONCLUÍDA")
    print("=" * 80)
    print("Veículos por tipo:")
    for regiao in ("CAPITAL", "INTERIOR"):
        cont = Counter(c.veiculo for c in resultado.carros if c.regiao == regiao)
        total = sum(cont.values())
        detalhe = ", ".join(f"{v}: {n}" for v, n in cont.items()) or "nenhum"
        print(f"  {regiao}: {total} veículo(s) ({detalhe})")
    print(f"Peso roteirizado: {peso_carros:,.0f} kg de {peso_total:,.0f} kg no total")
    print(f"Peso pendente: {peso_pend:,.0f} kg em {len(resultado.pendencias)} grupo(s)")
    for p in resultado.pendencias:
        print(f"  - [{p.regiao}] {p.motivo}")
    print(f"Não alocados (sobras sem carro): {len(resultado.nao_alocados)} loja(s), {peso_nao:,.0f} kg")
    print("-" * 80)
    print(f"[RESUMO] Arquivo gerado: {caminho_saida}")
    print("=" * 80)


def caminho_saida_livre(pasta_saida: str, data: date) -> str:
    """'Rotas dia DD-MM (automatico).xlsx'; se já existir (o operador pode ter revisado),
    usa '(automatico 2)', '(automatico 3)', ... sem nunca sobrescrever."""
    base = f"Rotas dia {data:%d-%m} (automatico"
    caminho = os.path.join(pasta_saida, base + ").xlsx")
    n = 2
    while os.path.exists(caminho):
        caminho = os.path.join(pasta_saida, f"{base} {n}).xlsx")
        n += 1
    return caminho


def executar_roteirizacao(
    caminho_entrada: str = ARQUIVO_ENTRADA_PADRAO,
    pasta_saida: str = DIRETORIO_BASE,
    caminho_enderecos: str = ARQUIVO_ENDERECOS_PADRAO,
    pasta_rotas: str = PASTA_ROTAS_PADRAO,
    caminho_modelo: str = ARQUIVO_MODELO_PADRAO,
    caminho_bloqueios: str = ARQUIVO_BLOQUEIOS_PADRAO,
    data: date | None = None,
    caminho_cache: str | None = ARQUIVO_CACHE_PADRAO,
) -> bool:
    print("=" * 80)
    print("INICIANDO PROCESSAMENTO DE ROTEIRIZAÇÃO - SETOR DE FRIOS")
    print("=" * 80)

    if not os.path.exists(caminho_entrada):
        print(f"\n[ERRO] Arquivo de entrada não encontrado: '{caminho_entrada}'")
        return False
    if not os.path.exists(caminho_modelo):
        print(f"\n[ERRO] Modelo de planilha não encontrado: '{caminho_modelo}'")
        print("       Coloque o arquivo Modelo_Rotas.xlsx na pasta do projeto e execute novamente.")
        return False

    data = data or date.today()
    caminho_saida = caminho_saida_livre(pasta_saida, data)

    try:
        aba_correta, linha_cabecalho = localizar_aba_e_cabecalho(caminho_entrada)
        df_frios = carregar_dados_frios(caminho_entrada, aba_correta, linha_cabecalho)

        base_enderecos = obter_base_enderecos(df_frios, caminho_enderecos)
        for idx in df_frios.index:
            f = df_frios.at[idx, "FILIAL_PADRAO"]
            if f in base_enderecos:
                info_cad = base_enderecos[f]
                r_cad = info_cad.get("Rota Padrão")
                reg_cad = info_cad.get("Região")
                if r_cad and str(r_cad).strip() not in ("", "nan", "None"):
                    df_frios.at[idx, "ROTA_PADRAO"] = normalizar_nome_rota(r_cad)
                if reg_cad and str(reg_cad).strip() not in ("", "nan", "None"):
                    df_frios.at[idx, "REGIAO_PADRAO"] = str(reg_cad).strip().upper()

        itens = construir_itens(df_frios, base_enderecos)

        print(f"[INFO] Lendo histórico de rotas em '{pasta_rotas}'...")
        hist = carregar_historico(pasta_rotas, caminho_cache, ignorar_data=data)
        faixas = calcular_faixas(hist)
        regras = Regras(hist, carregar_bloqueios(caminho_bloqueios), base_enderecos, faixas)

        print("[INFO] Montando os carros do dia...")
        resultado = montar_dia(itens, regras)

        print(f"[INFO] Gravando planilha em: '{caminho_saida}'...")
        exportar_dia(resultado, itens, caminho_modelo, caminho_saida, data)

        _imprimir_resumo(resultado, itens, caminho_saida)
        return True

    except PermissionError as e:
        print("\n" + "!" * 80)
        print("[ERRO DE PERMISSÃO] ARQUIVO EM USO")
        print("!" * 80)
        print(f"Detalhe: {e}")
        print("SOLUÇÃO: Feche o arquivo Excel ('Acomp_EvoluSep.xlsx', 'Modelo_Rotas.xlsx', 'Bloqueios_Combinacao.xlsx',")
        print(f"         'Cadastro_Lojas_Enderecos.xlsx' ou '{os.path.basename(caminho_saida)}') e tente executar novamente.")
        print("!" * 80)
        return False

    except (zipfile.BadZipFile, openpyxl.utils.exceptions.InvalidFileException) as e:
        print("\n" + "!" * 80)
        print("[ERRO] ARQUIVO EXCEL CORROMPIDO OU INVÁLIDO")
        print("!" * 80)
        print(f"Detalhe: {e}")
        print("SOLUÇÃO: Abra o arquivo no Excel, salve-o novamente e execute o script.")
        print("!" * 80)
        return False

    except Exception as e:
        print("\n" + "!" * 80)
        print(f"[ERRO INESPERADO] {type(e).__name__} - {e}")
        import traceback
        traceback.print_exc()
        print("!" * 80)
        return False

if __name__ == "__main__":
    executar_roteirizacao()
