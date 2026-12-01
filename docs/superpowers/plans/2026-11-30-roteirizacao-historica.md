# Roteirização baseada no histórico real — Plano de Implementação

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Objetivo:** com um único comando, gerar a planilha diária de rotas de Frios (PESO_CAP, ROTAS_CAP,
PESO__INT, ROTA_INT), montando os carros pelo peso e só com combinações de lojas que o operador já fez.

**Arquitetura:** o `automacao.py` continua sendo o ponto de entrada (leitura do ERP, cadastro e
restrições de veículo). A lógica nova fica no pacote `roteirizacao/`, com estes módulos:

- `historico`: aprende os pares de lojas e as faixas de peso a partir de `Rotas/`;
- `combinacoes`: regras de par permitido e bloqueios;
- `demanda`: transforma o ERP em itens de carga;
- `montagem`: monta os carros;
- `exportar`: preenche um modelo `.xlsx` copiado de um arquivo real do operador;
- `benchmark`: compara com o histórico, deixando um dia de fora de cada vez.

**Tech Stack:** Python 3.13 (`py`), pandas ≥ 2.0, openpyxl ≥ 3.1, pytest (só em desenvolvimento).

**Spec:** `docs/superpowers/specs/2026-11-30-roteirizacao-historica-design.md`

## Restrições Globais

- Windows. Os comandos usam `py` (o `python` puro não tem as libs).
- Nenhuma dependência nova em produção. O pytest fica em `requirements-dev.txt`.
- Veículos, do menor para o maior: `("3/4", "TOCO", "TRUCK", "BITRUCK", "CARRETA")`.
- Código na coluna VEICULO: 3/4=1, TOCO=2, TRUCK=3, BITRUCK=4, CARRETA=5. Em ROTAS_CAP vai como texto
  `"3."`, e em ROTA_INT como inteiro `3` (igual ao arquivo de 19/11).
- Carro com no máximo 4 entregas. Carreta na Capital leva 1 loja, salvo par já visto em Carreta no histórico.
- Par permitido: frequência ≥ 2 no histórico da mesma região e fora da lista de bloqueio. Em carros de 3
  ou 4 lojas, **todos** os pares precisam ser permitidos.
- Bloqueio inicial: `34 + 30`.
- Faixas de peso: p5 a p95 dos carros históricos, por (região, veículo). O teto do BITRUCK é o máximo histórico.
- Carro formado só por SOBRA sai apenas em veículo cuja faixa mínima seja ≥ 12.000 kg.
- Lojas de 4 dígitos ficam fora, exceto 14xx e 2061 (regra atual mantida).
- Loja só é dividida por PICK/AÉREO, nunca por peso, e só quando o AÉREO sozinho fecha um carro.
- Valores de SEPARAÇÃO: `AMBOS` (pick + aéreo), `SEPARAÇÃO` (só pick), `RETIRADA` (só aéreo).
- Texto de pendência: `Precisamos de {X:.1f} tons para bater peso de {VEICULO}`.
- Saída: `Rotas dia DD-MM (automatico).xlsx` na raiz do projeto, nunca dentro de `Rotas/`.
- Arquivos do histórico ignorados: nome com `Copia` ou `Teste`, ou começando com `~$`.
- CROSSDOCK fica fora: a aba é removida do modelo.

## Pontos de Atenção na Revisão

1. **Excel aberto** (saída, modelo ou bloqueios) gera `PermissionError`. O esperado é a mensagem atual de
   "feche o arquivo" e retorno `False`, sem traceback. *(teste na Tarefa 7)*
2. **Arquivo ruim no histórico** (corrompido, ou sem as abas e cabeçalhos esperados) é pulado com aviso, e o
   resto do histórico carrega normalmente. *(teste na Tarefa 2)*
3. **Histórico vazio** (pasta `Rotas/` vazia ou inexistente): toda loja sai sozinha ou vira pendência, sem
   quebrar. *(teste na Tarefa 5)*
4. **Loja que está no ERP mas não no cadastro** usa a região do ERP e entra como "loja sem histórico".
   *(teste na Tarefa 4)*
5. **Códigos de loja sujos no histórico**: `11.0`, `" 457"`, `"34(Crossdock"` e `"1413 - MAIS FRALDAS…"` viram
   `"11"`, `"457"`, `"34"` e `"1413"`. *(teste na Tarefa 1)*

---

## Estrutura de arquivos

| Arquivo | Responsabilidade |
|---|---|
| `roteirizacao/__init__.py` | vazio |
| `roteirizacao/config.py` | constantes das Restrições Globais + `FAIXAS_PADRAO` + `FAIXAS_MANUAIS` (override editável) |
| `roteirizacao/modelos.py` | dataclasses compartilhadas |
| `roteirizacao/historico.py` | leitura de `Rotas/*.xlsx`, cache, agregação, faixas |
| `roteirizacao/combinacoes.py` | bloqueios e `Regras` (par, grupo e veículos permitidos) |
| `roteirizacao/demanda.py` | `df_frios` → `list[ItemCarga]` |
| `roteirizacao/montagem.py` | algoritmo de montagem |
| `roteirizacao/exportar.py` | preenche `Modelo_Rotas.xlsx` |
| `roteirizacao/benchmark.py` | reconstrução da demanda histórica + métricas |
| `scripts/criar_modelo_rotas.py` | gera `Modelo_Rotas.xlsx` a partir de um arquivo diário real |
| `scripts/benchmark_historico.py` | roda o benchmark e imprime a tabela |
| `automacao.py` | entrada; perde a alocação e a exportação antigas |
| `tests/…` | um arquivo por módulo; `tests/conftest.py` com fábricas de planilhas sintéticas |

### Tipos compartilhados (`roteirizacao/modelos.py`, criados na Tarefa 1)

```python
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
    def tem_hoje(self) -> bool: ...        # peso_hoje > 0

@dataclass
class Carro:
    regiao: str
    veiculo: str
    itens: list[ItemCarga]
    observacao: str = ""
    @property
    def peso(self) -> float: ...
    @property
    def separacao(self) -> str: ...  # todos AEREO -> "RETIRADA"; algum PICK e nenhum AMBOS -> "SEPARAÇÃO"; senão "AMBOS"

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
```

---

### Tarefa 1: Ambiente de testes, modelos e leitura de um arquivo do histórico

**Arquivos:**
- Criar: `requirements-dev.txt` (`pytest>=8`), `roteirizacao/__init__.py`, `roteirizacao/config.py`,
  `roteirizacao/modelos.py`, `roteirizacao/historico.py`, `tests/conftest.py`, `tests/test_historico_leitura.py`

**Interfaces:**
- Produz: `normalizar_loja(valor) -> str | None`, `normalizar_veiculo(valor) -> str | None`,
  `ler_arquivo_historico(caminho: str) -> DiaHistorico`. Esta última levanta `ValueError` se não reconhecer
  nenhuma aba ROTA.
- Produz (conftest): a fixture `fabrica_dia(tmp_path)`, que devolve
  `criar(nome: str, cap: list[tuple[list, object]], peso_cap: list[tuple[str, float, str]], int_: list | None = None, peso_int: list | None = None, nome_aba_cap: str = "ROTAS_CAP") -> str`.
  - Ela grava um `.xlsx` no layout real.
  - Aba ROTA: na linha de cabeçalho ficam `1ª ENTREGA`…`4ª ENTREGA`, `SEPARAÇÃO`, `DATA`, `VEICULO `, e logo à
    direita uma segunda tabela, vazia, que começa de novo com `1ª ENTREGA`.
  - Aba PESO: o cabeçalho é `LOJA`, ` QTDITENS`, `QUANTIDADE`, ` PESOBRUTO`, `ROTA`, `CATEGORIA`, `GERACAO`.

- [ ] **Passo 1: Instalar o pytest**

Rodar `py -m pip install -r requirements-dev.txt`. Depois, `py -m pytest --version` deve mostrar `pytest 8.x`.

- [ ] **Passo 2: Escrever os testes que falham**

```python
@pytest.mark.parametrize("bruto,esperado", [
    (11.0, "11"), (" 457", "457"), ("34(Crossdock", "34"),
    ("1413 - MAIS FRALDAS LTDA", "1413"), ("PICK", None), (None, None)])
def test_normalizar_loja(bruto, esperado): assert normalizar_loja(bruto) == esperado

@pytest.mark.parametrize("bruto,esperado", [
    ("3.", "TRUCK"), (3, "TRUCK"), ("3/4.", "3/4"), (1, "3/4"), ("BITRUCK", "BITRUCK"),
    ("TRUCK", "TRUCK"), ("CARRETA", "CARRETA"), (None, None), ("x", None)])
def test_normalizar_veiculo(bruto, esperado): ...

def test_le_carros_e_pesos_capital(fabrica_dia):
    arq = fabrica_dia("Rotas dia 01-11.xlsx",
        cap=[([11], "3."), ([16, 19, 485], "1.")],
        peso_cap=[("11 - LOJA", 11784.0, "HOJE"), ("16 - X", 3416.8, "HOJE"),
                  ("19 - Y", 1771.8, "HOJE"), ("485 - Z", 887.7, "SOBRA")])
    dia = ler_arquivo_historico(arq)
    assert [(c.regiao, c.lojas, c.veiculo) for c in dia.carros] == [
        ("CAPITAL", ("11",), "TRUCK"), ("CAPITAL", ("16", "19", "485"), "3/4")]
    assert dia.pesos["CAPITAL"]["11"] == pytest.approx(11784.0)
    assert dia.geracao["CAPITAL"]["485"] == "SOBRA"

def test_aceita_aba_rota_cap_e_veiculo_por_nome(fabrica_dia):   # layout de junho
    arq = fabrica_dia("Rotas_ 02-06.xlsx", cap=[([408, 30, 200], "TOCO")], peso_cap=[], nome_aba_cap="ROTA_CAP")
    assert ler_arquivo_historico(arq).carros[0].veiculo == "TOCO"

def test_ignora_tabela_da_direita(fabrica_dia):
    ...  # a tabela da direita contém uma loja 999; ela não pode aparecer em dia.carros

def test_interior(fabrica_dia):
    arq = fabrica_dia("d.xlsx", cap=[], peso_cap=[], int_=[([39, 251], 5)], peso_int=[("39 - CHAP", 20000.0, "HOJE")])
    assert ler_arquivo_historico(arq).carros == [CarroHistorico("INTERIOR", ("39", "251"), "CARRETA")]

@pytest.mark.skipif(not os.path.exists(REAL_19_11), reason="arquivo real ausente")
def test_arquivo_real_19_11():
    dia = ler_arquivo_historico(REAL_19_11)   # REAL_19_11 = "Rotas/Rotas dia 19-11  .xlsx"
    cap = [c for c in dia.carros if c.regiao == "CAPITAL"]
    assert cap[0].lojas == ("11",) and cap[0].veiculo == "TRUCK"
    assert cap[1].lojas == ("16", "19", "485") and cap[1].veiculo == "3/4"
```

- [ ] **Passo 3: Rodar e ver falhar**

Rodar `py -m pytest tests/test_historico_leitura.py -v`. Deve falhar com `ImportError`.

- [ ] **Passo 4: Implementar**

**`config.py`:** as constantes das Restrições Globais:
- `VEICULOS`, `CODIGO_VEICULO`
- `MAX_PARADAS=4`, `MIN_FREQ_PAR=2`, `PISO_SO_SOBRA=12000`
- `PERCENTIL_MIN=5`, `PERCENTIL_MAX=95`
- `BLOQUEIOS_INICIAIS=[("34","30","Renascença x Bacanga - rota irreal")]`
- `FAIXAS_PADRAO` (Tarefa 2) e `FAIXAS_MANUAIS: dict = {}`

**`modelos.py`:** as dataclasses acima.

**`ler_arquivo_historico`:** abre com `openpyxl.load_workbook(data_only=True, read_only=True)`.

Abas:
- uma aba que começa com `ROTA` e contém `INT` é INTERIOR; as outras que começam com `ROTA` são CAPITAL;
- `PESO_CAP` é CAPITAL; `PESO__INT` ou `PESO_INT` é INTERIOR.

Aba ROTA:
- O cabeçalho é a **última** linha que tem uma célula com `ENTREGA` e outra com `VEIC`.
- As colunas de entrega são a primeira sequência contínua de células com `ENTREGA`.
- VEICULO é a primeira coluna com `VEIC` depois delas.
- Os carros são as linhas abaixo que tenham pelo menos uma loja válida.

Aba PESO:
- O cabeçalho é a linha que tem `LOJA` e alguma célula com `PESO`.
- Se a mesma loja aparecer em mais de uma linha (PICK e AÉREO), os pesos são somados.

- [ ] **Passo 5: Rodar e ver passar**

Rodar `py -m pytest tests/test_historico_leitura.py -v`. Tudo deve passar.

- [ ] **Passo 6: Commit**

`git add requirements-dev.txt roteirizacao tests && git commit -m "feat: leitura de arquivos do histórico de rotas"`

---

### Tarefa 2: Histórico agregado, cache e faixas de peso

**Arquivos:**
- Modificar: `roteirizacao/historico.py`, `roteirizacao/config.py` (`FAIXAS_PADRAO`)
- Modificar: `.gitignore` (acrescentar `historico_cache.json` e `Rotas dia * (automatico).xlsx`)
- Criar: `tests/test_historico_agregado.py`

**Interfaces:**
- Consome: `ler_arquivo_historico`, `DiaHistorico`, `Faixa`.
- Produz:
  - `carregar_historico(pasta: str, caminho_cache: str | None, excluir: frozenset[str] = frozenset()) -> Historico`.
    `excluir` recebe basenames e é usado pelo benchmark.
  - `Historico`, com estes membros:
    - `.dias: list[DiaHistorico]`
    - `.freq(regiao, a, b) -> int` (simétrico)
    - `.freq_carreta(regiao, a, b) -> int`
    - `.tem_historico(regiao, loja) -> bool`: verdadeiro se a loja já esteve num carro junto com outra loja
    - `.pesos_carros(regiao, veiculo) -> list[float]`
  - `calcular_faixas(hist: Historico) -> dict[str, list[Faixa]]`: uma lista por região, na ordem de `VEICULOS`.

- [ ] **Passo 1: Escrever os testes que falham**

```python
def test_conta_pares_por_regiao(fabrica_dia, tmp_path):
    for i in range(2): fabrica_dia(f"Rotas dia 0{i+1}-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    h = carregar_historico(str(tmp_path), None)
    assert h.freq("CAPITAL", "502", "11") == 2 and h.freq("INTERIOR", "11", "502") == 0

def test_ignora_copia_teste_e_temporario(fabrica_dia, tmp_path):
    for n in ["Rotas dia 03-10   - Copia.xlsx", "Rotas_Teste -30_04.xlsx", "~$Rotas.xlsx"]:
        fabrica_dia(n, cap=[([1, 2], "3.")], peso_cap=[])
    assert carregar_historico(str(tmp_path), None).freq("CAPITAL", "1", "2") == 0

def test_arquivo_corrompido_e_pulado(fabrica_dia, tmp_path, capsys):
    fabrica_dia("Rotas dia 01-11.xlsx", cap=[([11, 502], "3.")], peso_cap=[])
    (tmp_path / "Rotas dia 02-11.xlsx").write_bytes(b"nao e xlsx")
    h = carregar_historico(str(tmp_path), None)
    assert len(h.dias) == 1 and "[AVISO]" in capsys.readouterr().out

def test_cache_nao_rele_arquivo_inalterado(...):
    ...  # 2ª chamada com ler_arquivo_historico trocado por mock que falha se chamado
def test_cache_rele_arquivo_modificado(...): ...   # mtime/tamanho mudou -> relê
def test_excluir_deixa_dia_fora(...): ...

def test_faixas_p5_p95_e_bitruck_no_maximo(...):
    # 20 carros TRUCK na CAPITAL com pesos 10_000..14_750 (passo 250), lojas únicas, pesos na aba PESO
    # 8 carros BITRUCK com pesos 14_000..17_300, o maior = 17_300
    f = {x.veiculo: x for x in calcular_faixas(h)["CAPITAL"]}
    assert f["TRUCK"].minimo == pytest.approx(np.percentile(pesos_truck, 5))
    assert f["TRUCK"].maximo == pytest.approx(np.percentile(pesos_truck, 95))
    assert f["BITRUCK"].maximo == 17_300

def test_carros_com_loja_dividida_nao_entram_na_faixa(...): ...  # loja em 2 carros no mesmo dia -> carros ignorados
def test_faixas_manuais_sobrepoem(monkeypatch, ...):
    monkeypatch.setattr(config, "FAIXAS_MANUAIS", {("CAPITAL", "3/4"): (5000, 6100)})
    ...  # faixa CAPITAL 3/4 == Faixa("3/4", 5000, 6100)
def test_veiculo_com_menos_de_8_carros_usa_padrao(...): ...  # == FAIXAS_PADRAO
```

- [ ] **Passo 2: Rodar e ver falhar**

Rodar `py -m pytest tests/test_historico_agregado.py -v`. Os testes devem falhar.

- [ ] **Passo 3: Implementar**

**Cache:**
- Formato JSON: `{basename: {"mtime": float, "size": int, "dia": <DiaHistorico serializado>}}`.
- Só relê o arquivo se `mtime` ou `size` mudarem. Arquivos que saíram da pasta saem do cache.

**Leitura com erro:** qualquer exceção ao ler um arquivo faz o código imprimir
`print(f"[AVISO] Histórico ignorado: {nome} ({erro})")` e pular esse arquivo.

**Peso de cada carro:** é a soma de `dia.pesos[regiao][loja]`. O carro só entra na amostra se todas as lojas
tiverem peso e nenhuma loja estiver em dois carros no mesmo dia.

**Poucos dados:** com menos de 8 carros para um (região, veículo), usa `FAIXAS_PADRAO`, que são os valores do
README atual:

| Veículo | Faixa padrão (kg) |
|---|---|
| 3/4 | 5000–6100 |
| TOCO | 8000–9100 |
| TRUCK | 12000–14100 |
| BITRUCK | 15500–16100 |
| CARRETA | 24000–28100 |

`FAIXAS_MANUAIS` vence os dois casos.

- [ ] **Passo 4: Rodar e ver passar**

Tudo deve passar.

- [ ] **Passo 5: Conferir no histórico real**

Rodar:
```
py -c "from roteirizacao.historico import *; h=carregar_historico('Rotas','historico_cache.json'); print(len(h.dias), h.freq('CAPITAL','11','502'), h.freq('CAPITAL','34','30')); print(calcular_faixas(h))"
```
Esperado:
- cerca de 97 dias (99 menos o arquivo "Copia" e o "Teste");
- freq de 11/502 perto de 49, e de 34/30 igual a `0`;
- faixas da Capital próximas das da seção 3 da spec.

- [ ] **Passo 6: Commit**

`git commit -m "feat: histórico agregado com cache e faixas de peso"`

---

### Tarefa 3: Regras de combinação e bloqueios

**Arquivos:**
- Criar: `roteirizacao/combinacoes.py`, `tests/test_combinacoes.py`

**Interfaces:**
- Consome: `Historico`, `Faixa`, `ItemCarga` e `automacao.obter_restricoes_loja(filial, base) -> dict`. Essa
  função devolve nomes como `"Toco"`; converta com `.upper()`.
- Produz:
  - `carregar_bloqueios(caminho: str) -> set[frozenset[str]]`. Se o arquivo não existir, ele é criado com as
    colunas `Loja A`, `Loja B`, `Motivo` e preenchido com `BLOQUEIOS_INICIAIS`.
  - `Regras(hist: Historico, bloqueios: set[frozenset[str]], base_enderecos: dict, faixas: dict[str, list[Faixa]])`, com:
    - `par_permitido(regiao: str, a: ItemCarga, b: ItemCarga) -> bool`
    - `grupo_permitido(regiao: str, itens: list[ItemCarga]) -> bool`: todos os pares permitidos, filiais distintas
      e `len ≤ MAX_PARADAS`
    - `veiculos_permitidos(regiao: str, itens: list[ItemCarga]) -> list[str]`: aplica as restrições de loja, as
      regras de Carreta e a região, sem olhar o peso
    - `veiculos_que_fecham(regiao: str, itens: list[ItemCarga]) -> list[str]`: os veículos permitidos cuja faixa
      contém o peso do grupo, do menor para o maior
    - `freq_grupo(regiao: str, itens: list[ItemCarga]) -> int`: soma da frequência de todos os pares

- [ ] **Passo 1: Escrever os testes que falham**

Usar um `Historico` falso, montado à mão, e a fábrica `item(filial, peso, regiao="CAPITAL", corredor="")`.

```python
def test_bloqueio_vence_historico():         # freq(34,30)=5 + bloqueio {34,30} -> False
def test_par_visto_uma_vez_nao_permitido():  # freq=1 -> False ; freq=2 -> True
def test_grupo_exige_todos_os_pares():       # A-B=3, B-C=3, A-C=0 -> [A,B,C] False
def test_mesma_filial_nao_combina_consigo(): # PICK e AEREO da mesma loja nunca no mesmo carro
def test_maximo_quatro_paradas():            # 5 itens compatíveis -> False
def test_interior_loja_nova_mesmo_corredor():
    # 999 sem histórico + 39 com histórico, mesmo corredor "Rota 3" -> True ; corredores diferentes -> False
def test_capital_loja_nova_nao_combina():    # 999 sem histórico + 11 -> False
def test_carreta_capital_uma_loja():
    # [11, 502] freq 5, freq_carreta 0 -> "CARRETA" fora de veiculos_permitidos ; freq_carreta 2 -> dentro
def test_restricao_somente_3_4():            # loja 411 -> veiculos_permitidos == ["3/4"]
def test_somente_carreta_ce():               # loja 506 (UF CE) -> ["CARRETA"]
def test_veiculos_que_fecham_usa_faixas():   # peso 12_500 com TRUCK 10k-14.3k -> ["TRUCK"]
def test_cria_arquivo_bloqueios_com_34_30(tmp_path):
    s = carregar_bloqueios(str(tmp_path / "Bloqueios_Combinacao.xlsx"))
    assert frozenset({"34", "30"}) in s and (tmp_path / "Bloqueios_Combinacao.xlsx").exists()
```

- [ ] **Passo 2: Rodar e ver falhar**

Rodar `py -m pytest tests/test_combinacoes.py -v`. Os testes devem falhar.

- [ ] **Passo 3: Implementar**

Para lojas novas no Interior, a exceção vale quando **qualquer uma** das duas lojas não tem histórico e as duas
estão no mesmo `corredor` (não vazio).

- [ ] **Passo 4: Rodar e ver passar**

Tudo deve passar.

- [ ] **Passo 5: Commit**

`git commit -m "feat: regras de combinação por histórico e bloqueios"`

---

### Tarefa 4: Demanda (ERP → itens de carga)

**Arquivos:**
- Criar: `roteirizacao/demanda.py`, `tests/test_demanda.py`

**Interfaces:**
- Consome:
  - `df_frios`, gerado por `automacao.carregar_dados_frios`, com as colunas `FILIAL_PADRAO`, `CLIENTE_PADRAO`,
    `REGIAO_PADRAO`, `ROTA_PADRAO`, `PESOBRUTO`, `DIAS_CARREGAMENTO`;
  - quando existirem no ERP, as colunas `PESO_AEREO`, `QTDITENS`, `QUANTIDADE` e `Aniversario.ENCARTE`;
  - `base_enderecos`.
- Produz: `construir_itens(df_frios: pd.DataFrame, base_enderecos: dict) -> list[ItemCarga]` (um item por filial).

- [ ] **Passo 1: Escrever os testes que falham** (com um DataFrame pequeno)

```python
def test_hoje_e_urgente_somam_no_peso_hoje():
    # filial 7: 1000 kg "01-DE HOJE" + 300 kg "03-URGENTE" + 200 kg "02-NO PRAZO"
    it = construir_itens(df, base)[0]
    assert (it.peso, it.peso_hoje, it.peso_urgente) == (1500, 1300, 300)
def test_sem_hoje_peso_hoje_zero():          # só URGENTE -> peso_hoje 0, tem_hoje False
def test_aereo_nulo_conta_como_pick():       # PESO_AEREO NaN numa linha e 400 noutra -> peso_aereo 400
def test_encarte_soma_linhas_com_encarte():  # ENCARTE "QUINTO" numa linha de 250 kg -> peso_encarte 250
def test_regiao_normalizada():               # "CAPITAL" -> CAPITAL ; "INTERIOR" e "CE" -> INTERIOR
def test_loja_fora_do_cadastro():            # 999 sem cadastro -> corredor "", região do ERP, item criado
def test_corredor_vem_do_cadastro():         # base["39"]["Rota Padrão"] = "Rota 3 - BR-222" -> corredor igual
```

- [ ] **Passo 2: Rodar e ver falhar**
- [ ] **Passo 3: Implementar `construir_itens`**
  - Agrupar por `FILIAL_PADRAO`.
  - Classificar HOJE, URGENTE e PRAZO com o mesmo `str.contains` usado em `processar_alocacao_rotas`.
  - `peso_hoje` = HOJE + URGENTE se a loja tiver HOJE; caso contrário, 0.
  - `nome` = o primeiro `CLIENTE_PADRAO` da loja.
- [ ] **Passo 4: Rodar e ver passar**
- [ ] **Passo 5: Commit**

`git commit -m "feat: construção de itens de carga a partir do ERP"`

---

### Tarefa 5: Montagem dos carros

**Arquivos:**
- Criar: `roteirizacao/montagem.py`, `tests/test_montagem.py`

**Interfaces:**
- Consome: `Regras`, `ItemCarga`, `Carro`, `Pendencia`, `ResultadoDia`, `config`.
- Produz:
  - `montar_dia(itens: list[ItemCarga], regras: Regras) -> ResultadoDia`. Cada região é processada de forma
    independente: Capital primeiro, depois Interior.
  - `dividir_pick_aereo(item: ItemCarga) -> tuple[ItemCarga, ItemCarga]`, que devolve (AÉREO, PICK).
    - O AÉREO fica com `peso=peso_aereo`; o PICK fica com o restante.
    - `peso_hoje`, `qtd_itens`, `quantidade` e `peso_encarte` são divididos na proporção do peso.

- [ ] **Passo 1: Escrever os testes que falham**

Usar o `Historico` falso e estas faixas da CAPITAL:

| Veículo | Faixa (kg) |
|---|---|
| 3/4 | 4300–6400 |
| TOCO | 7100–9500 |
| TRUCK | 10000–14300 |
| BITRUCK | 14600–17300 |
| CARRETA | 22500–27600 |

```python
def test_ancora_completa_com_parceira_historica():
    # 11 (HOJE 8000) + 502 (HOJE 3000), freq 49 -> 1 carro TRUCK [11, 502]
def test_prefere_parceira_mais_frequente():
    # 30 (HOJE 7000); 408 (2500, freq 42) e 23 (2500, freq 2) -> carro com 30 + 408
def test_nunca_junta_34_e_30():
    # 34 e 30 com freq 5 mas bloqueados -> nenhum carro contém os dois
def test_divide_aereo_quando_loja_nao_cabe_inteira():
    # 255: HOJE 30000 (aereo 13200) passa do teto da CARRETA (27600) ; o AEREO fecha TRUCK sozinho
    # -> carro TRUCK com 255 AEREO (separacao "RETIRADA") ; o PICK (16800) fecha BITRUCK ("SEPARAÇÃO")
def test_nao_divide_se_aereo_nao_fecha_carro():
    # loja de 40000 com aereo 1000 -> Pendencia com "Excede" no motivo e nenhum carro
def test_nao_divide_loja_que_fecha_inteira():
    # 11: 12000 com aereo 6000 -> 1 carro TRUCK AMBOS, sem divisão
def test_pendencia_com_toneladas_faltando():
    # 439 (HOJE 1342) + 457 (HOJE 242), compatíveis, sem mais nada -> Pendencia veiculo_alvo "3/4",
    #   faltam_kg == 4300 - 1584 ; motivo == "Precisamos de 2.7 tons para bater peso de 3/4"
def test_sobra_complementa_ancora():
    # 16 (HOJE 3400) + 19 (SOBRA 1800) compatíveis -> carro 3/4 [16, 19]
def test_carro_so_de_sobra_exige_12t():
    # só SOBRA: 93 (5000) + 17 (3000) compatíveis -> nada sai, 93 vai para nao_alocados
    # só SOBRA: 255 (13000) -> carro TRUCK
def test_urgente_sem_hoje_nao_vira_pendencia():  # só URGENTE e não embarcou -> nao_alocados, não pendencias
def test_historico_vazio():
    # 3 lojas HOJE (12000, 3000, 2000) sem pares -> 1 carro TRUCK [12000] e 2 pendências individuais
def test_maximo_quatro_entregas_e_restricoes():
    # 6 lojas compatíveis de 2000 -> nenhum carro com mais de 4 itens ; loja 411 só em carro 3/4
def test_resultado_deterministico():  # duas execuções -> mesma lista de (veiculo, filiais)
```

- [ ] **Passo 2: Rodar e ver falhar**

- [ ] **Passo 3: Implementar**

A spec não define o algoritmo por completo, então ele fica descrito aqui:

```
para cada região:
  livres = itens da região
  # 1) divisão obrigatória: item com tem_hoje cujo peso inteiro não cabe em nenhuma faixa permitida
  #    (acima do teto ou num buraco entre faixas) E cujo peso_aereo fecha sozinho um veículo permitido
  #    -> troca o item por (aereo, pick) com dividir_pick_aereo.
  #    Se o AÉREO não fecha e o peso passa do teto do maior veículo
  #    -> Pendencia(motivo=f"Excede o teto do {maior} em {x:.0f} kg - dividir manualmente")
  âncoras = [i for i in livres if i.tem_hoje], ordenadas por (-peso_hoje, filial)
  para cada âncora ainda livre:
     candidatos = livres compatíveis com a âncora (regras.par_permitido),
                  ordenados por (-freq com a âncora, -peso, filial); ficar com os 8 primeiros
     grupos = âncora + cada subconjunto de 0 a 3 candidatos que passe em regras.grupo_permitido
     fecham = grupos com regras.veiculos_que_fecham não vazio
     se houver: escolher o máximo por (soma de peso_hoje, regras.freq_grupo, -índice do menor veículo, -len)
                -> Carro(veiculo = menor de veiculos_que_fecham) ; marcar os itens como usados
     senão: guardar a âncora para as pendências
  # 2) segunda chance: âncora guardada cujo peso_aereo fecha sozinho um veículo
  #    -> dividir e montar de novo só com as duas partes
  # 3) pendências: para cada âncora ainda livre, pegar o grupo compatível de maior peso abaixo do teto do
  #    maior veículo permitido ; veiculo_alvo = menor veículo permitido com minimo > peso ;
  #    faltam_kg = minimo - peso ; motivo no texto padrão ; marcar os itens como usados.
  #    Loja da Capital sem nenhum parceiro: acrescentar " (loja sem histórico de combinação)" ao motivo
  # 4) só SOBRA: repetir a montagem com âncoras = livres restantes, por -peso,
  #    aceitando só carros cujo veículo tenha faixa.minimo >= PISO_SO_SOBRA
  # 5) o que sobrar vai para nao_alocados
```

`Carro.observacao` junta, nesta ordem e separadas por ` | `:
1. `"AEREO DA {filial}"` ou `"PICK DA {filial}"` para cada parte dividida;
2. `"Encarte: {kg:.0f} kg"` quando a soma de `peso_encarte` for maior que 0;
3. as restrições de loja que não sejam "Sem restrição".

- [ ] **Passo 4: Rodar e ver passar**

Rodar `py -m pytest tests/test_montagem.py -v`.

- [ ] **Passo 5: Commit**

`git commit -m "feat: montagem de carros por peso complementar e histórico"`

---

### Tarefa 6: Modelo da planilha e exportação

**Arquivos:**
- Criar: `scripts/criar_modelo_rotas.py`, `Modelo_Rotas.xlsx` (gerado e commitado), `roteirizacao/exportar.py`,
  `tests/test_exportar.py`

**Interfaces:**
- Consome: `ResultadoDia`, `ItemCarga`, `config.CODIGO_VEICULO`.
- Produz:
  - `criar_modelo(origem: str, destino: str) -> None`
  - `exportar_dia(resultado: ResultadoDia, itens: list[ItemCarga], caminho_modelo: str, caminho_saida: str, data: datetime.date) -> None`

- [ ] **Passo 1: Escrever os testes que falham**

Os testes usam um modelo gerado em `tmp_path` a partir de uma planilha sintética que imita as tabelas de 19/11:
- `Tabela4` em B5:H da PESO_CAP, com `=SUBTOTAL(9,Tabela4[[ PESOBRUTO]])` em E3;
- `Tabela214` em B8:H da ROTAS_CAP, com `=PESO_CAP!E3` em D5;
- `Tabela3` em B5:H da PESO__INT;
- `Tabela2` em B7:J da ROTA_INT.

```python
def test_modelo_remove_crossdock_e_limpa_dados(...):
    # destino sem CROSSDOCK ; Tabela214 com 1 linha de dados vazia ; "OBSERVAÇÃO" acrescentada em I8
def test_exporta_abas_e_formulas_preservadas(...):
    wb = load_workbook(saida)
    assert wb.sheetnames == ["PESO_CAP", "ROTAS_CAP", "PESO__INT", "ROTA_INT"]   # na ordem do modelo
    assert wb["ROTAS_CAP"]["D5"].value == "=PESO_CAP!E3"
def test_rotas_cap_linhas_e_codigo(...):
    # carro 1 TRUCK [11] ; carro 2 3/4 [16,19,485] -> B9=11, H9="3." ; B10..D10 = 16,19,485, H10="1."
    # Tabela214.ref == "B8:I10"
def test_rota_int_codigo_inteiro_e_ordem(...):   # H8 == 5 (CARRETA), J8 == 1
def test_peso_cap_rota_e_geracao(...):
    # loja 16: E=3416.8, F=2, G="AMBOS", H="HOJE" ; loja não alocada: F vazio, H="SOBRA"
def test_loja_dividida_gera_duas_linhas_no_peso(...):
    # 255 AEREO no carro 1 e PICK no carro 2 -> 2 linhas "255 - ..." com G "AEREO"/"PICK" e F 1/2
def test_separacao_e_observacao(...):   # carro só AEREO -> F="RETIRADA" e I contém "AEREO DA 255"
def test_pendencias_abaixo_da_tabela(...):
    # 2 linhas depois do fim da Tabela214: cabeçalho "PENDÊNCIAS (FALTA PESO)", depois 439/457 e o texto
    # "Precisamos de 2.7 tons para bater peso de 3/4" na coluna de OBSERVAÇÃO
def test_ton_totais_recebe_peso_total_da_regiao(...):   # ROTAS_CAP!E5 == soma do peso dos itens da CAPITAL
```

- [ ] **Passo 2: Rodar e ver falhar**

- [ ] **Passo 3: Implementar**

`criar_modelo`:
1. copia o arquivo de origem e remove a aba CROSSDOCK;
2. limpa os valores das linhas de dados das quatro tabelas principais;
3. reduz `table.ref` e `table.autoFilter.ref` para cabeçalho + 1 linha;
4. acrescenta a coluna `OBSERVAÇÃO` à `Tabela214`, preservando estilos e fórmulas.

`exportar_dia`:
1. carrega o modelo **sem** `data_only`;
2. escreve as linhas e ajusta `ref` e `autoFilter.ref` ao novo tamanho;
3. preenche DATA com `data.strftime("%d/%m")`;
4. ordena a aba PESO por número de ROTA, depois as pendências e por fim os não alocados (do mais pesado ao
   mais leve);
5. salva em `caminho_saida`.

- [ ] **Passo 4: Gerar o modelo real e conferir**

Rodar `py scripts/criar_modelo_rotas.py "Rotas/Rotas dia 19-11  .xlsx" Modelo_Rotas.xlsx` e abrir no Excel.
Esperado: 4 abas vazias, com os cabeçalhos e os contadores de veículo do topo intactos.

- [ ] **Passo 5: Rodar os testes e ver passar**

- [ ] **Passo 6: Commit**

`git add Modelo_Rotas.xlsx scripts roteirizacao/exportar.py tests/test_exportar.py && git commit -m "feat: exportação no layout diário do operador"`

---

### Tarefa 7: Integração no comando único

**Arquivos:**
- Modificar: `automacao.py`.
  - `executar_roteirizacao` passa a usar o pipeline novo.
  - Removidos: `otimizar_veiculos_rota_pura`, `processar_alocacao_rotas`, `exportar_para_excel_formatado`,
    `selecionar_menor_veiculo`, `obter_menor_veiculo_alvo`, `obter_capacidade_maxima_conjunto`, `ordenar_paradas`,
    `calcular_distancia_cd`, `ARQUIVO_SAIDA_PADRAO`, `PARAMETROS_FROTA` e as constantes usadas só por eles.
  - Mantidos: leitura do ERP, cadastro, `obter_restricoes_loja` e `obter_veiculos_compativeis`.
- Modificar: `README.md`. Reescrever as seções "Modelo Matemático", "Parâmetros da Frota" e "Estrutura da
  Planilha Gerada" com as regras novas (histórico, bloqueios, faixas, PICK/AÉREO e a saída).
- Remover: `scratch/benchmark_3dias_completo.py` e `scratch/executar_bateria_testes_rotas.py`. Eles dependem das
  funções removidas e são substituídos pelos testes e pela Tarefa 8.
- Criar: `tests/test_integracao.py`

**Interfaces:**
- Consome: todas as tarefas anteriores.
- Produz:
  `executar_roteirizacao(caminho_entrada=ARQUIVO_ENTRADA_PADRAO, pasta_saida=DIRETORIO_BASE, caminho_enderecos=ARQUIVO_ENDERECOS_PADRAO, pasta_rotas=<DIRETORIO_BASE>/Rotas, caminho_modelo=<DIRETORIO_BASE>/Modelo_Rotas.xlsx, caminho_bloqueios=<DIRETORIO_BASE>/Bloqueios_Combinacao.xlsx, data: date | None = None) -> bool`

- [ ] **Passo 1: Escrever os testes que falham**

```python
def test_ponta_a_ponta(tmp_path, fabrica_dia, ...):
    # ERP sintético com 11 (HOJE 8000) e 502 (HOJE 3000) ; histórico com [11,502] 2x
    ok = executar_roteirizacao(erp, str(tmp_path), cad, pasta_rotas, modelo, bloq, data=date(2026, 12, 1))
    assert ok and (tmp_path / "Rotas dia 01-12 (automatico).xlsx").exists()
    assert not any("automatico" in n for n in os.listdir(pasta_rotas))
def test_excel_aberto_retorna_false_com_mensagem(monkeypatch, capsys, ...):
    # exportar_dia levanta PermissionError -> False e "ARQUIVO EM USO" no stdout, sem "Traceback"
def test_resumo_no_console(capsys, ...):   # imprime "Veículos por tipo", "Peso pendente" e "Precisamos de"
```

- [ ] **Passo 2: Rodar e ver falhar**

- [ ] **Passo 3: Implementar**

`executar_roteirizacao` segue esta ordem:
1. `localizar_aba_e_cabecalho` e `carregar_dados_frios`;
2. `obter_base_enderecos`, mais o laço atual que sobrescreve rota e região pelo cadastro;
3. `construir_itens`;
4. `carregar_historico(pasta_rotas, <DIRETORIO_BASE>/historico_cache.json)` e `calcular_faixas`;
5. `carregar_bloqueios` e `Regras`;
6. `montar_dia`;
7. `exportar_dia`;
8. resumo no console.

Os blocos `except` atuais continuam. A mensagem de arquivo em uso passa a citar também `Modelo_Rotas.xlsx` e
`Bloqueios_Combinacao.xlsx`. O `.bat` não muda.

- [ ] **Passo 4: Rodar a suíte inteira**

Rodar `py -m pytest -v`. Tudo deve passar.

- [ ] **Passo 5: Rodar de verdade**

Rodar `py automacao.py`. Esperado:
- o arquivo `Rotas dia DD-MM (automatico).xlsx` aparece na raiz e o resumo sai no console;
- no Excel, 34 e 30 não estão juntas e há pendências com "Precisamos de".

- [ ] **Passo 6: Commit**

`git commit -m "feat: comando único usa roteirização baseada no histórico"`

---

### Tarefa 8: Benchmark deixando um dia de fora

**Arquivos:**
- Criar: `roteirizacao/benchmark.py`, `scripts/benchmark_historico.py`, `tests/test_benchmark.py`

**Interfaces:**
- Consome: `ler_arquivo_historico`, `carregar_historico(excluir=...)`, `calcular_faixas`, `Regras`, `montar_dia`.
- Produz:
  - `demanda_do_dia(dia: DiaHistorico, base_enderecos: dict) -> list[ItemCarga]`.
    - GERACAO que começa com `HOJE` → `peso_hoje=peso`; qualquer outra → SOBRA (`peso_hoje=0`).
    - `peso_aereo = 0`, porque o histórico não traz essa quebra de forma confiável.
  - `comparar(real: DiaHistorico, auto: ResultadoDia, hist_treino: Historico, bloqueios) -> dict`, com as chaves:

| Chave | O que mede |
|---|---|
| `pct_peso_hoje` | % do peso de HOJE que foi roteirizado |
| `carros_real`, `carros_auto` | número de carros de cada lado |
| `por_tipo_real`, `por_tipo_auto` | contagem de carros por veículo |
| `pct_carros_iguais` | carros automáticos com o mesmo conjunto de lojas de algum carro real |
| `pct_ate_1_diferenca` | carros com diferença simétrica ≤ 1 loja |
| `pares_proibidos` | carros automáticos com algum par não permitido no histórico de treino ou bloqueado |

- [ ] **Passo 1: Escrever os testes que falham**

```python
def test_demanda_do_dia_hoje_e_sobra(): ...      # HOJE -> tem_hoje ; SOBRA -> peso_hoje 0
def test_comparar_carros_iguais_e_diferenca():
    # real [[11,502],[16,19]] ; auto [[11,502],[16,19,485]] -> pct_carros_iguais 50, pct_ate_1_diferenca 100
def test_pares_proibidos_conta_par_fora_do_treino(): ...
```

- [ ] **Passo 2: Rodar e ver falhar**
- [ ] **Passo 3: Implementar**
- [ ] **Passo 4: Rodar e ver passar**

- [ ] **Passo 5: Rodar no histórico real**

Rodar `py scripts/benchmark_historico.py --ultimos 20`. Para cada um dos 20 dias mais recentes, o script treina
sem aquele dia, monta as rotas e imprime uma linha por dia, mais a média.

Esperado:
- **Critério de aceite:** `pares_proibidos == 0` em todos os dias. Se falhar, a Tarefa 5 está errada.
- **Informativo** (vai para o relatório ao operador): % do peso de HOJE, carros automáticos vs. reais e % de
  carros iguais.

- [ ] **Passo 6: Commit**

`git commit -m "feat: benchmark leave-one-out contra o histórico"`
