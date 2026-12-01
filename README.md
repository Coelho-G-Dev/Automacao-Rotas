# Otimizador de Rotas e Alocação de Frota — Setor de Frios

[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg?style=flat&logo=python&logoColor=white)](https://www.python.org/)
[![Pandas](https://img.shields.io/badge/Pandas-2.0%2B-150458.svg?style=flat&logo=pandas&logoColor=white)](https://pandas.pydata.org/)
[![OpenPyXL](https://img.shields.io/badge/OpenPyXL-3.1%2B-217346.svg?style=flat&logo=microsoftexcel&logoColor=white)](https://openpyxl.readthedocs.io/)
[![Logistics](https://img.shields.io/badge/Operations-Fleet%20Optimization-EA580C.svg?style=flat)](https://github.com/Coelho-G-Dev/Automacao-Rotas)
[![License](https://img.shields.io/badge/License-MIT-059669.svg?style=flat)](https://opensource.org/licenses/MIT)

Script em Python para automação da roteirização e consolidação de cargas da expedição de produtos frigorificados (resfriados e congelados) a partir dos relatórios de separação do ERP.

O objetivo é reproduzir a montagem de carros do operador: usar as combinações de lojas e as faixas de peso do histórico, respeitar as restrições de veículo de cada loja e apontar o que falta de peso para fechar cada carro.

---

## Como as rotas são montadas

A montagem imita o que o operador faz na planilha diária, e não um modelo de otimização. As combinações e as faixas de peso vêm do histórico real, lido da pasta `Rotas/`.

### Histórico e combinações permitidas

- Todos os `.xlsx` de `Rotas/` são lidos, exceto temporários (`~$`) e arquivos com "Copia" ou "Teste" no nome. Os arquivos `Rotas dia ... (automatico).xlsx` são gravados fora de `Rotas/`, para que uma rota não revisada não vire histórico.
- De cada arquivo sai, por região (Capital e Interior), a lista de carros (1ª a 4ª entrega mais veículo) e o peso de cada loja.
- Pendências não são carros: a leitura para no título `PENDÊNCIAS` (uma loja anotada como "18- Pendencia de ontem" continua sendo a loja 18) e pula linhas com "Precisa…", "Precisamos…", "falta…", "gerar mais" ou "Necessidade…", para que grupos que não embarcaram não ensinem pares nem faixas de peso.
- Arquivos de conteúdo idêntico (o arquivo de ontem copiado com o nome de hoje) contam uma vez só; fica o de data mais recente e o console avisa `Dias com conteúdo idêntico: A = B`. O arquivo com a data do próprio dia da execução é ignorado, porque costuma ser a cópia de ontem ainda em edição.
- O cache `historico_cache.json` tem versão; quando a leitura muda, ele é refeito sozinho. Se não puder ser gravado, o console avisa e a execução segue.
- Duas lojas só podem ir no mesmo carro se já foram juntas pelo menos 2 vezes na mesma região. Num carro de 3 ou 4 lojas, todos os pares precisam ser permitidos.
- Lojas que mudaram de número (410 → 487, 412 → 482, 408 → 484, 409 → 486) são lidas com o número novo, no histórico e no relatório do ERP, para as combinações antigas continuarem valendo. A lista fica em `LOJAS_RENUMERADAS`, em `roteirizacao/config.py`.
- `Bloqueios_Combinacao.xlsx` (colunas Loja A, Loja B, Motivo) tem prioridade sobre o histórico. Na primeira execução é criado com o par 34 + 30. O operador pode editar o arquivo. Se a 1ª linha não tiver as colunas Loja A e Loja B, o console avisa e nenhum bloqueio é aplicado.
- Loja sem histórico: na Capital sai sozinha se fechar um veículo, senão vai para as pendências. No Interior pode combinar com lojas do mesmo corredor do cadastro.
- O resultado da leitura fica em `historico_cache.json` e só é recalculado quando um arquivo de `Rotas/` muda.

### Faixas de peso por veículo

Para cada região e veículo, a faixa vai do percentil 5 ao 95 dos pesos do histórico. O Bitruck vai até o máximo já visto. Com menos de 8 carros no histórico para um veículo, vale a faixa padrão de `roteirizacao/config.py`. Uma carga que cai entre duas faixas tenta outras parceiras e, se nada fechar, vai para as pendências.

### Montagem do dia

1. As lojas com pedido de HOJE são as âncoras, da mais pesada para a mais leve. O URGENTE viaja junto com o HOJE.
2. Cada âncora recebe parceiras permitidas e ainda livres, até 4 entregas, de modo que o peso caia na faixa de um veículo permitido pelo cadastro. Desempate: mais peso de HOJE, combinação mais frequente no histórico, menor veículo.
3. Lojas só com SOBRA entram como complemento. Um carro só de SOBRA só sai com 12 t ou mais.
4. PICK e AÉREO vêm da coluna PESQUISA do relatório do ERP: RETIRADA entra na regra do AÉREO e REPOSICAO na regra do PICK (sem a coluna PESQUISA, usa PESO_AEREO). A loja só é dividida quando o AÉREO sozinho fecha um carro. O AÉREO sai em carro próprio (SEPARAÇÃO = RETIRADA) e o PICK volta para a montagem (SEPARAÇÃO = SEPARAÇÃO).
5. O que não fecha carro vai para as pendências, com a observação "Precisamos de X tons para bater peso de <VEÍCULO>".

---

## Parâmetros da Frota

Os valores abaixo são os padrões usados quando o histórico tem poucos carros do veículo. Com histórico suficiente, as faixas são recalculadas a cada execução.

| Veículo | Faixa padrão (kg) | Atuação |
| :--- | :---: | :--- |
| **3/4** | 5.000 a 6.100 | Capital |
| **Toco** | 8.000 a 9.100 | Capital e Interior |
| **Truck** | 12.000 a 14.100 | Capital e Interior |
| **Bitruck** | 15.500 a 16.100 | Capital e Interior (exceto lojas com restrição) |
| **Carreta** | 24.000 a 28.100 | Interior e Capital (1 loja, ou par que já saiu em Carreta no histórico) |

Valem também o limite de 4 entregas por carro e as restrições de veículo de cada loja (`roteirizacao/restricoes.py` e coluna "Restrição Veículo" do `Cadastro_Lojas_Enderecos.xlsx`). Num carro com várias lojas, o veículo precisa ser permitido para todas:

| Restrição | Lojas | Veículos permitidos |
| :--- | :--- | :--- |
| Somente Carreta | Ceará / Transferência | Carreta |
| Somente 3/4 | 411, 418 | 3/4 |
| Somente Toco | 560 | 3/4, Toco |
| De Toco para cima | 434, 435, 451, 454, 457, 459, 461 | Toco, Truck, Bitruck, Carreta |
| Não entra Bitruck | 400 a 499 (exceto as acima), 27, 415 | 3/4, Toco, Truck, Carreta |

Exemplo: 439 + 457 nunca sai em 3/4, porque a 457 é "De Toco para cima"; se o peso não fechar um Toco, o grupo vai para as pendências com o que falta para o Toco.

---

## Corredores Rodoviários (Interior)

As entregas do Interior são agrupadas respeitando os eixos de transporte:

- **Corredor 1 (Lençóis / BR-402)**: Rosário, Barreirinhas, Tutóia.
- **Corredor 2 (Baixada / MA-014)**: Arari, Viana, Pinheiro, Santa Helena, Cururupu.
- **Corredor 3 (BR-222 / Baixo Parnaíba)**: Itapecuru, Vargem Grande, Chapadinha, Urbano Santos, Coelho Neto e Parnaíba (PI).
- **Corredor 4 (Centro / BR-135 e BR-316)**: Miranda do Norte, São Mateus, Coroatá, Codó.
- **Corredor 5 (Leste / BR-316)**: Caxias, Timon, Teresina (PI), Floriano (PI).
- **Polo Transferência Ceará**: Fortaleza e região metropolitana, Sobral, Piripiri (PI) — exclusivo Carreta.

---

## Estrutura da Planilha Gerada

O comando grava `Rotas dia DD-MM (automatico).xlsx` na pasta do projeto, a partir de `Modelo_Rotas.xlsx`. Se esse arquivo já existir (por exemplo, já revisado), ele não é sobrescrito: a nova execução grava `(automatico 2)`, `(automatico 3)` e assim por diante, e mostra o caminho no console. O modelo mantém as tabelas, fórmulas e formatação do arquivo diário. O script só preenche os dados:

- **`ROTAS_CAP` e `ROTA_INT`**: um carro por linha, com 1ª a 4ª entrega, SEPARAÇÃO (AMBOS, SEPARAÇÃO ou RETIRADA), DATA, VEICULO (o nome do veículo exatamente como nos cabeçalhos dos contadores B1:F1 do modelo: `3/4.`, `TOCO`, `TRUCK`, `BITRUCK`, `CARRETA`, para os contadores COUNTIF e o TOTAL funcionarem) e observação. Abaixo da tabela ficam as pendências.
- **`PESO_CAP` e `PESO__INT`**: uma linha por loja (duas quando há divisão PICK/AÉREO), com itens, quantidade, peso, número do carro, categoria e geração (HOJE ou SOBRA). Lojas sem carro ficam com a coluna ROTA vazia.

O operador confere o arquivo, ajusta o que for preciso e salva a versão final em `Rotas/`, que passa a fazer parte do histórico.

---

## Instalação e Execução

### Pré-requisitos
- Python 3.10 ou superior

### Instalação
Os dados da empresa não ficam no repositório (`.gitignore`): pasta `Rotas/`, arquivos `Rotas*`, `Todas_as_Rotas*`, `Cadastro_Lojas_Enderecos.xlsx`, `Bloqueios_Combinacao.xlsx` e `Modelo_Rotas.xlsx`. Numa instalação nova, copie esses arquivos da máquina da operação. O `Modelo_Rotas.xlsx` também pode ser recriado a partir de um arquivo diário: `py scripts/criar_modelo_rotas.py "Rotas/Rotas dia 19-11  .xlsx" Modelo_Rotas.xlsx`. O `Bloqueios_Combinacao.xlsx` é criado sozinho na primeira execução.

```bash
git clone https://github.com/Coelho-G-Dev/Automacao-Rotas.git
cd Automacao-Rotas
pip install -r requirements.txt
pip install -r requirements-dev.txt   # somente para rodar os testes
```

### Execução
Pelo terminal:
```bash
python automacao.py
```
Ou no Windows executando o arquivo `executar_roteirizacao.bat`.

### Uso diário
1. Coloque o relatório de separação do ERP do dia na pasta do projeto e execute o `executar_roteirizacao.bat`.
2. Abra `Rotas dia DD-MM (automatico).xlsx` (ou o `(automatico N)` mais recente indicado no console).
3. Confira os carros e as pendências ("Precisamos de X tons…"), ajuste o que for preciso e salve a versão final em `Rotas/` com o nome de sempre (`Rotas dia DD-MM.xlsx`). Ela passa a ensinar o script a partir do dia seguinte.
4. Para proibir uma combinação, acrescente a dupla em `Bloqueios_Combinacao.xlsx`.

Quando encontra uma loja nova, o script acrescenta a loja ao `Cadastro_Lojas_Enderecos.xlsx`.

---

## Pontos em Validação

- **Mix de veículos:** comparado com o histórico, o script usa mais Bitruck e Carreta e menos Truck, porque cada âncora (a loja mais pesada) é completada até a maior faixa que fecha. É o próximo ajuste de calibragem.
- **Encarte:** o peso de encarte considera os valores de PRIMEIRO a QUINTO do relatório.
- **Pendências no histórico:** linhas anotadas com "Precisa…" são puladas na leitura; isso também descarta carros reais com observações como "PRECISA SER UM CARRO GRANDE".

---

## Testes e Validação

```bash
py -m pytest
```

Os testes ficam em `tests/` e cobrem leitura do histórico, combinações e bloqueios, montagem dos carros, exportação e o fluxo completo. Para validar as rotas geradas contra o histórico real:

```bash
py scripts/benchmark_historico.py --ultimos 20
```

O script treina com todos os dias de `Rotas/` menos o dia testado (leave-one-out), monta as rotas daquele dia e imprime, por dia, o % do peso de HOJE roteirizado, carros reais vs. automáticos, % de carros idênticos, % de carros com no máximo 1 loja de diferença e `pares_proibidos` (que deve ser 0). Termina com código 1 se algum dia tiver par proibido. Opções: `--ultimos N` (padrão 20) e `--pasta Rotas`. Não altera planilhas; pode atualizar o cache `historico_cache.json`.

---

## Licença

Distribuído sob licença MIT. Veja `LICENSE` para mais informações.
