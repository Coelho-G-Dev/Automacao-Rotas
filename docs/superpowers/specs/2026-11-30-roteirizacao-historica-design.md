# Roteirização de Frios baseada no histórico real — Design

Data: 30/11/2026 · Status: rascunho para aprovação

## 1. Intenção

Hoje o operador gasta de 40 a 60 minutos por dia montando à mão as rotas de Frios
(Capital e Interior). O `automacao.py` atual não substitui esse trabalho, porque
monta carros que não batem com a operação real. Dois exemplos:

- Ele só junta lojas da mesma **Rota Padrão** do cadastro. Em 99 dias de histórico
  (`Rotas/`), porém, 77% dos carros multi-loja da Capital misturam rotas padrão.
- No benchmark de 26/09, ele roteirizou só 61% do peso, em 8 carros. O operador
  usou 12 carros.

O objetivo é que **um único comando** (duplo clique em `executar_roteirizacao.bat`)
gere a planilha do dia **no mesmo formato que o operador já usa**. As rotas devem
ser realistas o bastante para que ele apenas confira e ajuste.

O operador montou carros por 99 dias, e isso já é, na prática, o mapa de quais
combinações o Transporte aceita. O script deve aprender com esse histórico, em vez
de depender de regras fixas de corredor.

## 2. Objetivos, não-objetivos, anti-objetivos

**Objetivos**
- Gerar, a partir do relatório do ERP (`Acomp_EvoluSep.xlsx`), as rotas do dia para
  Capital e Interior com um comando.
- Combinar lojas só como o operador já combina. A combinação que manda é a de peso
  complementar, limitada às duplas vistas no histórico.
- Escolher o veículo pelo peso que a carga deu (não existe limite de frota por tipo).
- Entregar as abas `PESO_CAP`, `ROTAS_CAP`, `PESO__INT` e `ROTA_INT` no layout atual.
- Mostrar, para o que não fechou carro, **quantas toneladas faltam**. O operador leva
  isso à gerência.
- Preencher a coluna SEPARAÇÃO como o operador faz: SEPARAÇÃO = só PICK,
  RETIRADA = só AÉREO, AMBOS = PICK + AÉREO juntos. Encarte e Seção aparecem como
  informação.

**Não-objetivos**
- A aba CROSSDOCK fica fora do escopo.
- Não há otimização de distância nem mapa: não é preciso preencher lat/long.
- O script não decide sozinho mandar um carro abaixo do piso nem segurar uma loja.
  Essa decisão é da gerência.
- Encarte, Seção e Retirada **não** mudam a montagem dos carros por padrão. Essas
  informações servem só para visão.

**Anti-objetivos** (o projeto falha se, mesmo funcionando, fizer isto)
- Juntar lojas que o Transporte nunca aceitou, como **34 + 30** (Renascença + Bacanga,
  0 ocorrências em 99 dias).
- Juntar lojas de corredores distantes no Interior.
- Gerar um layout novo que o operador precise aprender.
- Deixar peso de HOJE parado sem dizer quanto falta.

## 3. O que o histórico mostra (base das regras)

Análise exploratória de 99 arquivos em `Rotas/`, feita durante o design:

| Fato | Capital | Interior |
|---|---|---|
| Carros com 1 / 2 / 3 / 4 lojas | 294 / 334 / 381 / 111 | 120 / 329 / 197 / 70 |
| Carros multi-loja que misturam Rota Padrão | 635 de 826 (77%) | 144 de 596 (24%) |
| Ocorrências de loja dividida em mais de um carro | 143 | 77 |
| Lojas marcadas "SOBRA" que foram embarcadas | 231 | 134 |

Faixas de peso reais por veículo, no formato p10 – mediana – p90 (só carros sem loja
dividida):

| Veículo | Capital | Interior |
|---|---|---|
| 3/4 | 4.334 – 5.299 – 6.404 | (raro) |
| Toco | 7.106 – 8.322 – 9.529 | 5.679 – 8.182 – 9.918 |
| Truck | 10.084 – 12.247 – 14.286 | 9.697 – 12.191 – 14.898 |
| Bitruck | 14.617 – 15.667 – 16.882 | 14.659 – 16.315 – 17.629 |
| Carreta | 22.530 – 25.055 – 27.631 | 20.319 – 25.113 – 28.460 |

Cada loja tem poucas parceiras e elas são estáveis:

- **Loja 30:** 408 (42×), 23 (35×), 539 (22×), 200 (14×), 484 (10×)
- **Loja 34:** 2061 (18×), 7 (14×), 350 (9×)
- **Interior:** 39+251 (44×), 215+451 (37×), 258+560 (35×)

## 4. Abordagens consideradas

- **A. Evoluir o `automacao.py`, com o histórico como regra de combinação.**
  ✅ **Escolhida pelo operador.** Aproveita a leitura do ERP, o cadastro e as
  restrições de veículo que já existem. O núcleo muda de "rota pura por Rota Padrão"
  para "só junta quem já andou junto + o peso fecha o carro". O histórico se renova
  sozinho a cada arquivo salvo em `Rotas/`. Limitação: o script não inventa uma
  combinação boa que o operador nunca fez.
- **B. Zonas fixas por bairro definidas à mão.** É transparente, mas exige montar e
  manter zonas, que ficam rígidas ou largas demais. É o mesmo defeito da Rota Padrão
  atual. Descartada.
- **C. Otimizador de distância (VRP com mapa).** Exige coordenadas e matriz de
  distâncias, gera rotas que o Transporte estranharia e é pesado demais para o
  problema real (peso + combinações aceitas). Descartada.

## 5. O que foi decidido com o operador

1. **Regra principal de combinação: peso complementar do carro.** Uma loja âncora
   (pedido de HOJE, maior peso) é completada com outras até o peso cair na faixa
   de um veículo.
2. **Combinação permitida = dupla que já existe no histórico**, tanto na Capital
   quanto no Interior. No Interior isso respeita o distanciamento: o Transporte não
   atende rotas distantes, e o histórico só contém o que ele aceitou. O operador
   confirmou que "Interior ficou adequado".
3. **Capital exige o mesmo cuidado:** combinações irreais como 34 + 30 não podem sair.
4. **Veículo escolhido pelo peso**, sem limite de frota disponível por tipo.
5. **O que não fecha carro** vira uma observação com quantas toneladas faltam. O
   operador decide com a gerência.
6. **A saída tem as mesmas abas e o mesmo layout** do arquivo diário.
7. **A aba CROSSDOCK está fora.**
8. **Encarte e Seção** são atípicos, mas devem aparecer no resultado como informação.
9. **Divisão de loja = PICK / AÉREO, nunca corte por peso.** O AÉREO é separado só
   quando sozinho fecha um carro. Nesse caso, o PICK da mesma loja vai em outra rota
   viável, ou seja, combinado com lojas compatíveis.
10. **Faixas de peso = o que o operador desenhou** (histórico). O Bitruck pode levar
    mais, dependendo do tamanho do veículo.
11. **Prioridade é sempre o HOJE.** Quando a mesma loja tem HOJE e URGENTE, os dois
    pesos vão juntos no mesmo carro.
12. **Significado da coluna SEPARAÇÃO:** SEPARAÇÃO = PICK, RETIRADA = AÉREO,
    AMBOS = os dois juntos.

## 6. Comportamento detalhado

### 6.1 Entrada
- O relatório do ERP `Acomp_EvoluSep.xlsx` é lido pela lógica atual
  (`localizar_aba_e_cabecalho`, `carregar_dados_frios`): filtro de CONGELADOS e
  RESFRIADOS, exclusão das lojas de 4 dígitos exceto as 14xx e a 2061, e
  classificação HOJE / NO PRAZO / URGENTE por `Dias Carregamento`.
- O cadastro `Cadastro_Lojas_Enderecos.xlsx` fornece região, corredor e restrição de
  veículo, como hoje.
- O histórico vem de todos os `.xlsx` em `Rotas/`. São ignorados os arquivos com
  "Copia" ou "Teste" no nome (*decisão minha*: pares inventados em teste não podem
  virar combinação permitida) e os temporários `~$`.
- O peso de cada loja é quebrado em **PICK** e **AÉREO** pelas colunas `PESO_PIQUE`
  e `PESO_AEREO` do ERP. Se o ERP não trouxer essa quebra para alguma linha, a linha
  conta como PICK.

### 6.2 Tabela de combinações (aprendida)
- Para cada arquivo do histórico, lê o bloco principal de `ROTAS_CAP`/`ROTA_CAP` e de
  `ROTA_INT`: 1ª a 4ª entrega mais VEICULO. Conta quantas vezes cada par de lojas
  foi no mesmo carro, separado por região.
- **Par permitido:** frequência ≥ 2 (*decisão minha*: uma ocorrência isolada pode ter
  sido exceção) **e** fora da lista de bloqueio.
- **Carro com 3 ou 4 lojas:** *todos* os pares do carro precisam ser permitidos
  (*decisão minha*: evita cadeias A–B–C com A longe de C).
- **Lista de bloqueio:** um arquivo editável pelo operador (`Bloqueios_Combinacao.xlsx`,
  colunas Loja A, Loja B, Motivo) que vence o histórico. Começa com 34 + 30.
- **Cache:** a tabela é salva em um arquivo e só é recalculada quando surge ou muda
  um arquivo em `Rotas/`, para o comando continuar rápido.
- **Loja sem histórico:** na Capital, sai sozinha se fechar um veículo; se não fechar,
  vai para pendências marcada "loja sem histórico de combinação". No Interior, pode
  combinar com lojas do mesmo corredor do cadastro (*decisão minha*: preserva a regra
  de corredor para lojas novas).

### 6.3 Faixas de peso por veículo
- As faixas seguem o que o operador desenhou. O padrão é **p5 a p95 do histórico**,
  por região e veículo (seção 3), com exceção do Bitruck. *Decisão minha:* uma faixa
  um pouco mais larga que p10–p90 cobre a maior parte do que ele realmente faz sem
  aceitar os extremos.
  - **Teto do Bitruck:** vai até o **máximo já visto no histórico** (~17,3 t na
    Capital, ~18,4 t no Interior). O operador disse que o Bitruck leva mais,
    dependendo do tamanho do veículo.
- Os valores ficam em uma tabela de configuração fácil de editar, no topo do script
  ou em uma planilha, e não espalhados pelo código.
- **Carga que cai num buraco entre faixas** (ex.: 19 t, acima do Bitruck e abaixo da
  Carreta): o script primeiro tenta outra combinação de parceiras. Depois tenta
  separar o AÉREO, conforme 6.4.3. Se nada fechar, a carga vai para pendências com
  "faltam X tons" para o veículo de cima (*decisão minha*).
- As restrições de loja do cadastro continuam valendo ("Somente 3/4", "Somente Toco",
  "De Toco para cima", "Não entra Bitruck", "Somente Carreta" para o CE), assim como
  o limite de 4 entregas e a Carreta da Capital com 1 loja.
  - **Exceção: carreta na Capital.** O histórico tem Carretas da Capital com 2 lojas.
    *Decisão minha:* manter o limite de 1 loja, salvo se o par aparecer no histórico
    em Carreta.

### 6.4 Montagem dos carros (por região)
1. **Âncoras:** lojas com peso de HOJE, ordenadas da mais pesada para a mais leve.
   - **Loja com HOJE + URGENTE ou NO PRAZO:** viaja com o peso inteiro, e o URGENTE
     vai junto com o HOJE.
   - **Loja só com URGENTE ou NO PRAZO:** não é âncora. Serve como complemento, com o
     URGENTE preferido sobre o NO PRAZO (*decisão minha*), e não entra na conta de
     "faltam X tons".
2. **Montagem de cada carro:** para cada âncora ainda não alocada, monta o carro com
   parceiras compatíveis (6.2) e ainda livres, até 4 entregas. O peso total precisa
   cair na faixa de algum veículo permitido (6.3).
   - **Desempate**, em ordem: (a) mais peso de HOJE embarcado; (b) soma da frequência
     histórica dos pares (a combinação mais habitual); (c) menor veículo que fecha.
3. **Divisão PICK / AÉREO:** a loja só é dividida quando o **AÉREO sozinho fecha um
   carro**, ou seja, cai na faixa de algum veículo permitido.
   - O AÉREO sai em carro próprio, com SEPARAÇÃO = RETIRADA.
   - O PICK volta para a montagem como uma "loja" a mais, com SEPARAÇÃO = SEPARAÇÃO.
     Ele é combinado com parceiras compatíveis da mesma loja, pelas regras de 6.2, ou
     vai para pendências.
   - Nunca há corte por peso nem "Parcial".
   - A regra fixa da loja 96 (Truck de 12 t) é **removida**: a loja segue a regra
     geral.
   - Nas células de entrega, a loja aparece como `29` com OBSERVAÇÃO "AEREO DA 29" /
     "PICK DA 29", no estilo do operador.
4. **SOBRA (sem pedido HOJE):** entra como complemento de carros com âncora de HOJE.
   Um carro formado só por SOBRA só sai se fechar um veículo de pelo menos 12 t
   (regra atual mantida).
5. **Pendências:** lojas de HOJE que não fecharam carro são agrupadas pela melhor
   combinação parcial compatível. Cada grupo recebe a observação no estilo do
   operador: "Precisamos de X tons para bater peso de <VEÍCULO>". O alvo é o menor
   veículo cuja faixa o grupo mais se aproxima.

### 6.5 Saída
- **Arquivo:** `Rotas dia DD-MM (automatico).xlsx`, salvo na **raiz do projeto, fora
  de `Rotas/`** (*decisão minha*). Assim uma rota não revisada não vira histórico. O
  operador confere, ajusta e salva a versão final em `Rotas/`, como já faz hoje.
- **Layout:** gerado a partir de um **modelo**, uma cópia limpa de um arquivo diário
  recente (`Modelo_Rotas.xlsx`). As tabelas, fórmulas (COUNTIF, SUBTOTAL, PREV. SOBRA)
  e formatação são preservadas, e o script só preenche dados.
- **`PESO_CAP` / `PESO__INT`:** LOJA (código - nome), QTDITENS, QUANTIDADE, PESOBRUTO,
  ROTA (número do carro do dia), CATEGORIA/SEPARAÇÃO, GERACAO (HOJE/SOBRA).
  - Cada loja ocupa uma linha com AMBOS.
  - Uma loja dividida ocupa duas linhas, PICK e AÉREO, cada uma com a sua ROTA, como
    nos arquivos antigos.
  - As lojas não alocadas ficam com ROTA vazia, como hoje.
- **`ROTAS_CAP` / `ROTA_INT`:** um carro por linha, com 1ª a 4ª entrega, SEPARAÇÃO,
  DATA, VEICULO no código usado nos arquivos recentes (`1.`=3/4, `2.`=Toco,
  `3.`=Truck, `4.`=Bitruck, `5.`=Carreta) e OBSERVAÇÃO. No bloco de baixo ficam as
  pendências com "faltam X tons".
- **SEPARAÇÃO:** segue o significado do operador. **AMBOS** = PICK + AÉREO juntos
  (o padrão). **SEPARAÇÃO** = só o PICK da loja. **RETIRADA** = só o AÉREO.
- **Encarte e Seção:** a OBSERVAÇÃO do carro mostra os kg de Encarte quando houver,
  com base em `Aniversario.ENCARTE` (*decisão minha* sobre onde exibir). Esses dados
  não afetam a montagem.
- **Abas antigas:** as 6 abas atuais do `Prototipo_Rotas_Frios.xlsx` deixam de ser a
  saída principal.

### 6.6 Comando único
- O `executar_roteirizacao.bat` continua sendo o ponto de entrada, sem perguntas.
- O console mostra um resumo: carros por tipo, peso roteirizado e pendente, e
  toneladas faltantes por grupo pendente.

## 7. Restrições
- Windows, Python 3.13 via `py`, pandas e openpyxl (sem dependências novas pesadas).
- O ERP tem cerca de 108 mil linhas, e o comando inteiro deve rodar em poucos minutos.
- Os arquivos do histórico têm nomes inconsistentes ("Rotas dia 03-10  .xlsx",
  "Rotas_ 02-06.xlsx") e o layout variou ao longo dos meses: `ROTA_CAP` vs
  `ROTAS_CAP`, colunas extras, VEICULO por nome ou por código. O leitor do histórico
  precisa tolerar essas variações.
- Os arquivos podem estar abertos no Excel, e a mensagem atual de "feche o arquivo"
  deve ser mantida.

## 8. Como saber que funcionou
- **Benchmark contra o histórico:** para vários dias reais, reconstrói a demanda a
  partir de `PESO_CAP`/`PESO__INT`, roda o motor *sem* aquele dia na tabela de
  combinações (deixar-um-fora) e compara com o que o operador fez. As métricas são:
  - % do peso de HOJE roteirizado
  - número de carros por tipo
  - % de carros idênticos ou com até 1 loja de diferença
  - **zero** carros com par fora do histórico ou bloqueado
- **Testes das regras:** 34 + 30 nunca sai junto; as restrições de veículo do
  cadastro são respeitadas; nenhum carro tem mais de 4 entregas; as pendências
  mostram as toneladas faltantes.

## 9. Fica a critério de quem construir
- O algoritmo exato de busca, que pode reaproveitar a busca combinatória de
  `otimizar_veiculos_rota_pura` restrita às parceiras compatíveis da âncora.
- O formato do cache da tabela de combinações.
- Como gerar o `Modelo_Rotas.xlsx` a partir de um arquivo recente.
- A organização do código em módulos e o que fazer com os scripts em `scratch/`.
