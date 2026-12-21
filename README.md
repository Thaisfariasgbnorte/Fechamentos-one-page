# One Page Pós-Vendas — Grupo Bastazini

Página única (HTML) com os indicadores de pós-vendas gerada a partir da planilha mãe
`INDICADORES_POS_VENDA_planilha_mae.xlsx`.

## Como atualizar

1. Faça os lançamentos do mês na planilha (veja a aba LEIA-ME) e **salve no Excel**
   (o gerador lê os valores já calculados pelas fórmulas).
2. Rode:

   ```bash
   pip install openpyxl
   python3 gerar_one_page.py caminho/da/planilha.xlsx index.html

   O topo da página e do PDF mostra "Dados atualizados em" com a data e a hora em que a página foi gerada
   (horário de Brasília). Para usar outra data, passe-a como terceiro valor, entre aspas.
   ```

3. Abra `index.html` no navegador.

## O que a página mostra

- **Indicadores do mês**: faturamento, margem bruta, passagens, ticket médio, Retorno e Chamado (abas RETORNO e CHAMADO; antes FFV e DID) —
  realizado, meta, % da meta (verde/amarelo/vermelho pelas faixas da CONFIGURAÇÃO),
  variação vs mês anterior e acumulado/média do ano.
- **1/2 Resultados**: desempenho por loja, evolução mensal (meta × realizado) por indicador,
  conclusões automáticas e comentários lançados nas abas.
- **2/2 Oficina**: mão de obra × peças por loja e top 10 consultores do mês escolhido
  (exports Linx/NBS de cada mês + loja da aba LIGAÇÃO EXPORTS), estoque de peças e
  programas de qualidade da montadora. Mês sem export ou estoque usa o último lançado.

No topo, escolha o período e a visão (consolidado ou uma loja); clicar numa loja da tabela também muda a visão.
O período pode ser um atalho (último mês, 1º a 4º trimestre, ano todo) ou qualquer combinação de meses:
clicar num mês soma ou tira esse mês. Com vários meses, faturamento e passagens são somados, a margem é
ponderada pelo faturamento, o ticket pelas passagens e os demais indicadores usam média simples; a
variação compara com o período anterior de mesmo tamanho (em p.p. para indicadores em %).

**Ordenar**: clique no título de qualquer coluna das tabelas para ordenar do maior para o menor; clique de
novo para menor→maior e uma terceira vez para voltar à ordem original. No ranking de consultores, os títulos
Pass., Total oficina e Ticket escolhem por qual valor o top 10 é montado (maiores ou menores).

**Exportar PDF** gera 2 páginas A4 paisagem (resultados; oficina, estoque e qualidade) do período e da
visão escolhidos. Escolhendo uma loja, todas as tabelas mostram só aquela loja.

**Comentários e ações do gerente**: único campo editável da página, um texto por período e visão.
No claude.ai fica salvo para todos que abrem a página; aberto como arquivo, só no próprio navegador.

**2026 × 2025**: a aba BASE 2025 (depois de TICKET MÉDIO) tem, para faturamento, margem, passagens e
ticket, um quadro amarelo para digitar 2025 e o quadro "VARIAÇÃO 2026 x 2025" calculado mês a mês.
Com 2025 preenchido, os cartões mostram a variação "vs 2025" e o gráfico mensal ganha a linha tracejada de 2025.

Porcentagens aparecem sem casa decimal (98,8% → 99%).

**Nomes de consultores**: aparecem num formato só ("Karina de Carvalho Pereira"). Grafias diferentes da
mesma pessoa se juntam pelo quadro CONSULTORES da aba DE-PARA (colunas I:J: nome no export → nome padrão).

**Mudança de loja a partir de um mês**: no quadro MUDANÇA DE LOJA da aba DE-PARA (colunas L:N), o consultor
passa para a loja nova só do mês informado em diante (os meses anteriores continuam na loja antiga). Vale para
a One Page (oficina e ranking); as fórmulas da planilha continuam usando o DE-PARA sem mês.

## Simulador de bônus de montadora (comercial)

`simulador-bonus.html` é uma calculadora à parte (abre direto no navegador) para simular, por loja, o bônus comercial
que a montadora paga sobre a venda de veículos:

- **Base do bônus**: % sobre o faturamento de veículos, valor por veículo vendido (unidades × R$ por veículo) ou valor
  fixo por período, com teto de atingimento.
- **Critérios**: peso, meta, realizado e sentido (↑ maior melhor, como volume e CSI; ↓ menor melhor, como estoque envelhecido).
  Critério marcado como **gatilho** zera o bônus todo se ficar abaixo da primeira faixa.
- **Régua de pagamento**: a partir de X% de atingimento paga Y% do peso (degraus, ou proporcional entre faixas).
- Mostra o bônus conquistado, o potencial, **onde ainda tem bônus na mesa** (quanto falta para a próxima faixa
  de cada critério e quanto isso vale) e **cenários salvos** para comparar; "Copiar resumo" gera o texto da simulação.

**Tocauto Caminhões (Volkswagen Caminhões e Ônibus)**: escolhendo "Tocauto Caminhões (Balsas e Imperatriz)", a página
troca para o módulo da VWCO (DN 4881 = Imperatriz, DN 4901 = Balsas), calculado chassi a chassi sobre o valor da NF de custo:
- % da circular do mês (MP): Tailor Made, Performance, ação de faturamento via estoque, extrapesados, Plano de
  Capitalização, ações especiais e adicional de varejo; bônus de usados (10% caminhão, 20% cavalo mecânico) sobre o
  valor do usado; equalização em R$.
- Condições por DN: TM e Performance exigem baixa do TSA-1 em até 48h; Performance só com o objetivo de retirada do
  mês anterior; Plano de Capitalização com 1.200 de 2.000 pontos (Performance 800, Estrutura 600, Atendimento 600);
  Campanha Gigantes por % dos 300 pontos (diamante, ouro, prata), eliminada com capacitação abaixo de 80%.
- **Simular por modelo** (aba inicial): escolha DN, modelo do catálogo, quantidade, tipo de venda (varejo via estoque,
  licitação ou venda direta), se foi programado no TM e o usado na troca; os % da circular e as condições do DN
  calculam o bônus por veículo e o total. O catálogo de modelos (preço de NF, extra heavy, caminhão ou ônibus) é editável.
  **Projeção real por chassi** é a tabela chassi a chassi, com os % de cada um.
- Outras receitas comerciais (venda direta, LM Truck Rental, Consórcio Maggi, seguro, licitação) e "onde tem bônus em
  risco". Os chassis podem ser colados da planilha "Projeção de receita bônus via estoque".

**Mitsubishi (HPE)**: "Mitsubishi (Manaus e Boa Vista)" abre o módulo da Mitsubishi, com bônus em R$ por chassi:
- Performance HPE até R$ 3.000 por chassi do varejo (atacado quinzenal 50% R$ 500, atacado R$ 900, atacado + varejo
  R$ 1.100, NPS Vendas R$ 200, NPS Pós-Vendas R$ 200, Gestor Lead R$ 100), marcado por loja.
- Catálogo com o Trade-In de cada modelo (R$ 20.000 Triton Katana, HPE e HPE-S; R$ 10.000 Eclipse Cross HPE em nov/2026),
  venda à vista (ação HPE) e comissão de venda direta (4% a 7% da NF).
- Simular por modelo (loja, modelo, quantidade e tipo de venda), que começa igual ao faturamento real agrupado por modelo
  (botão "Voltar ao faturamento real"), e faturamento real por chassi, que pode ser colado da
  planilha de controle de bônus (o rebate HPE não entra). Outras receitas: bancos, seguros HPE, Consórcio MIT e marketing cooperado.

Os modelos de partida das outras lojas (volume e qualidade de vendas, bônus por veículo, meta trimestral) são exemplos: ajuste à política
vigente de cada marca. A configuração de cada loja fica salva no navegador.

**Controle de recebimentos** (Tocauto Caminhões e Mitsubishi): abaixo do simulador, uma lista com cada bônus a receber por chassi
e programa, com previsto, previsão de pagamento, status (aguardando, enviado, em análise, aprovado, pago, recusado, estornado),
data do pagamento, valor recebido e observação. Mostra previsto, recebido, a receber, vencido e o a receber por mês.
"Gerar a partir do faturamento real" cria os bônus que faltam a partir da projeção por chassi. Previsão padrão: Mitsubishi,
Performance HPE até 30 dias após o fim do mês da venda e Trade-In no fim do mês seguinte; VWCO, usados em 30 dias e o resto no
fim do mês seguinte. O controle fica salvo no Claude (não no navegador) e só aparece para quem abre a página no claude.ai com acesso.

## Memória dos fechamentos

Cada mês fechado fica guardado em `fechamentos/AAAA-MM/`: a One Page daquele fechamento (`index.html`,
com os dados congelados) e o PDF. Novembro/2026: `fechamentos/2026-11/`.

## Arquivos

- `gerar_one_page.py` — lê a planilha e grava o HTML.
- `template.html` — layout da página (os dados entram no lugar de `/*__DADOS__*/null`).
- `index.html` — página gerada.
