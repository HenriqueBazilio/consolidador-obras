  Consolidador-obras
Aplicação desktop em **Python + Tkinter** que automatiza a consolidação de dados de múltiplas obras (planilhas Excel individuais) em um único workbook-resumo, usado para acompanhamento financeiro de projetos de construção.

  O Problema
A consolidação manual de dados vindo de múltiplos relatórios de obras exige tempo e está sujeita a erros operacionais, como divergências de formatação numérica, colunas/abas dinâmicas e variação na estrutura dos arquivos.

  A Solução
O script automatiza a leitura, tratamento e unificação das informações. A ferramenta processa os arquivos das obras, padroniza os dados e gera um relatório consolidado com suporte a regras de negócio específicas (como aplicação de fatores de ponderação).

  Funcionalidades
- Importação em lote de planilhas `.xlsx` de obras diferentes, com barra de progresso e log de execução em tempo real
- Consolidação de dados de **produção** e **custo** mês a mês e por ano (2021–2026), com cálculo automático de acumulados
- Geração de aba **"Acumulado"** com somas progressivas de produção e custo por obra/ano
- Aba **"Saldo do Contrato x Saldo de Empenho"** com granularidade mensal (extraída dinamicamente da planilha de origem, sem depender de posição fixa de linha/coluna)
- Modo **50%** opcional (para obras com rateio), incluindo colunas de LCM
- Opção de criar uma planilha-resumo nova ou adicionar novas obras a uma planilha já existente
- Detecção robusta de cabeçalhos e valores (nomes de colunas variáveis, células mescladas, formatos numéricos inconsistentes), evitando dependência de posições fixas
- Interface gráfica com log colorido, barra de progresso e tela de ajuda integrada

  Tecnologias Utilizadas
* **Linguagem:** Python 3
* **Manipulação de Dados:** `pandas`, `openpyxl`
* **Interface Gráfica:** `tkinter`
* **Concorrência:** `threading`

  Destaques técnicos

O mapeamento de colunas da planilha de saída é **calculado dinamicamente** a partir da lista de anos configurada (`ANOS`), em vez de usar índices fixos. Isso evita bugs de desalinhamento de colunas ao adicionar/remover anos — um problema real encontrado e corrigido durante o desenvolvimento.
A extração de saldos usa busca por texto normalizado (ignorando maiúsculas/acentos/espaços) para localizar cabeçalhos, tornando o script resiliente a pequenas variações no layout das planilhas de origem

