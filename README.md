# Gestão de Chamados de TI e SLA (Excel, Google Sheets, Power BI e Qlik Sense)

Solução completa e reproduzível para controle operacional de Service Desk / Helpdesk de TI, monitoramento de cumprimento de SLA, tempo médio de resolução (MTTR) e gestão de backlog ao longo de 6 meses de histórico (Jul/2026 a Dez/2026).

**Acesso rápido:** [Abrir planilha no Google Sheets](https://docs.google.com/spreadsheets/d/1zn0gBqmSKGv0hO6ZBaX54__rpLiw6hhb5GZ8ajQ6yD8/edit) · [Baixar arquivo Excel (.xlsx)](planilha/gestao_chamados_ti_sla.xlsx)

![Prévia do Painel](assets/dashboard_preview.png)

## Visão Geral do Projeto

Este repositório reúne em um único fluxo analítico uma planilha executiva 100% orientada a fórmulas (compatível com Microsoft Excel e Google Sheets), uma base padronizada para ferramentas de Business Intelligence, medidas prontas em DAX para Power BI e script completo de carga com calendário mestre para Qlik Sense.

Todos os artefatos são gerados de forma determinística (`seed = 42`) pelo script Python em `scripts/gerar_planilha_helpdesk.py`, garantindo consistência total entre a planilha, o arquivo CSV e o painel visual.

### Indicadores Consolidados da Base Simulada

| Indicador | Resultado | Referência |
| :--- | :---: | :--- |
| Total de Chamados | 120 | Jul/2026 a Dez/2026 |
| Chamados Resolvidos | 106 | 88,3% do volume total |
| Cumprimento de SLA | 89,6% | Meta corporativa >= 85,0% |
| Tempo Médio de Resolução (MTTR) | 7,4 h | Média dos chamados resolvidos |
| Chamados Críticos / Alta | 46 | 38,3% da demanda total |
| Backlog em Aberto | 14 | Status Aberto ou Em Andamento |

---

## Estrutura do Repositório

```text
excel-controle-helpdesk-sla/
├── assets/
│   └── dashboard_preview.png        # Prévia visual executiva (1600x920, 150 DPI)
├── bi/
│   ├── base_chamados_bi.csv         # Base consolidada (UTF-8 com BOM, delimitador ';')
│   ├── powerbi_medidas.dax          # Medidas DAX prontas para Power BI
│   └── qlik_load_script.qvs         # Script de carga e MasterCalendar para Qlik Sense
├── planilha/
│   └── gestao_chamados_ti_sla.xlsx  # Planilha executiva com 4 abas e gráficos nativos
├── scripts/
│   └── gerar_planilha_helpdesk.py   # Script gerador determinístico (openpyxl + matplotlib)
├── .gitignore
└── README.md
```

---

## Arquitetura da Planilha (`planilha/gestao_chamados_ti_sla.xlsx`)

A pasta de trabalho possui 4 abas integradas sem valores consolidados estáticos:

| Aba | Função | Principais Recursos |
| :--- | :--- | :--- |
| `Dashboard` | Painel gerencial para acompanhamento rápido | 6 cartões de KPI dinâmicos, tabela por categoria, tabela de evolução mensal e 2 gráficos nativos (`BarChart`) |
| `Base_Chamados` | Registro analítico de 120 chamados de TI | Painel congelado (`A2`), autofiltro ativo, 3 colunas calculadas por fórmula e formatação condicional em `Prioridade` e `Status_SLA` |
| `Resumo_Tecnicos` | Produtividade e aderência ao SLA por analista | Tabela consolidada dos 5 técnicos, formatação condicional de meta (>= 85%) e 1 gráfico nativo de barras horizontais |
| `Parametros_SLA` | Tabela paramétrica de metas por prioridade | Metas editáveis (`Crítica` = 2 h, `Alta` = 4 h, `Média` = 12 h, `Baixa` = 24 h) que recalculam todo o arquivo automaticamente |

### Principais Fórmulas OOXML Utilizadas

Todas as fórmulas foram escritas no padrão oficial OOXML (nomes de funções em inglês e vírgula como separador de argumentos). Ao abrir o arquivo no **Microsoft Excel em Português (PT-BR)** ou no **Google Sheets**, todas as funções são traduzidas e avaliadas automaticamente sem erros de localidade:

- **Busca dinâmica de meta de SLA (`Base_Chamados!I2`)**:
  ```excel
  =INDEX(Parametros_SLA!$B$2:$B$5,MATCH(D2,Parametros_SLA!$A$2:$A$5,0))
  ```
- **Cálculo do tempo de resolução em horas (`Base_Chamados!J2`)**:
  ```excel
  =IF(H2="Resolvido",ROUND((G2-F2)*24,1),"")
  ```
- **Classificação automática de SLA (`Base_Chamados!K2`)**:
  ```excel
  =IF(H2<>"Resolvido","Em Andamento",IF(J2<=I2,"No Prazo","Fora do Prazo"))
  ```
- **Cumprimento global de SLA (`Dashboard!F6`)**:
  ```excel
  =IFERROR(COUNTIF(Base_Chamados!K2:K121,"No Prazo")/COUNTIF(Base_Chamados!H2:H121,"Resolvido"),0)
  ```
- **Tempo médio de resolução — MTTR (`Dashboard!I6`)**:
  ```excel
  =IFERROR(AVERAGEIF(Base_Chamados!H2:H121,"Resolvido",Base_Chamados!J2:J121),0)
  ```
- **Desempenho por categoria e por técnico (`Dashboard` e `Resumo_Tecnicos`)**:
  Combinação de `COUNTIF`, `COUNTIFS`, `AVERAGEIFS` e `IFERROR` referenciando integralmente a aba `Base_Chamados`.

---

## Como Usar no Microsoft Excel e no Google Sheets

### Microsoft Excel (Desktop ou Web)
1. Faça o download de `planilha/gestao_chamados_ti_sla.xlsx`.
2. Abra o arquivo diretamente no Excel; todas as fórmulas e os 3 gráficos nativos serão recalculados na abertura.
3. Para testar o comportamento dinâmico, altere qualquer valor da coluna `Meta_SLA_Horas` na aba `Parametros_SLA` (por exemplo, altere `Alta` de `4` para `6`) e observe a atualização imediata em `Base_Chamados`, `Resumo_Tecnicos` e `Dashboard`.

### Google Sheets
1. Acesse o Google Drive e clique em **Novo > Upload de arquivo**.
2. Envie `planilha/gestao_chamados_ti_sla.xlsx`.
3. Clique duas vezes no arquivo enviado ou selecione **Abrir com > Planilhas Google**.
4. Opcionalmente, salve no formato nativo em **Arquivo > Salvar como Planilhas Google** para edição colaborativa em nuvem.

---

## Integração com Power BI

1. No Power BI Desktop, clique em **Obter dados > Texto/CSV** e selecione `bi/base_chamados_bi.csv`.
2. Confirme a codificação **UTF-8** e o delimitador **Ponto e vírgula (`;`)**.
3. No Power Query, renomeie a consulta para `Base_Chamados`, confirme os tipos de data/hora (`Data_Abertura`, `Data_Fechamento`) e defina os campos decimais (`Meta_SLA_Horas`, `Tempo_Resolucao_Horas`) utilizando localidade **Inglês (Estados Unidos)** para interpretar o ponto decimal corretamente.
4. Crie a tabela `dCalendario` (script comentado no cabeçalho de `bi/powerbi_medidas.dax`) e relacione `dCalendario[Date]` com a data de abertura do chamado.
5. Crie as medidas do arquivo `bi/powerbi_medidas.dax`, incluindo `Total Chamados`, `Chamados Resolvidos`, `% SLA Cumprido`, `MTTR (Horas)`, `Backlog Atual`, `Chamados Críticos`, `SLA Mês Anterior` e `Variação SLA MoM`.

---

## Integração com Qlik Sense

1. Crie um novo aplicativo no Qlik Sense e faça o upload de `bi/base_chamados_bi.csv` para a conexão de dados `DataFiles` (ou ajuste o caminho `FROM [lib://...]` conforme seu ambiente).
2. Abra o **Editor de Carga de Dados**, copie o conteúdo integral de `bi/qlik_load_script.qvs` e execute **Carregar dados**.
3. O script configura automaticamente a formatação regional brasileira (`DD/MM/YYYY`, vírgula decimal, nomes de meses em português), converte timestamps e métricas numéricas, gera flags analíticos e constrói a tabela `MasterCalendar`.
4. Utilize as expressões documentadas na seção final do arquivo `.qvs` para montar os Itens Mestres de KPIs e gráficos do painel.

---

## Como Reproduzir ou Personalizar os Dados

Requisitos: Python 3.10+ com `openpyxl` e `matplotlib`.

```bash
pip install openpyxl matplotlib
python scripts/gerar_planilha_helpdesk.py
```

A execução regenera `planilha/gestao_chamados_ti_sla.xlsx`, `bi/base_chamados_bi.csv` e `assets/dashboard_preview.png` de forma idêntica a cada rodada.
