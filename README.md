# 📊 Relatório Operacional BKO — Dashboard de Produtividade em Excel & VBA

![Excel](https://img.shields.io/badge/Microsoft_Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![VBA](https://img.shields.io/badge/VBA-Macro_Enabled-blue?style=for-the-badge)
![Status](https://img.shields.io/badge/Status-Concluído-brightgreen?style=for-the-badge)
![Versão](https://img.shields.io/badge/Versão-1.0.0-orange?style=for-the-badge)

Um relatório executivo e analítico interativo desenvolvido em **Microsoft Excel (.xlsb)** com suporte avançado de **VBA (Visual Basic for Applications)**. O projeto foi desenhado com foco em **UI/UX** moderno — assemelhando-se a ferramentas de BI (como Power BI) — para acompanhamento detalhado dos indicadores de produtividade, volumetria e SLA de operações de **Backoffice (BKO)**.

---

## 🎯 Objetivo do Projeto

Centralizar e facilitar a tomada de decisão gerencial e operacional através de uma interface intuitiva, rápida e visualmente limpa. O uso estratégico do **VBA** elimina a poluição visual típica de planilhas tradicionais, permitindo navegação fluida entre telas, modais de filtros dinâmicos e controle inteligente de exibição de dados.

---

## 🚀 Principais Funcionalidades

### 1. Navegação Estilo App & Transição de Telas (VBA)
* **Menu Lateral Fixo:** Navegação rápida entre as seções principais (*Capa, Analítico, Cancelados, Dashboard e Glossário*).
* **Sub-telas Dinâmicas no Dashboard:** Alternância instantânea entre as visões **Diário**, **One Page**, **Operador** e **Semanal**, mantendo o cabeçalho e a identidade visual consistentes.
* **Modal de Filtros (Pop-up):** Painel retrátil acionado via botão de filtro (`Selecione um filtro`), que sobrepõe a tela com efeito de foco para aplicar segmentações de *Campanha, Canal, Semana, Data de Criação, Data de Realização* e *Agente Backoffice*.

### 2. Visão Analítica Inteligente (Ocultação Dinâmica de Colunas)
* **Controle de Blocos de Indicadores:** Uso de macros VBA para exibir ou ocultar grupos específicos de colunas conforme a necessidade da análise (`Todos`, `Qtd. Casos`, `%Casos`, `Qtd. SLA`, `%SLA`), evitando barras de rolagem horizontais excessivas.
* **Alternância Analítico / Quartil:** Chave seletora (Toggle) que alterna rapidamente entre a tabela consolidada/expansível por agente e a visão de classificação de performance por **Quartis (Q1 a Q4)**.

### 3. Indicadores Monitorados (KPIs)
* **Volumetria:** Total de Casos, Executados, Cancelados, Duplicados, Em Análise e Casos em Aberto.
* **Taxas de Conversão/Status:** Percentuais de execução, cancelamento, duplicidade e análise.
* **Gestão de SLA:** Acompanhamento volumétrico e percentual por faixas de tempo (`Até 24h`, `Até 48h`, `Até 72h` e `Acima de 72h`).
* **Evolução Temporal:** Análise de variação percentual diária e semanal, além de destaque automático para dias de pico de volume.

---

## 📸 Preview das Telas

> 💡 *Nota: Para que as imagens apareçam corretamente no seu repositório, crie uma pasta chamada `images` na raiz do projeto, salve suas capturas de tela nela e ajuste os nomes abaixo conforme necessário.*

### 🏠 Capa e Menu Principal
![Capa do Relatório](source/img/capa.png)

### 📈 Dashboard — Visão One Page & Modal de Filtros
| Visão Geral (One Page) | Modal de Segmentação de Dados |
| :---: | :---: |
| ![Dashboard One Page](source/img/dash-onepage.png) | ![Modal de Filtros](source/img/dash-filtros.png) |

### 📅 Dashboard — Visão Diária & Semanal
| Acompanhamento Diário | Consolidado Semanal |
| :---: | :---: |
| ![Dashboard Diário](source/img/dash-diario.png) | ![Dashboard Semanal](source/img/dash-semanal.png) |

### 🧑‍💻 Dashboard — Performance por Operador
![Dashboard Operador](source/img/dash-operador.png)

### 📋 Visão Analítica & Gestão de Quartil
| Tabela Analítica (Colunas Dinâmicas) | Classificação por Quartil |
| :---: | :---: |
| ![Tela Analítico](source/img/analitico.png) | ![Tela Quartil](source/img/quartil.png) |

---

## 🎬 Demonstração em Execução

> 💡 **Dica de visualização:** Os GIFs abaixo demonstram a navegação fluida entre as telas e as automações em VBA em tempo real.

| Transições de Tela & Filtros (Dashboard) | Ocultar/Mostrar Colunas & Visões (Analítico) |
| :---: | :---: |
| ![Demonstração das transições de tela e filtros no Dashboard](source/gif/GravacaoDashboard.gif) | ![Demonstração de ocultar/mostrar colunas e alternar visões no Analítico](source/gif/GravacaoAnalitico.gif) |
| Alternância entre **Diário**, **One Page**, **Operador**, **Semanal** e abertura do painel de filtros com apoio de macros VBA. | Ocultar e exibir blocos de colunas de indicadores/SLA e alternância entre **Analítico** e **Quartil** via VBA. |

---

## 🛠️ Tecnologias e Técnicas Utilizadas

* **Microsoft Excel (`.xlsb`):** Formato binário para maior performance de cálculo, redução no tamanho do arquivo e suporte a macros.
* **VBA (Visual Basic for Applications):**
  * Manipulação de visibilidade de objetos/formas (`Shapes`) para transições de abas e abertura/fechamento do painel de filtros.
  * Manipulação de intervalos (`Columns.Hidden`) para alternância dinâmica dos blocos de indicadores na aba Analítico.
  * Atualização e sincronização de estados visuais dos botões ativos.
* **Fórmulas Dinâmicas & Segmentação de Dados (Slicers):** Integração nativa entre tabelas dinâmicas/bases de dados e gráficos customizados (gráficos de rosca segmentados, barras de progresso e variação positiva/negativa).
* **Design UI/UX:** Paleta de cores corporativa, hierarquia visual clara, cartões com sombras suaves e iconografia intuitiva.

---

## ⚙️ Como Executar o Projeto

1. Faça o download do arquivo `Relatorio_Operacional_BKO.xlsb` neste repositório.
2. Antes de abrir, clique com o botão direito sobre o arquivo > **Propriedades** > marque a caixa **Desbloquear** (caso o Windows bloqueie macros baixadas da internet) e clique em **OK**.
3. Abra o arquivo no **Microsoft Excel** (versão 2016 ou superior recomendada).
4. Na barra de aviso amarela no topo, clique em **Habilitar Conteúdo** para permitir a execução das macros VBA de navegação e filtros.

> 🔒 *Nota sobre Privacidade: Todos os dados operacionais, nomes de agentes e identificadores exibidos nas capturas de tela e no arquivo são fictícios/anonimizados para fins de portfólio.*

---

## 👨‍💻 Autor

Desenvolvido por **Robson Cerqueira**  
*Front-End & Estruturação Técnica — MIS (2026)*