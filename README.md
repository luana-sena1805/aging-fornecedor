# Automação de Controle de Faturas e CT-es

## Visão Geral

Automação desenvolvida em Python para otimizar e padronizar o processo de recebimento, tratamento, conferência e atualização de faturas e CT-es de fornecedores.

O projeto integra informações provenientes do **Outlook, One Page e SAP FBL1N**, realizando o download de documentos, tratamento de diferentes layouts de planilhas, cruzamento de informações e atualização automática dos controles operacionais.

A solução foi desenvolvida para reduzir atividades manuais, minimizar inconsistências nas conferências, centralizar informações e proporcionar maior rastreabilidade sobre os documentos e alterações realizadas.

## Funcionalidades

### 1. Integração com Outlook e Download de Documentos
- Localização automática das pastas de e-mail dos fornecedores.
- Identificação dos e-mails mais recentes com planilhas anexadas.
- Download automático de arquivos nos formatos XLS, XLSX, XLSM e XLSB.
- Tratamento de e-mails com múltiplos anexos, incluindo conversão e consolidação de planilhas.
- Controle de downloads realizados para evitar reprocessamentos desnecessários.
- Registro dos arquivos baixados e seus respectivos caminhos.

### 2. Tratamento e Padronização de Planilhas
- Tratamento individualizado conforme o layout de cada fornecedor.
- Normalização de números de CT-es e referências para garantir correspondências consistentes.
- Tratamento de zeros à esquerda, espaços, sufixos e diferentes padrões de identificação.
- Preservação de informações e anotações existentes nas planilhas originais.
- Criação de cópias independentes para processamento, preservando os documentos recebidos.

### 3. Integração com One Page
- Localização automática do relatório mais recente da One Page.
- Leitura e consolidação de informações das abas OSGT View, SAP View e FINAL.
- Identificação de CT-es e respectivos status por fornecedor.
- Tratamento de registros duplicados.
- Priorização das informações conforme a origem dos dados, permitindo complementar status vazios com informações de outras abas.

### 4. Integração com SAP FBL1N
- Leitura automatizada dos arquivos TXT exportados do SAP FBL1N.
- Identificação dinâmica das colunas Reference e Clrng doc.
- Normalização das referências para cruzamento com os CT-es dos fornecedores.
- Classificação automática dos documentos conforme o código de compensação:
  - POSTADO
  - QUITADO
  - ESTORNO
  - CLEARING NÃO MAPEADO
- Identificação de referências duplicadas e divergências de status.
- Utilização do FBL1N como fonte complementar quando o documento não é localizado na One Page.

### 5. Atualização Automática dos Controles
- Criação de cópias de controle a partir das planilhas originais.
- Cruzamento automático dos CT-es com as informações da One Page e do SAP FBL1N.
- Preenchimento dos respectivos status nos controles dos fornecedores.
- Identificação de documentos não encontrados, duplicados e com status pendente.
- Criação automática de colunas de Status e Observação quando necessário.
- Preservação de anotações anteriores, transferindo-as para a coluna Observação.
- Padronização de tabelas, filtros e formatação das planilhas.

### 6. Histórico e Rastreabilidade
- Registro dos downloads e arquivos processados em JSON.
- Armazenamento dos caminhos dos documentos originais e controles gerados.
- Identificação de alterações de status entre execuções.
- Registro do fornecedor, CT-e, aba, linha, status anterior, novo status e data da alteração.
- Reutilização de controles existentes quando o documento de origem não foi alterado.

## Fornecedores Atendidos

A estrutura foi desenvolvida para trabalhar com diferentes layouts e particularidades operacionais, contemplando:

- Haidar
- Porto Seco
- Nippon
- TECA
- Deicmar
- DHL
- Expeditors

Cada fornecedor possui configurações próprias de identificação dos documentos, colunas, abas, status e estrutura de controle.

## Tecnologias e Bibliotecas

- **Python:** desenvolvimento e orquestração da automação.
- **Win32 COM:** integração com Outlook e Microsoft Excel.
- **OpenPyXL:** leitura, manipulação, formatação e atualização de planilhas.
- **JSON:** armazenamento de históricos, registros de processamento e rastreabilidade.
- **OS / Shutil / Pathlib:** gerenciamento de arquivos, diretórios e cópias.
- **Regex (Re):** normalização e identificação de padrões em CT-es e referências.

## Fluxo de Processamento

1. Localização e leitura dos dados da One Page.
2. Leitura e classificação das informações exportadas do SAP FBL1N.
3. Identificação dos e-mails e download das planilhas dos fornecedores.
4. Tratamento e padronização dos documentos recebidos.
5. Criação ou recuperação dos controles individuais.
6. Cruzamento dos CT-es com a One Page e o SAP FBL1N.
7. Atualização dos status e preservação das observações existentes.
8. Registro das alterações e geração do resumo da execução.

## Resultado Esperado

Centralização e automatização de etapas que anteriormente exigiam conferências e atualizações manuais em diferentes fontes de informação.

A automação proporciona maior padronização no tratamento dos documentos, redução de retrabalho, rastreabilidade das alterações e maior confiabilidade na atualização dos controles de fornecedores.
