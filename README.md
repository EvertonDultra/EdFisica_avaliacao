# 🏋️‍♂️ Sistema de Avaliação Física Inteligente (GAS-HighPerformance)

![Status do Projeto](https://img.shields.io/badge/Status-Conclu%C3%ADdo-brightgreen)
![Runtime](https://img.shields.io/badge/Runtime-Google%20Apps%20Script-blue)
![License](https://img.shields.io/badge/License-MIT-yellow)

Sistema automatizado para gestão de avaliações físicas. Converte respostas do **Google Forms** em laudos técnicos em **PDF** em tempo recorde (~6.5s), utilizando processamento em nuvem e otimização de exportação direta.

## ⚡ Diferenciais de Performance
Diferente das abordagens comuns que utilizam `doc.makeCopy()`, este projeto utiliza a **URL Fetch Architecture**.
- **Redução de Latência:** De ~15s para ~6.5s por processo.
- **Concorrência Segura:** Implementação de `LockService` para evitar colisões em envios simultâneos.
- **Fila Inteligente:** Suporta múltiplas requisições mantendo a integridade dos cálculos no Sheets.

## 🛠️ Arquitetura e Fluxo de Dados

O sistema opera em um ciclo fechado de baixa latência:

1. **Input:** O aluno preenche o formulário de Avaliação Física.
2. **Data Management:** O script reordena as respostas (`Sort Desc`) para que a Linha 2 seja sempre o alvo.
3. **Logic Engine:** O Google Sheets processa fórmulas complexas (IMC, Pollock, Protocolos de Dobras).
4. **Rendering:** O `UrlFetchApp` solicita ao motor do Google um PDF da aba `Template` com parâmetros de formatação A4.
5. **Storage:** O laudo é nomeado dinamicamente e armazenado no Google Drive.

```mermaid
sequenceDiagram
    participant F as Google Forms
    participant S as Google Sheets
    participant GAS as Apps Script
    participant D as Google Drive

    F->>GAS: onFormSubmit(e)
    GAS->>GAS: LockService.waitLock()
    GAS->>S: Ordenar Respostas (Linha 2 = Atual)
    GAS->>S: Inserir URL de Edição
    GAS->>S: SpreadsheetApp.flush()
    GAS->>GAS: Gerar PDF via URL Fetch (Otimizado)
    GAS->>D: Salvar arquivo .pdf
    GAS->>GAS: LockService.releaseLock()