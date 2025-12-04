<div align="center">

  <img src="https://cdn-icons-png.flaticon.com/512/2920/2920349.png" alt="logo" width="100" height="auto" />
  
  # 📊 Valeshop Report Automator
  
  <p>
    <b>Automação Desktop para Processamento e Formatação de Faturas</b>
  </p>

  <p>
    <img src="https://img.shields.io/badge/Python-3.x-blue?style=for-the-badge&logo=python" alt="Python" />
    <img src="https://img.shields.io/badge/Pandas-Data%20Analysis-150458?style=for-the-badge&logo=pandas" alt="Pandas" />
    <img src="https://img.shields.io/badge/GUI-Tkinter-green?style=for-the-badge" alt="Tkinter" />
    <img src="https://img.shields.io/badge/Status-Funcional-success?style=for-the-badge" alt="Status" />
  </p>

  <p>
    <a href="#-sobre">Sobre</a> •
    <a href="#-funcionalidades">Funcionalidades</a> •
    <a href="#-estrutura">Estrutura</a> •
    <a href="#-instalação">Instalação</a> •
    <a href="#-como-usar">Como Usar</a>
  </p>
</div>

---

## 🚀 Sobre

O **Valeshop Report Automator** é uma ferramenta desktop desenvolvida para otimizar o fluxo de trabalho do departamento financeiro. Ele elimina o trabalho manual de formatação de planilhas de faturamento, transformando dados brutos (`.xlsm`) em relatórios gerenciais visualmente padronizados e prontos para impressão ou envio.

O sistema realiza a leitura inteligente dos dados, separação por produtos/serviços e cálculo automático de impostos e totais, aplicando a identidade visual corporativa.

## ✨ Funcionalidades

| ⚙️ Back-end (Processamento) | 🖥️ Front-end (Interface) |
| :--- | :--- |
| ✅ Leitura de arquivos `.xlsm` brutos | 🎨 Interface gráfica amigável (GUI) |
| ✅ Separação automática por **Produto/Serviço** | 📂 Seletor de arquivos nativo do OS |
| ✅ Cálculo de totais, médias e impostos (IR) | 🚦 Feedback visual de status |
| ✅ Formatação condicional (Moedas, %, Alertas) | 🛡️ Tratamento de erros e validações |
| ✅ Inserção automática de cabeçalho e logo | |

---

## 🏗️ Estrutura do Projeto

O projeto foi refatorado seguindo o padrão de **Separação de Responsabilidades (SoC)** para garantir manutenibilidade e escalabilidade.

```mermaid
graph TD;
  A[main.py] -->|Inicia| B[interface.py];
  B -->|Solicita Dados| C[processamento.py];
  C -->|Lê/Escreve| D[(Arquivos Excel)];
```

```
📂 AUTOMACAO_RELATORIO_PM
├── 📄 main.py           # Ponto de entrada (Executor)
├── 📄 interface.py      # Camada de Visualização (Tkinter)
├── 📄 processamento.py  # Camada Lógica (Pandas/OpenPyXL)
├── 🖼️ valeshop.jpg      # Asset: Logo para cabeçalho
└── 📄 README.md         # Documentação
```
