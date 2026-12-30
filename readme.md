# Aprovação de Etiquetas NF-e

![Status](https://img.shields.io/badge/status-active-success.svg)
![Python](https://img.shields.io/badge/python-3.9+-blue.svg)

Sistema local para gestão, aprovação, roteirização (romaneios), cálculo de fretes e auditoria de CT-es. Desenvolvido em Python com banco de dados SQLite e interface web HTML, permite que empresas gerenciem o fluxo de notas fiscais desde a emissão até a conferência do faturamento da transportadora.

## 📑 Sumário

- [Arquitetura do Sistema](#-arquitetura-do-sistema)
- [Funcionalidades Principais](#-funcionalidades-principais)
  - [1. Aprovação e Gestão de Notas](#1-aprovação-e-gestão-de-notas)
  - [2. Criação de Romaneios](#2-criação-de-romaneios)
  - [3. Cálculo de Frete e Roteirização](#3-cálculo-de-frete-e-roteirização)
  - [4. Auditoria de CT-e (Pós-Fatura)](#4-auditoria-de-ct-e-pós-fatura)
- [Como Rodar](#-como-rodar)
- [Primeiro Uso](#-primeiro-uso)
- [Dashboards e Histórico](#-dashboards-e-histórico)
- [Como Gerar o Executável (.exe)](#-como-gerar-o-executável-exe)
- [Estrutura de Arquivos](#-estrutura-de-arquivos)

---

## 🏗 Arquitetura do Sistema

O sistema roda localmente, abrindo um servidor HTTP na porta 8765. Toda a persistência é feita via SQLite.

```mermaid
graph TD
    User([Usuário]) -->|Navegador| Web(Interface Web HTML/JS)
    Web <-->|HTTP/REST| API(app.py - Servidor Python)

    API <--> DB[(etiquetas.db - SQLite)]
    API <--> FileSys[Sistema de Arquivos / XMLs]

    API --> Frete(frete.py - Motor de Fretes)
    API --> Romaneio(romaneio_docs.py - PDF/Excel)
    API --> Relatorios(relatorios.py - Relatórios)
    API --> Auditoria(auditoria.py - Auditoria Pós-fatura)
    API --> Municipios(municipios.py - Integração IBGE/ViaCEP)
```

---

## 🚀 Funcionalidades Principais

### 1. Aprovação e Gestão de Notas

Gerencia o fluxo de arquivos XML das filiais. Os arquivos entram como "Pendentes" e podem ser "Aprovados" (enviados para impressão de etiqueta) ou "Removidos".

```mermaid
sequenceDiagram
    participant User as Usuário
    participant Sys as Sistema
    participant File as Diretórios

    User->>Sys: Acessa Filial (Notas Pendentes)
    Sys->>File: Lê arquivos XML na pasta Origem
    Sys-->>User: Exibe lista de NF-es e valida cidades
    User->>Sys: Seleciona notas e Aprova
    Sys->>File: Move XMLs da Origem para pasta Destino
    Sys->>Sys: Registra operação no Banco (Log)
    Sys-->>User: Confirmação e Atualização da Tela
```

- **Cidades Não Atendidas**: Pode-se cadastrar cidades não atendidas por filial (via código IBGE ou CEP). Notas para estas cidades recebem alertas visuais e sonoros para prevenir envios errados.
- **Motivos de Cancelamento**: Cadastro dinâmico de motivos para remoção de notas.

### 2. Criação de Romaneios

Agrupa as notas aprovadas em romaneios físicos e lógicos, gerando documentos para a transportadora.

```mermaid
graph TD
    A[Selecionar Notas Aprovadas] --> B[Criar Novo Romaneio]
    B --> C[Lê dados de Delivery do XML]
    B --> D[Importar Planilha de Delivery]
    C --> E[Agrupar por CT-e]
    D --> E
    E --> F[Cálculo Automático de Frete]
    F --> G[Gerar Documentos]
    G --> H[PDF Motorista]
    G --> I[Excel Completo]
```

- **Agrupamento Automático por CT-e**: Notas do mesmo emitente, destinatário e endereço de entrega formam um único CT-e automaticamente.
- **Importação de Planilha**: Mapeamento de colunas para importar automagicamente os deliveries.
- **Logs e Layouts Personalizados**: Configuração de logomarcas da empresa e parceiros.

### 3. Cálculo de Frete e Roteirização

Motor de cálculo altamente customizável que precifica o frete antes da emissão do CT-e.

```mermaid
graph TD
    CTe[CT-e Agrupado] --> ValidaTabela{Busca Tabela Válida}
    ValidaTabela --> |Filtro por CNPJ e Data| Regras[Carrega Regras da Tabela]
    Regras --> Destino[Determina Destino / Lista de Cidades]
    Destino --> Taxas[Calcula Taxas: Fixo, Kg, % NF, Faixas]
    Taxas --> Condicoes{"Verifica Condições (T-CPF, TDE, etc)"}
    Condicoes -->|Atende| SomaTaxas[Soma Taxas Ativas]
    Condicoes -->|Não atende| Isenta[Taxa Desativada]
    SomaTaxas --> ICMS[Cálculo ICMS: Por dentro, fora ou isento]
    ICMS --> Total[Calcula Frete Total]
```

- **Tabelas de Frete**: Configuração de frete de saída ou entrada (inverso).
- **Cálculo Avançado de Taxas**: Fixas, por Kg, % da NF, faixas de peso, pedágio fracionado.
- **Simulador Integrado**: Teste regras antes de ativá-las.

### 4. Auditoria de CT-e (Pós-Fatura)

Permite conciliar a fatura enviada pela transportadora com os valores acordados em contrato.

```mermaid
sequenceDiagram
    participant User as Usuário
    participant Aud as Auditoria (Sistema)
    participant XML as XMLs da Transportadora

    User->>Aud: Inicia Auditoria e envia Fatura/XMLs (ZIP)
    Aud->>XML: Lê componentes cobrados
    Aud->>Aud: Recalcula frete esperado (frete.py)
    Aud->>Aud: Compara Cobrado vs Calculado
    Aud-->>User: Exibe Gráficos, Divergências e Insights
    User->>Aud: Corrige ou Aponta equivalência de taxas
    Aud->>Aud: Reprocessa Auditoria
    Aud-->>User: Exporta Relatórios Finais (PDF/Excel)
```

- **Apontamentos Dinâmicos**: Se a transportadora cobra "TAXAS DIVERSAS" que representam Pedágio + GRIS, o usuário cria a equivalência e o sistema aprende para futuras auditorias.
- **Controle de Cubagem**: Verificação do peso taxado versus peso cubado informado.

---

## 💻 Como Rodar

O sistema não exige instalação complexa se rodado via `.bat`.

1. Instale o **Python 3.9** ou superior ([python.org](https://www.python.org/)). Durante a instalação, **marque a opção "Add Python to PATH"**.
2. Dê dois cliques no arquivo `Iniciar.bat`.
   *Na primeira vez, ele precisará de internet para instalar as dependências (`openpyxl`, `fpdf2`, `Pillow`).*
3. O navegador será aberto automaticamente em `http://127.0.0.1:8765/`.
   *Obs: A janela preta de terminal deve permanecer aberta. Fechá-la encerrará o sistema.*

---

## 🛠 Primeiro Uso

1. Na tela de filiais, clique em **+ Incluir filial**.
2. Preencha as 4 pastas da filial, todas definidas pelo usuário: **pasta pai**, **pasta de origem** (onde chegam os XMLs pendentes), **pasta de destino** (aprovadas) e **removidas** (opcional), além do nome da filial (sugerido a partir do nome da pasta de origem).
   - Exemplo: `C:\Users\fulano\OneDrive - Empresa\automacao\filiais\4404 - POA`
3. Clique em uma filial e depois em **Pastas desta filial** (onde é possível alterar as 4 pastas ou retirar a filial da lista).
   - As pastas ficam no banco, uma configuração por filial: trocar as de uma filial não muda as das outras. Caminhos no perfil de quem salvou (`C:\Users\<pessoa>\...`) são adaptados para o usuário atual, se a pasta existir nele.
4. Configure a **Pasta de Destino** (para onde os XMLs aprovados serão movidos).

---

## 📊 Dashboards e Histórico

- O histórico e relatórios do dashboard consultam a base local. O número de dias retidos é configurável em **Configurações > Dias de Histórico** (padrão de 90 dias, 0 para infinito).
- A rotina de limpeza ocorre automaticamente ao iniciar o servidor. Notas apagadas do histórico não são removidas do disco rígido.

---

## 📦 Como Gerar o Executável (.exe)

Para distribuir o software em máquinas que não possuem o Python instalado, você pode gerar um executável via PyInstaller:

```bash
pip install pyinstaller -r requirements.txt
pyinstaller --onefile --add-data "index.html;." --hidden-import romaneio_docs --hidden-import frete --hidden-import relatorios --hidden-import municipios --hidden-import auditoria --name Etiquetas app.py
```
- O executável será gerado na pasta `dist\Etiquetas.exe`.
- O banco de dados `etiquetas.db` fica em uma pasta local de cada computador (padrão `%LOCALAPPDATA%\EtiquetasNFe\`), fora da pasta do programa. O caminho e a filial de cada computador podem ser definidos em `bancos.ini`, ao lado do programa (modelo em `bancos.exemplo.ini`). Na primeira execução, o banco antigo ao lado do programa é copiado para lá.

---

## 📁 Estrutura de Arquivos

| Arquivo | Descrição |
|---------|-----------|
| `Iniciar.bat` | Script inicializador (instala libs e roda o app). |
| `app.py` | Servidor web (HTTP) local e API REST. Rotas principais do sistema. |
| `romaneio_docs.py` | Lógica de geração dos arquivos físicos do Romaneio (PDF / Excel). |
| `frete.py` | Lógica central de simulação e precificação de tabelas de frete. |
| `relatorios.py` | Gera os relatórios PDF e Excel de fretes calculados. |
| `auditoria.py` | Motor de importação e comparação de faturas XML da transportadora. |
| `municipios.py` | Integração de dados de CEP e cidades (IBGE, ViaCEP). |
| `index.html` | Interface front-end do sistema (Página única). |
| `requirements.txt` | Lista de dependências (Pillow, openpyxl, fpdf2). |
| `etiquetas.db` | *(Gerado automaticamente)* Banco de dados SQLite, local de cada computador (ver `bancos.ini`). |
| `bancos.exemplo.ini` | Modelo do `bancos.ini`: caminho do banco e filial de cada computador. |