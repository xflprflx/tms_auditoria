# NF-e Label Approval System

![Status](https://img.shields.io/badge/status-active-success.svg)
![Python](https://img.shields.io/badge/python-3.9+-blue.svg)

A local system for management, approval, routing (manifests), freight calculation, and CT-e (Conhecimento de Transporte Eletrônico - Brazilian Freight Document) auditing. Developed in Python with a SQLite database and an HTML web interface, it allows companies to manage the flow of invoices from issuance to the auditing of carrier billing.

## 📑 Table of Contents

- [System Architecture](#-system-architecture)
- [Key Features](#-key-features)
  - [1. Invoice Approval and Management](#1-invoice-approval-and-management)
  - [2. Manifest Creation](#2-manifest-creation)
  - [3. Freight Calculation and Routing](#3-freight-calculation-and-routing)
  - [4. CT-e Auditing (Post-Billing)](#4-ct-e-auditing-post-billing)
- [How to Run](#-how-to-run)
- [First Use](#-first-use)
- [Dashboards and History](#-dashboards-and-history)
- [How to Build the Executable (.exe)](#-how-to-build-the-executable-exe)
- [File Structure](#-file-structure)

---

## 🏗 System Architecture

The system runs locally, opening an HTTP server on port 8765. All persistence is handled via SQLite.

```mermaid
graph TD
    User([User]) -->|Browser| Web(HTML/JS Web Interface)
    Web <-->|HTTP/REST| API(app.py - Python Server)

    API <--> DB[(etiquetas.db - SQLite)]
    API <--> FileSys[File System / XMLs]

    API --> Frete(frete.py - Freight Engine)
    API --> Romaneio(romaneio_docs.py - PDF/Excel Manifests)
    API --> Relatorios(relatorios.py - Reports)
    API --> Auditoria(auditoria.py - Post-billing Audit)
    API --> Municipios(municipios.py - IBGE/ViaCEP Integration)
```

---

## 🚀 Key Features

### 1. Invoice Approval and Management

Manages the flow of XML files from branches. Files enter as "Pending" and can be "Approved" (sent for label printing) or "Removed".

```mermaid
sequenceDiagram
    participant User as User
    participant Sys as System
    participant File as Directories

    User->>Sys: Access Branch (Pending Invoices)
    Sys->>File: Read XML files in the Origin folder
    Sys-->>User: Displays list of invoices and validates cities
    User->>Sys: Selects invoices and Approves
    Sys->>File: Moves XMLs from Origin to Destination folder
    Sys->>Sys: Logs operation in the Database
    Sys-->>User: Confirmation and Screen Update
```

- **Unserviced Cities**: You can register cities not serviced by the carrier for a specific branch (via IBGE code or postal code). Invoices for these cities trigger visual and audio alerts to prevent incorrect shipments.
- **Cancellation Reasons**: Dynamic registration of reasons for invoice removal.

### 2. Manifest Creation

Groups approved invoices into physical and logical manifests, generating documents for the carrier.

```mermaid
graph TD
    A[Select Approved Invoices] --> B[Create New Manifest]
    B --> C[Read Delivery data from XML]
    B --> D[Import Delivery Spreadsheet]
    C --> E[Group by CT-e]
    D --> E
    E --> F[Automatic Freight Calculation]
    F --> G[Generate Documents]
    G --> H[Driver PDF]
    G --> I[Full Excel]
```

- **Automatic CT-e Grouping**: Invoices from the same issuer, to the same recipient, and the same delivery address are automatically grouped into a single CT-e.
- **Spreadsheet Import**: Column mapping to automagically import deliveries.
- **Custom Logs and Layouts**: Configuration of company and partner logos.

### 3. Freight Calculation and Routing

Highly customizable calculation engine that prices freight before the CT-e is issued.

```mermaid
graph TD
    CTe[Grouped CT-e] --> ValidaTabela{Find Valid Table}
    ValidaTabela --> |Filter by CNPJ and Date| Regras[Load Table Rules]
    Regras --> Destino[Determine Destination / City List]
    Destino --> Taxas[Calculate Fees: Fixed, Kg, % Invoice, Tiers]
    Taxas --> Condicoes{"Check Conditions (T-CPF, TDE, etc)"}
    Condicoes -->|Meets| SomaTaxas[Sum Active Fees]
    Condicoes -->|Fails| Isenta[Deactivate Fee]
    SomaTaxas --> ICMS[Calculate ICMS: Inside, Outside or Exempt]
    ICMS --> Total[Calculate Total Freight]
```

- **Freight Tables**: Configuration of outbound or inbound (reverse) freight.
- **Advanced Fee Calculation**: Fixed, per Kg, % of Invoice, weight tiers, fractional tolls.
- **Integrated Simulator**: Test rules before activating them.

### 4. CT-e Auditing (Post-Billing)

Allows reconciling the invoice sent by the carrier with the values agreed upon in the contract.

```mermaid
sequenceDiagram
    participant User as User
    participant Aud as Audit (System)
    participant XML as Carrier XMLs

    User->>Aud: Start Audit and send Bill/XMLs (ZIP)
    Aud->>XML: Read billed components
    Aud->>Aud: Recalculate expected freight (frete.py)
    Aud->>Aud: Compare Billed vs Calculated
    Aud-->>User: Display Charts, Discrepancies, and Insights
    User->>Aud: Correct or Map fee equivalents
    Aud->>Aud: Reprocess Audit
    Aud-->>User: Export Final Reports (PDF/Excel)
```

- **Dynamic Mapping**: If the carrier charges "MISC FEES" representing Toll + GRIS, the user creates the equivalence, and the system learns it for future audits.
- **Volumetric Weight Control**: Verification of the taxed weight versus the reported volumetric weight.

---

## 💻 How to Run

The system does not require complex installation if run via the `.bat` file.

1. Install **Python 3.9** or higher ([python.org](https://www.python.org/)). During installation, **check the option "Add Python to PATH"**.
2. Double-click the `Iniciar.bat` file.
   *The first time, it will need the internet to install dependencies (`openpyxl`, `fpdf2`, `Pillow`).*
3. The browser will open automatically at `http://127.0.0.1:8765/`.
   *Note: The black terminal window must remain open. Closing it will shut down the system.*

---

## 🛠 First Use

1. On the branches screen, click **+ Incluir filial** (Add branch).
2. Fill in the branch's 4 folders, all user-defined: **parent folder**, **source folder** (where pending XMLs arrive), **destination folder** (approved) and **removed** (optional), plus the branch name (suggested from the source folder name).
   - Example: `C:\Users\john\OneDrive - Company\automation\branches\4404 - POA`
3. Click on a branch and then on **Pastas desta filial** (Folders of this branch), where you can change the 4 folders or remove the branch from the list.
   - Folders are stored in the database, one setting per branch: changing one branch does not affect the others. Paths inside the profile of whoever saved them (`C:\Users\<person>\...`) are adapted to the current user when the folder exists there.
4. Configure the **Pasta de Destino** (Destination Folder - where approved XMLs will be moved).

---

## 📊 Dashboards and History

- The history and dashboard reports query the local database. The number of retained days is configurable in **Configurações > Dias de Histórico** (Settings > History Days - default is 90 days, 0 for infinite).
- The cleanup routine runs automatically when starting the server. Notes deleted from the history are not removed from the hard drive.

---

## 📦 How to Build the Executable (.exe)

To distribute the software to machines that do not have Python installed, you can generate an executable via PyInstaller:

```bash
pip install pyinstaller -r requirements.txt
pyinstaller --onefile --add-data "index.html;." --hidden-import romaneio_docs --hidden-import frete --hidden-import relatorios --hidden-import municipios --hidden-import auditoria --name Etiquetas app.py
```
- The executable will be generated in the `dist\Etiquetas.exe` folder.
- When running the `.exe`, the `etiquetas.db` database will be created in the same directory.

---

## 📁 File Structure

| File | Description |
|---------|-----------|
| `Iniciar.bat` | Initialization script (installs libs and runs the app). |
| `app.py` | Local web server (HTTP) and REST API. Main system routes. |
| `romaneio_docs.py` | Logic for generating physical Manifest files (PDF / Excel). |
| `frete.py` | Core logic for simulating and pricing freight tables. |
| `relatorios.py` | Generates PDF and Excel reports of calculated freight. |
| `auditoria.py` | Engine for importing and comparing carrier XML bills. |
| `municipios.py` | Integration of postal code and city data (IBGE, ViaCEP). |
| `index.html` | Front-end interface of the system (Single Page). |
| `requirements.txt` | List of dependencies (Pillow, openpyxl, fpdf2). |
| `etiquetas.db` | *(Automatically generated)* Local SQLite database. |