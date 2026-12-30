# CT-e Freight Auditing

The app audits carrier invoices against contracted freight rates. Its home screen provides CT-e import and audit history.

## Run locally

Use Python 3.9 or later. On Windows, run `Iniciar.bat` to install the export dependencies and open the application. From a terminal, run these commands in the project directory:

```sh
python -m pip install -r requirements.txt
python app.py
```

The app opens `http://127.0.0.1:8765/`. Pass `--sem-navegador` to start the server without launching the browser.

## Audit a carrier invoice

1. Open **Tabelas de frete** to configure validity dates, company and carrier IDs, inbound or outbound flow, destinations, charges, tax and volumetric weight. Use the editor's simulator to check your rules.
2. Open **Auditorias**, name the audit, set the per-document tolerance and upload CT-e XML files or a ZIP. Each document is checked against the freight table in effect on its issue date.
3. Review billed and expected amounts, discrepancies, volumetric weight and grouping opportunities. Open a CT-e to see the calculation and map billed components to one or more contracted charges.
4. Reprocess after editing the rates or tolerance. Reopen saved audits from history and export PDF or Excel with optional calculation details.

City lookups by state or postal code use IBGE and ViaCEP. You can enter cities manually when those services are unavailable.

## Existing SQLite databases

The app reuses saved freight tables, audits and charge mappings. The default database path remains `%LOCALAPPDATA%\EtiquetasNFe\etiquetas.db` on Windows and `~/.local/share/etiquetas-nfe/etiquetas.db` on Linux. When the destination does not yet exist, the app copies an older `etiquetas.db` from beside the application. Use `bancos.exemplo.ini` to create a `bancos.ini` that points to an existing database at another path.

Run the test suite with `python -m unittest discover -s tests -v`. See the [Portuguese README](readme.md) for Windows packaging instructions.
