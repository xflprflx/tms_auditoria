# Auditoria de frete de CT-e

A aplicação confere faturas de transporte comparando os valores dos CT-e com o frete previsto na tabela contratual. A tela inicial reúne a importação e o histórico de auditorias.

## Executar

Use Python 3.9 ou superior. No Windows, abra `Iniciar.bat`. Na primeira execução, o inicializador instala as dependências de exportação.

Para iniciar pelo terminal, execute na pasta do projeto:

```sh
python -m pip install -r requirements.txt
python app.py
```

O servidor local abre o navegador em `http://127.0.0.1:8765/`. Use `python app.py --sem-navegador` para iniciar apenas o servidor.

## Auditar uma fatura

1. Em **Tabelas de frete**, cadastre a vigência, os CNPJs e o fluxo de entrada ou saída. Configure os destinos, as listas, as taxas, o ICMS e o fator de cubagem conforme o contrato. Use o simulador do editor para conferir as regras.
2. Em **Auditorias**, dê um nome à fatura, informe a tolerância por CT-e e selecione os XMLs avulsos ou um ZIP. A aplicação escolhe a tabela vigente na data de emissão de cada CT-e conforme o fluxo e os CNPJs.
3. Confira o valor cobrado, o esperado e a diferença. Abra um CT-e para ver a memória de cálculo, os pesos, a cubagem e o pareamento dos componentes. A análise de agrupamento estima o efeito de cobrar separadamente CT-e do mesmo dia, remetente, destinatário e endereço de entrega.
4. Indique equivalências quando um componente cobrado corresponder a uma ou mais taxas contratuais. A equivalência fica na tabela para uso nas próximas auditorias. Use **Reprocessar** após alterar as regras ou a tolerância.
5. Reabra auditorias pelo histórico e exporte em **PDF** ou **Excel**, com ou sem memória de cálculo.

O cadastro manual de cidades funciona localmente. Os botões de preenchimento por município, UF ou CEP consultam o IBGE e o ViaCEP e precisam de acesso a esses serviços.

## SQLite existente

O caminho do banco continua compatível com as versões anteriores. O padrão é `%LOCALAPPDATA%\EtiquetasNFe\etiquetas.db` no Windows e `~/.local/share/etiquetas-nfe/etiquetas.db` no Linux. Se o banco padrão ainda não existir, o programa copia o arquivo legado `etiquetas.db` do diretório da aplicação.

Para escolher outro banco, copie `bancos.exemplo.ini` para `bancos.ini` ao lado do aplicativo e indique o caminho do arquivo SQLite existente em `banco`. As seções por computador prevalecem sobre `[padrao]`. O aplicativo reaproveita tabelas, auditorias e equivalências existentes. A atualização acrescenta as colunas de frete que faltarem e preserva os dados dos fluxos retirados no banco.

## Executável para Windows

Com as dependências do projeto instaladas, instale o PyInstaller e execute:

```bat
python -m pip install pyinstaller
python -m PyInstaller --onefile --add-data "index.html;." --name AuditoriaCTe app.py
```

O executável ficará em `dist\AuditoriaCTe.exe`. A configuração do banco pode ficar ao lado do executável.

## Testes

```sh
python -m unittest discover -s tests -v
```

### Histórico de processamento

Na tela de uma auditoria, selecione um processamento no histórico para consultar as tabelas, regras e equivalências usadas e os resultados de cada CT-e. Reprocessar usa as tabelas vigentes para a data de emissão de cada CT-e e grava um novo registro. Os processamentos anteriores a este recurso passam a registrar versões no próximo reprocessamento.

### Mínimo sobre um conjunto de taxas

Adicione a propriedade `minimos_grupo` às regras JSON da tabela. Exemplo de grupo cujo frete peso e frete valor somados devem chegar a R$ 40:

```json
{
  "minimos_grupo": [
    {
      "id": "frete",
      "nome": "Frete contratual",
      "taxas": ["frete_peso", "frete_valor"],
      "minimo": 40,
      "base_icms": "dentro"
    }
  ]
}
```

Use os IDs cadastrados em `taxas`. Se as taxas aplicáveis somarem R$ 35, a memória mostra um complemento de R$ 5. As taxas fora do grupo, como pedágio neste exemplo, seguem suas próprias regras. O complemento entra na base de taxas percentuais sobre o frete. Para o ICMS, sua inclusão depende de `base_icms` (`dentro` ou `fora`).

O cálculo soma os valores já arredondados após os limites individuais e só considera grupos com alguma taxa aplicável. Cada taxa pode estar em apenas um grupo. Taxas do tipo `pct_frete` são calculadas depois dos complementos.
