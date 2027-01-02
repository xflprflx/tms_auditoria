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

## Cotar entregas

1. Em **Tabelas de frete**, preencha o nome da transportadora e suas regras. A cotação identifica a transportadora por esse nome.
2. Em **Cotação de entregas**, informe uma entrega ou importe um XLSX, CSV, XMLs ou um ZIP de XMLs. Você pode arrastar o arquivo ou a pasta para a área de importação. Use **Escolher pasta de XMLs** para selecionar todos os XMLs de uma pasta e suas subpastas. Nos ZIPs e pastas, arquivos de outros formatos são ignorados. Cada ZIP pode ter até 20 MB e até 64 MB de XMLs descompactados. Para XLSX, selecione a aba. Para planilhas e CSV, a primeira linha preenchida deve conter o cabeçalho. XML de NF-e, CT-e e XML com elementos repetidos `<entrega>` são aceitos.
3. Confira o mapeamento dos campos. Data, UF de origem, UF de destino, peso bruto em kg e valor da carga em reais são obrigatórios. No arquivo, use data ISO ou DD/MM/AAAA. Você pode informar um valor comum para preencher campos ausentes. Cidades, códigos IBGE, CNPJ/CPF e volume em m³ devem ser informados quando relevantes para o contrato. São aceitas até 1.000 entregas por lote.
4. Calcule para ver as opções, a menor cotação para cada entrega e a cobertura e soma por transportadora. Abra uma cotação para conferir a memória de cálculo. Corrija os erros por linha e reimporte o arquivo quando necessário.

A cobertura é a da tabela contratual vigente na data informada, respeitando CNPJs, fluxo, rota e destinos. Se mais de uma tabela da mesma transportadora cobrir a entrega, vale a prioridade contratual usada pela auditoria. O comparativo calcula cada entrega separadamente.

## SQLite existente

O caminho do banco continua compatível com as versões anteriores. O padrão é `%LOCALAPPDATA%\EtiquetasNFe\etiquetas.db` no Windows e `~/.local/share/etiquetas-nfe/etiquetas.db` no Linux. Se o banco padrão ainda não existir, o programa copia o arquivo legado `etiquetas.db` do diretório da aplicação.

Para escolher outro banco, copie `bancos.exemplo.ini` para `bancos.ini` ao lado do aplicativo e indique o caminho do arquivo SQLite existente em `banco`. As seções por computador prevalecem sobre `[padrao]`. O aplicativo reaproveita tabelas, auditorias e equivalências existentes. A atualização acrescenta as colunas de frete que faltarem e preserva os dados dos fluxos retirados no banco.

## Executável para Windows

Com as dependências do projeto instaladas, instale o PyInstaller e execute:

```bat
python -m pip install pyinstaller
python -m PyInstaller --onefile --add-data "index.html;." --add-data "cotacao.js;." --name AuditoriaCTe app.py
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
