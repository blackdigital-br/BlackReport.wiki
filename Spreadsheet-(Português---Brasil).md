# Criação de Planilhas (xlsx)

Gerador simplificado de planilhas Excel ou compatíveis.

## Começando

Importe a namespace do gerador.

```csharp
    using BlackDigital.Report;
```

A classe estática 'ReportGenerator', é onde começa a geração do relatório. A partir dela, chama o builder do relatório de planilhas chamando o método 'Spreadsheet()'.

```csharp
    ReportGenerator.Spreadsheet()...
```

A biblioteca BlackDigital.Report utiliza [Fluent Interface](https://en.wikipedia.org/wiki/Fluent_interface) para construir o relatório.

## Atributos do Arquivo

### Nome da empresa

Na geração do arquivo de relatório, indicará o nome da empresa.

```csharp
    ReportGenerator.Spreadsheet()
                   .SetCompany("CompanyName")
```

### Outros

Outros atributos, como autor, não são suportados, indique [aqui](https://github.com/blackdigital-br/BlackReport/issues) se há interesse de outros atributos serem adicionados na geração do arquivo.

## Criação de Folha de Planilha
.

## Criação de Tabelas
.

## Adição de Valores básicos
.

## Adição de Fórmulas

Não há suporte para criação de fórmulas, indique [aqui](https://github.com/blackdigital-br/BlackReport/issues) se há interesse nisso.

## Preenchimento Matrizes Bidimensionais
.

## Preenchimento Lista de Objetos
.

## Globalização
.

## Formatação de Campos

Não há suporte para formatação dos campos, indique [aqui](https://github.com/blackdigital-br/BlackReport/issues) se há interesse nisso.

## Adição de estilos

Não há suporte para personalização de estilos, indique [aqui](https://github.com/blackdigital-br/BlackReport/issues) se há interesse nisso.


## Geração do Relatório

.

## Técnicas Avançadas
.







