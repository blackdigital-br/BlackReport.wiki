## Others Languages:

* [Português (Brasil)](https://github.com/blackdigital-br/BlackReport/wiki/Home-(Portugu%C3%AAs-Brasil))

## Simple Example

```csharp
    using BlackDigital.Report;

    ReportGenerator.Spreadsheet()
                   .AddSheet("First")
                   .AddTable("Data")
                   .FillObject(list)
                   .BuildAsync(@"test.xlsx");
```



## Tutorials

* [Creating Worksheets](https://github.com/blackdigital-br/BlackReport/wiki/Spreadsheet)

## Contributing

...
