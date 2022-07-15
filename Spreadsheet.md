# Creating Spreadsheets (xlsx)

Simplified Excel or compatible spreadsheet generator.

## Starting

Import the generator namespace.

```csharp
    using BlackDigital.Report;
```

The static class 'ReportGenerator' is where report generation starts. From there, it calls the spreadsheet report builder by calling the 'Spreadsheet()' method.

```csharp
    ReportGenerator.Spreadsheet()...
```

The BlackDigital.Report library uses [Fluent Interface](https://en.wikipedia.org/wiki/Fluent_interface) to build the report.

## File Attributes

### Company Name

When generating the report file, indicate the name of the company.

```csharp
    ReportGenerator.Spreadsheet()
                   .SetCompany("CompanyName")
```

### Others

Other attributes, such as author, are not supported, indicate [here](https://github.com/blackdigital-br/BlackReport/issues) if you are interested in adding other attributes when generating the file.

## Sheet Creation

To create multiple sheets in the same report, use the "AddSheet" method, passing the sheet name:

```csharp
    ReportGenerator.Spreadsheet()
                   .AddSheet("Sheet 1")
```

When adding a sheet, the Builder will change so that all of the following calls are created within that sheet, but you can switch Builder back to the spreadsheet whenever you want by calling the "Spreadsheet" method:

```csharp
    ReportGenerator.Spreadsheet()
                   .AddSheet("Sheet 1")
                   .Spreadsheet()
                   .AddSheet("Sheet 2")
                   .Spreadsheet()
                   .AddSheet("Sheet 3")
```

## Addition of Basic Values

Inside the sheet, you can add a value in any cell, for that use the "AddValue" method.
You can indicate the cell that will receive the value, by reference or row and column position, but if you hide the cell reference, the value will be added in cell "A1".

If two values are added in the same cell, the last value added will overwrite the old value.

Example the value adding the text "My Text" in cell B2 by cell code:

```csharp
    ReportGenerator.Spreadsheet()
                   .AddSheet("Sheet 1")
                   .AddValue("My Text", "B2")
```

Example the value by adding the local date and time in cell D3 via row/column number:

```csharp
    ReportGenerator.Spreadsheet()
                   .AddSheet("Sheet 1")
                   .AddValue(DateTime.Now, 4, 3)
```

### Supported Types

| C# Type | Excel Type |
| --------------- | --------------- |
| string | String |
| short | Number |
| int | Number |
| long | Number |
| float | Number |
| double | Number |
| decimal | Number |
| DateTime | Date |
| DateTimeOffset | Date |
| TimeSpan | Number |

Other types are not yet supported, indicate [here](https://github.com/blackdigital-br/BlackReport/issues) if you are interested in other types.

## Adding Formulas

Formula creation is not supported, please indicate [here](https://github.com/blackdigital-br/BlackReport/issues) if interested.