using Microsoft.AspNetCore.Http;
using ClosedXML.Excel;
using CsvHelper;
using System.Globalization;
using System.IO;
using System.Text;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml;
using System.Text.RegularExpressions;
using Microsoft.AspNetCore.Cors;
using Cells = Aspose.Cells;

var builder = WebApplication.CreateBuilder(args);

// Add services to the container.
// Learn more about configuring Swagger/OpenAPI at https://aka.ms/aspnetcore/swashbuckle
builder.Services.AddEndpointsApiExplorer();
builder.Services.AddSwaggerGen();

// Add these using statements at the top


// Add after the existing services
builder.Services.AddCors();

var app = builder.Build();



// Configure the HTTP request pipeline.
if (app.Environment.IsDevelopment())
{
    app.UseSwagger();
    app.UseSwaggerUI();
}

// app.UseHttpsRedirection();
// Add after app.UseHttpsRedirection();
app.UseCors(x => x
    .AllowAnyOrigin()
    .AllowAnyMethod()
    .AllowAnyHeader());



var summaries = new[]
{
    "Freezing", "Bracing", "Chilly", "Cool", "Mild", "Warm", "Balmy", "Hot", "Sweltering", "Scorching"
};

app.MapGet("/weatherforecast", () =>
{
    var forecast = Enumerable.Range(1, 5).Select(index =>
        new WeatherForecast
        (
            DateOnly.FromDateTime(DateTime.Now.AddDays(index)),
            Random.Shared.Next(-20, 55),
            summaries[Random.Shared.Next(summaries.Length)]
        ))
        .ToArray();
    return forecast;
})
.WithName("GetWeatherForecast")
.WithOpenApi();

(int, int) GetRowCol(string cellReference)
{
    var match = Regex.Match(cellReference, "([A-Z]+)([0-9]+)");
    var col = match.Groups[1].Value;
    var row = int.Parse(match.Groups[2].Value);
    var colInt = col.Select(c => c - 'A' + 1).Aggregate((sum, next) => sum * 26 + next);
    return (row, colInt);
}
// <x:row r="29">
//             <x:c r="A29" t="str">
//                 <x:v>Auriculares</x:v>
//             </x:c>
//             <x:c r="B29" t="n">
//                 <x:v>25</x:v>
//             </x:c>
//             <x:c r="C29" t="n">
//                 <x:v>80</x:v>
//             </x:c>
//             <x:c r="D29" t="n">
//                 <x:v>2000 </x:v>
//             </x:c>
//  </x:row>
// Helper method to get a cell from a worksheet
Cell GetCell(Worksheet worksheet, int rowIndex, int colIndex)
{
    SheetData sheetData = worksheet.GetFirstChild<SheetData>();
    Row row = sheetData.Elements<Row>().FirstOrDefault(r => r.RowIndex == rowIndex) ?? new Row() { RowIndex = (uint)rowIndex };
    Cell cell = row.Elements<Cell>().FirstOrDefault(c => c.CellReference == $"{(char)('A' + colIndex - 1)}{rowIndex}") ?? new Cell() { CellReference = $"{(char)('A' + colIndex - 1)}{rowIndex}" };
    if (row.Parent == null)
    {
        sheetData.Append(row);
    }
    if (cell.Parent == null)
    {
        row.Append(cell);
    }
    return cell;
}
// Add the new endpoint before app.Run();
app.MapPost("/convert-csv-to-excel", async Task<IResult> (HttpRequest request) =>
{
    try
    {
        // Verificar si hay archivos en la solicitud
        if (!request.Form.Files.Any())
            return Results.BadRequest("No se han proporcionado archivos CSV.");
        Console.WriteLine("Archivos recibidos: " + request.Form.Files.Count);
        // Obtener los archivos CSV
        var csvFiles = request.Form.Files.Where(f => f.FileName.EndsWith(".csv")).ToList();
        if (!csvFiles.Any())
            return Results.BadRequest("No se han encontrado archivos CSV válidos.");

        // Obtener el parámetro adicional
        var filenameExcel = request.Form["filenameexcel"].ToString();
        var salida = request.Form["salida"].ToString();
        Console.WriteLine($"Filename Excel: {filenameExcel}");
        using (var stream = new MemoryStream())
        {
            Console.WriteLine($"Excel Templates Path: {builder.Configuration["ExcelTemplatesPath"]}");
            FileStream excelTemplate =
                File.OpenRead(Path.Combine(builder.Configuration["ExcelTemplatesPath"], filenameExcel));

            excelTemplate.CopyTo(stream);
            using (SpreadsheetDocument spreadSheet = SpreadsheetDocument.Open(stream, true))
            {
                var calculationProperties = spreadSheet.WorkbookPart.Workbook.CalculationProperties;
                calculationProperties.ForceFullCalculation = true;
                calculationProperties.FullCalculationOnLoad = true;

                var groupedCsvFiles = csvFiles.GroupBy(f => f.FileName.Split('.')[0]);
                Console.WriteLine($"Grouped CSV Files: {string.Join(",", groupedCsvFiles.Select(g => g.Key))}");
                WorkbookPart workbookPart = spreadSheet.WorkbookPart ?? spreadSheet.AddWorkbookPart();
                foreach (var group in groupedCsvFiles)
                {
                    Sheet? foundSheet = workbookPart.Workbook.Sheets!.Elements<Sheet>()
                   .FirstOrDefault(s => s.Name == group.Key);
                    Console.WriteLine($"Found Sheet: {foundSheet.Name} {foundSheet.Id}");
                    WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(foundSheet.Id!);
                    foreach (var f in csvFiles.Where(f => f.FileName.StartsWith(group.Key)))
                    {
                        string[] parts = f.FileName.Split('.');
                        // Read the def file    
                        var defContent = System.IO.File.ReadAllLines(
                            Path.Combine(builder.Configuration["ExcelTemplatesPath"], $"{parts[0]}.{parts[1]}.def")
                        )
                        .Select(s => s.Trim())
                        .Select(s => s.Split(',')[1].Trim()).ToArray();
                        Console.WriteLine($"Def File Content: {string.Join(",", defContent)}");
                        // Get the table part
                        var tableParts = worksheetPart.TableDefinitionParts;
                        Console.WriteLine($"TableParts: {parts[1]}");
                        var tablePart = tableParts.FirstOrDefault(s => s.Table.DisplayName == parts[1]);
                        var table = tablePart.Table;
                        Console.WriteLine($"Table reference found:  {table.DisplayName} {table.Reference} {table.Id}");

                        string[] range = table.Reference.ToString().Split(':');
                        string startCell = range[0];
                        string endCell = range[1];
                        Console.WriteLine($"Start cell: '{startCell}'");
                        Console.WriteLine($"End cell: '{endCell}'");

                        var (rowIndex, colIndex) = GetRowCol(table.Reference);
                        Console.WriteLine($"Row: {rowIndex}, Col: {colIndex}");

                        // Read the csv file
                        using var reader = new StreamReader(f.OpenReadStream());
                        var csvContent = reader.ReadToEnd();
                        // Split the records and fields
                        var records = csvContent.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.None);
                        var fields = records.Select(record => record.Split(new[] { '\t', ';' })).ToList();

                        for (int row = 1; row < records.Length; row++)
                        {
                            // Copy style from previous row
                            if (row > 1)
                            {
                                for (int i = 0; i < fields[row].Length; i++)
                                {
                                    var currentCell = GetCell(worksheetPart.Worksheet, rowIndex + row, colIndex + i);
                                    var previousCell = GetCell(worksheetPart.Worksheet, rowIndex + row - 1, colIndex + i);
                                    
                                    if (previousCell.StyleIndex != null)
                                    {
                                        currentCell.StyleIndex = previousCell.StyleIndex;
                                    }
                                }
                            }
                            for (int i = 0; i < fields[row].Length; i++)
                            {
                                Console.WriteLine($"Row: {rowIndex + row}, Col: {colIndex + i} {fields[row][i]}");
                                var cell = GetCell(worksheetPart.Worksheet, rowIndex + row, colIndex + i);
                                switch (defContent[i])
                                {
                                    case "String":
                                        cell.DataType = CellValues.String;
                                        break;
                                    case "Int":
                                        cell.DataType = CellValues.Number;
                                        break;
                                    case "Float":
                                        cell.DataType = CellValues.Number;

                                        break;
                                    case "Date":
                                        cell.DataType = CellValues.Date;

                                        break;
                                    default:
                                        cell.DataType = CellValues.String;
                                        break;
                                }
                                if (defContent[i] == "Float")
                                {

                                    fields[row][i] = fields[row][i].Replace(',', '.');
                                }
                                if (fields[row][i] == "NaN")
                                {
                                    fields[row][i] = "0";
                                }
                                if (defContent[i] == "Float" || defContent[i] == "Int")
                                {
                                    if (!float.TryParse(fields[row][i], out float value))
                                    {
                                        cell.DataType = CellValues.String;
                                    }

                                    //Console.WriteLine($"NaN found in {fields[row][i]}");
                                    //fields[row][i] = "0";
                                }


                                cell.CellValue = new CellValue(fields[row][i]);
                            }
                        }


                        endCell = endCell[0] + (rowIndex + records.Length - 1).ToString();
                        tablePart.Table.Reference = $"{startCell}:{endCell}"; ;
                        Console.WriteLine($"Updated table range: '{table.Reference}'");

                    }
                }

                stream.Seek(0, SeekOrigin.Begin);

            }
            if (salida == "pdf")
            {
                Aspose.Cells.License license = new Aspose.Cells.License();
                license.SetLicense(Path.Combine(builder.Configuration["ExcelTemplatesPath"], "license.xml"));
                Console.WriteLine("to pdf");
                try
                {
                    var pdfStream = new MemoryStream();
                    var workbook = new Cells.Workbook(stream);
                    workbook.Save(pdfStream, Cells.SaveFormat.Pdf);
                    pdfStream.Seek(0, SeekOrigin.Begin);
                    return Results.File(
                    pdfStream.ToArray(),
                        "application/pdf",
                        "seguimiento.pdf");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error al procesar el archivo: {ex.Message}");
                    return Results.Problem($"Error al procesar el archivo: {ex.Message}");
                }
            }

            if (salida == "excel")
            {
                Console.WriteLine("to excel");
                return Results.File(
                    stream.ToArray(),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    "excel.xlsx");
            }
            return Results.BadRequest("Salida no válida");
        }
    }
    catch (Exception ex)
    {
        return Results.Problem($"Error al procesar los archivos: {ex.Message}");
    }
})
.WithName("ConvertCsvToExcel")
.WithOpenApi();

// Add after the existing endpoints and before app.Run();

app.MapPost("/convert-excel-to-pdf", async Task<IResult> (HttpRequest request) =>
{
    try
    {

        var file = request.Form.Files.FirstOrDefault();
        if (file == null)
            return Results.BadRequest("No se ha proporcionado un archivo Excel.");
        var stream = new MemoryStream();
        file.CopyTo(stream);
        stream.Seek(0, SeekOrigin.Begin);

        // FileStream excelFile = File.OpenRead("cobros4.xlsx");

        // // Load the Excel file
        // var workbook = new Cells.Workbook("/Users/joseviejo/tributosytasas/ExcelDotnet/cobros4.xlsx");
        var workbook = new Cells.Workbook(stream);
        var pdfStream = new MemoryStream();
        // Set page setup options to remove margins
        foreach (Cells.Worksheet worksheet in workbook.Worksheets)
        {
            worksheet.PageSetup.LeftMargin = 0;
            worksheet.PageSetup.RightMargin = 0;
            worksheet.PageSetup.TopMargin = 0;
            worksheet.PageSetup.BottomMargin = 0;
        }

        // Set landscape orientation for all worksheets
        foreach (Cells.Worksheet worksheet in workbook.Worksheets)
        {
            worksheet.PageSetup.Orientation = Cells.PageOrientationType.Landscape;
        }

        workbook.Save(pdfStream, Cells.SaveFormat.Pdf);
        pdfStream.Seek(0, SeekOrigin.Begin);

        // Save the Excel file as PDF

        // // stream.Seek(0, SeekOrigin.Begin);
        Console.WriteLine("PDF created");
        // Return the PDF file
        return Results.File(
            pdfStream.ToArray(),
            "application/pdf",
            "ResultadoConversion.pdf");

    }
    catch (Exception ex)
    {
        return Results.Problem($"Error al procesar el archivo: {ex.Message}");
    }
})
.WithName("ConvertExcelToPdf")
.WithOpenApi();


app.Run();

record WeatherForecast(DateOnly Date, int TemperatureC, string? Summary)
{
    public int TemperatureF => 32 + (int)(TemperatureC / 0.5556);
}
