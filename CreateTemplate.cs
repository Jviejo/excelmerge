using ClosedXML.Excel;

public class TemplateCreator
{
    public static void CreateTemplate(string outputPath)
    {
        using var workbook = new XLWorkbook();
        
        // Crear hoja de Empleados
        var wsEmpleados = workbook.AddWorksheet("Empleados");
        string[] headerEmpleados = { "Nombre", "Edad", "Ciudad", "Salario" };
        for (int i = 0; i < headerEmpleados.Length; i++)
        {
            var cell = wsEmpleados.Cell(1, i + 1);
            cell.Value = headerEmpleados[i];
            cell.Style.Fill.BackgroundColor = XLColor.LightBlue;
            cell.Style.Font.Bold = true;
        }
        wsEmpleados.Columns().AdjustToContents();

        // Crear hoja de Productos
        var wsProductos = workbook.AddWorksheet("Productos");
        string[] headerProductos = { "Producto", "Cantidad", "Precio", "Total" };
        for (int i = 0; i < headerProductos.Length; i++)
        {
            var cell = wsProductos.Cell(1, i + 1);
            cell.Value = headerProductos[i];
            cell.Style.Fill.BackgroundColor = XLColor.LightGreen;
            cell.Style.Font.Bold = true;
        }
        wsProductos.Columns().AdjustToContents();

        // Aplicar formato a ambas hojas
        foreach (var ws in workbook.Worksheets)
        {
            var range = ws.Range(ws.FirstCell(), ws.LastCell());
            range.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }

        workbook.SaveAs(outputPath);
    }
} 