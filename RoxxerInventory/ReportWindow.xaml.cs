using ClosedXML.Excel;
using Microsoft.Win32;
using System;
using System.Linq;
using System.Windows;

namespace RoxxerInventory
{
    public partial class ReportWindow : Window
    {
        public ReportWindow()
        {
            InitializeComponent();
        }

        private void BtnCerrar_Click(object sender, RoutedEventArgs e) => this.Close();

        // REPORTE 1: VALORACIÓN (Costo vs Venta)
        private void BtnValoracion_Click(object sender, RoutedEventArgs e)
        {
            GenerarExcel("Reporte_Valoracion", (hoja, db) =>
            {
                var lista = db.Table<Producto>().ToList();

                // Cabecera Pro
                CrearEncabezado(hoja, "REPORTE DE VALORACIÓN DE INVENTARIO");

                // Columnas
                hoja.Cell(4, 1).Value = "SKU";
                hoja.Cell(4, 2).Value = "Producto";
                hoja.Cell(4, 3).Value = "Categoría";
                hoja.Cell(4, 4).Value = "Stock";
                hoja.Cell(4, 5).Value = "Costo Unit.";
                hoja.Cell(4, 6).Value = "Precio Venta";
                hoja.Cell(4, 7).Value = "Valor Costo Total";
                hoja.Cell(4, 8).Value = "Valor Venta Total";

                // Estilo Cabecera Tabla
                var rangoCabecera = hoja.Range("A4:H4");
                rangoCabecera.Style.Font.Bold = true;
                rangoCabecera.Style.Fill.BackgroundColor = XLColor.DarkBlue;
                rangoCabecera.Style.Font.FontColor = XLColor.White;

                int fila = 5;
                foreach (var p in lista)
                {
                    hoja.Cell(fila, 1).Value = p.SKU;
                    hoja.Cell(fila, 2).Value = p.Nombre;
                    hoja.Cell(fila, 3).Value = p.Categoria;
                    hoja.Cell(fila, 4).Value = p.Stock;
                    hoja.Cell(fila, 5).Value = p.CostoUnitario;
                    hoja.Cell(fila, 6).Value = p.PrecioVenta;
                    hoja.Cell(fila, 7).Value = p.Stock * p.CostoUnitario; // Valor Costo
                    hoja.Cell(fila, 8).Value = p.Stock * p.PrecioVenta;   // Valor Venta

                    // Formato Moneda
                    hoja.Cell(fila, 5).Style.NumberFormat.Format = "$ #,##0.00";
                    hoja.Cell(fila, 6).Style.NumberFormat.Format = "$ #,##0.00";
                    hoja.Cell(fila, 7).Style.NumberFormat.Format = "$ #,##0.00";
                    hoja.Cell(fila, 8).Style.NumberFormat.Format = "$ #,##0.00";

                    fila++;
                }

                // Totales al final
                hoja.Cell(fila, 6).Value = "TOTALES:";
                hoja.Cell(fila, 6).Style.Font.Bold = true;
                hoja.Cell(fila, 7).FormulaA1 = $"SUM(G5:G{fila - 1})";
                hoja.Cell(fila, 8).FormulaA1 = $"SUM(H5:H{fila - 1})";
                hoja.Range(fila, 7, fila, 8).Style.Font.Bold = true;
                hoja.Range(fila, 7, fila, 8).Style.NumberFormat.Format = "$ #,##0.00";

                hoja.Columns().AdjustToContents();
            });
        }

        // REPORTE 2: STOCK CRÍTICO (Faltantes)
        private void BtnCritico_Click(object sender, RoutedEventArgs e)
        {
            GenerarExcel("Reporte_Faltantes", (hoja, db) =>
            {
                // Filtramos productos donde Stock <= StockMinimo (o 5 por defecto)
                var lista = db.Table<Producto>().Where(p => p.Stock <= p.StockMinimo).ToList();

                CrearEncabezado(hoja, "ALERTA DE REPOSICIÓN - STOCK CRÍTICO");

                hoja.Cell(4, 1).Value = "SKU";
                hoja.Cell(4, 2).Value = "Producto";
                hoja.Cell(4, 3).Value = "Ubicación";
                hoja.Cell(4, 4).Value = "Stock Actual";
                hoja.Cell(4, 5).Value = "Mínimo Requerido";
                hoja.Cell(4, 6).Value = "Estado";

                var rangoCabecera = hoja.Range("A4:F4");
                rangoCabecera.Style.Font.Bold = true;
                rangoCabecera.Style.Fill.BackgroundColor = XLColor.DarkRed;
                rangoCabecera.Style.Font.FontColor = XLColor.White;

                int fila = 5;
                foreach (var p in lista)
                {
                    hoja.Cell(fila, 1).Value = p.SKU;
                    hoja.Cell(fila, 2).Value = p.Nombre;
                    hoja.Cell(fila, 3).Value = p.Ubicacion ?? "N/A";
                    hoja.Cell(fila, 4).Value = p.Stock;
                    hoja.Cell(fila, 5).Value = p.StockMinimo;
                    hoja.Cell(fila, 6).Value = "URGENTE";
                    hoja.Cell(fila, 6).Style.Font.Bold = true;
                    hoja.Cell(fila, 6).Style.Font.FontColor = XLColor.Red;
                    fila++;
                }
                hoja.Columns().AdjustToContents();
            });
        }

        // REPORTE 3: ROTACIÓN (Movimientos)
        private void BtnRotacion_Click(object sender, RoutedEventArgs e)
        {
            GenerarExcel("Reporte_Movimientos", (hoja, db) =>
            {
                var lista = db.Table<Movimiento>().OrderByDescending(m => m.Fecha).ToList();

                CrearEncabezado(hoja, "HISTORIAL DE MOVIMIENTOS Y ROTACIÓN");

                hoja.Cell(4, 1).Value = "Fecha";
                hoja.Cell(4, 2).Value = "Tipo";
                hoja.Cell(4, 3).Value = "SKU";
                hoja.Cell(4, 4).Value = "Producto";
                hoja.Cell(4, 5).Value = "Cantidad";
                hoja.Cell(4, 6).Value = "Motivo";

                var rangoCabecera = hoja.Range("A4:F4");
                rangoCabecera.Style.Font.Bold = true;
                rangoCabecera.Style.Fill.BackgroundColor = XLColor.Teal; // Color verdoso
                rangoCabecera.Style.Font.FontColor = XLColor.White;

                int fila = 5;
                foreach (var m in lista)
                {
                    hoja.Cell(fila, 1).Value = m.Fecha;
                    hoja.Cell(fila, 2).Value = m.Tipo;
                    hoja.Cell(fila, 3).Value = m.SKU;
                    hoja.Cell(fila, 4).Value = m.ProductoNombre;
                    hoja.Cell(fila, 5).Value = m.Cantidad;
                    hoja.Cell(fila, 6).Value = m.Motivo;

                    // Colorear Entradas y Salidas
                    if (m.Tipo == "ENTRADA") hoja.Cell(fila, 2).Style.Font.FontColor = XLColor.Green;
                    if (m.Tipo == "SALIDA") hoja.Cell(fila, 2).Style.Font.FontColor = XLColor.Red;

                    fila++;
                }
                hoja.Columns().AdjustToContents();
            });
        }

        // --- FUNCIONES AUXILIARES PARA NO REPETIR CÓDIGO ---

        private void GenerarExcel(string nombreArchivo, Action<IXLWorksheet, SQLite.SQLiteConnection> logicaReporte)
        {
            SaveFileDialog sfd = new SaveFileDialog { Filter = "Excel|*.xlsx", FileName = $"{nombreArchivo}_{DateTime.Now:yyyyMMdd}" };
            if (sfd.ShowDialog() == true)
            {
                try
                {
                    using (var db = DatabaseHelper.GetConnection())
                    using (var wb = new XLWorkbook())
                    {
                        var hoja = wb.Worksheets.Add("Reporte");
                        logicaReporte(hoja, db); // Ejecutamos la lógica específica del botón
                        wb.SaveAs(sfd.FileName);
                    }
                    MessageBox.Show("Reporte generado exitosamente.", "RoXxer Reports", MessageBoxButton.OK, MessageBoxImage.Information);
                    this.Close();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error: " + ex.Message);
                }
            }
        }

        private void CrearEncabezado(IXLWorksheet hoja, string titulo)
        {
            // Logo o Nombre de Empresa
            hoja.Cell("A1").Value = "ROXXER STUDIO INVENTORY";
            hoja.Cell("A1").Style.Font.Bold = true;
            hoja.Cell("A1").Style.Font.FontSize = 14;

            // Título del Reporte
            hoja.Cell("A2").Value = titulo;
            hoja.Cell("A2").Style.Font.FontSize = 12;
            hoja.Cell("A2").Style.Font.FontColor = XLColor.Gray;

            // Fecha
            hoja.Cell("E1").Value = "Fecha Emisión:";
            hoja.Cell("F1").Value = DateTime.Now.ToString("g");

            // Unir celdas para que se vea bonito
            hoja.Range("A1:D1").Merge();
            hoja.Range("A2:D2").Merge();
        }
    }
}