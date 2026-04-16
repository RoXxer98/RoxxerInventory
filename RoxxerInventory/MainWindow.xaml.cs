using ClosedXML.Excel;
using Microsoft.Win32;
using ScottPlot; //ScottPlot 5
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;

namespace RoxxerInventory
{
    public partial class MainWindow : Window
    {
        // Protección simple para evitar doble guardado por eventos repetidos
        private bool _guardandoEdicion = false;

        public MainWindow()
        {
            InitializeComponent();
            DatabaseHelper.InitializeDatabase();
            CargarDatos();
        }

        private void CargarDatos()
        {
            using (var db = DatabaseHelper.GetConnection())
            {
                var listaProductos = db.Table<Producto>().ToList();
                dgProductos.ItemsSource = listaProductos;
            }

            //Actualiza tarjetas + gráfico + alertas
            ActualizarReportes();
        }

        //Tarjetas + Alertas + Gráfico (ScottPlot)
        private void ActualizarReportes()
        {
            using (var db = DatabaseHelper.GetConnection())
            {
                var lista = db.Table<Producto>().ToList();

                // 1) Tarjetas (Usamos PrecioVenta ahora)
                decimal valorTotal = lista.Sum(p => p.PrecioVenta * p.Stock);
                int totalUnidades = lista.Sum(p => p.Stock);
                var alertas = lista.Where(p => p.Stock < p.StockMinimo).ToList(); // Usa StockMinimo dinámico

                txtValorTotal.Text = valorTotal.ToString("C", CultureInfo.CurrentCulture);
                txtTotalProductos.Text = totalUnidades.ToString();
                txtAlertas.Text = alertas.Count.ToString();
                lstFaltantes.ItemsSource = alertas;

                // 2) ScottPlot
                MainPlot.Plot.Clear();

                var datosPorCategoria = lista
                    .GroupBy(p => string.IsNullOrWhiteSpace(p.Categoria) ? "Sin Categoría" : p.Categoria.Trim())
                    .Select(g => new
                    {
                        Categoria = g.Key,
                        TotalStock = (double)g.Sum(p => p.Stock)
                    })
                    .OrderByDescending(x => x.TotalStock)
                    .ToList();

                if (datosPorCategoria.Any())
                {
                    double[] values = datosPorCategoria.Select(d => d.TotalStock).ToArray();

                    // Barras
                    var barPlot = MainPlot.Plot.Add.Bars(values);

                    // Color RoXxer morado
                    foreach (var bar in barPlot.Bars)
                        bar.FillColor = ScottPlot.Color.FromHex("#673AB7");

                    // Labels en eje X
                    Tick[] ticks = new Tick[datosPorCategoria.Count];
                    for (int i = 0; i < datosPorCategoria.Count; i++)
                        ticks[i] = new Tick(i, datosPorCategoria[i].Categoria);

                    MainPlot.Plot.Axes.Bottom.TickGenerator = new ScottPlot.TickGenerators.NumericManual(ticks);

                    // Toques estéticos pro
                    MainPlot.Plot.HideGrid();
                    MainPlot.Plot.Axes.Bottom.Label.Text = "Categorías";
                    MainPlot.Plot.Axes.Left.Label.Text = "Cantidad en Stock";

                    // Rotación suave para etiquetas
                    MainPlot.Plot.Axes.Bottom.TickLabelStyle.Rotation = 15;
                    MainPlot.Plot.Axes.Margins(bottom: 0);
                }

                MainPlot.Refresh();
            }
        }

        // --- BOTÓN PRINCIPAL DE IMPORTAR ---
        private void btnImportar_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog
            {
                Filter = "Archivos de Datos|*.xlsx;*.csv",
                Title = "Selecciona el inventario a cargar"
            };

            if (openFileDialog.ShowDialog() == true)
            {
                try
                {
                    string archivo = openFileDialog.FileName;
                    List<Producto> productosLeidos;

                    // 1) LEER EL ARCHIVO
                    productosLeidos = archivo.EndsWith(".csv", StringComparison.OrdinalIgnoreCase)
                        ? LeerCSV(archivo)
                        : LeerExcel(archivo);

                    if (productosLeidos.Count == 0)
                    {
                        MessageBox.Show("El archivo parece estar vacío o no tiene el formato correcto.",
                            "Aviso", MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }

                    // 2) PROCESAR (Detectar duplicados y guardar movimientos)
                    ProcesarListaDeProductos(productosLeidos);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Error crítico: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        // --- LÓGICA CORE: PRODUCTOS Y MOVIMIENTOS ---
        private void ProcesarListaDeProductos(List<Producto> nuevosProductos)
        {
            using (var db = DatabaseHelper.GetConnection())
            {
                var skusExistentes = db.Table<Producto>()
                    .ToList()
                    .Select(p => p.SKU)
                    .Where(s => !string.IsNullOrWhiteSpace(s))
                    .ToHashSet();

                bool hayDuplicados = nuevosProductos.Any(p => !string.IsNullOrWhiteSpace(p.SKU) && skusExistentes.Contains(p.SKU));

                bool sumarStock = false;

                // 1) Preguntar si hay conflictos
                if (hayDuplicados)
                {
                    ConflictDialog dialogo = new ConflictDialog();
                    dialogo.ShowDialog();

                    if (dialogo.Seleccion == AccionConflicto.Cancelar)
                        return;

                    sumarStock = (dialogo.Seleccion == AccionConflicto.Sumar);
                }

                // 2) Guardar en Transacción (Para asegurar que se guarden Movimientos y Productos juntos)
                int contNuevos = 0;
                int contActualizados = 0;

                db.RunInTransaction(() =>
                {
                    foreach (var producto in nuevosProductos)
                    {
                        if (string.IsNullOrWhiteSpace(producto.SKU)) continue;

                        var existente = db.Table<Producto>().FirstOrDefault(p => p.SKU == producto.SKU);

                        if (existente != null)
                        {
                            // --- ACTUALIZAR EXISTENTE ---
                            if (hayDuplicados)
                            {
                                int stockAnterior = existente.Stock;
                                string tipoMovimiento = "AJUSTE";
                                int cantidadMovimiento = 0;

                                if (sumarStock)
                                {
                                    // Sumar
                                    existente.Stock += producto.Stock;

                                    // Datos para el movimiento
                                    tipoMovimiento = "ENTRADA";
                                    cantidadMovimiento = producto.Stock;
                                }
                                else
                                {
                                    // Reemplazar
                                    existente.Stock = producto.Stock;

                                    // Calcular diferencia real
                                    int diferencia = existente.Stock - stockAnterior;
                                    if (diferencia > 0)
                                    {
                                        tipoMovimiento = "ENTRADA";
                                        cantidadMovimiento = diferencia;
                                    }
                                    else if (diferencia < 0)
                                    {
                                        tipoMovimiento = "SALIDA";
                                        cantidadMovimiento = Math.Abs(diferencia);
                                    }
                                    else
                                    {
                                        tipoMovimiento = "AJUSTE"; // El stock no cambió
                                        cantidadMovimiento = 0;
                                    }
                                }

                                // Actualizar campos informativos
                                existente.Nombre = producto.Nombre;
                                existente.PrecioVenta = producto.PrecioVenta;
                                existente.Categoria = producto.Categoria;
                                existente.CostoUnitario = producto.CostoUnitario; // Nuevo
                                existente.Ubicacion = producto.Ubicacion;         //Nuevo
                                existente.StockMinimo = 5; // Valor por defecto o leer del excel si existiera

                                db.Update(existente);
                                contActualizados++;

                                //REGISTRAR MOVIMIENTO (Solo si hubo cambio de stock)
                                if (cantidadMovimiento > 0)
                                {
                                    db.Insert(new Movimiento
                                    {
                                        SKU = existente.SKU,
                                        ProductoNombre = existente.Nombre,
                                        Tipo = tipoMovimiento,
                                        Cantidad = cantidadMovimiento,
                                        Fecha = DateTime.Now,
                                        Motivo = sumarStock ? "Importación (Suma)" : "Importación (Reemplazo)"
                                    });
                                }
                            }
                        }
                        else
                        {
                            // --- CREAR NUEVO ---
                            producto.StockMinimo = 5; // Default
                            db.Insert(producto);
                            contNuevos++;

                            //  REGISTRAR MOVIMIENTO INICIAL
                            db.Insert(new Movimiento
                            {
                                SKU = producto.SKU,
                                ProductoNombre = producto.Nombre,
                                Tipo = "ENTRADA",
                                Cantidad = producto.Stock,
                                Fecha = DateTime.Now,
                                Motivo = "Inventario Inicial (Importación)"
                            });
                        }
                    }
                });

                // 3) Finalizar
                CargarDatos();

                string mensaje = $"¡Proceso terminado con éxito!\n\n🆕 Nuevos creados: {contNuevos}";
                if (contActualizados > 0)
                {
                    string accion = sumarStock ? "sumado" : "reemplazado";
                    mensaje += $"\n🔄 Actualizados ({accion}): {contActualizados}";
                }

                MessageBox.Show(mensaje, "Importación Exitosa", MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }

        // --- LECTURA DE ARCHIVOS ---

        // 1) LEER EXCEL (Actualizado con Costo y Ubicación)
        private List<Producto> LeerExcel(string ruta)
        {
            var lista = new List<Producto>();

            using (var workbook = new XLWorkbook(ruta))
            {
                var hoja = workbook.Worksheet(1);
                var range = hoja.RangeUsed();
                if (range == null) return lista;

                var filas = range.RowsUsed().Skip(1); // Saltar cabecera

                foreach (var fila in filas)
                {
                    try
                    {
                        var p = new Producto
                        {
                            SKU = fila.Cell(1).GetValue<string>()?.Trim(),
                            Nombre = fila.Cell(2).GetValue<string>()?.Trim(),
                            Categoria = fila.Cell(3).GetValue<string>()?.Trim(),
                            PrecioVenta = fila.Cell(4).GetValue<decimal>(), // Col 4: Precio Venta
                            Stock = fila.Cell(5).GetValue<int>(),          // Col 5: Stock

                            //  Nuevos Campos (Col 6 y 7). Usamos IsEmpty() para evitar errores
                            CostoUnitario = fila.Cell(6).IsEmpty() ? 0 : fila.Cell(6).GetValue<decimal>(),
                            Ubicacion = fila.Cell(7).IsEmpty() ? "Bodega General" : fila.Cell(7).GetValue<string>()?.Trim()
                        };

                        if (!string.IsNullOrWhiteSpace(p.SKU))
                            lista.Add(p);
                    }
                    catch { /* Ignorar errores de fila individual */ }
                }
            }

            return lista;
        }

        // 2) LEER CSV (Actualizado para intentar leer más columnas)
        private List<Producto> LeerCSV(string ruta)
        {
            var lista = new List<Producto>();
            var lineas = File.ReadAllLines(ruta).Skip(1);

            foreach (var linea in lineas)
            {
                if (string.IsNullOrWhiteSpace(linea)) continue;

                var datos = linea.Split(';', ',');

                // Limpieza básica
                int columnas = datos.Length;

                try
                {
                    Producto p = new Producto();

                    // Lógica simple: Asumimos orden SKU, Nombre, Categoria, Precio, Stock, [Costo], [Ubicacion]
                    if (columnas >= 5)
                    {
                        p.SKU = datos[0].Trim();
                        p.Nombre = datos[1].Trim();
                        p.Categoria = datos[2].Trim();
                        p.PrecioVenta = ParseDecimalFlexible(datos[3]);
                        p.Stock = ParseIntFlexible(datos[4]);

                        // Opcionales
                        if (columnas >= 6)
                            p.CostoUnitario = ParseDecimalFlexible(datos[5]);

                        if (columnas >= 7)
                            p.Ubicacion = datos[6].Trim();
                        else
                            p.Ubicacion = "Bodega General";
                    }

                    if (!string.IsNullOrWhiteSpace(p.SKU))
                        lista.Add(p);
                }
                catch { }
            }

            return lista;
        }

        // --- EXPORTAR (Excel y CSV) ---
        private void btnExportar_Click(object sender, RoutedEventArgs e)
        {
            SaveFileDialog saveFileDialog = new SaveFileDialog
            {
                Filter = "Archivo Excel|*.xlsx|Archivo CSV (Texto plano)|*.csv",
                Title = "Guardar respaldo de inventario",
                FileName = $"Inventario_{DateTime.Now:yyyyMMdd_HHmm}"
            };

            if (saveFileDialog.ShowDialog() == true)
            {
                try
                {
                    using (var db = DatabaseHelper.GetConnection())
                    {
                        var lista = db.Table<Producto>().ToList();
                        string ruta = saveFileDialog.FileName;

                        if (ruta.EndsWith(".csv", StringComparison.OrdinalIgnoreCase))
                            ExportarComoCSV(ruta, lista);
                        else
                            ExportarComoExcel(ruta, lista);
                    }

                    MessageBox.Show("¡Respaldo exportado con éxito!", "RoXxer System",
                        MessageBoxButton.OK, MessageBoxImage.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Error al exportar: {ex.Message}", "Error",
                        MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        //AHORA ABRE LA VENTANA DE REPORTES AVANZADA
        private void btnReporte_Click(object sender, RoutedEventArgs e)
        {
            // Instanciar y abrir la nueva ventana modal
            ReportWindow ventanaReportes = new ReportWindow();
            ventanaReportes.ShowDialog();
        }

        // Función Auxiliar: Crear Excel 
        private void ExportarComoExcel(string ruta, List<Producto> lista)
        {
            using (var workbook = new XLWorkbook())
            {
                var hoja = workbook.Worksheets.Add("Inventario");

                // Cabeceras
                hoja.Cell(1, 1).Value = "SKU";
                hoja.Cell(1, 2).Value = "Nombre";
                hoja.Cell(1, 3).Value = "Categoria";
                hoja.Cell(1, 4).Value = "Precio Venta";
                hoja.Cell(1, 5).Value = "Stock";
                hoja.Cell(1, 6).Value = "Costo Unit."; // Nuevo
                hoja.Cell(1, 7).Value = "Ubicación";   // Nuevo

                hoja.Range("A1:G1").Style.Font.Bold = true;
                hoja.Range("A1:G1").Style.Fill.BackgroundColor = XLColor.LightGray;

                for (int i = 0; i < lista.Count; i++)
                {
                    hoja.Cell(i + 2, 1).Value = lista[i].SKU;
                    hoja.Cell(i + 2, 2).Value = lista[i].Nombre;
                    hoja.Cell(i + 2, 3).Value = lista[i].Categoria;
                    hoja.Cell(i + 2, 4).Value = lista[i].PrecioVenta;
                    hoja.Cell(i + 2, 5).Value = lista[i].Stock;
                    hoja.Cell(i + 2, 6).Value = lista[i].CostoUnitario;
                    hoja.Cell(i + 2, 7).Value = lista[i].Ubicacion;
                }

                hoja.Columns().AdjustToContents();
                workbook.SaveAs(ruta);
            }
        }

        //  Exportar CSV 
        private void ExportarComoCSV(string ruta, List<Producto> lista)
        {
            using (StreamWriter sw = new StreamWriter(ruta, false, System.Text.Encoding.UTF8))
            {
                sw.WriteLine("SKU,Producto,Categoría,PrecioVenta,Stock,Costo,Ubicacion");

                foreach (var p in lista)
                {
                    string nombreLimpio = p.Nombre?.Replace(",", " ") ?? "";
                    string catLimpia = p.Categoria?.Replace(",", " ") ?? "";
                    string precioFormato = p.PrecioVenta.ToString(CultureInfo.InvariantCulture);
                    string costoFormato = p.CostoUnitario.ToString(CultureInfo.InvariantCulture);
                    string ubiLimpia = p.Ubicacion?.Replace(",", " ") ?? "";

                    sw.WriteLine($"{p.SKU},{nombreLimpio},{catLimpia},{precioFormato},{p.Stock},{costoFormato},{ubiLimpia}");
                }
            }
        }

        // =========================
        // ✅✅✅ LA "MAGIA" AQUÍ ✅✅✅
        // =========================

        // Evento que se dispara al terminar de editar una fila (Dar Enter / click afuera)
        private void dgProductos_RowEditEnding(object sender, DataGridRowEditEndingEventArgs e)
        {
            // Solo nos interesa si es una edición confirmada
            if (e.EditAction != DataGridEditAction.Commit)
                return;

            // Producto con los datos nuevos escritos en la grilla
            var productoEditado = e.Row.Item as Producto;
            if (productoEditado == null)
                return;

            // Evitar doble guardado por commits dobles
            if (_guardandoEdicion)
                return;

            _guardandoEdicion = true;

            // Hacemos el guardado luego del commit del binding
            Dispatcher.InvokeAsync(() =>
            {
                try
                {
                    GuardarEdicionInteligente(productoEditado);
                }
                finally
                {
                    _guardandoEdicion = false;
                }
            }, DispatcherPriority.Background);
        }

        private void GuardarEdicionInteligente(Producto productoNuevo)
        {
            using (var db = DatabaseHelper.GetConnection())
            {
                // 1) Buscar producto ORIGINAL (datos viejos)
                var productoViejo = db.Find<Producto>(productoNuevo.Id);
                if (productoViejo == null)
                    return;

                // 2) Si cambió el stock -> registrar movimiento
                if (productoViejo.Stock != productoNuevo.Stock)
                {
                    int diferencia = productoNuevo.Stock - productoViejo.Stock;
                    string sentido = diferencia > 0 ? "ENTRADA" : "SALIDA";

                    db.Insert(new Movimiento
                    {
                        SKU = productoNuevo.SKU,
                        ProductoNombre = productoNuevo.Nombre,
                        Tipo = "AJUSTE MANUAL", // Diferenciamos de importación
                        Cantidad = Math.Abs(diferencia),
                        Fecha = DateTime.Now,
                        Motivo = $"Edición rápida en grilla ({sentido})"
                    });
                }

                // 3) Guardar el producto completo con los nuevos datos
                db.Update(productoNuevo);
            }

            // 4) Refrescar reportes y UI
            ActualizarReportes();
        }

        // --- Helpers de parseo robusto ---
        private decimal ParseDecimalFlexible(string input)
        {
            if (string.IsNullOrWhiteSpace(input)) return 0m;
            input = input.Trim();
            if (decimal.TryParse(input, NumberStyles.Any, CultureInfo.InvariantCulture, out var v)) return v;
            if (decimal.TryParse(input, NumberStyles.Any, CultureInfo.CurrentCulture, out v)) return v;
            // Intentos de reemplazo
            string swapped = input.Replace(".", ",");
            if (decimal.TryParse(swapped, NumberStyles.Any, CultureInfo.CurrentCulture, out v)) return v;
            swapped = input.Replace(",", ".");
            if (decimal.TryParse(swapped, NumberStyles.Any, CultureInfo.InvariantCulture, out v)) return v;
            return 0m;
        }

        private int ParseIntFlexible(string input)
        {
            if (string.IsNullOrWhiteSpace(input)) return 0;
            input = input.Trim();
            if (int.TryParse(input, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n)) return n;
            if (int.TryParse(input, NumberStyles.Integer, CultureInfo.CurrentCulture, out n)) return n;
            return 0;
        }
    }
}
