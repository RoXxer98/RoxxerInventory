using SQLite;
using System;

namespace RoxxerInventory
{
    public class Producto
    {
        [PrimaryKey, AutoIncrement]
        public int Id { get; set; }

        [Indexed]
        public string? SKU { get; set; } // Identificador único
        public string? Nombre { get; set; }
        public string? Categoria { get; set; }
        public string? Ubicacion { get; set; } // Bodega, Pasillo A1, etc.
        public string? UnidadMedida { get; set; } // Unidad, Caja, Litro...

        // --- VALORACIÓN ---
        public decimal CostoUnitario { get; set; } // Cuánto nos cuesta comprarlo
        public decimal PrecioVenta { get; set; }   // A cómo lo vendemos

        // --- STOCK ---
        public int Stock { get; set; }
        public int StockMinimo { get; set; } // Punto de reorden (Alerta)

        public string? Notas { get; set; } // Observaciones
    }
}