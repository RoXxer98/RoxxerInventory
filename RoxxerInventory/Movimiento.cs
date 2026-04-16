using SQLite;
using System;

namespace RoxxerInventory
{
    public class Movimiento
    {
        [PrimaryKey, AutoIncrement]
        public int Id { get; set; }

        public string? SKU { get; set; }
        public string? ProductoNombre { get; set; }

        public string Tipo { get; set; } = "AJUSTE"; // ENTRADA, SALIDA, AJUSTE
        public int Cantidad { get; set; }
        public DateTime Fecha { get; set; }
        public string? Motivo { get; set; } // "Compra", "Venta", "Dañado", "Robo"
    }
}