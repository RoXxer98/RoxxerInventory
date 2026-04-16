using SQLite;
using System;
using System.IO;

namespace RoxxerInventory
{
    public class DatabaseHelper
    {
        private static string databasePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "RoxxerData", "inventario_pro.db");

        public static void InitializeDatabase()
        {
            string? directorio = Path.GetDirectoryName(databasePath);
            if (!string.IsNullOrEmpty(directorio) && !Directory.Exists(directorio))
            {
                Directory.CreateDirectory(directorio);
            }

            using (var db = new SQLiteConnection(databasePath))
            {
                db.CreateTable<Producto>();
                db.CreateTable<Movimiento>(); // Nueva tabla
            }
        }

        public static SQLiteConnection GetConnection() => new SQLiteConnection(databasePath);
    }
}