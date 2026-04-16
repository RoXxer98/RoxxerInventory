# RoxxerInventory

Sistema de inventario de escritorio para Windows — C# · WPF · .NET 10 · SQLite

![.NET](https://img.shields.io/badge/.NET-10.0-512BD4?style=flat-square&logo=dotnet)
![WPF](https://img.shields.io/badge/WPF-Windows-0078D6?style=flat-square&logo=windows)
![SQLite](https://img.shields.io/badge/SQLite-Local-003B57?style=flat-square&logo=sqlite)
![License](https://img.shields.io/badge/Licencia-MIT-green?style=flat-square)

## ¿Qué es?

RoxxerInventory es una aplicación de escritorio profesional para gestión de inventario.
Permite controlar productos, registrar movimientos de stock, importar catálogos desde
Excel/CSV y generar reportes analíticos — todo de forma local, sin internet ni servidores.

## Funcionalidades

- **Gestión de productos** — CRUD completo con edición directa en grilla
- **Importación inteligente** — Excel `.xlsx` y CSV con detección de conflictos por SKU
- **Historial de movimientos** — Auditoría automática de cada cambio de stock
- **Dashboard en tiempo real** — Valor total, unidades, alertas y gráfica por categoría
- **Reportes avanzados** — Valorización, stock crítico y rotación exportables a Excel
- **100% offline** — Datos en SQLite local, sin dependencias externas

## Stack

| Tecnología | Uso |
|---|---|
| C# / .NET 10 | Runtime y lógica principal |
| WPF + XAML | Interfaz de usuario con data binding |
| SQLite | Base de datos local sin servidor |
| ClosedXML | Lectura/escritura de archivos Excel |
| ScottPlot.WPF | Gráficas del dashboard |
| Material Design Themes | Sistema de diseño MD3 |

## Instalación

### Requisitos
- Windows 10/11 (x64)
- [.NET 10 Runtime](https://dotnet.microsoft.com/download/dotnet/10.0)

### Pasos
```bash
git clone https://github.com/RoXxer/RoxxerInventory.git
cd RoxxerInventory
dotnet build
dotnet run
