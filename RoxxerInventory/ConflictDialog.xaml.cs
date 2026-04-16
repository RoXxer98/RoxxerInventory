using System.Windows;

namespace RoxxerInventory
{
    // Definimos los posibles resultados para que sea fácil de entender
    public enum AccionConflicto
    {
        Cancelar,
        Sumar,
        Reemplazar
    }

    public partial class ConflictDialog : Window
    {
        // Esta propiedad guardará qué botón presionó el usuario
        public AccionConflicto Seleccion { get; private set; } = AccionConflicto.Cancelar;

        public ConflictDialog()
        {
            InitializeComponent();
        }

        private void btnSumar_Click(object sender, RoutedEventArgs e)
        {
            Seleccion = AccionConflicto.Sumar;
            this.DialogResult = true; // Cierra la ventana indicando éxito
        }

        private void btnReemplazar_Click(object sender, RoutedEventArgs e)
        {
            Seleccion = AccionConflicto.Reemplazar;
            this.DialogResult = true;
        }

        private void btnCancelar_Click(object sender, RoutedEventArgs e)
        {
            Seleccion = AccionConflicto.Cancelar;
            this.DialogResult = false; // Cierra indicando cancelación
        }
    }
}