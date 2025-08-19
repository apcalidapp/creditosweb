using System.IO;
using System.Drawing;
using System.Drawing.Imaging;
using System.Web.Mvc;
using System.Web.UI.DataVisualization.Charting;
using System.Web.UI.WebControls;

namespace DocumentosDigitalesService.Controllers
{
    public class graficoController : Controller
    {
        public ActionResult GetChartImage()
        {
            // Crear el gráfico de pastel en 3D
            Chart chart = new Chart();
            chart.Width = new Unit(400);
            chart.Height = new Unit(400);

            // Agregar el área de gráfico al gráfico
            chart.ChartAreas.Add(new ChartArea());

            // Configurar el tamaño y la posición del área del gráfico
            chart.ChartAreas[0].Position = new ElementPosition(0, 0, 80, 80);

            // Configurar el tamaño y la posición del área de trazado interno
            //chart.ChartAreas[0].InnerPlotPosition = new ElementPosition(0, 0, 100, 100);

            // Agregar los datos al gráfico
            string[] categorias = { "A", "B", "C", "D" };
            int[] valores = { 30, 20, 40, 10 };

            Series series = new Series();
            series.ChartType = SeriesChartType.Pie;

            for (int i = 0; i < categorias.Length; i++)
            {
                DataPoint dataPoint = new DataPoint();
                dataPoint.AxisLabel = categorias[i];
                dataPoint.YValues = new double[] { (double)valores[i] };
                dataPoint.Label = categorias[i]; // Muestra el nombre de la categoría en la etiqueta
                dataPoint.Font = new Font("Arial", 12, FontStyle.Bold);

                // Configurar la propiedad PieLabelStyle para mostrar la etiqueta fuera del gráfico
                dataPoint.SetCustomProperty("PieLabelStyle", "Outside");

                series.Points.Add(dataPoint);
            }

            // Configurar opciones adicionales para la serie
            series.IsValueShownAsLabel = true; // Muestra las etiquetas de las categorías

            chart.Series.Add(series);

            // Configurar opciones adicionales para el gráfico en 3D
            chart.ChartAreas[0].Area3DStyle.Enable3D = true;
            chart.ChartAreas[0].Area3DStyle.Inclination = 65;
            chart.ChartAreas[0].Area3DStyle.Rotation = 45;

            // Generar la imagen del gráfico
            MemoryStream memoryStream = new MemoryStream();
            chart.SaveImage(memoryStream, ChartImageFormat.Png);

            // Obtener los bytes de la imagen
            byte[] imageBytes = memoryStream.ToArray();

            // Cerrar el MemoryStream
            memoryStream.Close();

            // Devolver la imagen como un archivo de imagen
            return File(imageBytes, "image/png");
        }
    }
}