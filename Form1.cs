using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Text;
using System.Text.Json;
using ExcelDataReader;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace ProgramaU4
{
    public partial class Form1 : Form
    {
        private DataGridView dgv;
        private PictureBox chartBar;
        private PictureBox chartPie;
        private TreeView treeView;
        private TextBox txtDescription;
        private Button btnUpload;

        
        private DataTable? loadedData;

        public Form1()
        {
            InitializeComponent();
            
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            InitializeCustomComponents();
            ShowEmptyState();
        }

        private void ShowEmptyState()
        {
            
            txtDescription.Text =
                "Suba un archivo (CSV, JSON, XML, Excel) usando el boton \"Subir archivo...\" " +
                "para visualizar los datos en la tabla, graficas y arbol de jerarquia.\r\n\r\n" +
                "Se detectara automaticamente:\r\n" +
                "- La primera columna de texto como etiqueta/categoria.\r\n" +
                "- La primera columna numerica como valor para las graficas.";
        }

        private async void UploadButton_Click(object? sender, EventArgs e)
        {
            using var ofd = new OpenFileDialog();
            ofd.Title = "Seleccionar archivo";
            ofd.Filter = "Todos los archivos|*.*|CSV|*.csv|JSON|*.json|XML|*.xml|Excel|*.xls;*.xlsx";
            if (ofd.ShowDialog() != DialogResult.OK) return;

            var path = ofd.FileName;
            try
            {
                DataTable dt = await Task.Run(() => LoadFileToDataTable(path));
                loadedData = dt;
                dgv.DataSource = dt;
                UpdateChartsFromDataTable(dt);
                UpdateTreeViewFromDataTable(dt);
                UpdateDescriptionFromDataTable(dt);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error al cargar archivo: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private DataTable LoadFileToDataTable(string path)
        {
            var ext = Path.GetExtension(path).ToLowerInvariant();
            return ext switch
            {
                ".csv" => LoadCsv(path),
                ".json" => LoadJson(path),
                ".xml" => LoadXml(path),
                ".xls" or ".xlsx" => LoadExcel(path),
                _ => LoadTextAsTable(path),
            };
        }

        private DataTable LoadCsv(string path)
        {
            var dt = new DataTable();
            using var sr = new StreamReader(path, Encoding.Default);
            string? header = sr.ReadLine();
            if (header == null) return dt;
            var columns = header.Split(',');
            foreach (var c in columns) dt.Columns.Add(c.Trim());
            while (!sr.EndOfStream)
            {
                var line = sr.ReadLine();
                if (line == null) continue;
                var fields = line.Split(',');
                dt.Rows.Add(fields);
            }
            return dt;
        }

        private DataTable LoadJson(string path)
        {
            var txt = File.ReadAllText(path);
            using var doc = JsonDocument.Parse(txt);
            var root = doc.RootElement;
            var dt = new DataTable();
            if (root.ValueKind == JsonValueKind.Array)
            {
                foreach (var el in root.EnumerateArray())
                {
                    if (el.ValueKind != JsonValueKind.Object) continue;
                    if (dt.Columns.Count == 0)
                    {
                        foreach (var prop in el.EnumerateObject()) dt.Columns.Add(prop.Name);
                    }
                    var row = dt.NewRow();
                    foreach (var prop in el.EnumerateObject()) row[prop.Name] = prop.Value.ToString();
                    dt.Rows.Add(row);
                }
            }
            else if (root.ValueKind == JsonValueKind.Object)
            {
                if (dt.Columns.Count == 0)
                {
                    foreach (var prop in root.EnumerateObject()) dt.Columns.Add(prop.Name);
                }
                var row = dt.NewRow();
                foreach (var prop in root.EnumerateObject()) row[prop.Name] = prop.Value.ToString();
                dt.Rows.Add(row);
            }
            return dt;
        }

        private DataTable LoadXml(string path)
        {
            var ds = new DataSet();
            ds.ReadXml(path);
            if (ds.Tables.Count > 0) return ds.Tables[0];
            return new DataTable();
        }

        private DataTable LoadExcel(string path)
        {
            using var stream = File.Open(path, FileMode.Open, FileAccess.Read);
            using var reader = ExcelReaderFactory.CreateReader(stream);
            var conf = new ExcelDataSetConfiguration
            {
                ConfigureDataTable = _ => new ExcelDataTableConfiguration { UseHeaderRow = true }
            };
            var ds = reader.AsDataSet(conf);
            if (ds.Tables.Count > 0) return ds.Tables[0];
            return new DataTable();
        }

        private DataTable LoadTextAsTable(string path)
        {
            var dt = new DataTable();
            dt.Columns.Add("Line");
            foreach (var line in File.ReadAllLines(path)) dt.Rows.Add(line);
            return dt;
        }

        private void Form1_Resize(object? sender, EventArgs e)
        {
            
            if (chartBar != null && chartPie != null && loadedData != null)
            {
                UpdateChartsFromDataTable(loadedData);
            }
        }

        private void InitializeCustomComponents()
        {
            
            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 3
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55F));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45F));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 35F));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 15F));

            
            dgv = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect
            };

            
            chartBar = new PictureBox { Dock = DockStyle.Fill, BackColor = Color.White, BorderStyle = BorderStyle.FixedSingle };

            
            chartPie = new PictureBox { Dock = DockStyle.Fill, BackColor = Color.White, BorderStyle = BorderStyle.FixedSingle };

           
            treeView = new TreeView { Dock = DockStyle.Fill };

           
            txtDescription = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical
            };

            
            var panelLeft = new Panel { Dock = DockStyle.Fill };
            btnUpload = new Button { Text = "Subir archivo...", Dock = DockStyle.Top, Height = 30 };
            btnUpload.Click += UploadButton_Click;
            dgv.Dock = DockStyle.Fill;
            panelLeft.Controls.Add(dgv);
            panelLeft.Controls.Add(btnUpload);

            layout.Controls.Add(panelLeft, 0, 0);
            layout.SetRowSpan(panelLeft, 2);

            
            var rightSplit = new SplitContainer { Dock = DockStyle.Fill, Orientation = Orientation.Horizontal, BorderStyle = BorderStyle.None };
            rightSplit.Panel1.Controls.Add(chartBar);
            rightSplit.Panel2.Controls.Add(chartPie);
            layout.Controls.Add(rightSplit, 1, 0);
            layout.SetRowSpan(rightSplit, 2);

            
            layout.Controls.Add(treeView, 0, 2);

            
            layout.Controls.Add(txtDescription, 1, 2);

            this.Controls.Add(layout);
        }

        // ============================================================
        // Logica para extraer datos graficables de cualquier DataTable
        // ============================================================

       
        private List<(string Label, double Total)> ExtractChartData(DataTable dt)
        {
            
            string? labelCol = null;
            string? valueCol = null;

            foreach (DataColumn col in dt.Columns)
            {
                if (labelCol == null && IsTextColumn(dt, col))
                    labelCol = col.ColumnName;
                if (valueCol == null && IsNumericColumn(dt, col))
                    valueCol = col.ColumnName;
                if (labelCol != null && valueCol != null) break;
            }

            var result = new List<(string Label, double Total)>();

            if (labelCol == null || valueCol == null)
            {
                
                if (labelCol != null)
                {
                    var groups = dt.AsEnumerable()
                        .GroupBy(r => r[labelCol]?.ToString() ?? "(vacio)")
                        .Select(g => (Label: g.Key, Total: (double)g.Count()))
                        .OrderByDescending(x => x.Total)
                        .ToList();
                    return groups;
                }
               
                if (valueCol != null)
                {
                    int idx = 0;
                    foreach (DataRow row in dt.Rows)
                    {
                        if (double.TryParse(row[valueCol]?.ToString(), out double v))
                            result.Add(($"Fila {idx + 1}", v));
                        idx++;
                    }
                    return result;
                }
                return result;
            }

            
            var grouped = dt.AsEnumerable()
                .GroupBy(r => r[labelCol]?.ToString() ?? "(vacio)")
                .Select(g => (
                    Label: g.Key,
                    Total: g.Sum(r =>
                    {
                        double.TryParse(r[valueCol]?.ToString(), out double v);
                        return v;
                    })
                ))
                .OrderByDescending(x => x.Total)
                .ToList();

            return grouped;
        }

        private bool IsTextColumn(DataTable dt, DataColumn col)
        {
            if (col.DataType == typeof(string)) return true;
            
            if (col.DataType == typeof(object))
            {
                int textCount = 0;
                int total = Math.Min(dt.Rows.Count, 20);
                for (int i = 0; i < total; i++)
                {
                    var val = dt.Rows[i][col]?.ToString();
                    if (!string.IsNullOrEmpty(val) && !double.TryParse(val, out _))
                        textCount++;
                }
                return textCount > total / 2;
            }
            return false;
        }

        private bool IsNumericColumn(DataTable dt, DataColumn col)
        {
            var t = col.DataType;
            if (t == typeof(int) || t == typeof(double) || t == typeof(float) ||
                t == typeof(decimal) || t == typeof(long) || t == typeof(short))
                return true;
            
            if (t == typeof(string) || t == typeof(object))
            {
                int numCount = 0;
                int total = Math.Min(dt.Rows.Count, 20);
                for (int i = 0; i < total; i++)
                {
                    var val = dt.Rows[i][col]?.ToString();
                    if (!string.IsNullOrEmpty(val) && double.TryParse(val, out _))
                        numCount++;
                }
                return numCount > total / 2;
            }
            return false;
        }

        // ============================================================
        // Actualizar graficas, treeview y descripcion desde DataTable
        // ============================================================

        private void UpdateChartsFromDataTable(DataTable dt)
        {
            var chartData = ExtractChartData(dt);
            if (chartData.Count == 0)
            {
                
                chartBar.Image?.Dispose();
                chartBar.Image = null;
                chartPie.Image?.Dispose();
                chartPie.Image = null;
                return;
            }
            DrawBarChart(chartData);
            DrawPieChart(chartData);
        }

        private void UpdateTreeViewFromDataTable(DataTable dt)
        {
            treeView.Nodes.Clear();

            if (dt.Columns.Count == 0 || dt.Rows.Count == 0) return;

            
            string? labelCol = null;
            string? valueCol = null;
            string? secondLabelCol = null;

            foreach (DataColumn col in dt.Columns)
            {
                if (labelCol == null && IsTextColumn(dt, col))
                {
                    labelCol = col.ColumnName;
                    continue;
                }
                if (secondLabelCol == null && IsTextColumn(dt, col))
                {
                    secondLabelCol = col.ColumnName;
                    continue;
                }
                if (valueCol == null && IsNumericColumn(dt, col))
                {
                    valueCol = col.ColumnName;
                }
            }

            if (labelCol == null)
            {
                
                int idx = 0;
                foreach (DataRow row in dt.Rows)
                {
                    var vals = string.Join(" | ", dt.Columns.Cast<DataColumn>().Select(c => row[c]?.ToString()));
                    treeView.Nodes.Add(new TreeNode($"Fila {idx + 1}: {vals}"));
                    idx++;
                }
                treeView.ExpandAll();
                return;
            }

          
            var groups = dt.AsEnumerable().GroupBy(r => r[labelCol]?.ToString() ?? "(vacio)");

            foreach (var g in groups)
            {
                double groupTotal = 0;
                if (valueCol != null)
                    groupTotal = g.Sum(r => { double.TryParse(r[valueCol]?.ToString(), out double v); return v; });

                string nodeText = valueCol != null
                    ? $"{g.Key} (Total: {groupTotal:N2})"
                    : $"{g.Key} ({g.Count()} registros)";

                var catNode = new TreeNode(nodeText);

                if (secondLabelCol != null)
                {
                   
                    var subGroups = g.GroupBy(r => r[secondLabelCol]?.ToString() ?? "(vacio)");
                    foreach (var sg in subGroups)
                    {
                        double subTotal = 0;
                        if (valueCol != null)
                            subTotal = sg.Sum(r => { double.TryParse(r[valueCol]?.ToString(), out double v); return v; });

                        string subText = valueCol != null
                            ? $"{sg.Key} - Valor: {subTotal:N2}"
                            : $"{sg.Key} ({sg.Count()} registros)";

                        var subNode = new TreeNode(subText);

                        
                        if (valueCol != null && groupTotal > 0)
                        {
                            double pct = subTotal / groupTotal;
                            if (pct >= 0.5) subNode.ForeColor = Color.DarkRed;
                            else if (pct >= 0.3) subNode.ForeColor = Color.OrangeRed;
                            else if (pct >= 0.1) subNode.ForeColor = Color.DarkBlue;
                            else subNode.ForeColor = Color.Gray;
                        }

                        catNode.Nodes.Add(subNode);
                    }
                }
                else
                {
                    
                    foreach (DataRow row in g)
                    {
                        var otherCols = dt.Columns.Cast<DataColumn>()
                            .Where(c => c.ColumnName != labelCol)
                            .Select(c => $"{c.ColumnName}: {row[c]}");
                        var childNode = new TreeNode(string.Join(" | ", otherCols));
                        catNode.Nodes.Add(childNode);
                    }
                }

                treeView.Nodes.Add(catNode);
            }
            treeView.ExpandAll();
        }

        private void UpdateDescriptionFromDataTable(DataTable dt)
        {
            var chartData = ExtractChartData(dt);
            var sb = new StringBuilder();
            sb.AppendLine($"Archivo cargado: {dt.Rows.Count} filas, {dt.Columns.Count} columnas.");
            sb.AppendLine($"Columnas: {string.Join(", ", dt.Columns.Cast<DataColumn>().Select(c => c.ColumnName))}");
            sb.AppendLine();

            if (chartData.Count > 0)
            {
                sb.AppendLine("Resumen de datos graficados:");
                double grandTotal = chartData.Sum(x => x.Total);
                foreach (var item in chartData)
                {
                    double pct = grandTotal > 0 ? (item.Total / grandTotal) * 100 : 0;
                    sb.AppendLine($"  {item.Label}: {item.Total:N2} ({pct:F1}%)");
                }
                sb.AppendLine();
                sb.AppendLine($"Total general: {grandTotal:N2}");
            }
            else
            {
                sb.AppendLine("No se detectaron columnas numericas para graficar.");
            }

            txtDescription.Text = sb.ToString();
        }

        // ============================================================
        // Dibujo de graficas
        // ============================================================

        private void DrawBarChart(List<(string Label, double Total)> data)
        {
            int width = Math.Max(300, chartBar.Width > 0 ? chartBar.Width : 400);
            int height = Math.Max(200, chartBar.Height > 0 ? chartBar.Height : 200);
            var bmp = new Bitmap(width, height);
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.White);
                if (data.Count == 0) { chartBar.Image?.Dispose(); chartBar.Image = bmp; return; }

                var max = data.Max(d => d.Total);
                if (max <= 0) max = 1;
                int margin = 40;
                int barWidth = Math.Max(20, (width - margin * 2) / Math.Max(1, data.Count * 2));
                int x = margin;
                var fonts = new Font("Segoe UI", 9);
                for (int i = 0; i < data.Count; i++)
                {
                    double val = data[i].Total;
                    int barHeight = (int)((height - margin * 2) * (val / max));
                    barHeight = Math.Max(1, barHeight);
                    var rect = new Rectangle(x, height - margin - barHeight, barWidth, barHeight);
                    g.FillRectangle(Brushes.SteelBlue, rect);
                    g.DrawRectangle(Pens.Black, rect);
                    var label = data[i].Label;
                    g.DrawString(label, fonts, Brushes.Black, x, height - margin + 2);
                    g.DrawString(val.ToString("N0"), fonts, Brushes.Black, x, height - margin - barHeight - 18);
                    x += barWidth + barWidth; 
                }
                g.DrawString("Grafico de Barras", new Font("Segoe UI", 10, FontStyle.Bold), Brushes.Black, margin, 4);
            }
            chartBar.Image?.Dispose();
            chartBar.Image = bmp;
        }

        private void DrawPieChart(List<(string Label, double Total)> data)
        {
            int clientW = chartPie.Width > 0 ? chartPie.Width : 300;
            int clientH = chartPie.Height > 0 ? chartPie.Height : 300;
           
            int pieSize = Math.Max(200, Math.Min(clientW, clientH));
            int bmpWidth = Math.Max(pieSize + 160, clientW);

            using var bmp = new Bitmap(bmpWidth, pieSize);
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.White);
                var total = data.Sum(d => d.Total);
                if (total <= 0)
                {
                    chartPie.Image?.Dispose();
                    chartPie.Image = (Bitmap)bmp.Clone();
                    return;
                }

                int x = 10, y = 30;
                int w = Math.Max(1, pieSize - 20);
                int h = Math.Max(1, pieSize - 60);
                float startAngle = 0f;
                var colors = new[] { Color.SteelBlue, Color.Orange, Color.MediumSeaGreen, Color.Goldenrod, Color.MediumPurple, Color.Tomato, Color.CornflowerBlue, Color.Coral, Color.DarkCyan, Color.Orchid };
                using var fonts = new Font("Segoe UI", 9);
                for (int i = 0; i < data.Count; i++)
                {
                    float sweep = (float)(data[i].Total / total) * 360f;
                    using (var brush = new SolidBrush(colors[i % colors.Length]))
                    {
                        g.FillPie(brush, x, y, w, h, startAngle, sweep);
                        g.DrawPie(Pens.Black, x, y, w, h, startAngle, sweep);
                        
                        var legendX = x + w + 10;
                        var legendY = y + i * 20;
                        if (legendY + 14 < pieSize)
                        {
                            g.FillRectangle(brush, legendX, legendY, 12, 12);
                            g.DrawRectangle(Pens.Black, legendX, legendY, 12, 12);
                            double pct = (data[i].Total / total) * 100;
                            g.DrawString($"{data[i].Label} ({pct:F1}%)", fonts, Brushes.Black, legendX + 16, legendY - 2);
                        }
                    }
                    startAngle += sweep;
                }
                using var titleFont = new Font("Segoe UI", 10, FontStyle.Bold);
                g.DrawString("Grafico de Pastel", titleFont, Brushes.Black, 4, 4);
            }
            chartPie.Image?.Dispose();
            chartPie.Image = (Bitmap)bmp.Clone();
        }
    }
}
