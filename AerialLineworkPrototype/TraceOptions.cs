using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace AerialLinework
{
    internal sealed class TraceOptions : Form
    {
        private readonly ComboBox image = new ComboBox();
        private readonly TextBox python = new TextBox();
        private readonly TextBox epsg = new TextBox();
        private readonly CheckBox confirm = new CheckBox();

        internal string ImagePath { get { return image.Text.Trim(); } }
        internal string PythonPath { get { return python.Text.Trim(); } }
        internal int Epsg { get { return Int32.Parse(epsg.Text.Trim()); } }

        internal TraceOptions(IEnumerable<string> images, string suggestedEpsg, string modelGcs)
        {
            Text = "Aerial Linework Prototype";
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(650, 226);
            MinimumSize = new Size(540, 255);
            var grid = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(12), ColumnCount = 3 };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 132));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
            Controls.Add(grid);
            AddRow(grid, 0, "Local RGB GeoTIFF", image, Browse(image, "GeoTIFF (*.tif;*.tiff)|*.tif;*.tiff"));
            AddRow(grid, 1, "Desktop Python", python, Browse(python, "Python executable (*.exe)|*.exe"));
            AddRow(grid, 2, "Projected model EPSG", epsg, null);
            var name = new Label { Text = modelGcs, AutoSize = true, Anchor = AnchorStyles.Left };
            grid.Controls.Add(name, 1, 3);
            grid.SetColumnSpan(name, 2);
            confirm.Text = "The DGN uses this EPSG grid, and the aerial uses its embedded georeference without manual placement adjustments.";
            confirm.Dock = DockStyle.Fill;
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 22));
            grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
            grid.Controls.Add(confirm, 0, 4);
            grid.SetColumnSpan(confirm, 3);
            var run = new Button { Text = "Trace and review", AutoSize = true };
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
            var actions = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill };
            actions.Controls.Add(run);
            actions.Controls.Add(cancel);
            grid.Controls.Add(actions, 0, 5);
            grid.SetColumnSpan(actions, 3);
            AcceptButton = run;
            CancelButton = cancel;
            run.Click += (sender, args) => Submit();
            image.Items.AddRange(images.Distinct(StringComparer.OrdinalIgnoreCase).Cast<object>().ToArray());
            if (image.Items.Count > 0) image.SelectedIndex = 0;
            epsg.Text = suggestedEpsg;
            var pythonRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs", "Python");
            if (Directory.Exists(pythonRoot))
                python.Text = Directory.GetDirectories(pythonRoot).OrderByDescending(path => path)
                    .Select(folder => Path.Combine(folder, "pythonw.exe")).FirstOrDefault(File.Exists) ?? "";
        }

        private static void AddRow(TableLayoutPanel layout, int row, string label, Control input, Button browse)
        {
            layout.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left }, 0, row);
            input.Dock = DockStyle.Fill;
            layout.Controls.Add(input, 1, row);
            if (browse != null) layout.Controls.Add(browse, 2, row);
        }

        private static Button Browse(Control field, string filter)
        {
            var button = new Button { Text = "Browse…", Dock = DockStyle.Fill };
            button.Click += (sender, args) => {
                using (var dialog = new OpenFileDialog { Filter = filter, CheckFileExists = true })
                    if (dialog.ShowDialog(button.FindForm()) == DialogResult.OK) field.Text = dialog.FileName;
            };
            return button;
        }

        private void Submit()
        {
            int code;
            if (!AerialTrace.IsLocal(ImagePath) || !AerialTrace.IsTiff(ImagePath))
                MessageBox.Show(this, "Choose an RGB GeoTIFF on a local fixed drive.");
            else if (!AerialTrace.IsLocal(PythonPath) || !PythonPath.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
                MessageBox.Show(this, "Choose local desktop Python with Tk and Pillow.");
            else if (!Int32.TryParse(epsg.Text.Trim(), out code) || code <= 0)
                MessageBox.Show(this, "Enter the numeric EPSG code for the model's projected grid.");
            else if (!confirm.Checked)
                MessageBox.Show(this, "Confirm the model grid and aerial alignment.");
            else DialogResult = DialogResult.OK;
        }
    }
}
