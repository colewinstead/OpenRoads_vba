using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Bentley.MstnPlatformNET;
using Bentley.MstnPlatformNET.InteropServices;
using B = Bentley.Interop.MicroStationDGN;

namespace AerialLinework
{
    [AddIn(MdlTaskID = "AerialTrace")]
    public sealed class AerialTrace : AddIn
    {
        internal static AerialTrace Instance;
        internal B.ModelReference Model;
        internal string ModelContext;
        internal B.Point3d[] Boundary;
        private PolygonPicker picker;

        private AerialTrace(IntPtr descriptor) : base(descriptor) { }

        protected override int Run(string[] commandLine)
        {
            Instance = this;
            App.ShowPrompt("Aerial Linework: AERIALTRACE DRAW or AERIALTRACE SHAPE.");
            return 0;
        }

        internal static B.Application App { get { return Utilities.ComApp; } }

        internal void CaptureContext()
        {
            var model = App.ActiveModelReference;
            if (model.Is3D || model.Type != B.MsdModelType.Normal)
                throw new InvalidOperationException("Open a 2D design model.");
            Model = model;
            ModelContext = Context(model);
            Boundary = null;
        }

        internal void CheckContext()
        {
            if (Model == null || !Model.IsActive || Context(App.ActiveModelReference) != ModelContext)
                throw new InvalidOperationException("Capture the AOI again in the intended model.");
        }

        private static string Context(B.ModelReference model)
        {
            var gcs = ModelGcs(model);
            return String.Join("|", model.DesignFile.FullName, model.Name, model.UORsPerMasterUnit,
                MetresPerUnit(model), gcs == null ? "" : gcs.Name, gcs == null ? "" : gcs.Source);
        }

        private static B.GeographicCoordinateSystem ModelGcs(B.ModelReference model)
        {
            try { return model.GetGCS(true); }
            catch (COMException) { return null; }
        }

        internal static double MetresPerUnit(B.ModelReference model)
        {
            var unit = model.get_MasterUnit();
            if (unit.Base != B.MsdMeasurementBase.Meter || unit.UnitsPerBaseNumerator <= 0 || unit.UnitsPerBaseDenominator <= 0)
                throw new InvalidOperationException("The model needs linear working units.");
            return unit.UnitsPerBaseDenominator / unit.UnitsPerBaseNumerator;
        }

        internal void AcceptBoundary(B.Point3d[] vertices)
        {
            CheckContext();
            if (vertices.Length < 3 || vertices.Length > 4998)
                throw new InvalidOperationException("Use a polygon with 3 to 4,998 vertices.");
            Boundary = vertices;
            App.ShowPrompt("AOI captured. Run AERIALTRACE REVIEW.");
        }

        internal void Draw()
        {
            CaptureContext();
            picker = new PolygonPicker(this);
            App.CommandState.StartPrimitive(picker);
        }

        internal void Shape()
        {
            CaptureContext();
            var selected = Model.GetSelectedElements();
            if (!selected.MoveNext()) throw new InvalidOperationException("Select a closed shape first.");
            var shape = selected.Current;
            if (selected.MoveNext() || shape.Type != B.MsdElementType.Shape || !shape.ModelReference.IsActive || shape.ModelReference.IsAttachment)
                throw new InvalidOperationException("Select exactly one simple closed shape in the active model.");
            AcceptBoundary(shape.AsVertexList().GetVertices());
        }

        internal void Review()
        {
            CheckContext();
            if (Boundary == null) throw new InvalidOperationException("Run AERIALTRACE DRAW or AERIALTRACE SHAPE first.");
            var gcs = ModelGcs(Model);
            var epsg = gcs == null ? "" : gcs.Source ?? "";
            var modelGcs = gcs == null ? "" : gcs.Name;
            epsg = epsg.StartsWith("EPSG:", StringComparison.OrdinalIgnoreCase) ? epsg.Substring(5).Trim() : "";
            using (var options = new TraceOptions(FindAerials(), epsg, modelGcs))
            {
                if (options.ShowDialog() != DialogResult.OK) return;
                var request = new {
                    image = options.ImagePath,
                    epsg = options.Epsg,
                    metres_per_unit = MetresPerUnit(Model),
                    aoi = Boundary.Select(point => new[] { point.X, point.Y }).ToArray()
                };
                var job = Path.Combine(Path.GetTempPath(), "AerialLineworkPrototype-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(job);
                try
                {
                    var serializer = new JavaScriptSerializer();
                    File.WriteAllText(Path.Combine(job, "request.json"), serializer.Serialize(request), Encoding.UTF8);
                    var root = Path.GetDirectoryName(new Uri(typeof(AerialTrace).Assembly.CodeBase).LocalPath);
                    var review = Path.Combine(root, "review.py");
                    if (!File.Exists(review)) throw new IOException("Keep review.py and trace.py beside the add-in DLL.");
                    var processInfo = new ProcessStartInfo(options.PythonPath, Quote(review) + " " + Quote(job));
                    processInfo.UseShellExecute = false;
                    processInfo.CreateNoWindow = true;
                    using (var process = Process.Start(processInfo))
                    {
                        process.WaitForExit();
                        if (process.ExitCode == 2) return;
                        if (process.ExitCode != 0)
                        {
                            var errorPath = Path.Combine(job, "error.txt");
                            var error = File.Exists(errorPath) ? File.ReadAllText(errorPath) : "Check Python, Pillow, and Tk.";
                            throw new InvalidOperationException(error);
                        }
                    }
                    CheckContext();
                    AddReviewed(Path.Combine(job, "approved.tsv"));
                }
                finally
                {
                    try { Directory.Delete(job, true); }
                    catch (IOException) { App.ShowPrompt("Review files remain in " + job); }
                    catch (UnauthorizedAccessException) { App.ShowPrompt("Review files remain in " + job); }
                }
            }
        }

        private IEnumerable<string> FindAerials()
        {
            var folder = Path.GetDirectoryName(Model.DesignFile.FullName);
            foreach (B.Raster raster in App.RasterManager.Rasters)
            {
                string path;
                try
                {
                    path = raster.RasterInformation.Name;
                    if (String.IsNullOrWhiteSpace(path) || path.Contains("://")) continue;
                    if (!Path.IsPathRooted(path)) path = Path.GetFullPath(Path.Combine(folder, path));
                }
                catch (COMException) { continue; }
                catch (ArgumentException) { continue; }
                catch (NotSupportedException) { continue; }
                if (IsLocal(path) && IsTiff(path)) yield return path;
            }
        }

        private void AddReviewed(string path)
        {
            var pending = new List<KeyValuePair<string, B.LineElement>>();
            foreach (var row in File.ReadLines(path))
            {
                var fields = row.Split('\t');
                if (fields.Length < 5 || fields.Length > 8001 || fields.Length % 2 != 1 || pending.Count >= 1500)
                    throw new InvalidDataException("Invalid reviewed linework.");
                var kind = fields[0];
                if (kind != "PAVEMENT" && kind != "CURB" && kind != "SIDEWALK")
                    throw new InvalidDataException("Unrecognized reviewed feature type.");
                var points = new B.Point3d[(fields.Length - 1) / 2];
                for (int i = 0; i < points.Length; i++)
                {
                    points[i].X = ParseCoordinate(fields[2 * i + 1]);
                    points[i].Y = ParseCoordinate(fields[2 * i + 2]);
                }
                pending.Add(new KeyValuePair<string, B.LineElement>("AERIAL_EX_" + kind, App.CreateLineElement1(null, ref points)));
            }
            if (pending.Count == 0 || MessageBox.Show("Add " + pending.Count + " approved lines to " + Model.Name + "?",
                "Write approved DGN linework", MessageBoxButtons.OKCancel) != DialogResult.OK) return;
            CheckContext();
            var levels = new Dictionary<string, B.Level>(StringComparer.OrdinalIgnoreCase);
            foreach (B.Level level in Model.DesignFile.Levels) levels[level.Name] = level;
            var added = new List<B.LineElement>();
            var createdLevels = new List<B.Level>();
            try
            {
                foreach (var name in pending.Select(item => item.Key).Distinct())
                {
                    B.Level level;
                    if (!levels.TryGetValue(name, out level) || level.IsFromLevelLibrary)
                    {
                        levels[name] = level = Model.DesignFile.AddNewLevel(name);
                        createdLevels.Add(level);
                    }
                    if (level.IsLocked || level.ElementAccess != B.MsdLevelElementAccess.All)
                        throw new InvalidOperationException("Output level is not writable: " + name);
                }
                if (createdLevels.Count > 0) Model.DesignFile.RewriteLevels();
                foreach (var item in pending)
                {
                    item.Value.Level = levels[item.Key];
                    item.Value.Color = App.ByLevelColor();
                    item.Value.LineStyle = App.ByLevelLineStyle();
                    item.Value.LineWeight = App.ByLevelLineWeight();
                    Model.AddElement(item.Value);
                    added.Add(item.Value);
                }
            }
            catch
            {
                foreach (var element in added) Model.RemoveElement(element);
                foreach (var level in createdLevels) Model.DesignFile.DeleteLevel(level);
                if (createdLevels.Count > 0) Model.DesignFile.RewriteLevels();
                throw;
            }
            Boundary = null;
            App.ShowPrompt(added.Count + " approved lines added.");
        }

        private static double ParseCoordinate(string value)
        {
            var result = Double.Parse(value, NumberStyles.Float, CultureInfo.InvariantCulture);
            if (Double.IsNaN(result) || Double.IsInfinity(result)) throw new InvalidDataException("Invalid XY coordinate.");
            return result;
        }

        private static string Quote(string path) { return "\"" + path + "\""; }

        internal static bool IsTiff(string path)
        {
            var extension = Path.GetExtension(path);
            return String.Equals(extension, ".tif", StringComparison.OrdinalIgnoreCase) ||
                String.Equals(extension, ".tiff", StringComparison.OrdinalIgnoreCase);
        }

        internal static bool IsLocal(string path)
        {
            if (path.Length <= 3 || !Char.IsLetter(path[0]) || path[1] != ':' || path[2] != '\\') return false;
            if (new DriveInfo(path.Substring(0, 3)).DriveType != DriveType.Fixed || !File.Exists(path)) return false;
            const FileAttributes recallOnOpen = (FileAttributes)0x00040000;
            const FileAttributes recallOnDataAccess = (FileAttributes)0x00400000;
            return (File.GetAttributes(path) & (FileAttributes.Offline | recallOnOpen | recallOnDataAccess)) == 0;
        }
    }

    public static class Keyins
    {
        public static void Draw(string args) { Run(tool => tool.Draw()); }
        public static void Shape(string args) { Run(tool => tool.Shape()); }
        public static void Review(string args) { Run(tool => tool.Review()); }

        private static void Run(Action<AerialTrace> action)
        {
            try { action(AerialTrace.Instance); }
            catch (Exception error) { MessageBox.Show(error.Message, "Aerial Linework Prototype"); }
        }
    }

    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public sealed class PolygonPicker : B.IPrimitiveCommandEvents
    {
        private readonly AerialTrace tool;
        private readonly List<B.Point3d> points = new List<B.Point3d>();

        internal PolygonPicker(AerialTrace tool) { this.tool = tool; }

        public void Start()
        {
            AerialTrace.App.ShowCommand("Draw Aerial AOI");
            AerialTrace.App.ShowPrompt("Data point places a corner. Reset finishes after three corners.");
            AerialTrace.App.CommandState.EnableAccuSnap();
        }

        public void DataPoint(ref B.Point3d point, B.View view)
        {
            if (points.Count >= 4998) return;
            if (points.Count != 0 && points.Last().X == point.X && points.Last().Y == point.Y) return;
            points.Add(point);
            if (points.Count == 1) AerialTrace.App.CommandState.StartDynamics();
        }

        public void Dynamics(ref B.Point3d point, B.View view, B.MsdDrawingMode mode)
        {
            if (points.Count == 0) return;
            var preview = points.Concat(new[] { point }).ToList();
            if (points.Count > 1) preview.Add(points[0]);
            var vertices = preview.ToArray();
            try { AerialTrace.App.CreateLineElement1(null, ref vertices).Redraw(mode); }
            catch (COMException) { /* A transient duplicate point can make a zero-length preview. */ }
        }

        public void Reset()
        {
            AerialTrace.App.CommandState.StartDefaultCommand();
            try { if (points.Count >= 3) tool.AcceptBoundary(points.ToArray()); }
            catch (InvalidOperationException error) { AerialTrace.App.ShowPrompt(error.Message); }
        }

        public void Cleanup() { }
        public void Keyin(string keyin) { }
    }
}
